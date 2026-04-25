"""
AUTOMATIZADOR ARCA - VEPs v4
==============================
Flujo completo mapeado pantalla por pantalla:

  1. Login ARCA (CUIT -> Clave)
  2. Portal -> Buscar "ccma" -> Abrir CCMA (nueva pestana)
     [Edge case: pantalla "A quien representa?"]
  3. CCMA  -> Ingresar Periodo -> Calculo de Deuda
  4. CCMA Resultados -> Tipo Contribuyente (Obligacion) -> Consultar -> Volante de Pago
  5. Obligaciones -> Seleccionar todas -> Generar VEP o QR (nueva pestana)
     [Edge case: tab vacio -> probar SubNacional]
  6. VEPs a Enviar -> Capturar Importe -> Elegir medio de pago -> Confirmar
     [Edge case: Atencion - Existe otro VEP Igual]
  7. VEP Generado -> Click icono PDF -> Guardar en Descarga_Veps/[periodo]/

Excel columnas requeridas:
  - CUIT, Clave Fiscal, Periodo, Obligacion, Sitio de Pago, Cliente, Ejecutar
Excel columnas de salida:
  - Resultado, Importe
"""

import re
import time
import logging
import traceback
from pathlib import Path
from datetime import datetime

import pandas as pd
from playwright.sync_api import sync_playwright, Page, BrowserContext

# ============================================================
# CONFIGURACION
# ============================================================

BASE_DIR       = Path(__file__).parent
EXCEL_PATH     = BASE_DIR / "Monos para manus.xlsx"
DESCARGAS_DIR  = BASE_DIR / "descarga_veps"

TIMEOUT_NORMAL = 20_000  # ms - navegacion estandar
TIMEOUT_LARGO  = 35_000  # ms - procesamiento backend de AFIP

_log_path = BASE_DIR / "veps.log"
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(_log_path, encoding="utf-8"),
    ]
)
logger = logging.getLogger("VEPs_V4")

# Mapa: substring del valor "Sitio de Pago" en Excel -> id real del <input type="image">
# IDs: id=0 QR, id=1001 RedLink, id=1002 PMC, id=1003 Interbanking
MAPA_ID_BOTON = {
    "qr":             "0",
    "red link":       "1001",
    "link":           "1001",
    "pago mis":       "1002",
    "pagomiscuentas": "1002",
    "banelco":        "1002",
    "interbanking":   "1003",
    "inter":          "1003",
}


# ============================================================
# UTILIDADES GENERALES
# ============================================================

def limpiar_cuit(cuit: str) -> str:
    return re.sub(r"[^0-9]", "", str(cuit))

def formatear_periodo(periodo) -> str:
    """Normaliza el periodo al formato MM/AAAA que espera ARCA."""
    if hasattr(periodo, "strftime"):
        return periodo.strftime("%m/%Y")
    s = str(periodo).strip()
    if re.match(r"^\d{2}/\d{4}$", s):
        return s
    if re.match(r"^\d{2}-\d{4}$", s):
        return s.replace("-", "/")
    meses = {
        "ene":"01","feb":"02","mar":"03","abr":"04","may":"05","jun":"06",
        "jul":"07","ago":"08","sep":"09","oct":"10","nov":"11","dic":"12"
    }
    m = re.match(r"([a-zA-ZáéíóúÁÉÍÓÚ]+)[^\d]*(\d{2,4})$", s.lower())
    if m:
        anio = m.group(2)
        return f"{meses.get(m.group(1)[:3], '01')}/{'20'+anio if len(anio)==2 else anio}"
    return s

def generar_nombre_pdf(cliente: str, cuit: str, periodo: str) -> str:
    nombre = re.sub(r"[^\w\s]", "", str(cliente)).strip().replace(" ", "_")
    per = periodo.replace("/", "-")
    return f"{nombre}_{limpiar_cuit(cuit)}_{per}.pdf"

def texto_de_pagina(page: Page) -> str:
    """Extrae el texto visible de la pagina y todos sus frames."""
    partes = []
    candidatos = [page] + list(page.frames)
    for f in candidatos:
        try:
            partes.append(f.locator("body").inner_text(timeout=3000))
        except Exception:
            pass
    return " ".join(partes)

def buscar_en_frames(page: Page, selector: str):
    """
    Busca un selector en la pagina principal y en todos sus iframes.
    Retorna (locator, frame) o (None, None).
    """
    candidatos = [page] + list(page.frames)
    for f in candidatos:
        try:
            el = f.locator(selector).first
            if el.count() > 0:
                return el, f
        except Exception:
            continue
    return None, None

def clickear_en_frames(page: Page, selector: str, timeout_seg: int = 15) -> bool:
    """Busca y hace click en un selector dentro de cualquier frame."""
    deadline = time.time() + timeout_seg
    while time.time() < deadline:
        el, _ = buscar_en_frames(page, selector)
        if el:
            try:
                el.scroll_into_view_if_needed()
                el.click(force=True)
                return True
            except Exception:
                pass
        time.sleep(1)
    logger.warning(f"  ⚠️  Timeout clickeando: {selector[:60]}")
    return False

def inyectar_valor_en_frames(page: Page, css_selector: str, valor: str) -> bool:
    """
    Inyecta un valor via JS en todos los frames.
    Dispara eventos input/change para que frameworks JS reaccionen.
    """
    candidatos = [page] + list(page.frames)
    for f in candidatos:
        try:
            ok = f.evaluate(f"""() => {{
                const fields = document.querySelectorAll("{css_selector}");
                if (fields.length === 0) return false;
                fields.forEach(el => {{
                    el.value = '{valor}';
                    el.dispatchEvent(new Event('input',  {{bubbles: true}}));
                    el.dispatchEvent(new Event('change', {{bubbles: true}}));
                }});
                return true;
            }}""")
            if ok:
                return True
        except Exception:
            continue
    return False

def seleccionar_dropdown_en_frames(page: Page, texto_opcion: str) -> bool:
    """
    Busca el dropdown de 'Tipo de Contribuyente' buscando por sus opciones
    (Monotributo/Autonomo) y selecciona la opcion que coincide con texto_opcion.
    Robusto contra cambios de name/id del select.
    """
    candidatos = [page] + list(page.frames)
    for f in candidatos:
        try:
            ok = f.evaluate(f"""() => {{
                const selects = document.querySelectorAll('select');
                for (const sel of selects) {{
                    const opts = Array.from(sel.options).map(o => o.text.toLowerCase());
                    if (opts.some(o => o.includes('monotributo') || o.includes('autónomo') || o.includes('autonomo'))) {{
                        for (const opt of sel.options) {{
                            if (opt.text.toLowerCase().includes('{texto_opcion.lower()}')) {{
                                sel.value = opt.value;
                                sel.dispatchEvent(new Event('change', {{bubbles: true}}));
                                return true;
                            }}
                        }}
                    }}
                }}
                return false;
            }}""")
            if ok:
                return True
        except Exception:
            continue
    return False

def mapear_obligacion(obligacion: str) -> str:
    """Traduce el valor de la columna Obligacion al texto del dropdown de ARCA."""
    o = obligacion.lower().strip()
    if "mono" in o:
        return "Monotributo"
    if "auto" in o:
        return "Autónomo"
    return "Todos"

def mapear_id_boton(sitio_pago: str) -> str:
    """Devuelve el id del <input type=image> segun el valor de la columna Sitio de Pago."""
    s = sitio_pago.lower().strip()
    for clave, btn_id in MAPA_ID_BOTON.items():
        if clave in s:
            return btn_id
    logger.warning(f"  ⚠️  Sitio de pago desconocido: '{sitio_pago}'. Usando PagoMisCuentas (1002).")
    return "1002"

def _aceptar_modal(pagina: Page, espera: int = 10):
    """Busca y clickea el boton Aceptar dentro de un modal visible. Retorna el texto del boton o None."""
    deadline = time.time() + espera
    while time.time() < deadline:
        resultado = pagina.evaluate("""() => {
            const textos = ['Aceptar', 'Confirmar', 'OK', 'SI', 'Sí'];
            const modal = document.querySelector(
                '.modal, [role="dialog"], .v-dialog, .dialog, [class*="modal"]'
            );
            const contenedor = modal || document;
            const btns = Array.from(contenedor.querySelectorAll('button'));
            for (const t of textos) {
                const btn = btns.find(b =>
                    b.innerText.trim().toUpperCase() === t.toUpperCase() &&
                    b.offsetParent !== null
                );
                if (btn) { btn.click(); return btn.innerText.trim(); }
            }
            return null;
        }""")
        if resultado:
            return resultado
        time.sleep(0.5)
    return None


# ============================================================
# PASO 1 — LOGIN
# ============================================================

def paso_login(page: Page, cuit: str, clave: str) -> bool:
    """Accede a ARCA e inicia sesion con CUIT y clave fiscal."""
    logger.info(f"[1/7] LOGIN → CUIT {cuit}")
    try:
        page.goto(
            "https://auth.afip.gob.ar/contribuyente_/login.xhtml",
            timeout=30_000,
            wait_until="domcontentloaded"
        )
        # --- CUIT ---
        page.wait_for_selector("#F1\\:username", timeout=TIMEOUT_NORMAL)
        page.fill("#F1\\:username", cuit)
        page.click("#F1\\:btnSiguiente")

        # --- Clave ---
        page.wait_for_selector("#F1\\:password", state="visible", timeout=TIMEOUT_NORMAL)
        page.fill("#F1\\:password", clave)
        page.click("#F1\\:btnIngresar")

        # --- Esperar portal ---
        page.wait_for_url("**/portal/app**", timeout=TIMEOUT_LARGO)
        logger.info("  ✅ Login exitoso")
        return True

    except Exception as e:
        logger.error(f"  ❌ Login fallido: {e}")
        return False


# ============================================================
# PASO 2 — ABRIR CCMA
# ============================================================

def paso_abrir_ccma(page: Page, context: BrowserContext, cuit: str) -> Page | None:
    """
    Desde el portal, busca CCMA y lo abre.
    Retorna la nueva pestana de CCMA (o None si falla).
    """
    logger.info("[2/7] PORTAL → Abriendo CCMA")
    try:
        page.wait_for_selector("#buscadorInput", timeout=TIMEOUT_NORMAL)
        page.fill("#buscadorInput", "ccma")
        page.wait_for_selector("[id='resBusqueda'] li", timeout=TIMEOUT_NORMAL)

        # Elegir "CUENTA CORRIENTE DE CONTRIBUYENTES..." y no el de ARBA
        items = page.locator("[id='resBusqueda'] li")
        item_elegido = items.first  # fallback
        for i in range(items.count()):
            texto = items.nth(i).inner_text().upper()
            if "ARBA" not in texto and "CCMA" in texto:
                item_elegido = items.nth(i)
                break

        # CCMA siempre abre en nueva pestana
        with context.expect_page(timeout=TIMEOUT_NORMAL) as nueva_info:
            item_elegido.click()

        ccma_page = nueva_info.value
        ccma_page.wait_for_load_state("domcontentloaded", timeout=TIMEOUT_LARGO)
        logger.info(f"  ✅ CCMA abierto: {ccma_page.url[:70]}")

        # Edge case: puede preguntar "A quien representa?"
        _manejar_representa(ccma_page, cuit)

        return ccma_page

    except Exception as e:
        logger.error(f"  ❌ Error abriendo CCMA: {e}")
        return None


def _manejar_representa(page: Page, cuit: str) -> None:
    """Si CCMA pregunta a quien se representa, elige el CUIT del contribuyente."""
    try:
        cuit_limpio = limpiar_cuit(cuit)
        for selector in [f"a:has-text('{cuit}')", f"td:has-text('{cuit}')",
                         f"a:has-text('{cuit_limpio}')", f"td:has-text('{cuit_limpio}')"]:
            el = page.locator(selector).first
            if el.is_visible(timeout=3000):
                logger.info("  ⚡ Pantalla '¿A quién representa?' detectada. Seleccionando CUIT...")
                el.click(force=True)
                time.sleep(2)
                return
    except Exception:
        pass  # Pantalla no aparecio -> continuar normalmente


# ============================================================
# PASO 3 — PERIODO + CALCULO DE DEUDA
# ============================================================

def paso_calcular_deuda(ccma_page: Page, periodo: str, cuit: str) -> bool:
    """Ingresa el periodo y hace click en Calculo de Deuda."""
    logger.info(f"[3/7] CCMA → Período: {periodo} → Cálculo de Deuda")
    time.sleep(2)  # Dar tiempo a que carguen los iframes de CCMA

    # El campo puede llamarse perdesde, perdesde1, perdesde2 segun la version
    CSS_DESDE = "input[name='perdesde'], input[name='perdesde1'], input[name='perdesde2']"
    if not inyectar_valor_en_frames(ccma_page, CSS_DESDE, periodo):
        logger.error("  ❌ No se encontró campo de período desde")
        return False

    logger.info(f"  → Período Desde inyectado: {periodo}")

    # Periodo Hasta: mismo valor que Desde
    CSS_HASTA = "input[name='perhasta'], input[name='perhasta1'], input[name='perhasta2']"
    if inyectar_valor_en_frames(ccma_page, CSS_HASTA, periodo):
        logger.info(f"  → Período Hasta inyectado: {periodo}")
    else:
        logger.warning("  ⚠️  Campo Período Hasta no encontrado (puede no existir en esta versión)")

    # Click en Calculo de Deuda
    btn, _ = buscar_en_frames(
        ccma_page,
        "input[value='CÁLCULO DE DEUDA'], input[value='CALCULO DE DEUDA']"
    )
    if not btn:
        logger.error("  ❌ Botón CÁLCULO DE DEUDA no encontrado")
        return False

    btn.click(force=True)
    logger.info("  ✅ CÁLCULO DE DEUDA clickeado")
    return True


# ============================================================
# PASO 4 — TIPO CONTRIBUYENTE + CONSULTAR + VOLANTE DE PAGO
# ============================================================

def paso_filtro_y_volante(ccma_page: Page, obligacion: str, cuit: str) -> bool:
    """
    Luego del calculo:
      1. Selecciona el Tipo de Contribuyente en FILTRO AVANZADO
      2. Click Consultar (para filtrar los resultados)
      3. Click Volante de Pago (navega a la pagina de obligaciones)
    """
    tipo = mapear_obligacion(obligacion)
    logger.info(f"[4/7] CCMA Resultados → Tipo: {tipo} → Volante de Pago")
    time.sleep(4)  # AFIP procesa el calculo en el backend

    # 1. Seleccionar Tipo de Contribuyente
    if seleccionar_dropdown_en_frames(ccma_page, tipo):
        logger.info(f"  → Tipo contribuyente seleccionado: {tipo}")
    else:
        logger.warning(f"  ⚠️  No se encontró dropdown de tipo, continuando con 'Todos'")

    # 2. Click Consultar
    if not clickear_en_frames(ccma_page, "input[value='Consultar'], button:has-text('Consultar')", timeout_seg=8):
        logger.warning("  ⚠️  Botón Consultar no encontrado, continuando igual")
    else:
        logger.info("  → Consultar clickeado")
        time.sleep(3)  # Esperar recarga de resultados

    # 3. Click Volante de Pago
    if not clickear_en_frames(
        ccma_page,
        "input[value='VOLANTE DE PAGO'], input[value='Volante de Pago'], "
        "a:has-text('VOLANTE DE PAGO'), button:has-text('VOLANTE DE PAGO')",
        timeout_seg=15
    ):
        logger.error("  ❌ Botón VOLANTE DE PAGO no encontrado")
        return False

    logger.info("  ✅ VOLANTE DE PAGO clickeado")
    return True


# ============================================================
# PASO 5 — OBLIGACIONES + GENERAR VEP
# ============================================================

def paso_obligaciones_y_generar(
    ccma_page: Page,
    context: BrowserContext,
    cuit: str
) -> tuple[Page | None, str]:
    """
    En la pagina de obligaciones (millPag_ctacte.asp):
      1. Selecciona todas las checkboxes
      2. Si esta vacio -> intenta la pestana Montrib. Componente SubNacional
      3. Click Generar VEP o QR (abre nueva pestana)

    Retorna (pagina_veps, estado) donde estado = "OK" | "SinDeuda" | "Error"
    """
    logger.info("[5/7] OBLIGACIONES → Seleccionar → Generar VEP o QR")
    time.sleep(4)  # AFIP carga la tabla de obligaciones

    # Comprobar sin deuda
    texto = texto_de_pagina(ccma_page)
    if "no existen datos" in texto.lower() or "sin deuda" in texto.lower():
        logger.info("  ℹ️  Sin deuda para este período")
        return None, "SinDeuda"

    # Buscar checkboxes en la pestana principal
    chk, frame_chk = buscar_en_frames(ccma_page, "input[type='checkbox']")

    if not chk:
        # Intentar pestana Montrib. Componente SubNacional
        logger.info("  → Tab principal vacío. Probando SubNacional...")
        tab_sub, _ = buscar_en_frames(
            ccma_page,
            "a:has-text('SUBNACIONAL'), a:has-text('SubNacional'), "
            "a:has-text('COMPONENTE SUB')"
        )
        if tab_sub:
            tab_sub.click(force=True)
            time.sleep(3)
            chk, frame_chk = buscar_en_frames(ccma_page, "input[type='checkbox']")

    if not chk:
        # Ultimo check: hay filas en la tabla aunque sea sin checkbox?
        texto2 = texto_de_pagina(ccma_page)
        if "no existen datos" in texto2.lower():
            return None, "SinDeuda"
        logger.error("  ❌ No se encontraron obligaciones con checkbox")
        return None, "Error"

    # Seleccionar SOLO los checkboxes dentro de secciones "Capital"
    # La pagina usa comentarios HTML para separar secciones:
    #   <!-- Capital Monotributo -->   -> activar coleccion
    #   <!------------------------->   -> separador: IGNORAR
    #   <!-- intereses autonomo  -->   -> desactivar coleccion
    if frame_chk:
        resultado = frame_chk.evaluate("""() => {
            const capitalChks = new Set();

            const iter = document.createNodeIterator(
                document.body || document.documentElement,
                NodeFilter.SHOW_COMMENT
            );

            const padresProcesados = new Set();
            let comentario;

            while ((comentario = iter.nextNode())) {
                const padre = comentario.parentNode;
                if (padresProcesados.has(padre)) continue;

                const hijosArr = Array.from(padre.childNodes);
                const tieneCapital = hijosArr.some(
                    n => n.nodeType === 8 && n.nodeValue.toLowerCase().includes('capital')
                );
                if (!tieneCapital) continue;

                padresProcesados.add(padre);
                let dentroCapital = false;

                for (const hijo of padre.childNodes) {
                    if (hijo.nodeType === 8) {
                        const txt = hijo.nodeValue.toLowerCase();
                        if (txt.includes('capital')) {
                            dentroCapital = true;
                        } else if (txt.includes('interes') || txt.includes('accesorio')) {
                            dentroCapital = false;
                        }
                    } else if (hijo.nodeType === 1 && dentroCapital) {
                        hijo.querySelectorAll("input[type='checkbox']")
                            .forEach(c => capitalChks.add(c));
                    }
                }
            }

            const todos = document.querySelectorAll("input[type='checkbox']");
            const usarTodos = capitalChks.size === 0;
            let sel = 0, salt = 0;

            todos.forEach(chk => {
                if (usarTodos || capitalChks.has(chk)) {
                    if (!chk.checked) chk.click();
                    sel++;
                } else {
                    if (chk.checked) chk.click();
                    salt++;
                }
            });

            return [sel, salt, usarTodos];
        }""")

        sel, salt, fallback = resultado[0], resultado[1], resultado[2]
        if fallback:
            logger.warning("  ⚠️  Sección 'Capital' no encontrada — seleccionadas TODAS")
        else:
            logger.info(f"  → Capital seleccionadas: {sel} | Intereses omitidos: {salt}")

    time.sleep(1)

    # Click en GENERAR VEP O QR -> abre nueva pestana
    btn_gen, _ = buscar_en_frames(
        ccma_page,
        "input[value*='GENERAR'], button:has-text('GENERAR VEP'), "
        "a:has-text('GENERAR VEP'), input[value*='VEP']"
    )
    if not btn_gen:
        logger.error("  ❌ Botón GENERAR VEP O QR no encontrado")
        return None, "Error"

    logger.info("  → Click GENERAR VEP...")
    paginas_antes = set(context.pages)
    btn_gen.click(force=True)
    time.sleep(4)

    # Detectar si abrio pestana nueva o navego en la misma pagina
    paginas_despues = set(context.pages)
    nuevas = paginas_despues - paginas_antes
    if nuevas:
        veps_page = list(nuevas)[0]
        logger.info(f"  → Nueva pestaña detectada: {veps_page.url[:70]}")
    else:
        veps_page = ccma_page
        logger.info(f"  → Navegación en misma página: {veps_page.url[:70]}")

    time.sleep(3)
    logger.info("  ✅ VEPs a Enviar listo")
    return veps_page, "OK"


# ============================================================
# PASO 6 — VEPs A ENVIAR: IMPORTE + PAGO + CONFIRMACION
# ============================================================

def paso_seleccionar_pago(
    veps_page: Page,
    sitio_pago: str,
    cuit: str
) -> tuple[str, str]:
    """
    En la pagina "VEPs a Enviar":
      1. Detecta si hay VEP duplicado
      2. Extrae el Importe Total a pagar
      3. Clickea el boton del medio de pago elegido
      4. Confirma el dialogo "Esta seguro de seleccionar...?"

    Retorna (importe_str, estado) donde estado = "OK" | "VEP_DUPLICADO" | "Error_Pago"
    """
    logger.info(f"[6/7] VEPs A ENVIAR → Pago: {sitio_pago}")
    logger.info(f"  → URL de la página: {veps_page.url[:80]}")

    # Esperar que la pagina Vue.js este completamente cargada e idle
    try:
        veps_page.wait_for_load_state("networkidle", timeout=TIMEOUT_LARGO)
    except Exception:
        pass
    time.sleep(2)

    # Detectar VEP duplicado — solo avisar, los botones de pago siguen disponibles
    texto = texto_de_pagina(veps_page)
    if "existe otro vep igual" in texto.lower():
        logger.warning("  ⚠️  Existe otro VEP Igual — continuando igual (botones de pago siguen activos)")

    # Extraer importe total
    importe_str = _extraer_importe_total(texto)
    logger.info(f"  → Importe Total: $ {importe_str}")

    btn_id = mapear_id_boton(sitio_pago)
    logger.info(f"  → Buscando botón id={btn_id}...")

    try:
        veps_page.wait_for_selector(f"input[id='{btn_id}']", state="visible", timeout=TIMEOUT_NORMAL)
    except Exception as e:
        logger.error(f"  ❌ Botón id={btn_id} no apareció: {e}")
        return importe_str, "Error_Pago"

    clickeado = False

    # Estrategia 1: click en el <button> padre (donde Vue escucha)
    try:
        btn_padre = veps_page.locator(f"button:has(input[id='{btn_id}'])")
        if btn_padre.count() > 0:
            btn_padre.first.scroll_into_view_if_needed()
            time.sleep(0.3)
            btn_padre.first.click(timeout=5000)
            clickeado = True
            logger.info("  → Estrategia 1 OK: click en <button> padre")
    except Exception as e:
        logger.warning(f"  ⚠️  Estrategia 1 falló: {e}")

    # Estrategia 2: JS click por id
    if not clickeado:
        try:
            ok = veps_page.evaluate(f"""() => {{
                const inp = document.querySelector("input[id='{btn_id}']");
                if (!inp) return false;
                (inp.closest('button') || inp).click();
                return true;
            }}""")
            if ok:
                clickeado = True
                logger.info("  → Estrategia 2 OK: JS click")
        except Exception as e:
            logger.warning(f"  ⚠️  Estrategia 2 falló: {e}")

    # Estrategia 3: mouse.click() con coordenadas reales
    if not clickeado:
        try:
            veps_page.bring_to_front()
            inp_loc = veps_page.locator(f"input[id='{btn_id}']")
            inp_loc.scroll_into_view_if_needed()
            time.sleep(0.3)
            box = inp_loc.bounding_box()
            cx, cy = box["x"] + box["width"] / 2, box["y"] + box["height"] / 2
            veps_page.mouse.click(cx, cy)
            clickeado = True
            logger.info(f"  → Estrategia 3 OK: mouse.click() en ({cx:.0f}, {cy:.0f})")
        except Exception as e:
            logger.warning(f"  ⚠️  Estrategia 3 falló: {e}")

    if not clickeado:
        logger.error(f"  ❌ No se pudo clickear el botón id={btn_id}")
        return importe_str, "Error_Pago"

    # Puede haber hasta 2 modales encadenados: primero uno generico, luego "Confirmar envio"
    # Ronda 1 — modal inmediato tras click de pago
    time.sleep(1)
    r1 = _aceptar_modal(veps_page, espera=10)
    if r1:
        logger.info(f"  → Modal 1 aceptado: '{r1}'")
    else:
        logger.warning("  ⚠️  Modal 1 no encontrado")

    # Ronda 2 — "Confirmar envio" que aparece despues de la ronda 1
    time.sleep(2)
    r2 = _aceptar_modal(veps_page, espera=8)
    if r2:
        logger.info(f"  → Modal 2 aceptado: '{r2}'")

    time.sleep(2)
    logger.info("  ✅ Pago seleccionado y confirmado")
    return importe_str, "OK"


def _extraer_importe_total(texto: str) -> str:
    """Extrae el importe de 'Importe Total a pagar: $xxx' del texto de la pagina."""
    # Intentar patron especifico primero
    m = re.search(
        r"[Ii]mporte\s+[Tt]otal\s+a\s+[Pp]agar[:\s\$]+([\d\.,]+)",
        texto
    )
    if m:
        raw = m.group(1).replace(".", "").replace(",", ".")
        try:
            return f"{float(raw):.2f}"
        except ValueError:
            pass

    # Fallback: mayor valor numerico con formato $xxx.xxx,xx
    valores = re.findall(r"\$\s*([\d\.]+,\d{2})", texto)
    if valores:
        try:
            nums = [float(v.replace(".", "").replace(",", ".")) for v in valores]
            return f"{max(nums):.2f}"
        except ValueError:
            pass

    return "-"


# ============================================================
# PASO 7 — DESCARGAR PDF
# ============================================================

def paso_descargar_pdf(veps_page: Page, ruta_pdf: Path, cuit: str) -> bool:
    """
    En la pagina "VEP generado correctamente":
    Hace click en el icono PDF de la columna Acciones y guarda el archivo.
    """
    logger.info(f"[7/7] PDF → {ruta_pdf.name}")
    time.sleep(3)

    # Boton: <a title="Exportar detalle en archivo PDF">
    #   <span class="e-icon material-icons" style="color:red">picture_as_pdf</span>
    # </a>
    selector = "a[title*='PDF' i]"
    try:
        btn = veps_page.locator(selector).first
        btn.wait_for(state="visible", timeout=TIMEOUT_NORMAL)
        btn.scroll_into_view_if_needed()
    except Exception as e:
        logger.error(f"  ❌ Botón PDF no encontrado: {e}")
        return False

    # Estrategia 1: expect_download en la pagina + click normal
    try:
        with veps_page.expect_download(timeout=TIMEOUT_LARGO) as dl_info:
            btn.click()
        dl_info.value.save_as(str(ruta_pdf))
        logger.info(f"  ✅ PDF descargado (estrategia 1): {ruta_pdf.name}")
        return True
    except Exception as e:
        logger.warning(f"  ⚠️  Estrategia 1 falló: {e}")

    # Estrategia 2: expect_download + JS click
    try:
        with veps_page.expect_download(timeout=TIMEOUT_LARGO) as dl_info:
            veps_page.evaluate(f"""() => {{
                const el = document.querySelector("{selector}");
                if (el) el.click();
            }}""")
        dl_info.value.save_as(str(ruta_pdf))
        logger.info(f"  ✅ PDF descargado (estrategia 2): {ruta_pdf.name}")
        return True
    except Exception as e:
        logger.warning(f"  ⚠️  Estrategia 2 falló: {e}")

    # Estrategia 3: expect_download + mouse.click() con coordenadas reales
    try:
        veps_page.bring_to_front()
        box = btn.bounding_box()
        cx, cy = box["x"] + box["width"] / 2, box["y"] + box["height"] / 2
        with veps_page.expect_download(timeout=TIMEOUT_LARGO) as dl_info:
            veps_page.mouse.click(cx, cy)
        dl_info.value.save_as(str(ruta_pdf))
        logger.info(f"  ✅ PDF descargado (estrategia 3): {ruta_pdf.name}")
        return True
    except Exception as e:
        logger.warning(f"  ⚠️  Estrategia 3 falló: {e}")

    # Estrategia 4: el click abre nueva pestana con el PDF
    try:
        paginas_antes = set(veps_page.context.pages)
        btn.click(force=True)
        time.sleep(4)
        nuevas = set(veps_page.context.pages) - paginas_antes
        if nuevas:
            pdf_page = list(nuevas)[0]
            pdf_url = pdf_page.url
            logger.info(f"  → Nueva pestaña: {pdf_url[:70]}")
            # Descargar via JS fetch
            contenido = pdf_page.evaluate("""async () => {
                const r = await fetch(window.location.href);
                const buf = await r.arrayBuffer();
                return Array.from(new Uint8Array(buf));
            }""")
            ruta_pdf.write_bytes(bytes(contenido))
            pdf_page.close()
            logger.info(f"  ✅ PDF descargado (estrategia 4): {ruta_pdf.name}")
            return True
    except Exception as e:
        logger.warning(f"  ⚠️  Estrategia 4 falló: {e}")

    logger.error(f"  ❌ No se pudo descargar el PDF")
    return False


# ============================================================
# ORQUESTADOR POR CLIENTE
# ============================================================

def procesar_cliente(context: BrowserContext, df: pd.DataFrame, idx: int) -> None:
    """Ejecuta el flujo completo de 7 pasos para una fila del Excel."""

    fila      = df.loc[idx]
    cuit      = limpiar_cuit(fila["CUIT"])
    clave     = str(fila["Clave Fiscal"]).strip()
    periodo   = formatear_periodo(fila["Periodo"])
    obligacion= str(fila.get("Obligacion", "Todos")).strip()
    sitio_pago= str(fila.get("Sitio de Pago", "PagoMisCuentas")).strip()
    cliente   = str(fila.get("Cliente", cuit)).strip()

    # Subcarpeta por periodo (ej: "04-2026")
    subcarpeta    = periodo.replace("/", "-")
    carpeta_dest  = DESCARGAS_DIR / subcarpeta
    carpeta_dest.mkdir(parents=True, exist_ok=True)

    nombre_pdf = generar_nombre_pdf(cliente, cuit, periodo)
    ruta_pdf   = carpeta_dest / nombre_pdf

    logger.info("")
    logger.info("=" * 60)
    logger.info(f"  {cliente}  |  CUIT: {cuit}  |  {periodo}  |  {obligacion}")
    logger.info("=" * 60)

    # Si ya fue descargado anteriormente, saltar
    if ruta_pdf.exists():
        logger.info("  ⏭️  Ya descargado. Saltando.")
        df.at[idx, "Resultado"] = "Ya descargado"
        return

    page = context.new_page()
    page.set_default_timeout(TIMEOUT_NORMAL)

    # --- PASO 1: Login ---
    if not paso_login(page, cuit, clave):
        df.at[idx, "Resultado"] = "Error Login"
        return

    # --- PASO 2: Abrir CCMA ---
    ccma_page = paso_abrir_ccma(page, context, cuit)
    if not ccma_page:
        df.at[idx, "Resultado"] = "Error CCMA"
        return

    # --- PASO 3: Periodo + Calculo ---
    if not paso_calcular_deuda(ccma_page, periodo, cuit):
        df.at[idx, "Resultado"] = "Error Cálculo de Deuda"
        return

    # --- PASO 4: Tipo Contribuyente + Consultar + Volante ---
    if not paso_filtro_y_volante(ccma_page, obligacion, cuit):
        df.at[idx, "Resultado"] = "Error Volante de Pago"
        return

    # --- PASO 5: Obligaciones + Generar VEP ---
    veps_page, estado_obs = paso_obligaciones_y_generar(ccma_page, context, cuit)

    if estado_obs == "SinDeuda":
        df.at[idx, "Resultado"] = "Sin Deuda"
        df.at[idx, "Importe"]   = "0.00"
        return
    if estado_obs == "Error" or veps_page is None:
        df.at[idx, "Resultado"] = "Error Obligaciones"
        return

    # --- PASO 6: Elegir pago + capturar importe ---
    importe, estado_pago = paso_seleccionar_pago(veps_page, sitio_pago, cuit)
    df.at[idx, "Importe"] = importe

    if estado_pago == "VEP_DUPLICADO":
        df.at[idx, "Resultado"] = "Error - VEP Duplicado"
        return
    if estado_pago != "OK":
        df.at[idx, "Resultado"] = "Error Medio de Pago"
        return

    # --- PASO 7: Descargar PDF ---
    time.sleep(3)
    if paso_descargar_pdf(veps_page, ruta_pdf, cuit):
        df.at[idx, "Resultado"] = "Descargado OK"
    else:
        df.at[idx, "Resultado"] = "Error PDF"


# ============================================================
# MAIN
# ============================================================

def main():
    print()
    print("=" * 60)
    print("   AUTOMATIZADOR ARCA — VEPs v4")
    print("=" * 60)

    DESCARGAS_DIR.mkdir(exist_ok=True)

    if not EXCEL_PATH.exists():
        logger.error(f"No se encontró el Excel: {EXCEL_PATH}")
        return

    df = pd.read_excel(EXCEL_PATH, dtype={
        "CUIT":         str,
        "Clave Fiscal": str,
        "Resultado":    str,
        "Importe":      str,
    })

    for col in ["Importe", "Resultado"]:
        if col not in df.columns:
            df[col] = ""

    # Filtrar: Ejecutar = SI y no procesados aun
    mask = (
        df["Ejecutar"].astype(str).str.strip().str.upper() == "SI"
    ) & (
        ~df["Resultado"].astype(str).str.contains(
            "OK|Ya descargado|Sin Deuda", case=False, na=False
        )
    )
    df_procesar = df[mask]

    total = len(df_procesar)
    logger.info(f"Clientes a procesar: {total}")

    if total == 0:
        logger.info("Nada para procesar. Verificá la columna 'Ejecutar' en el Excel.")
        return

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=False,
            slow_mo=150,
            args=["--disable-blink-features=AutomationControlled"]
        )

        for n, idx in enumerate(df_procesar.index, 1):
            logger.info(f"\n>>> Cliente {n}/{total}")
            ctx = browser.new_context(
                accept_downloads=True,
                locale="es-AR",
                timezone_id="America/Argentina/Buenos_Aires"
            )
            try:
                procesar_cliente(ctx, df, idx)
            except Exception as e:
                logger.error(f"Error inesperado en fila {idx}: {e}")
                traceback.print_exc()
                df.at[idx, "Resultado"] = "Error Inesperado"
            finally:
                try:
                    ctx.close()
                except Exception:
                    pass
                resultado = df.at[idx, "Resultado"]
                importe   = df.at[idx, "Importe"]
                # Reintentar guardado por si el Excel esta abierto
                for intento in range(5):
                    try:
                        df.to_excel(EXCEL_PATH, index=False)
                        logger.info(f"  → Guardado en Excel | Resultado: {resultado} | Importe: {importe}")
                        break
                    except PermissionError:
                        logger.warning(f"  ⚠️  Excel abierto, reintentando en 5s... ({intento+1}/5)")
                        time.sleep(5)
                else:
                    logger.error("  ❌ No se pudo guardar el Excel — cerrá el archivo y guardá manualmente")

        browser.close()

    print()
    print("=" * 60)
    print("   ¡Proceso completado!")
    print("=" * 60)


if __name__ == "__main__":
    main()
