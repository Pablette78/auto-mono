@echo off
chcp 65001 >nul
echo ============================================================
echo   COMPILADOR - Automatizador ARCA VEPs v4
echo ============================================================
echo.

REM Verificar Python
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python no esta instalado. Descargalo de https://python.org
    pause
    exit /b 1
)

REM Instalar dependencias
echo [1/4] Instalando dependencias...
pip install pyinstaller pandas openpyxl playwright >nul 2>&1

REM Instalar browsers de Playwright
echo [2/4] Instalando navegador Chromium...
playwright install chromium >nul 2>&1

REM Obtener ruta de Playwright para incluir el browser
echo [3/4] Preparando compilacion...
for /f "delims=" %%i in ('python -c "import playwright; import os; print(os.path.dirname(playwright.__file__))"') do set PW_PATH=%%i

REM Compilar con PyInstaller
echo [4/4] Compilando ejecutable...
pyinstaller --noconfirm --onedir --console ^
    --name "VEPs_ARCA" ^
    --add-data "%PW_PATH%;playwright" ^
    --hidden-import pandas ^
    --hidden-import openpyxl ^
    --hidden-import playwright ^
    --hidden-import playwright.sync_api ^
    descargar_veps_v4.py

if errorlevel 1 (
    echo.
    echo ERROR: La compilacion fallo. Revisa los mensajes de arriba.
    pause
    exit /b 1
)

REM Copiar Excel de ejemplo a la carpeta de salida
if exist "Monos para manus.xlsx" (
    copy "Monos para manus.xlsx" "dist\VEPs_ARCA\" >nul 2>&1
)

echo.
echo ============================================================
echo   COMPILACION EXITOSA
echo ============================================================
echo.
echo   Carpeta de salida: dist\VEPs_ARCA\
echo   Ejecutable:        dist\VEPs_ARCA\VEPs_ARCA.exe
echo.
echo   Para distribuir: copiar la carpeta dist\VEPs_ARCA\ completa.
echo   El usuario necesita el Excel "Monos para manus.xlsx" en la
echo   misma carpeta que el .exe
echo.
pause
