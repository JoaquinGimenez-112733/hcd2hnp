@echo off
setlocal

echo ==========================================
echo HCD2HNP Retro Tool - Windows Build
echo ==========================================
echo.

where py >nul 2>nul
if errorlevel 1 (
    echo ERROR: No se encontro el launcher "py".
    echo Instala Python 3.11+ desde https://www.python.org/downloads/
    pause
    exit /b 1
)

echo [1/5] Creando entorno virtual...
py -3 -m venv .venv
if errorlevel 1 goto :error

echo [2/5] Activando entorno...
call .venv\Scripts\activate.bat
if errorlevel 1 goto :error

echo [3/5] Instalando dependencias de build...
python -m pip install --upgrade pip
python -m pip install -r requirements-build.txt
if errorlevel 1 goto :error

echo [4/5] Generando ejecutable con PyInstaller...
pyinstaller --clean --noconfirm HCD2HNP_RetroTool.spec
if errorlevel 1 goto :error

echo [5/5] Copiando config.example.json junto al exe...
copy /Y config.example.json dist\HCD2HNP_RetroTool\config.example.json >nul

echo.
echo BUILD OK.
echo Carpeta generada:
echo dist\HCD2HNP_RetroTool
echo.
echo Para usar:
echo 1. Copiar config.example.json como config.local.json
echo 2. Completar hacknplan_api_key
echo 3. Ejecutar HCD2HNP_RetroTool.exe
echo.
pause
exit /b 0

:error
echo.
echo ERROR durante la build.
pause
exit /b 1
