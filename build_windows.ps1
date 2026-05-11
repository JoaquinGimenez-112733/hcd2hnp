$ErrorActionPreference = "Stop"

Write-Host "=========================================="
Write-Host "HCD2HNP Retro Tool - Windows Build"
Write-Host "=========================================="

py -3 -m venv .venv
. .\.venv\Scripts\Activate.ps1

python -m pip install --upgrade pip
python -m pip install -r requirements-build.txt

pyinstaller --clean --noconfirm HCD2HNP_RetroTool.spec

Copy-Item -Force config.example.json dist\HCD2HNP_RetroTool\config.example.json

Write-Host ""
Write-Host "BUILD OK"
Write-Host "Carpeta generada: dist\HCD2HNP_RetroTool"
Write-Host ""
Write-Host "Para usar:"
Write-Host "1. Copiar config.example.json como config.local.json"
Write-Host "2. Completar hacknplan_api_key"
Write-Host "3. Ejecutar HCD2HNP_RetroTool.exe"
