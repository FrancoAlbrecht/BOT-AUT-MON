# Bot VEP ARCA - Script de ejecución
# Uso: .\run.ps1 [--test] [--headless] [--batch N] [--only-errors]

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

if (-not (Test-Path "venv\Scripts\python.exe")) {
    Write-Host "Creando entorno virtual..." -ForegroundColor Yellow
    python -m venv venv
    & ".\venv\Scripts\pip.exe" install -r requirements.txt
}

Write-Host "Verificando entorno..." -ForegroundColor Cyan
& ".\venv\Scripts\python.exe" verify_setup.py
if ($LASTEXITCODE -ne 0) {
    Write-Host "La verificación falló. Corregí los errores antes de continuar." -ForegroundColor Red
    exit 1
}

Write-Host "`nIniciando bot..." -ForegroundColor Green
& ".\venv\Scripts\python.exe" main.py @args
