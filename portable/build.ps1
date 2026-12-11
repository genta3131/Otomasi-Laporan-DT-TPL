# Build satu file .exe portable (tanpa installer, tanpa console).
# Hasil: dist\DT Automation.exe
$ErrorActionPreference = "Continue"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $here

$python = Join-Path $here ".venv\Scripts\python.exe"
if (-not (Test-Path $python)) {
    $python = "python"
}

& $python -m pip install --upgrade pip pywebview pyinstaller

& $python -m PyInstaller `
    --onefile `
    --windowed `
    --name "DT Automation" `
    --add-data "assets;assets" `
    --add-data "templates;templates" `
    --add-data "static;static" `
    --noconfirm `
    app_desktop.py

if ($LASTEXITCODE -ne 0) {
    Write-Host "Build gagal (exit $LASTEXITCODE)." -ForegroundColor Red
    exit $LASTEXITCODE
}

Write-Host ""
Write-Host "Selesai. File portable: dist\DT Automation.exe" -ForegroundColor Green
