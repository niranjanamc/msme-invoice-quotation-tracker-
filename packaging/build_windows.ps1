$ErrorActionPreference = "Stop"

Set-Location (Join-Path $PSScriptRoot "..")

if (Test-Path ".venv\Scripts\Activate.ps1") {
    . .\.venv\Scripts\Activate.ps1
}

pyinstaller `
  --noconfirm `
  --windowed `
  --onefile `
  --name "MSMEBusinessTracker" `
  --hidden-import openpyxl `
  --hidden-import fpdf `
  --hidden-import platformdirs `
  --hidden-import winotify `
  app\main.py

Write-Host "Built Windows executable at dist\MSMEBusinessTracker.exe"
