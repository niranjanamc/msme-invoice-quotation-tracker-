$ErrorActionPreference = "Stop"

Set-Location (Join-Path $PSScriptRoot "..")

if (Test-Path ".venv\Scripts\Activate.ps1") {
    . .\.venv\Scripts\Activate.ps1
}

if (Test-Path "build") { Remove-Item -Recurse -Force "build" }
if (Test-Path "dist") { Remove-Item -Recurse -Force "dist" }

# 1. Build standalone portable EXE (all Python & Qt6 dependencies bundled)
pyinstaller `
  --noconfirm `
  --windowed `
  --onefile `
  --name "MSMEBusinessTracker" `
  --collect-all openpyxl `
  --collect-all fpdf `
  --collect-all platformdirs `
  --collect-all winotify `
  app\main.py

Write-Host "Built standalone Windows executable at dist\MSMEBusinessTracker.exe"

# 2. If Inno Setup (iscc) is installed, also build a Windows Setup Wizard (.exe)
$iscc = Get-Command iscc -ErrorAction SilentlyContinue
if ($iscc) {
    & $iscc.Source "packaging\windows_installer.iss"
    Write-Host "Built Windows Setup Installer at dist\MSME_Business_Tracker_Windows_Setup.exe"
} else {
    Write-Host "Inno Setup (iscc) not found; standalone dist\MSMEBusinessTracker.exe is ready to distribute."
}
