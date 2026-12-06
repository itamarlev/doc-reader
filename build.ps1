# Builds DocReader.exe and installs it for the current user.
#   .\build.ps1             build + install to %LOCALAPPDATA%\Programs\DocReader + register file types
#   .\build.ps1 -NoInstall  build only (output in dist\DocReader)
param([switch]$NoInstall)

# Not "Stop": PyInstaller logs to stderr, which Windows PowerShell 5.1 would
# treat as a fatal error. Native steps are checked through $LASTEXITCODE.
$ErrorActionPreference = "Continue"
Set-Location $PSScriptRoot
$py = ".\.venv\Scripts\python.exe"

# 1. App icon (drawn by the app's own code)
& $py -c "from PySide6.QtWidgets import QApplication; app=QApplication([]); from docreader.app import make_app_icon; make_app_icon().pixmap(256,256).save('build_icon.ico')"
if ($LASTEXITCODE -ne 0) { throw "icon generation failed" }

# 2. Build (one-folder: starts much faster than one-file when double-clicking documents)
& $py -m PyInstaller --noconfirm --clean --windowed --name DocReader --icon build_icon.ico `
    --exclude-module PySide6.QtWebEngineCore --exclude-module PySide6.QtQml `
    --exclude-module PySide6.QtQuick --exclude-module PySide6.Qt3DCore `
    --exclude-module PySide6.QtMultimedia --exclude-module tkinter `
    --hidden-import comtypes `
    --add-data "docreader\templates\blank.docx;docreader\templates" `
    main.py
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed" }

if ($NoInstall) { Write-Host "Built: dist\DocReader\DocReader.exe"; exit 0 }

# 3. Install to a stable per-user location and register the Word file types
$target = Join-Path $env:LOCALAPPDATA "Programs\DocReader"
Get-Process DocReader -ErrorAction SilentlyContinue | Stop-Process -Force
Wait-Process DocReader -Timeout 10 -ErrorAction SilentlyContinue
if (Test-Path $target) { Remove-Item $target -Recurse -Force }
if (Test-Path $target) { throw "Could not remove the old install at $target (is Doc Reader still running?)" }
New-Item -ItemType Directory -Force $target | Out-Null
Copy-Item "dist\DocReader\*" $target -Recurse
if (-not (Test-Path (Join-Path $target "DocReader.exe"))) { throw "Install failed: DocReader.exe missing in $target" }
$exe = Join-Path $target "DocReader.exe"
& $exe --register | Out-Null

# Start-menu shortcut
$lnk = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs\Doc Reader.lnk"
$shell = New-Object -ComObject WScript.Shell
$s = $shell.CreateShortcut($lnk); $s.TargetPath = $exe; $s.WorkingDirectory = $target; $s.Save()

Write-Host "Installed: $exe"
Write-Host "Registered for .docx .docm .dotx .dotm .doc .dot .rtf"
