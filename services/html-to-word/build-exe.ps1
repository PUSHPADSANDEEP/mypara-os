# Build standalone html-to-word.exe (no Python needed on target PCs).
# Still requires Microsoft Word on the machine that runs the desktop app.
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $Root

# Prefer 3.10 - has binary wheels for lxml/pywin32; avoid default 3.14
$Python = $null
foreach ($ver in @("3.10", "3.11", "3.12")) {
  try {
    $out = & py "-$ver" -c "import sys; print(sys.executable)" 2>$null
    if ($LASTEXITCODE -eq 0 -and $out) {
      $Python = ($out | Select-Object -Last 1).ToString().Trim()
      break
    }
  } catch {
    # try next
  }
}

if (-not $Python) {
  $out = & python -c "import sys; print(sys.executable)" 2>$null
  if ($LASTEXITCODE -eq 0 -and $out) {
    $Python = ($out | Select-Object -Last 1).ToString().Trim()
  }
}

if (-not $Python -or -not (Test-Path $Python)) {
  throw "Python 3.10-3.12 required to build html-to-word.exe (install from python.org)."
}

Write-Host "[html-to-word] Using: $Python"
Write-Host "[html-to-word] Installing Python deps + PyInstaller..."
& $Python -m pip install -r requirements.txt "pyinstaller>=6.0" --quiet
if ($LASTEXITCODE -ne 0) { throw "pip install failed" }

$DistDir = Join-Path $Root "dist"
$WorkDir = Join-Path $Root "build"
if (Test-Path $DistDir) { Remove-Item -Recurse -Force $DistDir }
if (Test-Path $WorkDir) { Remove-Item -Recurse -Force $WorkDir }

Write-Host "[html-to-word] Running PyInstaller (onedir)..."
& $Python -m PyInstaller `
  --noconfirm `
  --clean `
  --onedir `
  --name html-to-word `
  --console `
  --paths $Root `
  --hidden-import win32timezone `
  --hidden-import pythoncom `
  --hidden-import pywintypes `
  --hidden-import win32api `
  --hidden-import win32com `
  --hidden-import win32com.client `
  --hidden-import flask `
  --hidden-import flask_cors `
  --hidden-import bs4 `
  --hidden-import lxml `
  --hidden-import lxml.etree `
  --collect-all win32com `
  --collect-all pythoncom `
  --collect-all pywintypes `
  app.py

if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed" }

$Exe = Join-Path $DistDir "html-to-word\html-to-word.exe"
if (-not (Test-Path $Exe)) {
  throw "Build failed: $Exe not found"
}

Write-Host "[html-to-word] OK: $Exe"
Write-Host "[html-to-word] Electron will bundle dist/html-to-word via extraResources."
