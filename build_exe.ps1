# Builds dist\ToolmenOfficeAgent\ToolmenOfficeAgent.exe and a clean zip to hand out.
param([switch]$CreateShortcut)

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

$staged = "build\package\ToolmenOfficeAgent"
$outDir = Join-Path $PSScriptRoot "dist\ToolmenOfficeAgent"
$exe = Join-Path $outDir "ToolmenOfficeAgent.exe"
$zip = Join-Path $PSScriptRoot "dist\ToolmenOfficeAgent-win.zip"

if (Get-Process ToolmenOfficeAgent -ErrorAction SilentlyContinue) {
  throw "ToolmenOfficeAgent.exe is running. Quit it from the tray icon first."
}

uv sync --extra dev
if ($LASTEXITCODE) { throw "uv sync failed" }
uv run pyinstaller --noconfirm --distpath build\package ToolmenOfficeAgent.spec
if ($LASTEXITCODE) { throw "PyInstaller failed" }
Copy-Item manifests $staged -Recurse

# Zip the fresh build, never dist\ToolmenOfficeAgent: once used, that folder holds your API key and files.
New-Item -ItemType Directory -Force $outDir | Out-Null
if (Test-Path $zip) { Remove-Item $zip }
& "$env:SystemRoot\System32\tar.exe" -a -c -f $zip -C build\package ToolmenOfficeAgent
if ($LASTEXITCODE) { throw "Creating the zip failed" }

# Replace only program files, so data\, uploads\, workspace\, skills\ and .env survive a rebuild.
foreach ($name in "_internal", "manifests", "ToolmenOfficeAgent.exe") {
  $target = Join-Path $outDir $name
  if (Test-Path $target) { Remove-Item $target -Recurse -Force }
  Copy-Item (Join-Path $staged $name) $target -Recurse
}

if ($CreateShortcut) {
  $lnk = Join-Path ([Environment]::GetFolderPath("Desktop")) "Toolmen Office Agent.lnk"
  $shortcut = (New-Object -ComObject WScript.Shell).CreateShortcut($lnk)
  $shortcut.TargetPath = $exe
  $shortcut.WorkingDirectory = $outDir
  $shortcut.Save()
  Write-Host "Shortcut:   $lnk"
}
Write-Host "Run:        $exe" -ForegroundColor Green
Write-Host "Distribute: $zip" -ForegroundColor Green
