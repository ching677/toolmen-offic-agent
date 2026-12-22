param(
  [ValidateSet("all", "word", "powerpoint", "excel")]
  [string]$App = "all"
)

$ErrorActionPreference = "Stop"
$manifestDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$certFile = Join-Path $HOME ".office-addin-dev-certs\ca.crt"

if (-not (Test-Path $certFile)) {
  Write-Host "[!] Missing dev HTTPS cert at $certFile" -ForegroundColor Yellow
  Write-Host "    Run: npx office-addin-dev-certs install"
}

$targets = if ($App -eq "all") { @("word", "powerpoint", "excel") } else { @($App) }

foreach ($name in $targets) {
  $xmlPath = Join-Path $manifestDir "$name.xml"
  Write-Host "=== Sideloading $name manifest: $xmlPath ===" -ForegroundColor Cyan
  if (Get-Command npx -ErrorAction SilentlyContinue) {
    Write-Host "Tip: To sideload into desktop $name via office-addin-debugging:"
    Write-Host "  npx office-addin-debugging start `"$xmlPath`" desktop --app $name"
  }
}

Write-Host ""
Write-Host "Manual Windows sideload option (no npm required):" -ForegroundColor Green
Write-Host "1. Share a folder (e.g. $manifestDir) as a Network Share (e.g. \\$env:COMPUTERNAME\manifests)."
Write-Host "2. In Word / PowerPoint / Excel -> Options -> Trust Center -> Trust Center Settings -> Trusted Add-in Catalogs."
Write-Host "3. Add that network share URL, check 'Show in Menu', restart Office."
Write-Host "4. Insert -> My Add-ins -> Shared Folder -> pick Toolmen Office Agent."
Write-Host ""
Write-Host "Remember to start the server with HTTPS before opening the sidebar:" -ForegroundColor Green
Write-Host "  ToolmenOfficeAgent.exe: right-click the tray icon and pick HTTPS mode"
Write-Host "  From source:            uv run python run.py --https"
