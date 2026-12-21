# Installs everything OpenSchool needs on Windows. Safe to run again.
# Run it through "Setup OpenSchool.cmd" in the folder above.
param(
  [ValidateSet('ask', 'local', 'none')][string]$Ai = 'ask',
  [switch]$NoShortcut
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location -LiteralPath $root

function Write-Step($text) { Write-Host "`n=== $text" -ForegroundColor Cyan }
function Stop-Setup($text) { Write-Host "`nSETUP STOPPED: $text" -ForegroundColor Red; exit 1 }
function Test-Tool($name) { [bool](Get-Command $name -ErrorAction SilentlyContinue) }
function Update-Path {
  $env:Path = @(
    [Environment]::GetEnvironmentVariable('Path', 'Machine'),
    [Environment]::GetEnvironmentVariable('Path', 'User'),
    "$env:ProgramFiles\nodejs", "$env:APPDATA\npm", "$env:LOCALAPPDATA\Programs\Ollama"
  ) -join ';'
}
function Install-App($id, $name) {
  if (-not (Test-Tool 'winget')) {
    Stop-Setup "Windows' app installer (winget) is missing. Install 'App Installer' from the Microsoft Store, then run setup again."
  }
  Write-Host "Installing $name. If Windows asks for permission, choose Yes."
  winget install --id $id -e --source winget --accept-source-agreements --accept-package-agreements | Out-Host
  Update-Path
}
function Test-Node {
  if (-not (Test-Tool 'node')) { return $false }
  $v = [version]((node -p 'process.versions.node') -split '-')[0]
  return $v -ge [version]'22.19.0'
}

Write-Step '1 of 7  Checking this computer'
$identity = [Security.Principal.WindowsPrincipal]::new([Security.Principal.WindowsIdentity]::GetCurrent())
if ($identity.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
  Stop-Setup 'Do not use "Run as administrator". Close this window and double-click the setup file normally.'
}
if ($env:PROCESSOR_ARCHITECTURE -ne 'AMD64') { Stop-Setup 'OpenSchool setup needs a 64-bit Intel or AMD computer.' }
if ($root.Length -gt 80) {
  Stop-Setup "The folder path is too long:`n$root`nMove the OpenSchool folder somewhere short, such as C:\OpenSchool, and run setup again."
}
if ($env:OneDrive -and $root.StartsWith($env:OneDrive, [StringComparison]::OrdinalIgnoreCase)) {
  Stop-Setup 'This folder is inside OneDrive, which can damage the database. Move it to C:\OpenSchool and run setup again.'
}
$freeGB = [math]::Round((Get-Item -LiteralPath $root).PSDrive.Free / 1GB)
$ramGB = [math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB)
Write-Host "Memory: $ramGB GB   Free disk space: $freeGB GB"
if ($freeGB -lt 15) { Stop-Setup 'OpenSchool needs at least 15 GB of free disk space.' }

if ($Ai -eq 'ask') {
  Write-Host "`nHow should OpenSchool get its AI?"
  Write-Host '  1  Free AI on this computer (slow; downloads several GB; 16 GB of memory recommended)'
  Write-Host '  2  I have my own AI key and will add it in Settings (faster; the provider charges for use)'
  do { $choice = Read-Host 'Type 1 or 2, then press Enter' } until ($choice -in '1', '2')
  $Ai = if ($choice -eq '1') { 'local' } else { 'none' }
}
if ($Ai -eq 'local' -and $ramGB -lt 12) {
  Write-Host 'Note: this computer has little memory for local AI. Lessons may be very slow or fail.' -ForegroundColor Yellow
}

Write-Step '2 of 7  Node.js and pnpm (these run the app)'
Update-Path
if (-not (Test-Node)) { Install-App 'OpenJS.NodeJS.LTS' 'Node.js' }
if (-not (Test-Node)) { Stop-Setup 'Node.js 22.19 or newer is not available. Restart the computer and run setup again.' }
if (-not (Test-Tool 'pnpm.cmd')) {
  npm.cmd install -g pnpm@10.28.0 | Out-Host
  if ($LASTEXITCODE) { Stop-Setup 'pnpm could not be installed. Check the internet connection and run setup again.' }
  Update-Path
}
Write-Host "Node.js $(node -v) is ready."

Write-Step '3 of 7  Database'
if (-not ((Test-Path "$env:SystemRoot\System32\vcruntime140_1.dll") -and (Test-Path "$env:SystemRoot\System32\msvcp140.dll"))) {
  Install-App 'Microsoft.VCRedist.2015+.x64' 'the Microsoft Visual C++ runtime'
}
Push-Location -LiteralPath $PSScriptRoot
npm.cmd ci --no-audit --no-fund | Out-Host
$failed = $LASTEXITCODE
Pop-Location
if ($failed) { Stop-Setup 'The database could not be downloaded. Check the internet connection and run setup again.' }

Write-Step '4 of 7  App files (about 5 to 15 minutes)'
pnpm.cmd install --frozen-lockfile | Out-Host
if ($LASTEXITCODE) { Stop-Setup 'The app files could not be installed. Check the internet connection and run setup again.' }

Write-Step '5 of 7  Settings'
$utf8 = [Text.UTF8Encoding]::new($false)
$envFile = Join-Path $root '.env.local'
if (Test-Path -LiteralPath $envFile) {
  Write-Host 'Keeping the existing settings.'
} else {
  $password = [guid]::NewGuid().ToString('N')
  $lines = @(
    '# Created by the OpenSchool Windows setup. Keep this file private.',
    "DATABASE_URL=postgres://openschool:$password@127.0.0.1:54329/openschool",
    'OWNER_SINGLE_USER=true'
  )
  [IO.File]::WriteAllText($envFile, ($lines -join "`n") + "`n", $utf8)
}

Write-Step '6 of 7  AI'
$modelFile = Join-Path $root 'openmaic.yml'
if ($Ai -eq 'local') {
  if (-not (Test-Tool 'ollama')) { Install-App 'Ollama.Ollama' 'Ollama' }
  if (-not (Test-Tool 'ollama')) { Stop-Setup 'Ollama could not be installed. Install it from https://ollama.com and run setup again.' }
  node "$PSScriptRoot\start.mjs" --ollama-only
  if ($LASTEXITCODE) { Stop-Setup 'Ollama did not start. Open Ollama from the Start menu and run setup again.' }
  ollama pull granite4:tiny-h
  if ($LASTEXITCODE) { Stop-Setup 'The AI model could not be downloaded. Run setup again to continue the download.' }
  ollama create openschool -f "$PSScriptRoot\Modelfile"
  if ($LASTEXITCODE) { Stop-Setup 'The AI model could not be prepared. Run setup again.' }
  if (-not (Test-Path -LiteralPath $modelFile)) { Copy-Item -LiteralPath "$PSScriptRoot\openmaic.local-ai.yml" -Destination $modelFile }
} else {
  Write-Host 'Skipped. After starting OpenSchool, add your key under Settings > Model Services.'
}

Write-Step '7 of 7  Preparing the app (about 5 to 15 minutes)'
pnpm.cmd build | Out-Host
if ($LASTEXITCODE) { Stop-Setup 'The app could not be prepared. Close other programs to free memory and run setup again.' }

if (-not $NoShortcut) {
  $shell = New-Object -ComObject WScript.Shell
  $link = $shell.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) 'OpenSchool.lnk'))
  $link.TargetPath = Join-Path $root 'Start OpenSchool.cmd'
  $link.WorkingDirectory = $root
  $link.Save()
}
Write-Host "`nSETUP FINISHED. Double-click 'OpenSchool' on the desktop, or 'Start OpenSchool' in this folder." -ForegroundColor Green
exit 0
