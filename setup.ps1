# Quick Answer for Word - one-step setup for this PC.
#
#   powershell -NoProfile -ExecutionPolicy RemoteSigned -File setup.ps1
#
# Safe to run again: every step checks what is already done. Nothing here needs
# administrator rights. What it changes on this PC (and uninstall.ps1 undoes):
#   - installs the Node packages into this folder
#   - creates a security certificate for https://localhost and trusts it for your
#     Windows account (Windows shows one confirmation prompt: choose Yes)
#   - tells Word that the "catalog" folder in this project is a trusted add-in catalog
#     (one key under HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs)
#   - puts a shortcut in your Startup folder so the helper starts when you sign in
#   - starts the helper now (no window; log in data\helper.log)
#
# Options:
#   -NoAutostart   do not start the helper at sign-in
#   -Mock          do not check the Claude sign-in (for trying the Word side with canned answers;
#                  also put MOCK=1 in .env)
param(
  [switch]$NoAutostart,
  [switch]$Mock
)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
Set-Location $root

$problems = New-Object System.Collections.Generic.List[string]
$todo = New-Object System.Collections.Generic.List[string]
function Step($text) { Write-Host ""; Write-Host "== $text" -ForegroundColor Cyan }
function Ok($text) { Write-Host "   ok: $text" -ForegroundColor Green }
function Note($text) { Write-Host "   $text" }
function Problem($text) { Write-Host "   PROBLEM: $text" -ForegroundColor Yellow; $problems.Add($text) }

# --- 1. Requirements --------------------------------------------------------
Step '1/7 Checking what this PC has'
if ($env:OS -ne 'Windows_NT') { throw 'This tool only works on Windows with desktop Word.' }

$node = Get-Command node -ErrorAction SilentlyContinue
if (-not $node) { throw 'Node.js is not installed. Install the LTS version from https://nodejs.org (version 20.12 or newer), then run this script again.' }
$nodeVersion = (& node -v).TrimStart('v')
$parts = $nodeVersion.Split('.')
if ([int]$parts[0] -lt 20 -or ([int]$parts[0] -eq 20 -and [int]$parts[1] -lt 12)) {
  throw "Node.js $nodeVersion is too old. Version 20.12 or newer is needed (https://nodejs.org)."
}
Ok "Node.js $nodeVersion"
if (-not (Get-Command npm -ErrorAction SilentlyContinue)) { throw 'npm was not found. Reinstall Node.js from https://nodejs.org.' }

$wordPath = $null
foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe', 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe') {
  $v = (Get-ItemProperty $k -ErrorAction SilentlyContinue).'(default)'
  if ($v) { $wordPath = $v; break }
}
if ($wordPath -and (Test-Path $wordPath)) {
  $wordVersion = (Get-Item $wordPath).VersionInfo.ProductVersion
  Ok "Word $wordVersion"
  if ($wordVersion -notmatch '^16\.') { Problem "Word $wordVersion was found. This add-in needs the Microsoft 365 / Office 2021+ desktop Word (version 16)." }
} else {
  Problem 'Desktop Word was not found. The add-in needs the desktop version of Word (Microsoft 365).'
}

# --- 2. Packages ------------------------------------------------------------
Step '2/7 Installing the packages (first time takes a few minutes)'
$needInstall = -not (Test-Path (Join-Path $root 'node_modules\express')) -or -not (Test-Path (Join-Path $root 'node_modules\@anthropic-ai\claude-agent-sdk'))
if ($needInstall) {
  & npm install --no-fund --no-audit
  if ($LASTEXITCODE -ne 0) { throw 'npm install failed. Check your internet connection and run this script again.' }
}
Ok 'packages are installed'

# --- 3. Certificate ---------------------------------------------------------
Step '3/7 Certificate for https://localhost'
$certFile = Join-Path $env:USERPROFILE '.office-addin-dev-certs\localhost.crt'
$trusted = $false
try {
  $trusted = @(Get-ChildItem Cert:\CurrentUser\Root | Where-Object { $_.Subject -like '*Developer CA for Microsoft Office Add-ins*' }).Count -gt 0
} catch { $trusted = $false }
if ((Test-Path $certFile) -and $trusted) {
  Ok 'certificate already installed and trusted'
} else {
  Note 'Windows will ask whether to install a certificate for "Developer CA for Microsoft Office Add-ins". Choose Yes.'
  Note 'Word refuses to load add-ins from https://localhost without it.'
  & npx --no-install office-addin-dev-certs install
  if ($LASTEXITCODE -ne 0 -or -not (Test-Path $certFile)) { Problem 'The certificate was not installed. Run "npm run certs" and choose Yes when Windows asks.' }
  else { Ok 'certificate installed' }
}

# --- 4. Word add-in catalog --------------------------------------------------
Step '4/7 Registering the add-in with Word'
& npm run catalog --silent | Out-Null
$catalogDir = Join-Path $root 'catalog'
if (-not (Test-Path (Join-Path $catalogDir 'manifest.xml'))) { throw 'catalog\manifest.xml was not created.' }

$unc = $null
if ($env:QA_CATALOG_UNC) {
  # Set this to a \\computer\share address of the catalog folder if the default below
  # is not reachable on this PC.
  $unc = $env:QA_CATALOG_UNC.TrimEnd('\')
} elseif ($catalogDir -match '^([A-Za-z]):\\(.*)$') {
  # Word only accepts a network address for a catalog. Windows' built-in drive share
  # (C$ and so on) reaches this folder for members of the Administrators group without
  # creating a new share.
  $unc = '\\localhost\' + $Matches[1] + '$\' + $Matches[2]
} elseif ($catalogDir -like '\\*') {
  $unc = $catalogDir
}
$catalogOk = $false
if ($unc -and (Test-Path (Join-Path $unc 'manifest.xml'))) {
  $catalogOk = $true
} else {
  Problem ("Word needs a network address for the catalog folder, and $unc is not reachable (this Windows account is probably not an administrator). " +
    'Fix: share the "catalog" folder (right-click it > Properties > Sharing > Share), set the environment variable QA_CATALOG_UNC to its \\computer\share address, and run this script again.')
}
if ($catalogOk) {
  $base = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs'
  if (-not (Test-Path $base)) { New-Item -Path $base -Force | Out-Null }
  $existing = Get-ChildItem $base -ErrorAction SilentlyContinue | Where-Object { (Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue).Url -eq $unc }
  if ($existing) {
    Ok 'catalog already registered with Word'
  } else {
    $id = '{' + [guid]::NewGuid().ToString() + '}'
    $key = Join-Path $base $id
    New-Item -Path $key -Force | Out-Null
    Set-ItemProperty $key -Name Id -Value $id
    Set-ItemProperty $key -Name Url -Value $unc
    New-ItemProperty $key -Name Flags -Value 1 -PropertyType DWord -Force | Out-Null
    Ok "catalog registered: $unc"
  }
}

# --- 5. Claude sign-in ------------------------------------------------------
Step '5/7 Claude sign-in'
$claudeExe = Join-Path $root 'node_modules\@anthropic-ai\claude-agent-sdk-win32-x64\claude.exe'
$loginCommand = '& "' + $claudeExe + '" auth login'
if ($Mock) {
  Note 'skipped (-Mock). Put MOCK=1 in .env to get canned answers without a sign-in.'
} elseif (-not (Test-Path $claudeExe)) {
  Problem 'The Claude Code program that comes with the packages was not found (node_modules\@anthropic-ai\claude-agent-sdk-win32-x64\claude.exe). Run "npm install" again.'
} else {
  $signedIn = $false
  try {
    # Do not let variables from a surrounding Claude Code session point at another profile.
    $saved = @{}
    foreach ($n in 'CLAUDE_CONFIG_DIR', 'CLAUDECODE', 'CLAUDE_CODE_ENTRYPOINT', 'ANTHROPIC_API_KEY', 'ANTHROPIC_AUTH_TOKEN') { $saved[$n] = [Environment]::GetEnvironmentVariable($n); [Environment]::SetEnvironmentVariable($n, $null) }
    $raw = (& $claudeExe auth status 2>$null | Out-String)
    foreach ($n in $saved.Keys) { [Environment]::SetEnvironmentVariable($n, $saved[$n]) }
    $status = $raw | ConvertFrom-Json
    $signedIn = [bool]$status.loggedIn
    if ($signedIn) {
      Ok ("signed in to Claude (" + $status.authMethod + ", plan " + $status.subscriptionType + ")")
      if ($status.authMethod -ne 'claude.ai') { Note 'Note: this sign-in is not a claude.ai subscription, so usage may be billed differently.' }
    }
  } catch { $signedIn = $false }
  if (-not $signedIn) {
    Problem 'Not signed in to Claude on this PC yet.'
    $todo.Add("Sign in to Claude (opens your browser; use your own Claude account): $loginCommand")
  }
}

# --- 6. Helper --------------------------------------------------------------
Step '6/7 Starting the helper'
$helperScript = Join-Path $root 'tools\helper.ps1'
if (-not $NoAutostart) {
  & powershell -NoProfile -ExecutionPolicy RemoteSigned -File $helperScript -Action install | ForEach-Object { Note $_ }
}
& powershell -NoProfile -ExecutionPolicy RemoteSigned -File $helperScript -Action stop | Out-Null
& powershell -NoProfile -ExecutionPolicy RemoteSigned -File $helperScript -Action start | ForEach-Object { Note $_ }
$healthy = $false
try {
  $r = Invoke-WebRequest -Uri 'https://localhost:3000/api/health' -UseBasicParsing -TimeoutSec 8
  $healthy = $r.StatusCode -eq 200
  if ($healthy) { Ok ("helper answers on https://localhost:3000  " + $r.Content) }
} catch { $healthy = $false }
if (-not $healthy) { Problem 'The helper is not answering on https://localhost:3000. Look at data\helper.log. A common cause is another program already using port 3000.' }

# --- 7. What is left ---------------------------------------------------------
Step '7/7 Steps in Word (these cannot be scripted)'
$todo.Add('Close every Word window, then open Word again (Word only reads the catalog list when it starts).')
$todo.Add('In Word: Home tab > Add-ins > More Add-ins > SHARED FOLDER > Quick Answer > Add. An "Answer" button appears on the Home tab.')
$todo.Add('Right-click the Answer button > "Add to Quick Access Toolbar". Press Alt to see its number: Alt+that number is the keyboard shortcut.')
$todo.Add('Try it: type a question, leave the cursor in it, click Answer. The answer appears under the question in about 10 seconds.')
$i = 0
foreach ($t in $todo) { $i++; Write-Host ("   {0}. {1}" -f $i, $t) }

Write-Host ""
if ($problems.Count -eq 0) {
  Write-Host 'Setup finished. Do the steps above in Word.' -ForegroundColor Green
  exit 0
} else {
  Write-Host ("Setup finished with {0} problem(s) to fix:" -f $problems.Count) -ForegroundColor Yellow
  foreach ($p in $problems) { Write-Host "   - $p" -ForegroundColor Yellow }
  exit 2
}
