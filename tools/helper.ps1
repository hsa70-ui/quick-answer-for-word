# Manage the Quick Answer helper as a hidden background program.
#   -Action start      start it now, with no window (output in data\helper.log)
#   -Action stop       stop it (and its launcher, so it is not started again)
#   -Action status     say whether it is running
#   -Action install    start it automatically when you sign in to Windows
#   -Action uninstall  remove that
# Nothing here needs administrator rights: "install" only puts a shortcut in your own
# Startup folder.
param(
  [Parameter(Mandatory = $true)]
  [ValidateSet('start', 'stop', 'status', 'install', 'uninstall')]
  [string]$Action
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$launcher = Join-Path $PSScriptRoot 'start-helper.vbs'
$shortcut = Join-Path ([Environment]::GetFolderPath('Startup')) 'Quick Answer helper.lnk'
$wscript = Join-Path $env:SystemRoot 'System32\wscript.exe'

function Get-Port {
  $port = 3000
  $envFile = Join-Path $root '.env'
  if (Test-Path $envFile) {
    $m = Select-String -Path $envFile -Pattern '^\s*PORT\s*=\s*(\d+)' | Select-Object -First 1
    if ($m) { $port = [int]$m.Matches[0].Groups[1].Value }
  }
  $port
}

function Get-Launchers {
  @(Get-CimInstance Win32_Process -Filter "Name='wscript.exe'" |
    Where-Object { $_.CommandLine -and $_.CommandLine -like "*$launcher*" })
}

function Get-HelperProcessIds {
  $conn = @(Get-NetTCPConnection -LocalPort (Get-Port) -State Listen -ErrorAction SilentlyContinue)
  $ids = @($conn | Select-Object -ExpandProperty OwningProcess -Unique)
  # Only a node process running this project's server counts as "the helper".
  @($ids | Where-Object {
      $p = Get-CimInstance Win32_Process -Filter "ProcessId=$_" -ErrorAction SilentlyContinue
      $p -and $p.Name -eq 'node.exe' -and $p.CommandLine -match 'server[\\/]index\.js'
    })
}

function Test-Healthy {
  try {
    $r = Invoke-WebRequest -Uri ("https://localhost:{0}/api/health" -f (Get-Port)) -UseBasicParsing -TimeoutSec 4
    return $r.StatusCode -eq 200
  } catch { return $false }
}

switch ($Action) {
  'start' {
    if (Test-Healthy) { 'The helper is already running.'; break }
    Start-Process -FilePath $wscript -ArgumentList ('"{0}"' -f $launcher) -WorkingDirectory $root
    foreach ($i in 1..20) { if (Test-Healthy) { break }; Start-Sleep -Seconds 1 }
    if (Test-Healthy) { 'The helper is running (no window). Log: data\helper.log' }
    else { 'The helper did not start. See data\helper.log'; exit 1 }
  }
  'stop' {
    $launchers = Get-Launchers
    foreach ($l in $launchers) { Stop-Process -Id $l.ProcessId -Force -ErrorAction SilentlyContinue }
    $ids = Get-HelperProcessIds
    foreach ($id in $ids) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
    if ($ids.Count -or $launchers.Count) { 'The helper is stopped.' } else { 'The helper was not running.' }
  }
  'status' {
    if (Test-Healthy) { 'Running.' } else { 'Not running.' }
    if (Test-Path $shortcut) { 'Starts automatically at sign-in: yes' } else { 'Starts automatically at sign-in: no' }
  }
  'install' {
    $sh = New-Object -ComObject WScript.Shell
    $lnk = $sh.CreateShortcut($shortcut)
    $lnk.TargetPath = $wscript
    $lnk.Arguments = '"{0}"' -f $launcher
    $lnk.WorkingDirectory = $root
    $lnk.Description = 'Starts the Quick Answer helper for Word'
    $lnk.Save()
    "The helper will now start when you sign in to Windows."
    "Shortcut: $shortcut"
  }
  'uninstall' {
    if (Test-Path $shortcut) { Remove-Item $shortcut -Force; 'Removed. The helper no longer starts at sign-in.' }
    else { 'There was no sign-in shortcut.' }
  }
}
