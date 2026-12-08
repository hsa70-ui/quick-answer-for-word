# Quick Answer for Word - remove what setup.ps1 put on this PC.
#
#   powershell -NoProfile -ExecutionPolicy RemoteSigned -File uninstall.ps1
#
# Removes: the running helper, the sign-in shortcut, and the Word catalog entry that points
# at this folder. Leaves: this folder, your sources and subjects, and your Claude sign-in.
# Add -RemoveCertificate to also remove the https://localhost certificate (do not use it if
# you develop other Office add-ins on this PC).
param([switch]$RemoveCertificate)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
Set-Location $root

$helperScript = Join-Path $root 'tools\helper.ps1'
& powershell -NoProfile -ExecutionPolicy RemoteSigned -File $helperScript -Action stop
& powershell -NoProfile -ExecutionPolicy RemoteSigned -File $helperScript -Action uninstall

$base = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs'
$catalogDir = (Join-Path $root 'catalog').ToLower()
$removed = 0
foreach ($k in @(Get-ChildItem $base -ErrorAction SilentlyContinue)) {
  $url = [string](Get-ItemProperty $k.PSPath -ErrorAction SilentlyContinue).Url
  if (-not $url) { continue }
  # \\localhost\C$\path\catalog  ->  c:\path\catalog
  $asLocal = ($url -replace '^\\\\localhost\\([A-Za-z])\$\\', '$1:\').ToLower()
  if ($asLocal -eq $catalogDir -or ($env:QA_CATALOG_UNC -and $url -eq $env:QA_CATALOG_UNC.TrimEnd('\'))) {
    Remove-Item $k.PSPath -Recurse -Force
    $removed++
  }
}
if ($removed) { "Removed the Word catalog entry. The Answer button disappears the next time Word starts." }
else { 'No Word catalog entry for this folder was found.' }

if ($RemoveCertificate) {
  & npx --no-install office-addin-dev-certs uninstall
}

''
'Done. Delete this folder to remove the rest.'
