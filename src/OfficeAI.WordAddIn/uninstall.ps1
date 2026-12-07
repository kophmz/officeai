# Remove everything install.ps1 wrote.
#
# Usage:
#   uninstall.ps1            # HKLM CLSIDs + ProgId + per-user Addins key

$ErrorActionPreference = 'Stop'

$isAdmin = ([Security.Principal.WindowsPrincipal] `
    [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole( `
    [Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) { throw 'uninstall.ps1 needs an elevated shell (removes HKLM CLSID keys)' }

$progId = 'OfficeAI.WordAddIn'
$guids = @('{7A2E4C6B-1D3F-4A8E-9B2C-5D6E7F8A9B01}', '{8B3F5D7C-2E40-4B9F-8C3D-6E7F8A9B0C12}')

foreach ($guid in $guids) {
    $key = "HKLM:\Software\Classes\CLSID\$guid"
    if (Test-Path $key) { Remove-Item -Path $key -Recurse -Force; Write-Output "removed $key" }
}

$progKey = "HKLM:\Software\Classes\$progId"
if (Test-Path $progKey) { Remove-Item -Path $progKey -Recurse -Force; Write-Output "removed $progKey" }

$addinKey = "HKCU:\Software\Microsoft\Office\Word\Addins\$progId"
if (Test-Path $addinKey) { Remove-Item -Path $addinKey -Recurse -Force; Write-Output "removed $addinKey" }

Write-Output "UNINSTALLED $progId"
