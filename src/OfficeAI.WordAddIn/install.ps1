# Register the OfficeAI Word add-in.
#
# Two hard facts, both measured on this machine (see docs/officeai-adr.md ADR-027):
#  1) HKCU\Software\Classes\CLSID is NOT enough for a managed COM class:
#     COM finds InprocServer32 there (proved: pointing it at a missing dll gives
#     0x8007007E), but mscoree reads Assembly/CodeBase from HKLM only, so
#     activation still fails with 0x80070002. Registration must go to HKLM.
#  2) regasm writes InprocServer32=mscoree.dll and CodeBase=file:///...; both fail
#     to activate here (0x80070002). Use the full System32\mscoree.dll path and a
#     plain local path for CodeBase.
#
# Requires an elevated shell. Uninstall with uninstall.ps1 (same folder).
#
# Usage:
#   install.ps1                          # registers bin\Debug\net472
#   install.ps1 -DllPath <path to dll>
#   install.ps1 -Fixed                    # copy to %LOCALAPPDATA%\OfficeAI\WordAddIn first
#
# -Fixed exists for the "move the project folder" case: the CLSID stores an
# absolute path, so if the dll moves the registration goes stale. Copying to a
# stable location once makes the registration survive repo moves.

param(
    [string]$DllPath = "",
    [switch]$Fixed
)

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $DllPath) {
    # 两种布局都认：发布包里 word\ 与本脚本同级；开发树里在 bin\<config>\net472。
    $candidates = @(
        (Join-Path $root 'word'),
        (Join-Path $root 'bin\Release\net472'),
        (Join-Path $root 'bin\Debug\net472')
    )
    $found = $candidates | Where-Object { Test-Path (Join-Path $_ 'OfficeAI.WordAddIn.dll') } | Select-Object -First 1
    if (-not $found) {
        throw "OfficeAI.WordAddIn.dll not found in: $($candidates -join '  |  ') - run 'dotnet build src/OfficeAI.WordAddIn' first"
    }
    $DllPath = Join-Path $found 'OfficeAI.WordAddIn.dll'
}
if (-not (Test-Path $DllPath)) { throw "missing $DllPath - run 'dotnet build src/OfficeAI.WordAddIn' first" }
$DllPath = (Resolve-Path $DllPath).Path

$isAdmin = ([Security.Principal.WindowsPrincipal] `
    [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole( `
    [Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) { throw 'install.ps1 needs an elevated shell (writes HKLM\Software\Classes\CLSID)' }

if ($Fixed) {
    $target = Join-Path $env:LOCALAPPDATA 'OfficeAI\WordAddIn'
    New-Item -ItemType Directory -Path $target -Force | Out-Null
    $srcDir = Split-Path -Parent $DllPath
    Copy-Item (Join-Path $srcDir '*.dll') $target -Force
    Copy-Item (Join-Path $srcDir '*.json') $target -Force -ErrorAction SilentlyContinue
    Copy-Item (Join-Path $srcDir 'web') $target -Recurse -Force -ErrorAction SilentlyContinue
    $DllPath = Join-Path $target 'OfficeAI.WordAddIn.dll'
    Write-Output "copied to $DllPath"
}

$asm = [System.Reflection.AssemblyName]::GetAssemblyName($DllPath).FullName
$mscoree = Join-Path $env:SystemRoot 'System32\mscoree.dll'
$runtime = 'v4.0.30319'
$progId = 'OfficeAI.WordAddIn'

# Two CLSIDs: the add-in itself, and the ActiveX control hosted in the CTP.
$classes = @(
    @{ Guid = '{7A2E4C6B-1D3F-4A8E-9B2C-5D6E7F8A9B01}'; Type = 'OfficeAI.WordAddIn.WordAddIn' },
    @{ Guid = '{8B3F5D7C-2E40-4B9F-8C3D-6E7F8A9B0C12}'; Type = 'OfficeAI.WordAddIn.WordPane' }
)

foreach ($c in $classes) {
    $key = "HKLM:\Software\Classes\CLSID\$($c.Guid)"
    Remove-Item -Path $key -Recurse -Force -ErrorAction SilentlyContinue

    New-Item -Path "$key\InprocServer32" -Force | Out-Null
    Set-Item -LiteralPath "$key\InprocServer32" -Value $mscoree
    New-ItemProperty -Path "$key\InprocServer32" -Name ThreadingModel -Value 'Both' -Force | Out-Null
    New-ItemProperty -Path "$key\InprocServer32" -Name Class -Value $c.Type -Force | Out-Null
    New-ItemProperty -Path "$key\InprocServer32" -Name Assembly -Value $asm -Force | Out-Null
    New-ItemProperty -Path "$key\InprocServer32" -Name RuntimeVersion -Value $runtime -Force | Out-Null
    New-ItemProperty -Path "$key\InprocServer32" -Name CodeBase -Value $DllPath -Force | Out-Null

    Set-Item -LiteralPath $key -Value $c.Type
    New-ItemProperty -Path $key -Name AppID -Value $c.Guid -Force | Out-Null
    Write-Output "CLSID $($c.Guid) -> $($c.Type)"
}

# ProgId -> CLSID (Word resolves the Addins key by ProgId)
$progKey = "HKLM:\Software\Classes\$progId"
New-Item -Path "$progKey\CLSID" -Force | Out-Null
Set-Item -LiteralPath "$progKey\CLSID" -Value $classes[0].Guid
Set-Item -LiteralPath $progKey -Value 'OfficeAI Word Add-in'

# Word discovers COM add-ins here; LoadBehavior=3 => load at startup and connect.
$addinKey = "HKCU:\Software\Microsoft\Office\Word\Addins\$progId"
New-Item -Path $addinKey -Force | Out-Null
New-ItemProperty -Path $addinKey -Name FriendlyName -Value 'OfficeAI' -Force | Out-Null
New-ItemProperty -Path $addinKey -Name Description -Value 'Word assistant (COM + WebView2 pane)' -Force | Out-Null
New-ItemProperty -Path $addinKey -Name LoadBehavior -Value 3 -PropertyType DWord -Force | Out-Null

Write-Output ""
Write-Output "INSTALLED $progId"
Write-Output "  assembly : $asm"
Write-Output "  codebase : $DllPath"
Write-Output "  addins   : $addinKey (LoadBehavior=3)"
Write-Output "Start Word to load it. To unload: uninstall.ps1"
