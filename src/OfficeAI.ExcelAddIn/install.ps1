# Make OfficeAI load automatically every time Excel starts (current user only).
#
# WHY NOT the obvious registry routes:
#   * "...\Excel\Addins\<name>" with a "Manifest" value -> Excel ignores it for .xll
#     (that shape is for COM add-ins, not XLL add-ins)
#   * "...\Excel\Options\OPEN" = /R "<xll>"           -> we tested it: Excel lists the
#     add-in as Installed=True but never actually runs it (UDF = #NAME?, no log)
#   * Application.AddIns.Add(...)                     -> "the Add method of the AddIns
#     class failed" on this Office Home build
#   * copying the xll into XLSTART                    -> Excel tries to open the .pdb
#     files as documents and the add-in still does not load
#
# WHAT WORKS (verified on this machine): a tiny .xlam placed in XLSTART whose
# Workbook_Open calls Application.RegisterXLL. XLSTART is opened by Excel on every
# start, the macro then registers the xll, and the pane appears.
#
# Usage:
#   powershell -ExecutionPolicy Bypass -File install.ps1
#   powershell -ExecutionPolicy Bypass -File install.ps1 -Release
#   powershell -ExecutionPolicy Bypass -File install.ps1 -Uninstall

param(
    [switch]$Release,
    [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'

$startDir = Join-Path $env:APPDATA 'Microsoft\Excel\XLSTART'
$xlam = Join-Path $startDir 'OfficeAI.xlam'

if ($Uninstall) {
    if (Test-Path $xlam) {
        Remove-Item $xlam -Force
        Write-Output "REMOVED $xlam"
    } else {
        Write-Output 'NOT INSTALLED'
    }

    # clean leftovers from the registry attempts
    foreach ($ver in (Get-ChildItem 'HKCU:\Software\Microsoft\Office' -ErrorAction SilentlyContinue |
            Where-Object { $_.PSChildName -match '^\d+\.\d+$' })) {
        $opts = Join-Path $ver.PSPath 'Excel\Options'
        if (Test-Path $opts) {
            $props = Get-ItemProperty $opts -ErrorAction SilentlyContinue
            foreach ($name in $props.PSObject.Properties.Name) {
                if ($name -match '^OPEN\d*$' -and [string]$props.$name -like '*OfficeAI.ExcelAddIn*') {
                    Remove-ItemProperty -Path $opts -Name $name -Force
                    Write-Output "REMOVED  $($ver.PSChildName)\Options\$name"
                }
            }
        }
    }

    $stale = 'HKCU:\Software\Microsoft\Office\Excel\Addins\OfficeAI.ExcelAddIn'
    if (Test-Path $stale) { Remove-Item $stale -Recurse -Force; Write-Output "REMOVED  $stale" }

    Write-Output 'Restart Excel for the change to take effect.'
    return
}

$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$configuration = if ($Release) { 'Release' } else { 'Debug' }

# 两种布局都认：发布包里 excel\ 与本脚本同级；开发树里在 src\OfficeAI.ExcelAddIn\bin\<config>\net472。
$candidates = @(
    (Join-Path $here 'excel'),
    (Join-Path (Split-Path -Parent (Split-Path -Parent $here)) "src\OfficeAI.ExcelAddIn\bin\$configuration\net472")
)
$folder = $candidates | Where-Object { Test-Path (Join-Path $_ 'OfficeAI.ExcelAddIn-AddIn64.xll') } | Select-Object -First 1
if (-not $folder) {
    throw "xll not found in: $($candidates -join '  |  ')  (build it first: dotnet build src\OfficeAI.ExcelAddIn -c $configuration)"
}
$xll = Join-Path $folder 'OfficeAI.ExcelAddIn-AddIn64.xll'

# A lone xll cannot load: it needs these next to it.
$missing = @()
foreach ($name in @('OfficeAI.Core.dll', 'OfficeAI.Contracts.dll', 'Microsoft.Web.WebView2.Core.dll')) {
    if (-not (Test-Path (Join-Path $folder $name))) { $missing += $name }
}
if ($missing.Count -gt 0) { throw "xll folder is missing: $($missing -join ', ')" }

New-Item -ItemType Directory -Force -Path $startDir | Out-Null

# Writing VBA needs "Trust access to the VBA project object model". It is turned on
# only for the few seconds it takes to build the xlam, then restored.
$security = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
$previous = $null
if (Test-Path $security) { $previous = (Get-ItemProperty $security -ErrorAction SilentlyContinue).AccessVBOM }
New-ItemProperty -Path $security -Name 'AccessVBOM' -Value 1 -PropertyType DWord -Force | Out-Null

$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $wb = $excel.Workbooks.Add()
    $body = @"
Private Sub Workbook_Open()
    On Error Resume Next
    Application.RegisterXLL "$xll"
End Sub
"@
    $wb.VBProject.VBComponents('ThisWorkbook').CodeModule.AddFromString($body)

    if (Test-Path $xlam) { Remove-Item $xlam -Force }
    $wb.SaveAs($xlam, 55)   # 55 = xlOpenXMLAddIn (.xlam)
    $wb.Close($false)
}
finally {
    if ($excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
    if ($previous -ne $null) {
        New-ItemProperty -Path $security -Name 'AccessVBOM' -Value $previous -PropertyType DWord -Force | Out-Null
    } else {
        New-ItemProperty -Path $security -Name 'AccessVBOM' -Value 0 -PropertyType DWord -Force | Out-Null
    }
}

Write-Output "INSTALLED  $xlam"
Write-Output "  registers: $xll"
Write-Output ''
Write-Output 'Open Excel: the OfficeAI pane should appear on the right.'
Write-Output 'Check any cell with  =OA_INFO()'
Write-Output 'Undo: powershell -ExecutionPolicy Bypass -File install.ps1 -Uninstall'
