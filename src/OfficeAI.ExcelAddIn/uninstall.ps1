# Remove the OfficeAI Excel add-in registration for the CURRENT USER.
# Only deletes the key install.ps1 created; nothing else is touched.

$ErrorActionPreference = 'Stop'

$progId = 'OfficeAI.ExcelAddIn'
$key = "HKCU:\Software\Microsoft\Office\Excel\Addins\$progId"

if (Test-Path $key) {
    Remove-Item -Path $key -Recurse -Force
    Write-Output "REMOVED $progId"
} else {
    Write-Output "NOT REGISTERED $progId"
}

Write-Output "Restart Excel for the change to take effect."
