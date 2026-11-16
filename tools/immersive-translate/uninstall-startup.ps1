# Remove only this tool's current-user startup entry. Do not stop running processes.
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$expected = '"' + (Join-Path $root '.venv\Scripts\pythonw.exe') + '" "' + (Join-Path $root 'launch.pyw') + '"'
$runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$name = 'ImmersiveTranslateLocal'
$existing = (Get-ItemProperty -Path $runKey -Name $name -ErrorAction SilentlyContinue).$name
if ($existing -and $existing -ne $expected) {
    throw 'The auto-start entry points elsewhere; refusing to remove it.'
}
if ($existing) {
    Remove-ItemProperty -Path $runKey -Name $name
}
if ((Get-ItemProperty -Path $runKey -Name $name -ErrorAction SilentlyContinue).$name) {
    throw 'Could not verify auto-start removal.'
}
Write-Host 'This tool no longer starts at Windows sign-in.'
