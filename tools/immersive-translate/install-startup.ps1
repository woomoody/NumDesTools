# Optional: register the companion at current-user sign-in. No admin rights.
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$pythonw = Join-Path $root '.venv\Scripts\pythonw.exe'
$launcher = Join-Path $root 'launch.pyw'
if (-not (Test-Path $pythonw) -or -not (Test-Path $launcher)) {
    throw 'Run start.cmd once to prepare the project before enabling auto-start.'
}
$runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$name = 'ImmersiveTranslateLocal'
$value = '"' + $pythonw + '" "' + $launcher + '"'
New-Item -Path $runKey -Force | Out-Null
$existing = (Get-ItemProperty -Path $runKey -Name $name -ErrorAction SilentlyContinue).$name
if ($existing -and $existing -ne $value) {
    throw 'An auto-start entry with this name already exists and points elsewhere; not replacing it.'
}
New-ItemProperty -Path $runKey -Name $name -PropertyType String -Value $value -Force | Out-Null
if ((Get-ItemPropertyValue -Path $runKey -Name $name) -ne $value) {
    throw 'Could not verify the registered auto-start entry.'
}
Write-Host 'Auto-start registered for this Windows user; no running process was changed.'
