param(
    [Parameter(Mandatory = $true)] [string] $InputXlsx,
    [string] $OutputDirectory = (Join-Path $env:TEMP 'ndt-lua-smoke')
)
$ErrorActionPreference = 'Stop'
$scanner = Join-Path $PSScriptRoot '..\..\NumDesTools.Scanner\bin\Debug\net9.0-windows\NumDesTools.Scanner.exe'
if (-not (Test-Path -LiteralPath $scanner)) { throw "Scanner not found: $scanner" }
& $scanner '--export-lua' ([IO.Path]::GetFullPath($InputXlsx)) ([IO.Path]::GetFullPath($OutputDirectory))
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
$out = Join-Path ([IO.Path]::GetFullPath($OutputDirectory)) (([IO.Path]::GetFileNameWithoutExtension($InputXlsx)) + '.lua.txt')
if (-not (Test-Path -LiteralPath $out)) { throw "Expected output not found: $out" }
Write-Output $out
