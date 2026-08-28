param()
$ErrorActionPreference = 'Stop'
$repo = (Get-Location).Path
$tui = Join-Path $PSScriptRoot '..\lazyexport\target\release\lazyexport-tui.exe'
if (-not (Test-Path -LiteralPath $tui)) {
    $tui = Join-Path $PSScriptRoot '..\lazyexport\target\debug\lazyexport-tui.exe'
}
if (-not (Test-Path -LiteralPath $tui)) {
    Write-Error "找不到 lazyexport-tui，请先构建 tools/lazyexport。"
    exit 1
}
& $tui $repo
exit $LASTEXITCODE
