#!/usr/bin/env pwsh
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'lg_codex_models.ps1')
if (-not (Get-Command Get-CodexModelCatalog -ErrorAction SilentlyContinue)) { throw 'FAIL: Codex model/list discovery is missing' }
$scratch = Join-Path $env:LOCALAPPDATA ('hermes/cache/scratch/codex-catalog-test-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $scratch | Out-Null
$fixture = Join-Path $PSScriptRoot 'fixtures/codex_catalog.ps1'
$oldMode = $env:LG_CODEX_CATALOG_TEST_MODE
$oldPidPath = $env:LG_CODEX_CATALOG_TEST_PID
try {
    $env:LG_CODEX_CATALOG_TEST_PID = Join-Path $scratch 'pid.txt'
    foreach ($mode in @('pages', 'invalid', 'cycle', 'timeout')) {
        $env:LG_CODEX_CATALOG_TEST_MODE = $mode
        $errorMessage = ''
        try {
            $models = @(Get-CodexModelCatalog -CodexPath $fixture -WorkingDirectory $scratch -TimeoutMilliseconds 2000)
        } catch { $errorMessage = $_.Exception.Message }
        if ($mode -eq 'pages') {
            if ($errorMessage -or ($models.model -join ',') -ne 'gpt-8-luna,gpt-9-luna') { throw "FAIL: pagination: $errorMessage" }
        } else {
            if (-not $errorMessage) { throw "FAIL: $mode must stop with a bounded error" }
            if ($mode -eq 'timeout' -and $errorMessage -notmatch 'timed out') { throw "FAIL: timeout: $errorMessage" }
        }
        if (Test-Path -LiteralPath $env:LG_CODEX_CATALOG_TEST_PID) {
            $childId = [int](Get-Content -LiteralPath $env:LG_CODEX_CATALOG_TEST_PID -Raw)
            if (Get-Process -Id $childId -ErrorAction SilentlyContinue) { throw "FAIL: leaked catalog process $childId" }
            Remove-Item -LiteralPath $env:LG_CODEX_CATALOG_TEST_PID
        }
        Write-Output "PASS: catalog $mode; child exited"
    }
} finally {
    $env:LG_CODEX_CATALOG_TEST_MODE = $oldMode
    $env:LG_CODEX_CATALOG_TEST_PID = $oldPidPath
    Remove-Item -LiteralPath $scratch -Force -Recurse
}
