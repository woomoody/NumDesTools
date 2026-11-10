#!/usr/bin/env pwsh
$ErrorActionPreference = 'Stop'
$helper = Join-Path (Split-Path -Parent $PSScriptRoot) 'lg_codex_models.ps1'
if (Test-Path -LiteralPath $helper) { . $helper }
if (-not (Get-Command Select-CodexLunaModels -ErrorAction SilentlyContinue)) {
    throw 'FAIL: dynamic Codex Luna candidate selection is missing'
}
function Assert-Equal($actual, $expected, [string]$message) {
    if (($actual -join '|') -cne ($expected -join '|')) {
        throw "FAIL: $message; got [$($actual -join ', ')]"
    }
}
# Synthetic catalog fixtures: deliberately not a list of real production model IDs.
$catalog = @(
    @{ model = 'gpt-9.9-luna'; hidden = $false },
    @{ model = 'gpt-9.10-luna'; hidden = $false },
    @{ model = 'gpt-8-luna'; hidden = $false },
    @{ model = 'gpt-99-sol'; hidden = $false },
    @{ model = 'gpt-99-luna'; hidden = $true },
    @{ model = 'gpt-9.10-luna'; hidden = $false },
    @{ model = ' gpt-10-luna'; hidden = $false }
)
Assert-Equal @(Select-CodexLunaModels -Models $catalog) @('gpt-9.10-luna', 'gpt-9.9-luna', 'gpt-8-luna') 'filter, numeric version order, deduplicate, preserve exact IDs'
Assert-Equal @(Select-CodexLunaModels -Models $catalog -PreferredModel 'gpt-8-luna') @('gpt-8-luna', 'gpt-9.10-luna', 'gpt-9.9-luna') 'keep last successful Luna first'
Assert-Equal @(Select-CodexLunaModels -Models $catalog -PreferredModel 'gpt-7-luna') @('gpt-9.10-luna', 'gpt-9.9-luna', 'gpt-8-luna') 'retired model absent from catalog is not retried'
$catalog += @{ model = 'gpt-10-luna'; hidden = $false }
Assert-Equal @(Select-CodexLunaModels -Models $catalog -PreferredModel 'gpt-8-luna') @('gpt-8-luna', 'gpt-10-luna', 'gpt-9.10-luna', 'gpt-9.9-luna') 'new catalog model joins candidates without source edits'
Assert-Equal @(Select-CodexLunaModels -Models @(@{ model = 'gpt-99-sol'; hidden = $false })) @() 'never silently select an expensive non-Luna model'
Write-Output 'Codex Luna candidate tests passed (5 cases).'

foreach ($name in @('Get-CodexLunaPreference', 'Set-CodexLunaPreference', 'Get-CodexFailureKind')) {
    if (-not (Get-Command $name -ErrorAction SilentlyContinue)) { throw "FAIL: $name is missing" }
}
Assert-Equal (Get-CodexFailureKind '401 Unauthorized; model unavailable') 'auth' 'auth takes priority over model fallback'
Assert-Equal (Get-CodexFailureKind "The 'gpt-8-luna' model is not supported when using Codex with a ChatGPT account.") 'model' 'retired model is distinct from auth'
Assert-Equal (Get-CodexFailureKind '{"code":"model_not_found"}') 'model' 'structured model error'
Assert-Equal (Get-CodexFailureKind 'connection timed out') 'other' 'network failure is not a reason to change model'
Assert-Equal (Get-CodexFailureKind '429 usage limit reached') 'other' 'quota failure does not rotate models'
Write-Output 'Codex failure classification tests passed (5 cases).'
$scratch = Join-Path $env:LOCALAPPDATA ('hermes/cache/scratch/codex-model-state-test-' + [guid]::NewGuid().ToString('N'))
$statePath = Join-Path $scratch 'state.json'
try {
    Assert-Equal (Get-CodexLunaPreference -StatePath $statePath -CodexHome 'test-home') '' 'missing state is safe'
    Set-CodexLunaPreference -StatePath $statePath -CodexHome 'test-home' -Model 'gpt-8-luna' -Models @('gpt-8-luna', 'gpt-9.10-luna')
    Assert-Equal (Get-CodexLunaPreference -StatePath $statePath -CodexHome 'test-home') 'gpt-8-luna' 'successful model round-trips'
    Assert-Equal (Get-CodexLunaPreference -StatePath $statePath -CodexHome 'other-home') '' 'do not reuse a different Codex home preference'
    Set-Content -LiteralPath $statePath -Value 'invalid json'
    Assert-Equal (Get-CodexLunaPreference -StatePath $statePath -CodexHome 'test-home') '' 'damaged state does not prevent rediscovery'
    if (@(Get-ChildItem -LiteralPath $scratch -Filter '*.tmp').Count) { throw 'FAIL: temporary state files leaked' }
    Write-Output 'Codex preference tests passed (5 cases).'
} finally {
    if (Test-Path -LiteralPath $scratch) { Remove-Item -LiteralPath $scratch -Recurse -Force }
}
