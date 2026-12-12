#!/usr/bin/env pwsh
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'lg_codex_models.ps1')
$tokens = $null; $errors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'ai_commit.ps1'), [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw 'AI commit source must parse' }
$function = $ast.Find({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-CodexAiCommitMessage' }, $true)
. ([scriptblock]::Create($function.Extent.Text))

# Inject catalog and execution seams; never contact a model or commit in this test.
function Get-Command { [CmdletBinding()] param([string]$Name) [pscustomobject]@{ Source = 'offline-fixture-codex' } }
function Get-CodexModelCatalog { param($CodexPath, $WorkingDirectory) $script:models }
function Invoke-CodexCommitAttempt {
    param([string]$CodexPath, [string[]]$CodexArgs, [string]$Prompt, [int]$TimeoutSeconds = 30)
    $index = [array]::IndexOf($CodexArgs, '--model')
    if ($index -lt 0) { throw 'FAIL: exec must explicitly select a catalog model' }
    $model = $CodexArgs[$index + 1]
    $script:attempts.Add($model)
    switch ($script:mode) {
        'auth' { return @{ exitCode = 1; output = '401 Unauthorized' } }
        'network' { return @{ exitCode = 1; output = 'connection timed out' } }
        'timeout' {
            if ($model -eq 'gpt-8-luna') { return @{ exitCode = 124; output = 'Codex request timed out after 30s.' } }
        }
        'all-removed' { return @{ exitCode = 1; output = 'model_not_found' } }
        'removed' {
            if ($model -eq 'gpt-8-luna') { return @{ exitCode = 1; output = "The '$model' model is not supported when using Codex with a ChatGPT account." } }
        }
    }
    $outputFile = $CodexArgs[[array]::IndexOf($CodexArgs, '--output-last-message') + 1]
    $message = if ($script:mode -eq 'format') { 'Not a structured title' } else { '【AI生成】fix【Luna测试】验证自动切换' }
    [IO.File]::WriteAllText($outputFile, $message, [Text.UTF8Encoding]::new($false))
    return @{ exitCode = 0; output = '' }
}
function Assert-True([bool]$Condition, [string]$Message) { if (-not $Condition) { throw "FAIL: $Message" } }
function Reset-Case([string]$Mode) {
    $script:mode = $Mode
    $script:attempts = [Collections.Generic.List[string]]::new()
    $script:models = @(@{model='gpt-8-luna'; hidden=$false}, @{model='gpt-9-luna'; hidden=$false})
    Set-CodexLunaPreference -StatePath $statePath -CodexHome $env:CODEX_HOME -Model 'gpt-8-luna' -Models @('gpt-8-luna')
}
$scratch = Join-Path $env:LOCALAPPDATA ('hermes/cache/scratch/codex-fallback-test-' + [guid]::NewGuid().ToString('N'))
$statePath = Join-Path $scratch 'state.json'
$oldCodexHome = $env:CODEX_HOME
$oldTemp = $env:TEMP
try {
    New-Item -ItemType Directory -Path $scratch | Out-Null
    $env:CODEX_HOME = Join-Path $scratch 'codex-home'
    $env:TEMP = $scratch
    Reset-Case 'removed'
    $result = Get-CodexAiCommitMessage -prompt 'fixture diff' -StatePath $statePath
    Assert-True ($result.ok -and $result -is [hashtable]) 'unsupported old model must switch to a discovered new Luna'
    Assert-True (($script:attempts -join ',') -eq 'gpt-8-luna,gpt-9-luna') 'try old model once, then new model'
    Assert-True ($result.model -match 'gpt-9-luna') 'report the actual successful model'
    Assert-True ((Get-CodexLunaPreference -StatePath $statePath -CodexHome $env:CODEX_HOME) -eq 'gpt-9-luna') 'remember the replacement'
    Write-Output 'PASS: unavailable old Luna switches to newly discovered Luna and remembers success'

    Reset-Case 'success'
    $result = Get-CodexAiCommitMessage -prompt 'fixture diff' -StatePath $statePath
    Assert-True ($result.ok -and ($script:attempts -join ',') -eq 'gpt-8-luna') 'do not force-upgrade a still-working model'
    Write-Output 'PASS: working last-successful model remains preferred'

    Reset-Case 'success'
    $script:models = @(@{model='gpt-10-luna'; hidden=$false})
    $result = Get-CodexAiCommitMessage -prompt 'fixture diff' -StatePath $statePath
    Assert-True ($result.ok -and ($script:attempts -join ',') -eq 'gpt-10-luna') 'automatically pick a new model when old one disappears'
    Write-Output 'PASS: new model absent from source is discovered automatically'

    foreach ($mode in @('auth', 'network', 'timeout', 'format', 'all-removed')) {
        Reset-Case $mode
        $result = Get-CodexAiCommitMessage -prompt 'fixture diff' -StatePath $statePath
        if ($mode -eq 'timeout') {
            Assert-True ($result.ok -and ($script:attempts -join ',') -eq 'gpt-8-luna,gpt-9-luna') 'timeout must fall through to the next Luna'
            Assert-True ($result.model -match 'gpt-9-luna') 'timeout fallback must report the successful model'
            Write-Output 'PASS: timeout switches to the next Luna instead of reporting auth failure'
            continue
        }
        Assert-True (-not $result.ok) "$mode must fail without producing a commit message"
        $expected = if ($mode -eq 'auth') { 'gpt-8-luna' } elseif ($mode -eq 'all-removed') { 'gpt-8-luna,gpt-9-luna' } else { 'gpt-8-luna,gpt-8-luna' }
        Assert-True (($script:attempts -join ',') -eq $expected) "$mode retry bounds and model-switch policy"
        Assert-True ((Get-CodexLunaPreference -StatePath $statePath -CodexHome $env:CODEX_HOME) -eq 'gpt-8-luna') "$mode must not record a failed replacement"
        if ($mode -eq 'auth') { Assert-True (($result.diag -join ' ') -match 'codex login') 'auth failure includes login guidance' }
        Write-Output "PASS: $mode does not cause unbounded retries or false success"
    }
    Reset-Case 'success'
    $script:models = @(@{model='gpt-10-sol'; hidden=$false})
    $result = Get-CodexAiCommitMessage -prompt 'fixture diff' -StatePath $statePath
    Assert-True (-not $result.ok -and $script:attempts.Count -eq 0) 'no available Luna must not silently use a default premium model'
    Assert-True (@(Get-ChildItem -LiteralPath $scratch -Directory -Filter 'lazygit-codex-*').Count -eq 0) 'scratch workspaces cleaned'
    Write-Output 'PASS: empty Luna catalog fails safely and temporary workspaces are cleaned'
} finally {
    $env:CODEX_HOME = $oldCodexHome
    $env:TEMP = $oldTemp
    Remove-Item -LiteralPath $scratch -Recurse -Force
}
