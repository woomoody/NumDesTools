#!/usr/bin/env pwsh
$ErrorActionPreference = 'Stop'

$scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'ai_commit.ps1'
$text = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8

if ($text -notmatch '\$env:LITELLM_API_KEY') {
    throw 'ai_commit.ps1 must read LITELLM_API_KEY'
}
if ($text -match 'ANTHROPIC_AUTH_TOKEN|settings\.json|claudeSettings') {
    throw 'ai_commit.ps1 must not read Claude token fallbacks'
}
Write-Output 'AI commit contract passed.'
