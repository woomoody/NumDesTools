#!/usr/bin/env pwsh
$ErrorActionPreference = 'Stop'

$scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'ai_commit.ps1'
$text = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
$codexHelperPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'lg_codex_models.ps1'
$codexHelperText = Get-Content -LiteralPath $codexHelperPath -Raw -Encoding UTF8

if ($text -notmatch '\$env:LITELLM_API_KEY') {
    throw 'ai_commit.ps1 must read LITELLM_API_KEY'
}
if ($text -match 'ANTHROPIC_AUTH_TOKEN|settings\.json|claudeSettings') {
    throw 'ai_commit.ps1 must not read Claude token fallbacks'
}
# 失败时必须打印 AI 原始输出，便于定位格式问题（2026-09-04 报错排查）
if ($text -notmatch 'AI raw output') {
    throw 'ai_commit.ps1 must log AI raw output on failure'
}
# 格式校验失败必须自动重试，而不是直接报错退出
if ($text -notmatch 'for \(\$attempt = 1; \$attempt -le \$maxAttempts') {
    throw 'ai_commit.ps1 must retry on invalid AI output format'
}
# 重试上限与失败提示必须一致
if ($text -notmatch 'maxAttempts = 3' -or $text -notmatch '已重试 3 次') {
    throw 'ai_commit.ps1 retry limit must be 3 and error message must match'
}
if ($text -notmatch 'gpt-5\.6-luna') {
    throw 'ai_commit.ps1 must define gpt-5.6-luna as fallback model'
}
if ($text -notmatch '主模型（.*）不可用.*切换备用模型') {
    throw 'ai_commit.ps1 must report fallback clearly'
}
if ($text -notmatch '\$MODEL = "glm-5\.3-flash"') {
    throw 'ai_commit.ps1 must use glm-5.3-flash as primary model'
}
if ($text -notmatch 'function Get-CodexAiCommitMessage') {
    throw 'ai_commit.ps1 must provide a Codex ChatGPT-auth fallback'
}
if ($text -notmatch '--ignore-user-config' -or $text -notmatch '--ephemeral') {
    throw 'Codex fallback must use the logged-in account without user provider overrides and avoid session persistence'
}
if ($text -notmatch '"--sandbox", "read-only"') {
    throw 'Codex fallback must run in a read-only sandbox'
}
if ($text -notmatch 'Get-CodexAiCommitMessage -prompt \$prompt') {
    throw 'Codex fallback must receive the same commit prompt after LiteLLM fails'
}
if ($text -notmatch 'Write-Output "AI source:') {
    throw 'ai_commit.ps1 must report which provider generated the commit message'
}
if ($text -notmatch 'Codex 登录可能已过期' -or $text -notmatch 'codex login status' -or $text -notmatch 'codex login') {
    throw 'AI commit failure must suggest checking Codex login and reauthorizing if needed'
}
if ($codexHelperText -notmatch 'TimeoutSeconds' -or $codexHelperText -notmatch 'WaitForExit\(' -or $codexHelperText -notmatch 'Kill\(\$true\)') {
    throw 'Codex commit attempt must have a bounded timeout and kill its owned process tree'
}
Write-Output 'AI commit contract passed.'
