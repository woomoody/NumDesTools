#!/usr/bin/env pwsh
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$config = Join-Path $root 'config.yml'
$rustProject = Join-Path $root '..\git-history\Cargo.toml'
$activeConfig = Join-Path $env:LOCALAPPDATA 'lazygit\config.yml'

function Assert-True([bool]$condition, [string]$message) {
    if (-not $condition) { throw "FAIL: $message" }
}

function Assert-AiCommitGlobalContext([string]$yaml, [string]$label) {
    $lines = $yaml -split "`r?`n"
    $found = $false
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match '^\s*-\s*key:\s*"<c-a>"\s*$') {
            for ($j = $i + 1; $j -lt $lines.Count; $j++) {
                if ($lines[$j] -match '^\s*-\s*key:') { break }
                if ($lines[$j] -match '^\s*context:\s*global\s*$') {
                    $found = $true
                    break
                }
            }
            break
        }
    }
    Assert-True $found "$label binds Ctrl+A to the global context"
}

Assert-True (Test-Path -LiteralPath $config) 'tools/lazygit/config.yml exists'
Assert-True (Test-Path -LiteralPath $rustProject) 'tools/git-history/Cargo.toml exists'
$configText = Get-Content -LiteralPath $config -Raw -Encoding UTF8
Assert-AiCommitGlobalContext $configText 'source config'
Assert-True (($configText -split "`r?`n" | Where-Object { $_ -match 'git-history\.exe history' }).Count -eq 2) 'file history commands use git-history.exe'
Assert-True ($configText -match 'tools/lazygit/lazygit-pager\.cmd') 'LazyGit pager uses tools/lazygit'
Assert-True ($configText -match 'tools/lazygit/(ai_commit|sync_push|conflict_manager)') 'migrated helpers use tools/lazygit'
Assert-True (-not ($configText -match 'Documents/LazyGit/lazygit-pager')) 'public pager does not use old path'

$packageText = Get-Content -LiteralPath $rustProject -Raw -Encoding UTF8
Assert-True ($packageText -match 'name = "git-history"') 'Cargo package is named git-history'

if (Test-Path -LiteralPath $activeConfig) {
    $activeConfigText = Get-Content -LiteralPath $activeConfig -Raw -Encoding UTF8
    Assert-AiCommitGlobalContext $activeConfigText 'active config'
    Assert-True (-not ($activeConfigText -match 'Documents/LazyGit|Documents\\LazyGit')) 'active LazyGit config does not use deleted directory'
    $requiredScripts = @(
        'lazygit-pager.cmd',
        'sync_push.ps1',
        'ai_commit.ps1',
        'conflict_manager.ps1',
        'conflict_manager_tui.ps1',
        'file_history.ps1',
        'revert_commit_no_commit.ps1',
        'reapply_merge_source_diff.ps1',
        'commit_from_merge_msg.ps1'
    )
    foreach ($script in $requiredScripts) {
        Assert-True ($activeConfigText -match [regex]::Escape("tools/lazygit/$script")) "active config routes $script to tools/lazygit"
        Assert-True (Test-Path -LiteralPath (Join-Path $root $script)) "tools/lazygit/$script exists"
    }
}

Write-Output 'Migration contract passed.'
