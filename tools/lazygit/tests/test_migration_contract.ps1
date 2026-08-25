#!/usr/bin/env pwsh
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$config = Join-Path $root 'config.yml'
$rustProject = Join-Path $root '..\git-history\Cargo.toml'

function Assert-True([bool]$condition, [string]$message) {
    if (-not $condition) { throw "FAIL: $message" }
}

Assert-True (Test-Path -LiteralPath $config) 'tools/lazygit/config.yml exists'
Assert-True (Test-Path -LiteralPath $rustProject) 'tools/git-history/Cargo.toml exists'
$configText = Get-Content -LiteralPath $config -Raw -Encoding UTF8
Assert-True (($configText -split "`r?`n" | Where-Object { $_ -match 'git-history\.exe history' }).Count -eq 2) 'file history commands use git-history.exe'
Assert-True ($configText -match 'tools/lazygit/lazygit-pager\.cmd') 'LazyGit pager uses tools/lazygit'
Assert-True ($configText -match 'Documents/LazyGit/(ai_commit|sync_push|conflict_manager)') 'personal helpers remain in old directory'
Assert-True (-not ($configText -match 'Documents/LazyGit/lazygit-pager')) 'public pager does not use old path'

$packageText = Get-Content -LiteralPath $rustProject -Raw -Encoding UTF8
Assert-True ($packageText -match 'name = "git-history"') 'Cargo package is named git-history'
Write-Output 'Migration contract passed.'
