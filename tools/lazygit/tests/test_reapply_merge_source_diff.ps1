#!/usr/bin/env pwsh
$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
$env:GIT_MASTER = '1'

$root = Join-Path ([System.IO.Path]::GetTempPath()) "lazygit-reapply-$([guid]::NewGuid().ToString('N'))"
New-Item -ItemType Directory -Path $root | Out-Null

function Invoke-TestGit {
    param([Parameter(Mandatory = $true)][string[]]$Arguments)
    $env:GIT_MASTER = '1'; $output = & git -C $root @Arguments 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "git $($Arguments -join ' ') failed:`n$($output -join "`n")"
    }
    return $output
}

function Assert-Test {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw "ASSERTION FAILED: $Message" }
    Write-Host "PASS: $Message" -ForegroundColor Green
}

try {
    Invoke-TestGit @('init', '-b', 'A') | Out-Null
    Invoke-TestGit @('config', 'user.name', 'LazyGit test') | Out-Null
    Invoke-TestGit @('config', 'user.email', 'lazygit-test@example.invalid') | Out-Null

    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "base`n"
    Invoke-TestGit @('add', 'shared.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'base') | Out-Null
    $initial = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()

    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "main change`n"
    Invoke-TestGit @('add', 'shared.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'main side') | Out-Null
    $mainParent = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()

    Invoke-TestGit @('switch', '-c', 'B', $initial) | Out-Null
    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "source change`n"
    Set-Content -LiteralPath (Join-Path $root 'source-only.txt') -Value "source-only change`n"
    Invoke-TestGit @('add', 'shared.txt', 'source-only.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'source side') | Out-Null
    $sourceParent = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()

    Invoke-TestGit @('switch', 'A') | Out-Null
    $tree = (Invoke-TestGit @('rev-parse', "$mainParent^{tree}") | Select-Object -Last 1).ToString().Trim()
    $faultyMerge = (Invoke-TestGit @('commit-tree', $tree, '-p', $mainParent, '-p', $sourceParent, '-m', 'faulty merge (source discarded)') | Select-Object -Last 1).ToString().Trim()
    Invoke-TestGit @('update-ref', 'refs/heads/A', $faultyMerge) | Out-Null
    Invoke-TestGit @('switch', '--detach', $faultyMerge) | Out-Null
    Invoke-TestGit @('switch', 'A') | Out-Null

    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "later B change`n"
    Invoke-TestGit @('add', 'shared.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'later B change') | Out-Null


    $scriptPath = Join-Path $PSScriptRoot '..\reapply_merge_source_diff.ps1'
    Push-Location -LiteralPath $root
    try {
        & pwsh -NoProfile -ExecutionPolicy Bypass -File $scriptPath -Hash $faultyMerge
        $scriptExitCode = $LASTEXITCODE
    }
    finally {
        Pop-Location
    }
    Assert-Test ($scriptExitCode -eq 2) 'reapply reports the expected text conflict'

    $gitDir = (Invoke-TestGit @('rev-parse', '--git-dir') | Select-Object -Last 1).ToString().Trim()
    if (-not [System.IO.Path]::IsPathRooted($gitDir)) {
        $gitDir = Join-Path $root $gitDir
    }
    Assert-Test (Test-Path (Join-Path $gitDir 'MERGE_HEAD')) 'MERGE_HEAD is retained for manual completion'
    $unmerged = @(Invoke-TestGit @('diff', '--name-only', '--diff-filter=U'))
    Assert-Test ($unmerged -contains 'shared.txt') 'conflicting source-side file remains unmerged'
    $stagedSource = @(Invoke-TestGit @('diff', '--cached', '--name-only'))
    Assert-Test ($stagedSource -contains 'source-only.txt') 'non-conflicting source-side file is staged'

    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "source change`n"
    Invoke-TestGit @('add', 'shared.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'repair source content') | Out-Null
    $mergeHeadPath = Join-Path $gitDir 'MERGE_HEAD'
    Assert-Test (-not (Test-Path $mergeHeadPath)) 'repair commit clears merge bookkeeping'
    $repairStatus = @(Invoke-TestGit @('status', '--porcelain', '--untracked-files=all'))
    Assert-Test ($repairStatus.Count -eq 0) 'repair commit leaves a clean worktree before no-op check'

    Push-Location -LiteralPath $root
    try {
        & pwsh -NoProfile -ExecutionPolicy Bypass -File $scriptPath -Hash $faultyMerge
        $repeatExitCode = $LASTEXITCODE
    }
    finally {
        Pop-Location
    }
    Assert-Test ($repeatExitCode -eq 0) 'reapplying after the repair commit is a no-op'
    Assert-Test ((Invoke-TestGit @('status', '--porcelain')) -join "`n" -eq '') 'no-op leaves a clean worktree'

    $ordinaryCommit = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()
    Push-Location -LiteralPath $root
    try {
        & pwsh -NoProfile -ExecutionPolicy Bypass -File $scriptPath -Hash $ordinaryCommit
        $ordinaryExitCode = $LASTEXITCODE
    }
    finally {
        Pop-Location
    }
    Assert-Test ($ordinaryExitCode -eq 0) 'ordinary commit is ignored without changing the worktree'
    Assert-Test ((Invoke-TestGit @('status', '--porcelain')) -join "`n" -eq '') 'ignored ordinary commit leaves a clean worktree'
    Write-Host "Temporary scenario passed. Repo: $root" -ForegroundColor Cyan
}
finally {
    if (Test-Path -LiteralPath $root) {
        Remove-Item -LiteralPath $root -Recurse -Force
        Write-Host "Temporary repo cleaned: $root" -ForegroundColor DarkGray
    }
}
