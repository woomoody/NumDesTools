#!/usr/bin/env pwsh
# 切换选中文件的 skip-worktree 标志
# 用法: toggle_skip_worktree.ps1 <file_path>
param([string]$File)

if (-not $File) {
    Write-Output "Error: no file selected"
    exit 1
}

# 获焦刷新的全量 status 会持 index.lock 数秒~数十秒：等锁释放再动手
# 注意：必须先赋值再判断——写成 if (-not (Wait-GitIndexLock)) 会把等待提示吸进条件数组
. (Join-Path $PSScriptRoot 'lg_git_lock.ps1')
$lockReady = Wait-GitIndexLock
if (-not $lockReady) { exit 1 }

# git ls-files -v 输出首字符为 S 表示已标记 skip-worktree
$line = git ls-files -v -- $File 2>$null
if ($line -and $line.StartsWith('S')) {
    git update-index --no-skip-worktree -- $File
    if ($LASTEXITCODE -ne 0) { Write-Output "Error: git update-index failed"; exit 1 }
    Write-Output "skip-worktree OFF: $File"
} else {
    git update-index --skip-worktree -- $File
    if ($LASTEXITCODE -ne 0) { Write-Output "Error: git update-index failed"; exit 1 }
    Write-Output "skip-worktree ON: $File  (git will ignore local changes to this file)"
}
