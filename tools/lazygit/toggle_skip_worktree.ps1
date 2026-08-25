#!/usr/bin/env pwsh
# 切换选中文件的 skip-worktree 标志
# 用法: toggle_skip_worktree.ps1 <file_path>
param([string]$File)

if (-not $File) {
    Write-Output "Error: no file selected"
    exit 1
}

# git ls-files -v 输出首字符为 S 表示已标记 skip-worktree
$line = git ls-files -v -- $File 2>$null
if ($line -and $line.StartsWith('S')) {
    git update-index --no-skip-worktree -- $File
    Write-Output "skip-worktree OFF: $File"
} else {
    git update-index --skip-worktree -- $File
    Write-Output "skip-worktree ON: $File  (git will ignore local changes to this file)"
}
