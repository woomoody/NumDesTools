#!/usr/bin/env pwsh
# 整个提交 revert 到工作区，但不自动 commit —— 方便先在 Files 面板挑着丢弃不想还原的文件，再手动 commit
# 用法: revert_commit_no_commit.ps1 -Hash <sha>
param([string]$Hash)

if (-not $Hash) {
    Write-Host "Error: no commit selected" -ForegroundColor Red
    exit 1
}

$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# git revert 要写 index：等获焦刷新的 index.lock 释放再动手
. (Join-Path $PSScriptRoot 'lg_git_lock.ps1')
$lockReady = Wait-GitIndexLock
if (-not $lockReady) { exit 1 }

# 已有一个 revert 卡在半路（比如上次冲突没处理完）就不要再叠一次，先让用户自己收尾
$gitDir = (git rev-parse --git-dir)
if (Test-Path (Join-Path $gitDir "REVERT_HEAD")) {
    Write-Host "已经有一个 revert 卡在进行中（REVERT_HEAD 存在）：先 git revert --abort 或处理完当前这个再用 Q" -ForegroundColor Red
    exit 1
}

$output = git revert --no-commit $Hash 2>&1
$output | Write-Host
if ($LASTEXITCODE -eq 0) {
    # git revert 自带把 `Revert "xxx"` 消息写进 MERGE_MSG；lazygit 自己的 c 不会读它，用 m 键（commit_from_merge_msg.ps1）绕开
    Write-Host "已 revert（未 commit）：Files 面板挑着丢弃不想还原的文件，剩下的按 m 用预填消息提交" -ForegroundColor Green
    exit 0
}

# 只有"是 merge commit 但没给 -m"这一种报错才需要retry --mainline，普通内容冲突retry只会在冲突现场上再叠一次 revert，越弄越乱
$outputText = $output -join "`n"
if ($outputText -notmatch "is a merge but no -m option") {
    Write-Host "revert 冲突了：工作区里有 <<<<<<< 标记，手动解完 git add 再按 m 提交；不想要就 git revert --abort" -ForegroundColor Red
    exit 1
}

Write-Host "是 merge commit，重试（--mainline 1）..." -ForegroundColor Yellow
$output2 = git revert --no-commit --mainline 1 $Hash 2>&1
$output2 | Write-Host
if ($LASTEXITCODE -eq 0) {
    Write-Host "已按 merge commit revert（未 commit）：Files 面板里挑着丢弃，剩下的按 m 提交" -ForegroundColor Green
} else {
    Write-Host "revert 冲突了：工作区里有 <<<<<<< 标记，手动解完 git add 再按 m 提交；不想要就 git revert --abort" -ForegroundColor Red
}
