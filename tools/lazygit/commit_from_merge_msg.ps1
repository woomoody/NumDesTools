#!/usr/bin/env pwsh
# 配合 Q/W(revert 不 commit)：lazygit 自带的 c 不会读取 MERGE_MSG 预填，直接用 git commit -F 绕开它
# 用法: commit_from_merge_msg.ps1（在 Files 面板按 m 触发，用当前 index 里已 stage 的内容提交）

$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# 获焦刷新的全量 status 会持 index.lock 数秒~数十秒：等锁释放再提交
. (Join-Path $PSScriptRoot 'lg_git_lock.ps1')
$lockReady = Wait-GitIndexLock
if (-not $lockReady) { exit 1 }

$gitDir = (git rev-parse --git-dir)
$msgPath = Join-Path $gitDir "MERGE_MSG"

if (-not (Test-Path $msgPath)) {
    Write-Host "没找到 MERGE_MSG，先用 Q 或 W revert 一次，或者用 lazygit 自带的 c 手动填消息" -ForegroundColor Yellow
    exit 1
}

$staged = git diff --cached --name-only
if (-not $staged) {
    Write-Host "Index 里没有已 stage 的改动，先在 Files 面板用 space 勾选要提交的文件" -ForegroundColor Yellow
    exit 1
}

git commit -F $msgPath
if ($LASTEXITCODE -eq 0) {
    Write-Host "已用预填消息提交" -ForegroundColor Green
} else {
    Write-Host "提交失败，检查 git status" -ForegroundColor Red
}
