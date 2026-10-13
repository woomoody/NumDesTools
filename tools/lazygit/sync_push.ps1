#!/usr/bin/env pwsh
# 同步远程：先 pull --rebase（拿到远端最新），成功后再 push
# 自动检测：未 push commit 无 LFS 文件则跳过 LFS 检查（快 ~7s），有 LFS 则正常 push
$ErrorActionPreference = "Continue"

# 获焦刷新的全量 status 会占 index.lock 30~70s（Code 级仓库）：等锁释放再动手，
# 避免"切到窗口第一次 F5 必报 lock、第二次才成功"
$lockFile = Join-Path (git rev-parse --absolute-git-dir 2>$null) 'index.lock'
$deadline = (Get-Date).AddSeconds(90)
$waited = $false
while ((Test-Path -LiteralPath $lockFile) -and ((Get-Date) -lt $deadline)) {
    if (-not $waited) { Write-Output "index.lock 被占用（获焦刷新扫描中），等待释放..." ; $waited = $true }
    Start-Sleep -Milliseconds 800
}
if (Test-Path -LiteralPath $lockFile) {
    Write-Output "等待锁释放超时（>90s）。稍后再按 F5 重试。"
    exit 1
}

# fetch 刷新 remote-tracking（缩 LFS 扫描范围；pull --rebase 自带 fetch，这里只为探测准确）
Write-Output "Fetching origin (refresh remote-tracking)..."
git fetch origin --quiet 2>&1 | Out-Null
if ($LASTEXITCODE -ne 0) { Write-Output "fetch 失败，继续（LFS 扫描范围可能偏大）" }

# 检测未 push commit 是否含 LFS 文件（默认保守=有 LFS，检测成功且无 LFS 才 skip）
$hasLfs = $true
try {
    $files = git log --name-only --format='' "@{u}..HEAD" 2>$null | Where-Object { $_.Trim() }
    if ($files) {
        $hasLfs = $false
        foreach ($f in $files) {
            $attr = git check-attr filter -- $f 2>$null
            if ($attr -match 'filter:\s*lfs') { $hasLfs = $true; break }
        }
    }
} catch {}

if (-not $hasLfs) {
    $env:GIT_LFS_SKIP_PUSH = '1'
    Write-Output "Unpushed commits have no LFS files → skip LFS check (faster)."
} else {
    Remove-Item Env:\GIT_LFS_SKIP_PUSH -ErrorAction SilentlyContinue
    Write-Output "Unpushed commits contain LFS files (or detection failed) → push with LFS check."
}

# 新分支没有 upstream 时 pull 必然失败：直接 push -u 建立跟踪
git rev-parse --abbrev-ref --symbolic-full-name "@{u}" 2>$null | Out-Null
if ($LASTEXITCODE -ne 0) {
    git symbolic-ref -q HEAD 2>$null | Out-Null
    if ($LASTEXITCODE -ne 0) { Write-Output "Detached HEAD, nothing to push."; exit 1 }
    Write-Output "No upstream, pushing new branch..."
    git push -u origin HEAD
    if ($LASTEXITCODE -eq 0) { Write-Output "Pushed successfully (upstream set)." }
    else { Write-Output "Push failed (exit $LASTEXITCODE)." }
    exit $LASTEXITCODE
}

Write-Output "Pulling with rebase..."
git pull --rebase
if ($LASTEXITCODE -eq 0) {
    Write-Output "Pull --rebase OK, pushing..."
    git push
    if ($LASTEXITCODE -eq 0) {
        Write-Output "Pushed successfully."
    } else {
        Write-Output "Push failed (exit $LASTEXITCODE, remote may have moved). Retry: git pull --rebase && git push"
    }
} else {
    Write-Output "Pull --rebase failed (exit $LASTEXITCODE, likely conflicts)."
    Write-Output "Resolve conflicts then run: git rebase --continue && git push"
}
