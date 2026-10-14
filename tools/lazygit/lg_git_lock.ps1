# 共享：等待 git index.lock 释放
# 背景：获焦刷新的全量 status 会持 index.lock 4~70s（Code 级仓库），
#       写类自定义命令撞锁会直接失败（lazygit 内建命令有 ~1.26s 重试，脚本没有）。
# 用法: . (Join-Path $PSScriptRoot 'lg_git_lock.ps1')
#       if (-not (Wait-GitIndexLock)) { exit 1 }
# 测试: 环境变量 LG_LOCK_WAIT_TIMEOUT 可覆盖默认超时（秒，支持小数），供秒级快速验收。
function Wait-GitIndexLock {
    param([int]$TimeoutSec = 90)

    $timeout = [double]$TimeoutSec
    if ($env:LG_LOCK_WAIT_TIMEOUT -match '^\d+(\.\d+)?$') {
        $timeout = [double]$env:LG_LOCK_WAIT_TIMEOUT
    }

    $gitDir = git rev-parse --absolute-git-dir 2>$null
    if (-not $gitDir) { return $true }  # 非 git 上下文：交由后续 git 命令自行报错

    $lockFile = Join-Path $gitDir 'index.lock'
    $deadline = (Get-Date).AddSeconds($timeout)
    $waited = $false
    while ((Test-Path -LiteralPath $lockFile) -and ((Get-Date) -lt $deadline)) {
        if (-not $waited) {
            # 进度消息必须走 stderr：Write-Output 会被调用方的赋值/条件捕获吞掉（PowerShell 管道与返回值同流）
            [Console]::Error.WriteLine("index.lock 被占用（获焦刷新扫描中），等待释放...")
            $waited = $true
        }
        Start-Sleep -Milliseconds 500
    }
    if (Test-Path -LiteralPath $lockFile) {
        [Console]::Error.WriteLine(("等待锁释放超时（>{0}s）。稍后重试。" -f $timeout))
        return $false
    }
    return $true
}
