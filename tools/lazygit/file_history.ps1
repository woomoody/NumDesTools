param(
    [Parameter(Mandatory=$false)][string]$Source,  # 触发来源(files/commitFiles/global)，诊断用
    [Parameter(Mandatory=$false)][string]$File
)
$ErrorActionPreference = 'Stop'
$log = Join-Path $env:TEMP 'lazygit-file-history.log'
$ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'

# 日志写入永不致命：失败静默跳过（曾出现同键双触发时日志互踩导致 Add-Content 报错弹窗）
function Write-Log([string]$msg) {
    try { Add-Content -LiteralPath $log -Value "[$ts] $msg" -ErrorAction Stop } catch { }
}

Write-Log "pid=$PID src=<$Source> cwd=$(Get-Location) File=<$File>"
try {
    if ([string]::IsNullOrWhiteSpace($File)) {
        Write-Log "fallback=fzf src=<$Source>"
        $File = git ls-files | fzf --prompt='选择文件历史 > ' --height=80% --layout=reverse --border
    }
    if ([string]::IsNullOrWhiteSpace($File)) { Write-Log "no selection, exit"; exit 0 }
    $exe = Join-Path (Split-Path -Parent $PSScriptRoot) 'git-history\target\release\git-history.exe'
    Write-Log "launch=<$exe> file=<$File> src=<$Source>"
    # stderr 必须走每进程独立文件：less 等 TUI 子进程会继承句柄并长期持有，
    # 若指向共享日志，会把后续所有实例的写入全部锁死（"being used by another process"）
    $errFile = Join-Path $env:TEMP "lazygit-file-history.$PID.err"
    & $exe history $File 2>> $errFile
    Write-Log "git-history exited code=$LASTEXITCODE src=<$Source>"
    exit $LASTEXITCODE
} catch {
    # 全量细节落日志，给 lazygit 弹窗只回显一行
    $detail = $_ | Out-String
    Write-Log "EXCEPTION src=<$Source> File=<$File>: $($detail -replace "`r`n", ' | ')"
    Write-Output "file_history.ps1 出错(src=$Source)：$($_.Exception.Message)"
    Write-Output "详情见日志: $log"
    exit 1
}
