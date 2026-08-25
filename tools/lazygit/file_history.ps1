param(
    [Parameter(Mandatory=$false)][string]$File
)
$ErrorActionPreference = 'Stop'
$log = Join-Path $env:TEMP 'lazygit-file-history.log'
$ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'
Add-Content -LiteralPath $log -Value "[$ts] pid=$PID cwd=$(Get-Location) File=<$File>"
if ([string]::IsNullOrWhiteSpace($File)) {
    Add-Content -LiteralPath $log -Value "[$ts] fallback=fzf"
    $File = git ls-files | fzf --prompt='选择文件历史 > ' --height=80% --layout=reverse --border
}
if ([string]::IsNullOrWhiteSpace($File)) { exit 0 }
$exe = Join-Path (Split-Path -Parent $PSScriptRoot) 'git-history\target\release\git-history.exe'
Add-Content -LiteralPath $log -Value "[$ts] launch=<$exe> file=<$File>"
& $exe history $File 2>> $log
exit $LASTEXITCODE
