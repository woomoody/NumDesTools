# bench-open.ps1 —— lazyxlsx 打开性能基准
#
# 测两类指标：
#   1) 流式读取（bench_stream 示例）：首行耗时 / 前 N 行耗时 / 全表行数
#   2) TUI 首屏（真实进程 + LAZYXLSX_TRACE 里程碑）：first_draw_ms / first_rows_ms / loaded_done_rows
#
# 用法：
#   pwsh -File scripts\bench-open.ps1
#   pwsh -File scripts\bench-open.ps1 -Files 'C:\path\a.xlsx','C:\path\b.xlsx' -Rows 200
#
# 产物：控制台表格 + docs\bench\<日期>-baseline.json

param(
    [string[]]$Files = @(
        'C:\M1Work\Public\Excels\Tables\ActivityClientData.xlsx',
        'C:\M1Work\Public\Excels\Tables\Item.xlsx'
    ),
    [int]$Rows = 200,
    [int]$TimeoutSeconds = 60
)

$ErrorActionPreference = 'Stop'
# 仓库根：tools\lazyxlsx\scripts -> 上三级
$crateRoot = Split-Path -Parent $PSScriptRoot
$repoRoot = Split-Path -Parent (Split-Path -Parent $crateRoot)
$manifest = Join-Path $crateRoot 'Cargo.toml'
$exe = Join-Path $crateRoot 'target\release\lazyxlsx.exe'
$benchExe = Join-Path $crateRoot 'target\release\examples\bench_stream.exe'
$outDir = Join-Path $repoRoot 'docs\bench'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

Write-Host '== 构建 release + bench_stream ==' -ForegroundColor Cyan
cargo build --release --manifest-path $manifest 2>&1 | Select-Object -Last 1
cargo build --release --example bench_stream --manifest-path $manifest 2>&1 | Select-Object -Last 1

function Measure-Stream {
    param([string]$File, [int]$Rows)
    $output = & $benchExe $File 'Sheet1' $Rows 2>&1
    $result = @{ sheet1 = @{} }
    foreach ($line in $output) {
        if ($line -match '^first_row\s*:\s*(\d+) ms') { $result.sheet1.first_row_ms = [int]$Matches[1] }
        if ($line -match '^rows\s*:\s*(\d+)') { $result.sheet1.rows = [int]$Matches[1] }
        if ($line -match '^elapsed\s*:\s*(\d+) ms') { $result.sheet1.elapsed_ms = [int]$Matches[1] }
    }
    $result
}

function Measure-FirstScreen {
    param([string]$File, [int]$TimeoutSeconds)
    $trace = Join-Path $env:TEMP ("lazyxlsx-bench-" + [guid]::NewGuid().ToString('N') + '.log')
    $env:LAZYXLSX_TRACE = $trace
    $proc = Start-Process -FilePath $exe -ArgumentList @($File) -PassThru -WindowStyle Hidden
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    $seen = @{}
    while ((Get-Date) -lt $deadline -and -not $proc.HasExited) {
        if (Test-Path $trace) {
            foreach ($line in Get-Content $trace) {
                if ($line -match '^([a-z_]+)=(.*)$') { $seen[$Matches[1]] = $Matches[2] }
            }
            if ($seen.ContainsKey('loaded_done_rows') -or $seen.ContainsKey('first_rows_ms')) {
                if ($seen.ContainsKey('loaded_done_rows')) { break }
            }
        }
        Start-Sleep -Milliseconds 200
    }
    if (-not $proc.HasExited) { $proc.Kill() }
    Remove-Item $trace -ErrorAction SilentlyContinue
    Remove-Item Env:\LAZYXLSX_TRACE -ErrorAction SilentlyContinue
    $seen
}

$report = @{ generated_at = (Get-Date).ToString('s'); rows_probe = $Rows; files = @() }
foreach ($file in $Files) {
    $exists = Test-Path $file
    $sizeMB = if ($exists) { [math]::Round((Get-Item $file).Length / 1MB, 2) } else { 0 }
    Write-Host ("== {0} ({1} MB) ==" -f (Split-Path -Leaf $file), $sizeMB) -ForegroundColor Cyan
    if (-not $exists) {
        Write-Host '  ! 文件不存在，跳过' -ForegroundColor Yellow
        $report.files += @{ file = $file; missing = $true }
        continue
    }
    $stream = if (Test-Path $benchExe) { Measure-Stream -File $file -Rows $Rows } else { @{} }
    $first = Measure-FirstScreen -File $file -TimeoutSeconds $TimeoutSeconds
    $entry = [ordered]@{
        file = $file
        size_mb = $sizeMB
        stream = $stream
        tui = $first
    }
    $report.files += $entry
    Write-Host ("  stream: first_row={0}ms elapsed={1}ms rows={2}" -f `
        $stream.sheet1.first_row_ms, $stream.sheet1.elapsed_ms, $stream.sheet1.rows)
    Write-Host ("  tui   : first_draw={0}ms first_rows={1}ms loaded_rows={2}" -f `
        $first['first_draw_ms'], $first['first_rows_ms'], $first['loaded_done_rows'])
}

$jsonPath = Join-Path $outDir ((Get-Date).ToString('yyyy-MM-dd') + '-baseline.json')
$report | ConvertTo-Json -Depth 6 | Set-Content -Path $jsonPath -Encoding UTF8
Write-Host ("== 基准写入 {0} ==" -f $jsonPath) -ForegroundColor Green
