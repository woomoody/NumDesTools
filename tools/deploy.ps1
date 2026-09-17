# deploy.ps1 - NumDesTools Rust 工具统一部署
# 构建 release → 拷贝到 .local/bin → SHA-256 校验 → 报告
# 用法: pwsh -NoProfile -File tools\deploy.ps1 [-Tools lazytoken,lazykey] [-SkipBuild]

param(
    # 指定工具（逗号分隔）；默认全部含 exe 产物的工具
    [string] $Tools = '',
    [switch] $SkipBuild
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
$destDir = "$env:USERPROFILE\.local\bin"

# 工具清单: 名称 → 是否部署 exe（有些工具只做库/测试）
$allTools = @(
    'lazytoken', 'lazykey', 'lazymodel', 'lazycreat', 'lazyexport',
    'conflict-tui', 'git-history', 'xlsx-bench'
)

$targets = if ($Tools) { $Tools -split ',' | ForEach-Object { $_.Trim() } } else { $allTools }

$report = @()
foreach ($t in $targets) {
    $toolDir = Join-Path $repoRoot "tools\$t"
    if (-not (Test-Path "$toolDir\Cargo.toml")) {
        $report += [pscustomobject]@{ Tool = $t; Build = 'SKIP(no Cargo.toml)'; Deployed = '-'; SHA = '-' }
        continue
    }

    # 1. 构建
    if (-not $SkipBuild) {
        $buildOut = Push-Location $toolDir; try { cargo build --release 2>&1 | Select-Object -Last 1 } finally { Pop-Location }
    }

    # 2. 定位产物: exe 名以 Cargo.toml 的 [[bin]]/package name 为准（可能 != 目录名）
    $cargoName = $null
    $tomlPath = Join-Path $toolDir 'Cargo.toml'
    if (Test-Path $tomlPath) {
        $inPkg = $false
        foreach ($line in Get-Content $tomlPath) {
            if ($line -match '^\[package\]') { $inPkg = $true; continue }
            if ($line -match '^\[') { if ($inPkg) { break }; continue }
            if ($inPkg -and $line -match '^name\s*=\s*"([^"]+)"') { $cargoName = $Matches[1]; break }
        }
    }
    $names = @($t); if ($cargoName -and $cargoName -ne $t) { $names += $cargoName }
    $exe = $null
    foreach ($n in $names) {
        $cand = "$toolDir\target\release\$n.exe"
        if (Test-Path $cand) { $exe = $cand; break }
    }
    if (-not $exe) {
        $report += [pscustomobject]@{ Tool = $t; Build = 'OK/FOUND?'; Deployed = 'NO EXE'; SHA = '-' }
        continue
    }
    $deployName = $cargoName ?? $t

    # 3. 部署 + SHA 校验（部署名 = Cargo 包名，和用户命令行习惯一致）
    $dest = Join-Path $destDir "$deployName.exe"
    $newSha = (Get-FileHash $exe -Algorithm SHA256).Hash.Substring(0, 12)
    $oldSha = if (Test-Path $dest) { (Get-FileHash $dest -Algorithm SHA256).Hash.Substring(0, 12) } else { 'none' }
    $changed = $newSha -ne $oldSha
    if ($changed) {
        Copy-Item $exe $dest -Force
    }
    $report += [pscustomobject]@{
        Tool     = $t
        Build    = $(if ($SkipBuild) { 'skipped' } else { 'ok' })
        Deployed = $(if ($changed) { "UPDATED ($oldSha -> $newSha)" } else { "current ($newSha)" })
        SHA      = $newSha
    }
}

$report | Format-Table -AutoSize
$updated = ($report | Where-Object { $_.Deployed -like 'UPDATED*' }).Count
Write-Host "完成: $($report.Count) 个工具，$updated 个更新部署。" -ForegroundColor $(if ($updated) { 'Yellow' } else { 'Green' })
