# deploy.ps1 - NumDesTools 工具统一部署（Rust cargo + C# Scanner）
# 构建 release → 拷贝到 .local/bin → SHA-256 校验 → 报告
# 用法: pwsh -NoProfile -File tools\deploy.ps1 [-Tools lazytoken,Scanner] [-SkipBuild]

param(
    # 指定工具（逗号分隔）；默认全部含 exe 产物的工具
    [string] $Tools = '',
    [switch] $SkipBuild
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
$destDir = "$env:USERPROFILE\.local\bin"

# 工具清单:
#   rust:*   → cargo 项目（tools/<name>/Cargo.toml）
#   cs:*     → dotnet 项目（<Project>/<Project>.csproj），部署名固定
$allTools = @(
    'rust:lazytoken', 'rust:lazykey', 'rust:lazymodel', 'rust:lazycreat', 'rust:lazyexport', 'rust:lazyai',
    'rust:conflict-tui', 'rust:git-history', 'rust:xlsx-bench',
    'cs:Scanner'
)

$targets = if ($Tools) { $Tools -split ',' | ForEach-Object { $_.Trim() } } else { $allTools }

$report = @()
foreach ($entry in $targets) {
    $kind, $t = $entry -split ':', 2
    if (-not $t) { $kind, $t = 'rust', $entry }

    if ($kind -eq 'cs') {
        # ── C# 项目（dotnet build，产物是 exe+dll+依赖目录，整体部署）──
        # 项目目录/文件名带仓库前缀（如 Scanner → NumDesTools.Scanner）
        $projDir = Join-Path $repoRoot $t
        if (-not (Test-Path (Join-Path $projDir "$t.csproj"))) {
            $projDir = Join-Path $repoRoot "NumDesTools.$t"
        }
        $projFile = Join-Path $projDir "$t.csproj"
        if (-not (Test-Path (Join-Path $projDir "$t.csproj")) -and (Test-Path "$projDir\NumDesTools.$t.csproj")) {
            $projFile = Join-Path $projDir "NumDesTools.$t.csproj"
        }
        if (-not (Test-Path $projFile)) {
            $report += [pscustomobject]@{ Tool = $t; Build = 'SKIP(no csproj)'; Deployed = '-'; SHA = '-' }
            continue
        }
        if (-not $SkipBuild) {
            Push-Location $repoRoot
            try { dotnet build $projFile -c Debug -p:RunPostBuildEvent=Never 2>&1 | Out-Null } finally { Pop-Location }
        }
        # C# 输出是 exe+dll+一堆依赖，不能单拷 exe。部署为:
        #   .local/bin/<t>App/   ← 整个输出目录
        #   .local/bin/<t>.cmd   ← shim: 转发到 App 里的 exe
        $tfm = 'net9.0-windows'
        $binDir = Join-Path $projDir "bin\Debug\$tfm"
        $appExe = Join-Path $binDir "NumDesTools.$t.exe"
        if (-not (Test-Path $appExe)) { $appExe = Join-Path $binDir "$t.exe" }
        if (-not (Test-Path $appExe)) {
            $report += [pscustomobject]@{ Tool = $t; Build = 'OK/FOUND?'; Deployed = 'NO EXE'; SHA = '-' }
            continue
        }
        $appDir = Join-Path $destDir "${t}App"
        $shimPath = Join-Path $destDir "$t.cmd"
        $appSha = (Get-FileHash $appExe -Algorithm SHA256).Hash.Substring(0, 12)
        $existingAppExe = Join-Path $appDir (Split-Path $appExe -Leaf)
        $oldSha = if (Test-Path $existingAppExe) { (Get-FileHash $existingAppExe -Algorithm SHA256).Hash.Substring(0, 12) } else { 'none' }
        $changed = $appSha -ne $oldSha
        if ($changed) {
            if (-not (Test-Path $appDir)) { New-Item -ItemType Directory -Path $appDir -Force | Out-Null }
            # 只覆盖 exe/dll/config 等产物文件，保留目录内其他文件
            Copy-Item "$binDir\*.*" $appDir -Force
            # shim: cmd 转发（.cmd 在 PATH 上即可全局调用）
            $exeLeaf = Split-Path $appExe -Leaf
            Set-Content -LiteralPath $shimPath -Value "@echo off`r`n`"%~dp0${t}App\\$exeLeaf`" %*" -Encoding Ascii
        }
        $report += [pscustomobject]@{
            Tool     = $t
            Build    = $(if ($SkipBuild) { 'skipped' } else { 'ok(dotnet)' })
            Deployed = $(if ($changed) { "UPDATED ($oldSha -> $appSha)" } else { "current ($appSha)" })
            SHA      = $appSha
        }
        continue
    }

    # ── Rust 项目（cargo build）──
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
