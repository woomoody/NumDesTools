# deploy.ps1 - NumDesTools 工具统一部署（Rust cargo + C# Scanner）
# Rust Release / Scanner Debug → fresh temporary output → staged SHA-256 verification → replace.
# Usage: pwsh -NoProfile -File tools\deploy.ps1 [-Tools lazytoken,Scanner] [-SkipBuild] [-RepoRoot path] [-DestDir path]
# SkipBuild explicitly uses existing bin/target output, but still validates dependencies and every copied file.
# Tests: python tools/tests/test_deployment_safety.py -v (TMPDIR must be an isolated scratch directory).

param(
    # 指定工具（逗号分隔）；默认全部含 exe 产物的工具
    [string] $Tools = '',
    [switch] $SkipBuild,
    [string] $RepoRoot = (Split-Path -Parent $PSScriptRoot),
    [string] $DestDir = "$env:USERPROFILE\.local\bin"
)

$ErrorActionPreference = 'Stop'
$repoRoot = [IO.Path]::GetFullPath($RepoRoot)
$destDir = [IO.Path]::GetFullPath($DestDir)

# Compare every payload file, including native runtimes and satellite assemblies.
function Get-PayloadManifest([string] $Root) {
    $manifest = [ordered]@{}
    if (Test-Path -LiteralPath $Root) {
        foreach ($file in Get-ChildItem -LiteralPath $Root -File -Recurse -Force | Sort-Object FullName) {
            $relative = [IO.Path]::GetRelativePath($Root, $file.FullName)
            $manifest[$relative] = "$($file.Length):$((Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash)"
        }
    }
    return $manifest
}

function Get-ManifestText($Manifest) { return ($Manifest | ConvertTo-Json -Compress) }

function Assert-Payload([string] $Root, $Expected) {
    if ((Get-ManifestText (Get-PayloadManifest $Root)) -cne (Get-ManifestText $Expected)) {
        throw "Payload verification failed: $Root"
    }
}

function Assert-DotnetDependencies([string] $Root, [string] $Exe) {
    $assembly = [IO.Path]::GetFileNameWithoutExtension($Exe)
    foreach ($suffix in @('.exe', '.dll', '.deps.json', '.runtimeconfig.json')) {
        if (-not (Test-Path -LiteralPath (Join-Path $Root "$assembly$suffix") -PathType Leaf)) {
            throw "Missing dependency: $assembly$suffix"
        }
    }
    $deps = Get-Content -LiteralPath (Join-Path $Root "$assembly.deps.json") -Raw | ConvertFrom-Json -AsHashtable
    if (-not $deps.targets -or $deps.targets.Count -eq 0) { throw 'Invalid dependency manifest: no targets' }
    foreach ($target in $deps.targets.Values) {
        foreach ($library in $target.Values) {
            foreach ($section in @('runtime', 'native', 'resources', 'runtimeTargets')) {
                if (-not $library.ContainsKey($section)) { continue }
                foreach ($asset in $library[$section].Keys) {
                    if ($asset.EndsWith('/_._')) { continue }
                    $relative = Join-Path $Root $asset
                    if ($section -eq 'resources') {
                        $locale = $library[$section][$asset].locale
                        if (-not $locale -or $locale -notmatch '^[A-Za-z0-9-]+$') { throw "Invalid resource locale: $asset" }
                        $relative = Join-Path (Join-Path $Root $locale) ([IO.Path]::GetFileName($asset))
                    }
                    # Ordinary managed/native NuGet assets are flattened by the SDK.
                    $flat = Join-Path $Root ([IO.Path]::GetFileName($asset))
                    if (-not (Test-Path -LiteralPath $relative -PathType Leaf) -and
                        ($section -in @('runtimeTargets', 'resources') -or -not (Test-Path -LiteralPath $flat -PathType Leaf))) {
                        throw "Missing dependency: $asset"
                    }
                }
            }
        }
    }
}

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
    $buildRoot = Join-Path ([IO.Path]::GetTempPath()) ("NumDesTools-deploy-" + [Guid]::NewGuid().ToString('N'))
    try {
        $kind, $t = $entry -split ':', 2
        if (-not $t) { $kind, $t = $(if ($entry -eq 'Scanner') { 'cs' } else { 'rust' }), $entry }
        if ($kind -notin @('cs', 'rust') -or $t -notmatch '^[A-Za-z0-9_-]+$') { throw "Invalid tool: $entry" }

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
                throw "Project not found: $projFile"
            }
            $binDir = Join-Path $projDir 'bin\Debug\net9.0-windows'
            if (-not $SkipBuild) {
                $binDir = Join-Path $buildRoot 'payload'
                Push-Location $repoRoot
                try {
                    dotnet build $projFile -c Debug --artifacts-path "$buildRoot\artifacts" --output $binDir -m:1 `
                        -p:EnablePackaging=false -p:RunPostBuildEvent=Never -p:RunExcelDnaPack=false `
                        -p:RunExcelDnaSetDebuggerOptions=false -p:ConflictMenuPackagingInnerBuild=true 2>&1 | Out-Host
                    if ($LASTEXITCODE -ne 0) { throw "dotnet build failed (exit $LASTEXITCODE): $projFile" }
                } finally { Pop-Location }
            }
            # C# 输出是 exe+dll+一堆依赖，不能单拷 exe。部署为:
            #   .local/bin/<t>App/   ← 整个输出目录
            #   .local/bin/<t>.cmd   ← shim: 转发到 App 里的 exe
            $appExe = Join-Path $binDir "NumDesTools.$t.exe"
            if (-not (Test-Path $appExe)) { $appExe = Join-Path $binDir "$t.exe" }
            if (-not (Test-Path $appExe)) {
                throw "Missing build output: $binDir"
            }
            $appDir = Join-Path $destDir "${t}App"
            $shimPath = Join-Path $destDir "$t.cmd"
            Assert-DotnetDependencies $binDir $appExe
            $manifest = Get-PayloadManifest $binDir
            $exeLeaf = Split-Path $appExe -Leaf
            $shimText = "@echo off`r`n`"%~dp0${t}App\$exeLeaf`" %*`r`n"
            $changed = (Get-ManifestText $manifest) -cne (Get-ManifestText (Get-PayloadManifest $appDir)) -or
                -not (Test-Path -LiteralPath $shimPath -PathType Leaf) -or
                [IO.File]::ReadAllText($shimPath) -cne $shimText
            if ($changed) {
                New-Item -ItemType Directory -Path $destDir -Force | Out-Null
                $id = [Guid]::NewGuid().ToString('N')
                $stage = "$appDir.stage-$id"
                $backup = "$appDir.backup-$id"
                $shimStage = "$shimPath.stage-$id"
                $shimBackup = "$shimPath.backup-$id"
                $oldMoved = $false
                $newMoved = $false
                $shimInstalled = $false
                try {
                    New-Item -ItemType Directory -Path $stage | Out-Null
                    Get-ChildItem -LiteralPath $binDir -Force | Copy-Item -Destination $stage -Recurse -Force
                    Assert-Payload $stage $manifest
                    [IO.File]::WriteAllText($shimStage, $shimText, [Text.Encoding]::ASCII)
                    if (Test-Path -LiteralPath $appDir) {
                        Move-Item -LiteralPath $appDir -Destination $backup
                        $oldMoved = $true
                    }
                    Move-Item -LiteralPath $stage -Destination $appDir
                    $newMoved = $true
                    Assert-Payload $appDir $manifest
                    if (Test-Path -LiteralPath $shimPath) {
                        [IO.File]::Replace($shimStage, $shimPath, $shimBackup)
                    } else {
                        [IO.File]::Move($shimStage, $shimPath)
                    }
                    $shimInstalled = $true
                    if ([IO.File]::ReadAllText($shimPath) -cne $shimText) { throw "Shim verification failed: $shimPath" }
                } catch {
                    # A locked running app fails the rename without overwriting it. Never fall back to in-place copying.
                    if ($shimInstalled) {
                        if (Test-Path -LiteralPath $shimBackup) { [IO.File]::Replace($shimBackup, $shimPath, [NullString]::Value) }
                        else { Remove-Item -LiteralPath $shimPath -Force }
                    }
                    if ($newMoved) { Remove-Item -LiteralPath $appDir -Recurse -Force }
                    if ($oldMoved) { Move-Item -LiteralPath $backup -Destination $appDir }
                    throw
                } finally {
                    foreach ($temporary in @($stage, $shimStage)) {
                        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Recurse -Force }
                    }
                }
                # Only discard the old installation AFTER target/shim readback. Leave backups on cleanup failure.
                foreach ($old in @($backup, $shimBackup)) {
                    if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Recurse -Force -ErrorAction SilentlyContinue }
                }
            } else {
                Assert-Payload $appDir $manifest
            }
            $report += [pscustomobject]@{
                Tool     = $t
                Build    = $(if ($SkipBuild) { 'skipped' } else { 'ok(dotnet)' })
                Deployed = $(if ($changed) { 'UPDATED' } else { 'current' })
                SHA      = "$($manifest.Count) files verified"
            }
            continue
        }

        # ── Rust 项目（cargo build）──
        $toolDir = Join-Path $repoRoot "tools\$t"
        if (-not (Test-Path "$toolDir\Cargo.toml")) {
            throw "Project not found: $toolDir\Cargo.toml"
        }

        # 1. 构建
        $targetDir = Join-Path $toolDir 'target'
        if (-not $SkipBuild) {
            $targetDir = Join-Path $buildRoot 'target'
            Push-Location $toolDir
            try {
                cargo build --release --target-dir $targetDir 2>&1 | Out-Host
                if ($LASTEXITCODE -ne 0) { throw "cargo build failed (exit $LASTEXITCODE): $toolDir" }
            } finally { Pop-Location }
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
            $cand = "$targetDir\release\$n.exe"
            if (Test-Path $cand) { $exe = $cand; break }
        }
        if (-not $exe) {
            throw "Missing build output: $targetDir\release"
        }
        $deployName = $cargoName ?? $t

        # 3. 部署 + SHA 校验（部署名 = Cargo 包名，和用户命令行习惯一致）
        $dest = Join-Path $destDir "$deployName.exe"
        $newSha = (Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash
        $oldSha = if (Test-Path -LiteralPath $dest) { (Get-FileHash -LiteralPath $dest -Algorithm SHA256).Hash } else { 'none' }
        $changed = $newSha -ne $oldSha
        if ($changed) {
            New-Item -ItemType Directory -Path $destDir -Force | Out-Null
            $id = [Guid]::NewGuid().ToString('N')
            $stage = "$dest.stage-$id"
            $backup = "$dest.backup-$id"
            $installed = $false
            try {
                Copy-Item -LiteralPath $exe -Destination $stage -Force
                if ((Get-FileHash -LiteralPath $stage -Algorithm SHA256).Hash -ne $newSha) { throw "Payload verification failed: $stage" }
                if (Test-Path -LiteralPath $dest) { [IO.File]::Replace($stage, $dest, $backup) }
                else { [IO.File]::Move($stage, $dest) }
                $installed = $true
                if ((Get-FileHash -LiteralPath $dest -Algorithm SHA256).Hash -ne $newSha) { throw "Payload verification failed: $dest" }
            } catch {
                if ($installed) {
                    if (Test-Path -LiteralPath $backup) { [IO.File]::Replace($backup, $dest, [NullString]::Value) }
                    else { Remove-Item -LiteralPath $dest -Force }
                }
                throw
            } finally {
                if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Force }
            }
            if (Test-Path -LiteralPath $backup) { Remove-Item -LiteralPath $backup -Force -ErrorAction SilentlyContinue }
        }
        $report += [pscustomobject]@{
            Tool     = $t
            Build    = $(if ($SkipBuild) { 'skipped' } else { 'ok' })
            Deployed = $(if ($changed) { 'UPDATED' } else { 'current' })
            SHA      = "$newSha verified"
        }
    } finally {
        if (Test-Path -LiteralPath $buildRoot) { Remove-Item -LiteralPath $buildRoot -Recurse -Force }
    }
}

$report | Format-Table -AutoSize
$updated = ($report | Where-Object { $_.Deployed -like 'UPDATED*' }).Count
Write-Host "完成: $($report.Count) 个工具，$updated 个更新部署。" -ForegroundColor $(if ($updated) { 'Yellow' } else { 'Green' })
