# Shared build pipeline for the Windows Terminal Debug/Release entry.
# Building is not installation: PATH tools are deployed separately by deploy.ps1.

function Assert-NumDesToolsBuildOutputsAvailable {
    param(
        [Parameter(Mandatory)][string] $RepoRoot,
        [Parameter(Mandatory)][string] $Configuration,
        [string] $ArtifactsPath,
        [bool] $Packaging
    )

    # Debug builds only the add-in and its current project reference, Core.
    $pluginOnly = $Configuration -eq 'Debug'
    $pluginProjects = @('NumDesTools', 'NumDesTools.Core')
    $roots = [Collections.Generic.List[string]]::new()
    if ($ArtifactsPath) {
        # The SDK uses debug / debug_net9.0-windows etc. below each project.
        foreach ($kind in @('bin', 'obj')) {
            $base = Join-Path $ArtifactsPath $kind
            if (-not (Test-Path -LiteralPath $base -PathType Container)) { continue }
            foreach ($project in Get-ChildItem -LiteralPath $base -Directory) {
                if ($pluginOnly -and $project.Name -notin $pluginProjects) { continue }
                foreach ($output in Get-ChildItem -LiteralPath $project.FullName -Directory |
                    Where-Object { $_.Name -eq $Configuration -or $_.Name -like "$Configuration`_*" }) {
                    $roots.Add($output.FullName)
                }
            }
        }
    } else {
        foreach ($project in Get-ChildItem -LiteralPath $RepoRoot -Directory) {
            if ($pluginOnly -and $project.Name -notin $pluginProjects) { continue }
            if (Test-Path -LiteralPath (Join-Path $project.FullName "$($project.Name).csproj") -PathType Leaf) {
                $roots.Add((Join-Path $project.FullName "bin/$Configuration"))
                $roots.Add((Join-Path $project.FullName "obj/$Configuration"))
            }
        }
    }
    if ($Packaging) {
        $roots.Add((Join-Path $RepoRoot 'packFromBin'))
        $roots.Add((Join-Path $RepoRoot "NumDesTools.Scanner/obj/ConflictMenuPublish/$Configuration"))
    }
    $files = @(
        foreach ($root in $roots) {
            if (Test-Path -LiteralPath $root -PathType Container) {
                Get-ChildItem -LiteralPath $root -File -Recurse |
                    Where-Object { $_.Extension -in @('.dll', '.exe', '.xll', '.pdb', '.msi') }
            }
        }
        # Release's ArtifactsPath isolates C#, not canonical Rust outputs.
        # Debug does not build or inspect Rust. Never recurse Cargo caches.
        if (-not $pluginOnly) {
            foreach ($project in Get-ChildItem -LiteralPath (Join-Path $RepoRoot 'tools') -Directory) {
                $target = Join-Path $project.FullName 'target/release'
                if (Test-Path -LiteralPath $target -PathType Container) {
                    Get-ChildItem -LiteralPath $target -File -Filter '*.exe'
                }
            }
        }
    )
    foreach ($file in $files | Sort-Object FullName -Unique) {
        try {
            # Open existing output without truncating/writing bytes. This tests
            # the actual Windows sharing/permission boundary, not process names.
            $handle = [IO.File]::Open($file.FullName, [IO.FileMode]::Open,
                [IO.FileAccess]::ReadWrite, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
            $handle.Dispose()
        } catch {
            throw "构建目标文件被占用或不可写：$($file.FullName)。未终止任何进程；请关闭占用此文件的程序后重试。仅编译可使用 -NoLaunch -NoPackaging -ArtifactsPath <独立目录>（Release 的 Rust 输出仍共享）。"
        }
    }
}

function Invoke-NumDesToolsBuild {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $RepoRoot,
        [ValidateSet('Debug', 'Release')][string] $Configuration = 'Debug',
        [ValidateRange(1, 4)][int] $BuildJobs = 2,
        [string] $ArtifactsPath,
        [switch] $NoPackaging
    )

    # Existing packaging targets have fixed obj/ and packFromBin paths; an artifacts
    # directory isolates C# compilation only, not nested publish/MSI packaging.
    if ($Configuration -eq 'Release' -and $ArtifactsPath -and -not $NoPackaging) {
        throw 'Release -ArtifactsPath requires -NoPackaging; packaging uses shared output paths.'
    }

    $lockPath = $env:NUMDESTOOLS_BUILD_LOCK_PATH
    if (-not $lockPath) { $lockPath = Join-Path $env:LOCALAPPDATA 'NumDesTools/build/all-build.lock' }
    $lockPath = [IO.Path]::GetFullPath($lockPath)
    $null = [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($lockPath))
    try {
        $buildLock = [IO.File]::Open($lockPath, [IO.FileMode]::OpenOrCreate,
            [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    } catch [IO.IOException] {
        throw "Another full build holds the build lock: $lockPath. 请等上一轮构建结束后重试。"
    }
    $previousProcessorCount = $env:DOTNET_PROCESSOR_COUNT
    $previousCargoJobs = $env:CARGO_BUILD_JOBS
    $env:DOTNET_PROCESSOR_COUNT = "$BuildJobs"
    $env:CARGO_BUILD_JOBS = "$BuildJobs"
    $process = [Diagnostics.Process]::GetCurrentProcess()
    $previousPriority = $process.PriorityClass
    try {
        $process.PriorityClass = [Diagnostics.ProcessPriorityClass]::BelowNormal
    } catch {
        Write-Warning "Could not lower build priority: $($_.Exception.Message)"
    }
    $locationChanged = $false
    try {
        Push-Location -LiteralPath $RepoRoot
        $locationChanged = $true
        $fullBuild = $Configuration -eq 'Release'
        $buildTarget = if ($fullBuild) {
            Join-Path $RepoRoot 'NumDesTools.sln'
        } else {
            Join-Path $RepoRoot 'NumDesTools/NumDesTools.csproj'
        }
        if (-not (Test-Path -LiteralPath $buildTarget -PathType Leaf)) {
            throw "Missing build target: $buildTarget"
        }
        $packaging = $Configuration -eq 'Release' -and -not $NoPackaging
        Assert-NumDesToolsBuildOutputsAvailable -RepoRoot $RepoRoot -Configuration $Configuration `
            -ArtifactsPath $ArtifactsPath -Packaging $packaging

        # Full Rust builds belong to Release; Debug retains the plugin-only path.
        $manifests = @(if ($fullBuild) {
            Get-ChildItem -LiteralPath (Join-Path $RepoRoot 'tools') -Directory |
                ForEach-Object { Join-Path $_.FullName 'Cargo.toml' } |
                Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Sort-Object
        })
        $rustResults = [Collections.Generic.List[object]]::new()
        $index = 0
        foreach ($manifest in $manifests) {
            $index++
            $crateRoot = Split-Path -Parent $manifest
            Write-Host "[Rust $index/$($manifests.Count)] $(Split-Path $crateRoot -Leaf) (Release)" -ForegroundColor Cyan
            # Existing Release launchers and Scanner's copied frontend use target/release.
            $cargoArgs = @('build', '--release', '--locked', '--jobs', "$BuildJobs",
                '--manifest-path', $manifest, '--target-dir', (Join-Path $crateRoot 'target'),
                '--message-format=json-render-diagnostics')
            $executables = [Collections.Generic.List[string]]::new()
            $finished = $false
            & cargo @cargoArgs | ForEach-Object {
                $message = $_ | ConvertFrom-Json -ErrorAction Stop
                if ($message.reason -eq 'compiler-artifact' -and $message.executable) {
                    $executables.Add([IO.Path]::GetFullPath($message.executable))
                } elseif ($message.reason -eq 'build-finished') {
                    $finished = [bool]$message.success
                } elseif ($message.reason -eq 'compiler-message' -and $message.message.rendered) {
                    Write-Host $message.message.rendered
                }
            }
            if ($LASTEXITCODE -ne 0 -or -not $finished) {
                throw "Rust build failed: $manifest (exit $LASTEXITCODE)"
            }
            if ($executables.Count -eq 0) { throw "Rust build produced no executable: $manifest" }
            foreach ($exe in $executables) {
                if (-not (Test-Path -LiteralPath $exe -PathType Leaf) -or (Get-Item -LiteralPath $exe).Length -eq 0) {
                    throw "Missing Rust output: $exe"
                }
            }
            $rustResults.Add([pscustomobject]@{ Manifest = $manifest; Executables = @($executables) })
        }

        Write-Host "[C#] Building $buildTarget ($Configuration) ..." -ForegroundColor Cyan
        $buildArgs = @('build', $buildTarget, '-c', $Configuration, '-m:1', '--disable-build-servers',
            '-p:RunExcelDnaSetDebuggerOptions=false')
        if ($ArtifactsPath) { $buildArgs += @('--artifacts-path', [IO.Path]::GetFullPath($ArtifactsPath)) }
        if ($packaging) {
            # The existing project targets package XLL + Scanner/MSI. Do not call the
            # legacy rename batch with no source (that would rebuild only the plugin).
            $buildArgs += '-p:EnablePackaging=true'
        } else {
            $buildArgs += @('-p:EnablePackaging=false', '-p:RunExcelDnaPack=false',
                '-p:RunPostBuildEvent=Never', '-p:ConflictMenuPackagingInnerBuild=true')
        }
        # Preserve the native error above MSBuild's summary when the WT tab is
        # too short to show it. Successful builds leave no persistent log.
        & dotnet @buildArgs 2>&1 | Tee-Object -Variable csharpBuildOutput | Out-Host
        $dotnetExitCode = $LASTEXITCODE
        if ($dotnetExitCode -ne 0) {
            $logDescription = ''
            try {
                $logDirectory = Join-Path $env:LOCALAPPDATA 'NumDesTools/build'
                [IO.Directory]::CreateDirectory($logDirectory) | Out-Null
                $logPath = Join-Path $logDirectory ("csharp-failure-{0}-{1}.log" -f (Get-Date -Format 'yyyyMMdd-HHmmss-fff'), $PID)
                [IO.File]::WriteAllLines($logPath, [string[]]$csharpBuildOutput, [Text.UTF8Encoding]::new($false))
                $logDescription = "`n构建日志: $logPath"
            } catch {
                $logDescription = "`n无法保存构建日志: $($_.Exception.Message)"
            }
            throw "C# build failed: $buildTarget (exit $dotnetExitCode)$logDescription"
        }
        if ($fullBuild) {
            Write-Host "Build complete: C# solution + $($rustResults.Count) Rust projects." -ForegroundColor Green
            Write-Host 'Rust binaries: tools/<project>/target/release. PATH installation is not changed.'
        } else {
            Write-Host 'Build complete: Debug plugin and project dependencies only; Rust and standalone tools skipped.' -ForegroundColor Green
        }
        if ($packaging) { Write-Host "XLL and Scanner/MSI packaging enabled: $(Join-Path $RepoRoot 'packFromBin')" }
        return [pscustomobject]@{ Configuration = $Configuration; Target = $buildTarget;
            Packaging = $packaging; Rust = @($rustResults) }
    } finally {
        if ($locationChanged) { Pop-Location }
        $env:DOTNET_PROCESSOR_COUNT = $previousProcessorCount
        $env:CARGO_BUILD_JOBS = $previousCargoJobs
        try { $process.PriorityClass = $previousPriority } catch { Write-Warning $_.Exception.Message }
        $process.Dispose()
        $buildLock.Dispose()
    }
}
