#!/usr/bin/env pwsh
#Requires -Version 7.2
<#
.SYNOPSIS
    Debug 仅构建插件及其项目依赖；Release 全量构建并打包。

.DESCRIPTION
    Debug 只构建 NumDesTools.csproj（含 Core 依赖），默认以 /x 启动独立 Excel；-NoLaunch 只构建。
    Release 先构建 tools 下全部 Rust Release，再构建整个 NumDesTools.sln Release。
    Release 默认同时生成 XLL 与 Scanner/MSI；-NoPackaging 只编译。
    Release 指定 -ArtifactsPath 时必须加 -NoPackaging，旧打包链不支持隔离目录。
    不自动部署 PATH 工具，不强制关闭 Excel。

.NOTES
    Windows Terminal Command Palette 调用示例：
    pwsh -NoProfile -ExecutionPolicy Bypass -File "C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\Debug-NumDesTools.ps1"
#>

[CmdletBinding()]
param(
    [ValidateSet('Debug', 'Release')][string]$Configuration = "Debug",
    [switch]$AttachVsCode,
    [switch]$NoBuild,
    [switch]$NoLaunch,
    [switch]$NoPackaging,
    [ValidateRange(1, 4)][int]$BuildJobs = 2,
    [string]$ArtifactsPath
)

# Native dotnet/MSBuild output is UTF-8. Keep its decoder, the console code
# pages and PowerShell's pipe writer aligned even when WT inherited CP936.
$utf8 = [Text.UTF8Encoding]::new($false)
[Console]::InputEncoding = $utf8
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot 'Build-NumDesTools.ps1')

if (-not $NoBuild) {
    $null = Invoke-NumDesToolsBuild -RepoRoot $RepoRoot -Configuration $Configuration `
        -BuildJobs $BuildJobs -ArtifactsPath $ArtifactsPath -NoPackaging:$NoPackaging
}

if ($Configuration -eq 'Release' -or $NoLaunch) {
    Write-Host 'Completed. Excel was not started.' -ForegroundColor Green
    exit 0
}

# Only a requested Debug launch needs an Office installation.
$ExcelPath = "C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE"
if (-not (Test-Path $ExcelPath)) {
    $ExcelPath = "C:\Program Files (x86)\Microsoft Office\root\Office16\EXCEL.EXE"
}
if (-not (Test-Path $ExcelPath)) {
    throw '找不到 EXCEL.EXE；构建已完成，可用 -NoLaunch 仅构建。'
}

if ($ArtifactsPath) {
    $xllCandidates = @(Get-ChildItem -LiteralPath (Join-Path $ArtifactsPath 'bin/NumDesTools') `
        -Filter 'NumDesTools-AddIn64.xll' -Recurse |
        Where-Object { $_.Directory.Name -like 'debug*' })
    if ($xllCandidates.Count -ne 1) { throw '隔离产物中找不到唯一 Debug XLL。' }
    $XllPath = $xllCandidates[0].FullName
} else {
    $XllPath = Join-Path $RepoRoot 'NumDesTools/bin/Debug/net9.0-windows/NumDesTools-AddIn64.xll'
    if (-not (Test-Path -LiteralPath $XllPath -PathType Leaf)) { throw "找不到 XLL: $XllPath" }
}
Write-Host "XLL: $XllPath" -ForegroundColor Cyan

# /x guarantees a separate process instead of opening the debug XLL in a user's
# existing Excel via DDE. Actual locked build outputs are guarded by the helper.
Write-Host "[3/3] Launching a separate Excel instance with Debug XLL ..." -ForegroundColor Cyan
$proc = Start-Process -FilePath $ExcelPath -ArgumentList @('/x', ('"{0}"' -f $XllPath)) -PassThru

Write-Host "Excel PID: $($proc.Id)" -ForegroundColor Green
Write-Host "Excel Path: $ExcelPath" -ForegroundColor Green

# 可选：打开 VS Code 并提示附加
if ($AttachVsCode) {
    Start-Process -FilePath "code" -ArgumentList `"$RepoRoot`" -WindowStyle Hidden
    Write-Host "VS Code 已打开。按 F5 或 Ctrl+Shift+D -> 'Run and Debug' -> '.NET Core Launch (console)'" -ForegroundColor Yellow
}

Write-Host "`n提示：可在 VS Code 中按 Ctrl+Shift+D 选择 '.NET Core Launch (console)' 附加调试。" -ForegroundColor Gray
