[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$TargetPath
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms

function Show-Notice {
    param([string]$Text, [System.Windows.Forms.MessageBoxIcon]$Icon = [System.Windows.Forms.MessageBoxIcon]::Information)
    [void][System.Windows.Forms.MessageBox]::Show(
        $Text,
        'NumDesTools 冲突管理器',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        $Icon
    )
}

try {
    if (-not (Test-Path -LiteralPath $TargetPath)) {
        throw "右键目标已不存在：$TargetPath"
    }

    if (Test-Path -LiteralPath $TargetPath -PathType Container) {
        $probePath = $TargetPath
    }
    else {
        $probePath = [System.IO.Path]::GetDirectoryName($TargetPath)
    }

    $rootOutput = & git -C $probePath rev-parse --show-toplevel 2>$null
    $gitExitCode = $LASTEXITCODE
    if ($gitExitCode -ne 0 -or -not $rootOutput) {
        Show-Notice '右键目标不在可访问的 Git 仓库中。' ([System.Windows.Forms.MessageBoxIcon]::Warning)
        exit 1
    }
    $gitRoot = ([string]$rootOutput).Trim()

    $unmergedOutput = & git -C $gitRoot diff --name-only --diff-filter=U 2>$null
    $gitExitCode = $LASTEXITCODE
    if ($gitExitCode -ne 0) { throw "无法读取仓库冲突状态：$gitRoot" }
    $unmerged = @($unmergedOutput | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)

    $supported = @($unmerged | Where-Object {
        $normalized = $_.Replace('\', '/')
        $fileName = [System.IO.Path]::GetFileName($normalized)
        $fileName.Contains('#') -or $_ -match '(?i)\.(xlsx|xlsm|xll)$'
    })
    if ($supported.Count -eq 0) {
        Show-Notice "此仓库没有可由 NumDesTools 处理的未解决冲突（支持 xlsx/xlsm、xll 及名称含 # 的冲突文件）。`n`n仓库：$gitRoot"
        exit 0
    }

    $stagedOutput = & git -C $gitRoot diff --cached --name-only 2>$null
    $gitExitCode = $LASTEXITCODE
    $staged = @()
    if ($gitExitCode -eq 0) {
        $staged = @($stagedOutput | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
    }

    $conflictList = @($unmerged | Select-Object -First 12) -join "`n"
    if ($unmerged.Count -gt 12) { $conflictList += "`n……另有 $($unmerged.Count - 12) 项" }
    $stagedText = '无'
    if ($staged.Count -gt 0) {
        $stagedText = @($staged | Select-Object -First 8) -join "`n"
        if ($staged.Count -gt 8) { $stagedText += "`n……另有 $($staged.Count - 8) 项" }
    }

    $message = @"
右键目标：$TargetPath
Git 仓库：$gitRoot
未解决冲突：$($unmerged.Count) 项
$conflictList

当前暂存区文件：
$stagedText

继续后会打开 NumDesTools 冲突管理器。它会按现有逻辑自动处理部分 .xll/# 冲突；全部冲突解决并关闭窗口后，还会尝试自动提交。请先确认仓库和暂存区文件。

是否继续？
"@
    $answer = [System.Windows.Forms.MessageBox]::Show(
        $message,
        '确认解决 Git 冲突',
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Warning,
        [System.Windows.Forms.MessageBoxDefaultButton]::Button2
    )
    if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { exit 0 }

    $scannerPath = Join-Path $PSScriptRoot 'NumDesTools.Scanner.exe'
    if (-not (Test-Path -LiteralPath $scannerPath -PathType Leaf)) {
        throw "找不到 Scanner：$scannerPath"
    }

    $historyPath = Join-Path $env:LOCALAPPDATA 'NumDesTools\ConflictManager\recent-repos.json'
    $recent = @()
    if (Test-Path -LiteralPath $historyPath -PathType Leaf) {
        try {
            $recent = @(ConvertFrom-Json -InputObject (Get-Content -LiteralPath $historyPath -Raw))
        }
        catch {
            $recent = @()
        }
    }
    $roots = @($gitRoot)
    foreach ($item in $recent) {
        if ($item -is [string] -and -not [string]::IsNullOrWhiteSpace($item) -and $item -ine $gitRoot -and $roots -notcontains $item) {
            $roots += $item
        }
        if ($roots.Count -ge 10) { break }
    }
    $historyDirectory = Split-Path -Parent $historyPath
    New-Item -ItemType Directory -Path $historyDirectory -Force | Out-Null
    Set-Content -LiteralPath $historyPath -Value (ConvertTo-Json -InputObject $roots -Depth 2) -Encoding UTF8

    $quotedRoot = '"' + $gitRoot.Replace('"', '\"') + '"'
    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = $scannerPath
    $startInfo.Arguments = '--conflict-manager --git-root ' + $quotedRoot
    $startInfo.WorkingDirectory = $gitRoot
    $startInfo.UseShellExecute = $true
    [void][System.Diagnostics.Process]::Start($startInfo)
}
catch {
    Show-Notice $_.Exception.Message ([System.Windows.Forms.MessageBoxIcon]::Error)
    exit 1
}
