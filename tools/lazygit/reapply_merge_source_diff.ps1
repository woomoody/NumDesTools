#!/usr/bin/env pwsh
param(
    [Parameter(Mandatory = $true)]
    [string]$Hash
)

$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$script:LastGitExitCode = 0

function Invoke-GitText {
    param([Parameter(Mandatory = $true)][string[]]$Arguments)

    $env:GIT_MASTER = '1'; $result = & git @Arguments 2>&1
    $script:LastGitExitCode = $LASTEXITCODE
    return $result
}

function Stop-WithMessage {
    param([string]$Message, [int]$ExitCode = 1)

    Write-Host $Message -ForegroundColor $(if ($ExitCode -eq 0) { 'Yellow' } else { 'Red' })
    exit $ExitCode
}

$temporaryRef = $null
$temporaryCommit = $null
$mergeWasStarted = $false

try {
    $gitRootOutput = Invoke-GitText -Arguments @('rev-parse', '--show-toplevel')
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "当前目录不是 Git 仓库。"
    }

    $gitRoot = ($gitRootOutput | Select-Object -Last 1).ToString().Trim()
    $branchOutput = Invoke-GitText -Arguments @('symbolic-ref', '--quiet', '--short', 'HEAD')
    if ($script:LastGitExitCode -ne 0 -or [string]::IsNullOrWhiteSpace(($branchOutput | Select-Object -Last 1))) {
        Stop-WithMessage "当前处于 detached HEAD，必须先切换到本地分支。"
    }

    $statusOutput = Invoke-GitText -Arguments @('status', '--porcelain=v1', '--untracked-files=all')
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法读取当前工作区状态。"
    }
    if (@($statusOutput).Count -gt 0) {
        Stop-WithMessage "工作区不干净；请先提交或暂存外部改动后再运行。"
    }

    $gitDirOutput = Invoke-GitText -Arguments @('rev-parse', '--git-dir')
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法定位 Git 目录。"
    }
    $gitDir = ($gitDirOutput | Select-Object -Last 1).ToString().Trim()
    if (-not [System.IO.Path]::IsPathRooted($gitDir)) {
        $gitDir = Join-Path $gitRoot $gitDir
    }

    $operationMarkers = @(
        'MERGE_HEAD', 'CHERRY_PICK_HEAD', 'REVERT_HEAD', 'BISECT_HEAD',
        'rebase-merge', 'rebase-apply'
    )
    foreach ($marker in $operationMarkers) {
        if (Test-Path (Join-Path $gitDir $marker)) {
            Stop-WithMessage "已有 Git 操作进行中（$marker）；请先手动完成或取消它。"
        }
    }

    $mergeOutput = Invoke-GitText -Arguments @('rev-parse', '--verify', "$Hash^{commit}")
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "选中的对象不是有效 commit：$Hash"
    }
    $mergeCommit = ($mergeOutput | Select-Object -Last 1).ToString().Trim()

    $parentsOutput = Invoke-GitText -Arguments @('rev-list', '--parents', '-n', '1', $mergeCommit)
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法读取提交父节点：$mergeCommit"
    }
    $parentTokens = (($parentsOutput | Select-Object -Last 1).ToString().Trim() -split '\s+')
    if ($parentTokens.Count -ne 3) {
        Stop-WithMessage "选中的提交不是 merge commit，未执行任何操作：$mergeCommit" 0
    }
    $parent1 = $parentTokens[1]
    $parent2 = $parentTokens[2]

    $baseOutput = Invoke-GitText -Arguments @('merge-base', $parent1, $parent2)
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法计算 merge commit 两个父节点的公共祖先。"
    }
    $mergeBase = ($baseOutput | Select-Object -Last 1).ToString().Trim()

    $headOutput = Invoke-GitText -Arguments @('rev-parse', '--verify', 'HEAD^{commit}')
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法读取当前分支 HEAD。"
    }
    $headCommit = ($headOutput | Select-Object -Last 1).ToString().Trim()
    $null = Invoke-GitText -Arguments @('merge-base', '--is-ancestor', $mergeCommit, $headCommit)
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "选中的 merge commit 不在当前分支历史中。"
    }

    $treeOutput = Invoke-GitText -Arguments @('rev-parse', "$parent2^{tree}")
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法读取 source parent 的 tree。"
    }
    $sourceTree = ($treeOutput | Select-Object -Last 1).ToString().Trim()

    $temporaryRef = "refs/lazygit/reapply-merge-source/$([guid]::NewGuid().ToString('N'))"
    $temporaryCommitOutput = Invoke-GitText -Arguments @(
        'commit-tree', $sourceTree, '-p', $mergeBase,
        '-m', "Temporary source tree for reapplying merge $mergeCommit"
    )
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法创建临时 source commit。"
    }
    $temporaryCommit = ($temporaryCommitOutput | Select-Object -Last 1).ToString().Trim()

    $null = Invoke-GitText -Arguments @('update-ref', $temporaryRef, $temporaryCommit)
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法创建临时 ref。"
    }

    $currentTreeOutput = Invoke-GitText -Arguments @('rev-parse', 'HEAD^{tree}')
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法读取当前 HEAD 的 tree。"
    }
    $currentTree = ($currentTreeOutput | Select-Object -Last 1).ToString().Trim()
    $plannedTreeOutput = Invoke-GitText -Arguments @('merge-tree', '--write-tree', 'HEAD', $temporaryRef)
    if ($script:LastGitExitCode -eq 0) {
        $plannedTree = ($plannedTreeOutput | Select-Object -Last 1).ToString().Trim()
        if ($plannedTree -eq $currentTree) {
            Write-Host "source-side diff 已经存在于当前分支；无需操作。" -ForegroundColor Green
            exit 0
        }
    }

    Write-Host "正在按公共祖先 $mergeBase 重新应用 merge 来源差异到当前分支..." -ForegroundColor Cyan
    $mergeResult = Invoke-GitText -Arguments @(
        'merge', '--no-commit', '--no-ff', '--no-edit', $temporaryRef
    )
    $mergeResult | Write-Host
    $mergeWasStarted = Test-Path (Join-Path $gitDir 'MERGE_HEAD')

    if ($script:LastGitExitCode -eq 0) {
        if ($mergeWasStarted) {
            $null = Invoke-GitText -Arguments @('merge', '--quit')
            if ($script:LastGitExitCode -ne 0) {
                Stop-WithMessage "source diff 已应用，但无法清除 merge bookkeeping；请检查 MERGE_HEAD。"
            }
        }
        Write-Host "source diff 已应用并保留在 index 中，未自动提交。" -ForegroundColor Green
        Write-Host "完成检查后手动 git commit；若包含 xlsx，请使用 Ctrl+X（WPF）或 X（TUI）人工选择，不要自动选 ours/theirs。" -ForegroundColor Yellow
        exit 0
    }

    if ($mergeWasStarted) {
        $scannerPath = 'C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\NumDesTools.Scanner\bin\Debug\net9.0-windows\NumDesTools.Scanner.exe'
        if (Test-Path -LiteralPath $scannerPath) {
            Write-Host "尝试用 NumDesTools 做语义 no-op xlsx 解析（不改写真实差异）..." -ForegroundColor Cyan
            & $scannerPath --conflict-semantic-noop --git-root $gitRoot
            $semanticExitCode = $LASTEXITCODE
            if ($semanticExitCode -ne 0 -and $semanticExitCode -ne 2) {
                Write-Host "NumDesTools 语义 no-op 命令失败，保留原始冲突状态。" -ForegroundColor Yellow
            }
        }

        Write-Host "发生冲突：MERGE_HEAD 和 index 冲突状态已保留，请手动解决后 git add，再完成 merge。" -ForegroundColor Yellow
        Write-Host "文本冲突：编辑并移除冲突标记后 git add；xlsx/二进制冲突：用 Ctrl+X（WPF）或 X（TUI）检查并人工决定，绝不自动选择 ours/theirs。" -ForegroundColor Yellow
        Write-Host "解决全部冲突后运行 git commit 完成 merge；不要运行本脚本叠加第二个操作。" -ForegroundColor Yellow
        exit 2
    }

    Write-Host "merge 未完成，且没有检测到 MERGE_HEAD；请检查 git status 和上面的 Git 输出。" -ForegroundColor Red
    exit 1
}
finally {
    if ($temporaryRef -and $temporaryCommit) {
        $cleanupOutput = Invoke-GitText -Arguments @('update-ref', '-d', $temporaryRef, $temporaryCommit)
        if ($script:LastGitExitCode -ne 0) {
            $cleanupOutput | Write-Host
            Write-Host "Warning: 临时 ref 未能按 expected hash 删除：$temporaryRef" -ForegroundColor Red
        }
    }
}
