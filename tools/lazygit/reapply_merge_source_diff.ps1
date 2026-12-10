#!/usr/bin/env pwsh
# 「重新合并」：lazygit Shift+R 入口。
# 无参数保留丢弃型扫描；-SelectedHash 提供选中、手输、扫描菜单；
# -Hash 指定 merge hash。任何重放均须另行确认。
# 重放核心逻辑（临时 ref + merge --no-commit --no-ff）与 NumDesTools Ribbon 版一致：
# 成功只留暂存区不自动提交；冲突保留 MERGE_HEAD 交人工解决。
param(
    [string]$Hash,
    [AllowEmptyString()][string]$SelectedHash,
    [switch]$ListOnly
)

$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

Write-Host "提示：执行前会检查整个工作区和暂存区（包括未跟踪文件）；大仓库可能耗时数十秒并占用 index.lock。" -ForegroundColor Yellow
Write-Host "在菜单中选择操作即同意检查；无参或直接指定时会在执行前检查。" -ForegroundColor Yellow

# 重放阶段要 merge --no-commit（写 index）：等获焦刷新的 index.lock 释放再启动整个流程
. (Join-Path $PSScriptRoot 'lg_git_lock.ps1')
$lockReady = Wait-GitIndexLock
if (-not $lockReady) { exit 1 }

$script:LastGitExitCode = 0

# ── 流式参数：每批扫 20 条合并；首屏最多扫 100 条、攒够 5 条异常即停 ──
$script:ScanBatchSize = 20
$script:FirstScanLimit = 100
$script:FirstWant = 5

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

# ── 批量扫描（每批 2 次 git 进程：log + log --no-walk）─────────────────────

function Get-MergeBatch {
    param([string]$GitRoot, [int]$Skip, [int]$Count)

    $output = Invoke-GitText -Arguments @(
        'log', '--merges', '--first-parent',
        '--format=%H|%T|%P|%ai|%an|%s',
        "--skip=$Skip", "--max-count=$Count"
    )
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法读取合并提交列表。"
    }

    $batch = @()
    foreach ($line in @($output)) {
        $t = $line.ToString().Trim()
        if (-not $t) { continue }
        $p = $t.Split('|', 6)
        if ($p.Count -lt 6) { continue }
        $parents = ($p[2] -split '\s+') | Where-Object { $_ }
        if ($parents.Count -ne 2) { continue }
        $batch += [pscustomobject]@{
            Sha     = $p[0]
            TreeSha = $p[1]
            P1      = $parents[0]
            P2      = $parents[1]
            Date    = if ($p[3].Length -ge 16) { $p[3].Substring(0, 16) } else { $p[3] }
            Author  = $p[4]
            Message = $p[5]
        }
    }
    return ,$batch
}

function Resolve-ParentMap {
    param([string]$GitRoot, [string[]]$ShaList)

    $map = @{}
    if ($ShaList.Count -eq 0) { return $map }
    $allArgs = @('log', '--no-walk', '--format=%H|%T|%s') + @($ShaList)
    $output = Invoke-GitText -Arguments $allArgs
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法批量解析父提交信息。"
    }
    foreach ($line in @($output)) {
        $t = $line.ToString().Trim()
        if (-not $t) { continue }
        $p = $t.Split('|', 3)
        if ($p.Count -lt 3) { continue }
        $map[$p[0]] = [pscustomobject]@{ TreeSha = $p[1]; Subject = $p[2] }
    }
    return $map
}

# 关系判定（纯内存）：丢弃型⚠ / 完全采纳（剔除）/ 部分采纳▲
function Get-MergeKind {
    param([string]$MergeTree, [string]$P1Tree, [string]$P2Tree)

    if ($MergeTree -eq $P1Tree) { return 'discard' }
    if ($MergeTree -eq $P2Tree) { return 'adopted' }
    return 'partial'
}

# 扫描一批合并（从 Cursor 向后，最多 MaxMerges 条，攒够 Want 条异常即停）；
# 返回新发现条目 + 推进后的游标 + 是否已扫到历史尽头
function Invoke-ScanBatch {
    param([string]$GitRoot, [int]$Cursor, [int]$Want, [int]$MaxMerges)

    $found = @()
    $c = $Cursor
    $scanned = 0
    $done = $false
    while ($found.Count -lt $Want -and $scanned -lt $MaxMerges -and -not $done) {
        $batch = Get-MergeBatch -GitRoot $GitRoot -Skip $c -Count $script:ScanBatchSize
        if ($batch.Count -eq 0) {
            $done = $true
            break
        }
        $c += $batch.Count
        $scanned += $batch.Count
        Write-Host "已扫描 $c 条合并，累计发现 $($found.Count) 条异常..." -ForegroundColor DarkGray

        $parentMap = Resolve-ParentMap -GitRoot $GitRoot -ShaList (
            @($batch | ForEach-Object { @($_.P1, $_.P2) }) | ForEach-Object { $_ }
        )
        foreach ($m in $batch) {
            if (-not $parentMap.ContainsKey($m.P1) -or -not $parentMap.ContainsKey($m.P2)) {
                continue
            }
            $kind = Get-MergeKind -MergeTree $m.TreeSha `
                -P1Tree $parentMap[$m.P1].TreeSha -P2Tree $parentMap[$m.P2].TreeSha
            # 共享分支上"部分采纳"（冲突解决手改）是常态，列出来全是噪音；
            # 只列丢弃型：来源变更被整体丢弃、用户想找回的场景
            if ($kind -ne 'discard') { continue }
            $found += [pscustomobject]@{
                Sha   = $m.Sha
                Label = "⚠丢弃  {0}  {1}  {2}  {3}" -f $m.Sha.Substring(0, 8), $m.Date, $m.Author, $m.Message
            }
        }
        if ($batch.Count -lt $script:ScanBatchSize) {
            $done = $true
        }
    }
    return [pscustomobject]@{
        Found = $found
        Cursor = $c
        Done = $done
    }
}

# TUI 选择（循环友好）：返回 'CONTINUE'（继续加载更早的合并）/ 'QUIT' / 选中条目的 sha
function Select-MergeEntry {
    param([object[]]$Entries, [int]$Cursor, [bool]$Done)

    $continueLabel = if ($Done) { "── 已扫到历史尽头（共 $Cursor 条合并）──" } else { "→ 继续加载更早的合并（已扫 $Cursor 条）" }
    $labels = @($Entries | ForEach-Object { $_.Label })
    if (-not $Done) { $labels += $continueLabel }
    if (Get-Command fzf -ErrorAction SilentlyContinue) {
        $picked = $labels | fzf --height=40% --reverse --prompt='选择要重新合并的 merge commit（Esc 退出）> '
        if ($LASTEXITCODE -ne 0 -or -not $picked) { return 'QUIT' }
        $picked = $picked.ToString()
        # 整行匹配特殊项，避免解析文本（fzf 原样返回选中行，直接等值比较即可）
        if ($picked -eq $continueLabel) { return 'CONTINUE' }
        # label 以两个空格分隔：tag | sha | date | author | message → 取第 2 列 sha
        return (($picked -split '  {1,}')[1].Trim())
    }

    for ($i = 0; $i -lt $labels.Count; $i++) {
        Write-Host ("[{0}] {1}" -f ($i + 1), $labels[$i])
    }
    if (-not $Done) {
        Write-Host ("[c] $continueLabel")
    }
    Write-Host "[q] 退出"
    $answer = Read-Host "输入序号选择"
    if ($answer -eq 'c' -and -not $Done) { return 'CONTINUE' }
    if ($answer -eq 'q' -or -not $answer) { return 'QUIT' }
    $idx = 0
    if (-not [int]::TryParse($answer, [ref]$idx) -or $idx -lt 1 -or $idx -gt $Entries.Count) {
        return 'QUIT'
    }
    return $Entries[$idx - 1].Sha
}

function Assert-WorktreeReady {
    param([string]$GitRoot)
    $branchOutput = Invoke-GitText -Arguments @('symbolic-ref', '--quiet', '--short', 'HEAD')
    if ($script:LastGitExitCode -ne 0 -or [string]::IsNullOrWhiteSpace(($branchOutput | Select-Object -Last 1))) {
        Stop-WithMessage "当前处于 detached HEAD，必须先切换到本地分支。"
    }
    Write-Host "正在检查工作区和暂存区（含未跟踪文件），大仓库可能需要较长时间..." -ForegroundColor Cyan
    $statusOutput = Invoke-GitText -Arguments @('status', '--porcelain=v1', '--untracked-files=all')
    if ($script:LastGitExitCode -ne 0) { Stop-WithMessage "无法读取当前工作区状态。" }
    if (@($statusOutput).Count -gt 0) { Stop-WithMessage "工作区或暂存区不干净；请先妥善处理所有改动后再运行。" }
    $gitDirOutput = Invoke-GitText -Arguments @('rev-parse', '--git-dir')
    if ($script:LastGitExitCode -ne 0) { Stop-WithMessage "无法定位 Git 目录。" }
    $script:gitDir = ($gitDirOutput | Select-Object -Last 1).ToString().Trim()
    if (-not [System.IO.Path]::IsPathRooted($script:gitDir)) { $script:gitDir = Join-Path $GitRoot $script:gitDir }
    $markers = @('MERGE_HEAD', 'CHERRY_PICK_HEAD', 'REVERT_HEAD', 'BISECT_HEAD', 'rebase-merge', 'rebase-apply', 'sequencer')
    foreach ($marker in $markers) {
        if (Test-Path (Join-Path $script:gitDir $marker)) {
            Stop-WithMessage "已有 Git 操作进行中（$marker）；请先手动完成或取消它。"
        }
    }
}

$script:temporaryRef = $null
$script:temporaryCommit = $null
$mergeWasStarted = $false

try {
    $gitRootOutput = Invoke-GitText -Arguments @('rev-parse', '--show-toplevel')
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "当前目录不是 Git 仓库。"
    }
    $gitRoot = ($gitRootOutput | Select-Object -Last 1).ToString().Trim()

    $inverseCommit = $false
    # lazygit 明确传 SelectedHash 时显示菜单；手动无参仍直接扫描。
    if ($PSBoundParameters.ContainsKey('SelectedHash')) {
        if ($PSBoundParameters.ContainsKey('Hash') -or $ListOnly) {
            Stop-WithMessage "-SelectedHash 不能与 -Hash 或 -ListOnly 同时使用。"
        }
        Write-Host "重新合并：重放原合并的来源侧差异；普通提交和 revert 提交不是 merge。" -ForegroundColor Yellow
        Write-Host "重放来源侧差异不等于恢复原合并结果；原冲突解决及手工修改不一定保留。" -ForegroundColor Yellow
        Write-Host "[1] 使用 lazygit 当前选中提交：$SelectedHash"
        Write-Host "[2] 手动输入合并提交 hash"
        Write-Host "[3] 按 tree 关系扫描丢弃型合并（正常合并可能不列出）"
        Write-Host "[4] 逆向应用当前选中的普通提交（适用于回滚提交）"
        Write-Host "[5] 手动输入普通提交 hash 并逆向应用（适用于回滚提交）"
        Write-Host "警告：不能根据提交消息自动识别回滚；选择错误将撤销该普通提交的全部改动。" -ForegroundColor Yellow
        Write-Host "[q] 取消"
        $mode = Read-Host "请选择"
        switch ($mode) {
            '1' { $Hash = $SelectedHash }
            '2' { $Hash = Read-Host "输入原 merge commit 的 hash" }
            '3' { $Hash = $null }
            '4' { $Hash = $SelectedHash; $inverseCommit = $true }
            '5' { $Hash = Read-Host "输入要逆向应用的普通提交 hash"; $inverseCommit = $true }
            default { Stop-WithMessage "已取消，未执行重放。" 0 }
        }
        if ($mode -ne '3' -and [string]::IsNullOrWhiteSpace($Hash)) {
            Stop-WithMessage "未提供 commit hash，未执行操作。"
        }
    }
    elseif ($PSBoundParameters.ContainsKey('Hash') -and [string]::IsNullOrWhiteSpace($Hash)) {
        Stop-WithMessage "未提供 merge commit hash，未执行重放。"
    }

    # ── 确定目标 merge：指定条目模式 / 扫描选择模式 ──────────────────────────
    if ($Hash) {
        if ($Hash -cnotmatch '^[0-9a-fA-F]{4,64}$') {
            Stop-WithMessage "仅接受十六进制 commit hash，不接受 Git 表达式：$Hash"
        }
        if ($inverseCommit) {
            $typeOutput = Invoke-GitText -Arguments @('cat-file', '-t', $Hash)
            if ($script:LastGitExitCode -ne 0 -or ($typeOutput | Select-Object -Last 1).ToString().Trim() -ne 'commit') {
                Stop-WithMessage "hash 必须直接指向有效 commit 对象：$Hash"
            }
        }
        $mergeOutput = Invoke-GitText -Arguments @('rev-parse', '--verify', "$Hash^{commit}")
        if ($script:LastGitExitCode -ne 0) {
            Stop-WithMessage "选中的对象不是有效 commit：$Hash"
        }
        $targetSha = ($mergeOutput | Select-Object -Last 1).ToString().Trim()
    }
    else {
        # 流式扫描 + 循环选择：首屏扫 100 条合并找丢弃型，用户可选 [c] 继续加载更早的历史
        $cursor = 0
        $scanDone = $false
        $allFound = @()
        $targetSha = $null

        # 首屏：攒够 5 条异常或扫满 100 条合并即出列表
        $r = Invoke-ScanBatch -GitRoot $gitRoot -Cursor $cursor -Want $script:FirstWant -MaxMerges $script:FirstScanLimit
        $allFound += $r.Found
        $cursor = $r.Cursor
        $scanDone = $r.Done
        while ($allFound.Count -eq 0 -and -not $scanDone) {
            # 首屏一批内没有任何丢弃型且未扫到底 → 继续向后扫直到有发现或尽头
            $r = Invoke-ScanBatch -GitRoot $gitRoot -Cursor $cursor -Want $script:FirstWant -MaxMerges $script:FirstScanLimit
            $allFound += $r.Found
            $cursor = $r.Cursor
            $scanDone = $r.Done
        }
        if ($allFound.Count -eq 0) {
            Stop-WithMessage "已扫描 $cursor 条合并，没有发现丢弃型合并；这不代表无需重放。可选择逆向应用回滚提交，或指定原 merge 重放来源侧差异，两者结果不同。" 0
        }
        if ($ListOnly) {
            $allFound | ForEach-Object { Write-Host $_.Label }
            exit 0
        }

        # 选择循环：选条目重放 / 继续加载更早历史 / 退出
        while ($true) {
            $picked = Select-MergeEntry -Entries $allFound -Cursor $cursor -Done $scanDone
            if ($picked -eq 'QUIT') {
                Write-Host "已取消。" -ForegroundColor Yellow
                exit 0
            }
            if ($picked -eq 'CONTINUE') {
                if ($scanDone) {
                    Write-Host "已扫描到历史尽头，没有更多合并了。" -ForegroundColor Yellow
                    continue
                }
                $r = Invoke-ScanBatch -GitRoot $gitRoot -Cursor $cursor -Want $script:FirstWant -MaxMerges $script:FirstScanLimit
                $allFound += $r.Found
                $cursor = $r.Cursor
                $scanDone = $r.Done
                continue
            }
            $targetSha = $picked
            $mergeOutput = Invoke-GitText -Arguments @('rev-parse', '--verify', "$targetSha^{commit}")
            if ($script:LastGitExitCode -ne 0) {
                Stop-WithMessage "选中的对象不是有效 commit：$targetSha"
            }
            $targetSha = ($mergeOutput | Select-Object -Last 1).ToString().Trim()
            break
        }
    }

    $parentsOutput = Invoke-GitText -Arguments @('rev-list', '--parents', '-n', '1', $targetSha)
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法读取提交父节点：$targetSha"
    }
    $parentTokens = (($parentsOutput | Select-Object -Last 1).ToString().Trim() -split '\s+')
    if ($inverseCommit) {
        if ($parentTokens.Count -ne 2) {
            Stop-WithMessage "只能逆向应用单父普通提交；根提交和 merge 提交均不支持，未执行操作：$targetSha"
        }
        $headOutput = Invoke-GitText -Arguments @('rev-parse', '--verify', 'HEAD^{commit}')
        if ($script:LastGitExitCode -ne 0) { Stop-WithMessage "无法读取当前分支 HEAD。" }
        $headCommit = ($headOutput | Select-Object -Last 1).ToString().Trim()
        $null = Invoke-GitText -Arguments @('merge-base', '--is-ancestor', $targetSha, $headCommit)
        if ($script:LastGitExitCode -ne 0) { Stop-WithMessage "所选提交不在当前 HEAD 历史中，未执行操作。" }
        $metadata = Invoke-GitText -Arguments @('show', '-s', '--format=提交: %H%n父节点: %P%n作者: %an <%ae>%n时间: %aI%n主题: %s', $targetSha)
        if ($script:LastGitExitCode -ne 0) { Stop-WithMessage "无法读取所选提交元信息。" }
        $paths = Invoke-GitText -Arguments @('diff-tree', '--no-commit-id', '--name-status', '--no-renames', '-r', $parentTokens[1], $targetSha)
        if ($script:LastGitExitCode -ne 0) { Stop-WithMessage "无法读取所选提交的变更路径。" }
        Write-Host "── 将逆向应用的普通提交（并非通过消息判断是否为回滚）：" -ForegroundColor Cyan
        $metadata | Write-Host
        Write-Host "── 该提交涉及的路径：" -ForegroundColor Cyan
        $paths | Write-Host
        Write-Host "警告：将逆向应用该提交全部改动，不等同重放 merge 来源差异；选错提交会撤销它的全部改动，可能冲突，不自动提交。" -ForegroundColor Yellow
        $confirmation = Read-Host "输入 YES 确认逆向应用，其他输入取消"
        if ($confirmation -cne 'YES') { Stop-WithMessage "已取消，未执行逆向操作。" 0 }
        Assert-WorktreeReady -GitRoot $gitRoot
        $headNow = Invoke-GitText -Arguments @('rev-parse', '--verify', 'HEAD^{commit}')
        if ($script:LastGitExitCode -ne 0 -or ($headNow | Select-Object -Last 1).ToString().Trim() -ne $headCommit) {
            Stop-WithMessage "确认期间 HEAD 已变化，请重新检查后运行。"
        }
        Write-Host "正在逆向应用提交 $targetSha ..." -ForegroundColor Cyan
        $revertResult = Invoke-GitText -Arguments @('revert', '--no-commit', $targetSha)
        $revertExit = $script:LastGitExitCode
        $revertResult | Write-Host
        if ($revertExit -ne 0) {
            $unmerged = @(Invoke-GitText -Arguments @('diff', '--name-only', '--diff-filter=U'))
            if ($script:LastGitExitCode -eq 0 -and $unmerged.Count -gt 0) {
                Write-Host "发生冲突，已保留 Git 原生冲突状态；REVERT_HEAD 不一定存在。请检查 git status，人工解决后 git add；不要自动选择 ours/theirs。" -ForegroundColor Yellow
                exit 2
            }
            Stop-WithMessage "逆向操作未完成；请检查上面的 Git 输出及 git status，不要假设工作区未变化。"
        }
        $null = Invoke-GitText -Arguments @('diff', '--cached', '--quiet', '--no-ext-diff')
        if ($script:LastGitExitCode -eq 0) {
            Stop-WithMessage "逆向操作没有产生暂存变更；未恢复任何内容。" 0
        }
        if ($script:LastGitExitCode -ne 1) { Stop-WithMessage "无法确认逆向操作的暂存结果，请检查 git status。" }
        Write-Host "已逆向应用所选提交的变更并暂存，未自动提交；请检查结果后手动提交。" -ForegroundColor Green
        if (Test-Path (Join-Path $script:gitDir 'REVERT_HEAD')) {
            Write-Host "Git 保留了 REVERT_HEAD；检查完成并提交后由 Git 清除，不要手工删除。" -ForegroundColor Yellow
        }
        exit 0
    }
    if ($parentTokens.Count -ne 3) {
        Stop-WithMessage "选中的提交不是双父节点 merge commit（普通提交或 revert 提交不能代替原 merge），未执行任何操作：$targetSha" 0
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
    $null = Invoke-GitText -Arguments @('merge-base', '--is-ancestor', $targetSha, $headCommit)
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "选中的 merge commit 不在当前分支历史中。"
    }

    $treeOutput = Invoke-GitText -Arguments @('rev-parse', "$parent2^{tree}")
    if ($script:LastGitExitCode -ne 0) {
        Stop-WithMessage "无法读取 source parent 的 tree。"
    }
    $sourceTree = ($treeOutput | Select-Object -Last 1).ToString().Trim()

    # 重放前展示将要带回的内容并确认
    $preview = Invoke-GitText -Arguments @(
        'diff-tree', '--no-commit-id', '--name-status', '-r', $mergeBase, $parent2
    )
    Write-Host "── 将被重放的来源变更（merge-base..来源侧）：" -ForegroundColor Cyan
    $preview | Write-Host

    Write-Host "目标 merge：$targetSha；当前 HEAD：$headCommit" -ForegroundColor Cyan
    Write-Host "重放来源侧差异不等于恢复原合并结果；原冲突解决及手工修改不一定保留。" -ForegroundColor Yellow
    Write-Host "警告：将修改工作区和暂存区，可能产生冲突；不会自动提交。" -ForegroundColor Yellow
    $confirmation = Read-Host "输入 YES 确认重放，其他输入取消"
    if ($confirmation -cne 'YES') {
        Stop-WithMessage "已取消，未执行重放。" 0
    }

    # 只在确认后扫描一次，避免确认期间的工作区或 HEAD 变化绕过检查。
    Assert-WorktreeReady -GitRoot $gitRoot
    $headNow = Invoke-GitText -Arguments @('rev-parse', '--verify', 'HEAD^{commit}')
    if ($script:LastGitExitCode -ne 0 -or ($headNow | Select-Object -Last 1).ToString().Trim() -ne $headCommit) {
        Stop-WithMessage "确认期间 HEAD 已变化，请重新检查后运行。"
    }

    $temporaryRef = "refs/lazygit/reapply-merge-source/$([guid]::NewGuid().ToString('N'))"
    $temporaryCommitOutput = Invoke-GitText -Arguments @(
        'commit-tree', $sourceTree, '-p', $mergeBase,
        '-m', "Temporary source tree for reapplying merge $targetSha"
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
        Write-Host "发生冲突：MERGE_HEAD 和 index 冲突状态已保留，请手动解决后 git add，再完成 merge。" -ForegroundColor Yellow
        Write-Host "文本冲突：编辑并移除冲突标记后 git add；xlsx/二进制冲突：用 Ctrl+X（WPF）或 X（TUI）检查并人工决定，绝不自动选择 ours/theirs。" -ForegroundColor Yellow
        Write-Host "解决全部冲突后运行 git commit 完成 merge；不要运行本脚本叠加第二个操作。" -ForegroundColor Yellow
        exit 2
    }

    Write-Host "merge 未完成，且没有检测到 MERGE_HEAD；请检查 git status 和上面的 Git 输出。" -ForegroundColor Red
    exit 1
}
finally {
    if ($script:temporaryRef -and $script:temporaryCommit) {
        $cleanupOutput = Invoke-GitText -Arguments @('update-ref', '-d', $script:temporaryRef, $script:temporaryCommit)
        if ($script:LastGitExitCode -ne 0) {
            $cleanupOutput | Write-Host
            Write-Host "Warning: 临时 ref 未能按 expected hash 删除：$script:temporaryRef" -ForegroundColor Red
        }
    }
}
