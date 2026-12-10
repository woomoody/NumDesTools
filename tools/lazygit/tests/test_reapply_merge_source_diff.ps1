#!/usr/bin/env pwsh
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
$env:GIT_MASTER = '1'

$root = Join-Path $env:TMPDIR "lazygit-reapply-$([guid]::NewGuid().ToString('N'))"
New-Item -ItemType Directory -Path $root | Out-Null

function Invoke-TestGit {
    param([Parameter(Mandatory = $true)][string[]]$Arguments)
    $env:GIT_MASTER = '1'; $output = & git -C $root @Arguments 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "git $($Arguments -join ' ') failed:`n$($output -join "`n")"
    }
    return $output
}

function Assert-Test {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw "ASSERTION FAILED: $Message" }
    Write-Host "PASS: $Message" -ForegroundColor Green
}

function Invoke-GatedSourceRace {
    param([string]$ScriptPath, [string]$Target, [string]$Kind)
    $before = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()
    $trace = Join-Path $root ".git\source-race-$Kind.jsonl"
    $changedFile = Join-Path $root 'during-confirmation.txt'
    $psi = [System.Diagnostics.ProcessStartInfo]::new()
    $psi.FileName = 'pwsh'
    foreach ($arg in @('-NoProfile', '-File', $ScriptPath, '-Hash', $Target)) { [void]$psi.ArgumentList.Add($arg) }
    $psi.WorkingDirectory = $root
    $psi.UseShellExecute = $false
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
    $psi.Environment['GIT_TRACE2_EVENT'] = $trace
    $child = [System.Diagnostics.Process]::Start($psi)
    try {
        $errorTask = $child.StandardError.ReadToEndAsync()
        $beforePrompt = [System.Collections.Generic.List[string]]::new()
        $seen = $false
        while ($true) {
            $task = $child.StandardOutput.ReadLineAsync()
            if (-not $task.Wait(20000)) { throw 'source confirmation gate timed out' }
            $line = $task.Result
            if ($null -eq $line) { break }
            $beforePrompt.Add($line)
            if ($line -match '警告：将修改工作区和暂存区') { $seen = $true; break }
        }
        if (-not $seen) { throw 'source confirmation gate was not reached' }
        if ($Kind -eq 'file') {
            Set-Content -LiteralPath $changedFile -Value 'created during source confirmation'
            $expectedHead = $before
        } elseif ($Kind -eq 'head') {
            Invoke-TestGit @('commit', '--allow-empty', '-m', 'head changed during confirmation') | Out-Null
            $expectedHead = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()
            if ($expectedHead -eq $before) { throw 'fixture failed to change HEAD' }
        } else {
            $expectedHead = $before
        }
        $child.StandardInput.WriteLine($(if ($Kind -eq 'cancel') { 'n' } else { 'YES' })); $child.StandardInput.Close()
        $outTask = $child.StandardOutput.ReadToEndAsync()
        if (-not $child.WaitForExit(20000)) { throw 'source gated process did not exit' }
        $out = ($beforePrompt -join "`n") + "`n" + $outTask.GetAwaiter().GetResult()
        $traceText = Get-Content -LiteralPath $trace -Raw
        $traceEvents = @(Get-Content -LiteralPath $trace | ForEach-Object { $_ | ConvertFrom-Json })
        $statusCount = @($traceEvents | Where-Object { $_.event -eq 'start' -and $_.argv -contains 'status' }).Count
        $actualHead = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()
        $staged = @(Invoke-TestGit @('diff', '--cached', '--name-only'))
        $refs = @(Invoke-TestGit @('for-each-ref', '--format=%(refname)', 'refs/lazygit/reapply-merge-source/'))
        return [pscustomobject]@{
            ExitCode = $child.ExitCode; Output = $out; Trace = $traceText
            HeadPreserved = $actualHead -eq $expectedHead
            FilePreserved = $Kind -ne 'file' -or (Test-Path -LiteralPath $changedFile)
            StagedCount = $staged.Count; RefCount = $refs.Count; StatusCount = $statusCount
            MergeHead = Test-Path (Join-Path $root '.git\MERGE_HEAD')
        }
    } finally {
        if (-not $child.HasExited) { $child.Kill(); $child.WaitForExit() }
        $child.Dispose()
        Remove-Item -LiteralPath $changedFile -ErrorAction SilentlyContinue
        Invoke-TestGit @('reset', '--hard', $before) | Out-Null
        Remove-Item -LiteralPath $trace -ErrorAction SilentlyContinue
    }
}

try {
    Invoke-TestGit @('init', '-b', 'A') | Out-Null
    Invoke-TestGit @('config', 'user.name', 'LazyGit test') | Out-Null
    Invoke-TestGit @('config', 'user.email', 'lazygit-test@example.invalid') | Out-Null

    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "base`n"
    Invoke-TestGit @('add', 'shared.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'base') | Out-Null
    $initial = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()

    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "main change`n"
    Invoke-TestGit @('add', 'shared.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'main side') | Out-Null
    $mainParent = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()

    Invoke-TestGit @('switch', '-c', 'B', $initial) | Out-Null
    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "source change`n"
    Set-Content -LiteralPath (Join-Path $root 'source-only.txt') -Value "source-only change`n"
    Invoke-TestGit @('add', 'shared.txt', 'source-only.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'source side') | Out-Null
    $sourceParent = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()

    Invoke-TestGit @('switch', 'A') | Out-Null
    $tree = (Invoke-TestGit @('rev-parse', "$mainParent^{tree}") | Select-Object -Last 1).ToString().Trim()
    $faultyMerge = (Invoke-TestGit @('commit-tree', $tree, '-p', $mainParent, '-p', $sourceParent, '-m', 'faulty merge (source discarded)') | Select-Object -Last 1).ToString().Trim()
    Invoke-TestGit @('update-ref', 'refs/heads/A', $faultyMerge) | Out-Null
    Invoke-TestGit @('switch', '--detach', $faultyMerge) | Out-Null
    Invoke-TestGit @('switch', 'A') | Out-Null

    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "later B change`n"
    Invoke-TestGit @('add', 'shared.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'later B change') | Out-Null


    $scriptPath = Join-Path $PSScriptRoot '..\reapply_merge_source_diff.ps1'
    Push-Location -LiteralPath $root
    try {
        $oldFzfOptions = $env:FZF_DEFAULT_OPTS
        $env:FZF_DEFAULT_OPTS = '--filter=never-match-test-only'
        try { $menuOutput = @('q' | & pwsh -NoProfile -ExecutionPolicy Bypass -File $scriptPath -SelectedHash $faultyMerge 2>&1) -join "`n" }
        finally { $env:FZF_DEFAULT_OPTS = $oldFzfOptions }
        Assert-Test ($LASTEXITCODE -eq 0 -and $menuOutput -match '当前选中' -and $menuOutput -match '手动' -and $menuOutput -match '扫描') 'selected hash opens an explicit three-mode menu'
        Assert-Test ($menuOutput -match '不等于.*合并结果') 'menu distinguishes source diff replay from restoring the original merge result'
        Assert-Test ($menuOutput -match '工作区' -and $menuOutput -match 'index.lock' -and $menuOutput -match '耗时') 'menu warns about expensive worktree scan before selection'
        Assert-Test ($menuOutput -match '\[4\]' -and $menuOutput -match '\[5\]' -and $menuOutput -notmatch '正在检查工作区') 'menu exposes inverse choices without scanning before selection'
        Assert-Test ((Invoke-TestGit @('status', '--porcelain')) -join "`n" -eq '') 'quitting menu leaves worktree clean'
        $selectedOutput = @(@('1', 'n') | & pwsh -NoProfile -File $scriptPath -SelectedHash $faultyMerge 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $selectedOutput -match '目标 merge' -and $selectedOutput -match '已取消') 'selected merge shows preview and supports confirmation cancellation'
        $manualOutput = @(@('2', $faultyMerge, 'n') | & pwsh -NoProfile -File $scriptPath -SelectedHash $mainParent 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $manualOutput -match $faultyMerge -and $manualOutput -match '目标 merge') 'manual hash overrides selected commit and reaches preview'
        $invalidOutput = @(@('2', 'HEAD~1') | & pwsh -NoProfile -File $scriptPath -SelectedHash $faultyMerge 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $invalidOutput -match '不接受 Git 表达式') 'manual hash rejects Git expressions'
        $invalidOutput = @(& pwsh -NoProfile -File $scriptPath -Hash 'HEAD' 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $invalidOutput -match '不接受 Git 表达式') 'direct hash rejects Git expressions'
        $missingOutput = @(& pwsh -NoProfile -File $scriptPath -Hash ('0' * 40) 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $missingOutput -match '不是有效 commit') 'missing hexadecimal object is rejected'
        $ordinaryOutput = @('1' | & pwsh -NoProfile -File $scriptPath -SelectedHash $mainParent 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $ordinaryOutput -match '不是双父节点 merge' -and $ordinaryOutput -notmatch '目标 merge') 'selected ordinary commit is rejected before preview'
        $listOutput = @(& pwsh -NoProfile -File $scriptPath -ListOnly 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $listOutput -match '丢弃' -and $listOutput -match $faultyMerge.Substring(0, 8)) 'list-only preserves discarded-merge scanning'
        $oldFzfOptions = $env:FZF_DEFAULT_OPTS
        $env:FZF_DEFAULT_OPTS = '--filter=' + $faultyMerge.Substring(0, 8)
        try {
            $scanOutput = @(@('3', 'n') | & pwsh -NoProfile -File $scriptPath -SelectedHash $mainParent 2>&1) -join "`n"
            Assert-Test ($LASTEXITCODE -eq 0 -and $scanOutput -match '目标 merge' -and $scanOutput -match '已取消') 'menu scanning reaches the same discard candidate and confirmation'
            $defaultOutput = @('n' | & pwsh -NoProfile -File $scriptPath 2>&1) -join "`n"
            Assert-Test ($LASTEXITCODE -eq 0 -and $defaultOutput -match '目标 merge' -and $defaultOutput -match '已取消') 'no-argument invocation retains scanning'
        }
        finally { $env:FZF_DEFAULT_OPTS = $oldFzfOptions }
        Assert-Test ((Invoke-TestGit @('status', '--porcelain')) -join "`n" -eq '') 'invalid inputs and cancelled previews leave worktree clean'
        $cancelOutput = 'n' | & pwsh -NoProfile -ExecutionPolicy Bypass -File $scriptPath -Hash $faultyMerge 2>&1
        $cancelExitCode = $LASTEXITCODE
        Assert-Test ($cancelExitCode -eq 0) 'declining direct hash replay cancels before merge'
        Assert-Test ((Invoke-TestGit @('status', '--porcelain')) -join "`n" -eq '') 'declining leaves worktree and index clean'
        Assert-Test (-not (Test-Path (Join-Path $root '.git\MERGE_HEAD'))) 'declining leaves no merge in progress'
        Assert-Test (@(Invoke-TestGit @('for-each-ref', '--format=%(refname)', 'refs/lazygit/reapply-merge-source/')).Count -eq 0) 'declining creates no temporary ref'
        Assert-Test (($cancelOutput -join "`n") -notmatch '正在检查工作区') 'cancelled source preview skips worktree scan'
        $cancelRace = Invoke-GatedSourceRace -ScriptPath $scriptPath -Target $faultyMerge -Kind 'cancel'
        Assert-Test ($cancelRace.ExitCode -eq 0 -and $cancelRace.StatusCount -eq 0 -and $cancelRace.Output -match '已取消' -and $cancelRace.Trace -notmatch '"commit-tree"|"update-ref"|"merge"') 'cancelled source preview launches no git status or write operation'
        $raceFailures = @()
        foreach ($kind in @('file', 'head')) {
            $race = Invoke-GatedSourceRace -ScriptPath $scriptPath -Target $faultyMerge -Kind $kind
            $expectedMessage = if ($kind -eq 'file') { '不干净' } else { 'HEAD 已变化' }
            $ok = $race.ExitCode -ne 0 -and $race.Output -match $expectedMessage -and
                $race.HeadPreserved -and $race.FilePreserved -and $race.StagedCount -eq 0 -and
                $race.RefCount -eq 0 -and -not $race.MergeHead -and $race.StatusCount -eq 1 -and
                $race.Trace -match '"event":"version"' -and
                $race.Trace -notmatch '"commit-tree"|"update-ref"|"merge"'
            if ($ok) { Write-Host "PASS: source $kind race stops before temporary commit/ref and merge" }
            else {
                Write-Host "FAIL: source $kind race: exit=$($race.ExitCode); expected=$expectedMessage; merge=$($race.MergeHead); staged=$($race.StagedCount); invoked write=$($race.Trace -match '"commit-tree"|"update-ref"|"merge"')"
                $raceFailures += $kind
            }
        }
        Assert-Test ($raceFailures.Count -eq 0) 'source confirmation races fail closed without temporary Git writes'
        'YES' | & pwsh -NoProfile -ExecutionPolicy Bypass -File $scriptPath -Hash $faultyMerge
        $scriptExitCode = $LASTEXITCODE
    }
    finally {
        Pop-Location
    }
    Assert-Test ($scriptExitCode -eq 2) 'reapply reports the expected text conflict'

    $gitDir = (Invoke-TestGit @('rev-parse', '--git-dir') | Select-Object -Last 1).ToString().Trim()
    if (-not [System.IO.Path]::IsPathRooted($gitDir)) {
        $gitDir = Join-Path $root $gitDir
    }
    Assert-Test (Test-Path (Join-Path $gitDir 'MERGE_HEAD')) 'MERGE_HEAD is retained for manual completion'
    $unmerged = @(Invoke-TestGit @('diff', '--name-only', '--diff-filter=U'))
    Assert-Test ($unmerged -contains 'shared.txt') 'conflicting source-side file remains unmerged'
    $stagedSource = @(Invoke-TestGit @('diff', '--cached', '--name-only'))
    Assert-Test ($stagedSource -contains 'source-only.txt') 'non-conflicting source-side file is staged'

    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "source change`n"
    Invoke-TestGit @('add', 'shared.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'repair source content') | Out-Null
    $mergeHeadPath = Join-Path $gitDir 'MERGE_HEAD'
    Assert-Test (-not (Test-Path $mergeHeadPath)) 'repair commit clears merge bookkeeping'
    $repairStatus = @(Invoke-TestGit @('status', '--porcelain', '--untracked-files=all'))
    Assert-Test ($repairStatus.Count -eq 0) 'repair commit leaves a clean worktree before no-op check'

    Push-Location -LiteralPath $root
    try {
        'YES' | & pwsh -NoProfile -ExecutionPolicy Bypass -File $scriptPath -Hash $faultyMerge
        $repeatExitCode = $LASTEXITCODE
    }
    finally {
        Pop-Location
    }
    Assert-Test ($repeatExitCode -eq 0) 'reapplying after the repair commit is a no-op'
    Assert-Test ((Invoke-TestGit @('status', '--porcelain')) -join "`n" -eq '') 'no-op leaves a clean worktree'

    $ordinaryCommit = $sourceParent
    Push-Location -LiteralPath $root
    try {
        $ordinaryText = @(& pwsh -NoProfile -ExecutionPolicy Bypass -File $scriptPath -Hash $ordinaryCommit 2>&1) -join "`n"
        $ordinaryExitCode = $LASTEXITCODE
    }
    finally {
        Pop-Location
    }
    Assert-Test ($ordinaryExitCode -eq 0 -and $ordinaryText -match '不是双父节点 merge') 'ordinary commit is ignored without changing the worktree'
    Assert-Test ((Invoke-TestGit @('status', '--porcelain')) -join "`n" -eq '') 'ignored ordinary commit leaves a clean worktree'
    Invoke-TestGit @('switch', '-c', 'normal-merge-reverted', $initial) | Out-Null
    Invoke-TestGit @('merge', '--no-ff', '--no-edit', $sourceParent) | Out-Null
    $normalMerge = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()
    Invoke-TestGit @('revert', '-m', '1', '--no-edit', $normalMerge) | Out-Null
    $revertCommit = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()
    Push-Location -LiteralPath $root
    try {
        $notAncestor = @(& pwsh -NoProfile -File $scriptPath -Hash $faultyMerge 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $notAncestor -match '不在当前分支历史') 'unreachable merge is rejected before writing'
        $revertOutput = @('1' | & pwsh -NoProfile -File $scriptPath -SelectedHash $revertCommit 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $revertOutput -match '不是双父节点 merge') 'selected revert commit is not mistaken for the original merge'
        $listOutput = @(& pwsh -NoProfile -File $scriptPath -ListOnly 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $listOutput -notmatch $normalMerge.Substring(0, 8)) 'normal merged then reverted commit is not a discarded-merge scan result'
        Assert-Test ($listOutput -match '不代表.*无需重放') 'empty scan does not imply that reverted merges need no replay'
        Assert-Test ($listOutput -match '逆向.*回滚提交') 'empty scan explains that inverse revert differs from source replay'
        foreach ($mode in @('selected', 'manual', 'direct')) {
            if ($mode -eq 'selected') {
                $runOutput = @(@('1', 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $normalMerge 2>&1) -join "`n"
            } elseif ($mode -eq 'manual') {
                $runOutput = @(@('2', $normalMerge, 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $revertCommit 2>&1) -join "`n"
            } else {
                $runOutput = @('YES' | & pwsh -NoProfile -File $scriptPath -Hash $normalMerge 2>&1) -join "`n"
            }
            $runExit = $LASTEXITCODE
            Assert-Test ($runExit -eq 0 -and $runOutput -match '已应用并保留在 index') "$mode replays normal merge after revert"
            $staged = @(Invoke-TestGit @('diff', '--cached', '--name-only'))
            Assert-Test ($staged -contains 'shared.txt' -and $staged -contains 'source-only.txt') "$mode stages both source changes"
            Assert-Test (-not (Test-Path (Join-Path $root '.git\MERGE_HEAD'))) "$mode successful replay leaves no merge bookkeeping"
            Assert-Test (@(Invoke-TestGit @('for-each-ref', '--format=%(refname)', 'refs/lazygit/reapply-merge-source/')).Count -eq 0) "$mode cleans up its temporary ref"
            Assert-Test ((Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim() -eq $revertCommit) "$mode does not commit automatically"
            Invoke-TestGit @('reset', '--hard', $revertCommit) | Out-Null
        }
    } finally { Pop-Location }

    # A real conflicted merge with a hand-authored result, then a custom-message revert.
    Invoke-TestGit @('switch', '-c', 'manual-resolution-reverted', $mainParent) | Out-Null
    $null = & git -C $root merge --no-ff --no-commit $sourceParent 2>&1
    Assert-Test ($LASTEXITCODE -ne 0) 'fixture creates a genuine merge conflict'
    Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "hand resolved merge result`n"
    Set-Content -LiteralPath (Join-Path $root 'extra.txt') -Value "manual merge-only content`n"
    Invoke-TestGit @('add', 'shared.txt', 'source-only.txt', 'extra.txt') | Out-Null
    Invoke-TestGit @('commit', '-m', 'hand resolved merge') | Out-Null
    $customMerge = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()
    $customTree = (Invoke-TestGit @('rev-parse', 'HEAD^{tree}') | Select-Object -Last 1).ToString().Trim()
    $sourceTree = (Invoke-TestGit @('rev-parse', "$sourceParent^{tree}") | Select-Object -Last 1).ToString().Trim()
    Assert-Test ($customTree -ne $sourceTree) 'fixture hand-resolved merge tree differs from source tree'
    Invoke-TestGit @('revert', '-m', '1', '--no-commit', $customMerge) | Out-Null
    Invoke-TestGit @('commit', '-m', '回退上次配置整合') | Out-Null
    $customRevert = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()
    Push-Location -LiteralPath $root
    try {
        $cancelInverse = @(@('4', 'no') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customRevert 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $cancelInverse -match '已取消') 'inverse preview can be cancelled'
        Assert-Test ($cancelInverse -match $customRevert -and $cancelInverse -match $customMerge -and $cancelInverse -match 'LazyGit test' -and $cancelInverse -match '回退上次配置整合' -and $cancelInverse -match 'extra.txt' -and $cancelInverse -match 'shared.txt') 'inverse preview includes exact commit, parent, author, subject and paths'
        Assert-Test ($cancelInverse -match 'index.lock' -and $cancelInverse -match '选择错误将撤销' -and $cancelInverse -match '不能根据提交消息') 'inverse warns about scan cost and whole-commit risk'
        Assert-Test ((Invoke-TestGit @('status', '--porcelain')) -join "`n" -eq '') 'cancelled inverse leaves worktree and index unchanged'
        # Gate at the actual confirmation prompt, then introduce an unrelated untracked file.
        $psi = [System.Diagnostics.ProcessStartInfo]::new()
        $psi.FileName = 'pwsh'
        foreach ($arg in @('-NoProfile', '-File', $scriptPath, '-SelectedHash', $customRevert)) { [void]$psi.ArgumentList.Add($arg) }
        $psi.WorkingDirectory = $root
        $psi.UseShellExecute = $false
        $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
        $child = [System.Diagnostics.Process]::Start($psi)
        try {
            $errorTask = $child.StandardError.ReadToEndAsync()
            $child.StandardInput.WriteLine('4'); $child.StandardInput.Flush()
            $seenPrompt = $false
            while ($true) {
                $lineTask = $child.StandardOutput.ReadLineAsync()
                Assert-Test ($lineTask.Wait(20000)) 'confirmation output arrives within deadline'
                $line = $lineTask.Result
                if ($null -eq $line) { break }
                if ($line -match '选错提交会撤销') { $seenPrompt = $true; break }
            }
            Assert-Test $seenPrompt 'confirmation gate was reached before injecting concurrent change'
            Set-Content -LiteralPath (Join-Path $root 'race.txt') -Value 'created during confirmation'
            $child.StandardInput.WriteLine('YES'); $child.StandardInput.Close()
            $outputTask = $child.StandardOutput.ReadToEndAsync()
            Assert-Test ($child.WaitForExit(20000)) 'gated inverse process exits'
            $raceOutput = $outputTask.GetAwaiter().GetResult()
            Assert-Test ($child.ExitCode -ne 0 -and $raceOutput -match '不干净') 'new worktree change during confirmation blocks inverse'
            Assert-Test ((Invoke-TestGit @('diff', '--cached', '--name-only') | Out-String).Trim() -eq '') 'concurrent change does not result in staged inverse'
        } finally {
            if (-not $child.HasExited) { $child.Kill(); $child.WaitForExit() }
            $child.Dispose()
            Remove-Item -LiteralPath (Join-Path $root 'race.txt') -ErrorAction SilentlyContinue
        }
        $badExpression = @(@('5', 'HEAD~1') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customRevert 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $badExpression -match '不接受 Git 表达式') 'inverse rejects revision expressions'
        $badMerge = @('4' | & pwsh -NoProfile -File $scriptPath -SelectedHash $customMerge 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $badMerge -match '单父普通提交') 'inverse rejects merge commits'
        $badRoot = @('4' | & pwsh -NoProfile -File $scriptPath -SelectedHash $initial 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $badRoot -match '单父普通提交') 'inverse rejects root commits'
        $unreachable = @('4' | & pwsh -NoProfile -File $scriptPath -SelectedHash $revertCommit 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $unreachable -match '不在当前 HEAD 历史') 'inverse rejects commits outside HEAD ancestry'
        $inverseOutput = @(@('4', 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customRevert 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $inverseOutput -match '逆向' -and $inverseOutput -match '暂存') 'selected revert inverse applies without committing'
        Assert-Test ($inverseOutput -match '正在检查工作区') 'inverse reports when the worktree scan starts'
        if (Test-Path (Join-Path $gitDir 'REVERT_HEAD')) {
            Assert-Test ($inverseOutput -match 'REVERT_HEAD' -and $inverseOutput -match '提交后') 'successful inverse explains retained REVERT_HEAD and how it clears'
        }
        Assert-Test ((Invoke-TestGit @('write-tree') | Select-Object -Last 1).ToString().Trim() -eq $customTree) 'inverse restores the exact original hand-resolved merge tree'
        Assert-Test ((Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim() -eq $customRevert) 'inverse leaves HEAD unchanged'
        $repeatDirty = @(@('4', 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customRevert 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $repeatDirty -match '不干净') 'repeating with staged changes is refused'
        Assert-Test ((Invoke-TestGit @('write-tree') | Select-Object -Last 1).ToString().Trim() -eq $customTree) 'refusal preserves staged result'
        Invoke-TestGit @('reset', '--hard', $customRevert) | Out-Null
        $manualInverse = @(@('5', $customRevert, 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customMerge 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $manualInverse -match '并暂存') 'manual hash inverse applies'
        Assert-Test ((Invoke-TestGit @('write-tree') | Select-Object -Last 1).ToString().Trim() -eq $customTree) 'manual hash restores exact merge tree rather than source tree'
        Invoke-TestGit @('commit', '-m', 'restore manual merge result') | Out-Null
        $repeatClean = @(@('4', 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customRevert 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 0 -and $repeatClean -match '没有产生暂存变更' -and $repeatClean -notmatch '并暂存') 'repeating after commit reports no changes, not success'
        Assert-Test ((Invoke-TestGit @('status', '--porcelain')) -join "`n" -eq '') 'repeated no-op leaves worktree clean'
        Invoke-TestGit @('reset', '--hard', $customRevert) | Out-Null
        Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "uncommitted edit`n"
        $dirty = @(@('4', 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customRevert 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $dirty -match '不干净') 'unstaged worktree changes are refused'
        Assert-Test ((Get-Content -LiteralPath (Join-Path $root 'shared.txt') -Raw) -match 'uncommitted edit') 'refusal preserves unstaged worktree content'
        Invoke-TestGit @('reset', '--hard', $customRevert) | Out-Null
        Set-Content -LiteralPath (Join-Path $root 'untracked.txt') -Value 'untracked'
        $untracked = @(@('4', 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customRevert 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $untracked -match '不干净') 'untracked files are refused'
        Remove-Item -LiteralPath (Join-Path $root 'untracked.txt')
        New-Item -ItemType Directory -Path (Join-Path $gitDir 'sequencer') | Out-Null
        $ongoing = @(@('4', 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customRevert 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -ne 0 -and $ongoing -match '已有 Git 操作进行中') 'existing sequencer prevents inverse'
        Remove-Item -LiteralPath (Join-Path $gitDir 'sequencer') -Recurse -Force
        Set-Content -LiteralPath (Join-Path $root 'shared.txt') -Value "later independent change`n"
        Invoke-TestGit @('add', 'shared.txt') | Out-Null
        Invoke-TestGit @('commit', '-m', 'later independent change') | Out-Null
        $conflictHead = (Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()
        $conflictOutput = @(@('4', 'YES') | & pwsh -NoProfile -File $scriptPath -SelectedHash $customRevert 2>&1) -join "`n"
        Assert-Test ($LASTEXITCODE -eq 2 -and $conflictOutput -match '发生冲突' -and $conflictOutput -match 'REVERT_HEAD 不一定存在') 'inverse reports conflicts without promising REVERT_HEAD'
        Assert-Test (@(Invoke-TestGit @('diff', '--name-only', '--diff-filter=U')) -contains 'shared.txt') 'inverse preserves unmerged index entries'
        Assert-Test ((Invoke-TestGit @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim() -eq $conflictHead) 'inverse conflict does not commit'
        Invoke-TestGit @('reset', '--hard', $conflictHead) | Out-Null
    } finally { Pop-Location }
    Write-Host "Temporary scenario passed. Repo: $root" -ForegroundColor Cyan
}
finally {
    if (Test-Path -LiteralPath $root) {
        Remove-Item -LiteralPath $root -Recurse -Force
        Write-Host "Temporary repo cleaned: $root" -ForegroundColor DarkGray
    }
}
