#!/usr/bin/env pwsh
param(
    [string]$BasePath = "C:\Users\cent\Documents\NumDesOutput\lazygit-reapply-demo"
)

$ErrorActionPreference = 'Stop'
$env:GIT_MASTER = '1'

if (Test-Path -LiteralPath $BasePath) {
    throw "测试目录已存在，为避免覆盖内容而停止：$BasePath"
}

$repo = Join-Path $BasePath 'repo'
$remote = Join-Path $BasePath 'remote.git'
New-Item -ItemType Directory -Path $repo -Force | Out-Null

function Invoke-DemoGit {
    param(
        [Parameter(Mandatory = $true)][string]$WorkingDirectory,
        [Parameter(Mandatory = $true)][string[]]$Arguments
    )

    $env:GIT_MASTER = '1'
    $output = & git -C $WorkingDirectory @Arguments 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "git $($Arguments -join ' ') failed:`n$($output -join "`n")"
    }
    return $output
}

try {
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('init', '-b', 'B') | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('config', 'user.name', 'LazyGit reapply demo') | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('config', 'user.email', 'lazygit-reapply-demo@example.invalid') | Out-Null

    Set-Content -LiteralPath (Join-Path $repo 'shared.txt') -Value "base`n" -Encoding utf8
    Set-Content -LiteralPath (Join-Path $repo 'README.md') -Value @"
# LazyGit 重新合并测试

当前分支：B
来源分支：A

在 Commits 面板选中 `faulty merge`，按大写 `R`（重新合并）。
预期：shared.txt 出现冲突，source-only.txt 被自动暂存。
"@ -Encoding utf8
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('add', '.') | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('commit', '-m', 'base') | Out-Null
    $base = (Invoke-DemoGit -WorkingDirectory $repo -Arguments @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()

    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('switch', '-c', 'A') | Out-Null
    Set-Content -LiteralPath (Join-Path $repo 'shared.txt') -Value "A source value`n" -Encoding utf8
    Set-Content -LiteralPath (Join-Path $repo 'source-only.txt') -Value "A-only value`n" -Encoding utf8
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('add', '.') | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('commit', '-m', 'A source changes') | Out-Null

    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('switch', 'B') | Out-Null
    Set-Content -LiteralPath (Join-Path $repo 'shared.txt') -Value "B target value`n" -Encoding utf8
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('add', 'shared.txt') | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('commit', '-m', 'B target changes') | Out-Null
    $bBeforeMerge = (Invoke-DemoGit -WorkingDirectory $repo -Arguments @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()

    $mergeOutput = & git -C $repo merge --no-commit --no-ff A 2>&1
    if ($LASTEXITCODE -eq 0) {
        throw '测试前置条件错误：预期首次合并产生冲突，但 merge 成功。'
    }
    Set-Content -LiteralPath (Join-Path $repo 'shared.txt') -Value "B target value`n" -Encoding utf8
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('add', 'shared.txt') | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('add', 'shared.txt') | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('commit', '-m', 'faulty merge: discarded A conflict') | Out-Null
    $faultyMerge = (Invoke-DemoGit -WorkingDirectory $repo -Arguments @('rev-parse', 'HEAD') | Select-Object -Last 1).ToString().Trim()

    Set-Content -LiteralPath (Join-Path $repo 'later-b.txt') -Value "later B value`n" -Encoding utf8
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('add', 'later-b.txt') | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('commit', '-m', 'B later commit after merge') | Out-Null

    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('init', '--bare', $remote) | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('remote', 'add', 'origin', $remote) | Out-Null
    Invoke-DemoGit -WorkingDirectory $repo -Arguments @('push', '-u', 'origin', 'B', 'A') | Out-Null

    $readme = @"
LazyGit 重新合并演示

仓库：$repo
远端：$remote
当前分支：B
错误 merge commit：$faultyMerge
错误 merge 前 B：$bBeforeMerge

手动测试：
1. 在此目录打开 LazyGit：
   cd "$repo"
   lazygit
2. 进入 Commits 面板。
3. 选中提交：faulty merge: discarded A conflict
4. 按大写 R，命令名是“重新合并”。
5. 预期 shared.txt 冲突，source-only.txt 已暂存，later-b.txt 保留。
6. 手动把 shared.txt 改为：A source value
7. 在 LazyGit 中暂存并完成 merge commit，然后正常 push。

验证来源分支 A：
git show A:shared.txt
git show A:source-only.txt

验证当前 B 的后续提交：
git show B:later-b.txt
"@
    Set-Content -LiteralPath (Join-Path $BasePath 'README.txt') -Value $readme -Encoding utf8
    Set-Content -LiteralPath (Join-Path $BasePath 'faulty-merge.txt') -Value $faultyMerge -Encoding ascii
    Write-Host "测试环境已创建：$BasePath" -ForegroundColor Green
    Write-Host "进入目录：cd `"$repo`"" -ForegroundColor Cyan
    Write-Host "错误 merge commit：$faultyMerge" -ForegroundColor Cyan
}
catch {
    if (Test-Path -LiteralPath $BasePath) {
        Remove-Item -LiteralPath $BasePath -Recurse -Force -ErrorAction SilentlyContinue
    }
    throw
}
