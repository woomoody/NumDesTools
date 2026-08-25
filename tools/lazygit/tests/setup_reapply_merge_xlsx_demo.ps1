$ErrorActionPreference = 'Stop'
$env:GIT_MASTER = '1'
$base = 'C:\Users\cent\Documents\NumDesOutput\lazygit-reapply-xlsx-demo'
if (Test-Path $base) { throw "测试目录已存在：$base" }
$repo = Join-Path $base 'repo'
$remote = Join-Path $base 'remote.git'
New-Item -ItemType Directory -Path $repo -Force | Out-Null
function G([string[]]$a) { $env:GIT_MASTER='1'; $o=& git -C $repo @a 2>&1; if($LASTEXITCODE -ne 0){throw ($o -join "`n")}; $o }
function Set-Cell([string]$value) {
    $excel=New-Object -ComObject Excel.Application; $excel.Visible=$false; $excel.DisplayAlerts=$false
    try { $path=Join-Path $repo 'config.xlsx'; $wb=$excel.Workbooks.Open($path); $wb.Worksheets.Item(1).Cells.Item(1,1)=$value; $wb.Save(); $wb.Close($false); [Runtime.InteropServices.Marshal]::ReleaseComObject($wb)|Out-Null }
    finally { $excel.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($excel)|Out-Null }
}
try {
    $excel=New-Object -ComObject Excel.Application; $excel.Visible=$false; $excel.DisplayAlerts=$false
    try { $wb=$excel.Workbooks.Add(); $ws=$wb.Worksheets.Item(1); $ws.Cells.Item(1,1)='base'; $wb.SaveAs((Join-Path $repo 'config.xlsx'),51); $wb.Close($false); [Runtime.InteropServices.Marshal]::ReleaseComObject($ws)|Out-Null; [Runtime.InteropServices.Marshal]::ReleaseComObject($wb)|Out-Null }
    finally { $excel.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($excel)|Out-Null }
    G @('init','-b','B')|Out-Null; G @('config','user.name','LazyGit xlsx demo')|Out-Null; G @('config','user.email','lazygit-xlsx@example.invalid')|Out-Null; G @('add','config.xlsx')|Out-Null; G @('commit','-m','base')|Out-Null
    G @('switch','-c','A')|Out-Null; Set-Cell 'A source value'; G @('add','config.xlsx')|Out-Null; G @('commit','-m','A changes xlsx cell')|Out-Null
    G @('switch','B')|Out-Null; Set-Cell 'B target value'; G @('add','config.xlsx')|Out-Null; G @('commit','-m','B changes xlsx cell')|Out-Null
    $merge=& git -C $repo merge --no-commit --no-ff A 2>&1; if($LASTEXITCODE -eq 0){throw '预期 xlsx 初次合并冲突，但没有冲突'}
    G @('checkout','--ours','--','config.xlsx')|Out-Null; G @('add','config.xlsx')|Out-Null; G @('commit','-m','faulty merge: discarded A xlsx')|Out-Null
    $mergeCommit=(G @('rev-parse','HEAD')|Select-Object -Last 1).ToString().Trim(); Set-Content (Join-Path $repo 'later-b.txt') 'later B commit'; G @('add','later-b.txt')|Out-Null; G @('commit','-m','B later commit after merge')|Out-Null
    G @('init','--bare',$remote)|Out-Null; G @('remote','add','origin',$remote)|Out-Null; G @('push','-u','origin','A','B')|Out-Null
    Set-Content (Join-Path $base 'merge-commit.txt') $mergeCommit; @"
LazyGit xlsx 重新合并测试

仓库：$repo
错误 merge commit：$mergeCommit

1. cd "$repo"
2. lazygit
3. Commits 面板选中 faulty merge: discarded A xlsx
4. 按 R（重新合并）
5. 预期 config.xlsx 产生二进制冲突，状态为 UU，不自动选 ours/theirs
6. 用 NumDesTools 的 xlsx 冲突工具解决，再 git add、git commit、git push
"@ | Set-Content (Join-Path $base 'README.txt')
    Write-Output "REPO=$repo`nMERGE=$mergeCommit`nREMOTE=$remote"
} catch { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue; throw }
