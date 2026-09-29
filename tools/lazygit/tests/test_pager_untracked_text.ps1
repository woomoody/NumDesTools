#!/usr/bin/env pwsh
# lazygit 预览新增文件走 git diff --no-index，git 传给外部 diff 的第 1 个参数是 "nul"。
# pager 必须改用第 5 个参数（新文件路径）判断类型，否则 .cs 会被当 xlsx 送进 textconv。
$ErrorActionPreference = 'Stop'
$pager = Join-Path (Split-Path -Parent $PSScriptRoot) 'lazygit-pager.cmd'
$temp = Join-Path $env:TEMP ('lazygit-pager-untracked-test-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $temp | Out-Null
try {
    $new = Join-Path $temp 'LargeTableSave.cs'
    Set-Content -LiteralPath $new -Value 'public class LargeTableSave {}' -Encoding utf8NoBOM
    $output = & $pager 'nul' 'nul' '.' '.' $new '0000000' '100644' 2>&1 | Out-String
    # delta 输出带颜色码，逐 token 着色会把 "public class" 拆开，比对前先去掉
    $output = $output -replace "`e\[[0-9;]*[A-Za-z]", ''
    if ($output -match 'invalid Zip archive|Could not find EOCD|could not open|BadZipFile') {
        throw "Untracked .cs was treated as an xlsx archive: $output"
    }
    if ($output -notmatch 'public class LargeTableSave') {
        throw "Untracked .cs diff missing: $output"
    }
    Write-Output 'Untracked .cs preview passed.'
}
finally {
    Remove-Item -LiteralPath $temp -Recurse -Force
}
