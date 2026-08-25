@echo off
setlocal
set "file_path=%~1"
for %%E in ("%file_path%") do set "ext=%%~xE"
set "text_exts=.txt .lua .cs .json .yaml .yml .xml .md .asset .prefab .meta .anim .controller .shader .hlsl .csv"
set "base_name=%~nx1"
if /I "%base_name%"==".gitignore" goto text_diff
if /I "%base_name%"==".gitattributes" goto text_diff
for %%E in (%text_exts%) do if /I "%%E"=="%ext%" goto text_diff
"C:\Program Files\WindowsApps\Microsoft.PowerShell_7.6.5.0_x64__8wekyb3d8bbwe\pwsh.exe" -NoProfile -File "%~dp0lazygit-pager.ps1" %*
exit /b %errorlevel%

:text_diff
"C:\Program Files\Git\cmd\git.exe" -c diff.text.textconv= -c diff.text.cachetextconv=false diff --no-index --no-ext-diff --color=always "%~2" "%~5" | delta --width=120 --word-diff-regex="."
exit /b %errorlevel%
