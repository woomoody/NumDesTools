@echo off
setlocal
set "file_path=%~1"
rem git diff --no-index (lazygit untracked files) passes nul or /dev/null as the path; use the new-file arg instead
if /I "%file_path%"=="nul" set "file_path=%~5"
if /I "%file_path%"=="/dev/null" set "file_path=%~5"
for %%E in ("%file_path%") do set "ext=%%~xE"
rem Only Excel workbooks need the textconv/snapshot pipeline; everything else is a plain git diff
rem (git itself prints "Binary files differ" for real binaries such as png/dll).
set "excel_exts=.xlsx .xlsm .xls"
for %%E in (%excel_exts%) do if /I "%%E"=="%ext%" goto excel_diff
goto text_diff

:excel_diff
"C:\Users\cent\AppData\Local\Microsoft\WindowsApps\Microsoft.PowerShell_8wekyb3d8bbwe\pwsh.exe" -NoProfile -File "%~dp0lazygit-pager.ps1" %*
exit /b %errorlevel%

:text_diff
rem delta 在 PTY 下会拉起 less 分页器接管伪终端等人按键，lazygit 渲染管道里没人按键 → 永远 loading
rem 0.65.x 用 PTY 渲染必踩；0.66 改管道渲染才避开。--pager=never 让 delta 直接输出直接退出，两版通吃。
set "delta_exe=%LOCALAPPDATA%\Microsoft\WinGet\Links\delta.exe"
if not exist "%delta_exe%" set "delta_exe=delta"
"C:\Program Files\Git\cmd\git.exe" -c diff.text.textconv= -c diff.text.cachetextconv=false diff --no-index --no-ext-diff --color=always "%~2" "%~5" | "%delta_exe%" --pager=never --width=120 --word-diff-regex="."
exit /b %errorlevel%
