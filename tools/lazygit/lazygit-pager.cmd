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
pwsh -NoProfile -File "%~dp0lazygit-pager.ps1" %*
exit /b %errorlevel%

:text_diff
"C:\Program Files\Git\cmd\git.exe" -c diff.text.textconv= -c diff.text.cachetextconv=false diff --no-index --no-ext-diff --color=always "%~2" "%~5" | delta --width=120 --word-diff-regex="."
exit /b %errorlevel%
