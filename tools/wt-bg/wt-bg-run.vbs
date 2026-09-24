' wt-bg-run.vbs <subcmd>  — runs the wt-bg CLI with NO console window.
' Uses the BASE uv pythonw.exe (real GUI subsystem, 90KB) + the venv's
' site-packages on PYTHONPATH (for requests). The venv's pythonw.exe is a 45KB
' uv console shim that flashes/glitches WT (visible on 'like' which doesn't
' change the bg to mask it); the base GUI pythonw spawns no console at all.
' Run via wscript (GUI, no console) → base pythonw (GUI) → no console anywhere.
' stdout/stderr redirected to a log so failures (bad key, 0 results, etc.)
' are visible after the fact instead of vanishing into pythonw's void.
' Wrapped in cmd /c for the redirection; still runs hidden (style 0) so no
' console flash — only pythonw's own shim (avoided above) used to glitch WT.
Set sh = CreateObject("WScript.Shell")
sh.Environment("Process").Item("PYTHONPATH") = "C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\.venv\Lib\site-packages"
' none of these paths contain spaces, so no quoting needed in the cmd line
pyExe = "C:\Users\cent\AppData\Roaming\uv\python\cpython-3.13-windows-x86_64-none\pythonw.exe"
cliPy = "C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\wtbg\cli.py"
logFile = "C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\wt-bg-run.log"
cmd = "cmd /c " & pyExe & " " & cliPy & " " & WScript.Arguments(0) & " >> " & logFile & " 2>&1"
' Wait for Python so Task Scheduler receives the real exit code.  The old
' asynchronous call made every failed daily appear as LastTaskResult=0.
sh.Run cmd, 0, True
