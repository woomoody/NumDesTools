#Requires AutoHotkey v2.0
#SingleInstance Force

; wt-bg hotkeys — WT-scoped (only fire when Windows Terminal is focused), so
; they don't conflict with other apps' shortcuts (keys pass through when WT
; isn't focused). Ctrl+Shift+L still runs invisibly via wscript + wt-bg-run.vbs
; (BASE uv pythonw.exe, no console flash). Ctrl+Shift+B opens the picker as a
; visible split-pane to the right of the focused WT pane (-w 0 = most-recently-
; focused window, -V = vertical/side-by-side split); the pane's curses UI picks
; an image and the process exits, closing the pane (closeOnExit=graceful).
#HotIf WinActive("ahk_exe WindowsTerminal.exe")
^+b:: {
    Run('wt.exe -w 0 split-pane -V --size 0.3 "C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\.venv\Scripts\python.exe" "C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\wtbg\cli.py" panel')
}
^+l:: {
    Run('wscript.exe "C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg\wt-bg-run.vbs" like', "C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\wt-bg", "Hide")
}
#HotIf
