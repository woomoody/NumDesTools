$gitRoot = git rev-parse --show-toplevel
& "C:/Pro/ExcelToolsAlbum/ExcelDna-Pro/NumDesTools/NumDesTools.Scanner/bin/Debug/net9.0-windows/NumDesTools.Scanner.exe" --conflict-manager-tui --git-root $gitRoot
Read-Host "`n按 Enter 关闭"
