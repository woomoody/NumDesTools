Option Explicit

' Windowless Windows entry. Use start.cmd once if the venv is not prepared.
Dim files, shell, root, pythonw, launcher, port, stateDir, command, attempt
Set files = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
root = files.GetParentFolderName(WScript.ScriptFullName)
pythonw = files.BuildPath(root, ".venv\Scripts\pythonw.exe")
launcher = files.BuildPath(root, "launch.pyw")

If WScript.Arguments.Count = 0 Then
    port = "8765"
    stateDir = ""
ElseIf WScript.Arguments.Count = 2 Then
    port = WScript.Arguments(0)
    stateDir = WScript.Arguments(1)
    If Not files.FolderExists(stateDir) Then WScript.Quit 2
Else
    WScript.Quit 2
End If
If Not IsNumeric(port) Then WScript.Quit 2
If CLng(port) < 1 Or CLng(port) > 65535 Then WScript.Quit 2
If Not files.FileExists(pythonw) Or Not files.FileExists(launcher) Then WScript.Quit 3

Function IsReady()
    Dim request
    IsReady = False
    On Error Resume Next
    Set request = CreateObject("WinHttp.WinHttpRequest.5.1")
    request.SetTimeouts 500, 500, 500, 500
    request.Open "GET", "http://127.0.0.1:" & port & "/health", False
    request.Send
    If Err.Number = 0 Then
        If request.Status = 200 Then
            IsReady = InStr(request.ResponseText, """ready"": true") > 0
        End If
    End If
    On Error GoTo 0
End Function

' Repeated clicks do not open another service or a console window.
If IsReady() Then WScript.Quit 0

shell.CurrentDirectory = root
command = """" & pythonw & """ """ & launcher & """ --port " & port
If stateDir <> "" Then command = command & " --data-dir """ & stateDir & """"
shell.Run command, 0, False
For attempt = 1 To 50
    WScript.Sleep 100
    If IsReady() Then WScript.Quit 0
Next
WScript.Quit 4
