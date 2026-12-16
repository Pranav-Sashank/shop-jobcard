Option Explicit

Dim fso, shell, appDir, browserExe, pythonwExe, url
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

appDir = fso.GetParentFolderName(WScript.ScriptFullName)
url = "http://127.0.0.1:8000/"

Function FindBrowser()
    Dim paths(4), p
    paths(0) = shell.ExpandEnvironmentStrings("%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe")
    paths(1) = shell.ExpandEnvironmentStrings("%ProgramFiles%\Microsoft\Edge\Application\msedge.exe")
    paths(2) = shell.ExpandEnvironmentStrings("%ProgramFiles%\Google\Chrome\Application\chrome.exe")
    paths(3) = shell.ExpandEnvironmentStrings("%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe")
    paths(4) = shell.ExpandEnvironmentStrings("%LocalAppData%\Google\Chrome\Application\chrome.exe")
    For Each p In paths
        If fso.FileExists(p) Then
            FindBrowser = p
            Exit Function
        End If
    Next
    FindBrowser = ""
End Function

Function FindPythonW()
    Dim paths(3), p
    paths(0) = shell.ExpandEnvironmentStrings("%LocalAppData%\Programs\Python\Python313\pythonw.exe")
    paths(1) = shell.ExpandEnvironmentStrings("%LocalAppData%\Programs\Python\Python312\pythonw.exe")
    paths(2) = shell.ExpandEnvironmentStrings("%LocalAppData%\Programs\Python\Python311\pythonw.exe")
    paths(3) = "pythonw.exe"
    For Each p In paths
        If p = "pythonw.exe" Or fso.FileExists(p) Then
            FindPythonW = p
            Exit Function
        End If
    Next
    FindPythonW = "pythonw.exe"
End Function

Function IsServerRunning()
    On Error Resume Next
    Dim http
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 1500, 1500, 1500, 1500
    http.Open "GET", url & "api/health", False
    http.Send
    If Err.Number = 0 And http.Status >= 200 And http.Status < 500 Then
        IsServerRunning = True
    Else
        IsServerRunning = False
    End If
    Err.Clear
    On Error GoTo 0
End Function

If IsServerRunning() Then
    browserExe = FindBrowser()
    If browserExe <> "" Then
        shell.Run """" & browserExe & """ --app=" & url, 1, False
    Else
        shell.Run url, 1, False
    End If
Else
    pythonwExe = FindPythonW()
    shell.CurrentDirectory = appDir
    shell.Run """" & pythonwExe & """ """ & appDir & "\run_shop.py""", 0, False
End If
