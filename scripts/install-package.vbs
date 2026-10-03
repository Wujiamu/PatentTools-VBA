Option Explicit

Dim fso, shell, packageDir, templatePath, hashPath, expectedHash
Dim actualHash, word, startupDir, destination, backupDir, backupPath, tempPath
Dim installError, attempt, previousHash
Dim startupProcess, startupOutput, startupErrors
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
Set word = Nothing
If WScript.Arguments.Count > 0 Then
    If WScript.Arguments(0) = "--startup-path" Then
        If WordIsRunning() Then Fail "Close Word before locating Startup."
        On Error Resume Next
        Set word = CreateObject("Word.Application")
        If Err.Number <> 0 Then Fail "Desktop Word is unavailable: " & Err.Description
        startupDir = word.StartupPath
        If Err.Number <> 0 Then Fail "Cannot read Word Startup path: " & Err.Description
        On Error GoTo 0
        If word.Documents.Count <> 0 Then Fail "Word opened another document; it was left open."
        QuitOwnWord word
        Set word = Nothing
        WScript.Echo startupDir
        WScript.Quit 0
    End If
End If
packageDir = fso.GetParentFolderName(WScript.ScriptFullName)
templatePath = fso.BuildPath(packageDir, "PatentTools.dotm")
hashPath = fso.BuildPath(packageDir, "PatentTools.sha256")

If Not fso.FileExists(templatePath) Or Not fso.FileExists(hashPath) Then
    Fail "Package is missing PatentTools.dotm or PatentTools.sha256."
End If
expectedHash = Trim(Replace(Replace(ReadAllAscii(hashPath), vbCr, ""), vbLf, ""))
If Not IsSha256(expectedHash) Then Fail "PatentTools.sha256 is invalid."
actualHash = FileSha256(templatePath)
If StrComp(actualHash, expectedHash, vbTextCompare) <> 0 Then
    Fail "Template SHA-256 does not match. Nothing was installed."
End If
If WordIsRunning() Then Fail "Close Word, then run this installer again."

' A separate host releases every temporary Word COM reference before replacement.
Set startupProcess = shell.Exec("cscript.exe //nologo """ & _
    WScript.ScriptFullName & """ --startup-path")
startupOutput = startupProcess.StdOut.ReadAll
startupErrors = startupProcess.StdErr.ReadAll
If startupProcess.ExitCode <> 0 Then
    Fail "Cannot locate Word Startup: " & startupOutput & startupErrors
End If
startupDir = Trim(Replace(Replace(startupOutput, vbCr, ""), vbLf, ""))
If Len(Trim(startupDir)) = 0 Then Fail "Word returned an empty Startup path."
For attempt = 1 To 300
    If Not WordIsRunning() Then Exit For
    WScript.Sleep 100
Next
If WordIsRunning() Then Fail "Word stayed open after locating Startup; close it and retry."

EnsureFolder startupDir
destination = fso.BuildPath(startupDir, "PatentTools.dotm")
If fso.FileExists(destination) Then
    previousHash = FileSha256(destination)
    If StrComp(previousHash, actualHash, vbTextCompare) = 0 Then
        WScript.Echo "Already installed: " & destination
        WScript.Quit 0
    End If
End If

tempPath = fso.BuildPath(startupDir, fso.GetTempName())
On Error Resume Next
fso.CopyFile templatePath, tempPath, False
If Err.Number <> 0 Then Fail "Cannot stage template: " & Err.Description
On Error GoTo 0
If StrComp(FileSha256(tempPath), actualHash, vbTextCompare) <> 0 Then
    fso.DeleteFile tempPath, True
    Fail "Staged template failed SHA-256 verification."
End If

backupPath = ""
If fso.FileExists(destination) Then
    backupDir = fso.BuildPath(shell.ExpandEnvironmentStrings("%LOCALAPPDATA%"), _
        "PatentTools-VBA\backups")
    EnsureFolder backupDir
    backupPath = fso.BuildPath(backupDir, "PatentTools-" & fso.GetTempName() & ".dotm")
    On Error Resume Next
    fso.CopyFile destination, backupPath, False
    If Err.Number <> 0 Then Fail "Cannot back up previous template: " & Err.Description
    On Error GoTo 0
    If StrComp(FileSha256(backupPath), previousHash, vbTextCompare) <> 0 Then
        Fail "Previous template backup failed SHA-256 verification. Nothing was replaced."
    End If
End If

On Error Resume Next
If fso.FileExists(destination) Then fso.DeleteFile destination, True
If Err.Number = 0 Then fso.MoveFile tempPath, destination
If Err.Number <> 0 Then
    installError = Err.Description
    Err.Clear
    If Len(backupPath) > 0 And Not fso.FileExists(destination) Then
        fso.CopyFile backupPath, destination, False
    End If
    If Err.Number <> 0 Then installError = installError & "; backup restore also failed: " & Err.Description
    If fso.FileExists(tempPath) Then fso.DeleteFile tempPath, True
    Fail "Cannot install template: " & installError
End If
On Error GoTo 0

If StrComp(FileSha256(destination), actualHash, vbTextCompare) <> 0 Then
    installError = ""
    On Error Resume Next
    fso.DeleteFile destination, True
    If Len(backupPath) > 0 And Err.Number = 0 Then
        fso.CopyFile backupPath, destination, False
    End If
    If Err.Number <> 0 Then installError = " Previous template restore failed: " & Err.Description
    On Error GoTo 0
    If Len(backupPath) > 0 And Len(installError) = 0 Then
        If StrComp(FileSha256(destination), previousHash, vbTextCompare) <> 0 Then
            installError = " Previous template restore did not match its backup."
        End If
    End If
    Fail "Installed template failed SHA-256 verification." & installError
End If

WScript.Echo "Installed: " & destination
If Len(backupPath) > 0 Then WScript.Echo "Previous version backup: " & backupPath
WScript.Echo "Start Word and look for the toolbox in View > Macros."
WScript.Echo "If Word asks about macros, review its prompt before enabling this template."

Sub Fail(message)
    WScript.Echo "ERROR: " & message
    On Error Resume Next
    If Len(tempPath) > 0 Then
        If fso.FileExists(tempPath) Then fso.DeleteFile tempPath, True
    End If
    If IsObject(word) Then
        If Not word Is Nothing Then QuitOwnWord word
    End If
    On Error GoTo 0
    WScript.Quit 1
End Sub

Sub EnsureFolder(path)
    If fso.FolderExists(path) Then Exit Sub
    Dim parent
    parent = fso.GetParentFolderName(path)
    If Len(parent) = 0 Or parent = path Then Fail "Invalid folder path: " & path
    EnsureFolder parent
    On Error Resume Next
    fso.CreateFolder path
    If Err.Number <> 0 Then Fail "Cannot create folder: " & path & ": " & Err.Description
    On Error GoTo 0
End Sub

Function ReadAllAscii(path)
    Dim stream
    Set stream = fso.OpenTextFile(path, 1, False, 0)
    ReadAllAscii = stream.ReadAll
    stream.Close
End Function

Function IsSha256(value)
    Dim re
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^[0-9A-Fa-f]{64}$"
    IsSha256 = re.Test(value)
End Function

Function FileSha256(path)
    Dim process, output, lines, line, candidate
    Set process = shell.Exec("certutil.exe -hashfile """ & path & """ SHA256")
    Do While process.Status = 0
        WScript.Sleep 50
    Loop
    output = process.StdOut.ReadAll & vbLf & process.StdErr.ReadAll
    If process.ExitCode <> 0 Then Fail "certutil could not hash: " & path
    FileSha256 = ""
    lines = Split(Replace(output, vbCr, ""), vbLf)
    For Each line In lines
        candidate = Replace(Replace(Trim(line), " ", ""), vbTab, "")
        If IsSha256(candidate) Then
            FileSha256 = UCase(candidate)
            Exit Function
        End If
    Next
    Fail "certutil returned no SHA-256 value for: " & path
End Function

Function WordIsRunning()
    Dim service, processes
    On Error Resume Next
    Set service = GetObject("winmgmts:\\.\root\cimv2")
    Set processes = service.ExecQuery( _
        "SELECT * FROM Win32_Process WHERE Name='WINWORD.EXE'")
    If Err.Number <> 0 Then Fail "Cannot check whether Word is running: " & Err.Description
    WordIsRunning = (processes.Count > 0)
    On Error GoTo 0
End Function

Sub QuitOwnWord(app)
    On Error Resume Next
    If app.Documents.Count = 0 Then
        app.Quit 0
    Else
        WScript.Echo "Word opened another document; it was left open."
    End If
    On Error GoTo 0
End Sub
