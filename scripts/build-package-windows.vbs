Option Explicit

Dim fso, shell, service, systems, operatingSystem
Dim repoDir, sourceDir, runDir, importDir, packageDir, candidatePath
Dim componentFiles, sourceHashes(), i, fileName, sourcePath, importPath
Dim word, document, project, component, answer, wordVersion
Dim verifyWord, verifyDocument, savedComponents, packageTemplate, info
Dim hostText, sourceFingerprintBeforeBuild, installerFingerprintBeforeBuild
Dim installAfterBuild, installProcess, installOutput, installErrors
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
installAfterBuild = False
If WScript.Arguments.Count > 0 Then
    If WScript.Arguments(0) = "--install" Then installAfterBuild = True
End If
If WordIsRunning() Then Fail "Close Word before building."

Set service = GetObject("winmgmts:\\.\root\cimv2")
Set systems = service.ExecQuery("SELECT CodeSet FROM Win32_OperatingSystem")
If systems.Count <> 1 Then Fail "Cannot determine the Windows ANSI code page."
For Each operatingSystem In systems
    If CStr(operatingSystem.CodeSet) <> "936" Then
        Fail "This build requires Windows ANSI code page 936 for GBK VBE import."
    End If
Next

repoDir = fso.GetParentFolderName(fso.GetParentFolderName(WScript.ScriptFullName))
sourceDir = fso.BuildPath(repoDir, "src")
runDir = fso.BuildPath(fso.BuildPath(repoDir, "build\runs"), fso.GetTempName())
importDir = fso.BuildPath(runDir, "vbe-import")
packageDir = fso.BuildPath(runDir, "package")
EnsureFolder importDir
EnsureFolder packageDir

componentFiles = Array( _
    "clsStringMap.cls", "modPatentCompat.bas", "modClaimFigureTag.bas", _
    "modEmbodimentFigureTag.bas", "modClaimToInvention.bas", _
    "modHeaderSync.bas", "modCleanFormatFull.bas", _
    "modCleanFormatTrackLite.bas", "modToolDispatcher.bas", _
    "modToolboxEntry.bas", "frmPatentToolbox.frm")
CheckSourceList sourceDir, componentFiles
sourceFingerprintBeforeBuild = SourceFingerprint(sourceDir)
installerFingerprintBeforeBuild = InstallerFingerprint(repoDir)
If Not fso.FileExists(fso.BuildPath(sourceDir, "ThisDocument.cls")) Then
    Fail "ThisDocument.cls is missing."
End If
hostText = ReadText(fso.BuildPath(sourceDir, "ThisDocument.cls"), "utf-8")
If InStr(1, hostText, "Sub ", vbTextCompare) > 0 Or _
    InStr(1, hostText, "Function ", vbTextCompare) > 0 Or _
    InStr(1, hostText, "Property ", vbTextCompare) > 0 Then
    Fail "ThisDocument contains code; review and migrate it before packaging."
End If
ReDim sourceHashes(UBound(componentFiles))
For i = 0 To UBound(componentFiles)
    fileName = componentFiles(i)
    sourcePath = fso.BuildPath(sourceDir, fileName)
    importPath = fso.BuildPath(importDir, fileName)
    sourceHashes(i) = FileSha256(sourcePath)
    PrepareImport sourcePath, importPath
Next
CopyFormResources sourceDir, importDir

candidatePath = fso.BuildPath(runDir, "PatentTools-Candidate.dotm")
Set word = Nothing
Set document = Nothing
On Error Resume Next
Set word = CreateObject("Word.Application")
If Err.Number <> 0 Then FailBuild "Cannot start desktop Word: " & Err.Description
word.Visible = True
wordVersion = CStr(word.Version)
Set document = word.Documents.Add()
If Err.Number <> 0 Then FailBuild "Cannot create a Word document: " & Err.Description
document.SaveAs2 candidatePath, 15
If Err.Number <> 0 Then FailBuild "Cannot create the .dotm template: " & Err.Description
Set project = document.VBProject
If Err.Number <> 0 Then FailBuild "Enable 'Trust access to the VBA project object model' manually in Word, then retry."
Err.Clear
project.Name = "PatentToolsToolbox"
If Err.Number <> 0 Then FailBuild "Cannot assign a unique VBA project name: " & Err.Description
Err.Clear
EnsureFormsReference project
If Err.Number <> 0 Then FailBuild "Cannot load Microsoft Forms 2.0 Object Library: " & Err.Description
On Error GoTo 0

For i = 0 To UBound(componentFiles)
    fileName = componentFiles(i)
    importPath = fso.BuildPath(importDir, fileName)
    On Error Resume Next
    Set component = project.VBComponents.Import(importPath)
    If Err.Number <> 0 Then FailBuild "VBE could not import " & fileName & ": " & Err.Description
    On Error GoTo 0
    CheckComponent component, fileName, False
    WScript.Echo "Imported " & fileName
Next
document.Save
On Error Resume Next
Set word.VBE.ActiveVBProject = project
If Err.Number <> 0 Then FailBuild "Cannot select the candidate VBA project: " & Err.Description
On Error GoTo 0
If StrComp(word.VBE.ActiveVBProject.Name, "PatentToolsToolbox", vbBinaryCompare) <> 0 Then
    FailBuild "The candidate VBA project was not selected."
End If
WScript.Echo ""
WScript.Echo "In Word: Alt+F11 > Debug > Compile PatentToolsToolbox, then save."
WScript.Echo "Test the toolbox panel and all six tools using tests\windows-smoke.md."
WScript.Echo "Close the test documents, leaving only this candidate template open."
WScript.StdOut.Write "Type COMPILED_AND_TESTED after all checks pass: "
answer = WScript.StdIn.ReadLine
If answer <> "COMPILED_AND_TESTED" Then
    FailBuild "Build was not confirmed. No installable package was created."
End If
If word.Documents.Count <> 1 Then FailBuild "Close every test document before packaging."
Set document = word.Documents.Item(1)
If StrComp(document.FullName, candidatePath, vbTextCompare) <> 0 Then
    FailBuild "The candidate template is no longer the only open document."
End If
document.Save
document.Close 0
Set document = Nothing
word.Quit 0
Set word = Nothing
For i = 1 To 50
    If Not WordIsRunning() Then Exit For
    WScript.Sleep 100
Next
If WordIsRunning() Then Fail "Word did not close after the build; close it before verification."

If StrComp(SourceFingerprint(sourceDir), sourceFingerprintBeforeBuild, vbBinaryCompare) <> 0 Then
    Fail "Source changed during the build. No installable package was created."
End If
If StrComp(InstallerFingerprint(repoDir), installerFingerprintBeforeBuild, vbBinaryCompare) <> 0 Then
    Fail "Installer scripts changed during the build. No installable package was created."
End If

Set verifyWord = Nothing
Set verifyDocument = Nothing
On Error Resume Next
Set verifyWord = CreateObject("Word.Application")
If Err.Number <> 0 Then Fail "Cannot reopen Word to verify the saved template."
Set verifyDocument = verifyWord.Documents.Open(candidatePath)
If Err.Number <> 0 Then FailVerify "Cannot reopen the saved template."
Set savedComponents = verifyDocument.VBProject.VBComponents
If Err.Number <> 0 Then FailVerify "Cannot inspect the saved VBA project."
On Error GoTo 0
If StrComp(verifyDocument.VBProject.Name, "PatentToolsToolbox", vbBinaryCompare) <> 0 Then
    FailVerify "Saved VBA project name mismatch."
End If
For i = 0 To UBound(componentFiles)
    fileName = componentFiles(i)
    On Error Resume Next
    Set component = savedComponents.Item(fso.GetBaseName(fileName))
    If Err.Number <> 0 Then FailVerify "Saved template is missing " & fileName
    On Error GoTo 0
    CheckComponent component, fileName, True
Next
verifyDocument.Close 0
Set verifyDocument = Nothing
verifyWord.Quit 0
Set verifyWord = Nothing

packageTemplate = fso.BuildPath(packageDir, "PatentTools.dotm")
fso.CopyFile candidatePath, packageTemplate, False
fso.CopyFile fso.BuildPath(repoDir, "scripts\install-package.vbs"), packageDir & "\", False
fso.CopyFile fso.BuildPath(repoDir, "scripts\install-package.cmd"), packageDir & "\", False
WriteAscii fso.BuildPath(packageDir, "PatentTools.sha256"), _
    FileSha256(packageTemplate) & vbCrLf
info = "Source files imported and manually compiled/tested in desktop Word." & vbCrLf & _
    "Built: " & CStr(Now) & vbCrLf & _
    "Word version: " & wordVersion & vbCrLf & _
    "VBA project: PatentToolsToolbox" & vbCrLf & _
    "Windows ANSI code page: 936" & vbCrLf & _
    "Template SHA-256: " & FileSha256(packageTemplate) & vbCrLf & _
    "Source SHA-256:" & vbCrLf
For i = 0 To UBound(componentFiles)
    info = info & componentFiles(i) & " " & sourceHashes(i) & vbCrLf
Next
info = info & "ThisDocument.cls " & _
    FileSha256(fso.BuildPath(sourceDir, "ThisDocument.cls")) & vbCrLf & _
    "frmPatentToolbox.frx " & FileSha256(fso.BuildPath(sourceDir, "frmPatentToolbox.frx")) & vbCrLf
WriteAscii fso.BuildPath(packageDir, "BUILD_INFO.txt"), info
WScript.Echo "Package folder: " & packageDir
If installAfterBuild Then
    For i = 1 To 100
        If Not WordIsRunning() Then Exit For
        WScript.Sleep 100
    Next
    If WordIsRunning() Then
        Fail "Package is ready, but Word is still running. Close Word and run install-package.cmd in the package folder."
    End If
    WScript.Echo "Installing the verified template into this Word profile..."
    Set installProcess = shell.Exec("cscript.exe //nologo """ & _
        fso.BuildPath(packageDir, "install-package.vbs") & """")
    installOutput = installProcess.StdOut.ReadAll
    installErrors = installProcess.StdErr.ReadAll
    If Len(installOutput) > 0 Then WScript.Echo installOutput
    If Len(installErrors) > 0 Then WScript.Echo installErrors
    If installProcess.ExitCode <> 0 Then
        Fail "The package was built, but installation failed. Keep the package folder shown above for diagnosis."
    End If
    WScript.Echo "Build and installation finished. Start Word and check the toolbox."
Else
    WScript.Echo "On the target PC, open it and double-click install-package.cmd."
End If

Sub Fail(message)
    WScript.Echo "ERROR: " & message
    WScript.Quit 1
End Sub

Sub FailBuild(message)
    WScript.Echo "ERROR: " & message
    On Error Resume Next
    If Not word Is Nothing Then
        If word.Documents.Count = 1 Then
            If Not document Is Nothing Then
                If StrComp(document.FullName, candidatePath, vbTextCompare) = 0 Then
                    document.Close 0
                End If
            End If
        End If
        If word.Documents.Count = 0 Then word.Quit 0
    End If
    On Error GoTo 0
    WScript.Quit 1
End Sub

Sub FailVerify(message)
    WScript.Echo "ERROR: " & message
    On Error Resume Next
    If Not verifyDocument Is Nothing Then verifyDocument.Close 0
    If Not verifyWord Is Nothing Then
        If verifyWord.Documents.Count = 0 Then verifyWord.Quit 0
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
    fso.CreateFolder path
End Sub

Sub EnsureFormsReference(item)
    Dim reference, found
    found = False
    For Each reference In item.References
        If StrComp(reference.Guid, "{0D452EE1-E08F-101A-852E-02608C4D0BB4}", _
            vbTextCompare) = 0 Then
            found = True
            WScript.Echo "Microsoft Forms reference: " & reference.Name & _
                "; broken=" & CStr(reference.IsBroken)
            Exit For
        End If
    Next
    If Not found Then
        item.References.AddFromGuid "{0D452EE1-E08F-101A-852E-02608C4D0BB4}", 2, 0
        WScript.Echo "Microsoft Forms reference added."
    End If
End Sub

Sub CheckSourceList(path, names)
    Dim file, extension, count, found, j
    count = 0
    For Each file In fso.GetFolder(path).Files
        extension = LCase(fso.GetExtensionName(file.Name))
        If extension = "bas" Or extension = "cls" Or extension = "frm" Then
            If StrComp(file.Name, "ThisDocument.cls", vbTextCompare) <> 0 Then
                found = False
                For j = 0 To UBound(names)
                    If StrComp(file.Name, names(j), vbTextCompare) = 0 Then found = True
                Next
                If Not found Then Fail "Unreviewed VBA component: " & file.Name
                count = count + 1
            End If
        End If
    Next
    If count <> UBound(names) + 1 Then Fail "The expected VBA source files are incomplete."
End Sub

Sub CopyFormResources(sourcePath, targetPath)
    Dim file
    For Each file In fso.GetFolder(sourcePath).Files
        If LCase(fso.GetExtensionName(file.Name)) = "frx" Then
            fso.CopyFile file.Path, fso.BuildPath(targetPath, file.Name), False
        End If
    Next
End Sub

Function SourceFingerprint(path)
    Dim file, extension, result
    result = ""
    For Each file In fso.GetFolder(path).Files
        extension = LCase(fso.GetExtensionName(file.Name))
        If extension = "bas" Or extension = "cls" Or _
            extension = "frm" Or extension = "frx" Then
            result = result & file.Name & ":" & FileSha256(file.Path) & vbLf
        End If
    Next
    SourceFingerprint = result
End Function

Function InstallerFingerprint(path)
    InstallerFingerprint = _
        FileSha256(fso.BuildPath(path, "scripts\install-package.cmd")) & ":" & _
        FileSha256(fso.BuildPath(path, "scripts\install-package.vbs"))
End Function

Sub PrepareImport(sourcePath, targetPath)
    Dim text, normalized, roundTrip
    text = ReadText(sourcePath, "utf-8")
    If Len(text) > 0 Then
        If AscW(Left(text, 1)) = -257 Then text = Mid(text, 2)
    End If
    VerifyUtf8Source sourcePath, targetPath & ".utf8check", text
    normalized = Replace(Replace(Replace(text, vbCrLf, vbLf), vbCr, vbLf), vbLf, vbCrLf)
    WriteText targetPath, normalized, "gb2312"
    roundTrip = ReadText(targetPath, "gb2312")
    If StrComp(normalized, roundTrip, vbBinaryCompare) <> 0 Then
        Fail "GBK round-trip mismatch: " & sourcePath
    End If
End Sub

Sub VerifyUtf8Source(sourcePath, checkPath, decodedText)
    Dim sourceBytes, checkBytes, sourceStart, checkStart, j
    WriteText checkPath, decodedText, "utf-8"
    sourceBytes = ReadBytes(sourcePath)
    checkBytes = ReadBytes(checkPath)
    fso.DeleteFile checkPath, True
    sourceStart = 0
    checkStart = 0
    If HasUtf8Bom(sourceBytes) Then sourceStart = 3
    If HasUtf8Bom(checkBytes) Then checkStart = 3
    If UBound(sourceBytes) - sourceStart <> UBound(checkBytes) - checkStart Then
        Fail "Invalid UTF-8 or changed text during decoding: " & sourcePath
    End If
    For j = sourceStart To UBound(sourceBytes)
        If AscB(MidB(sourceBytes, j + 1, 1)) <> _
            AscB(MidB(checkBytes, j - sourceStart + checkStart + 1, 1)) Then
            Fail "Invalid UTF-8 or changed text during decoding: " & sourcePath
        End If
    Next
End Sub

Function HasUtf8Bom(bytes)
    HasUtf8Bom = False
    If UBound(bytes) < 2 Then Exit Function
    HasUtf8Bom = (AscB(MidB(bytes, 1, 1)) = 239 And _
        AscB(MidB(bytes, 2, 1)) = 187 And _
        AscB(MidB(bytes, 3, 1)) = 191)
End Function

Function ReadBytes(path)
    Dim stream
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.LoadFromFile path
    ReadBytes = stream.Read(-1)
    stream.Close
End Function

Function ReadText(path, charset)
    Dim stream
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = charset
    stream.Open
    stream.LoadFromFile path
    ReadText = stream.ReadText(-1)
    stream.Close
End Function

Sub WriteText(path, text, charset)
    Dim stream
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = charset
    stream.Open
    stream.WriteText text
    stream.SaveToFile path, 2
    stream.Close
End Sub

Sub WriteAscii(path, text)
    Dim stream
    Set stream = fso.CreateTextFile(path, True, False)
    stream.Write text
    stream.Close
End Sub

Sub CheckComponent(item, fileName, verifying)
    Dim expectedType, extension
    extension = LCase(fso.GetExtensionName(fileName))
    If extension = "bas" Then
        expectedType = 1
    ElseIf extension = "cls" Then
        expectedType = 2
    Else
        expectedType = 3
    End If
    If StrComp(item.Name, fso.GetBaseName(fileName), vbBinaryCompare) <> 0 Then
        If verifying Then
            FailVerify "Saved component name mismatch: " & fileName
        Else
            FailBuild "Imported component name mismatch: " & fileName
        End If
    End If
    If item.Type <> expectedType Then
        If verifying Then
            FailVerify "Saved component type mismatch: " & fileName
        Else
            FailBuild "Imported component type mismatch: " & fileName
        End If
    End If
    If item.CodeModule.CountOfLines = 0 Then
        If verifying Then
            FailVerify "Saved component has no code: " & fileName
        Else
            FailBuild "Imported component has no code: " & fileName
        End If
    End If
End Sub

Function FileSha256(path)
    Dim process, output, lines, line, candidate
    Set process = shell.Exec("certutil.exe -hashfile """ & path & """ SHA256")
    Do While process.Status = 0
        WScript.Sleep 50
    Loop
    output = process.StdOut.ReadAll & vbLf & process.StdErr.ReadAll
    If process.ExitCode <> 0 Then Fail "certutil could not hash: " & path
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

Function IsSha256(value)
    Dim re
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^[0-9A-Fa-f]{64}$"
    IsSha256 = re.Test(value)
End Function

Function WordIsRunning()
    Dim manager, processes
    Set manager = GetObject("winmgmts:\\.\root\cimv2")
    Set processes = manager.ExecQuery( _
        "SELECT * FROM Win32_Process WHERE Name='WINWORD.EXE'")
    WordIsRunning = (processes.Count > 0)
End Function
