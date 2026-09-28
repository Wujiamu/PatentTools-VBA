Option Explicit

Dim fso, shellApp, rootDir, launcher
Set fso = CreateObject("Scripting.FileSystemObject")
rootDir = fso.GetParentFolderName(WScript.ScriptFullName)
launcher = fso.BuildPath(rootDir, "scripts\build-package-windows.cmd")

If Not fso.FileExists(launcher) Then
    MsgBox "Installation files are incomplete. Extract the whole ZIP, then retry.", _
        vbCritical, "PatentTools"
    WScript.Quit 1
End If

Set shellApp = CreateObject("Shell.Application")
shellApp.ShellExecute launcher, "--install", rootDir, "open", 1
