Option Explicit
' Forwarding shim for shortcuts that still point at the .vbs launcher.
' ASCII only. The launcher name is built with ChrW so this file stays pure ASCII.

Dim fso, shell, scriptDir, cmdName, cmdPath
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
cmdName = "YakuLingo" & ChrW(&H8D77) & ChrW(&H52D5) & ".cmd"
cmdPath = fso.BuildPath(scriptDir, cmdName)

If Not fso.FileExists(cmdPath) Then
    MsgBox "The launcher (.cmd) was not found." & vbCrLf & scriptDir & vbCrLf & "Please contact the administrator.", 16, "YakuLingo"
    WScript.Quit 1
End If

shell.Run """" & cmdPath & """", 1, False
