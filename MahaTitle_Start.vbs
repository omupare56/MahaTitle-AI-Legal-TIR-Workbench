Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
baseDir = fso.GetParentFolderName(WScript.ScriptFullName)
shell.CurrentDirectory = baseDir

pyw1 = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe")
pyw2 = "C:\Program Files\Python314\pythonw.exe"

If fso.FileExists(pyw1) Then
    shell.Run """" & pyw1 & """ """ & baseDir & "\RUN_WORKBENCH.py""", 0, False
ElseIf fso.FileExists(pyw2) Then
    shell.Run """" & pyw2 & """ """ & baseDir & "\RUN_WORKBENCH.py""", 0, False
Else
    shell.Run "pythonw.exe """ & baseDir & "\RUN_WORKBENCH.py""", 0, False
End If
