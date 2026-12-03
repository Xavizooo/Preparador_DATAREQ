Option Explicit
Dim shell, fso, folder, pythonExe, scriptPath
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
folder = fso.GetParentFolderName(WScript.ScriptFullName)
shell.CurrentDirectory = folder
pythonExe = fso.BuildPath(folder, ".venv\Scripts\pythonw.exe")
scriptPath = fso.BuildPath(folder, "app.py")
If fso.FileExists(pythonExe) Then
    shell.Run Chr(34) & pythonExe & Chr(34) & " " & Chr(34) & scriptPath & Chr(34), 1, False
Else
    shell.Run Chr(34) & fso.BuildPath(folder, "INSTALAR.bat") & Chr(34), 1, False
End If
