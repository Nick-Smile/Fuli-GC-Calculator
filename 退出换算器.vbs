Option Explicit
Dim shell, files
Set shell = CreateObject("WScript.Shell")
Set files = CreateObject("Scripting.FileSystemObject")
shell.CurrentDirectory = files.GetParentFolderName(WScript.ScriptFullName)
shell.Run "pythonw.exe -X utf8 app\desktop.py --stop", 0, False
