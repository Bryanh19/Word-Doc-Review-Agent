' Launch the Document Review Agent without showing a command prompt
' Double-click this file to start the app

Set WshShell = CreateObject("WScript.Shell")
WshShell.CurrentDirectory = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
WshShell.Run "pythonw review_app.py", 0, False
