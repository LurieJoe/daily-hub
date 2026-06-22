Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
WshShell.CurrentDirectory = fso.GetParentFolderName(WScript.ScriptFullName)

' Start Daily Hub with auto-restart loop (hidden window)
' Logs output to daily-hub.log for troubleshooting
WshShell.Run "cmd /c start-loop.cmd", 0, False
