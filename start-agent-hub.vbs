Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
WshShell.CurrentDirectory = fso.GetParentFolderName(WScript.ScriptFullName)

' Start Agent Hub with auto-restart loop (hidden window)
' Logs output to agent-hub.log for troubleshooting
WshShell.Run "cmd /c start-loop.cmd", 0, False
