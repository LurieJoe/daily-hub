Set WshShell = CreateObject("WScript.Shell")
WshShell.CurrentDirectory = "C:\Users\jolurie\Desktop\agent-hub"

' Start Agent Hub with auto-restart loop (hidden window)
' Logs output to agent-hub.log for troubleshooting
WshShell.Run "cmd /c start-loop.cmd", 0, False
