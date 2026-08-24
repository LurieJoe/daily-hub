Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
WshShell.CurrentDirectory = scriptDir

' Start Daily Hub with auto-restart loop (hidden window).
' The batch MUST be referenced by absolute, quoted path: this machine sets
' NoDefaultCurrentDirectoryInExePath=1, so cmd will NOT find a batch file by
' bare name in the current directory. Chr(34) embeds the surrounding quotes.
WshShell.Run "cmd /c " & Chr(34) & scriptDir & "\start-loop.cmd" & Chr(34), 0, False
