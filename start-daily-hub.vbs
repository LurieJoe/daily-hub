Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

folder = fso.GetParentFolderName(WScript.ScriptFullName)

If IsDailyHubRunning() Then
  WScript.Quit 0
End If

shell.CurrentDirectory = folder
shell.Environment("PROCESS")("DAILY_HUB_DATA_DIR") = shell.ExpandEnvironmentStrings("%USERPROFILE%") & "\DailyHub\data"
shell.Run Chr(34) & "C:\Program Files\nodejs\node.exe" & Chr(34) & " " & Chr(34) & folder & "\server.js" & Chr(34), 0, False

Function IsDailyHubRunning()
  On Error Resume Next
  Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
  http.setTimeouts 500, 500, 500, 500
  http.open "GET", "http://127.0.0.1:5050/", False
  http.send
  IsDailyHubRunning = (Err.Number = 0 And http.status = 200)
  Err.Clear
  On Error GoTo 0
End Function
