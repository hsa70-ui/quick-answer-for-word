' Starts the Quick Answer helper with no window. Used by the sign-in shortcut
' (npm run autostart) and by "npm run helper:start".
' Output goes to data\helper.log. If the helper stops with an error it is started
' again after a pause, a limited number of times, so a second copy (port already in
' use) or a broken setup does not loop for ever.
Option Explicit

Const MAX_LOG_BYTES = 5000000
Const MAX_QUICK_FAILURES = 10
Const RETRY_DELAY_MS = 10000
Const HEALTHY_RUN_SECONDS = 300

Dim fso, shell, root, dataDir, logPath, nodePath, cmd, failures, rc, startedAt

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

root = fso.GetParentFolderName(fso.GetParentFolderName(WScript.ScriptFullName))
dataDir = fso.BuildPath(root, "data")
logPath = fso.BuildPath(dataDir, "helper.log")
If Not fso.FolderExists(dataDir) Then fso.CreateFolder dataDir

nodePath = "node"
If fso.FileExists(shell.ExpandEnvironmentStrings("%ProgramFiles%\nodejs\node.exe")) Then
  nodePath = shell.ExpandEnvironmentStrings("%ProgramFiles%\nodejs\node.exe")
End If

shell.CurrentDirectory = root
cmd = "cmd /d /c """"" & nodePath & """ ""server\index.js"" >> ""data\helper.log"" 2>&1"""

failures = 0
Do
  RotateLog
  AppendLine "[launcher] starting the helper " & Now
  startedAt = Timer
  rc = shell.Run(cmd, 0, True)
  If rc = 0 Then Exit Do
  If SecondsSince(startedAt) >= HEALTHY_RUN_SECONDS Then failures = 0
  failures = failures + 1
  AppendLine "[launcher] helper stopped with code " & rc & " (" & failures & " of " & MAX_QUICK_FAILURES & ") " & Now
  If failures >= MAX_QUICK_FAILURES Then
    AppendLine "[launcher] giving up; fix the problem above, then run: npm run helper:start"
    Exit Do
  End If
  WScript.Sleep RETRY_DELAY_MS
Loop

Function SecondsSince(t)
  Dim d
  d = Timer - t
  If d < 0 Then d = d + 86400
  SecondsSince = d
End Function

Sub RotateLog
  On Error Resume Next
  If fso.FileExists(logPath) Then
    If fso.GetFile(logPath).Size > MAX_LOG_BYTES Then
      If fso.FileExists(logPath & ".1") Then fso.DeleteFile logPath & ".1", True
      fso.MoveFile logPath, logPath & ".1"
    End If
  End If
  On Error GoTo 0
End Sub

Sub AppendLine(text)
  On Error Resume Next
  Dim f
  Set f = fso.OpenTextFile(logPath, 8, True)
  f.WriteLine text
  f.Close
  On Error GoTo 0
End Sub
