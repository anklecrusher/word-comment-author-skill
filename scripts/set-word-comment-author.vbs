Option Explicit

Dim args, modeCheck, modeFollowSignin, authorName, initials
Dim wordApp, createdNew, shell

Set args = WScript.Arguments
modeCheck = False
modeFollowSignin = False
authorName = "Guo Ning"
initials = "GN"

If args.Count > 0 Then
  If LCase(args(0)) = "--check" Then
    modeCheck = True
  ElseIf LCase(args(0)) = "--follow-signin" Then
    modeFollowSignin = True
  Else
    authorName = args(0)
  End If
End If

If args.Count > 1 Then
  initials = args(1)
End If

createdNew = False
On Error Resume Next
Set wordApp = GetObject(, "Word.Application")
If Err.Number <> 0 Then
  Err.Clear
  Set wordApp = CreateObject("Word.Application")
  createdNew = True
  wordApp.Visible = False
End If

If Err.Number <> 0 Or wordApp Is Nothing Then
  WScript.Echo "ERROR: Could not start or attach to Word. " & Err.Number & " " & Err.Description
  WScript.Quit 1
End If

If modeCheck Then
  WScript.Echo "UserName=" & wordApp.UserName
  WScript.Echo "UserInitials=" & wordApp.UserInitials
  WScript.Echo "UseLocalUserInfo=" & CStr(wordApp.Options.UseLocalUserInfo)
  If createdNew Then wordApp.Quit
  WScript.Quit 0
End If

If modeFollowSignin Then
  wordApp.Options.UseLocalUserInfo = False
  WScript.Echo "OK: Word will follow the signed-in Office account for author info."
  If createdNew Then wordApp.Quit
  WScript.Quit 0
End If

wordApp.UserName = authorName
wordApp.UserInitials = initials
wordApp.Options.UseLocalUserInfo = True

Set shell = CreateObject("WScript.Shell")
On Error Resume Next
shell.RegWrite "HKCU\Software\Microsoft\Office\Common\UserInfo\UserName", authorName, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\Common\UserInfo\UserInitials", initials, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\16.0\Common\UserInfo\UserName", authorName, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\16.0\Common\UserInfo\UserInitials", initials, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\16.0\Word\Options\UserName", authorName, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\16.0\Word\Options\UserInitials", initials, "REG_SZ"

WScript.Echo "OK: Word comment author set to " & authorName & " / " & initials & " and UseLocalUserInfo=True."

If createdNew Then
  wordApp.Quit
End If
