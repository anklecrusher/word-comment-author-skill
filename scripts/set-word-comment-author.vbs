Option Explicit

Dim args, modeCheck, modeFollowSignin, modeRestoreAccount, authorName, initials
Dim wordApp, createdNew, shell

Set args = WScript.Arguments
modeCheck = False
modeFollowSignin = False
modeRestoreAccount = False
authorName = "Guo Ning"
initials = "GN"

If args.Count > 0 Then
  If LCase(args(0)) = "--check" Then
    modeCheck = True
  ElseIf LCase(args(0)) = "--follow-signin" Then
    modeFollowSignin = True
  ElseIf LCase(args(0)) = "--restore-account" Then
    modeRestoreAccount = True
    If args.Count > 1 Then authorName = args(1)
    If args.Count > 2 Then initials = args(2)
  Else
    authorName = args(0)
  End If
End If

If args.Count > 1 And Not modeRestoreAccount Then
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
If modeRestoreAccount Then
  wordApp.Options.UseLocalUserInfo = False
Else
  wordApp.Options.UseLocalUserInfo = True
End If

Set shell = CreateObject("WScript.Shell")
On Error Resume Next
shell.RegWrite "HKCU\Software\Microsoft\Office\Common\UserInfo\UserName", authorName, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\Common\UserInfo\UserInitials", initials, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\16.0\Common\UserInfo\UserName", authorName, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\16.0\Common\UserInfo\UserInitials", initials, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\16.0\Word\Options\UserName", authorName, "REG_SZ"
shell.RegWrite "HKCU\Software\Microsoft\Office\16.0\Word\Options\UserInitials", initials, "REG_SZ"
shell.RegDelete "HKCU\Software\Policies\Microsoft\Office\Common\UserInfo\uselocal"

If modeRestoreAccount Then
  WScript.Echo "OK: Word local author values restored to " & authorName & " / " & initials & " and UseLocalUserInfo=False."
Else
  WScript.Echo "OK: Word comment author set to " & authorName & " / " & initials & " and UseLocalUserInfo=True."
End If

If createdNew Then
  wordApp.Quit
End If
