Option Compare Database
Option Explicit

' ---------------------------------------------------------------------------
' modDataFilesTest: what tools\Test-DataFiles.ps1 needs done inside the app.
' The script loads it into its own copy of the front end only; it is never
' part of the app. PowerShell can't read Access's forms and controls, so they
' are read and used here. Each function returns text. One that fails returns
' "error" and why: raised, it would stop Access with a window. One that only
' does something returns "" when it is done.
' ---------------------------------------------------------------------------

' The name of the form on the page shown, or what is so instead.
Public Function DfTestPage() As String
    On Error GoTo Fail
    If IsFormOpen("frmSplash") Then
        DfTestPage = "(starting)"
    ElseIf Not IsFormOpen("frmMain") Then
        DfTestPage = "(no main window)"
    Else
        DfTestPage = Forms("frmMain").Controls("sfPage").Form.Name
    End If
    Exit Function
Fail:
    DfTestPage = "error " & Err.Number & ": " & Err.Description
End Function

' Property prop of control ctl on the page shown, as text; of the main window
' itself with inShell True.
Public Function DfTestRead(ByVal ctl As String, ByVal prop As String, ByVal inShell As Boolean) As String
    Dim F As Form, c As Object
    On Error GoTo Fail
    Set F = Forms("frmMain")
    If Not inShell Then Set F = F.Controls("sfPage").Form
    Set c = F.Controls(ctl)
    If prop = "Value" Then              ' not in a control's Properties while its form is open (error 2455)
        DfTestRead = Nz(c.Value, "")
    Else
        DfTestRead = Nz(c.Properties(prop).Value, "")
    End If
    Exit Function
Fail:
    DfTestRead = "error " & Err.Number & ": " & Err.Description
End Function

' How many files the page shows a card for.
Public Function DfTestCards() As String
    Dim c As Control, n As Long
    On Error GoTo Fail
    For Each c In Forms("frmMain").Controls("sfPage").Form.Controls
        If c.Name Like "txtPath#" Then n = n + 1
    Next
    DfTestCards = n
    Exit Function
Fail:
    DfTestCards = "error " & Err.Number & ": " & Err.Description
End Function

' Click Change on file key's card.
Public Function DfTestChange(ByVal key As String) As String
    Dim F As Object
    On Error GoTo Fail
    Set F = Forms("frmMain").Controls("sfPage").Form
    F.ChangeFile key
    Exit Function
Fail:
    DfTestChange = "error " & Err.Number & ": " & Err.Description
End Function

' The app's own message when one is open ("" when none is).
Public Function DfTestMessage() As String
    On Error GoTo Fail
    If IsFormOpen("dlgMessage") Then DfTestMessage = KitMsgText()
    Exit Function
Fail:
    DfTestMessage = "error " & Err.Number & ": " & Err.Description
End Function

' Close the open window name, as its Close button does.
Public Function DfTestClose(ByVal name As String) As String
    On Error GoTo Fail
    DoCmd.Close acForm, name, acSaveNo
    Exit Function
Fail:
    DfTestClose = "error " & Err.Number & ": " & Err.Description
End Function

' Be person id, without signing in.
Public Function DfTestBe(ByVal id As Long) As String
    On Error GoTo Fail
    TempVars("PersonID") = id
    TempVars("Username") = Nz(DLookup("username", PERSON_TABLE, "person_id=" & id), "")
    Exit Function
Fail:
    DfTestBe = "error " & Err.Number & ": " & Err.Description
End Function

' Sign in as person id on the open sign-in screen, without typing.
Public Function DfTestSignIn(ByVal id As Long) As String
    On Error GoTo Fail
    DfTestSignIn = DfTestBe(id)
    If Len(DfTestSignIn) > 0 Then Exit Function
    TempVars("DialogResult") = "ok"
    DoCmd.Close acForm, "dlgSignIn", acSaveNo
    Exit Function
Fail:
    DfTestSignIn = "error " & Err.Number & ": " & Err.Description
End Function
