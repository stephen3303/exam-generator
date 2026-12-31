Option Compare Database
Option Explicit

' ---------------------------------------------------------------------------
' modRefPages: checks the pages that show references, in the app itself.
' tools\ref-checks.ps1 loads it into its own copy of the front end only; it is
' never part of the app. PowerShell can't read Access's forms and controls, so
' they are read here:
'   RefPageIs(state)   "yes", or what is so instead. ref-checks.ps1 asks again
'                      until yes: a page is swapped by a form's timer, after
'                      the call that asks for it returns.
'   RefPageDo(act)     does or checks one step; its lines start with ok or
'                      FAIL, and nothing means it was done.
' ---------------------------------------------------------------------------

Private m_errors As Long        ' rows in the error log when the app had started

Public Function RefPageIs(ByVal state As String) As String
    Dim says As String
    On Error GoTo Fail
    Select Case state
        Case "start"
            If IsFormOpen("frmSplash") Or Not IsFormOpen("frmMain") Then says = "the app is still starting" Else says = PageIs("dash")
        Case "library": says = FormIs(REFS_FORM, True)
        Case "library closed": says = FormIs(REFS_FORM, False)
        Case "cite": says = FormIs("dlgCite", True)
        Case Else: says = PageIs(state)
    End Select
    If says <> "yes" And IsFormOpen("dlgMessage") Then says = says & "; the app says: " & Forms("dlgMessage").Controls("txtMsg").Value
    RefPageIs = says
    Exit Function
Fail:
    RefPageIs = "error " & Err.Number & ": " & Err.Description
End Function

Private Function PageIs(ByVal key As String) As String
    If ShellPageKey() = key Then PageIs = "yes" Else PageIs = "the page shown is '" & ShellPageKey() & "'"
End Function

Private Function FormIs(ByVal name As String, ByVal shown As Boolean) As String
    If IsFormOpen(name) = shown Then FormIs = "yes" Else FormIs = name & IIf(shown, " isn't open", " is still open")
End Function

Public Function RefPageDo(ByVal act As String) As String
    Dim F As Form, n As Long
    On Error GoTo Fail
    Select Case act
        Case "started"
            m_errors = DCount("*", "error_log")
        Case "sidebar"
            RefPageDo = Sidebar()
        Case "go questions"
            ShellGo "questions"
        Case "go qedit"
            ShellGo "qedit"
        Case "references tab"
            Set F = Forms("frmMain").Controls("sfPage").Form
            F.TabPick "r"
            n = RowsShown(F.Controls("sfRefs").Form)
            RefPageDo = ResultLine(n = 7, "its References tab lists the library's 7 publications (" & n & ")") & _
                ResultLine(F.Controls("sfRefs").Visible And F.Controls("lblRListHdr").Caption = "References", "and says the library is connected") & _
                ResultLine(Len(F.Controls("lblRefTitle").Caption) > 0, "and shows one: " & F.Controls("lblRefTitle").Caption)
        Case "open library"        ' what the sidebar's item runs, without waiting for the window
            ShellRunLater Forms("frmMain"), "OpenReferenceLibrary()"
        Case "close library"
            DoCmd.Close acForm, REFS_FORM, acSaveNo
        Case "open cite"
            DoCmd.OpenForm "dlgCite", OpenArgs:="mode=cite"
        Case "cite"
            Set F = Forms("dlgCite")
            RefPageDo = ResultLine(F.Controls("btnAddLib").Visible And InStr(F.Controls("txtRef").Tag & "", REF_TABLE) > 0, "and lists the shared library")
            DoCmd.Close acForm, "dlgCite", acSaveNo
        Case "errors"
            n = DCount("*", "error_log") - m_errors
            RefPageDo = ResultLine(n = 0, "nothing went into the error log" & IIf(n > 0, ": " & LastError(), ""))
        Case Else
            RefPageDo = ResultLine(False, "there is no step " & act)
    End Select
    Exit Function
Fail:
    RefPageDo = "FAIL  " & act & ": error " & Err.Number & ", " & Err.Description & vbCrLf
End Function

Private Function ResultLine(ByVal ok As Boolean, ByVal what As String) As String
    ResultLine = IIf(ok, "ok    ", "FAIL  ") & what & vbCrLf
End Function

Private Function RowsShown(F As Form) As Long
    Dim rs As DAO.Recordset
    Set rs = F.RecordsetClone
    If Not rs.EOF Then rs.MoveLast
    RowsShown = rs.RecordCount
End Function

Private Function LastError() As String
    Dim id As Long
    id = Nz(DMax("id", "error_log"), 0)
    LastError = Nz(DLookup("source", "error_log", "id=" & id), "") & ": " & Nz(DLookup("description", "error_log", "id=" & id), "")
End Function

' The Reference library item is there, and no two sidebar items overlap.
Private Function Sidebar() As String
    Dim F As Form, a As Control, b As Control, n As Long, over As String
    Set F = Forms("frmMain")
    Sidebar = ResultLine(F.Controls("nb_reflib").Visible And F.Controls("nt_reflib").Caption = "Reference library", "the sidebar has Reference library")
    For Each a In F.Controls
        If a.Name Like "nb_*" Then
            If a.Visible Then
                n = n + 1
                For Each b In F.Controls
                    If b.Name Like "nb_*" And b.Name <> a.Name Then
                        If b.Visible And b.Top >= a.Top And b.Top < a.Top + a.Height Then over = over & " " & a.Name & " and " & b.Name
                    End If
                Next
            End If
        End If
    Next
    Sidebar = Sidebar & ResultLine(n >= 13 And Len(over) = 0, "its " & n & " items don't overlap" & over)
End Function
