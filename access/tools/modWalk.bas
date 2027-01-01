Option Compare Database
Option Explicit

' ---------------------------------------------------------------------------
' modWalk: the hands and eyes of tools\Test-EmptyStart.ps1 and Test-Upgrade.ps1
' inside the app (through AppWalk.ps1). They load it into their own copies of
' the front end only; it is never part of the app. It uses the app's own pages as a person does: it presses
' their buttons, types in their boxes and picks from their lists, so the
' pages' own code runs. What a person couldn't use (a hidden or greyed
' button, a locked box) is refused here too.
'
' "where" names a form: "page" is the page shown in the main window, "shell"
' the main window, anything else an open window (dlgInput). "page/sfDetail"
' is the form in that page's sfDetail.
'
' A press returns before the button's code runs (WalkClick starts a Windows
' timer that presses it), because that code may open a window that waits for
' an answer, and the script has to give it.
'
' Functions that do something return "" when it is done, else why not.
' Errors are returned, never raised: raised, they would stop Access with a
' window of its own.
' ---------------------------------------------------------------------------

Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr, _
    ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare PtrSafe Function GetFocus Lib "user32" () As LongPtr
Private Declare PtrSafe Function SetActiveWindow Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function PostMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long

Private Const WM_KEYDOWN As Long = &H100
Private Const WM_KEYUP As Long = &H101
Private Const VK_SPACE As Long = &H20

Private m_where As String       ' the press that waits for its timer
Private m_name As String
Private m_late As String        ' why the last press failed after WalkClick returned
Private m_how As Long           ' how a button is pressed: 0 its default action, 1 the space bar, 2 its click's function

' ---------------------------------------------------------------------------
' Doing
' ---------------------------------------------------------------------------

' Press button or link name. See the top of the module.
Public Function WalkClick(ByVal where As String, ByVal name As String) As String
    Dim c As Control
    On Error GoTo Fail
    Set c = FormAt(where).Controls(name)
    If Not c.Visible Then WalkClick = name & " isn't shown": Exit Function
    If c.ControlType <> acLabel Then
        If Not c.Enabled Then WalkClick = name & " is greyed out": Exit Function
    End If
    m_where = where: m_name = name: m_late = ""
    If SetTimer(0, 0, 10, AddressOf WalkTick) = 0 Then WalkClick = "no timer to press " & name
    Exit Function
Fail:
    WalkClick = Problem("press " & name)
End Function

' Windows calls this when WalkClick's timer is up.
Public Sub WalkTick(ByVal hwnd As LongPtr, ByVal msg As Long, ByVal id As LongPtr, ByVal ticks As Long)
    On Error GoTo Fail
    KillTimer 0, id
    PressNow FormAt(m_where), m_name
    Exit Sub
Fail:
    m_late = Problem("press " & m_name)
End Sub

' How the next buttons are pressed (m_how).
Public Function WalkHow(ByVal how As Long) As String
    m_how = how
End Function

Private Sub PressNow(frm As Form, ByVal name As String)
    Dim c As Control, o As Object, act As String, h As LongPtr
    Set c = frm.Controls(name)
    If c.ControlType = acLabel Then
        ' A link: a label can't take the focus, so run what its click runs.
        act = Mid$(c.OnClick & "", 2)
        If act Like "TabPick(""*"")" Then
            frm.TabPick Split(act, """")(1)
        Else
            Eval act
        End If
        Exit Sub
    End If
    FocusOn m_where, name           ' leaves the box typed in, which takes what was typed
    If m_how = 0 Then
        Set o = c
        o.accDoDefaultAction 0&
    ElseIf m_how = 2 Then
        ' "=ToggleSwitch([Form],""tgDH"")" or "=SegmentClick([Form],""segType"",""tf"")"
        act = c.OnClick & ""
        If act Like "=ToggleSwitch(*" Then
            ToggleSwitch frm, Split(act, """")(1)
        ElseIf act Like "=SegmentClick(*" Then
            SegmentClick frm, Split(act, """")(1), Split(act, """")(3)
        Else
            Err.Raise 5, "modWalk", "its click runs " & act
        End If
    Else
        h = GetFocus()
        If h = 0 Then                       ' Access isn't the window in front: give it back its keyboard focus
            SetActiveWindow Application.hWndAccessApp
            FocusOn m_where, name
            h = GetFocus()
        End If
        If h = 0 Then Err.Raise 5, "modWalk", "no window has the keyboard"
        PostMessageW h, WM_KEYDOWN, VK_SPACE, &H390001
        PostMessageW h, WM_KEYUP, VK_SPACE, &HC0390001
    End If
End Sub

' Type text in box or list name, over what it holds. The box takes it when
' the focus leaves it (the next press or box).
Public Function WalkType(ByVal where As String, ByVal name As String, ByVal text As String) As String
    Dim c As Control
    On Error GoTo Fail
    Set c = FormAt(where).Controls(name)
    If Not c.Visible Then WalkType = name & " isn't shown": Exit Function
    If Not c.Enabled Then WalkType = name & " is greyed out": Exit Function
    If c.Locked Then WalkType = name & " is locked": Exit Function
    FocusOn where, name
    c.text = text                           ' as typing does: its Change runs, and its AfterUpdate as the focus leaves
    Exit Function
Fail:
    WalkType = Problem("type in " & name)
End Function

' Type text in picker name (modMenu.PickBox) and take the first row its list shows with Enter.
Public Function WalkPick(ByVal where As String, ByVal name As String, ByVal text As String) As String
    Dim c As Control, k As Integer
    On Error GoTo Fail
    WalkPick = WalkType(where, name, text)
    If Len(WalkPick) > 0 Then Exit Function
    Set c = FormAt(where).Controls(name)
    If Not IsFormOpen("dlgPick") Then k = vbKeyDown: KitPickKey c, k
    k = vbKeyReturn
    KitPickKey c, k
    If Nz(FormAt(where).Controls(name & "Key").Value, 0) = 0 Then WalkPick = "no row for """ & text & """ to pick in " & name
    Exit Function
Fail:
    WalkPick = Problem("pick in " & name)
End Function

' Click the row with key id in table sf.
Public Function WalkRow(ByVal where As String, ByVal sf As String, ByVal id As Long) As String
    Dim g As Form, rs As DAO.Recordset
    On Error GoTo Fail
    Set g = FormAt(where).Controls(sf).Form
    Set rs = g.RecordsetClone
    rs.FindFirst "id=" & id
    If rs.NoMatch Then WalkRow = "row " & id & " isn't listed in " & sf: Exit Function
    FocusOn where, sf
    g.Bookmark = rs.Bookmark
    g.RowClick
    Exit Function
Fail:
    WalkRow = Problem("click row " & id & " of " & sf)
End Function

' Show page n (from 0) of tab control name.
Public Function WalkTab(ByVal where As String, ByVal name As String, ByVal n As Long) As String
    On Error GoTo Fail
    FormAt(where).Controls(name).Value = n
    Exit Function
Fail:
    WalkTab = Problem("open tab " & n & " of " & name)
End Function

' What Download a copy does once the person has picked where: copy exam examId's Word document to dest.
Public Function WalkCopy(ByVal examId As Long, ByVal dest As String) As String
    Dim note As String
    On Error GoTo Fail
    WalkCopy = DownloadExam(examId, dest, note)
    Exit Function
Fail:
    WalkCopy = Problem("copy exam " & examId)
End Function

' ---------------------------------------------------------------------------
' Looking
' ---------------------------------------------------------------------------

' The form of the page shown, or what is so instead.
Public Function WalkPage() As String
    On Error GoTo Fail
    If IsFormOpen("frmSplash") Then
        WalkPage = "(starting)"
    ElseIf Not IsFormOpen("frmMain") Then
        WalkPage = "(no main window)"
    Else
        WalkPage = Forms("frmMain").Controls("sfPage").Form.name
    End If
    Exit Function
Fail:
    WalkPage = Problem("read the page")
End Function

' Property prop of control name, as text; "Value" is what a box holds.
Public Function WalkRead(ByVal where As String, ByVal name As String, ByVal prop As String) As String
    Dim c As Object
    On Error GoTo Fail
    Set c = FormAt(where).Controls(name)
    If prop = "Value" Then WalkRead = Nz(c.Value, "") Else WalkRead = Nz(c.Properties(prop).Value, "")
    Exit Function
Fail:
    WalkRead = Problem("read " & name)
End Function

' The keys of the rows table sf lists, top to bottom, with commas.
Public Function WalkRows(ByVal where As String, ByVal sf As String) As String
    Dim rs As DAO.Recordset
    On Error GoTo Fail
    Set rs = FormAt(where).Controls(sf).Form.RecordsetClone
    If rs.RecordCount > 0 Then rs.MoveFirst
    Do While Not rs.EOF
        WalkRows = WalkRows & IIf(Len(WalkRows) > 0, ",", "") & rs!id
        rs.MoveNext
    Loop
    Exit Function
Fail:
    WalkRows = Problem("read the rows of " & sf)
End Function

' What the app's message window says, "" when it isn't open.
Public Function WalkMessage() As String
    On Error GoTo Fail
    If IsFormOpen("dlgMessage") Then WalkMessage = KitMsgText()
    Exit Function
Fail:
    WalkMessage = Problem("read the message")
End Function

' The button of the message window that reads cap (btn1 to btn3), or "".
Public Function WalkAnswer(ByVal cap As String) As String
    Dim i As Long
    On Error GoTo Fail
    For i = 1 To 3
        With Forms("dlgMessage").Controls("btn" & i)
            If .Visible And .Caption = cap Then WalkAnswer = .name: Exit Function
        End With
    Next
Fail:
End Function

' What the app's question window asks, "" when it isn't open.
Public Function WalkPrompt() As String
    On Error GoTo Fail
    If IsFormOpen("dlgInput") Then WalkPrompt = KitInputPrompt()
    Exit Function
Fail:
    WalkPrompt = Problem("read the question")
End Function

' The last toast's words, "" when none shows.
Public Function WalkToast() As String
    On Error Resume Next
    If IsFormOpen("dlgToast") Then WalkToast = Forms("dlgToast").Controls("lblMsg").Caption
End Function

' The texts shown on a form that don't fit their labels, buttons and read-only
' boxes, one a line, and the labels whose texts lie over each other; "" when
' there are none. Measured (MeasureText), not seen, so it allows a pixel or two.
' Forms inside it are looked at too, but not tables (their columns have their own
' rules), nor boxes that scroll.
Public Function WalkFit(ByVal where As String) As String
    On Error GoTo Fail
    WalkFit = FitForm(FormAt(where))
    Exit Function
Fail:
    WalkFit = Problem("measure " & where)
End Function

Private Function FitForm(frm As Form) As String
    Dim c As Control, s As String, n As Long, room As Long, w As Long, lineH As Long
    Dim at() As Variant, k As Long, i As Long, j As Long, moreW As Long, moreH As Long
    ReDim at(0 To frm.Controls.Count)
    ' An anchored control's place and size read as designed: how much larger than that the form is now.
    moreW = frm.InsideWidth - frm.Width: If moreW < 0 Then moreW = 0
    moreH = frm.InsideHeight - frm.Section(acDetail).Height: If moreH < 0 Then moreH = 0
    For Each c In frm.Controls
        If IsShown(c) Then
            If c.ControlType = acSubform Then
                If Len(c.SourceObject) > 0 Then
                    If c.Form.DefaultView = 0 Then FitForm = FitForm & FitForm(c.Form)
                End If
            Else
                s = ShownText(c)
                If Len(s) > 0 Then
                    w = c.Width - 30 - Margins(c) + IIf(c.HorizontalAnchor = acHorizontalAnchorBoth, moreW, 0)
                    lineH = CLng(c.FontSize * 26.6)             ' Segoe UI's line, 1.33 of its size, in twips
                    n = LinesOf(s, c.FontSize, c.FontWeight, w)
                    room = Int((c.Height + IIf(c.VerticalAnchor = acVerticalAnchorBoth, moreH, 0) + 45) / lineH)
                    If room < 1 Then room = 1
                    If n > room Then FitForm = FitForm & vbCrLf & frm.name & "." & c.name & " shows " & room & " of " & n & _
                        IIf(n = 1, " line: ", " lines: ") & Left$(s, 80)
                    If c.ControlType = acLabel And n = 1 Then
                        at(k) = Array(c.name, s, TextLeft(c, s, w) + IIf(c.HorizontalAnchor = acHorizontalAnchorRight, moreW, 0), _
                            c.Top + IIf(c.VerticalAnchor = acVerticalAnchorBottom, moreH, 0), MeasureText(s, c.FontSize, c.FontWeight), lineH, c.Section)
                        k = k + 1
                    End If
                End If
            End If
        End If
    Next
    For i = 0 To k - 2
        For j = i + 1 To k - 1
            If at(i)(1) <> at(j)(1) And at(i)(6) = at(j)(6) Then
                If at(i)(2) + at(i)(4) > at(j)(2) + 45 And at(j)(2) + at(j)(4) > at(i)(2) + 45 And _
                   at(i)(3) + at(i)(5) > at(j)(3) + 75 And at(j)(3) + at(j)(5) > at(i)(3) + 75 Then
                    FitForm = FitForm & vbCrLf & frm.name & "." & at(i)(0) & " and " & at(j)(0) & " overlap: " & Left$(at(i)(1), 40) & " / " & Left$(at(j)(1), 40)
                End If
            End If
        Next
    Next
End Function

' Whether a person sees control c: visible, and on the page of its tab control that is open.
Private Function IsShown(c As Control) As Boolean
    On Error Resume Next
    IsShown = c.Visible
    If TypeName(c.Parent) = "Page" Then IsShown = IsShown And (c.Parent.PageIndex = c.Parent.Parent.Value)
End Function

' The text control c shows, "" for one that isn't measured: an icon, a box
' that scrolls or can be typed in, a picture.
Private Function ShownText(c As Control) As String
    On Error Resume Next
    Select Case c.ControlType
        Case acLabel, acCommandButton, acToggleButton
            ShownText = Replace(Replace(Replace(c.Caption, "&&", ChrW(1)), "&", ""), ChrW(1), "&")
        Case acTextBox
            If c.Locked And c.ScrollBars = 0 Then ShownText = Nz(c.Value, "")
    End Select
    If Not c.FontName Like "Segoe UI*" Or c.FontName Like "*Symbol*" Then ShownText = ""
    ShownText = Trim$(ShownText)
End Function

Private Function Margins(c As Control) As Long
    On Error Resume Next
    Margins = c.LeftMargin
    Margins = Margins + c.RightMargin
End Function

' Where text s of one line starts in label c (TextAlign: 2 center, 3 right).
Private Function TextLeft(c As Control, ByVal s As String, ByVal w As Long) As Long
    Dim spare As Long
    spare = w - MeasureText(s, c.FontSize, c.FontWeight)
    TextLeft = c.Left
    If c.TextAlign = 2 Then TextLeft = c.Left + spare \ 2
    If c.TextAlign = 3 Then TextLeft = c.Left + spare
End Function

' How many lines text s takes in width w, wrapped after its words.
Private Function LinesOf(ByVal s As String, ByVal size As Long, ByVal weight As Long, ByVal w As Long) As Long
    Dim para As Variant, word As Variant, ln As String, t As String
    For Each para In Split(Replace(s, vbCrLf, vbLf), vbLf)
        LinesOf = LinesOf + 1
        ln = ""
        For Each word In Split(para, " ")
            t = ln & IIf(Len(ln) > 0, " ", "") & word
            If Len(ln) > 0 And MeasureText(t, size, weight) > w + 30 Then
                LinesOf = LinesOf + 1
                ln = word
            Else
                ln = t
            End If
        Next
        If InStr(para, " ") = 0 And MeasureText(CStr(para), size, weight) > w + 30 Then LinesOf = LinesOf + 1      ' one long word is cut
    Next
End Function

' For a failure: the open windows, and what went wrong in the last press.
Public Function WalkState() As String
    Dim i As Long
    On Error Resume Next
    For i = 0 To Forms.Count - 1
        WalkState = WalkState & IIf(i > 0, ", ", "") & Forms(i).name
    Next
    WalkState = "Open: " & WalkState & "." & IIf(Len(m_late) > 0, " The press: " & m_late & ".", "")
End Function

' ---------------------------------------------------------------------------

Private Function FormAt(ByVal where As String) As Form
    Dim p() As String, i As Long
    p = Split(where, "/")
    Select Case p(0)
        Case "page": Set FormAt = Forms("frmMain").Controls("sfPage").Form
        Case "shell": Set FormAt = Forms("frmMain")
        Case Else: Set FormAt = Forms(p(0))
    End Select
    For i = 1 To UBound(p)
        Set FormAt = FormAt.Controls(p(i)).Form
    Next
End Function

' Put the focus on control name, through the forms it is in.
Private Sub FocusOn(ByVal where As String, ByVal name As String)
    Dim p() As String, i As Long, frm As Form
    p = Split(where, "/")
    If p(0) = "page" Then
        Forms("frmMain").SetFocus
        Forms("frmMain").Controls("sfPage").SetFocus
        Set frm = Forms("frmMain").Controls("sfPage").Form
    ElseIf p(0) = "shell" Then
        Set frm = Forms("frmMain")
    Else
        Set frm = Forms(p(0))
        frm.SetFocus
    End If
    For i = 1 To UBound(p)
        frm.Controls(p(i)).SetFocus
        Set frm = frm.Controls(p(i)).Form
    Next
    frm.Controls(name).SetFocus
End Sub

Private Function Problem(ByVal act As String) As String
    Problem = "couldn't " & act & ": error " & Err.Number & ", " & Err.Description
End Function
