Option Compare Database
Option Explicit

' The Reference library page (BuildReferenceDialogs builds it;
' KitReferencesManage opens it). Lists the shared library's references; the
' search box narrows the list as you type and Show retired adds the
' superseded and cancelled ones. Add reference (anyone signed in) and Change
' (Library editors and Personnel admins; a double-click too) open
' dlgReference; Open shows the document; Library editors (Personnel admins)
' opens dlgRefEditors.
'
' While it is open it makes the missing fingerprints of linked files
' (modRefDocs), a little at each tick of the form's timer, so the page stays
' usable; the line under the list says how far it is. It waits while another
' window is open over the page, then looks again for missing ones.

Private Const TICK_MS As Long = 30              ' between two turns of work
Private Const WORK_MS As Long = 150             ' how long a turn works
Private m_editor As Boolean
Private m_term As String                        ' what the list is filtered on
Private m_tip As String                         ' the line shown while nothing is selected

Private Sub Form_Load()
    On Error GoTo Err_Handler
    m_editor = RefIsEditor()
    SetVisible Me.btnEdit, m_editor
    SetVisible Me.btnImport, m_editor
    SetVisible Me.btnEditors, PersonnelIsAdminNow()
    If m_editor Then
        Me.lblTip.Caption = "Double-click a reference to change, retire or supersede it. Open shows its document."
    Else
        Me.lblTip.Caption = "Only Library editors change or retire a reference. Open shows its document."
    End If
    m_tip = Me.lblTip.Caption
    LoadRefs
    CenterOnApp Me
    StartPrints
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.Form_Load"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Me.TimerInterval = 0
    RefDocsFillStop
End Sub

' Look for missing fingerprints and make them from the next tick on, after
' the page has drawn itself.
Private Sub StartPrints()
    On Error GoTo Err_Handler
    Me.TimerInterval = 0
    If RefDocsFillStart() > 0 Then
        Me.TimerInterval = 300
    ElseIf RefDocsFillMade() > 0 Then
        LoadRefs m_term                         ' made before the wait
    End If
    ShowPrints
    Exit Sub
Err_Handler:
    ' The list works without them.
    LogError "dlgReferences.StartPrints"
    Me.lblPrints.Caption = "Fingerprints couldn't be checked. The error log has the details."
End Sub

' Another window is about to open over the page: wait, holding no file open.
' StartPrints goes on.
Private Sub HoldPrints()
    Me.TimerInterval = 0
    RefDocsFillPause
End Sub

Private Sub Form_Timer()
    On Error GoTo Err_Handler
    Dim more As Boolean
    Me.TimerInterval = 0                        ' no tick during the work
    more = RefDocsFillStep(WORK_MS)
    If more Then
        ShowPrints
        Me.TimerInterval = TICK_MS
    Else
        If RefDocsFillMade() > 0 Then LoadRefs m_term
        ShowPrints
        ShowPicked                              ' why it has none, now that it was tried
    End If
    Exit Sub
Err_Handler:
    LogError "dlgReferences.Form_Timer"
    RefDocsFillStop
    Me.lblPrints.Caption = "Making fingerprints stopped. The error log has the details."
End Sub

' How the fingerprints stand, under the list.
Private Sub ShowPrints()
    Dim s As String
    s = Replace(RefDocsFillText(), "&", "&&")   ' a label shows && as &
    If Me.lblPrints.Caption <> s Then Me.lblPrints.Caption = s
End Sub

' The selected reference's whole fingerprint, or why it has none; with none
' selected, how the page is used.
Private Sub ShowPicked()
    If IsNull(Me.lstRefs.Value) Then Me.lblTip.Caption = m_tip: Exit Sub
    Me.lblTip.Caption = Replace(RefDocDetail(Me.lstRefs.Value), "&", "&&")
End Sub

Private Sub lstRefs_AfterUpdate()
    On Error GoTo Err_Handler
    ShowPicked
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.lstRefs_AfterUpdate"
End Sub

' F1 opens the help on this page (KitHelp).
Public Property Get HelpTopic() As String
    HelpTopic = "reflib"
End Property

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    RefF1 KeyCode
End Sub

' Fill the list with the references matching the search, keeping the
' selected one when it is still in it.
Private Sub LoadRefs(Optional ByVal term As Variant)
    Dim keep As Variant, i As Long
    If IsMissing(term) Then term = Nz(Me.txtSearch, "")
    m_term = CStr(term)
    keep = Me.lstRefs.Value
    Me.lstRefs.RowSource = RefLibrarySql(CStr(term), Nz(Me.chkRetired, False))
    ' With only the headings row left, the list is hidden and the note says so.
    SetVisible Me.lstRefs, Me.lstRefs.ListCount > 1
    SetVisible Me.lblNone, Me.lstRefs.ListCount <= 1
    Me.lstRefs.Value = Null
    If Not IsNull(keep) Then
        For i = 1 To Me.lstRefs.ListCount - 1       ' row 0 is the headings
            If CStr(Me.lstRefs.ItemData(i)) = CStr(keep) Then Me.lstRefs.Value = keep: Exit For
        Next i
    End If
    ShowPicked
End Sub

Private Sub txtSearch_Change()
    On Error GoTo Err_Handler
    LoadRefs Nz(Me.txtSearch.Text, "")
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.txtSearch_Change"
End Sub

Private Sub chkRetired_AfterUpdate()
    On Error GoTo Err_Handler
    LoadRefs
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.chkRetired_AfterUpdate"
End Sub

Private Sub btnAdd_Click()
    On Error GoTo Err_Handler
    HoldPrints
    If RunDialog(REF_FORM, "new") Then
        LoadRefs
        Me.lstRefs.Value = Nz(TempVars("RefId"), Null)
        ShowPicked
    End If
    StartPrints
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.btnAdd_Click"
    StartPrints
End Sub

Private Sub lstRefs_DblClick(Cancel As Integer)
    On Error GoTo Err_Handler
    If m_editor Then EditSelected Else OpenSelected
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.lstRefs_DblClick"
    StartPrints
End Sub

Private Sub btnEdit_Click()
    On Error GoTo Err_Handler
    EditSelected
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.btnEdit_Click"
    StartPrints
End Sub

Private Sub btnOpen_Click()
    On Error GoTo Err_Handler
    OpenSelected
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.btnOpen_Click"
    StartPrints
End Sub

Private Sub EditSelected()
    If IsNull(Me.lstRefs.Value) Then KitMsgBox "Pick a reference in the list first.", vbInformation: Exit Sub
    HoldPrints
    If RunDialog(REF_FORM, CStr(Me.lstRefs.Value)) Then LoadRefs
    StartPrints
End Sub

Private Sub OpenSelected()
    If IsNull(Me.lstRefs.Value) Then KitMsgBox "Pick a reference in the list first.", vbInformation: Exit Sub
    HoldPrints
    KitRefOpen Me.lstRefs.Value
    StartPrints
End Sub

' The whole library (retired references too) in Stephen's seven columns,
' then Document, its fingerprint, Notes, Status and Superseded by: an Excel
' workbook or CSV. While fingerprints are still being made it asks whether
' to finish them first.
Private Sub btnExport_Click()
    On Error GoTo Err_Handler
    HoldPrints
    ExportLibrary
    StartPrints
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.btnExport_Click"
    StartPrints
End Sub

Private Sub ExportLibrary()
    Dim path As String, n As Long
    n = RefDocsFillBlank()
    If n > 0 Then
        Select Case KitMsgBox(IIf(n = 1, "1 linked document has", n & " linked documents have") & " no fingerprint yet. " & _
                "Make " & IIf(n = 1, "it", "them") & " before exporting?" & vbCrLf & vbCrLf & _
                "Large files, or a drive that doesn't answer, can take some minutes. No exports now, with those left blank.", _
                vbQuestion + vbYesNoCancel, "Export the Reference library")
            Case vbCancel: Exit Sub
            Case vbYes: FinishPrints
        End Select
    End If
    path = KitSaveAs("Export the Reference library", "Reference library " & Format$(Date, "yyyy-mm-dd") & ".xlsx", _
        "Excel workbook|*.xlsx|CSV file|*.csv", "references-export")
    If Len(path) = 0 Then Exit Sub
    n = RefExport(path)
    KitToast "Exported " & n & IIf(n = 1, " reference", " references") & " to " & Mid$(path, InStrRev(path, "\") + 1), "success"
End Sub

' Make the rest of the missing fingerprints now, with the busy pop-up.
Private Sub FinishPrints()
    Dim more As Boolean
    KitBusy "Making fingerprints of linked documents..."
    Do
        more = RefDocsFillStep(1000)
    Loop While more
    KitBusyEnd
    LoadRefs m_term
End Sub

' A sheet in the export's layout (Library editors): checked first, then
' written whole after a yes, or not at all when a row has a problem.
Private Sub btnImport_Click()
    On Error GoTo Err_Handler
    HoldPrints
    ImportSheet
    StartPrints                                 ' compares an imported Document SHA-256 with its file
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.btnImport_Click"
    StartPrints
End Sub

Private Sub ImportSheet()
    On Error GoTo Err_Handler
    Dim path As String, rows As Collection, report As String, done As String, n As Long, d As String, src As String
    path = KitPickFile("Import references (the first row names the columns, as the export writes them)", _
        "Spreadsheets|*.xlsx;*.xls;*.csv", "references-import")
    If Len(path) = 0 Then Exit Sub
    KitBusy "Checking the file..."
    Set rows = RefImportCheck(RefImportRead(path))
    KitBusyEnd
    If rows.Count = 0 Then KitMsgBox "The sheet has a header row but no references under it.", vbInformation, "Import references": Exit Sub
    report = RefImportReport(rows)
    If RefImportCount(rows, "error") > 0 Then
        KitMsgBox report & vbCrLf & vbCrLf & "Nothing was imported. Fix these rows and import the file again.", vbExclamation, "Import references"
        Exit Sub
    End If
    If RefImportCount(rows, "add") + RefImportCount(rows, "update") = 0 Then
        KitMsgBox "Every row is already in the library as it is. Nothing to import." & _
            IIf(RefImportWarnings(rows) > 0, vbCrLf & vbCrLf & report, ""), vbInformation, "Import references"
        Exit Sub
    End If
    If KitMsgBox(report & vbCrLf & vbCrLf & "Import these now?", vbQuestion + vbYesNo, "Import references") <> vbYes Then Exit Sub
    done = RefImportApply(rows)
    KitToast "Imported: " & done, "success"
    LoadRefs
    Exit Sub
Err_Handler:
    ' KitBusyEnd resets Err, so keep the error and put it back.
    n = Err.Number: d = Err.Description: src = Err.Source
    KitBusyEnd
    Err.Number = n: Err.Description = d: Err.Source = src
    If Err.Number = 5 Then KitMsgBox Err.Description, vbExclamation, "Import references": Exit Sub
    HandleError "dlgReferences.ImportSheet"
End Sub

Private Sub btnEditors_Click()
    On Error GoTo Err_Handler
    HoldPrints
    RunDialog REF_EDITORS_FORM
    StartPrints
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.btnEditors_Click"
    StartPrints
End Sub

Private Sub btnClose_Click()
    On Error GoTo Err_Handler
    DoCmd.Close acForm, Me.Name, acSaveNo
    Exit Sub
Err_Handler:
    HandleError "dlgReferences.btnClose_Click"
End Sub
