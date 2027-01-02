Option Compare Database
Option Explicit

' Cite a reference in the question editor (Build_dlgCite). OpenArgs mode:
'   "mode=cite"            pick a publication from the shared Reference
'                          library, or add one that isn't in it, and give the
'                          paragraph. Writes a citation to the working copy
'                          (wq_ref), handed back in TempVars("WorkRefID").
'   "mode=cite;id=<wq id>" change a citation's paragraph.
' When the library can't be used, the picker lists the references questions
' already cite (LocalPickSql), so writing isn't held up. RunDialog sees
' DialogResult "ok".
'
' Owner: the question bank (build phase 5). Depends on: modErrors,
' modGlobals, modQuestions, modRefLibrary, modUI; the kit's modKitLocks,
' modKitUI, modMenu, modReferences, modReferencesUI, modUIKit.

Private Const MSG_TITLE As String = "Reference"

Private m_id As Long            ' the citation being changed (0 when citing anew)

Public Property Get HelpTopic() As String
    HelpTopic = "qedit.reference"
End Property

Private Sub Form_Load()
    Dim rs As DAO.Recordset, nm As Variant
    On Error GoTo Err_Handler
    m_id = OpenArgLong(Me, "id")
    If m_id <> 0 Then
        Set rs = CurrentDb.OpenRecordset("SELECT RefID, Paragraph FROM wq_ref WHERE id=" & m_id, dbOpenSnapshot)
        If Not rs.EOF Then
            Me.lblHead.Caption = Replace(RefText(rs!RefID), "&", "&&")
            Me.txtPara = rs!Paragraph
        End If
        rs.Close
        Me.Caption = "Change the paragraph"
        Me.capPara.Top = Me.capRef.Top: Me.txtPara.Top = Me.txtRef.Top
        Me.lblParaHint.Top = Me.txtRef.Top - px(4)
        Me.txtPara.SetFocus
        For Each nm In Array("capRef", "txtRef", "btnAddLib")
            SetVisible Me.Controls(nm), False
        Next
        Me.lblNote.Caption = "To cite another reference, remove this one and cite that."
    Else
        Me.Caption = "Cite a reference"
        Me.lblHead.Caption = "Cite a reference"
        ShowSource
        Me.txtRef.SetFocus
    End If
    CenterOnApp Me
    Exit Sub
Err_Handler:
    HandleError "dlgCite.Form_Load", Nz(Me.OpenArgs, "")
End Sub

' What the picker lists: the library, or the references questions already
' cite when it can't be used (the box's Tag holds its rows' SQL).
Private Sub ShowSource()
    If ReferencesReady() Then
        Me.txtRef.Tag = Replace(Me.txtRef.Tag, LocalPickSql(), RefPickSql())
        Me.lblNote.Caption = "References come from the shared Reference library, the one list every app cites. " & _
            "Not there? Add it to the library: others can cite it at once, even if you don't save the question."
    Else
        Me.txtRef.Tag = Replace(Me.txtRef.Tag, RefPickSql(), LocalPickSql())
        Me.lblNote.Caption = "The shared Reference library can't be reached or isn't set up yet, so only references " & _
            "questions already use are listed."
    End If
End Sub

Private Sub txtRef_KeyDown(KeyCode As Integer, Shift As Integer)
    KitPickKey Me.txtRef, KeyCode
End Sub

' Add a publication to the library and pick it (the one already there when
' it is the same publication).
Private Sub btnAddLib_Click()
    Dim id As Long, retired As String
    On Error GoTo Err_Handler
    id = KitRefAdd()                        ' says why, or offers to set it up, when the library can't be used
    TempVars("DialogResult") = ""           ' the add window's OK isn't this one's
    ShowSource                              ' it may have been set up just now
    If id = 0 Then Exit Sub
    retired = RetiredText(id)               ' already there, but superseded or cancelled
    Me.txtRefKey = IIf(Len(retired) > 0, Null, id)
    KitPickShow Me.txtRef
    If Len(retired) > 0 Then KitMsgBox retired, vbInformation, MSG_TITLE: Exit Sub
    Me.txtPara.SetFocus
    Exit Sub
Err_Handler:
    HandleError "dlgCite.btnAddLib_Click", id
End Sub

Private Sub btnOK_Click()
    Dim key As Long, rid As Long, para As Variant
    On Error GoTo Err_Handler
    para = NullIfEmpty(Me.txtPara)
    If Len(Nz(para, "")) > 100 Then
        KitMsgBox "The paragraph can be at most 100 characters.", vbExclamation, MSG_TITLE
        Me.txtPara.SetFocus
        Exit Sub
    End If
    If m_id <> 0 Then
        KitExecute "UPDATE wq_ref SET Paragraph=" & IIf(IsNull(para), "Null", Q(para)) & " WHERE id=" & m_id
        TempVars("WorkRefID") = m_id
    Else
        key = Nz(Me.txtRefKey, 0)
        If key = 0 Then
            KitMsgBox "Type part of a reference's title or number, then pick it from the list under the box. " & _
                "If it isn't listed, choose Add to the library.", vbInformation, MSG_TITLE
            Me.txtRef.SetFocus
            Exit Sub
        End If
        rid = LocalRefOf(key)                   ' first: it refuses rows matched to another library
        If DCount("*", "wq_ref", "RefID IN (" & RefIdsSql(key) & ")") > 0 Then
            KitMsgBox "The question already cites " & Nz(Me.txtRef, "that reference") & ". Change its paragraph there instead.", _
                vbInformation, MSG_TITLE
            Exit Sub
        End If
        TempVars("WorkRefID") = AddCitation(rid, para)
    End If
    TempVars("DialogResult") = "ok"
    DoCmd.Close acForm, Me.Name, acSaveNo
    Exit Sub
Err_Handler:
    If Err.Number = 5 Then KitMsgBox Err.Description, vbExclamation, MSG_TITLE: Exit Sub    ' the entry was retired, or has gone from the library
    HandleError "dlgCite.btnOK_Click", key
End Sub

Private Sub btnCancel_Click()
    On Error GoTo Err_Handler
    DoCmd.Close acForm, Me.Name, acSaveNo
    Exit Sub
Err_Handler:
    HandleError "dlgCite.btnCancel_Click"
End Sub

Private Function AddCitation(ByVal rid As Long, ByVal para As Variant) As Long
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM wq_ref WHERE False", dbOpenDynaset)
    rs.AddNew
    rs!RefID = rid
    rs!Paragraph = para
    rs.Update
    rs.Bookmark = rs.LastModified
    AddCitation = rs!id
    rs.Close
End Function
