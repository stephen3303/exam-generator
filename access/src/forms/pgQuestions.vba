Option Compare Database
Option Explicit

' Question bank (see Build_pgQuestions). Two tabs, whose controls the hidden
' labels grpQ and grpR list.
'
' Questions: every question, newest first, filtered by the search box, the
' status chips (All shows every version that is not retired; Retired the
' versions an approved one replaced), the column funnels and, from the
' References tab, the questions citing one reference. The picked question
' shows on the right; SMEs open it in the editor (Edit, or a double-click),
' start a new version of an approved one, or delete a draft never submitted.
'
' References: the shared Reference library's publications (modRefLibrary) with
' how many current questions cite each. A publication is added, changed and
' retired in the library itself (New reference, More, or the Reference library
' window), so it is the same in every app; nothing is edited here.
'
' Owner: the question bank (build phase 5). Depends on: modErrors, modBank,
' modGlobals, modQuestions, modRefLibrary, modSignIn, modUI; the kit's
' modGridFilter, modKitFiles, modKitKeys, modKitPurge, modKitUI, modKitUtil,
' modMenu, modReferences, modReferencesUI.

Private Const MSG_TITLE As String = "Question bank"

Private m_tab As String         ' the open tab: q or r
Private m_chip As Long          ' the status chip on (0 All ... 5 Retired)
Private m_search As String
Private m_refFilter As Long     ' only the questions citing this reference (its key, 0: all)
Private m_qid As Long           ' the question shown on the right (0: none)
Private m_rid As Long           ' the reference shown on the right: its key (modRefLibrary), 0 for none

Public Property Get HelpTopic() As String
    HelpTopic = "questions"
End Property

Private Sub Form_Load()
    On Error GoTo Err_Handler
    m_tab = "q"
    SelectTab Me, "q"
    If Not DataLinked() Then
        ShowGroup
        ShowEmpty Me, "emptyList", True, "No data file linked", "This copy was built without the data file, so there are no questions to show."
        SetVisible Me.emptyList_b, False
        SetVisible Me.sfList, False
        SetEnabled Me.btnNew, False
        SetEnabled Me.btnExport, False
        SetVisible Me.lnkLibrary, False
        ShowQuestion 0
        Exit Sub
    End If
    SetEnabled Me.btnNew, True                 ' anyone may write a question, in any topic
    ChipOn Me, "chip", 0
    RefreshRefs 0
    RefreshList Nz(TempVars("BankQuestionID"), 0)
    TempVars("BankQuestionID") = Null
    ShowGroup
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.Form_Load"
End Sub

' Ctrl+N is New question (or New reference on the References tab). Ctrl+S has
' nothing to save here.
Public Function Shortcut(ByVal action As String) As Boolean
    On Error GoTo Err_Handler
    Select Case action
        Case SHORTCUT_SAVE
            Shortcut = True
        Case SHORTCUT_NEW
            NewClicked
            Shortcut = True
    End Select
    Exit Function
Err_Handler:
    HandleError "pgQuestions.Shortcut", action
    Shortcut = True
End Function

' ---------------------------------------------------------------------------
' Tabs, chips, search (the kit's builders call these)
' ---------------------------------------------------------------------------

Public Function TabPick(ByVal key As String)
    On Error GoTo Err_Handler
    If key = m_tab Then Exit Function
    m_tab = key
    SelectTab Me, key
    ShowGroup
    ' A list hidden while the window was resized gets its columns placed now.
    GridScrollAll Me
    Exit Function
Err_Handler:
    HandleError "pgQuestions.TabPick", key
End Function

Public Function ChipPick(ByVal i As Long)
    On Error GoTo Err_Handler
    m_chip = i
    ChipOn Me, "chip", i
    ShowCounts
    ApplyChip
    Exit Function
Err_Handler:
    HandleError "pgQuestions.ChipPick", i
End Function

Public Sub SearchFor(ByVal text As String)
    On Error GoTo Err_Handler
    m_search = Trim$(text)
    RefreshList m_qid
    RefreshRefs m_rid
    Me.txtSearch.SetFocus
    Me.txtSearch.SelStart = Len(text)
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.SearchFor", text
End Sub

' A column funnel changed the questions shown (GridHeaders' onFilter).
Public Sub ListFiltered(ByVal sfName As String)
    On Error GoTo Err_Handler
    ShowCounts
    AfterFilter
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.ListFiltered", sfName
End Sub

' "Show all questions": stop showing only one reference's questions.
Public Function ClearRefFilter()
    On Error GoTo Err_Handler
    m_refFilter = 0
    RefreshList m_qid
    Exit Function
Err_Handler:
    HandleError "pgQuestions.ClearRefFilter"
End Function

' ---------------------------------------------------------------------------
' Buttons and rows
' ---------------------------------------------------------------------------

Private Sub btnNew_Click()
    On Error GoTo Err_Handler
    NewClicked
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.btnNew_Click"
End Sub

' Export: the list shown as a CSV file or workbook. The admin also gets
' the whole bank (or chosen topics) as an Excel workbook, and Import
' questions from one (modBank).
Private Sub btnExport_Click()
    Dim k As String
    On Error GoTo Err_Handler
    If IsExamAdmin() Then
        k = KitMenu(Me.btnExport, "list|Export the list shown|EDE1", "bank|Export the question bank...|E78C", _
            "-", "import|Import questions...|E8B5")
    Else
        k = "list"
    End If
    Select Case k
        Case "list"
            If m_tab = "r" Then ExportGridAs Me.sfRefs.Form, "References" Else ExportGridAs Me.sfList.Form, "Question bank"
        Case "bank"
            If RunDialog("dlgBankExport") Then KitToast Nz(TempVars("BankExportNote"), "Exported."), "success"
            TempVars("BankExportNote") = Null
        Case "import": ImportClicked
    End Select
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.btnExport_Click", k
End Sub

Private Sub btnOpen_Click()
    On Error GoTo Err_Handler
    If m_qid <> 0 Then EditQuestion m_qid, False
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.btnOpen_Click", m_qid
End Sub

Private Sub btnHistory_Click()
    On Error GoTo Err_Handler
    If m_qid <> 0 Then RunDialog "dlgHistory", "key=" & Nz(DLookup("QuestionKey", "tblQuestions", "QuestionID=" & m_qid), 0)
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.btnHistory_Click", m_qid
End Sub

Private Sub btnMore_Click()
    On Error GoTo Err_Handler
    QuestionActions False
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.btnMore_Click", m_qid
End Sub

Private Sub btnRefMore_Click()
    On Error GoTo Err_Handler
    RefActions False
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.btnRefMore_Click", m_rid
End Sub

Private Sub btnRefOpen_Click()
    On Error GoTo Err_Handler
    If m_rid > 0 Then KitRefOpen m_rid
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.btnRefOpen_Click", m_rid
End Sub

Private Sub btnShowCiting_Click()
    On Error GoTo Err_Handler
    ShowCiting m_rid, 0
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.btnShowCiting_Click", m_rid
End Sub

' The empty states' button: show every question (or reference) again.
Private Sub emptyList_b_Click()
    On Error GoTo Err_Handler
    m_chip = 0
    ChipOn Me, "chip", 0
    m_refFilter = 0
    ClearGridFilters Me.sfList
    SetSearch Me, "txtSearch", ""
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.emptyList_b_Click"
End Sub

Private Sub emptyRefs_b_Click()
    On Error GoTo Err_Handler
    SetSearch Me, "txtSearch", ""
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.emptyRefs_b_Click"
End Sub

' A row clicked: show it on the right; a double-click on a question opens
' it, on a citing question shows it in the question list.
Public Sub GridClick(ByVal grid As String, ByVal dbl As Boolean)
    Dim id As Long
    On Error GoTo Err_Handler
    Select Case grid
        Case "sfList"
            id = Nz(Me.sfList.Form.txtSel, 0)
            ShowQuestion id
            If dbl And id <> 0 Then EditQuestion id, False   ' read only unless they may change it
        Case "sfRefs"
            id = Nz(Me.sfRefs.Form.txtSel, 0)
            If id = m_rid Then Exit Sub
            ShowRef id
        Case "sfRefQs"
            id = Nz(Me.sfRefQs.Form.txtSel, 0)
            If dbl And id <> 0 Then ShowCiting m_rid, id
    End Select
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.GridClick", grid & " " & id
End Sub

Public Sub GridRightClick(ByVal grid As String)
    On Error GoTo Err_Handler
    Select Case grid
        Case "sfList": QuestionActions True
        Case "sfRefs": RefActions True
    End Select
    Exit Sub
Err_Handler:
    HandleError "pgQuestions.GridRightClick", grid
End Sub

' Import questions from a workbook: pick it, check all of it (nothing is
' written while any row has a problem; the problems are listed, with the
' whole list to copy), say what will happen, and on OK write it all as
' drafts. The list then shows the Draft chip.
Private Sub ImportClicked()
    Dim path As String, problem As String, n As Long, skipped As Long, busy As Boolean
    Dim num As Long, desc As String, src As String
    On Error GoTo Err_Handler
    path = KitPickFile("Import questions", "Excel workbook|*.xlsx", "bankexport")
    If Len(path) = 0 Then Exit Sub
    KitBusy "Checking " & Mid$(path, InStrRev(path, "\") + 1) & "...": busy = True
    problem = CheckBankFile(path)
    KitBusyEnd
    busy = False
    If Len(problem) > 0 Then
        n = LineCount(problem)
        If KitMsgBox("Nothing was imported. Fix " & IIf(n = 1, "this", "these") & " in the file, then import it again:" & vbCrLf & vbCrLf & _
                FirstLines(problem) & vbCrLf & vbCrLf & "Copy the full list?", vbYesNo + vbExclamation, "Import questions") = vbYes Then
            If KitCopyText(problem) Then KitToast "The list of problems was copied.", "success"
        End If
        Exit Sub
    End If
    If Not BankImportReady() Then
        KitMsgBox BankImportSummary(), vbInformation, "Import questions"
        ClearCheckedBank
        Exit Sub
    End If
    If KitMsgBox(BankImportSummary(), vbOKCancel + vbQuestion, "Import questions") <> vbOK Then ClearCheckedBank: Exit Sub
    KitBusy "Importing questions...": busy = True
    n = ImportCheckedBank(skipped, problem)
    KitBusyEnd
    busy = False
    If Len(problem) > 0 Then KitMsgBox problem, vbExclamation, "Import questions": Exit Sub
    m_refFilter = 0
    m_chip = 1                                  ' Draft
    ChipOn Me, "chip", m_chip
    ClearGridFilters Me.sfList
    m_tab = "q"
    SelectTab Me, "q"
    ShowGroup
    m_qid = 0
    SetSearch Me, "txtSearch", ""               ' SearchFor: both lists again, the new references too
    KitToast "Imported " & n & " " & Plural(n, "question") & " as drafts." & _
        IIf(skipped > 0, " " & skipped & " saved meanwhile " & IIf(skipped = 1, "was", "were") & " skipped.", ""), "success"
    Exit Sub
Err_Handler:
    ' KitBusyEnd resets Err, so keep the error to show it.
    num = Err.Number: desc = Err.Description: src = Err.Source
    If busy Then KitBusyEnd
    ClearCheckedBank
    Err.Number = num: Err.Description = desc: Err.Source = src
    HandleError "pgQuestions.ImportClicked", path
End Sub

' New question (Questions tab) or New reference (References tab): a
' publication added to the shared library, or the one already there.
Private Sub NewClicked()
    Dim id As Long
    If Not DataLinked() Then Exit Sub
    If m_tab = "r" Then
        If Not CanWriteQuestion(0) Then Exit Sub
        id = KitRefAdd()                        ' says so itself, and offers to set the library up
        If id <> 0 Then m_rid = id
        If ReferencesReady() Then AfterLibraryChange
    Else
        EditQuestion 0, False                   ' anyone may write one, in any topic
    End If
End Sub

' Open question qid in the editor (0: a new question), or a new version of it.
Private Sub EditQuestion(ByVal qid As Long, ByVal asNewVersion As Boolean)
    TempVars("EditQuestionID") = qid
    TempVars("EditMode") = IIf(asNewVersion, "newversion", "")
    NavTo "qedit"
End Sub

' The shown question's actions (More, or a right-click on its row).
Private Sub QuestionActions(ByVal atPointer As Boolean)
    Dim canEdit As Boolean, st As String, canNew As Boolean, canDel As Boolean, a(5) As String, k As String
    Dim problem As String, shown As Long, nm As String
    If m_qid = 0 Then Exit Sub
    st = QStatusName(Nz(DLookup("StatusID", "tblQuestions", "QuestionID=" & m_qid), 0))
    canEdit = CanWriteQuestion(m_qid)               ' its author or an SME on its topic
    canNew = canEdit And Len(NewVersionProblem(m_qid)) = 0
    canDel = canEdit And Len(DeleteProblem(m_qid)) = 0
    a(0) = "open|" & IIf(StatusEditable(st) And canEdit, "Edit", "Open") & "|E70F"
    a(1) = IIf(canNew, "", "~") & "newver|Edit as new version|E8C8"
    a(2) = "hist|History|E81C"
    a(3) = "copy|Copy question text|E8C8"
    a(4) = "-"
    a(5) = IIf(canDel, "", "~") & "del|!Delete draft|E74D"
    If atPointer Then
        k = KitMenuAt(a(0), a(1), a(2), a(3), a(4), a(5))
    Else
        k = KitMenu(Me.btnMore, a(0), a(1), a(2), a(3), a(4), a(5))
    End If
    Select Case k
        Case "open": EditQuestion m_qid, False
        Case "newver": EditQuestion m_qid, True
        Case "hist": btnHistory_Click
        Case "copy"
            If KitCopyText(Nz(DLookup("QuestionText", "tblQuestions", "QuestionID=" & m_qid), "")) Then KitToast "Question text copied.", "success"
        Case "del"
            problem = DeleteProblem(m_qid)
            If Len(problem) > 0 Then KitMsgBox problem, vbInformation, MSG_TITLE: Exit Sub
            nm = Me.lblQRef.Caption
            If Not KitConfirmTyped("Delete " & nm & "?", "It was never submitted and is on no exam. Its parts, options and " & _
                    "citations go with it. This can't be undone.", PURGE_WORD, "Delete", MSG_TITLE) Then Exit Sub
            shown = DeleteDraft(m_qid)
            m_qid = 0
            RefreshList shown
            KitToast IIf(shown <> 0, "Draft deleted. The approved version is still in use.", "Draft deleted."), "destructive"
    End Select
End Sub

' ---------------------------------------------------------------------------
' The questions tab
' ---------------------------------------------------------------------------

' Load the questions for the search and reference filter, and show openId
' (0, or not listed: the first).
Private Sub RefreshList(ByVal openId As Long)
    Dim title As String
    Me.sfList.Form.RecordSource = QuestionsSql(True)
    GridHighlight Me.sfList, m_search
    title = "Questions"
    If m_refFilter <> 0 Then title = "Questions citing " & Left$(RefTitleOf(m_refFilter), 40)
    Me.lblListHdr.Caption = title
    SetVisible Me.lnkAllQs, m_refFilter <> 0 And m_tab = "q"
    ShowCounts
    m_qid = openId
    ApplyChip
End Sub

' The chip's filter on the list, then the list's state.
Private Sub ApplyChip()
    SetGridFilter Me.sfList, ChipWhere(m_chip)
    AfterFilter
End Sub

' After the rows shown changed: the empty state, and the shown question
' kept when still listed (else the first).
Private Sub AfterFilter()
    Dim g As Form, n As Long, hasAny As Boolean
    Set g = Me.sfList.Form
    n = g.RecordsetClone.RecordCount
    hasAny = DCount("*", "tblQuestions") > 0
    If m_tab = "q" Then
        If Not hasAny Then
            ShowEmpty Me, "emptyList", n = 0, "No questions yet", "SMEs add the first one with New question."
            SetVisible Me.emptyList_b, False
        Else
            ShowEmpty Me, "emptyList", n = 0, "No questions match", "No question here fits the search, chip and column filters."
            Me.emptyList_b.Caption = "Show all"
        End If
        SetVisible Me.sfList, n > 0
    End If
    If GridSelect(Me.sfList, m_qid) Then
        ShowQuestion m_qid
    ElseIf IsNull(SelectFirstRow(Me.sfList)) Then
        ShowQuestion 0
    End If
End Sub

' The counts on the chips and the Questions tab, for the rows the search,
' reference filter and column funnels leave.
Private Sub ShowCounts()
    Dim rs As DAO.Recordset, where As String, n(5) As Long, i As Long
    If Not DataLinked() Then Exit Sub
    where = GridFilterWhere(Me.sfList)
    Set rs = CurrentDb.OpenRecordset("SELECT x.status, x.IsCurrent FROM (" & QuestionsSql(False) & ") AS x" & _
        IIf(Len(where) > 0, " WHERE " & where, ""), dbOpenSnapshot)
    Do While Not rs.EOF
        If rs!status <> QS_RETIRED Then n(0) = n(0) + 1
        Select Case rs!status
            Case QS_DRAFT: n(1) = n(1) + 1
            Case QS_REVIEW: n(2) = n(2) + 1
            Case QS_APPROVED: n(3) = n(3) + 1
            Case QS_REJECTED: n(4) = n(4) + 1
            Case QS_RETIRED: n(5) = n(5) + 1
        End Select
        rs.MoveNext
    Loop
    rs.Close
    For i = 0 To 5
        StyleChip Me.Controls("chip_" & i), i = m_chip, n(i)
    Next
    SetCount Me.tab_q, n(0)
End Sub

' The list's filter for chip i: All shows every version that isn't retired
' (the approved one, and a new version of it while that is open).
Private Function ChipWhere(ByVal i As Long) As String
    Select Case i
        Case 0: ChipWhere = "status<>" & Q(QS_RETIRED)
        Case 1: ChipWhere = "status=" & Q(QS_DRAFT)
        Case 2: ChipWhere = "status=" & Q(QS_REVIEW)
        Case 3: ChipWhere = "status=" & Q(QS_APPROVED)
        Case 4: ChipWhere = "status=" & Q(QS_REJECTED)
        Case 5: ChipWhere = "status=" & Q(QS_RETIRED)
    End Select
End Function

' The questions for the search and reference filter, newest first.
Private Function QuestionsSql(ByVal ordered As Boolean) As String
    Dim where As String, t As String
    If Len(m_search) > 0 Then
        t = Q("*" & LikeLiteral(m_search) & "*")
        where = "(q.QuestionText LIKE " & t & " OR tp.TopicName LIKE " & t & " OR ('Q' & q.QuestionKey) LIKE " & t & ")"
    End If
    If m_refFilter <> 0 Then
        where = where & IIf(Len(where) > 0, " AND ", "") & "q.QuestionID IN (SELECT QuestionID FROM tblQuestionRefs WHERE RefID IN (" & _
            RefIdsSql(m_refFilter) & "))"
    End If
    QuestionsSql = "SELECT q.QuestionID AS id, q.QuestionKey, 'Q' & q.QuestionKey & ' v' & q.VersionNo AS ref, " & _
        "Replace(Replace(Nz(q.QuestionText,''),Chr(13),' '),Chr(10),'') AS QuestionText, Left(Nz(q.QuestionText,''),255) AS qsort, " & _
        "tp.TopicName, IIf(ty.TypeName='" & QT_MC & "','MC',IIf(ty.TypeName='" & QT_TF & "','T/F','SA')) AS type_short, " & _
        "d.LevelName, s.StatusName AS status, q.IsCurrent " & _
        "FROM (((tblQuestions AS q LEFT JOIN tblTopics AS tp ON q.TopicID=tp.TopicID) " & _
        "LEFT JOIN tblQuestionTypes AS ty ON q.QuestionTypeID=ty.QuestionTypeID) " & _
        "LEFT JOIN tblDifficultyLevels AS d ON q.DifficultyID=d.DifficultyID) " & _
        "LEFT JOIN tblStatuses AS s ON q.StatusID=s.StatusID" & IIf(Len(where) > 0, " WHERE " & where, "") & _
        IIf(ordered, " ORDER BY q.QuestionKey DESC, q.VersionNo DESC", "")
End Function

' Show question qid on the right (0: the hint instead).
Private Sub ShowQuestion(ByVal qid As Long)
    Dim rs As DAO.Recordset, isOpen As Boolean, nm As Variant, st As String, s As String, last As Long
    m_qid = qid
    isOpen = (qid <> 0)
    If isOpen Then
        Set rs = CurrentDb.OpenRecordset("SELECT q.*, tp.TopicName, ty.TypeName, d.LevelName, c.Marking, r.RoleCode " & _
            "FROM ((((tblQuestions AS q LEFT JOIN tblTopics AS tp ON q.TopicID=tp.TopicID) " & _
            "LEFT JOIN tblQuestionTypes AS ty ON q.QuestionTypeID=ty.QuestionTypeID) " & _
            "LEFT JOIN tblDifficultyLevels AS d ON q.DifficultyID=d.DifficultyID) " & _
            "LEFT JOIN tblClassLevels AS c ON q.ClassLevelID=c.ClassLevelID) " & _
            "LEFT JOIN tblRoles AS r ON q.CurrentStepRoleID=r.RoleID WHERE q.QuestionID=" & qid, dbOpenSnapshot)
        If rs.EOF Then
            isOpen = False: m_qid = 0
        Else
            st = QStatusName(Nz(rs!StatusID, 0))
            Me.lblQRef.Caption = QuestionRef(rs!QuestionKey, rs!VersionNo)
            s = st
            If st = QS_REVIEW And Not IsNull(rs!RoleCode) Then s = s & ", waiting on " & IIf(rs!RoleCode = "SME", "its topic's SMEs", "the " & rs!RoleCode)
            last = Nz(DMax("AuditID", "tblAuditTrail", "ItemType='" & ITEM_QUESTION & "' AND ItemID=" & qid), 0)
            If last <> 0 Then s = s & ". " & DLookup("ActionType", "tblAuditTrail", "AuditID=" & last) & " by " & AuditWho(last)
            Me.lblQState.Caption = s & "."
            Me.txtQText = rs!QuestionText
            Me.lblQTopic.Caption = Nz(rs!TopicName, "")
            Me.lblQType.Caption = Nz(rs!TypeName, "")
            Me.lblQDiff.Caption = Nz(rs!LevelName, "")
            Me.lblQPoints.Caption = PointsText(rs!TotalPoints)
            Me.lblQMark.Caption = Nz(rs!Marking, "")
            Me.lblQParts.Caption = PartsText(qid)
            Me.lblQRefs.Caption = RefsText(qid)
            Me.btnOpen.Caption = IIf(StatusEditable(st) And CanWriteQuestion(qid), "Edit", "Open")
            SetEnabled Me.btnOpen, True                ' anyone opens it; read only unless they may change it
            SetEnabled Me.btnMore, True
        End If
        rs.Close
    End If
    For Each nm In Array("lblQRef", "lblQState", "txtQText", "capQTopic", "lblQTopic", "capQType", "lblQType", "capQDiff", "lblQDiff", _
            "capQPoints", "lblQPoints", "capQMark", "lblQMark", "capQParts", "lblQParts", "capQRefs", "lblQRefs", "btnOpen", "btnHistory", "btnMore")
        SetVisible Me.Controls(nm), isOpen And m_tab = "q"
    Next
    SetVisible Me.lblDetailEmpty, Not isOpen And m_tab = "q"
End Sub

' "A, B (2 parts)" or "None".
Private Function PartsText(ByVal qid As Long) As String
    Dim rs As DAO.Recordset, s As String, n As Long
    Set rs = CurrentDb.OpenRecordset("SELECT PartLabel FROM tblQuestionParts WHERE QuestionID=" & qid & " ORDER BY SortOrder", dbOpenSnapshot)
    Do While Not rs.EOF
        s = s & IIf(n > 0, ", ", "") & rs!PartLabel
        n = n + 1
        rs.MoveNext
    Loop
    rs.Close
    PartsText = IIf(n = 0, "None", s)
End Function

' The references the question cites, one a line.
Private Function RefsText(ByVal qid As Long) As String
    Dim rs As DAO.Recordset, s As String
    Set rs = CurrentDb.OpenRecordset("SELECT RefID, Paragraph FROM tblQuestionRefs WHERE QuestionID=" & qid, dbOpenSnapshot)
    Do While Not rs.EOF
        s = s & IIf(Len(s) > 0, vbCrLf, "") & RefText(rs!RefID) & IIf(IsNull(rs!Paragraph), "", ", para " & rs!Paragraph)
        rs.MoveNext
    Loop
    rs.Close
    RefsText = IIf(Len(s) = 0, "None yet", s)
End Function

' ---------------------------------------------------------------------------
' The references tab
' ---------------------------------------------------------------------------

' The shared library changed (AfterLibraryChange): load both lists again,
' keeping what was shown. Its caller handles errors.
Public Sub LibraryChanged()
    If Not DataLinked() Then Exit Sub
    RefreshList m_qid
    RefreshRefs m_rid
End Sub

' Load the references for the search and show openId (a key; 0, or not
' listed: the first).
Private Sub RefreshRefs(ByVal openId As Long)
    Dim g As Form, n As Long
    Set g = Me.sfRefs.Form
    g.RecordSource = BankRefsSql(m_search)
    GridHighlight Me.sfRefs, m_search
    n = g.RecordsetClone.RecordCount
    If m_tab = "r" Then
        If Len(m_search) > 0 Then
            ShowEmpty Me, "emptyRefs", n = 0, "No references match", "No reference's title or number has those words."
        Else
            ShowEmpty Me, "emptyRefs", n = 0, "No references yet", "Add one to the shared library with New reference, or cite one from the question editor."
            SetVisible Me.emptyRefs_b, False
        End If
        SetVisible Me.sfRefs, n > 0
    End If
    SetCount Me.tab_r, BankRefsCount()
    Me.lblRListHdr.Caption = IIf(ReferencesReady(), "References", "References (shared library not connected)")
    If GridSelect(Me.sfRefs, openId) Then
        ShowRef openId
    ElseIf IsNull(SelectFirstRow(Me.sfRefs)) Then
        ShowRef 0
    End If
End Sub

' Show reference rid on the right (0: the hint instead).
Private Sub ShowRef(ByVal rid As Long)
    Dim d As Object, isOpen As Boolean, nm As Variant, n As Long, c As Control
    m_rid = rid
    isOpen = (rid <> 0)
    If isOpen Then
        Set d = RefDetail(rid)
        If d Is Nothing Then
            isOpen = False: m_rid = 0
        Else
            ' A label reads & as its shortcut mark, so it is doubled.
            Me.lblRefTitle.Caption = Replace(d("title"), "&", "&&")
            Me.lblRefTitle.ControlTipText = TipText(d("title"))
            Me.lblRefNumber.Caption = IIf(Len(d("number")) > 0, Replace(d("number"), "&", "&&"), "None")
            Me.lblRefRev.Caption = IIf(Len(d("rev")) > 0, Replace(d("rev"), "&", "&&"), "None")
            Me.lblRefState.Caption = Replace(IIf(Len(d("state")) > 0, d("state"), IIf(Len(d("marking")) > 0, "Marked " & d("marking") & ".", "")), "&", "&&")
            SetEnabled Me.btnRefOpen, d("hasDoc")
        End If
    End If
    If isOpen Then
        Me.sfRefQs.Form.RecordSource = "SELECT q.QuestionID AS id, 'Q' & q.QuestionKey & ' v' & q.VersionNo AS ref, " & _
            "Replace(Replace(Nz(q.QuestionText,''),Chr(13),' '),Chr(10),'') AS QuestionText, s.StatusName AS status " & _
            "FROM tblQuestions AS q LEFT JOIN tblStatuses AS s ON q.StatusID=s.StatusID WHERE q.QuestionID IN (SELECT x.QuestionID " & _
            "FROM tblQuestionRefs AS x WHERE x.RefID IN (" & RefIdsSql(rid) & ")) AND q.StatusID<>" & QStatusID(QS_RETIRED) & _
            " ORDER BY q.QuestionKey DESC"
        Me.sfRefQs.Form.txtSel = Null
        n = Me.sfRefQs.Form.RecordsetClone.RecordCount
        Me.capRefQs.Caption = "QUESTIONS CITING IT (" & n & ")"
        SetEnabled Me.btnShowCiting, n > 0
    End If
    SetEnabled Me.btnRefMore, isOpen
    For Each nm In Array("capRefTitle", "lblRefTitle", "capRefNumber", "lblRefNumber", "capRefRev", "lblRefRev", "btnRefOpen", _
            "lblRefState", "capRefQs", "sfRefQs", "btnShowCiting")
        SetVisible Me.Controls(nm), isOpen And m_tab = "r"
    Next
    For Each c In Me.Controls
        If c.Name Like "hdrRefQs*" Then SetVisible c, isOpen And m_tab = "r"
    Next
    SetVisible Me.lblRefEmpty, Not isOpen And m_tab = "r"
End Sub

' A reference's title from its key, "?" when it has gone.
Private Function RefTitleOf(ByVal rid As Long) As String
    Dim d As Object
    Set d = RefDetail(rid)
    If d Is Nothing Then RefTitleOf = "?" Else RefTitleOf = d("title")
End Function

' The shown reference's actions (More, or a right-click on its row): open
' its document, change it in the library (Library editors and Personnel
' admins) or put it there (the admin, a row not in it yet), its questions,
' and the library's window.
Private Sub RefActions(ByVal atPointer As Boolean)
    Dim a(4) As String, k As String, d As Object, canEdit As Boolean
    If m_rid = 0 Then Exit Sub
    Set d = RefDetail(m_rid)
    If d Is Nothing Then Exit Sub
    If m_rid > 0 And ReferencesReady() Then canEdit = RefIsEditor()
    a(0) = IIf(d("hasDoc"), "", "~") & "open|Open document|E8A7"
    a(1) = IIf(canEdit, "", "~") & "edit|Change in the library...|E70F"
    If d("held") And ReferencesReady() Then a(1) = IIf(IsExamAdmin(), "", "~") & "put|Put it in the library...|E710"
    a(2) = IIf(DCount("*", "tblQuestionRefs", "RefID IN (" & RefIdsSql(m_rid) & ")") > 0, "", "~") & "citing|Show citing questions|E8A5"
    a(3) = "-"
    a(4) = "lib|Open the Reference library|E736"
    If atPointer Then k = KitMenuAt(a(0), a(1), a(2), a(3), a(4)) Else k = KitMenu(Me.btnRefMore, a(0), a(1), a(2), a(3), a(4))
    Select Case k
        Case "open": KitRefOpen m_rid
        Case "edit": If RunDialog(REF_FORM, CStr(m_rid)) Then AfterLibraryChange
        Case "put": PutInLibrary
        Case "citing": ShowCiting m_rid, 0
        Case "lib": OpenReferenceLibrary
    End Select
End Sub

' Put the shown row, one held back (modRefLibrary), in the library: the admin
' adds the publication there under its right number, or names the one it is,
' and the questions citing the row cite that from then on.
Private Sub PutInLibrary()
    Dim id As Long, d As Object, e As Object
    Set d = RefDetail(m_rid)
    If d Is Nothing Then Exit Sub
    id = KitRefAdd(d("title"))
    If id = 0 Then Exit Sub
    Set e = RefDetail(id)
    If e Is Nothing Then Exit Sub
    If RefTitleKey(e("title")) <> RefTitleKey(d("title")) Then
        If KitMsgBox("Questions citing" & vbCrLf & RefText(-m_rid) & vbCrLf & vbCrLf & "will then cite" & vbCrLf & RefLabel(id) & vbCrLf & _
            vbCrLf & "Is it the same publication?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) <> vbYes Then Exit Sub
    End If
    If d("off") And Len(RetiredText(id)) = 0 Then
        If KitMsgBox("This reference had been turned off, but the library has " & RefLabel(id) & " as active, so it could be cited " & _
            "again. A Library editor can retire it there afterwards." & vbCrLf & vbCrLf & "Go on?", _
            vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) <> vbYes Then Exit Sub
    End If
    LinkToEntry -m_rid, id
    m_rid = id
    AfterLibraryChange
End Sub

' The Questions tab showing only the questions citing reference rid, with
' qid shown (0: the first).
Private Sub ShowCiting(ByVal rid As Long, ByVal qid As Long)
    If rid = 0 Then Exit Sub
    m_refFilter = rid
    m_chip = 0
    ChipOn Me, "chip", 0
    ClearGridFilters Me.sfList
    m_tab = "q"
    SelectTab Me, "q"
    ShowGroup
    RefreshList qid
End Sub

' ---------------------------------------------------------------------------

' Show the open tab's controls and hide the other's; then each tab's own
' parts (empty states, detail, the filter link) as they stand.
Private Sub ShowGroup()
    Dim nm As Variant, onQ As Boolean
    onQ = (m_tab = "q")
    For Each nm In Split(Me.grpQ.Caption, ";")
        If Len(nm) > 0 Then SetVisible Me.Controls(nm), onQ
    Next
    For Each nm In Split(Me.grpR.Caption, ";")
        If Len(nm) > 0 Then SetVisible Me.Controls(nm), Not onQ
    Next
    Me.btnNew.Caption = IIf(onQ, "New question", "New reference")
    Me.btnNew.ControlTipText = IIf(onQ, "New question (Ctrl+N)", "Add a reference to the shared Reference library (Ctrl+N)")
    If DataLinked() Then SetEnabled Me.btnNew, IIf(onQ, True, CanWriteQuestion(0))   ' a new reference: anyone who may write
    SetVisible Me.lnkAllQs, onQ And m_refFilter <> 0
    If onQ Then
        ShowEmpty Me, "emptyRefs", False
        If DataLinked() Then AfterFilter Else ShowQuestion 0
    Else
        ShowEmpty Me, "emptyList", False
        If DataLinked() Then RefreshRefs m_rid Else ShowRef 0
    End If
End Sub
