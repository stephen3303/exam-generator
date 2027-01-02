Option Compare Database
Option Explicit

' Exam Generator (Access edition) - references, from the shared Reference
' library: the one list of publications every app cites (the kit's
' modReferences and modReferencesUI, References_be.accdb beside the
' Personnel file). Exam Generator keeps no list of its own: a reference is
' found, added, changed and retired in the library, under the library's
' rules (anyone signed in adds one; Library editors and Personnel admins
' change and retire; nobody deletes).
'
' tblSourceRefs is only the link between a question's citation and the
' library. A citation (tblQuestionRefs) names a tblSourceRefs row, and the
' row names the library's entry:
'   LibRefID   the entry's ref_id; Null for a reference from before the
'              library that isn't in it yet
'   LibStamp   the entry's created_at, which never changes. ref_id is only a
'              number, so it could name another publication in another
'              library (a data file moved to another network, a library made
'              again). The two together tell: when the stamp differs, the row
'              is matched again by its number and title. With no LibRefID,
'              a stamp marks a row held back for the admin (HoldRow).
'   RefTitle, RefNumber, Revision, IsActive
'              the entry's title, number, edition and change, and whether it
'              is active, as last read (SyncReferences), so questions,
'              statistics, logs and exports read one table and still read
'              when the library can't be reached.
' A row is made the first time an entry is cited (LocalRefFor). Two rows may
' name one entry (two old references that were the same publication); the
' citations are left as they are, and RefCanonSql counts such rows as one.
'
' Before data version 5 tblSourceRefs was Exam Generator's own list. Its
' rows move at sign-in (StartReferences, LinkOldRefs): each is matched to
' the library's entry for the same publication (RefMatch), or added to it. A
' reference that had been turned off and isn't in the library is added only
' when a Library editor or Personnel admin signs in, since only they may
' retire it there; until then it stays a row with no LibRefID. No citation
' is changed by the move.
' The library knows a publication by its number, but the old list let two
' references with different titles share one ("NSTM", chapter by chapter).
' Such a row is linked only when its title is the entry's; any other stays as
' it is, "Not in library", so no question reads as citing another document,
' until the admin puts it in the library (LinkToEntry, from the References
' tab's More). It is marked (HoldRow), so it still waits once the others that
' shared its number have been put under numbers of their own. The admin is
' told at sign-in (TellAdminUnlinked). A number that only says there is none
' ("N/A", RealNumber) counts as no number.
'
' The question bank's References tab shows the library's active entries, the
' retired ones questions still cite, and any row not in the library yet. Its
' rows are told apart by a key: the library's ref_id, or minus the RefID of
' a row that has no entry. When the library can't be used, every row shows
' by minus its RefID.
'
' Owner: the question bank. Depends on: modErrors, modGlobals, modQuestions,
' modSignIn; the kit's modKitLocks, modKitShell, modKitUI, modReferences,
' modReferencesUI.

Public Const AU_ADDED As String = "Added"               ' a reference first cited here
Public Const AU_LINKED As String = "Linked"             ' an old reference matched to the library's entry

Private Const NOT_IN_LIBRARY As String = "Not in library"
Private m_unlinkedShown As Boolean      ' TellAdminUnlinked has shown its notice in this session
' What an entry added for an old or imported reference says: Exam Generator
' never kept a classification, and the library's default is UNCLASSIFIED.
Private Const MARKING_NOTE As String = "Added by Exam Generator, which didn't record its classification. Check it."

' ---------------------------------------------------------------------------
' Start-up, and the sidebar's Reference library
' ---------------------------------------------------------------------------

' Start-up, once the person is signed in and has their roles: link the
' library, bring the rows here up to date and move old references into it.
' Asks nothing and never stops the app: with no library the References tab
' says so. Errors are logged.
Public Sub StartReferences()
    On Error GoTo Fail
    If KitReferencesStart(APP_CODE) <> REFS_READY Then Exit Sub
    SyncReferences
    Exit Sub
Fail:
    LogError "modRefLibrary.StartReferences"
End Sub

' Tell the admin at sign-in which references couldn't be linked to
' the library, because their number is another publication's too. Once a
' session, until the admin has put them in the library. A failure is logged.
Public Sub TellAdminUnlinked()
    Dim rs As DAO.Recordset, n As Long, s As String
    On Error GoTo Fail
    If m_unlinkedShown Or Not IsExamAdmin() Then Exit Sub
    If Not ReferencesReady() Then Exit Sub
    Set rs = CurrentDb.OpenRecordset("SELECT RefID FROM tblSourceRefs WHERE LibRefID Is Null AND LibStamp Is Not Null ORDER BY RefTitle", dbOpenSnapshot)
    Do While Not rs.EOF
        n = n + 1
        If n <= 5 Then s = s & vbCrLf & "- " & RefText(rs!RefID)
        rs.MoveNext
    Loop
    rs.Close
    If n = 0 Then Exit Sub
    m_unlinkedShown = True
    CloseSplash
    KitMsgBox IIf(n = 1, "1 reference isn't", n & " references aren't") & " in the shared Reference library yet, because the " & _
        "number is, or was, another publication's too:" & vbCrLf & s & IIf(n > 5, vbCrLf & "and " & n - 5 & " more", "") & vbCrLf & vbCrLf & _
        "Questions still cite them as they were. In the Question bank's References tab, pick each one marked Not in library, then " & _
        "More, Put it in the library.", vbInformation, "Reference library"
    Exit Sub
Fail:
    LogError "modRefLibrary.TellAdminUnlinked"
End Sub

' The files behind the app have changed (modSignIn.AppRestart): tell the
' admin again.
Public Sub ForgetUnlinked()
    m_unlinkedShown = False
End Sub

' The sidebar's Reference library (and the References tab's link): the
' kit's library window, which a Personnel admin is offered to set up when it
' isn't there yet. Whatever changed in it then shows on the page behind it.
Public Function OpenReferenceLibrary()
    On Error GoTo Err_Handler
    If Not DataLinked() Then
        KitMsgBox "This copy was built without the data file, so it has no Reference library.", vbInformation, "Reference library"
        Exit Function
    End If
    KitReferencesManage
    If ReferencesReady() Then AfterLibraryChange
    Exit Function
Err_Handler:
    HandleError "modRefLibrary.OpenReferenceLibrary"
End Function

' After the library changed (its window closed, a reference was added):
' bring the rows here up to date, and show it on the page that is open, when
' it shows references (its LibraryChanged).
' Errors: the engine's and the page's.
Public Sub AfterLibraryChange()
    SyncReferences
    If Not IsFormOpen(SHELL_FORM) Then Exit Sub
    Select Case ShellPageKey()
        Case "dash", "questions", "qedit": Forms(SHELL_FORM).Controls("sfPage").Form.LibraryChanged
    End Select
End Sub

' ---------------------------------------------------------------------------
' Keeping the rows and the library in step
' ---------------------------------------------------------------------------

' Bring tblSourceRefs up to date with the library: the linked rows' title,
' number, revision and state, then the rows not linked yet (LinkOldRefs).
' Does nothing when the library can't be used or nobody is signed in.
' Errors: the engine's (a single old reference that can't be moved is logged
'   and left for the next time instead).
Public Sub SyncReferences()
    If SignedInPersonID() = 0 Then Exit Sub
    If Not ReferencesReady() Then Exit Sub
    RefreshLinkedRefs
    LinkOldRefs
End Sub

' Update each linked row whose library entry reads differently now. A row
' whose entry is gone, or is another publication with the same ref_id (the
' stamp differs), is unlinked, so LinkOldRefs matches it again.
Private Sub RefreshLinkedRefs()
    Dim rs As DAO.Recordset, t As String, n As String, v As String, isOn As Boolean
    Set rs = CurrentDb.OpenRecordset("SELECT s.RefID, s.LibRefID, s.LibStamp, s.RefTitle, s.RefNumber, s.Revision, s.IsActive, " & _
        "e.ref_id, e.ref_title, e.ref_number, e.ref_revision, e.ref_edition, e.ref_status, e.created_at " & _
        "FROM tblSourceRefs AS s LEFT JOIN (" & EntrySql() & ") AS e ON s.LibRefID=e.ref_id " & _
        "WHERE s.LibRefID Is Not Null", dbOpenSnapshot)
    Do While Not rs.EOF
        If IsNull(rs!ref_id) Then
            Unlink rs!RefID, rs!LibRefID, rs!LibStamp
        ElseIf StampText(rs!LibStamp) <> StampText(rs!created_at) Then
            Unlink rs!RefID, rs!LibRefID, rs!LibStamp
        Else
            t = Nz(rs!ref_title, ""): n = Nz(rs!ref_number, "")
            v = RevisionText(Nz(rs!ref_edition, ""), Nz(rs!ref_revision, ""))
            isOn = (Nz(rs!ref_status, REF_ACTIVE) = REF_ACTIVE)
            If StrComp(t, Nz(rs!RefTitle, ""), vbBinaryCompare) <> 0 Or StrComp(n, Nz(rs!RefNumber, ""), vbBinaryCompare) <> 0 Or _
               StrComp(v, Nz(rs!Revision, ""), vbBinaryCompare) <> 0 Or isOn <> CBool(Nz(rs!IsActive, False)) Then
                KitExecute "UPDATE tblSourceRefs SET " & RowSetSql(t, n, v, isOn) & " WHERE RefID=" & rs!RefID
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
End Sub

' Unlink row refId from entry libId, looking again first: another copy of the
' app may have added the entry a moment ago, and this one not seen it yet.
Private Sub Unlink(ByVal refId As Long, ByVal libId As Long, ByVal stamp As Variant)
    DBEngine.Idle dbRefreshCache
    If DCount("*", REF_TABLE, "ref_id=" & libId) > 0 Then
        If StampText(DLookup("created_at", REF_TABLE, "ref_id=" & libId)) = StampText(stamp) Then Exit Sub
    End If
    KitExecute "UPDATE tblSourceRefs SET LibRefID=Null, LibStamp=Null WHERE RefID=" & refId & " AND LibRefID=" & libId
End Sub

' Match every row not linked yet to the library's entry for the same
' publication, adding the ones it doesn't have, the references in use first.
' CanLink says which are left for now. One that fails is logged and tried
' again next time.
Private Sub LinkOldRefs()
    Dim rs As DAO.Recordset, editor As Boolean, matches As Object, ok As Boolean
    Set rs = CurrentDb.OpenRecordset("SELECT RefID FROM tblSourceRefs WHERE LibRefID Is Null ORDER BY IsActive, RefID", _
        dbOpenSnapshot)                         ' True is -1, so it sorts first
    If rs.EOF Then rs.Close: Exit Sub
    editor = RefIsEditor()
    ' First mark the ones to hold back, while every row still reads as it was
    ' typed: linking a row gives it the library's title and number. When that
    ' can't be told for one of them, none is linked until the next time.
    Set matches = CreateObject("Scripting.Dictionary")
    ok = True
    Do While Not rs.EOF
        If Not MatchOldRef(rs!RefID, matches) Then ok = False
        rs.MoveNext
    Loop
    rs.MoveFirst
    Do While Not rs.EOF
        If Not HoldShared(rs!RefID, matches) Then ok = False
        rs.MoveNext
    Loop
    If Not ok Then rs.Close: Exit Sub
    rs.MoveFirst
    Do While Not rs.EOF
        LinkOldRef rs!RefID, editor
        rs.MoveNext
    Loop
    rs.Close
End Sub

' Note in matches (RefID -> ref_id) the library's entry row refId matches.
' Returns False, having logged it, when that couldn't be read.
Private Function MatchOldRef(ByVal refId As Long, ByVal matches As Object) As Boolean
    Dim r As Object
    On Error GoTo Fail
    Set r = OldRow(refId)
    If Not r Is Nothing Then matches.Add CStr(refId), RefMatch(r("number"), r("title"), r("rev"))
    MatchOldRef = True
    Exit Function
Fail:
    LogError "modRefLibrary.MatchOldRef", "reference " & refId
End Function

' Hold row refId back when another row with a different title matches the
' same entry (SharesEntry). Returns False, having logged it, when it failed.
Private Function HoldShared(ByVal refId As Long, ByVal matches As Object) As Boolean
    Dim r As Object
    On Error GoTo Fail
    HoldShared = True
    If Not matches.Exists(CStr(refId)) Then Exit Function
    If matches(CStr(refId)) = 0 Then Exit Function
    Set r = OldRow(refId)
    If r Is Nothing Then Exit Function
    If r("held") Then Exit Function
    If SharesEntry(refId, r, matches(CStr(refId)), matches) Then HoldRow refId
    Exit Function
Fail:
    HoldShared = False
    LogError "modRefLibrary.HoldShared", "reference " & refId
End Function

Private Sub LinkOldRef(ByVal refId As Long, ByVal editor As Boolean)
    Dim libId As Long, ws As DAO.Workspace, inTrans As Boolean, r As Object, hold As Boolean
    On Error GoTo Fail
    If Not CanLink(refId, editor, libId, r, hold) Then
        If hold Then HoldRow refId
        Exit Sub
    End If
    ' The entry and the link to it go in together: a retired reference is
    ' never left active in the library by a move that stopped half way.
    Set ws = DBEngine.Workspaces(0)
    DBEngine.Idle dbRefreshCache
    ws.BeginTrans: inTrans = True
    ' Copies of the app signing in together take turns on this row, and the
    ' one that waited looks again, so a reference isn't added twice.
    KitExecute "UPDATE tblSettings SET SettingValue=SettingValue WHERE SettingKey='SchemaVersion'"
    If Not CanLink(refId, editor, libId, r, hold) Then
        ws.Rollback: inTrans = False
        If hold Then HoldRow refId
        Exit Sub
    End If
    If libId = 0 Then
        libId = AddToLibrary(r("title"), r("number"), r("rev"))
        If Not r("isOn") Then RetireInLibrary libId
    End If
    WriteLink refId, libId
    ws.CommitTrans: inTrans = False
    Exit Sub
Fail:
    If inTrans Then RollbackKeepingError ws
    LogError "modRefLibrary.LinkOldRef", "reference " & refId
End Sub

' Row refId as a Scripting.Dictionary: title, number, rev, isOn and held
' (marked by HoldRow). Nothing when it is linked, or gone.
Private Function OldRow(ByVal refId As Long) As Object
    Dim rs As DAO.Recordset, r As Object
    Set rs = CurrentDb.OpenRecordset("SELECT RefTitle, RefNumber, Revision, IsActive, LibStamp FROM tblSourceRefs WHERE RefID=" & refId & _
        " AND LibRefID Is Null", dbOpenSnapshot)
    If rs.EOF Then rs.Close: Exit Function
    Set r = CreateObject("Scripting.Dictionary")
    r("title") = Nz(rs!RefTitle, ""): r("number") = Nz(rs!RefNumber, ""): r("rev") = Nz(rs!Revision, "")
    r("isOn") = CBool(Nz(rs!IsActive, False))
    r("held") = Not IsNull(rs!LibStamp)
    rs.Close
    Set OldRow = r
End Function

' Whether row refId may be linked now: it isn't yet, and it isn't one of the
' two kinds left as they are (see the top of the module): turned off and not
' in the library while this person can't retire it there, or sharing its
' entry with a reference that has another title.
'   libId   returns the library's entry for it, 0 when it has to be added
'   r       returns the row (OldRow), Nothing when it is linked already
'   hold    returns True when it shares its entry and isn't marked yet
Private Function CanLink(ByVal refId As Long, ByVal editor As Boolean, ByRef libId As Long, ByRef r As Object, _
        ByRef hold As Boolean) As Boolean
    hold = False
    Set r = OldRow(refId)
    If r Is Nothing Then Exit Function
    libId = RefMatch(r("number"), r("title"), r("rev"))
    If libId = 0 Then CanLink = r("isOn") Or editor: Exit Function
    ' One held back stays so until its title is the entry's: the rows it
    ' shared the entry with may have other numbers by now.
    If r("held") Then
        CanLink = (RefTitleKey(Nz(DLookup("ref_title", REF_TABLE, "ref_id=" & libId), "")) = RefTitleKey(r("title")))
        Exit Function
    End If
    hold = SharesEntry(refId, r, libId, Nothing)
    CanLink = Not hold
End Function

' Mark row refId as held back for the admin.
Private Sub HoldRow(ByVal refId As Long)
    KitExecute "UPDATE tblSourceRefs SET LibStamp=Now() WHERE RefID=" & refId & " AND LibRefID Is Null AND LibStamp Is Null"
End Sub

' True when row refId matches entry libId by its number but its title isn't
' the entry's, and another row here with a different title is linked to that
' entry, matches it too, or has the same number: which of them the entry is
' can't be told.
'   r         the row (OldRow)
'   matches   the entries the rows not linked yet match (MatchOldRef), or
'             Nothing once those have been held
Private Function SharesEntry(ByVal refId As Long, ByVal r As Object, ByVal libId As Long, ByVal matches As Object) As Boolean
    Dim rs As DAO.Recordset, tk As String
    tk = RefTitleKey(r("title"))
    If Len(RealNumber(r("number"))) = 0 Then Exit Function          ' matched by its title
    If RefTitleKey(Nz(DLookup("ref_title", REF_TABLE, "ref_id=" & libId), "")) = tk Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT RefID, RefTitle, RefNumber, Revision, LibRefID FROM tblSourceRefs WHERE RefID<>" & refId, _
        dbOpenSnapshot)
    Do While Not rs.EOF And Not SharesEntry
        If RefTitleKey(Nz(rs!RefTitle, "")) <> tk Then
            If Nz(rs!LibRefID, 0) = libId Then
                SharesEntry = True
            ElseIf SameNumber(r("number"), r("rev"), Nz(rs!RefNumber, ""), Nz(rs!Revision, "")) Then
                SharesEntry = True
            ElseIf Not matches Is Nothing Then
                If matches.Exists(CStr(rs!RefID)) Then SharesEntry = (matches(CStr(rs!RefID)) = libId)
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

' Link row refId to entry libId, with a Linked audit row that keeps how it
' read before. Runs in the caller's transaction.
Private Sub WriteLink(ByVal refId As Long, ByVal libId As Long)
    Dim was As String
    was = RefText(refId)
    KitExecute "UPDATE tblSourceRefs SET LibRefID=" & libId & ", " & EntrySetSql(libId) & " WHERE RefID=" & refId & " AND LibRefID Is Null"
    AddAudit ITEM_REFERENCE, refId, Null, AU_LINKED, , "Was: " & was & "; in the shared Reference library: " & RefText(refId)
End Sub

' The admin says which of the library's entries a row not linked yet is (the
' References tab's Put it in the library). Every question citing the row then
' cites that entry.
' Errors: ERR_NOT_ALLOWED unless the signed-in person is an active admin now;
'   5 when the library has no such entry; others pass up through RaiseAgain.
Public Sub LinkToEntry(ByVal refId As Long, ByVal libId As Long)
    Dim ws As DAO.Workspace, inTrans As Boolean
    RequireExamAdmin
    On Error GoTo Fail
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans: inTrans = True
    If DCount("*", "tblSourceRefs", "RefID=" & refId & " AND LibRefID Is Null") > 0 Then WriteLink refId, libId
    ws.CommitTrans: inTrans = False
    Exit Sub
Fail:
    If inTrans Then RollbackKeepingError ws
    RaiseAgain "modRefLibrary.LinkToEntry", "reference " & refId
End Sub

' ---------------------------------------------------------------------------
' Finding and adding
' ---------------------------------------------------------------------------

' The library's entry for the same publication, or 0: the kit's own rule
' (RefFindSame: the same number however it is typed, or the same title when
' neither has a number), then what a reference typed here could also say:
'   - the number with its edition letter joined ("OPNAVINST 3120.32D"), where
'     the library keeps number and edition apart, or the other way round;
'   - no number, with the publication's number typed as its title, or the
'     title of an entry that has a number.
' An active entry comes before a retired one.
'   number, title, rev   the reference as Exam Generator has it
' Errors: the engine's.
Public Function RefMatch(ByVal number As String, ByVal title As String, Optional ByVal rev As String = "") As Long
    Dim rs As DAO.Recordset, nk As String, joined As String, tk As String, k As String, kEd As String
    number = RealNumber(number)
    RefMatch = RefFindSame(number, title)
    If RefMatch <> 0 Then Exit Function
    nk = RefKey(number): tk = RefTitleKey(title)
    If Len(nk) > 0 And Len(LetterEdition(rev)) > 0 Then joined = nk & LetterEdition(rev)
    Set rs = CurrentDb.OpenRecordset("SELECT e.* FROM (" & EntrySql() & ") AS e ORDER BY IIf(e.ref_status='" & REF_ACTIVE & _
        "',0,1), e.ref_id", dbOpenSnapshot)
    Do While Not rs.EOF And RefMatch = 0
        k = RefKey(Nz(rs!ref_number, ""))
        kEd = ""
        If Len(k) > 0 And Len(LetterEdition(Nz(rs!ref_edition, ""))) > 0 Then kEd = k & LetterEdition(rs!ref_edition)
        If Len(nk) > 0 Then
            If Len(kEd) > 0 And kEd = nk Then RefMatch = rs!ref_id
            If Len(joined) > 0 And k = joined Then RefMatch = rs!ref_id
        ElseIf Len(k) > 0 Then
            If RefTitleKey(Nz(rs!ref_title, "")) = tk Or RefKey(title) = k Or (Len(kEd) > 0 And RefKey(title) = kEd) Then RefMatch = rs!ref_id
        End If
        rs.MoveNext
    Loop
    rs.Close
End Function

' True when two references have one number, however each is typed, with its
' edition letter joined to it ("OPNAVINST 3120.32D") or apart (D as the
' revision). False when either has none.
Public Function SameNumber(ByVal numberA As String, ByVal revA As String, ByVal numberB As String, ByVal revB As String) As Boolean
    Dim a As String, b As String, aEd As String, bEd As String
    a = RefKey(RealNumber(numberA)): b = RefKey(RealNumber(numberB))
    If Len(a) = 0 Or Len(b) = 0 Then Exit Function
    aEd = a & LetterEdition(revA): bEd = b & LetterEdition(revB)
    SameNumber = (a = b Or a = bEd Or aEd = b)
End Function

' A reference's number, "" when what was typed only says it has none.
Public Function RealNumber(ByVal number As String) As String
    Select Case RefKey(number)
        Case "", "N/A", "NA", "NONE", "NIL", "TBD", "TBA", "UNKNOWN", "UNK", "?", "/"
        Case Else: RealNumber = Trim$(number)
    End Select
End Function

' Edition letters, which a publication's number carries joined to it (the
' kit's RefNumberOf): D, or AB. Not a number: "SSP-1" edition 1 isn't SSP-11.
' "" when revision rev has none; "D, CH-1" has D.
Private Function LetterEdition(ByVal rev As String) As String
    Dim ed As String, chg As String
    SplitRevision rev, ed, chg
    If ed Like "[A-Za-z]" Or ed Like "[A-Za-z][A-Za-z]" Then LetterEdition = UCase$(ed)
End Function

' The RefID a citation of library entry libId uses: its row, made now the
' first time it is cited here, with an Added audit row.
' Errors: ERR_NOT_ALLOWED, with the reason for the user, unless the signed-in
'   person may write questions now, and when another copy has matched the
'   rows to another library (RowFor); 5, with the reason too, when the
'   library has no such entry or it is retired there; others pass up through
'   RaiseAgain after the rollback.
Public Function LocalRefFor(ByVal libId As Long) As Long
    Dim ws As DAO.Workspace, inTrans As Boolean, id As Long, setSql As String
    RequireQuestionWriter 0
    On Error GoTo Fail
    If Nz(DLookup("ref_status", REF_TABLE, "ref_id=" & libId), REF_ACTIVE) <> REF_ACTIVE Then Err.Raise 5, "modRefLibrary", RetiredText(libId)
    LocalRefFor = RowFor(libId)
    If LocalRefFor <> 0 Then Exit Function
    setSql = EntrySetSql(libId)
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans: inTrans = True
    id = InsertRow("INSERT INTO tblSourceRefs (RefTitle, LibRefID, IsActive) VALUES ('-', " & libId & ", True)")
    KitExecute "UPDATE tblSourceRefs SET " & setSql & " WHERE RefID=" & id
    AddAudit ITEM_REFERENCE, id, Null, AU_ADDED, , RefText(id) & ", from the shared Reference library"
    ws.CommitTrans: inTrans = False
    LocalRefFor = id
    Exit Function
Fail:
    If inTrans Then RollbackKeepingError ws
    RaiseAgain "modRefLibrary.LocalRefFor", "library entry " & libId
End Function

' The lowest RefID linked to library entry libId, 0 when there is none. Read
' through CurrentDb so that, inside an import's transaction, it sees a row
' the import has just made (DMin wouldn't).
' Another copy on this data file can be linked to another library (Data
' files) and have matched the rows to that one since this copy started. The
' number libId then names another publication on them, which the stamp tells:
' citing it would record the wrong one.
' Errors: ERR_NOT_ALLOWED, with the reason for the user, in that case.
Public Function RowFor(ByVal libId As Long) As Long
    Dim rs As DAO.Recordset, other As Boolean
    Set rs = CurrentDb.OpenRecordset("SELECT s.RefID, s.LibStamp, r.created_at FROM tblSourceRefs AS s INNER JOIN " & REF_TABLE & _
        " AS r ON s.LibRefID=r.ref_id WHERE s.LibRefID=" & libId & " ORDER BY s.RefID", dbOpenSnapshot)
    Do While Not rs.EOF And RowFor = 0
        If StampText(rs!LibStamp) = StampText(rs!created_at) Then RowFor = rs!RefID Else other = True
        rs.MoveNext
    Loop
    rs.Close
    If RowFor = 0 And other Then Err.Raise ERR_NOT_ALLOWED, "modRefLibrary", "The references in the shared data file have been " & _
        "matched to another Reference library since this copy of " & APP_NAME & " started. Close " & APP_NAME & " and open it again. " & _
        "If this comes back, ask a Personnel admin to make every copy use the same library (My settings, Data files)."
End Function

' The library entry row refId is linked to, 0 when it isn't linked, or is
' to an entry of another library (RowFor). Errors: the engine's.
Public Function EntryOf(ByVal refId As Long) As Long
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT s.LibRefID, s.LibStamp, r.created_at FROM tblSourceRefs AS s INNER JOIN " & REF_TABLE & _
        " AS r ON s.LibRefID=r.ref_id WHERE s.RefID=" & refId, dbOpenSnapshot)
    If Not rs.EOF Then
        If StampText(rs!LibStamp) = StampText(rs!created_at) Then EntryOf = rs!LibRefID
    End If
    rs.Close
End Function

' Why library entry libId can't be cited, for the user; "" when it can.
Public Function RetiredText(ByVal libId As Long) As String
    Dim st As String, newer As Long
    st = Nz(DLookup("ref_status", REF_TABLE, "ref_id=" & libId), REF_ACTIVE)
    If st = REF_ACTIVE Then Exit Function
    If st = REF_SUPERSEDED Then newer = Nz(DLookup("superseded_by", REF_TABLE, "ref_id=" & libId), 0)
    RetiredText = RefLabel(libId) & " is " & st & IIf(newer <> 0, " by " & RefLabel(newer), "") & " in the Reference library, so it can't be cited."
End Function

' The RefID for a publication given by its fields (a question file's, the
' demo seed's): the library's entry for it, added when the library hasn't
' got it, then LocalRefFor.
' Errors: ERR_NOT_ALLOWED as LocalRefFor; 5, with the reason for the user,
'   when the library can't be used or refuses the fields.
Public Function AddReference(ByVal title As Variant, ByVal number As Variant, ByVal rev As Variant) As Long
    Dim libId As Long
    RequireQuestionWriter 0
    If Not ReferencesReady() Then Err.Raise 5, "modRefLibrary.AddReference", _
        "The shared Reference library can't be reached, so a reference can't be added to it."
    libId = RefMatch(Nz(number, ""), Nz(title, ""), Nz(rev, ""))
    If libId = 0 Then libId = AddToLibrary(Nz(title, ""), Nz(number, ""), Nz(rev, ""))
    AddReference = LocalRefFor(libId)
End Function

' Add a publication to the library (the kit's RefAdd) from Exam Generator's
' fields. Its marking is the library's default, so the notes ask for a
' check. A revision too long for the library's fields goes into the notes
' whole. Returns the entry's ref_id.
Private Function AddToLibrary(ByVal title As String, ByVal number As String, ByVal rev As String) As Long
    Dim ed As String, chg As String, notes As String
    SplitRevision rev, ed, chg
    notes = MARKING_NOTE
    If Len(ed) > 30 Or Len(chg) > 30 Then notes = notes & vbCrLf & "Revision: " & rev
    AddToLibrary = RefAdd(RealNumber(number), title, Left$(chg, 30), Null, "", "", notes, APP_CODE, , "", Left$(ed, 30))
End Function

' Mark entry libId cancelled, keeping everything else it has. Library
' editors and Personnel admins only (RefUpdate checks). The publisher and
' edition are read here and passed on: left out, RefUpdate looks them up with
' DLookup, which doesn't see an entry this transaction has just added, and
' would blank them.
Private Sub RetireInLibrary(ByVal libId As Long)
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT r.*, d.ref_publisher, d.ref_edition FROM " & RefFromSql() & " WHERE r.ref_id=" & libId, _
        dbOpenSnapshot)
    RefUpdate libId, Nz(rs!ref_number, ""), Nz(rs!ref_title, ""), Nz(rs!ref_revision, ""), rs!pub_date.Value, Nz(rs!doc_link, ""), _
        Nz(rs!ref_marking, ""), Nz(rs!ref_notes, ""), REF_CANCELLED, 0, rs!row_version, APP_CODE, _
        Nz(rs!ref_publisher, ""), Nz(rs!ref_edition, "")
    rs.Close
End Sub

' ---------------------------------------------------------------------------
' Text
' ---------------------------------------------------------------------------

' The library's edition and change as one revision: "D", "CH-1", "D, CH-1".
Public Function RevisionText(ByVal edition As String, ByVal change As String) As String
    RevisionText = Trim$(edition) & IIf(Len(Trim$(edition)) > 0 And Len(Trim$(change)) > 0, ", ", "") & Trim$(change)
End Function

' The other way: a revision as typed here into the library's edition and
' change. "D, CH-1" is both; "CH-1" or "Change 1" is a change; anything else
' is an edition, a bare number as "Rev 3" (the kit prints "NSTM 555 Rev 3").
Public Sub SplitRevision(ByVal rev As String, ByRef edition As String, ByRef change As String)
    Dim i As Long
    rev = Trim$(rev)
    edition = "": change = ""
    i = InStr(rev, ",")
    If i > 0 Then
        edition = Trim$(Left$(rev, i - 1)): change = Trim$(Mid$(rev, i + 1))
    ElseIf rev Like "CH*#*" Then
        change = rev
    Else
        edition = rev
    End If
    If Len(edition) > 0 And Not edition Like "*[!0-9]*" Then edition = "Rev " & edition
End Sub

' A revision as it reads once it is in the library: "3" and "Rev 3" are the same.
Public Function RevisionAsKept(ByVal rev As String) As String
    Dim ed As String, chg As String
    SplitRevision rev, ed, chg
    RevisionAsKept = RevisionText(ed, chg)
End Function

' A reference as one line: "NSTM 555 (S9086-S3-STM-010) rev B".
'   refId   the tblSourceRefs row's RefID
' Returns "" when there is no such row. Errors: the engine's.
Public Function RefText(ByVal refId As Long) As String
    Dim rs As DAO.Recordset, v As String
    Set rs = CurrentDb.OpenRecordset("SELECT RefTitle, RefNumber, Revision FROM tblSourceRefs WHERE RefID=" & refId, dbOpenSnapshot)
    If Not rs.EOF Then
        v = Nz(rs!Revision, "")
        If Len(v) > 0 Then v = IIf(v Like "Rev*" Or v Like "CH*#*", " ", " rev ") & v
        RefText = rs!RefTitle & IIf(Len(Nz(rs!RefNumber, "")) = 0, "", " (" & rs!RefNumber & ")") & v
    End If
    rs.Close
End Function

' created_at as compared: to the second, "" for none.
Private Function StampText(ByVal d As Variant) As String
    If Not IsNull(d) Then StampText = Format$(d, "yyyymmddhhnnss")
End Function

' ---------------------------------------------------------------------------
' SQL
' ---------------------------------------------------------------------------

' The library's entries with their edition, one row each. A query over both
' of the library's tables, for a FROM clause.
Private Function EntrySql() As String
    EntrySql = "SELECT r.ref_id, r.ref_number, r.ref_title, r.ref_revision, d.ref_edition, r.ref_status, r.superseded_by, " & _
        "r.doc_link, r.ref_marking, r.created_at FROM " & RefFromSql()
End Function

' "RefTitle=..., RefNumber=..., Revision=..., IsActive=..." for an UPDATE.
Private Function RowSetSql(ByVal title As String, ByVal number As String, ByVal rev As String, ByVal isOn As Boolean) As String
    RowSetSql = "RefTitle=" & Q(title) & ", RefNumber=" & IIf(Len(number) > 0, Q(number), "Null") & _
        ", Revision=" & IIf(Len(rev) > 0, Q(rev), "Null") & ", IsActive=" & IIf(isOn, "True", "False")
End Function

' The same from library entry libId as it is now, with its stamp.
' Errors: 5 when the library has no such entry.
Private Function EntrySetSql(ByVal libId As Long) As String
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT e.* FROM (" & EntrySql() & ") AS e WHERE e.ref_id=" & libId, dbOpenSnapshot)
    If rs.EOF Then rs.Close: Err.Raise 5, "modRefLibrary", "That reference is no longer in the shared Reference library. Pick it again."
    EntrySetSql = RowSetSql(Nz(rs!ref_title, ""), Nz(rs!ref_number, ""), RevisionText(Nz(rs!ref_edition, ""), Nz(rs!ref_revision, "")), _
        Nz(rs!ref_status, REF_ACTIVE) = REF_ACTIVE) & ", LibStamp=" & _
        IIf(IsNull(rs!created_at), "Null", Format$(Nz(rs!created_at, 0), "\#yyyy\-mm\-dd hh\:nn\:ss\#"))
    rs.Close
End Function

' The RefIDs behind a References tab key (see the top of the module), as a
' subquery or a number for IN (...). Errors: none.
Public Function RefIdsSql(ByVal key As Long) As String
    If key > 0 Then RefIdsSql = "SELECT RefID FROM tblSourceRefs WHERE LibRefID=" & key Else RefIdsSql = CStr(-key)
End Function

' Every RefID with the RefID that stands for its library entry: RefID, rid
' (the lowest RefID linked to the same entry; itself when not linked), so
' two rows for one publication count as one. Errors: none.
Public Function RefCanonSql() As String
    RefCanonSql = "SELECT s1.RefID, IIf(m.low Is Null, s1.RefID, m.low) AS rid FROM tblSourceRefs AS s1 LEFT JOIN " & _
        "(SELECT s2.LibRefID, Min(s2.RefID) AS low FROM tblSourceRefs AS s2 WHERE s2.LibRefID Is Not Null GROUP BY s2.LibRefID) AS m " & _
        "ON s1.LibRefID=m.LibRefID"
End Function

' How many questions that aren't retired cite each value of column k of
' tblSourceRefs (RefID or LibRefID), each question once: k, n.
Private Function CitedSql(ByVal k As String) As String
    CitedSql = "SELECT z.k, Count(*) AS n FROM (SELECT DISTINCT s0." & k & " AS k, q.QuestionID FROM (tblSourceRefs AS s0 " & _
        "INNER JOIN tblQuestionRefs AS x ON s0.RefID=x.RefID) INNER JOIN tblQuestions AS q ON x.QuestionID=q.QuestionID " & _
        "WHERE s0." & k & " Is Not Null AND q.StatusID<>" & QStatusID(QS_RETIRED) & ") AS z GROUP BY z.k"
End Function

' The References tab's rows (see the top of the module): id (the key),
' RefTitle, RefNumber, Revision, cited (questions not retired citing it) and
' state ("Active", "Superseded", "Cancelled", "Not in library"; or "Active"
' and "Off" as last read when the library can't be used).
'   search    only the rows whose title or number has these words ("" all)
'   ordered   by title, then number
' Errors: the engine's (whether the library can be reached is checked).
Public Function BankRefsSql(ByVal search As String, Optional ByVal ordered As Boolean = True) As String
    Dim t As String, wLib As String, wOwn As String, own As String, ready As Boolean
    ready = ReferencesReady()
    If Len(search) > 0 Then
        t = Q("*" & LikeLiteral(search) & "*")
        wLib = " AND (e.ref_title LIKE " & t & " OR e.ref_number LIKE " & t & ")"
        wOwn = " AND (s.RefTitle LIKE " & t & " OR s.RefNumber LIKE " & t & ")"
    End If
    own = "SELECT -s.RefID AS id, s.RefTitle, s.RefNumber, s.Revision, IIf(c.n Is Null,0,c.n) AS cited, " & _
        IIf(ready, Q(NOT_IN_LIBRARY), "IIf(s.IsActive,'Active','Off')") & " AS state FROM tblSourceRefs AS s LEFT JOIN (" & _
        CitedSql("RefID") & ") AS c ON s.RefID=c.k WHERE " & IIf(ready, "s.LibRefID Is Null", "True") & wOwn
    If ready Then
        BankRefsSql = "SELECT e.ref_id AS id, e.ref_title AS RefTitle, e.ref_number AS RefNumber, " & _
            "e.ref_edition & IIf(Len(e.ref_edition & '')=0 Or Len(e.ref_revision & '')=0,'',', ') & e.ref_revision AS Revision, " & _
            "IIf(c.n Is Null,0,c.n) AS cited, StrConv(e.ref_status,3) AS state FROM (" & EntrySql() & ") AS e LEFT JOIN (" & _
            CitedSql("LibRefID") & ") AS c ON e.ref_id=c.k WHERE (e.ref_status='" & REF_ACTIVE & "' OR e.ref_id IN " & _
            "(SELECT s3.LibRefID FROM tblSourceRefs AS s3 INNER JOIN tblQuestionRefs AS x3 ON s3.RefID=x3.RefID " & _
            "WHERE s3.LibRefID Is Not Null))" & wLib & " UNION ALL " & own
    Else
        BankRefsSql = own
    End If
    If ordered Then BankRefsSql = "SELECT y.* FROM (" & BankRefsSql & ") AS y ORDER BY y.RefTitle, y.RefNumber"
End Function

' How many rows BankRefsSql has without a search. Errors: the engine's.
Public Function BankRefsCount() As Long
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT Count(*) FROM (" & BankRefsSql("", False) & ") AS w", dbOpenSnapshot)
    BankRefsCount = Nz(rs.Fields(0).Value, 0)
    rs.Close
End Function

' What the References tab shows about the row with this key, as a
' Scripting.Dictionary: title, number, rev, state (a sentence, "" when it is
' active), marking, hasDoc (the library has a document linked), held (a row
' waiting for the admin to put it in the library) and off (a row turned off
' before the library). Nothing when there is no such row. Errors: the engine's.
Public Function RefDetail(ByVal key As Long) As Object
    Dim rs As DAO.Recordset, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("marking") = "": d("hasDoc") = False: d("state") = "": d("held") = False: d("off") = False
    ' An entry's key while the library can't be reached: the row last read.
    If key > 0 And Not ReferencesReady() Then key = -Nz(DMin("RefID", "tblSourceRefs", "LibRefID=" & key), 0)
    If key > 0 Then
        Set rs = CurrentDb.OpenRecordset("SELECT e.* FROM (" & EntrySql() & ") AS e WHERE e.ref_id=" & key, dbOpenSnapshot)
        If rs.EOF Then rs.Close: Exit Function
        d("title") = Nz(rs!ref_title, ""): d("number") = Nz(rs!ref_number, "")
        d("rev") = RevisionText(Nz(rs!ref_edition, ""), Nz(rs!ref_revision, ""))
        d("marking") = Nz(rs!ref_marking, "")
        d("hasDoc") = (Len(Nz(rs!doc_link, "")) > 0)
        If Nz(rs!ref_status, REF_ACTIVE) = REF_SUPERSEDED Then
            d("state") = "Superseded" & IIf(IsNull(rs!superseded_by), "", " by " & RefCiteText(Nz(rs!superseded_by, 0))) & "."
        ElseIf Nz(rs!ref_status, REF_ACTIVE) <> REF_ACTIVE Then
            d("state") = "Cancelled: it can't be cited again."
        End If
    Else
        Set rs = CurrentDb.OpenRecordset("SELECT * FROM tblSourceRefs WHERE RefID=" & -key, dbOpenSnapshot)
        If rs.EOF Then rs.Close: Exit Function
        d("title") = Nz(rs!RefTitle, ""): d("number") = Nz(rs!RefNumber, ""): d("rev") = Nz(rs!Revision, "")
        d("off") = Not CBool(Nz(rs!IsActive, False))
        d("held") = IsNull(rs!LibRefID) And Not IsNull(rs!LibStamp)
        If Not ReferencesReady() Then
            d("state") = "As last read from the library."
        ElseIf d("held") Then
            d("state") = "Its number is, or was, another publication's too. The admin can put it in the library (More)."
        ElseIf Nz(rs!IsActive, False) Then
            d("state") = "Not in the shared library yet. The next sign-in tries again."
        Else
            d("state") = "Turned off. A Library editor's next sign-in moves it to the library as retired."
        End If
    End If
    rs.Close
    Set RefDetail = d
End Function

' The rows the cite dialog's picker lists when the library can't be used:
' the references questions already use, by minus RefID (LocalRefOf).
' Errors: none.
Public Function LocalPickSql() As String
    LocalPickSql = "SELECT -RefID AS pick_id, RefTitle, Nz(RefNumber,'') & IIf(Nz(Revision,'')='','',' ' & Revision) AS info " & _
        "FROM tblSourceRefs WHERE IsActive"
End Function

' The RefID a pick stands for: LocalRefFor a library entry, or the row itself.
Public Function LocalRefOf(ByVal key As Long) As Long
    If key > 0 Then LocalRefOf = LocalRefFor(key) Else LocalRefOf = -key
End Function
