Attribute VB_Name = "modRefChecks"
Option Compare Database
Option Explicit
' Exam Generator - checks that references come from the shared Reference
' library (tools\ref-checks.ps1 runs it, for the review VMs' seed tests).
'
' It works on copies of a data file and a Personnel folder that
' tools\seed-demo.ps1 filled, never on the seeded files themselves:
'   1. The copy is taken back to data version 4, when the references were
'      Exam Generator's own list, with some old rows: one in use the library
'      doesn't have, one turned off, one that is a second copy of a
'      publication typed another way, one with no number, two numbered N/A,
'      and one with another publication's number. Questions cite some of them.
'   2. The app's own upgrade runs, with no library there yet: the lists still
'      work from the last text read.
'   3. The library comes back. An SME signs in, then the owner (a Personnel
'      admin): every row is matched or moved, and no citation changed.
'   4. A change and a retirement in the library show here; a broken link is
'      matched again; citing twice makes one row; Statistics counts one
'      publication once; the bank goes out to Excel and comes back. The
'      library is the file every program shares: what another program adds to
'      it shows here, and what is added here is in it. A document linked to
'      a publication gets its fingerprint, which stays and is exported.
' Every check that fails is listed; the last line says PASS or FAIL.
'
' This module is never built into the app: ref-checks.ps1 loads it, with the
' app's modules, into a throwaway database in TEMP.

Private m_log As String
Private m_step As String
Private m_fails As Long
Private m_done As Long

' Run every check. bePath and personnelFile are the copies; libAway is the
' References file of that Personnel folder under another name (it is given
' its name back in step 3); workDir takes the workbook.
Public Function RefChecksRun(ByVal bePath As String, ByVal personnelFile As String, ByVal libAway As String, _
        ByVal workDir As String) As String
    Dim owner As Long, sme As Long, cites As String
    On Error GoTo Fail
    g_Silent = True
    m_log = "": m_fails = 0: m_done = 0
    m_step = "the version 4 copy": MakeVersion4 bePath
    m_step = "linking": LinkData bePath
    LinkPersonnelFile personnelFile
    owner = PersonnelWindowsPersonId()
    sme = PersonIdFor("achen")
    Check owner <> 0 And sme <> 0, "the owner and the SME achen are in the Personnel file"
    cites = CitesText()

    m_step = "the upgrade"
    CheckIs DataVersionProblem(), "", "the data file upgrades to version " & DATA_VERSION
    CheckIs Nz(DLookup("SettingValue", "tblSettings", "SettingKey='SchemaVersion'"), ""), CStr(DATA_VERSION), "the version is recorded"
    Check Len(Dir$(bePath & ".v4.bak")) > 0, "a backup of the data file was kept"
    CheckIs DCount("*", "tblSourceRefs", "LibRefID Is Null"), 14, "the upgrade kept all 14 references"
    CheckIs CitesText(), cites, "the upgrade changed no citation"
    CheckIs DCount("*", "help_topic", "topic_key='questions'"), 0, "help text nobody edited makes way for the new text"
    CheckIs DCount("*", "help_topic", "topic_key='logs'"), 1, "help text the admin edited stays"

    m_step = "no library yet"
    ActAs sme
    StartReferences
    Check Not ReferencesReady(), "no library is linked while there is none"
    Check RowsOf(BankRefsSql("")) = 14 And BankRefsCount() = 14, "the References tab lists the references as last read"
    CheckIs RowsOf(LocalPickSql()), 13, "the cite dialog lists the ones in use"
    CheckIs RefDetail(-IdOf("OLDNOTE 1"))("title"), "Old Firefighting Notice (demo)", "a reference shows its details without the library"
    CheckIs AddRefusal("New Without Library (demo)"), 5, "a reference can't be added without the library"

    m_step = "an SME signs in"
    Name libAway As ReferencesDefaultPath()
    StartReferences
    Check ReferencesReady(), "the library beside the Personnel file is linked at start-up"
    CheckAfterSme cites

    m_step = "the owner signs in"
    ActAs owner
    StartReferences
    CheckAfterOwner cites
    m_step = "the lists": CheckLists
    m_step = "changes in the library": CheckLibraryChanges
    m_step = "citing": CheckCiting
    m_step = "sharing the library": CheckOneLibrary
    m_step = "fingerprints": CheckFingerprints workDir
    m_step = "Statistics": CheckStats
    m_step = "export and import": CheckExcel workDir
    m_step = "the end"
    CheckIs DCount("*", "error_log"), 0, "nothing went into the error log" & LastError()
    SignOut
    g_Silent = False
    RefChecksRun = m_log & "Reference library checks: " & IIf(m_fails = 0, "PASS", "FAIL") & " (" & m_done & " checks, " & m_fails & " failed)"
    Exit Function
Fail:
    RefChecksRun = m_log & "Reference library checks: FAIL, stopped during " & m_step & ": " & Err.Number & " " & Err.Description & _
        " [" & Err.Source & "]" & LastError()
    On Error Resume Next
    SignOut
    g_Silent = False
End Function

Private Sub Check(ByVal ok As Boolean, ByVal what As String)
    m_done = m_done + 1
    If ok Then
        m_log = m_log & "ok    " & what & vbCrLf
    Else
        m_fails = m_fails + 1
        m_log = m_log & "FAIL  " & what & vbCrLf
    End If
End Sub

' Check that got is want, and say what it was when it isn't.
Private Sub CheckIs(ByVal got As Variant, ByVal want As Variant, ByVal what As String)
    Dim ok As Boolean
    ok = (StrComp(Nz(got, "nothing") & "", want & "", vbTextCompare) = 0)
    Check ok, what & IIf(ok, "", " (it is " & Left$(Nz(got, "nothing") & "", 300) & ", not " & Left$(want & "", 300) & ")")
End Sub

' ---------------------------------------------------------------------------
' The old data file
' ---------------------------------------------------------------------------

Private Sub MakeVersion4(ByVal bePath As String)
    Dim db As DAO.Database, v As Variant
    Set db = DBEngine.OpenDatabase(bePath, True)
    db.Execute "DROP INDEX ixRefLib ON tblSourceRefs", dbFailOnError
    db.Execute "ALTER TABLE tblSourceRefs DROP COLUMN LibRefID", dbFailOnError
    db.Execute "ALTER TABLE tblSourceRefs DROP COLUMN LibStamp", dbFailOnError
    db.Execute "ALTER TABLE tblSourceRefs ALTER COLUMN RefTitle TEXT(200)", dbFailOnError
    db.Execute "ALTER TABLE tblSourceRefs ALTER COLUMN Revision TEXT(50)", dbFailOnError
    db.Execute "UPDATE tblSourceRefs SET Revision='3' WHERE RefNumber='NFH-20'", dbFailOnError     ' as it was typed
    db.Execute "CREATE UNIQUE INDEX uxRefTitleNumber ON tblSourceRefs (RefTitle, RefNumber)", dbFailOnError
    AddOld db, "Old Firefighting Notice (demo)", "OLDNOTE 1", "3", True
    AddOld db, "Withdrawn Valve Guide (demo)", "OLDNOTE 2", "A", False
    AddOld db, "Damage Control Training Manual (demo)", "dctm 100", "B", True
    AddOld db, "Bridge Standing Orders (demo)", "", "", True
    AddOld db, "Local Instruction One (demo)", "N/A", "", True
    AddOld db, "Local Instruction Two (demo)", "n/a", "", True
    AddOld db, "Line Handling Notes (demo)", "SH-3", "1", True          ' the Seamanship Handbook's number
    ' Questions citing them: one cites both copies of the same manual.
    Cite db, "DCTM-100", 0, "dctm 100", "9.9"
    Cite db, "DCTM-100", 1, "OLDNOTE 2", "1.1"
    Cite db, "NFH-20", 0, "OLDNOTE 1", "2.2"
    Cite db, "NFH-20", 0, "", "3.3"
    db.Execute "DELETE FROM help_topic", dbFailOnError
    For Each v In Array("questions|help.txt", "logs|Site Owner")
        db.Execute "INSERT INTO help_topic (topic_key, title, sort_order, body, search_text, updated_at, updated_by) VALUES ('" & _
            Split(v, "|")(0) & "', 'Old', 1, 'Old text', 'old text', Now(), '" & Split(v, "|")(1) & "')", dbFailOnError
    Next
    db.Execute "DELETE FROM error_log", dbFailOnError
    db.Execute "UPDATE tblSettings SET SettingValue='4' WHERE SettingKey='SchemaVersion'", dbFailOnError
    db.Close
End Sub

Private Sub AddOld(db As DAO.Database, ByVal title As String, ByVal number As String, ByVal rev As String, ByVal isOn As Boolean)
    db.Execute "INSERT INTO tblSourceRefs (RefTitle, RefNumber, Revision, IsActive) VALUES (" & Q(title) & ", " & _
        IIf(Len(number) > 0, Q(number), "Null") & ", " & IIf(Len(rev) > 0, Q(rev), "Null") & ", " & IIf(isOn, "True", "False") & ")", _
        dbFailOnError
End Sub

' Have the question that is number nth (from 0) of those citing reference
' haveNumber cite reference number too ("" the one with no number).
Private Sub Cite(db As DAO.Database, ByVal haveNumber As String, ByVal nth As Long, ByVal number As String, ByVal para As String)
    Dim rs As DAO.Recordset, qid As Long
    Set rs = db.OpenRecordset("SELECT x.QuestionID FROM (tblQuestionRefs AS x INNER JOIN tblSourceRefs AS s ON x.RefID=s.RefID) " & _
        "INNER JOIN (tblQuestions AS q INNER JOIN tblStatuses AS st ON q.StatusID=st.StatusID) ON x.QuestionID=q.QuestionID " & _
        "WHERE s.RefNumber=" & Q(haveNumber) & " AND st.StatusName='Approved' ORDER BY x.QuestionID", dbOpenSnapshot)
    rs.Move nth
    qid = rs!QuestionID
    rs.Close
    db.Execute "INSERT INTO tblQuestionRefs (QuestionID, RefID, Paragraph) SELECT " & qid & ", s.RefID, " & Q(para) & _
        " FROM tblSourceRefs AS s WHERE " & IIf(Len(number) > 0, "s.RefNumber=" & Q(number), "s.RefNumber Is Null"), dbFailOnError
End Sub

Private Sub LinkData(ByVal bePath As String)
    Dim be As DAO.Database, td As DAO.TableDef, names As String
    Set be = DBEngine.OpenDatabase(bePath, False, True)
    For Each td In be.TableDefs
        If Left$(td.Name, 4) <> "MSys" And Left$(td.Name, 4) <> "USys" And Left$(td.Name, 1) <> "~" Then
            names = names & IIf(Len(names) > 0, vbTab, "") & td.Name
        End If
    Next
    be.Close
    KitLinkTables bePath, Split(names, vbTab)
End Sub

' ---------------------------------------------------------------------------
' Signing in, as the kit's StartSession and the app's LoadRoles do
' ---------------------------------------------------------------------------

Private Sub ActAs(ByVal pid As Long)
    Dim rs As DAO.Recordset, why As String
    Set rs = CurrentDb.OpenRecordset("SELECT username, display_name, is_admin FROM " & PERSON_TABLE & _
        " WHERE person_id=" & pid, dbOpenSnapshot)
    TempVars("PersonID") = pid
    TempVars("Username") = rs!username.Value
    TempVars("PersonName") = Nz(rs!display_name, rs!username)
    TempVars("PersonIsAdmin") = CBool(Nz(rs!is_admin, False))
    rs.Close
    why = LoadRoles()
    If Len(why) > 0 Then Err.Raise 5, "modRefChecks", why
End Sub

Private Sub SignOut()
    Dim v As Variant
    On Error Resume Next
    For Each v In Array("PersonID", "Username", "PersonName", "PersonIsAdmin", "EGRoles", "EGIsAdmin", "EGNotifyDash", "EGNotifyEmail")
        TempVars.Remove v
    Next
End Sub

' ---------------------------------------------------------------------------
' Reading
' ---------------------------------------------------------------------------

Private Function RowsOf(ByVal sql As String) As Long
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)
    If Not rs.EOF Then rs.MoveLast: RowsOf = rs.RecordCount
    rs.Close
End Function

' Field fld of the row of BankRefsSql with this number, Null when it isn't there.
Private Function BankRef(ByVal number As String, ByVal fld As String) As Variant
    Dim rs As DAO.Recordset
    BankRef = Null
    Set rs = CurrentDb.OpenRecordset("SELECT w.* FROM (" & BankRefsSql("", False) & ") AS w WHERE w.RefNumber=" & Q(number), dbOpenSnapshot)
    If Not rs.EOF Then BankRef = rs.Fields(fld).Value
    rs.Close
End Function

Private Function IdOf(ByVal number As String) As Long
    IdOf = Nz(DLookup("RefID", "tblSourceRefs", "RefNumber=" & Q(number)), 0)
End Function

Private Function LibOf(ByVal number As String) As Long
    LibOf = Nz(DLookup("ref_id", REF_TABLE, "ref_number=" & Q(number)), 0)
End Function

' Every citation, by the row it names: "question:reference:paragraph;".
Private Function CitesText() As String
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT QuestionID, RefID, Paragraph FROM tblQuestionRefs ORDER BY QuestionID, RefID", dbOpenSnapshot)
    Do While Not rs.EOF
        CitesText = CitesText & rs!QuestionID & ":" & rs!RefID & ":" & rs!Paragraph & ";"
        rs.MoveNext
    Loop
    rs.Close
End Function

' How many questions that aren't retired cite any of these RefIDs.
Private Function CitingCount(ByVal ids As String) As Long
    CitingCount = RowsOf("SELECT DISTINCT q.QuestionID FROM tblQuestionRefs AS x INNER JOIN tblQuestions AS q ON x.QuestionID=q.QuestionID " & _
        "WHERE x.RefID IN (" & ids & ") AND q.StatusID<>" & QStatusID(QS_RETIRED))
End Function

' The number of the error AddReference stops with, 0 when it doesn't.
Private Function AddRefusal(ByVal title As String, Optional ByVal number As String = "") As Long
    Dim id As Long
    On Error Resume Next
    id = AddReference(title, number, "")
    AddRefusal = Err.Number
End Function

' The same for citing library entry libId.
Private Function CiteRefusal(ByVal libId As Long) As Long
    Dim id As Long
    On Error Resume Next
    id = LocalRefFor(libId)
    CiteRefusal = Err.Number
End Function

Private Function LastError() As String
    On Error Resume Next
    If DCount("*", "error_log") > 0 Then
        LastError = " (" & DCount("*", "error_log") & " in the log, the last: " & DLookup("source", "error_log", "id=" & DMax("id", "error_log")) & _
            ": " & DLookup("description", "error_log", "id=" & DMax("id", "error_log")) & ")"
    End If
End Function

' ---------------------------------------------------------------------------
' The checks
' ---------------------------------------------------------------------------

Private Sub CheckAfterSme(ByVal cites As String)
    CheckIs DCount("*", "tblSourceRefs", "LibRefID Is Null"), 2, "every reference in use is linked to the library but one"
    Check IsNull(DLookup("LibRefID", "tblSourceRefs", "RefTitle='Line Handling Notes (demo)'")), _
        "the one with another publication's number isn't taken for that publication"
    CheckIs DCount("*", "tblSourceRefs", "LibRefID Is Null AND LibStamp Is Not Null"), 1, "and it is marked for the admin"
    CheckIs DCount("*", REF_TABLE, "ref_title Like 'Local Instruction*' AND ref_number Is Null"), 2, "two numbered N/A are two publications, with no number"
    Check IsNull(DLookup("LibRefID", "tblSourceRefs", "RefNumber='OLDNOTE 2'")), "the one turned off waits for a Library editor"
    CheckIs LibOf("OLDNOTE 2"), 0, "it isn't in the library as active meanwhile"
    Check LibOf("OLDNOTE 1") <> 0, "a reference the library didn't have was added to it"
    CheckIs RefEdition(LibOf("OLDNOTE 1")), "Rev 3", "its revision 3 became edition Rev 3"
    Check InStr(Nz(DLookup("ref_notes", REF_TABLE, "ref_number='OLDNOTE 1'"), ""), "Check it") > 0, "its notes ask for its classification to be checked"
    CheckIs DCount("*", REF_TABLE), 11, "the library has 11 publications: 7 it had and 4 moved in, none twice"
    CheckIs DCount("*", "tblSourceRefs", "LibRefID=" & LibOf("DCTM-100")), 2, "the manual typed two ways is one publication"
    CheckIs DCount("*", "tblSourceRefs", "RefNumber='DCTM-100'"), 2, "both rows read as the library has it"
    CheckIs CitesText(), cites, "no citation changed"
    CheckIs Nz(BankRef("OLDNOTE 2", "state"), ""), "Not in library", "the References tab says which one isn't in the library"
    CheckIs Nz(BankRef("OLDNOTE 2", "id"), 0), -IdOf("OLDNOTE 2"), "and can still open it"
End Sub

Private Sub CheckAfterOwner(ByVal cites As String)
    Dim nAudit As Long, nLib As Long, nLibAudit As Long
    CheckIs DCount("*", "tblSourceRefs", "LibRefID Is Null"), 1, "a Personnel admin's sign-in moves the one turned off"
    CheckIs Nz(DLookup("ref_status", REF_TABLE, "ref_number='OLDNOTE 2'"), ""), REF_CANCELLED, "it is cancelled in the library"
    CheckIs RefEdition(LibOf("OLDNOTE 2")), "A", "with its edition kept"
    Check Not CBool(DLookup("IsActive", "tblSourceRefs", "RefNumber='OLDNOTE 2'")), "and off here"
    Check Nz(BankRef("OLDNOTE 2", "state"), "") = "Cancelled" And Nz(BankRef("OLDNOTE 2", "cited"), 0) = 1, _
        "the References tab keeps it, as a question cites it"
    CheckIs CitesText(), cites, "still no citation changed"
    CheckIs DCount("*", "tblAuditTrail", "ActionType='" & AU_LINKED & "'"), 13, "the audit trail has a Linked row for each"
    nAudit = DCount("*", "tblAuditTrail"): nLib = DCount("*", REF_TABLE): nLibAudit = DCount("*", REF_AUDIT_TABLE)
    StartReferences
    Check DCount("*", "tblAuditTrail") = nAudit And DCount("*", REF_TABLE) = nLib And DCount("*", REF_AUDIT_TABLE) = nLibAudit, _
        "signing in again changes nothing"
End Sub

Private Sub CheckLists()
    Dim ids As String, row As Long
    ids = "SELECT RefID FROM tblSourceRefs WHERE LibRefID=" & LibOf("DCTM-100")
    Check BankRefsCount() = 13 And RowsOf(BankRefsSql("")) = 13, _
        "the References tab lists the library's 11 active publications, the cancelled one and the one not in it"
    CheckIs Nz(BankRef("DCTM-100", "cited"), 0), CitingCount(ids), "a question citing both copies of the manual counts once"
    Check RowsOf("SELECT QuestionID FROM tblQuestions WHERE QuestionID IN (SELECT x.QuestionID FROM tblQuestionRefs AS x WHERE x.RefID IN (" & _
        RefIdsSql(LibOf("DCTM-100")) & ")) AND StatusID<>" & QStatusID(QS_RETIRED)) = CitingCount(ids), "and they list under it"
    CheckIs RowsOf(BankRefsSql("oldnote")), 2, "search finds a publication by its number"
    CheckIs RowsOf(BankRefsSql("Bridge Standing")), 1, "and by its title"
    CheckIs RowsOf(BankRefsSql("50% *?[#'")), 0, "and takes any character"
    CheckIs RowsOf(RefPickSql()), 11, "the cite dialog lists the active publications"
    CheckIs RefDetail(LibOf("OLDNOTE 2"))("state"), "Cancelled: it can't be cited again.", "a cancelled publication says so"
    CheckIs RefDetail(LibOf("NFH-20"))("rev"), "Rev 3", "a publication shows its revision"
    CheckIs RefMatch("nfh 20", "", ""), LibOf("NFH-20"), "a number matches however it is typed"
    CheckIs RefMatch("", "NFH-20"), LibOf("NFH-20"), "a number typed as the title matches"
    CheckIs RefMatch("DCTM-100B", "", ""), LibOf("DCTM-100"), "a number with its edition letter matches"
    CheckIs RefMatch("NFH-203", "", ""), 0, "a longer number doesn't"
    ' The admin puts the one with another publication's number in the library.
    row = DLookup("RefID", "tblSourceRefs", "RefTitle='Line Handling Notes (demo)'")
    CheckIs RefText(row), "Line Handling Notes (demo) (SH-3) rev 1", "the reference left alone reads as it did"
    LinkToEntry row, RefAdd("LHN 1", "Line Handling Notes (demo)", "", Null, "", "", "", APP_CODE)
    Check DCount("*", "tblSourceRefs", "LibRefID Is Null") = 0 And RefText(row) = "Line Handling Notes (demo) (LHN 1)", _
        "and the admin can put it in the library under its own number"
    CheckHeld
End Sub

' Two old references with the number of a third publication: putting one in
' the library doesn't link the other to that publication.
Private Sub CheckHeld()
    Dim a As Long, b As Long, general As Long
    general = RefAdd("TWIN 1", "General Manual (demo)", "", Null, "", "", "", APP_CODE)
    CurrentDb.Execute "INSERT INTO tblSourceRefs (RefTitle, RefNumber, IsActive) VALUES ('Chapter One (demo)', 'TWIN 1', True)", dbFailOnError
    CurrentDb.Execute "INSERT INTO tblSourceRefs (RefTitle, RefNumber, IsActive) VALUES ('Chapter Two (demo)', 'TWIN 1', False)", dbFailOnError
    a = DLookup("RefID", "tblSourceRefs", "RefTitle='Chapter One (demo)'"): b = DLookup("RefID", "tblSourceRefs", "RefTitle='Chapter Two (demo)'")
    SyncReferences
    Check RefDetail(-a)("held") And RefDetail(-b)("held"), "two references with one number wait for the admin"
    LinkToEntry a, RefAdd("TWIN 101", "Chapter One (demo)", "", Null, "", "", "", APP_CODE)
    SyncReferences
    Check RefText(b) = "Chapter Two (demo) (TWIN 1)" And RefDetail(-b)("held") And DCount("*", "tblSourceRefs", "LibRefID=" & general) = 0, _
        "putting one in the library leaves the other as it was"
    LinkToEntry b, RefAdd("TWIN 102", "Chapter Two (demo)", "", Null, "", "", "", APP_CODE)
    Check RefText(b) = "Chapter Two (demo) (TWIN 102)" And DCount("*", "tblSourceRefs", "LibRefID Is Null") = 0, "until it is put there too"
    ' The edition letter joined to the number in one place and apart in another,
    ' or left out, whichever row comes first.
    CheckShared "1", "SORM|SHR 1|D", "SORM|SHR 1D||linked", "Chapter 6|SHR 1D||held"
    CheckShared "2", "SORM|SHR 2|D", "Chapter 6|SHR 2||held", "SORM|SHR 2D||linked"
    CheckShared "3", "SORM|SHR 3|D", "Chapter 6|SHR 3D||held", "Chapter 7|SHR 3|C|held"
    CheckShared "4", "", "SORM|SHR 4|D|linked", "Chapter 6|SHR 4D||held"
    CheckShared "5", "SORM|SHR 5D|", "SORM|SHR 5|D|linked", "Chapter 6|SHR 5|D|held"
    CheckShared "6", "SORM|SHR 6|D", "SORM||D|linked", "Chapter 6|SHR 6D||held"
End Sub

' Old rows, "title|number|revision|linked or held", beside a library entry
' "title|number|edition" ("" for none): each must end as its last word says.
' The rows are deleted afterwards (nothing cites them).
Private Sub CheckShared(ByVal nm As String, ByVal entry As String, ParamArray rows() As Variant)
    Dim e() As String, p() As String, v As Variant, ids As String, id As Long, ok As Boolean, n As Long, d As Object
    If Len(entry) > 0 Then
        e = Split(entry, "|")
        RefAdd e(1), e(0) & " " & nm & " (demo)", "", Null, "", "", "", APP_CODE, , "", e(2)
    End If
    For Each v In rows
        p = Split(v, "|")
        CurrentDb.Execute "INSERT INTO tblSourceRefs (RefTitle, RefNumber, Revision, IsActive) VALUES (" & Q(p(0) & " " & nm & " (demo)") & ", " & _
            IIf(Len(p(1)) > 0, Q(p(1)), "Null") & ", " & IIf(Len(p(2)) > 0, Q(p(2)), "Null") & ", True)", dbFailOnError
        ids = ids & IIf(Len(ids) > 0, ",", "") & DMax("RefID", "tblSourceRefs")
    Next
    SyncReferences
    ok = True
    For Each v In rows
        p = Split(v, "|")
        id = CLng(Split(ids, ",")(n))
        n = n + 1
        If p(3) = "held" Then
            Set d = RefDetail(-id)
            If Not d("held") Or d("title") <> p(0) & " " & nm & " (demo)" Then ok = False
        ElseIf IsNull(DLookup("LibRefID", "tblSourceRefs", "RefID=" & id)) Then
            ok = False
        End If
    Next
    Check ok, "shared numbers, case " & nm & ": " & Join(rows, "; ") & IIf(Len(entry) > 0, " beside " & entry, "")
    CurrentDb.Execute "DELETE FROM tblSourceRefs WHERE RefID IN (" & ids & ")", dbFailOnError
End Sub

Private Sub CheckLibraryChanges()
    Dim id As Long, rid As Long
    id = LibOf("EPB-7"): rid = IdOf("EPB-7")
    RefUpdate id, "EPB-7", "Engineering Plant Basics, new title (demo)", "CH-2", Null, "", "CUI", "", REF_ACTIVE, 0, RefVersion(id), APP_CODE
    SyncReferences
    CheckIs RefText(rid), "Engineering Plant Basics, new title (demo) (EPB-7) rev A, CH-2", "a change in the library shows on the questions: " & RefText(rid)
    RefUpdate id, "EPB-7", "Engineering Plant Basics, new title (demo)", "CH-2", Null, "", "CUI", "", REF_SUPERSEDED, LibOf("SH-3"), RefVersion(id), APP_CODE
    SyncReferences
    Check Not CBool(DLookup("IsActive", "tblSourceRefs", "RefID=" & rid)), "a publication superseded in the library is off here"
    Check Nz(BankRef("EPB-7", "state"), "") = "Superseded" And Left$(RefDetail(id)("state"), 14) = "Superseded by ", "and the References tab says so"
    Check CiteRefusal(id) = 5 And AddRefusal("Engineering Plant Basics, new title (demo)", "EPB-7") = 5, "and it can't be cited again, picked or typed"
    RefUpdate id, "EPB-7", "Engineering Plant Basics, new title (demo)", "CH-2", Null, "", "CUI", "", REF_ACTIVE, 0, RefVersion(id), APP_CODE
    SyncReferences
    Check CBool(DLookup("IsActive", "tblSourceRefs", "RefID=" & rid)), "and on again once it is active"
    ' A link to an entry that is another publication, or gone, is made again.
    CurrentDb.Execute "UPDATE tblSourceRefs SET LibStamp=#2001-02-03 04:05:06# WHERE RefNumber='SSP-1'", dbFailOnError
    CurrentDb.Execute "UPDATE tblSourceRefs SET LibRefID=999999 WHERE RefNumber='CPG-12'", dbFailOnError
    SyncReferences
    Check Nz(DLookup("LibRefID", "tblSourceRefs", "RefNumber='SSP-1'"), 0) = LibOf("SSP-1") And _
        Nz(DLookup("LibRefID", "tblSourceRefs", "RefNumber='CPG-12'"), 0) = LibOf("CPG-12"), "a broken link is matched again"
End Sub

Private Sub CheckCiting()
    Dim id As Long, a As Long, b As Long, n As Long, stamp As Date
    id = RefAdd("NEWPUB 9", "New Publication (demo)", "", Null, "", "", "", APP_CODE)
    n = DCount("*", "tblSourceRefs")
    a = LocalRefFor(id): b = LocalRefFor(id)
    Check a <> 0 And a = b And DCount("*", "tblSourceRefs") = n + 1, "citing a publication twice makes one row"
    CheckIs RefText(a), "New Publication (demo) (NEWPUB 9)", "with the library's title and number"
    CheckIs AddReference("Anything (demo)", "newpub-9", ""), a, "adding a publication the library has uses it"
    CheckIs LocalRefOf(-a), a, "a pick made without the library is the row itself"
    ' As when another copy has matched the rows to another library, where this
    ' number is another publication.
    stamp = DLookup("LibStamp", "tblSourceRefs", "RefID=" & a)
    CheckIs EntryOf(a), id, "a row names its library entry"
    CurrentDb.Execute "UPDATE tblSourceRefs SET LibStamp=#2001-01-01# WHERE RefID=" & a, dbFailOnError
    CheckIs CiteRefusal(id), ERR_NOT_ALLOWED, "a publication whose row was matched to another library can't be cited"
    CheckIs AddRefusal("New Publication (demo)", "newpub-9"), ERR_NOT_ALLOWED, "nor added again"
    CheckIs EntryOf(a), 0, "and its row isn't taken for this library's"
    CurrentDb.Execute "UPDATE tblSourceRefs SET LibStamp=" & Format$(stamp, "\#yyyy\-mm\-dd hh\:nn\:ss\#") & " WHERE RefID=" & a, dbFailOnError
    CheckIs CiteRefusal(id), 0, "until the rows are this library's again"
    ' An import adds all its references in one transaction.
    DBEngine.Workspaces(0).BeginTrans
    a = AddReference("Added Twice (demo)", "TWICE 1", "A"): b = AddReference("Added Twice (demo)", "twice-1", "A")
    DBEngine.Workspaces(0).Rollback
    Check a <> 0 And a = b, "and so does adding it twice in one import"
    Check IdOf("TWICE 1") = 0 And LibOf("TWICE 1") = 0, "which leaves nothing behind when it is undone"
End Sub

' The library is References_be.accdb beside the Personnel file, where the kit
' puts it for every program. The file is opened here directly, as another
' program's own copy of Access would, and not through the app's links.
Private Sub CheckOneLibrary()
    Dim path As String, db As DAO.Database, rs As DAO.Recordset, v As Variant, ok As Boolean, id As Long
    path = Left$(PersonnelPath(), InStrRev(PersonnelPath(), "\")) & "References_be.accdb"
    ok = True
    For Each v In Array(REF_TABLE, REF_DETAIL_TABLE, REF_EDITOR_TABLE, REF_AUDIT_TABLE, REF_DOC_TABLE)
        If StrComp(KitBackendPath(v), path, vbTextCompare) <> 0 Then ok = False
    Next
    Check ok, "the library is References_be.accdb beside the Personnel file, all five linked tables of it"
    Set db = DBEngine.OpenDatabase(path)
    Set rs = db.OpenRecordset(REF_TABLE, dbOpenDynaset)
    rs.AddNew
    rs!ref_number = "SHARED 1": rs!ref_title = "Added by another program (demo)": rs!ref_status = REF_ACTIVE
    rs!ref_marking = "UNCLASSIFIED": rs!source_app = "OTHER": rs!row_version = 1: rs!created_at = Now()
    rs.Update
    rs.Bookmark = rs.LastModified
    id = rs!ref_id
    rs.Close
    db.Close
    DBEngine.Idle dbRefreshCache
    CheckIs RowsOf("SELECT p.ref_id FROM (" & RefPickSql() & ") AS p WHERE p.ref_id=" & id), 1, "a publication another program adds can be cited here"
    CheckIs Nz(BankRef("SHARED 1", "state"), ""), "Active", "and shows on the References tab"
    AddReference "Added by Exam Generator (demo)", "SHARED 2", "C"
    Set db = DBEngine.OpenDatabase(path, False, True)
    Set rs = db.OpenRecordset("SELECT r.ref_title, r.source_app, d.ref_edition FROM " & REF_TABLE & " AS r INNER JOIN " & REF_DETAIL_TABLE & _
        " AS d ON r.ref_id=d.ref_id WHERE r.ref_number='SHARED 2' AND r.ref_status='active'", dbOpenSnapshot)
    ok = Not rs.EOF
    If ok Then ok = (rs!ref_title = "Added by Exam Generator (demo)" And Nz(rs!source_app, "") = APP_CODE And Nz(rs!ref_edition, "") = "C")
    rs.Close
    db.Close
    Check ok, "a publication added here is in the file the other programs read"
End Sub

' The fingerprints (SHA-256) of the documents linked in the library, which the
' library page makes from its timer (the kit's modRefDocs; ref-checks.ps1 opens
' the page itself).
Private Sub CheckFingerprints(ByVal workDir As String)
    Dim lib As String, db As DAO.Database, a As Long, web As Long, gone As Long, doc As String, sha As String, csv As String
    Dim txt As String, rows As Collection, other As String
    lib = ReferencesPath()
    Set db = DBEngine.OpenDatabase(lib)
    db.Execute "DROP TABLE " & REF_DOC_TABLE, dbFailOnError     ' as a program without fingerprints made the file
    db.Close
    StartReferences
    Check RefDocsLinked() And KitBackendReachable(REF_DOC_TABLE), "a library file from before fingerprints gets their table at start-up"
    doc = workDir & "\linked document.txt"
    WriteTextFile doc, "The document as it was linked."
    sha = Sha256File(doc)
    a = RefAdd("PRINT 1", "Fingerprinted (demo)", "", Null, doc, "", "", APP_CODE)
    web = RefAdd("PRINT 2", "On the web (demo)", "", Null, "https://example.com/a.pdf", "", "", APP_CODE)
    gone = RefAdd("PRINT 3", "Moved away (demo)", "", Null, workDir & "\not there.pdf", "", "", APP_CODE)
    FillPrints
    CheckIs RefDocSha(a, doc), sha, "a linked file with no fingerprint gets one"
    CheckIs DCount("*", REF_DOC_TABLE), 1, "a web link and a file that isn't there get none"
    Check InStr(RefDocDetail(gone), "isn't at its link") > 0 And InStr(RefDocDetail(web), "web link") > 0, "and the library says why: " & RefDocDetail(gone)
    WriteTextFile doc, "The document, changed since."
    FillPrints
    CheckIs RefDocSha(a, doc), sha, "a fingerprint that is there stays when the file has changed"
    csv = workDir & "\library.csv"
    RefExport csv
    txt = ReadTextFile(csv)
    Check InStr(txt, "Document SHA-256") > 0 And InStr(txt, "," & sha & ",") > 0, "the library's export has the fingerprints"
    WriteTextFile csv, "Short Title,Title,Document SHA-256" & vbCrLf & "PRINT 1,Fingerprinted (demo)," & String$(64, "a") & vbCrLf
    Set rows = RefImportCheck(RefImportRead(csv))
    Check RefImportCount(rows, "unchanged") = 1 And RefImportWarnings(rows) = 1, "an import never replaces one, and says that they differ: " & RefImportReport(rows)
    ' The Data files page: no library, another one, then this one again.
    DataFileUse "library", ""
    Check Len(KitBackendPath(REF_TABLE)) = 0 And Len(KitBackendPath(REF_DOC_TABLE)) = 0, "using no library leaves none of its tables linked"
    other = workDir & "\References_other.accdb"
    CreateReferencesFile other                    ' makes it, then links it as the page does
    Check StrComp(KitBackendPath(REF_TABLE), other, vbTextCompare) = 0 And StrComp(KitBackendPath(REF_DOC_TABLE), other, vbTextCompare) = 0, _
        "using another library links its fingerprints too"
    DataFileUse "library", lib
    Check RefDocsLinked() And RefDocSha(a, doc) = sha, "and using the first again brings its own back"
End Sub

' What the open library page does, a turn at each tick.
Private Sub FillPrints()
    Dim more As Boolean
    RefDocsFillStart
    Do
        more = RefDocsFillStep(200)
    Loop While more
End Sub

Private Sub CheckStats()
    RunStats DateAdd("yyyy", -1, Date), Date, 0
    Check DCount("*", "ws_ref") > 0, "Statistics counts the references of the exams given"
    Check RowsOf("SELECT w.TopicID FROM ws_ref AS w INNER JOIN tblSourceRefs AS s ON w.RefID=s.RefID GROUP BY w.TopicID, s.LibRefID " & _
        "HAVING Count(*)>1") = 0, "one publication is one line in each topic"
End Sub

' The bank to Excel and back: with every text changed meanwhile, so nothing
' is a duplicate, and one publication renumbered, so it is new to the library.
Private Sub CheckExcel(ByVal workDir As String)
    Dim xl As Object, path As String, topicIds As String, rs As DAO.Recordset, n As Long, problem As String, nBefore As Long
    Dim skipped As Long, nQ As Long, id As Long, maxQ As Long, nLib As Long, wanted As Long
    On Error Resume Next
    Set xl = CreateObject("Excel.Application")
    On Error GoTo 0
    If xl Is Nothing Then m_log = m_log & "note  Excel isn't on this computer: export and import not checked" & vbCrLf: Exit Sub
    xl.Quit
    Set xl = Nothing
    path = workDir & "\bank.xlsx"
    Set rs = CurrentDb.OpenRecordset("SELECT TopicID FROM tblTopics WHERE IsActive", dbOpenSnapshot)
    Do While Not rs.EOF
        topicIds = topicIds & IIf(Len(topicIds) > 0, ",", "") & rs!TopicID
        rs.MoveNext
    Loop
    rs.Close
    CheckLongParagraph workDir & "\bank3.xlsx", topicIds
    problem = ExportBank(path, topicIds, n)
    Check Len(problem) = 0 And n > 0, "the bank exports to Excel: " & n & " questions " & problem
    If Len(problem) > 0 Then Exit Sub
    ' Each question's citations, a publication once.
    wanted = RowsOf("SELECT DISTINCT x.QuestionID, c.rid FROM (tblQuestionRefs AS x INNER JOIN (" & RefCanonSql() & ") AS c ON x.RefID=c.RefID) " & _
        "INNER JOIN tblQuestions AS q ON x.QuestionID=q.QuestionID WHERE q.TopicID IN (" & topicIds & ") AND q.IsCurrent AND q.StatusID<>" & QStatusID(QS_RETIRED))
    ' The withdrawn guide is cited by one question: a new question can't cite it.
    problem = CheckBankFile(path)
    CheckIs Len(problem), 0, "the file it wrote is accepted, every question a duplicate: " & Left$(problem, 300)
    CurrentDb.Execute "UPDATE tblQuestions SET QuestionText='Before: ' & QuestionText", dbFailOnError
    problem = CheckBankFile(path)
    Check InStr(problem, "Withdrawn Valve Guide") > 0 And InStr(problem, "retired in the Reference library") > 0, _
        "a question citing a retired publication is refused: " & Left$(problem, 300)
    id = LibOf("OLDNOTE 2")
    RefUpdate id, "OLDNOTE 2", "Withdrawn Valve Guide (demo)", "", Null, "", "", "", REF_ACTIVE, 0, RefVersion(id), APP_CODE
    id = LibOf("HMC-5")
    RefUpdate id, "HMC-500", "Another guide (demo)", "", Null, "", "", "", REF_ACTIVE, 0, RefVersion(id), APP_CODE
    SyncReferences
    problem = CheckBankFile(path)
    CheckIs Len(problem), 0, "once it is active, the file is accepted: " & Left$(problem, 300)
    If Len(problem) > 0 Then Exit Sub
    Check InStr(BankImportSummary(), "already in the Reference library, 1 new, added to it.") > 0, _
        "the summary says which references are new: " & Mid$(BankImportSummary(), InStr(BankImportSummary() & "References:", "References:"), 100)
    CheckSameNumber path, workDir & "\bank2.xlsx"
    problem = CheckBankFile(path)               ' again: only the last file checked can be imported
    maxQ = DMax("QuestionID", "tblQuestions"): nBefore = DCount("*", "tblQuestions"): nLib = DCount("*", REF_TABLE)
    nQ = ImportCheckedBank(skipped, problem)
    Check nQ > 0 And Len(problem) = 0 And DCount("*", "tblQuestions") = nBefore + nQ, "the questions import: " & nQ & " " & problem
    Check DCount("*", REF_TABLE) = nLib + 1 And LibOf("HMC-5") <> 0, "the publication the library didn't have was added to it, once"
    CheckIs DCount("*", "tblSourceRefs", "LibRefID Is Null"), 0, "every reference is linked"
    If nQ = n Then Check DCount("*", "tblQuestionRefs", "QuestionID>" & maxQ) = wanted, "the imported questions cite the same publications"
End Sub

' A question citing two rows of one publication with long paragraphs: the
' export keeps both whole, and import says they are too long.
Private Sub CheckLongParagraph(ByVal path As String, ByVal topicIds As String)
    Dim rid As Long, was As String, problem As String, n As Long
    rid = DMax("RefID", "tblSourceRefs", "LibRefID=" & LibOf("DCTM-100"))
    was = DLookup("Paragraph", "tblQuestionRefs", "RefID=" & rid)
    CurrentDb.Execute "UPDATE tblQuestionRefs SET Paragraph='" & String$(100, "x") & "' WHERE RefID=" & rid, dbFailOnError
    problem = ExportBank(path, topicIds, n)
    If Len(problem) = 0 Then problem = CheckBankFile(path)
    Check InStr(problem, "Paragraph can be at most") > 0, "two long paragraphs of one publication export whole, and import says so: " & Left$(problem, 300)
    CurrentDb.Execute "UPDATE tblQuestionRefs SET Paragraph=" & Q(was) & " WHERE RefID=" & rid, dbFailOnError
End Sub

' The same workbook with one new number on its first two references, once with
' the edition letter joined to it: refused.
Private Sub CheckSameNumber(ByVal path As String, ByVal copyPath As String)
    Dim xl As Object, wb As Object, problem As String
    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(path)
    With wb.Worksheets("References")
        .Cells(2, 3).Value = "SAME 1D"
        .Cells(3, 3).Value = "SAME 1": .Cells(3, 4).Value = "D"
    End With
    wb.SaveAs copyPath
    wb.Close False
    xl.Quit
    Set wb = Nothing: Set xl = Nothing
    problem = CheckBankFile(copyPath)
    Check InStr(problem, "has the same number as reference") > 0, "a file with one number for two new references is refused: " & Left$(problem, 300)
End Sub
