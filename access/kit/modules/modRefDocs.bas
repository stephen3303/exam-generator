Option Compare Database
Option Explicit

' Access UI kit - the fingerprints of the documents linked to the shared
' Reference library (modReferences): the SHA-256 of each linked file, kept
' in the library's kit_reference_doc table, the same table and states the
' web kit uses (navy-web-apps kit/server/KitRefDocs.ps1). Keep the two in
' step.
'
'   kit_reference_doc  ref_id (one row per reference whose link is a file),
'                      sha256 (the fingerprint, 64 lower case hex), byte_size,
'                      doc_path (the link it was taken at), file_mtime (UTC,
'                      yyyy-mm-ddThh:nn:ssZ, so an unchanged file needn't be
'                      read again), doc_state (ok, missing, changed,
'                      unsigned), hashed_at (Null: a hash from an import, not
'                      yet compared with the file), checked_at, doc_note.
'
' Opening the library page fills in the missing ones (Stephen, 2026-12-30):
'   n = RefDocsFillStart()        lists the references with a file link and
'                                 no fingerprint
'   Do While RefDocsFillStep(150) reads files for about 150 ms at a time, so
'                                 the page's timer keeps the page usable
'   RefDocsFillStop               closes the file being read
' Missing means: no row, no hash, or a row taken at another link. A
' fingerprint the library has for the link is never replaced by that. A hash
' an import brought (hashed_at Null) is compared with the file once: a file
' that differs is marked changed and the hash stays.
'
' A file that can't be read (not there, no right to it, in use, a folder,
' empty) doesn't stop the others: the reason is kept for the page
' (RefDocDetail), nothing is written to the library, and the next opening
' tries it again. A server or drive that doesn't answer makes Windows wait,
' and Access with it, so it is asked last, once, and then left alone for
' DEAD_MINUTES.
'
' Two people opening the page at once: a save first checks, in its own
' transaction, that the reference is as it was when the read began and that
' the fingerprint is still missing, so the second one changes nothing.
'
' When a Library editor saves a reference whose file has changed since its
' fingerprint was taken, dlgReference asks whether to take it again
' (RefDocRecheck, RefDocAccept).
'
' Web links have no fingerprint.
'
' Files are read through Windows (CreateFileW), shared with whoever has them
' open, in parts, so a large file is never held in memory.

Public Const REF_DOC_TABLE As String = "kit_reference_doc"
Public Const REF_DOC_OK As String = "ok"
Public Const REF_DOC_CHANGED As String = "changed"
Public Const REF_DOC_UNSIGNED As String = "unsigned"

Private Const PART_BYTES As Long = 262144           ' read at a time (256 KB)
Private Const DEAD_MINUTES As Long = 15
Private Const MAX_BYTES As Double = 2147483647#     ' byte_size is a LONG, here and on the web

Private Const GENERIC_READ As Long = &H80000000
Private Const FILE_SHARE_ALL As Long = 7            ' read, write and delete: nobody is kept out while it is read
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_FLAG_SEQUENTIAL_SCAN As Long = &H8000000
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Private Const STAMP_KEPT As Long = 20               ' yyyy-mm-ddThh:mm:ssZ, what file_mtime holds

Private Type FILE_FACTS                             ' WIN32_FILE_ATTRIBUTE_DATA
    dwAttributes As Long
    createdLow As Long
    createdHigh As Long
    accessedLow As Long
    accessedHigh As Long
    writtenLow As Long
    writtenHigh As Long
    sizeHigh As Long
    sizeLow As Long
End Type

Private Type SYSTEM_TIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Private Declare PtrSafe Function GetFileAttributesExW Lib "kernel32" (ByVal lpFileName As LongPtr, _
    ByVal infoLevel As Long, ByRef facts As FILE_FACTS) As Long
Private Declare PtrSafe Function FileTimeToSystemTime Lib "kernel32" (ByRef fileTime As Any, ByRef sysTime As SYSTEM_TIME) As Long
Private Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, _
    ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, _
    ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByRef buffer As Any, _
    ByVal bytesToRead As Long, ByRef bytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

' The references to fill in (RefDocsFillStart) and where the fill is.
Private m_ids() As Long, m_vers() As Long, m_links() As String, m_check() As Boolean
Private m_count As Long, m_at As Long, m_running As Boolean
Private m_made As Long                              ' fingerprints made (or marked changed) by this fill
Private m_problem As String                         ' why the library can't keep any, or ""
Private m_saveFails As Long
Private m_say As String                             ' what the fill is on, for RefDocsFillText
Private m_yield As Boolean                          ' let the page show m_say before going on
Private m_asked As String                           ' the server or drive m_say has named
' The file being read.
Private m_file As LongPtr, m_hash As LongPtr
Private m_id As Long, m_ver As Long, m_link As String, m_size As Double, m_stamp As String, m_done As Double
Private m_part() As Byte
' This session: why a reference has none (ref_id -> reason), and the servers
' and drives that didn't answer (-> when) or did.
Private m_why As Object, m_dead As Object, m_alive As Object
' The file RefDocRecheck found changed.
Private m_newId As Long, m_newSha As String, m_newLink As String, m_newSize As Double, m_newStamp As String

' ---------------------------------------------------------------------------
' The table
' ---------------------------------------------------------------------------

' True when kit_reference_doc is linked to the library file in use (that
' the file still has the table is ReferencesStatus's check).
Public Function RefDocsLinked() As Boolean
    Dim p As String
    p = KitBackendPath(REF_DOC_TABLE)
    If Len(p) > 0 Then RefDocsLinked = (StrComp(p, ReferencesPath(), vbTextCompare) = 0)
End Function

' Link kit_reference_doc in the library file at path, making it when the file
' lacks it. Best effort, never raises: a file this PC can't change is used
' without fingerprints, and a link to another library's table never stays.
Public Function RefDocsLink(ByVal path As String) As Boolean
    Static logged As Boolean
    Dim db As DAO.Database, has As Boolean
    On Error GoTo Fail
    Set db = DBEngine.OpenDatabase(path, False, True)
    has = RefHasTable(db, REF_DOC_TABLE)
    db.Close
    Set db = Nothing
    If Not has Then
        Set db = DBEngine.OpenDatabase(path, False, False)
        On Error Resume Next                    ' another PC may be making it at this moment
        db.Execute "CREATE TABLE " & REF_DOC_TABLE & " (ref_id LONG CONSTRAINT pk_kit_reference_doc PRIMARY KEY, sha256 TEXT(64), " & _
            "byte_size LONG, doc_path TEXT(255), file_mtime TEXT(30), doc_state TEXT(16) NOT NULL, hashed_at DATETIME, " & _
            "checked_at DATETIME, doc_note TEXT(255))", dbFailOnError
        db.Execute "CREATE INDEX ix_kit_reference_doc_sha ON " & REF_DOC_TABLE & " (sha256)", dbFailOnError
        On Error GoTo Fail
        db.TableDefs.Refresh
        has = RefHasTable(db, REF_DOC_TABLE)
        db.Close
        Set db = Nothing
    End If
    If has Then
        KitLinkTables path, Array(REF_DOC_TABLE)
        RefDocsLink = True
        Exit Function
    End If
    GoTo Unlink
Fail:
    If Not logged Then LogError "modRefDocs.RefDocsLink", path
    logged = True
    Resume Unlink
Unlink:
    On Error Resume Next
    If Not db Is Nothing Then db.Close
    CurrentDb.TableDefs.Delete REF_DOC_TABLE
End Function

' kit_reference (r) with its publisher and edition (d) and, when the library
' keeps them, its fingerprint (p), for a FROM clause.
Public Function RefDocFromSql() As String
    RefDocFromSql = RefFromSql()
    If RefDocsLinked() Then RefDocFromSql = "(" & RefDocFromSql & ") LEFT JOIN " & REF_DOC_TABLE & " AS p ON r.ref_id = p.ref_id"
End Function

' True (in Access SQL, over RefDocFromSql) when the reference has a
' fingerprint taken at the link it has now.
Private Function HasPrintSql() As String
    HasPrintSql = "(Nz(p.sha256,'')<>'' AND Nz(p.doc_path,'')=Nz(r.doc_link,'') AND Not (Nz(r.doc_link,'') Like '*://*'))"
End Function

' The fingerprint as an Access SQL expression over RefDocFromSql: '' for none.
Public Function RefDocShaSql() As String
    If RefDocsLinked() Then RefDocShaSql = "IIf(" & HasPrintSql() & ",p.sha256,'')" Else RefDocShaSql = "''"
End Function

' The library page's Fingerprint column over RefDocFromSql: its first 8
' characters, Changed, None, Web link, or '' with no document.
Public Function RefDocListSql() As String
    RefDocListSql = "'None'"
    If RefDocsLinked() Then RefDocListSql = "IIf(" & HasPrintSql() & ",IIf(p.doc_state='" & REF_DOC_CHANGED & "','Changed',Left(p.sha256,8)),'None')"
    RefDocListSql = "IIf(Nz(r.doc_link,'')='','',IIf(r.doc_link Like '*://*','Web link'," & RefDocListSql & "))"
End Function

' ---------------------------------------------------------------------------
' Reading fingerprints
' ---------------------------------------------------------------------------

' True for a link that is a file path (a drive or a share), not a web
' address, a device or a stream (the web's Test-KitRefDocPath).
Public Function RefDocIsFile(ByVal link As String) As Boolean
    Dim rest As String
    rest = link
    If link Like "[A-Za-z]:\?*" Then
        rest = Mid$(link, 3)
    ElseIf Not link Like "\\?*\?*" Then
        Exit Function
    End If
    RefDocIsFile = (InStr(rest, ":") = 0 And Left$(link, 4) <> "\\?\" And Left$(link, 4) <> "\\.\")
End Function

' True for 64 characters 0-9 and a-f.
Public Function RefDocIsSha(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) <> 64 Then Exit Function
    For i = 1 To 64
        If InStr(1, "0123456789abcdef", Mid$(s, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next
    RefDocIsSha = True
End Function

' The fingerprint the library has for reference id at link, or "". state and
' note are its doc_state and doc_note.
Public Function RefDocSha(ByVal id As Long, ByVal link As String, Optional state As String, Optional note As String) As String
    Dim rs As DAO.Recordset
    state = "": note = ""
    If Not RefDocsLinked() Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT sha256, doc_path, doc_state, doc_note FROM " & REF_DOC_TABLE & " WHERE ref_id=" & id, dbOpenSnapshot)
    If Not rs.EOF Then
        If StrComp(Nz(rs!doc_path, ""), link, vbTextCompare) = 0 Then
            RefDocSha = LCase$(Nz(rs!sha256, ""))
            state = Nz(rs!doc_state, ""): note = Nz(rs!doc_note, "")
        End If
    End If
    rs.Close
End Function

' True when the file at link still has the size and time a fingerprint row
' (its byte_size and file_mtime) was taken at.
Public Function RefDocSameFile(ByVal link As String, ByVal byteSize As Variant, ByVal fileTime As Variant) As Boolean
    Dim size As Double, stamp As String
    If IsNull(byteSize) Or IsNull(fileTime) Then Exit Function
    If Len(LookAt(link, size, stamp)) > 0 Then Exit Function
    RefDocSameFile = (size = CDbl(byteSize) And Left$(stamp, STAMP_KEPT) = CStr(fileTime))
End Function

' One reference's fingerprint in words, for the library page: the whole
' SHA-256, or why there is none.
Public Function RefDocDetail(ByVal id As Long) As String
    Dim link As String, sha As String, state As String, note As String
    link = Nz(DLookup("doc_link", REF_TABLE, "ref_id=" & id), "")
    If Len(link) = 0 Then RefDocDetail = "No document is linked, so there is nothing to fingerprint.": Exit Function
    If Not RefDocIsFile(link) Then RefDocDetail = "A web link has no fingerprint. Only a file on a drive or share gets one.": Exit Function
    sha = RefDocSha(id, link, state, note)
    If Len(sha) > 0 Then
        RefDocDetail = "Fingerprint (SHA-256): " & sha
        If state <> REF_DOC_OK And Len(note) > 0 Then RefDocDetail = RefDocDetail & vbCrLf & note
        Exit Function
    End If
    If Len(m_problem) > 0 Then
        note = m_problem
    ElseIf Whys().Exists(id) Then
        note = Whys().Item(id)
    Else
        note = "It hasn't been made yet."
    End If
    RefDocDetail = "No fingerprint. " & note & vbCrLf & link
End Function

' ---------------------------------------------------------------------------
' Filling in the missing ones
' ---------------------------------------------------------------------------

' List the references that have a file link and no fingerprint for it, and
' get ready to make them (RefDocsFillStep). Returns how many. Called again
' before the end (after RefDocsFillPause), it starts on a new list and goes on
' counting what it made. Nothing to do, with the reason in RefDocsFillText, when nobody
' is signed in or the library can't keep fingerprints.
Public Function RefDocsFillStart() As Long
    Dim rs As DAO.Recordset, sql As String, link As String, pass As Long, home As String, near As Boolean
    CloseFile
    m_problem = "": m_saveFails = 0: m_say = "": m_asked = "": m_yield = False
    m_count = 0: m_at = 0
    If Not m_running Then m_made = 0
    If Not RefDocsLinked() Then
        m_problem = "This library file can't keep fingerprints: it can't be changed from this PC."
    ElseIf SignedInPersonID() = 0 Then
        m_problem = "Sign in to have missing fingerprints made."
    End If
    If Len(m_problem) > 0 Then RefDocsFillStop: Exit Function
    sql = "SELECT r.ref_id, r.row_version, r.doc_link, IIf(Nz(p.sha256,'')<>'' AND Nz(p.doc_path,'')=Nz(r.doc_link,''),1,0) AS has_print " & _
        "FROM " & REF_TABLE & " AS r LEFT JOIN " & REF_DOC_TABLE & " AS p ON r.ref_id = p.ref_id " & _
        "WHERE Nz(r.doc_link,'')<>'' AND (Nz(p.sha256,'')='' OR Nz(p.doc_path,'')<>Nz(r.doc_link,'') OR " & _
        "(p.hashed_at Is Null AND Nz(p.doc_state,'')<>'" & REF_DOC_CHANGED & "')) " & _
        "ORDER BY IIf(r.ref_status='" & REF_ACTIVE & "',0,1), r.ref_number, r.ref_id"
    Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)
    If Not rs.EOF Then
        rs.MoveLast
        ReDim m_ids(1 To rs.RecordCount): ReDim m_vers(1 To rs.RecordCount): ReDim m_links(1 To rs.RecordCount)
        ReDim m_check(1 To rs.RecordCount)
    End If
    ' First the files on servers and drives known to answer (the library's own, and
    ' those that did this session), then the others.
    home = RootOf(ReferencesPath())
    For pass = 1 To 2
        If rs.RecordCount > 0 Then rs.MoveFirst
        Do While Not rs.EOF
            link = Nz(rs!doc_link, "")
            If RefDocIsFile(link) Then
                near = (RootOf(link) = home) Or Alive().Exists(RootOf(link))
                If near = (pass = 1) Then
                    m_count = m_count + 1
                    m_ids(m_count) = rs!ref_id: m_vers(m_count) = Nz(rs!row_version, 0): m_links(m_count) = link
                    m_check(m_count) = (rs!has_print = 1)
                End If
            End If
            rs.MoveNext
        Loop
    Next
    rs.Close
    m_running = (m_count > 0)
    RefDocsFillStart = m_count
End Function

' How many are still to do (the one being read counts).
Public Function RefDocsFillLeft() As Long
    If Not m_running Then Exit Function
    RefDocsFillLeft = m_count - m_at + IIf(m_file <> 0, 1, 0)
End Function

' How many of those have no fingerprint at all (the others have one from an
' import, still to be compared with its file).
Public Function RefDocsFillBlank() As Long
    Dim i As Long
    If Not m_running Then Exit Function
    For i = m_at + IIf(m_file <> 0, 0, 1) To m_count
        If Not m_check(i) Then RefDocsFillBlank = RefDocsFillBlank + 1
    Next
End Function

' Let go of the file being read, to read it again from its start later:
' another window opens over the page, which may be for long.
Public Sub RefDocsFillPause()
    If m_file <> 0 Then m_at = m_at - 1
    CloseFile
End Sub

' How many references' fingerprints this fill has made or marked changed (what
' the page's list shows is out of date when it isn't 0).
Public Function RefDocsFillMade() As Long
    RefDocsFillMade = m_made
End Function

' Go on for about ms milliseconds. True while there is more to do.
Public Function RefDocsFillStep(ByVal ms As Long) As Boolean
    Dim began As Double, spent As Double
    If Not m_running Then Exit Function
    On Error GoTo Fail
    began = Timer
    Do
        m_yield = False
        If m_file <> 0 Then
            ReadOn
        ElseIf m_at >= m_count Then
            RefDocsFillStop
            Exit Function
        Else
            NextFile
        End If
        If Len(m_problem) > 0 Then RefDocsFillStop: Exit Function
        spent = Timer - began
        If spent < 0 Then spent = spent + 86400#    ' past midnight
    Loop Until m_yield Or spent * 1000 >= ms
    RefDocsFillStep = True
    Exit Function
Fail:
    ' One bad file never stops the others.
    LogError "modRefDocs.RefDocsFillStep", "reference " & m_id
    Whys().Item(m_id) = "Something went wrong while it was read. The error log has the details."
    CloseFile
    m_saveFails = m_saveFails + 1
    If m_saveFails >= 3 Then m_problem = "Making them stopped after several errors. The error log has the details.": RefDocsFillStop: Exit Function
    RefDocsFillStep = True
End Function

' Stop: close the file being read. What was made stays.
Public Sub RefDocsFillStop()
    CloseFile
    m_running = False
    m_say = ""
End Sub

' Where the fill is, or how the library stands, in a line for the page.
Public Function RefDocsFillText() As String
    Dim rs As DAO.Recordset, files As Long, without As Long, hidden As Long, changed As Long, s As String
    If m_running Then
        s = IIf(RefDocsFillBlank() > 0, "Making fingerprints of linked documents: ", "Comparing imported fingerprints with their files: ") & _
            RefDocsFillLeft() & " to go"
        If Len(m_say) > 0 Then s = s & ". " & m_say
        If m_file <> 0 And m_size > 0 Then s = s & " (" & Format$(m_done / m_size, "0%") & ")"
        RefDocsFillText = s
        Exit Function
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT r.doc_link, r.ref_status, " & RefDocListSql() & " AS doc_print FROM " & RefDocFromSql() & _
        " WHERE Nz(r.doc_link,'')<>''", dbOpenSnapshot)
    Do While Not rs.EOF
        If RefDocIsFile(rs!doc_link) Then
            files = files + 1
            If rs!doc_print = "None" Then
                without = without + 1
                If Nz(rs!ref_status, REF_ACTIVE) <> REF_ACTIVE Then hidden = hidden + 1
            ElseIf rs!doc_print = "Changed" Then
                changed = changed + 1
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
    If files = 0 Then Exit Function
    If without = 0 Then
        s = IIf(files = 1, "The linked document has a fingerprint.", "All " & files & " linked documents have a fingerprint.")
    Else
        s = without & " of " & files & " linked documents " & IIf(without = 1, "has", "have") & " no fingerprint. "
        If Len(m_problem) > 0 Then
            s = s & m_problem
        ElseIf hidden = without Then
            s = s & "Tick Show retired and select one to see why."
        Else
            s = s & "Select one to see why."
        End If
    End If
    If changed > 0 Then s = s & " " & changed & IIf(changed = 1, " is", " are") & " marked Changed."
    RefDocsFillText = s
End Function

' Open the next file, or note why it can't be read.
Private Sub NextFile()
    Dim root As String, why As String
    root = RootOf(m_links(m_at + 1))
    ' Windows can wait a long time for a server that is off: name it first,
    ' and let the page show that.
    If Not Alive().Exists(root) And Not IsDead(root) And m_asked <> root Then
        m_say = "Checking " & root: m_asked = root: m_yield = True
        Exit Sub
    End If
    m_at = m_at + 1
    m_id = m_ids(m_at): m_ver = m_vers(m_at): m_link = m_links(m_at)
    If Whys().Exists(m_id) Then Whys().Remove m_id
    m_say = Mid$(m_link, InStrRev(m_link, "\") + 1)
    why = LookAt(m_link, m_size, m_stamp)
    If Len(why) = 0 Then why = OpenFile(m_link, m_file)
    If Len(why) > 0 Then Whys().Item(m_id) = why: Exit Sub
    m_done = 0
    m_hash = Sha256Start()
End Sub

' Read the next part of the open file; at its end, keep the fingerprint.
Private Sub ReadOn()
    Dim got As Long, why As String, sha As String
    why = ReadPart(m_file, m_hash, got)
    If Len(why) > 0 Then
        Whys().Item(m_id) = why
        CloseFile
        Exit Sub
    End If
    m_done = m_done + got
    If got > 0 Then Exit Sub
    sha = Sha256Finish(m_hash)
    CloseFile
    If Not StillAsItWas(m_link, m_size, m_stamp) Then
        Whys().Item(m_id) = "The file was changed while it was being read. The next opening tries again."
        Exit Sub
    End If
    Select Case KeepPrint(m_id, m_ver, m_link, sha, m_size, m_stamp, 0)
        Case 1, 3: m_made = m_made + 1
        Case -1: Whys().Item(m_id) = "It couldn't be saved in the library. The next opening tries again."
    End Select
End Sub

' Close the file being read and drop its hash.
Private Sub CloseFile()
    Dim h As LongPtr
    h = m_file: m_file = 0                      ' never closed twice
    If h <> 0 Then CloseHandle h
    h = m_hash: m_hash = 0
    If h <> 0 Then Sha256Drop h
End Sub

' Save a fingerprint for reference id, whose row_version was ver and link was
' link when its file was read. why: 0 the page's fill (only where one is
' missing), 1 an editor's recheck (a file that differs is marked changed),
' 2 an editor accepts the file as it is. Returns 1 (saved), 2 (the library
' has the same one), 3 (the file differs: marked changed), 0 (nothing to do:
' the reference was changed, or someone else saved one first) or -1 (it
' couldn't be saved; after three in a row the fill gives up, m_problem).
Private Function KeepPrint(ByVal id As Long, ByVal ver As Long, ByVal link As String, ByVal sha As String, _
        ByVal size As Double, ByVal stamp As String, ByVal why As Long) As Long
    Dim ws As DAO.Workspace, db As DAO.Database, rs As DAO.Recordset, inTrans As Boolean, same As Boolean
    Dim held As String, old As String, what As String, n As Long, d As String
    On Error GoTo Fail
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    ws.BeginTrans: inTrans = True
    Set rs = db.OpenRecordset("SELECT row_version, doc_link FROM " & REF_TABLE & " WHERE ref_id=" & id, dbOpenSnapshot)
    If Not rs.EOF Then same = (Nz(rs!row_version, 0) = ver And StrComp(Nz(rs!doc_link, ""), link, vbTextCompare) = 0)
    rs.Close
    If Not same Then ws.Rollback: Exit Function
    Set rs = db.OpenRecordset("SELECT * FROM " & REF_DOC_TABLE & " WHERE ref_id=" & id, dbOpenDynaset)
    If Not rs.EOF Then
        held = LCase$(Nz(rs!sha256, ""))
        If StrComp(Nz(rs!doc_path, ""), link, vbTextCompare) <> 0 Then old = held: held = ""
    End If
    If why = 0 And Len(held) > 0 Then
        ' Made, or marked, by someone else since the list was read.
        If Not IsNull(rs!hashed_at) Or Nz(rs!doc_state, "") = REF_DOC_CHANGED Then rs.Close: ws.Rollback: Exit Function
    End If
    If Len(held) > 0 And held <> sha And why <> 2 Then
        rs.Edit
        rs!doc_state = REF_DOC_CHANGED: rs!checked_at = Now()
        rs!doc_note = "The file at the link is not the one with this fingerprint (its own starts " & Left$(sha, 12) & _
            "). A Library editor can open the reference and choose Save to use the file as it is now, or link the right file."
        rs.Update
        RefAudit db, id, "Fingerprint", "The file differs from the fingerprint kept: " & Left$(held, 12) & "..., the file's is " & Left$(sha, 12) & "...", RefUiAppCode()
        KeepPrint = 3
    Else
        If rs.EOF Then rs.AddNew: rs!ref_id = id Else rs.Edit
        If held <> sha Or IsNull(rs!hashed_at) Then rs!hashed_at = Now()
        rs!sha256 = sha: rs!byte_size = CLng(size): rs!doc_path = link: rs!file_mtime = Left$(stamp, STAMP_KEPT)
        rs!doc_state = REF_DOC_OK: rs!checked_at = Now(): rs!doc_note = Null
        rs.Update
        If held = sha Then
            KeepPrint = 2
        Else
            If Len(held) > 0 Then what = "Fingerprint taken again (was " & Left$(held, 12) & "...)" Else what = "Fingerprint taken"
            If Len(old) > 0 Then what = what & " (at the old link: " & Left$(old, 12) & "...)"
            RefAudit db, id, "Fingerprint", what & ": SHA-256 " & Left$(sha, 12) & "..., " & size & " bytes, " & Mid$(link, InStrRev(link, "\") + 1) & ".", RefUiAppCode()
            KeepPrint = 1
        End If
    End If
    rs.Close
    ws.CommitTrans: inTrans = False
    m_saveFails = 0
    Exit Function
Fail:
    ' Undone first: an entry logged inside the transaction would go with it.
    If inTrans Then RefRollback ws
    n = Err.Number: d = Err.Description
    ' 3022: another PC added the row at the same moment, which is as good.
    ' 3186 to 3188, 3197, 3218, 3260: someone has the row; the next opening tries again.
    Select Case n
        Case 3022, 3186, 3187, 3188, 3197, 3218, 3260
        Case Else
            m_saveFails = m_saveFails + 1
            If m_saveFails = 1 Then LogError "modRefDocs.KeepPrint", "reference " & id
    End Select
    If n = 3022 Then Exit Function
    KeepPrint = -1
    If n = 3027 Or n = 3050 Or n = 3051 Or n = 3073 Or m_saveFails >= 3 Then m_problem = "They can't be saved in the library from this PC: " & d
End Function

' ---------------------------------------------------------------------------
' An editor's save, and an import
' ---------------------------------------------------------------------------

' After an editor saved reference id: True when the file at its link is no
' longer the one its fingerprint was taken from (it is marked changed), so
' the page can ask whether to use the file as it is now (RefDocAccept). A
' file whose size and time are the same isn't read; one that can't be read
' leaves everything as it was. Library editors only.
Public Function RefDocRecheck(ByVal id As Long) As Boolean
    Dim rs As DAO.Recordset, link As String, sha As String, state As String, size As Double, stamp As String
    Dim h As LongPtr, hash As LongPtr, got As Long, why As String, ver As Long, busy As Boolean
    m_newId = 0
    On Error GoTo Fail
    If Not RefDocsLinked() Or Not RefIsEditor() Then Exit Function
    link = Nz(DLookup("doc_link", REF_TABLE, "ref_id=" & id), "")
    ver = RefVersion(id)
    If Not RefDocIsFile(link) Then Exit Function
    If Len(RefDocSha(id, link, state)) = 0 Then Exit Function           ' none yet: the library page makes it
    KitBusy "Checking the document...": busy = True
    If Len(LookAt(link, size, stamp)) > 0 Then GoTo Done
    Set rs = CurrentDb.OpenRecordset("SELECT byte_size, file_mtime FROM " & REF_DOC_TABLE & " WHERE ref_id=" & id, dbOpenSnapshot)
    If Not rs.EOF And state = REF_DOC_OK Then
        If Nz(rs!byte_size, -1) = size And Nz(rs!file_mtime, "") = Left$(stamp, STAMP_KEPT) Then rs.Close: GoTo Done
    End If
    rs.Close
    If Len(OpenFile(link, h)) > 0 Then GoTo Done
    hash = Sha256Start()
    Do
        why = ReadPart(h, hash, got)
    Loop Until Len(why) > 0 Or got = 0
    If Len(why) = 0 Then sha = Sha256Finish(hash)
    If Len(sha) = 0 Or Not StillAsItWas(link, size, stamp) Then GoTo Done
    If KeepPrint(id, ver, link, sha, size, stamp, 1) = 3 Then
        m_newId = id: m_newSha = sha: m_newLink = link: m_newSize = size: m_newStamp = stamp
        RefDocRecheck = True
    End If
Done:
    On Error Resume Next
    If h <> 0 Then CloseHandle h
    If hash <> 0 Then Sha256Drop hash
    If busy Then KitBusyEnd
    Exit Function
Fail:
    LogError "modRefDocs.RefDocRecheck", "reference " & id
    Resume Done
End Function

' Use the file RefDocRecheck just found changed as reference id's document:
' its fingerprint replaces the one kept (History has the old one). False
' when the file or the reference changed again, or it couldn't be saved.
Public Function RefDocAccept(ByVal id As Long) As Boolean
    Dim did As Long
    If id = 0 Or m_newId <> id Or Not RefIsEditor() Then Exit Function
    If StillAsItWas(m_newLink, m_newSize, m_newStamp) Then did = KeepPrint(id, RefVersion(id), m_newLink, m_newSha, m_newSize, m_newStamp, 2)
    RefDocAccept = (did = 1 Or did = 2)         ' 2: someone else accepted the same file first
    m_newId = 0
End Function

' Keep the hash an import's sheet gave for reference id's document at link,
' in the import's transaction, unless the library has one for that link. The
' library page compares it with the file.
Public Sub RefDocExpect(db As DAO.Database, ByVal id As Long, ByVal link As String, ByVal sha As String)
    Dim rs As DAO.Recordset
    Set rs = db.OpenRecordset("SELECT * FROM " & REF_DOC_TABLE & " WHERE ref_id=" & id, dbOpenDynaset)
    If rs.EOF Then
        rs.AddNew
        rs!ref_id = id
    ElseIf Len(Nz(rs!sha256, "")) > 0 And StrComp(Nz(rs!doc_path, ""), link, vbTextCompare) = 0 Then
        rs.Close
        Exit Sub
    Else
        rs.Edit
    End If
    rs!sha256 = LCase$(sha): rs!byte_size = Null: rs!doc_path = link: rs!file_mtime = Null
    rs!doc_state = REF_DOC_UNSIGNED: rs!hashed_at = Null: rs!checked_at = Null
    rs!doc_note = "From an import. It hasn't been compared with the file yet."
    rs.Update
    rs.Close
End Sub

' ---------------------------------------------------------------------------
' Files
' ---------------------------------------------------------------------------

' The size of the file at path and when it was last changed (stamp). The
' library keeps the first STAMP_KEPT characters, the UTC time to the second as
' the web writes it; the exact time follows, for StillAsItWas. Returns "" or
' why the file can't be fingerprinted.
Private Function LookAt(ByVal path As String, size As Double, stamp As String) As String
    Dim facts As FILE_FACTS, t As SYSTEM_TIME, root As String, e As Long
    size = 0: stamp = ""
    root = RootOf(path)
    If IsDead(root) Then LookAt = NoAnswer(root): Exit Function
    If GetFileAttributesExW(StrPtr(path), 0, facts) = 0 Then
        e = Err.LastDllError
        LookAt = WhyNot(e, root)
        Exit Function
    End If
    Alive().Item(root) = True
    If (facts.dwAttributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
        LookAt = "The link is a folder, not a file."
        Exit Function
    End If
    size = Unsigned(facts.sizeHigh) * 4294967296# + Unsigned(facts.sizeLow)
    If size = 0 Then LookAt = "The file is empty.": Exit Function
    If size > MAX_BYTES Then LookAt = "The file is larger than 2 GB.": Exit Function
    If FileTimeToSystemTime(facts.writtenLow, t) <> 0 Then
        stamp = Format$(t.wYear, "0000") & "-" & Format$(t.wMonth, "00") & "-" & Format$(t.wDay, "00") & "T" & _
            Format$(t.wHour, "00") & ":" & Format$(t.wMinute, "00") & ":" & Format$(t.wSecond, "00") & "Z " & _
            Hex$(facts.writtenHigh) & "." & Hex$(facts.writtenLow)
    End If
End Function

' True when the file at path has the size and the exact time it had.
Private Function StillAsItWas(ByVal path As String, ByVal size As Double, ByVal stamp As String) As Boolean
    Dim s As Double, t As String
    If Len(LookAt(path, s, t)) = 0 Then StillAsItWas = (s = size And t = stamp)
End Function

' Open path for reading into h. Returns "" or why it can't be.
Private Function OpenFile(ByVal path As String, h As LongPtr) As String
    Dim e As Long
    h = CreateFileW(StrPtr(path), GENERIC_READ, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_SEQUENTIAL_SCAN, 0)
    If h = -1 Then                              ' INVALID_HANDLE_VALUE
        e = Err.LastDllError
        h = 0
        OpenFile = WhyNot(e, RootOf(path))
    End If
End Function

' Read the next part of file h into hash. got is its length, 0 at the end.
' Returns "" or why it couldn't be read.
Private Function ReadPart(ByVal h As LongPtr, ByVal hash As LongPtr, got As Long) As String
    Dim e As Long
    ReDim m_part(0 To PART_BYTES - 1)
    got = 0
    If ReadFile(h, m_part(0), PART_BYTES, got, 0) = 0 Then
        e = Err.LastDllError
        ReadPart = WhyNot(e, "")
    ElseIf got > 0 Then
        Sha256Add hash, m_part, got
    End If
End Function

' A Windows error in words. root is the file's server and share, or drive,
' noted as not answering when that is what the error says.
Private Function WhyNot(ByVal e As Long, ByVal root As String) As String
    Dim facts As FILE_FACTS
    ' Path not found: also what a drive letter this PC doesn't have gives.
    If e = 3 And root Like "[A-Z]:" Then
        If GetFileAttributesExW(StrPtr(root & "\"), 0, facts) = 0 Then e = 53
    End If
    If Len(root) > 0 And (e = 2 Or e = 3 Or e = 5) Then Alive().Item(root) = True       ' it answered
    Select Case e
        Case 2, 3, 123
            WhyNot = "The file isn't at its link."
        Case 5, 65, 86, 1326
            WhyNot = "This Windows account isn't allowed to read the file."
        Case 32, 33
            WhyNot = "Another program has the file locked. The next opening tries again."
        Case 15, 21, 51, 53, 54, 55, 58, 59, 64, 67, 121, 1203, 1219, 1222, 1225, 1231, 1232, 1234, 1236, 1240
            If Len(root) > 0 Then
                Dead().Item(root) = Now()
                If Alive().Exists(root) Then Alive().Remove root
                WhyNot = NoAnswer(root)
            Else
                WhyNot = "The connection to the file was lost while it was read. The next opening tries again."
            End If
        Case Else
            WhyNot = "Windows couldn't read the file (error " & e & ")."
    End Select
End Function

Private Function NoAnswer(ByVal root As String) As String
    NoAnswer = "This PC can't reach " & root & "."
End Function

' The server and share of a path (\\SERVER\SHARE), or its drive (S:), in capitals.
Private Function RootOf(ByVal path As String) As String
    Dim i As Long
    If Left$(path, 2) = "\\" Then
        i = InStr(3, path, "\")
        If i > 0 Then i = InStr(i + 1, path, "\")
        If i > 0 Then RootOf = UCase$(Left$(path, i - 1)) Else RootOf = UCase$(path)
    Else
        RootOf = UCase$(Left$(path, 2))
    End If
End Function

' True for a server or drive that didn't answer in the last DEAD_MINUTES.
Private Function IsDead(ByVal root As String) As Boolean
    If Not Dead().Exists(root) Then Exit Function
    If DateDiff("n", Dead().Item(root), Now()) < DEAD_MINUTES Then IsDead = True Else Dead().Remove root
End Function

Private Function Whys() As Object
    If m_why Is Nothing Then Set m_why = CreateObject("Scripting.Dictionary")
    Set Whys = m_why
End Function

Private Function Dead() As Object
    If m_dead Is Nothing Then Set m_dead = CreateObject("Scripting.Dictionary")
    Set Dead = m_dead
End Function

Private Function Alive() As Object
    If m_alive Is Nothing Then Set m_alive = CreateObject("Scripting.Dictionary")
    Set Alive = m_alive
End Function

' A 32-bit unsigned number VBA holds as a Long.
Private Function Unsigned(ByVal n As Long) As Double
    If n < 0 Then Unsigned = n + 4294967296# Else Unsigned = n
End Function
