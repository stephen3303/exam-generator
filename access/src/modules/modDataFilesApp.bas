Option Compare Database
Option Explicit

' Exam Generator (Access edition) - what the Data files page (modDataFiles)
' asks the app: the files Exam Generator uses, who may change each, and what
' makes a file the right one.
'
'   data        the data file: every linked table but the kit's (kit_...)
'   personnel   the shared Personnel file people sign in from
'   library     the shared Reference library, when this build has it (the
'               kit's modReferences). Its procedures are called by name, so
'               this module also compiles in a build without it
'
' Who may change them. Everyone sees the page, and only a Personnel admin may
' pick another file. The links are in each copy, so the admin signs in on that
' computer to do it (My settings' Sign out), which takes an app password and a
' role in the data file linked now. A file that isn't there any more
' doesn't wait for one: the app asks whoever opens it for the file as it
' starts (modSignIn.AppStartUp), without coming through here. As for the error
' log, this keeps people from mistakes: who can open the files' folders is
' decided by the share's permissions.
'
' The three belong together: roles go by the Personnel file's person numbers,
' and references by the library's. So choosing a data file takes the
' Personnel file and library that go with it (FilesWith): the ones this copy
' last opened it with (KNOWN_PROP), or else, as for a new copy of the app, the
' Personnel file in its usual place (a Personnel folder beside the data file's
' folder) and the library beside that. When neither tells, the admin may go
' on, with a warning: with another site's Personnel file, people would get
' whichever roles their number has there. When this copy knows which one it was
' and that can't be opened now, they may not.
'
' Depends on: modAdmin, modDataFiles, modErrors, modGlobals, modSignIn; the kit's
' modKitBackend, modKitUser, modPersonnel.

Private Const LIB_TABLE As String = "kit_reference"            ' modReferences.REF_TABLE
Private Const LIB_PRINTS As String = "kit_reference_doc"       ' modRefDocs.REF_DOC_TABLE
Private Const LIB_FILE As String = "References_be.accdb"       ' modReferences.REF_FILE
Private Const KNOWN_PROP As String = "DataFilesKnown"          ' a property of this front end: "data file|Personnel file|library" lines
Private Const KNOWN_MAX As Long = 10
Private Const WEB_KEY As String = "EgRolesVersion"             ' tblSettings row the web edition adds once it has a file

Public Function DataFilesList() As Variant
    Dim d As String, p As String
    d = "data|" & APP_NAME & " data file|tblSettings|Questions, exams, approvals, roles, settings and help."
    p = "personnel|Personnel file|" & PERSON_TABLE & "|The people who can sign in, shared with the other apps."
    If HasLibrary() Then
        DataFilesList = Array(d, p, "library|Reference library|" & LIB_TABLE & "|The publications questions cite, shared with the other apps.")
    Else
        DataFilesList = Array(d, p)
    End If
End Function

' True when this build has the kit's Reference library.
Private Function HasLibrary() As Boolean
    Dim m As Object
    For Each m In CurrentProject.AllModules
        If m.Name = "modReferences" Then HasLibrary = True: Exit Function
    Next
End Function

Public Function DataFileWho(ByVal key As String) As String
    If Not DataLinked() Then
        DataFileWho = "This copy was built without a data file, so it has no files to change."
    ElseIf DataFileState("personnel") <> "ok" Then
        DataFileWho = "The Personnel file can't be opened, so " & APP_NAME & " can't check who may change this. Close " & APP_NAME & _
            " and open it again: it helps you find the Personnel file as it starts."
    ElseIf Not PersonnelIsAdminNow() Then
        DataFileWho = "Only a Personnel admin can change this file. Ask one" & PersonnelAdminNames() & " to do it on this computer. " & _
            "If they have a role in this data file and an app password, Sign out on My settings lets them sign in here."
        If key = "data" And DataFileState("data") = "ok" Then
            DataFileWho = DataFileWho & vbCrLf & vbCrLf & "If the data file has moved, tell them that this copy still opens the old one. " & _
                "Once that is taken away, " & APP_NAME & " asks you for the new one as it starts."
        ElseIf key = "data" Then
            DataFileWho = DataFileWho & vbCrLf & vbCrLf & "It can't be opened now. If it has moved, close " & APP_NAME & " and open it " & _
                "again: it asks you for the new one as it starts."
        End If
    End If
End Function

Public Function DataFileFacts(ByVal key As String) As String
    If key = "data" Then DataFileFacts = "Data version " & Nz(DLookup("SettingValue", "tblSettings", "SettingKey='SchemaVersion'"), "not recorded") & "."
End Function

' ---------------------------------------------------------------------------
' Is it the right file
' ---------------------------------------------------------------------------

Public Function DataFileProblem(ByVal key As String, ByVal path As String) As String
    DataFileProblem = DataFileBroken(key, path)
    If Len(DataFileProblem) = 0 And key = "data" Then DataFileProblem = PeopleProblem(path)
End Function

Public Function DataFileBroken(ByVal key As String, ByVal path As String) As String
    DataFileBroken = PathProblem(path)
    If Len(DataFileBroken) > 0 Then Exit Function
    Select Case key
        Case "data": DataFileBroken = DataProblem(path)
        Case "personnel": DataFileBroken = PersonnelFileProblem(path)
        Case "library": DataFileBroken = LibraryProblem(path)
    End Select
End Function

' Why the signed-in person can't use the good data file at path: its Personnel
' file is known and can't be opened, or they have no access there. The second
' comes up as the app starts too, but an older file would be updated by then;
' so when the Personnel file changes with it, only an older one is checked
' here, where who they will be has to be worked out (PersonIn).
Private Function PeopleProblem(ByVal path As String) As String
    Dim pe As String, lib As String, db As DAO.Database, other As Boolean, id As Long, admin As Boolean, why As String
    If FilesWith(path, pe, lib) Then
        other = (StrComp(pe, PersonnelPath(), vbTextCompare) <> 0)
    ElseIf Len(pe) > 0 Then
        PeopleProblem = "This copy last used that data file with the Personnel file below, and it can't be opened now. With another " & _
            "one, people could get each other's roles." & vbCrLf & pe & vbCrLf & "Try again when it can be reached. If it has moved for " & _
            "good, get a fresh copy of " & APP_NAME & " from your administrator."
        Exit Function
    End If
    Set db = DBEngine.OpenDatabase(path, False, True)
    If other And Val(SettingIn(db, "SchemaVersion")) >= DATA_VERSION Then db.Close: Exit Function
    If other Then
        id = PersonIn(pe, admin, why)
    Else
        id = SignedInPersonID(): admin = PersonnelIsAdminNow()
    End If
    If Len(why) = 0 And Not HasAccess(db, id, admin) Then
        why = "You don't have access in that data file. Ask its " & APP_NAME & " admin to add you first."
    End If
    db.Close
    PeopleProblem = why
End Function

' Whether person id could open the app on open data file db, by the rules of
' modSignIn.LoadRoles: active there, and an admin or with a role; or a
' Personnel admin (admin), when the file is new and has nobody yet.
' Errors: the engine's.
Private Function HasAccess(db As DAO.Database, ByVal id As Long, ByVal admin As Boolean) As Boolean
    Dim rs As DAO.Recordset, none As Boolean
    Set rs = db.OpenRecordset("SELECT TOP 1 PersonID FROM tblPeople", dbOpenSnapshot)
    none = rs.EOF
    rs.Close
    If none Then
        HasAccess = (admin And SettingIn(db, SET_ADMIN_BOOTSTRAPPED) <> "1")
        Exit Function
    End If
    Set rs = db.OpenRecordset("SELECT PersonID FROM tblPeople WHERE IsActive AND PersonID=" & id & _
        " AND (IsAdmin OR PersonID IN (SELECT PersonID FROM tblPersonRoles))", dbOpenSnapshot)
    HasAccess = Not rs.EOF
    rs.Close
End Function

' The person_id the signed-in person has in the Personnel file pe, where they
' would sign in again as they did here: by Windows account (as the kit's
' PersonnelWindowsPersonId finds it), or by sign-in name. 0 when they aren't
' in it, are turned off or can't open this app.
'   admin   set to whether they are a Personnel admin there
'   why     set to why they couldn't sign in there with a password: the app
'           wouldn't show the sign-in screen (OwnerPasswordText)
' Errors: the engine's.
Private Function PersonIn(ByVal pe As String, ByRef admin As Boolean, ByRef why As String) As Long
    Dim db As DAO.Database, rs As DAO.Recordset, own As String, crit As String
    own = "(p.windows_sid=" & Q(WinSid()) & " OR (p.windows_sid Is Null AND p.windows_account=" & Q(WinAccount()) & "))"
    Set db = DBEngine.OpenDatabase(pe, False, True, ";PWD=" & PersonnelKeyFor(pe))
    If SignedInByWindows() Then
        crit = own
    Else
        crit = "p.username=" & Q(DLookup("username", PERSON_TABLE, "person_id=" & SignedInPersonID()))
        Set rs = db.OpenRecordset("SELECT p.is_active, p.password_hash FROM " & PERSON_TABLE & " AS p WHERE " & own & _
            " ORDER BY p.windows_sid DESC", dbOpenSnapshot)     ' the account's own SID before one with none saved
        If Not rs.EOF Then
            If rs!is_active And Len(Nz(rs!password_hash, "")) = 0 Then why = OwnerPasswordText()
        End If
        rs.Close
    End If
    Set rs = db.OpenRecordset("SELECT p.person_id, p.is_admin FROM " & PERSON_TABLE & " AS p INNER JOIN " & PERSON_APP_TABLE & _
        " AS a ON p.person_id = a.person_id WHERE " & crit & " AND p.is_active AND a.is_active AND a.app_code=" & Q(APP_CODE) & _
        " ORDER BY p.windows_sid DESC", dbOpenSnapshot)
    If Not rs.EOF Then PersonIn = rs!person_id: admin = Nz(rs!is_admin, False)
    rs.Close
    db.Close
End Function

' KitCheckBackendPath's refusal in its own words, or "".
Private Function PathProblem(ByVal path As String) As String
    On Error GoTo Refused
    KitCheckBackendPath path
    Exit Function
Refused:
    If Err.Number <> 5 Then RaiseAgain "modDataFilesApp.PathProblem", path
    PathProblem = Err.Description
End Function

Private Function DataProblem(ByVal path As String) As String
    Dim db As DAO.Database, n As Long, d As String, src As String
    On Error Resume Next
    Set db = DBEngine.OpenDatabase(path, False, False)      ' shared, as the links open it
    On Error GoTo Fail
    If db Is Nothing Then
        DataProblem = "That file can't be opened as an " & APP_NAME & " data file. It may be another app's file with a password, " & _
            "damaged, or open on a computer that has locked it."
        Exit Function
    End If
    DataProblem = DataProblemIn(db)
    db.Close
    Exit Function
Fail:
    n = Err.Number: d = Err.Description: src = Err.Source
    On Error Resume Next
    db.Close
    On Error GoTo 0
    Err.Number = n: Err.Description = d: Err.Source = src
    RaiseAgain "modDataFilesApp.DataProblem", path
End Function

' Why open file db can't be this copy's data file: tables missing, read only,
' a newer data version, or taken over by the web edition, whose roles and
' approval steps this edition doesn't have (README).
Private Function DataProblemIn(db As DAO.Database) As String
    Dim have As Object, td As DAO.TableDef, nm As Variant, n As Long, missing As String, v As Long
    Set have = CreateObject("Scripting.Dictionary")
    have.CompareMode = 1
    For Each td In db.TableDefs
        have(td.Name) = True
    Next
    For Each nm In KitLinkedTables()
        If IsDataTable(CStr(nm)) And Not have.Exists(CStr(nm)) Then
            n = n + 1
            If n <= 3 Then missing = missing & IIf(n > 1, ", ", "") & nm
        End If
    Next
    If n > 0 Then
        DataProblemIn = "That isn't an " & APP_NAME & " data file this copy can use: it has no " & missing & _
            IIf(n > 3, " or " & n - 3 & " more of its tables", IIf(n = 1, " table", " tables")) & "."
        Exit Function
    End If
    If Not db.Updatable Then
        DataProblemIn = "That file can only be read from this computer, so " & APP_NAME & " couldn't save anything in it."
        Exit Function
    End If
    If Len(SettingIn(db, WEB_KEY)) > 0 Then
        DataProblemIn = "The web edition of " & APP_NAME & " has taken over that data file and changed its roles, so this edition can't use it."
        Exit Function
    End If
    v = Val(SettingIn(db, "SchemaVersion"))
    If v = 0 Then
        DataProblemIn = "That data file doesn't record its data version, so " & APP_NAME & " can't tell whether it fits this copy."
    ElseIf v > DATA_VERSION Then
        DataProblemIn = "That data file has been updated for a newer version of " & APP_NAME & " (data version " & v & _
            "; this copy supports version " & DATA_VERSION & "). Get the current copy of " & APP_NAME & " to use it."
    End If
End Function

' A tblSettings value in open file db, "" when there is no such row.
Private Function SettingIn(db As DAO.Database, ByVal key As String) As String
    Dim rs As DAO.Recordset
    Set rs = db.OpenRecordset("SELECT SettingValue FROM tblSettings WHERE SettingKey=" & Q(key), dbOpenSnapshot)
    If Not rs.EOF Then SettingIn = Nz(rs!SettingValue, "")
    rs.Close
End Function

' True for a table of the data file; the kit's own (kit_person, kit_reference)
' are in the shared files.
Private Function IsDataTable(ByVal nm As String) As Boolean
    IsDataTable = (Left$(nm, 4) <> "kit_")
End Function

' ---------------------------------------------------------------------------
' What a change brings with it
' ---------------------------------------------------------------------------

Public Function DataFileNotes(ByVal key As String, ByVal path As String) As String
    Dim v As Long, db As DAO.Database, s As String, pe As String, lib As String, libMoves As Boolean
    Select Case key
        Case "data"
            Set db = DBEngine.OpenDatabase(path, False, True)
            v = Val(SettingIn(db, "SchemaVersion"))
            db.Close
            If v < DATA_VERSION Then
                s = "It is from an older version of " & APP_NAME & " (data version " & v & "). " & APP_NAME & " will back it up and " & _
                    "update it to version " & DATA_VERSION & ". Older copies of " & APP_NAME & " can't open it after that."
            End If
            If Not FilesWith(path, pe, lib) Then
                s = s & IIf(Len(s) > 0, vbCrLf & vbCrLf, "") & "There is no Personnel file kept with it, so people still sign in from:" & _
                    vbCrLf & PersonnelPath() & vbCrLf & "Go on only if the data file was set up with that one. Otherwise people get " & _
                    "each other's roles."
            End If
        Case "personnel"
            If Not SamePeople(path) Then
                s = "It isn't a copy of the Personnel file used now: it lists different people. Roles go by each person's " & _
                    "number in the Personnel file, so people would get each other's roles, unless the data file was set up with this one."
            End If
            libMoves = LibraryChanges(path)
        Case "library"
            libMoves = True
    End Select
    If libMoves Then
        s = s & IIf(Len(s) > 0, vbCrLf & vbCrLf, "") & "Each copy matches the references in the shared data file to its own library as it " & _
            "starts, so make this change on every copy that uses the data file."
    End If
    DataFileNotes = s
End Function

Public Function DataFileFollow(ByVal key As String, ByVal path As String) As Variant
    Dim pe As String, lib As String, s As String
    If key = "personnel" Then
        If LibraryChanges(path) Then s = "library|" & LibraryBeside(path)
    ElseIf key = "data" Then
        If FilesWith(path, pe, lib) Then
            If StrComp(pe, PersonnelPath(), vbTextCompare) <> 0 Then s = "personnel|" & pe
            If StrComp(lib, KitBackendPath(LIB_TABLE), vbTextCompare) <> 0 Then s = s & IIf(Len(s) > 0, vbLf, "") & "library|" & lib
        End If
    End If
    If Len(s) > 0 Then DataFileFollow = Split(s, vbLf) Else DataFileFollow = Array()
End Function

' The Personnel file (pe) and library (lib, "" for none) that go with the data
' file at path (see the top of the module). False when nothing tells (pe is
' ""), or when this copy knows the Personnel file and it can't be opened (pe).
Private Function FilesWith(ByVal path As String, ByRef pe As String, ByRef lib As String) As Boolean
    Dim v As Variant, p() As String
    FilesWith = True
    If StrComp(path, KitBackendPath("tblSettings"), vbTextCompare) = 0 Then
        pe = PersonnelPath(): lib = KitBackendPath(LIB_TABLE)
        Exit Function
    End If
    For Each v In Split(DataFilesKept(KNOWN_PROP), vbLf)
        p = Split(v, "|")
        If StrComp(p(0), path, vbTextCompare) = 0 Then
            pe = p(1): lib = p(2)
            If Len(PersonnelFileProblem(pe)) > 0 Then lib = "": FilesWith = False: Exit Function
            If Len(lib) > 0 Then
                If Len(LibraryProblem(lib)) > 0 Then lib = ""
            End If
            Exit Function
        End If
    Next
    pe = PersonnelBeside(path)
    If Len(PersonnelFileProblem(pe)) = 0 Then
        lib = KitBackendPath(LIB_TABLE)
        If LibraryChanges(pe) Then lib = LibraryBeside(pe)
        Exit Function
    End If
    pe = "": lib = ""
    FilesWith = False
End Function

' The app has opened with the files linked now: remember which Personnel file
' and library go with this data file, the newest first. It only helps a later
' change, so a failure is logged.
Public Sub DataFilesStarted()
    Dim kept As String, s As String, v As Variant, n As Long, path As String
    On Error GoTo Fail
    path = KitBackendPath("tblSettings")
    If Len(path) = 0 Or Len(PersonnelPath()) = 0 Then Exit Sub
    kept = DataFilesKept(KNOWN_PROP)
    s = path & "|" & PersonnelPath() & "|" & KitBackendPath(LIB_TABLE)
    n = 1
    For Each v In Split(kept, vbLf)
        If StrComp(Split(v, "|")(0), path, vbTextCompare) <> 0 And n < KNOWN_MAX Then s = s & vbLf & v: n = n + 1
    Next
    If s <> kept Then DataFilesKeep KNOWN_PROP, s
    Exit Sub
Fail:
    LogError "modDataFilesApp.DataFilesStarted"
End Sub

' The kit's usual place for the Personnel file of a data file at path
' (PersonnelDefaultPath, which only knows the linked one).
Private Function PersonnelBeside(ByVal path As String) As String
    Dim folder As String, parent As String
    folder = Left$(path, InStrRev(path, "\") - 1)
    If InStrRev(folder, "\") > 0 Then
        parent = Left$(folder, InStrRev(folder, "\") - 1)
        If Not (parent Like "\\*" And InStr(3, parent, "\") = 0) Then folder = parent
    End If
    PersonnelBeside = folder & "\" & PERSONNEL_FOLDER & "\" & PERSONNEL_FILE
End Function

' The Reference library beside the Personnel file pe, "" when there is none.
Private Function LibraryBeside(ByVal pe As String) As String
    Dim path As String
    path = Left$(pe, InStrRev(pe, "\")) & LIB_FILE
    If Len(LibraryProblem(path)) = 0 Then LibraryBeside = path
End Function

' Why path can't be used as the library, or "" (the kit's words).
Private Function LibraryProblem(ByVal path As String) As String
    If HasLibrary() Then
        LibraryProblem = Application.Run("ReferencesFileProblem", path)
    Else
        LibraryProblem = "This build has no Reference library."
    End If
End Function

' Whether using Personnel file pe means another library: the one beside it,
' or none when there is none and pe lists other people, since old references
' in their data file would be added to this library. A Personnel file that
' only moved keeps the library used now.
Private Function LibraryChanges(ByVal pe As String) As Boolean
    Dim lib As String
    If Not HasLibrary() Then Exit Function
    lib = LibraryBeside(pe)
    If StrComp(lib, KitBackendPath(LIB_TABLE), vbTextCompare) = 0 Then Exit Function
    LibraryChanges = (Len(lib) > 0 Or Not SamePeople(pe))
End Function

' True when the Personnel file at path is the one linked now, or a copy of it:
' they share people, and nobody they share has another sign-in name. False
' too when either can't be read.
Private Function SamePeople(ByVal path As String) As Boolean
    Dim db As DAO.Database, rs As DAO.Recordset, names As Object, n As Long, other As Boolean
    On Error GoTo Done
    Set names = CreateObject("Scripting.Dictionary")
    Set db = DBEngine.OpenDatabase(path, False, True, ";PWD=" & PersonnelKeyFor(path))
    Set rs = db.OpenRecordset("SELECT person_id, username FROM " & PERSON_TABLE, dbOpenSnapshot)
    Do While Not rs.EOF
        names(CStr(rs!person_id)) = Nz(rs!username, "")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = CurrentDb.OpenRecordset("SELECT person_id, username FROM " & PERSON_TABLE, dbOpenSnapshot)
    Do While Not rs.EOF
        If names.Exists(CStr(rs!person_id)) Then
            n = n + 1
            If StrComp(names(CStr(rs!person_id)), Nz(rs!username, ""), vbTextCompare) <> 0 Then other = True
        End If
        rs.MoveNext
    Loop
    rs.Close
    SamePeople = (n > 0 And Not other)
Done:
    On Error Resume Next
    If Not db Is Nothing Then db.Close
End Function

' ---------------------------------------------------------------------------
' Using a file
' ---------------------------------------------------------------------------

Public Sub DataFileUse(ByVal key As String, ByVal path As String)
    Select Case key
        Case "data"
            UseDataFile path
        Case "personnel"
            If AllAt(path, PersonnelTables()) Then Exit Sub
            If Len(path) = 0 Then RemoveLinks PersonnelTables() Else LinkPersonnelFile path
        Case "library"
            If Len(path) = 0 Then RemoveLinks LibraryTables(): RemoveLinks Array(LIB_PRINTS): Exit Sub
            If AllAt(path, LibraryTables()) Then Exit Sub
            Application.Run "LinkReferencesFile", path
            If Not AllAt(path, LibraryTables()) Then Err.Raise 5, "modDataFilesApp", "The Reference library couldn't be linked."
    End Select
End Sub

Private Function PersonnelTables() As Variant
    PersonnelTables = Array(PERSON_TABLE, PERSON_APP_TABLE)
End Function

' The tables modReferences.LinkReferencesFile always links. It links the
' documents' fingerprints (LIB_PRINTS) too, when the file can hold them.
Private Function LibraryTables() As Variant
    LibraryTables = Array(LIB_TABLE, LIB_TABLE & "_editor", LIB_TABLE & "_audit", LIB_TABLE & "_detail")
End Function

' True when every one of tables is linked to path (path "": none is linked).
Private Function AllAt(ByVal path As String, ByVal tables As Variant) As Boolean
    Dim t As Variant
    For Each t In tables
        If StrComp(KitBackendPath(CStr(t)), path, vbTextCompare) <> 0 Then Exit Function
    Next
    AllAt = True
End Function

' Link every table of the data file to path, whichever file it is linked to
' now, so one left behind by a change cut short comes along.
Private Sub UseDataFile(ByVal path As String)
    Dim nm As Variant, from As String, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = 1
    For Each nm In KitLinkedTables()
        If IsDataTable(CStr(nm)) Then
            from = KitBackendPath(CStr(nm))
            If Len(from) > 0 And StrComp(from, path, vbTextCompare) <> 0 And Not seen.Exists(from) Then
                seen.Add from, True
                KitRelinkAll path, from
            End If
        End If
    Next
End Sub

' Remove the links named in tables (never a table of this front end).
Private Sub RemoveLinks(ByVal tables As Variant)
    Dim t As Variant, db As DAO.Database
    Set db = CurrentDb
    For Each t In tables
        If Len(KitBackendPath(CStr(t))) > 0 Then db.TableDefs.Delete t
    Next
End Sub

' ---------------------------------------------------------------------------
' Starting again
' ---------------------------------------------------------------------------

Public Sub DataFilesStopping()
    AppNoteSignIn
End Sub

Public Sub DataFilesAfter(ByVal peopleChanged As Boolean)
    AppRestart "datafiles", peopleChanged
End Sub

Public Sub DataFilesSignOut()
    PersonnelSignOut
End Sub

Public Function DataFilesStartUp() As Boolean
    DataFilesStartUp = AppStart()
End Function
