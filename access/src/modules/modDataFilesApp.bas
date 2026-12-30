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
' Who may change which. Anyone may point their own copy at another data file:
' each person has their own copy, so an admin can't do it for them, and the
' data file decides what they may do in it. Only a Personnel admin may pick
' the other two. The Personnel file says who everyone is, and roles in the
' data file go by its person_id; and references are read from the library
' into the data file everybody shares (tblSourceRefs). As for the error log,
' this keeps people from mistakes: who can open the files' folders is decided
' by the share's permissions.
'
' The three belong together, so choosing a data file takes the Personnel file
' kept with it (the kit's usual place, a Personnel folder beside the data
' file's folder), and choosing a Personnel file takes the library beside it,
' as a new copy of the app would find them. Otherwise a person could sign in
' from one list of people and get someone else's roles from another.
'
' Depends on: modDataFiles, modGlobals, modSignIn; the kit's modKitBackend,
' modKitUtil, modPersonnel.

Private Const LIB_TABLE As String = "kit_reference"            ' modReferences.REF_TABLE
Private Const LIB_FILE As String = "References_be.accdb"       ' modReferences.REF_FILE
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
    ElseIf key <> "data" Then
        If DataFileState("personnel") <> "ok" Then
            DataFileWho = "The Personnel file can't be opened, so " & APP_NAME & " can't check who may change this. Close " & APP_NAME & _
                " and open it again: it helps you find the Personnel file as it starts."
        ElseIf Not PersonnelIsAdminNow() Then
            DataFileWho = "Only a Personnel admin can change this file. Ask one" & PersonnelAdminNames() & " to do it on this computer."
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
    DataFileProblem = PathProblem(path)
    If Len(DataFileProblem) > 0 Then Exit Function
    Select Case key
        Case "data": DataFileProblem = DataProblem(path)
        Case "personnel": DataFileProblem = PersonnelFileProblem(path)
        Case "library": DataFileProblem = Application.Run("ReferencesFileProblem", path)
    End Select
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
    Dim v As Long, db As DAO.Database
    If key = "data" Then
        Set db = DBEngine.OpenDatabase(path, False, True)
        v = Val(SettingIn(db, "SchemaVersion"))
        db.Close
        If v < DATA_VERSION Then
            DataFileNotes = "It is from an older version of " & APP_NAME & " (data version " & v & "). " & APP_NAME & " will back it up and " & _
                "update it to version " & DATA_VERSION & ". Older copies of " & APP_NAME & " can't open it after that."
        End If
    ElseIf key = "personnel" Then
        If Not SamePeople(path) Then
            DataFileNotes = "It isn't a copy of the Personnel file used now: it lists different people. Roles go by each person's " & _
                "number in the Personnel file, so people would get each other's roles, unless the data file was set up with this one."
        End If
    End If
End Function

Public Function DataFileFollow(ByVal key As String, ByVal path As String) As Variant
    Dim pe As String
    DataFileFollow = Array()
    If key = "personnel" Then
        pe = path
    ElseIf key = "data" Then
        pe = PersonnelBeside(path)
        If StrComp(pe, PersonnelPath(), vbTextCompare) = 0 Then Exit Function
        If Len(PersonnelFileProblem(pe)) > 0 Then Exit Function      ' none there: people sign in from the one used now
    Else
        Exit Function
    End If
    If key = "data" Then
        If LibraryChanges(pe) Then
            DataFileFollow = Array("personnel|" & pe, "library|" & LibraryBeside(pe))
        Else
            DataFileFollow = Array("personnel|" & pe)
        End If
    ElseIf LibraryChanges(pe) Then
        DataFileFollow = Array("library|" & LibraryBeside(pe))
    End If
End Function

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
    If Len(Application.Run("ReferencesFileProblem", path)) = 0 Then LibraryBeside = path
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
            If StrComp(path, PersonnelPath(), vbTextCompare) = 0 Then Exit Sub
            If Len(path) > 0 Then LinkPersonnelFile path Else RemoveLinks PersonnelPath()
        Case "library"
            If StrComp(path, KitBackendPath(LIB_TABLE), vbTextCompare) = 0 Then Exit Sub
            If Len(path) = 0 Then RemoveLinks KitBackendPath(LIB_TABLE): Exit Sub
            Application.Run "LinkReferencesFile", path
            If StrComp(path, KitBackendPath(LIB_TABLE), vbTextCompare) <> 0 Then
                Err.Raise 5, "modDataFilesApp", "The Reference library couldn't be linked."
            End If
    End Select
End Sub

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

' Remove the links to the file at path (never a table of this front end).
Private Sub RemoveLinks(ByVal path As String)
    Dim nm As Variant, db As DAO.Database
    If Len(path) = 0 Then Exit Sub
    Set db = CurrentDb
    For Each nm In KitLinkedTables(path)
        db.TableDefs.Delete nm
    Next
End Sub

Public Sub DataFilesAfter(ByVal peopleChanged As Boolean)
    AppRestart "datafiles", peopleChanged
End Sub
