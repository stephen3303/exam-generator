Option Compare Database
Option Explicit

' Exam Generator (Access edition) - start-up and sign-in (build phase 2).
'
' frmMain's Form_Load runs AppStartUp under the splash (through AppStart and
' modDataFiles.DataFilesStart):
'   1. the shared data file: KitEnsureBackend finds it next to the front end or
'      asks for it when it has moved;
'   2. its version (tblSettings SchemaVersion) against DATA_VERSION, so an old
'      copy stops against a data file a newer copy has changed;
'   3. sign-in: KitPersonnelStart finds or sets up the shared Personnel file and
'      signs the Windows user in (TempVars PersonID, PersonName, PersonIsAdmin);
'   4. the person's Exam Generator roles (LoadRoles), from tblPeople and
'      tblPersonRoles, into TempVars EGRoles (",SME,DH,"), EGIsAdmin,
'      EGNotifyDash and EGNotifyEmail. A person with no role, or turned off,
'      is told why and who to ask, and the app closes;
'   5. the help (KitHelpSync): topics new in this build's help.txt go into the
'      data file's help_topic table, then that table, with the admin's edits,
'      replaces the build's copy, so F1 shows the edited text;
'   6. the shared Reference library (StartReferences, modRefLibrary): linked
'      when it is beside the Personnel file, and the references questions cite
'      are brought in step with it.
' Then ShowPagesForRoles hides the sidebar pages they can't use, and
' frmMain.RoutePage sends any other way in (Ctrl+K) to the dashboard.
'
' My settings' Sign out (AppSignOut) clears the session and shows the
' sign-in screen, so someone else can use this copy without closing Access;
' signing in reopens frmMain, whose AppStartUp skips step 3 and reads the
' new person's roles.
'
' The Data files page (modDataFiles) links this copy to other files and has
' the app start again on them the same way (AppRestart). A start-up that then
' fails goes back to the files used before (modDataFiles.DataFilesStart).
'
' The first Personnel admin to open a new data file (tblPeople still empty)
' becomes its Exam Generator admin, so it can be set up from the app. That
' happens once: tblSettings AdminBootstrapped records it, and a data file
' that later has no admin is not handed to whichever Personnel admin opens
' it next (an admin is then restored in the data file itself).
'
' A front end built with no data file (build.ps1 with no -BackEnd, for UI work)
' has no tblSettings: it skips all of this and shows every page. The build
' records which kind it is (the HasDataFile property), so a copy built with a
' data file whose tblSettings link has gone stops at start-up instead of
' opening every page unsigned.
'
' The TempVars above only decide what the sidebar shows. Every write that
' needs a right checks it again in the data file at the moment of the write
' (RequireExamAdmin here, modQuestions.RequireQuestionWriter), so a right
' taken away since sign-in counts at once, and a way in that skips the page
' is still checked. They raise ERR_NOT_ALLOWED, which HandleError shows as
' the plain reason, not as a fault.
'
' Owner: start-up and sign-in (build phase 2). Depends on: modAdmin,
' modDataFiles, modErrors, modGlobals, modQuestions; the kit's modKitBackend, modKitHelp, modKitLocks,
' modKitShell, modKitUI, modKitUtil, modPersonnel, modPersonnelUI.

Public Const DATA_VERSION As Long = 5            ' the tblSettings SchemaVersion this copy reads

' Raised by the checks made at the point of a write when the signed-in person
' may not make it. Err.Description is the reason, written for the user.
Public Const ERR_NOT_ALLOWED As Long = vbObjectError + 70

Private Const PROBE_TABLE As String = "tblSettings"
' The checks the last data update left out (UpgradeSkip), "uxMarking, rQ_Step",
' kept in tblSettings so the admin is told at each start until fixed by hand.
Private Const SET_UPGRADE_SKIPPED As String = "UpgradeSkipped"
Private m_skipped As String                     ' the checks this run of UpgradeData left out
Private m_askSignIn As Boolean   ' signing in again shows the sign-in screen (AppNoteSignIn)
Private m_skipShown As Boolean   ' TellAdminSkipped has shown its notice in this session

' Whether the signed-in person may open a page, from the roles read at
' sign-in (TempVars): admin pages for the admin, the rest by role. It only
' decides what the sidebar shows and where Ctrl+K may go; every write checks
' the right again in the data file.
'   key   a sidebar key, or settings, datafiles or qedit (keys only PageForm knows)
'         (qedit: anyone, since anyone may write a question in any topic; a
'         question opens read only unless they may change it:
'         QuestionWriteProblem)
' Returns True for every page in a UI-only build (no data file).
' Errors: the engine's.
Public Function PageAllowed(ByVal key As String) As Boolean
    If Not DataLinked() Then PageAllowed = True: Exit Function
    Select Case key
        Case "dash", "exams", "questions", "stats", "settings", "datafiles": PageAllowed = True
        Case "review": PageAllowed = HasRole("SME")
        Case "qedit": PageAllowed = True
        Case "approvals": PageAllowed = HasRole("SME") Or HasRole("DH") Or HasRole("XO") Or HasRole("SM")  ' SMEs review their topics' questions
        Case "topics", "templates", "people", "rules", "helptopics", "logs": PageAllowed = IsExamAdmin()
    End Select
End Function

' The start-up (AppStartUp) for frmMain, which runs it through DataFilesStart
' (modDataFiles).
' Returns True when the app may open.
' Errors: none (shown and logged by HandleError, then False).
Public Function AppStart() As Boolean
    On Error GoTo Fail
    AppStart = AppStartUp()
    Exit Function
Fail:
    HandleError "modSignIn.AppStart", "start up"
End Function

' The files behind the app are about to change (modDataFiles): note whether
' the person signed in is this Windows account's own. If they have to sign in
' again after it, the owner is signed in by Windows as when the app opens;
' anyone else gets the sign-in screen, not the owner's session (unless the
' new Personnel file has to be set up first), and no screen either when they
' could choose the owner's first password there (AppStartUp).
' Errors: none (the sign-in screen, when the Personnel file can't be read).
Public Sub AppNoteSignIn()
    m_askSignIn = True
    On Error Resume Next
    m_askSignIn = Not SignedInByWindows()
End Sub

' True when the signed-in person is this Windows account's own.
' Errors: the engine's.
Public Function SignedInByWindows() As Boolean
    SignedInByWindows = (SignedInPersonID() = PersonnelWindowsPersonId())
End Function

' The files behind the app have just changed (modDataFiles): drop what this
' session remembers of the old ones and open the main window again on page
' pg, whose start-up checks the data file, reads the person's roles and
' brings the help up to date, as when the app opens.
'   signOut   the Personnel file changed too, so sign in again from it
' Errors: Access's.
' Side effects: clears the roles, the pages' hand-off TempVars and, with
'   signOut, the session.
Public Sub AppRestart(ByVal pg As String, ByVal signOut As Boolean)
    ClearRoles
    DropHandOffs
    ForgetStatuses
    m_skipShown = False
    ForgetUnlinked
    If signOut Then PersonnelSignOut
    If IsFormOpen("dlgToast") Then DoCmd.Close acForm, "dlgToast", acSaveNo
    If IsFormOpen("frmMain") Then Forms("frmMain").Reopen pg
End Sub

' Start-up, run by AppStart under the splash: the data file and its
' version, sign-in, the person's roles, the help and the Reference library
' (see the top of the module).
' Returns True when the app may open, False when it should close (the user
' cancelled, or can't use it and was told why).
' Errors: the kit's and the engine's pass up to AppStart.
' Side effects: may relink the data file (KitEnsureBackend), sign the user in
'   (TempVars), make the first admin of a new data file (LoadRoles) and
'   update the help table (KitHelpSync).
Public Function AppStartUp() As Boolean
    Dim problem As String, askNow As Boolean
    If Not DataLinked() Then AppStartUp = True: Exit Function
    If Not TableExists(PROBE_TABLE) Then
        KitMsgBox "This copy of " & APP_NAME & " has lost its link to the data file, so it can't open. " & _
            "Get a fresh copy from your administrator.", vbExclamation, APP_NAME
        Exit Function
    End If
    SplashStatus "Opening the data file" & ChrW(8230)
    If Not KitEnsureBackend(PROBE_TABLE, BE_FILE) Then Exit Function
    problem = DataVersionProblem()
    If Len(problem) > 0 Then
        KitMsgBox problem, vbExclamation, APP_NAME
        Exit Function
    End If
    If SignedInPersonID() = 0 Then          ' a palette switch reopens the shell already signed in
        If m_askSignIn Then askNow = (PersonnelStatus(PROBE_TABLE) = PERSONNEL_READY)
        If askNow Then
            If OwnerNeedsPassword() > 0 Then
                HideShellPages
                KitMsgBox OwnerPasswordText(), vbExclamation, APP_NAME
                Exit Function
            End If
            If Not KitPersonnelSignOut(APP_CODE) Then Exit Function
        ElseIf Not KitPersonnelStart(PROBE_TABLE, APP_CODE) Then
            Exit Function
        End If
    End If
    SplashStatus "Loading your roles" & ChrW(8230)
    problem = LoadRoles()
    If Len(problem) > 0 Then
        HideShellPages                      ' the message shows over the shell: no pages behind it
        KitMsgBox problem, vbExclamation, APP_NAME
        Exit Function
    End If
    SplashStatus "Loading help" & ChrW(8230)
    SyncHelp
    SplashStatus "Opening the Reference library" & ChrW(8230)
    StartReferences                         ' logs its own failures and never stops the app
    TellAdminSkipped
    TellAdminUnlinked
    AppStartUp = True
End Function

' Tell an admin which checks the last data update had to leave out (rows in
' the data file break them), so it isn't silently missing a constraint.
' The admin removes the tblSettings UpgradeSkipped row once the rows are
' fixed and the checks added by hand. Only a reminder: a failed read is logged.
Private Sub TellAdminSkipped()
    Dim s As String
    On Error GoTo Fail
    If m_skipShown Then Exit Sub                 ' once a session, not at every reopen of frmMain
    If Not IsExamAdmin() Then Exit Sub
    s = SettingText(SET_UPGRADE_SKIPPED)
    If Len(s) = 0 Then Exit Sub
    m_skipShown = True
    CloseSplash
    KitMsgBox "The last update of the shared data file had to leave out these checks, because rows already in it break " & _
        "them: " & s & "." & vbCrLf & vbCrLf & "The app's own checks still apply. Admin: Logs has the details. Once the rows " & _
        "are fixed, add the checks in the data file and delete its tblSettings row UpgradeSkipped.", vbInformation, APP_NAME
    Exit Sub
Fail:
    LogError "modSignIn.TellAdminSkipped"
End Sub

' Start-up step 5. Help only helps: when it can't be read the error is logged
' and the app opens with the help the build put in it.
Private Sub SyncHelp()
    On Error GoTo Fail
    KitHelpSync
    Exit Sub
Fail:
    LogError "modSignIn.SyncHelp"
End Sub

' Hide every page of the sidebar, for a person who can't use the app (no
' role, access turned off): the message saying why shows over the shell,
' which shouldn't list pages they can't open behind it. Help and My settings
' are links, not pages, and stay. Only looks, so a failure is logged.
Private Sub HideShellPages()
    Dim frm As Form, it As Variant
    On Error GoTo Fail
    If Not IsFormOpen(SHELL_FORM) Then Exit Sub
    Set frm = Forms(SHELL_FORM)
    For Each it In ShellItems(frm)
        If it(4) = "page" Then ShellShowItem frm, CStr(it(0)), False
    Next
    Exit Sub
Fail:
    LogError "modSignIn.HideShellPages"
End Sub

' Show the sidebar pages the signed-in person can use and hide the rest
' (PageAllowed). Pages everyone has are listed too: a start-up that failed
' and went on with other files (DataFilesStart) has hidden every page
' (HideShellPages).
'   frm   the shell, frmMain
' Errors: the kit's (ShellShowItem).
Public Sub ShowPagesForRoles(frm As Form)
    Dim k As Variant
    For Each k In Array("dash", "review", "approvals", "exams", "questions", "stats", "topics", "templates", "people", "rules", "helptopics", "logs")
        ShellShowItem frm, CStr(k), PageAllowed(CStr(k))
    Next
End Sub

' Sign out and show the sign-in screen (My settings' Sign out). Only with a
' data file, only while the current page can be left, and only when the
' next person can't take over this Windows account's owner
' (OwnerPasswordReady).
' Errors: none (shown and logged by HandleError).
' Side effects: clears the session, the roles and the pages' hand-off
'   TempVars. Closing the sign-in screen closes the app, as at start-up.
'   Signing in reopens frmMain on the Dashboard, whose Form_Load reads the
'   new person's roles (AppStartUp); a person without a role is told why and
'   the app closes, as at start-up.
Public Function AppSignOut()
    On Error GoTo Err_Handler
    If Not DataLinked() Then Exit Function
    If IsFormOpen("frmMain") Then
        If Not Forms("frmMain").CanLeavePage() Then Exit Function
    End If
    If Not OwnerPasswordReady() Then Exit Function
    ClearRoles
    DropHandOffs
    If Not KitPersonnelSignOut(APP_CODE) Then
        DoCmd.Quit acQuitSaveNone
        Exit Function
    End If
    ' A toast still showing would be left at the top left by the reopen (as
    ' for a palette switch, modDarkMode).
    If IsFormOpen("dlgToast") Then DoCmd.Close acForm, "dlgToast", acSaveNo
    If IsFormOpen("frmMain") Then Forms("frmMain").Reopen "dash"
    Exit Function
Err_Handler:
    HandleError "modSignIn.AppSignOut"
End Function

' The pages' hand-offs name the last person's (or data file's) items: drop them.
Private Sub DropHandOffs()
    Dim v As Variant
    On Error Resume Next                    ' one that was never set
    For Each v In Array("BankQuestionID", "EditQuestionID", "EditMode", "ExamsExamID", _
            "ApprovalsExamID", "ApprovalsQuestionID", "ReviewTaskID")
        TempVars.Remove v
    Next
End Sub

' The person_id of this Windows account's owner when they have no app password
' yet, else 0. The sign-in screen lets whoever runs this Windows account
' choose it (the kit's PersonnelCanSetFirstPassword), so it may only be shown
' to someone else when this is 0.
' Errors: the engine's and the kit's.
Private Function OwnerNeedsPassword() As Long
    Dim owner As Long
    owner = PersonnelWindowsPersonId()
    If owner = 0 Then Exit Function
    If PersonnelCanSetFirstPassword(Nz(DLookup("username", PERSON_TABLE, "person_id=" & owner), "")) Then OwnerNeedsPassword = owner
End Function

' What someone who signed in with a password is told when the files change to
' a Personnel file where OwnerNeedsPassword.
Public Function OwnerPasswordText() As String
    OwnerPasswordText = "You can't sign in with your password there yet: the owner of this Windows account has no app password in " & _
        "its Personnel file, so whoever is at this computer could choose one for them. Ask the owner or a Personnel admin to set one."
End Function

' Before Sign out shows the sign-in screen to whoever comes next: True when
' they can't choose this Windows account's owner's first app password there
' (OwnerNeedsPassword), or the owner is the one signing out and chooses one now.
' False, having said why, otherwise.
' Errors: the engine's and the kit's.
Private Function OwnerPasswordReady() As Boolean
    Dim owner As Long, p1 As Variant, p2 As Variant, problem As String
    owner = OwnerNeedsPassword()
    If owner = 0 Then OwnerPasswordReady = True: Exit Function
    If owner <> SignedInPersonID() Then
        KitMsgBox "Sign out isn't available on this Windows account yet: its owner has no app password, so the next " & _
            "person could choose one for them. Ask the owner or a Personnel admin to set one.", vbExclamation, "Sign out"
        Exit Function
    End If
    p1 = KitInputBox("Choose an app password first (8 or more characters), so only you can sign in as you " & _
        "after you sign out.", "Sign out", , True)
    If IsNull(p1) Then Exit Function
    p2 = KitInputBox("Type the same password again.", "Sign out", , True)
    If IsNull(p2) Then Exit Function
    If StrComp(p1, p2, vbBinaryCompare) <> 0 Then
        KitMsgBox "The two passwords don't match. Click Sign out to try again.", vbExclamation, "Sign out"
        Exit Function
    End If
    problem = PersonnelSetPassword(owner, CStr(p1))
    If Len(problem) > 0 Then KitMsgBox problem, vbExclamation, "Sign out": Exit Function
    OwnerPasswordReady = True
End Function

' True when this front end belongs with a data file: it was built with one
' (BuiltWithDataFile), or it is linked to (or holds) the data file's tables.
' False only for a UI-only build. A copy built with a data file stays True
' when its tblSettings link is removed, so AppStartUp refuses it rather than
' skipping sign-in.
Public Function DataLinked() As Boolean
    DataLinked = BuiltWithDataFile() Or TableExists(PROBE_TABLE)
End Function

' The HasDataFile property BuildAll set: True when this front end was built
' linked to a data file. False for a UI-only build and for a copy built
' before the property existed (DataLinked then goes by the link alone).
Private Function BuiltWithDataFile() As Boolean
    On Error Resume Next                    ' error 3270: no such property
    BuiltWithDataFile = CurrentDb.Properties("HasDataFile")
End Function

' Why this copy can't use its data file (KitVersionProblem), or "". A data
' file of an older version is brought up to date first (UpgradeData), and
' the links are checked on every copy: the build links to the data file as
' it was then, so a copy that didn't run the upgrade still has the old
' columns until its link is refreshed.
' Errors: the engine's, when tblSettings can't be read.
Public Function DataVersionProblem() As String
    Dim v As Long, n As Long
    v = DataVersion()
    If v = 0 Then Exit Function             ' no version recorded: the per-feature checks say what is missing
    If v < DATA_VERSION Then
        SplashStatus "Updating the data file" & ChrW(8230)
        n = UpgradeData(v)
        v = DataVersion()
    End If
    If v < DATA_VERSION Then
        If n = 0 Or IsOpenElsewhere(n) Then
            ' A table another copy holds open: closing the other copies clears it.
            DataVersionProblem = "The shared data file needs an update that this copy of " & APP_NAME & " couldn't make, most " & _
                "likely because " & APP_NAME & " is open on another computer." & vbCrLf & vbCrLf & _
                "Close " & APP_NAME & " on every other computer, then open it here again."
        Else
            ' Anything else happens again at every start: only the admin can clear it.
            DataVersionProblem = "The shared data file needs an update that this copy of " & APP_NAME & " couldn't make " & _
                "(error " & n & ")." & vbCrLf & vbCrLf & "The details are in the error log inside the data file. Tell the " & _
                APP_NAME & " admin, who can read it there without the app (see the README's Release section)."
        End If
        Exit Function
    End If
    If v >= 2 Then EnsureLinkHas "tblExamTopics", "ChangeNo"
    If v >= 5 Then EnsureLinkHas "tblSourceRefs", "LibRefID"
    DataVersionProblem = KitVersionProblem(v, DATA_VERSION, "", "")
End Function

' Refresh linked table tbl when its link doesn't show column col yet (a
' column the data file gained after this copy was linked). A failed refresh
' is logged; the first use of the column then reports it.
Private Sub EnsureLinkHas(ByVal tbl As String, ByVal col As String)
    Dim db As DAO.Database, td As DAO.TableDef, fld As DAO.Field
    On Error GoTo Fail
    ' Held in db: CurrentDb is a new object each call, and a TableDef read
    ' from it alone is invalid once that object goes (error 3420).
    Set db = CurrentDb
    Set td = db.TableDefs(tbl)
    If Len(td.Connect) = 0 Then Exit Sub                 ' a local table: nothing to refresh
    For Each fld In td.Fields
        If StrComp(fld.Name, col, vbTextCompare) = 0 Then Exit Sub
    Next
    td.RefreshLink
    Exit Sub
Fail:
    LogError "modSignIn.EnsureLinkHas", tbl & "." & col
End Sub

' The link's options after its type and path (";PWD=..."), so the data
' file is opened as the links open it (as modKitBackend's ConnectRest).
Private Function LinkOptions(ByVal cn As String) As String
    Dim parts() As String, i As Long
    parts = Split(cn, ";")
    For i = 1 To UBound(parts)
        If Len(parts(i)) > 0 And UCase$(Left$(parts(i), 9)) <> "DATABASE=" Then LinkOptions = LinkOptions & ";" & parts(i)
    Next
End Function

' The data file's version (tblSettings SchemaVersion), 0 when none is recorded.
Private Function DataVersion() As Long
    DataVersion = CLng(Nz(DLookup("SettingValue", PROBE_TABLE, "SettingKey='SchemaVersion'"), "0"))
End Function

' Bring a data file of version v up to DATA_VERSION, one step per version, in
' the data file itself (modBuildBackEnd builds a new one at DATA_VERSION). The
' first copy of a newer build to open it does this. Each step only adds and
' can run again. When it can't (a table is open in another copy, or a data
' file changed by hand), the error is logged and the version stays, so
' DataVersionProblem says it couldn't be updated.
' Returns 0 when it finished, else the number of the error that stopped it.
'   2: tblExamTopics.ChangeNo (0 for the topics already there).
'   3: the unique indexes and relationships new data files have (UpgradeTo3).
'   4: ixAuditOn, the audit trail by date (Admin: Logs searches it by day),
'      and ixAuditPerson, by person and item (the Dashboard's recent activity).
'   5: tblSourceRefs links to the shared Reference library (UpgradeTo5). Its
'      rows are matched to the library after sign-in (modRefLibrary).
Private Function UpgradeData(ByVal v As Long) As Long
    Dim db As DAO.Database, td As DAO.TableDef, fld As DAO.Field, has As Boolean, n As Long, d As String
    On Error GoTo Fail
    m_skipped = ""
    BackUpDataFile v                        ' no backup, no update: the error stops it here
    Set db = DBEngine.OpenDatabase(KitBackendPath(PROBE_TABLE), False, False, LinkOptions(CurrentDb.TableDefs(PROBE_TABLE).Connect))
    If v < 2 Then
        Set td = db.TableDefs("tblExamTopics")
        For Each fld In td.Fields
            If fld.Name = "ChangeNo" Then has = True
        Next
        If Not has Then
            ' Another copy upgrading at the same moment may add it first (3380).
            On Error Resume Next
            db.Execute "ALTER TABLE tblExamTopics ADD COLUMN ChangeNo LONG", dbFailOnError
            n = Err.Number: d = Err.Description
            On Error GoTo Fail
            If n <> 0 And n <> 3380 Then Err.Raise n, "modSignIn.UpgradeData", d
        End If
        db.Execute "UPDATE tblExamTopics SET ChangeNo=0 WHERE ChangeNo Is Null", dbFailOnError
        CurrentDb.TableDefs("tblExamTopics").RefreshLink        ' the link shows the new column
    End If
    If v < 3 Then UpgradeTo3 db
    If v < 4 Then
        AddIndexIfMissing db, "ixAuditOn", "tblAuditTrail", "ActionOn", False
        AddIndexIfMissing db, "ixAuditPerson", "tblAuditTrail", "PersonID, ItemType, ItemID", False
    End If
    If v < 5 Then UpgradeTo5 db
    ' A check left out is recorded with the version, so the admin is told (TellAdminSkipped).
    If Len(m_skipped) > 0 Then
        db.Execute "DELETE FROM tblSettings WHERE SettingKey=" & Q(SET_UPGRADE_SKIPPED), dbFailOnError
        db.Execute "INSERT INTO tblSettings (SettingKey, SettingValue, Description) VALUES (" & Q(SET_UPGRADE_SKIPPED) & ", " & _
            Q(Left$(m_skipped, 255)) & ", 'Checks the data update to version " & DATA_VERSION & " left out (rows break them)')", dbFailOnError
    End If
    db.Execute "UPDATE tblSettings SET SettingValue='" & DATA_VERSION & "' WHERE SettingKey='SchemaVersion'", dbFailOnError
    db.Close
    Exit Function
Fail:
    UpgradeData = Err.Number
    If UpgradeData = 0 Then UpgradeData = -1
    LogError "modSignIn.UpgradeData", "from version " & v
    On Error Resume Next                    ' the error is logged; a failed close changes nothing
    If Not db Is Nothing Then db.Close
End Function

' Copy the data file to "<file>.v<v>.bak" next to it before the first change
' of an update, so an update that goes wrong can be undone by hand. A backup
' already there (an earlier try of the same update) is the file before any
' change, so it is kept. People may have worked on since that try, so this
' one's copy is kept beside it, as "<file>.v<v>.latest.bak", in place of one
' from a try in between. Copying works with the file open in shared mode, as
' the links have it.
' Errors: the file system's (no right to write the folder, disk full), which
'   stop the update.
Private Sub BackUpDataFile(ByVal v As Long)
    Dim src As String, bak As String
    src = KitBackendPath(PROBE_TABLE)
    bak = src & ".v" & v & ".bak"
    If Len(Dir$(bak)) > 0 Then bak = src & ".v" & v & ".latest.bak"
    SplashStatus "Backing up the data file" & ChrW(8230)
    ' Copied under a temporary name and renamed only once complete, so a copy
    ' cut short (a full disk) never passes for the backup at the next start.
    If Len(Dir$(bak & ".tmp")) > 0 Then Kill bak & ".tmp"
    CreateObject("Scripting.FileSystemObject").CopyFile src, bak & ".tmp", False
    If Len(Dir$(bak)) > 0 Then Kill bak
    Name bak & ".tmp" As bak
End Sub

' True for an error that means another copy has the data file or one of its
' tables open (closing the other copies clears it): the kit's lock errors,
' and 3006, 3045, 3050, 3051 and 3734 (file in use, locked, opened
' exclusively; 3051 can also mean no permission to the file).
Private Function IsOpenElsewhere(ByVal n As Long) As Boolean
    Select Case n
        Case 3006, 3045, 3050, 3051, 3734: IsOpenElsewhere = True
        Case Else: IsOpenElsewhere = IsLockError(n)
    End Select
End Function

' Step 3: the unique indexes and relationships a new data file is built
' with (modBuildBackEnd, from uxLevelName and rQ_Step on). Columns that held
' 0 for "none" become Null first, since a relationship can't point at row 0.
' One the existing rows break (two levels with one name, a row pointing at
' nothing) is left out and logged, so the app still opens and its own checks
' still apply; the admin finds it in the error log.
' Errors: all but those bad-row ones pass up (UpgradeSkip), a table another
'   copy holds open among them.
Private Sub UpgradeTo3(db As DAO.Database)
    Dim v As Variant, p() As String
    For Each v In Array("tblQuestions|CurrentStepRoleID", "tblQuestions|ReplacesQuestionID", "tblExams|CurrentStepRoleID", _
            "tblExams|OverallClassLevelID", "tblExamTopics|SignedOffByPersonID", "tblTasks|CompletedByPersonID")
        p = Split(v, "|")
        db.Execute "UPDATE " & p(0) & " SET " & p(1) & "=Null WHERE " & p(1) & "=0", dbFailOnError
    Next
    AddIndexIfMissing db, "uxLevelName", "tblDifficultyLevels", "LevelName"
    AddIndexIfMissing db, "uxMarking", "tblClassLevels", "Marking"
    AddIndexIfMissing db, "uxPortionMark", "tblClassLevels", "PortionMark"
    AddIndexIfMissing db, "uxRoleCode", "tblRoles", "RoleCode"
    AddRelationIfMissing db, "rQ_Step", "tblRoles", "RoleID", "tblQuestions", "CurrentStepRoleID"
    AddRelationIfMissing db, "rE_Step", "tblRoles", "RoleID", "tblExams", "CurrentStepRoleID"
    AddRelationIfMissing db, "rE_C", "tblClassLevels", "ClassLevelID", "tblExams", "OverallClassLevelID"
    AddRelationIfMissing db, "rET_P", "tblPeople", "PersonID", "tblExamTopics", "SignedOffByPersonID"
    AddRelationIfMissing db, "rTk_CP", "tblPeople", "PersonID", "tblTasks", "CompletedByPersonID"
    AddRelationIfMissing db, "rQ_Rep", "tblQuestions", "QuestionID", "tblQuestions", "ReplacesQuestionID"
End Sub

' Step 5: tblSourceRefs gains the library entry each reference is (LibRefID,
' LibStamp) and room for the library's longer titles and revisions. Its
' unique index on title and number goes: the text now follows the library,
' where two references from the old list can be one publication. No row and no
' citation changes. The help topics whose text changed since release 1.0.0
' and that nobody edited go too, so SyncHelp puts this build's text in their place.
' Errors: all pass up, a table another copy holds open among them.
Private Sub UpgradeTo5(db As DAO.Database)
    Dim ix As DAO.Index, has As Boolean
    For Each ix In db.TableDefs("tblSourceRefs").Indexes
        If ix.Name = "uxRefTitleNumber" Then has = True
    Next
    If has Then db.Execute "DROP INDEX uxRefTitleNumber ON tblSourceRefs", dbFailOnError
    AddColumnIfMissing db, "tblSourceRefs", "LibRefID", "LONG"
    AddColumnIfMissing db, "tblSourceRefs", "LibStamp", "DATETIME"
    db.Execute "ALTER TABLE tblSourceRefs ALTER COLUMN RefTitle TEXT(255)", dbFailOnError
    db.Execute "ALTER TABLE tblSourceRefs ALTER COLUMN Revision TEXT(80)", dbFailOnError
    db.TableDefs.Refresh
    db.TableDefs("tblSourceRefs").Fields("RefTitle").Required = True        ' ALTER COLUMN takes no NOT NULL
    AddIndexIfMissing db, "ixRefLib", "tblSourceRefs", "LibRefID", False
    db.Execute "DELETE FROM help_topic WHERE updated_by='help.txt' AND topic_key IN ('start', 'dash', 'approvals', " & _
        "'approvals.reject', 'exams', 'questions', 'questions.bank', 'qedit', 'qedit.reference', 'topics', 'people', 'logs', 'settings')", dbFailOnError
    CurrentDb.TableDefs("tblSourceRefs").RefreshLink        ' the link shows the new columns
End Sub

' Add column col (SQL type kind) to tbl unless it is there. Another copy
' upgrading at the same moment may add it first (3380).
Private Sub AddColumnIfMissing(db As DAO.Database, ByVal tbl As String, ByVal col As String, ByVal kind As String)
    Dim fld As DAO.Field, n As Long, d As String
    For Each fld In db.TableDefs(tbl).Fields
        If StrComp(fld.Name, col, vbTextCompare) = 0 Then Exit Sub
    Next
    On Error Resume Next
    db.Execute "ALTER TABLE " & tbl & " ADD COLUMN " & col & " " & kind, dbFailOnError
    n = Err.Number: d = Err.Description
    On Error GoTo 0
    If n <> 0 And n <> 3380 Then Err.Raise n, "modSignIn.UpgradeData", d
End Sub

' Add index nm on tbl (cols), unique unless isUnique is False, unless the
' table has it already.
Private Sub AddIndexIfMissing(db As DAO.Database, ByVal nm As String, ByVal tbl As String, ByVal cols As String, _
        Optional ByVal isUnique As Boolean = True)
    Dim ix As DAO.Index, n As Long, d As String
    For Each ix In db.TableDefs(tbl).Indexes
        If ix.Name = nm Then Exit Sub
    Next
    On Error Resume Next
    db.Execute "CREATE " & IIf(isUnique, "UNIQUE ", "") & "INDEX " & nm & " ON " & tbl & " (" & cols & ")", dbFailOnError
    n = Err.Number: d = Err.Description
    On Error GoTo 0
    UpgradeSkip n, d, nm
End Sub

' Add relationship nm (ct.fk refers to pt.pk, enforced) unless the data file
' has it already.
Private Sub AddRelationIfMissing(db As DAO.Database, ByVal nm As String, ByVal pt As String, ByVal pk As String, _
        ByVal ct As String, ByVal fk As String)
    Dim r As DAO.Relation, n As Long, d As String
    For Each r In db.Relations
        If r.Name = nm Then Exit Sub
    Next
    ' Stop at the first error, so the one passed on is the cause, not a later
    ' error 91 from a relation that was never made.
    On Error Resume Next
    Set r = db.CreateRelation(nm, pt, ct, 0)
    If Err.Number = 0 Then r.Fields.Append r.CreateField(pk)
    If Err.Number = 0 Then r.Fields(pk).ForeignName = fk
    If Err.Number = 0 Then db.Relations.Append r
    n = Err.Number: d = Err.Description
    On Error GoTo 0
    UpgradeSkip n, d, nm
End Sub

' After adding index or relationship nm ended in error n (0: it didn't).
' Only the errors known to mean the existing rows break it are logged and
' nm left out: 3022 (a unique index over duplicate values) and 3379
' ("Existing data in table ... violates referential integrity rules", as
' Microsoft's DAO error reference lists it for a relationship the rows
' break; check it once in Access). 3375, 3012, 3367 and 3378 ("already
' exists") mean another copy upgrading at the same moment made nm first, so
' it counts as done. Any other error, a table another copy holds open
' (IsOpenElsewhere) or anything unexpected, is raised, so the version stays
' and the step runs again at the next start.
Private Sub UpgradeSkip(ByVal n As Long, ByVal d As String, ByVal nm As String)
    Select Case n
        Case 0, 3375, 3012, 3367, 3378
        Case 3022, 3379
            m_skipped = m_skipped & IIf(Len(m_skipped) > 0, ", ", "") & nm
            On Error Resume Next
            Err.Raise n, "modSignIn.UpgradeData", d
            LogError "modSignIn.UpgradeData", nm & " left out: rows in the data file break it (a duplicate, or a row " & _
                "pointing at nothing). The app's own checks still apply."
            Err.Clear
        Case Else
            Err.Raise n, "modSignIn.UpgradeData", d
    End Select
End Sub

' Read the signed-in person's Exam Generator access into TempVars: EGRoles
' (",SME,DH,"), EGIsAdmin, EGNotifyDash and EGNotifyEmail (all cleared
' first).
' Returns "" when they may use the app, else what to tell them (no role,
' access turned off, nobody signed in).
' Errors: the engine's, and MakeFirstAdmin's other than 3022.
' Side effects: on a new data file (tblPeople empty, no AdminBootstrapped),
'   a Personnel admin is made its first admin (MakeFirstAdmin), once.
Public Function LoadRoles() As String
    Dim pid As Long, rs As DAO.Recordset, roles As String
    pid = SignedInPersonID()
    ClearRoles
    If pid = 0 Then LoadRoles = "Nobody is signed in.": Exit Function
    ' A new data file has nobody yet: the first Personnel admin to open the app becomes its admin, once.
    If DCount("*", "tblPeople") = 0 And SettingText(SET_ADMIN_BOOTSTRAPPED) <> "1" Then
        If PersonnelIsAdminNow() Then MakeFirstAdmin pid
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT IsAdmin, IsActive, NotifyDashboard, NotifyEmail FROM tblPeople WHERE PersonID=" & pid, dbOpenSnapshot)
    If rs.EOF Then
        rs.Close
        LoadRoles = NoAccessText("you don't have an Exam Generator role yet")
        Exit Function
    End If
    If Not Nz(rs!IsActive, False) Then
        rs.Close
        LoadRoles = NoAccessText("your Exam Generator access is turned off")
        Exit Function
    End If
    TempVars("EGIsAdmin") = CBool(Nz(rs!IsAdmin, False))
    TempVars("EGNotifyDash") = CBool(Nz(rs!NotifyDashboard, False))
    TempVars("EGNotifyEmail") = CBool(Nz(rs!NotifyEmail, False))
    rs.Close
    roles = PersonRoleCodes(pid)
    If Len(roles) = 0 And Not TempVars("EGIsAdmin") Then
        ClearRoles
        LoadRoles = NoAccessText("you don't have an Exam Generator role yet")
        Exit Function
    End If
    TempVars("EGRoles") = "," & roles & IIf(Len(roles) > 0, ",", "")
End Function

' True when the signed-in person held a role at sign-in (TempVars EGRoles).
' For what the pages show; a write checks the role again in the data file.
'   code   role code: SME, DH, XO or SM
' Errors: none (False when the TempVars aren't set).
Public Function HasRole(ByVal code As String) As Boolean
    On Error Resume Next                    ' TempVars may be unset
    HasRole = (InStr(Nz(TempVars("EGRoles"), ""), "," & code & ",") > 0)
End Function

' Raise ERR_NOT_ALLOWED unless the signed-in person is an active Exam
' Generator admin now: their tblPeople row is admin and active, and the
' Personnel file still lets them use the app. Reads the data file, not the
' TempVars set at sign-in, so admin rights taken away since then count at
' once. Every admin write goes through this, as the kit's changes to people
' go through PersonnelRequireAdmin: the modAdmin writers call it, and so does
' each admin page before its own writes. A front end with no data file has
' nothing to protect and passes.
' Errors: ERR_NOT_ALLOWED with the reason for the user.
' Side effects: sets TempVars EGIsAdmin to the answer, so the sidebar
'   follows on the next page change.
Public Sub RequireExamAdmin()
    Dim pid As Long, ok As Boolean
    If Not DataLinked() Then Exit Sub
    pid = SignedInPersonID()
    If pid <> 0 Then
        ok = DCount("*", "tblPeople", "PersonID=" & pid & " AND IsAdmin AND IsActive") > 0
        If ok Then ok = PersonCanUse(pid, APP_CODE)
    End If
    TempVars("EGIsAdmin") = ok
    If Not ok Then Err.Raise ERR_NOT_ALLOWED, "modSignIn.RequireExamAdmin", _
        "Only an active Exam Generator admin can make this change. Your admin rights may have been taken away since you signed in."
End Sub

' True when the signed-in person was an admin when last checked (TempVars
' EGIsAdmin, set at sign-in and by RequireExamAdmin). For what the pages
' show; a write calls RequireExamAdmin instead.
' Errors: none (False when the TempVar isn't set).
Public Function IsExamAdmin() As Boolean
    On Error Resume Next
    IsExamAdmin = Nz(TempVars("EGIsAdmin"), False)
End Function

Private Sub ClearRoles()
    Dim v As Variant
    On Error Resume Next                    ' one that was never set
    For Each v In Array("EGRoles", "EGIsAdmin", "EGNotifyDash", "EGNotifyEmail")
        TempVars.Remove v
    Next
End Sub

' Add pid as the data file's first Exam Generator admin and record that the
' first admin was made (tblSettings AdminBootstrapped = 1), in one
' transaction. When another Personnel admin did it at the same moment (error
' 3022 on either row) this one is left out and the app opens as for anyone
' else.
Private Sub MakeFirstAdmin(ByVal pid As Long)
    Dim ws As DAO.Workspace, inTrans As Boolean
    On Error GoTo Fail
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans: inTrans = True
    KitExecute "INSERT INTO tblPeople (PersonID, IsAdmin, IsActive, NotifyDashboard, NotifyEmail) " & _
        "VALUES (" & pid & ", True, True, True, False)"
    If DCount("*", "tblSettings", "SettingKey=" & Q(SET_ADMIN_BOOTSTRAPPED)) = 0 Then
        KitExecute "INSERT INTO tblSettings (SettingKey, SettingValue, Description) VALUES (" & Q(SET_ADMIN_BOOTSTRAPPED) & _
            ", '1', 'Set once the first admin was made from the Personnel admins')"
    Else
        KitExecute "UPDATE tblSettings SET SettingValue='1' WHERE SettingKey=" & Q(SET_ADMIN_BOOTSTRAPPED)
    End If
    ws.CommitTrans: inTrans = False
    Exit Sub
Fail:
    If inTrans Then RollbackKeepingError ws
    If Err.Number = 3022 Then Exit Sub
    RaiseAgain "modSignIn.MakeFirstAdmin", pid
End Sub

' "Signed in as <name>, but <why>, so ..." with who to ask.
Private Function NoAccessText(ByVal why As String) As String
    Dim who As String
    who = AdminNames()
    NoAccessText = "You're signed in as " & Nz(TempVars("PersonName"), "you") & ", but " & why & _
        ", so there's nothing here you can open." & vbCrLf & vbCrLf & _
        "Ask the Exam Generator admin" & IIf(Len(who) > 0, " (" & who & ")", "") & _
        " to add you under Admin: People and routing."
End Function

' Up to three active Exam Generator admins' names from the Personnel file,
' "A, B or C", or "".
Private Function AdminNames() As String
    Dim rs As DAO.Recordset, names As Collection, i As Long, s As String
    On Error GoTo Done                      ' the names only help: never stop the message for them
    Set names = New Collection
    Set rs = CurrentDb.OpenRecordset("SELECT Nz(p.display_name, p.username) AS nm FROM tblPeople AS e INNER JOIN " & _
        PERSON_TABLE & " AS p ON e.PersonID=p.person_id WHERE e.IsAdmin AND e.IsActive ORDER BY p.last_name, p.first_name", dbOpenSnapshot)
    Do While Not rs.EOF And names.Count < 3
        names.Add CStr(rs!nm)
        rs.MoveNext
    Loop
    rs.Close
    For i = 1 To names.Count
        If i > 1 Then s = s & IIf(i = names.Count, " or ", ", ")
        s = s & names(i)
    Next
    AdminNames = s
Done:
End Function
