Option Compare Database
Option Explicit

' Data files page: which shared database files this copy is linked to,
' whether each one opens, and a Change button that points this copy at
' another file. Nothing here is about one app, so another app built with the
' kit can take this module and forms\pgDataFiles.vba as they are; it writes
' its own modDataFilesApp (below).
'
' The links are in the front end, so a change is for this copy only. The
' order of a change (DataFileChange):
'   1. may this person change this file (DataFileWho);
'   2. Windows' Open window;
'   3. is it the right kind of file (DataFileProblem): when it isn't, the
'      person is told why and nothing has been touched;
'   4. a question that says what else happens (DataFileNotes, DataFileFollow);
'   5. where every file was is written down in this front end
'      (DataFilesBefore), then the tables are linked to the new file. When
'      that fails they are linked back;
'   6. the app starts again on the new files (DataFilesAfter). Its start-up
'      calls DataFilesSettled once it is through, or DataFilesPutBack when it
'      can't open with them (no access there, a file it can't update), so
'      nobody is left with a copy that won't open.
'
' What the app provides, in modDataFilesApp:
'   DataFilesList()           an array with one "key|title|probe table|what it
'                             holds" for each file, the app's own first
'   DataFileWho(key)          why the signed-in person may not change it, or ""
'   DataFileProblem(key, path)   why path can't be used as it, or ""
'   DataFileNotes(key, path)     what to say before it is used, or ""
'   DataFileFollow(key, path)    the other files that change with it, an array
'                             of "key|path" (no path: none from now on);
'                             Array() for none
'   DataFileUse(key, path)    link its tables to path ("" removes the links);
'                             does nothing when they already are
'   DataFileFacts(key)        a sentence about the linked file (its data
'                             version), or ""
'   DataFilesAfter(peopleChanged)   start the app again on page datafiles
' and in its build BuildDataFilesPage, in its shell a page datafiles for the
' form pgDataFiles, and in frmMain's Form_Load the calls in step 6.
'
' Depends on: modDataFilesApp, modErrors, modGlobals (APP_NAME); the kit's
' modDarkMode, modKitBackend, modKitFiles, modKitUI, modKitUtil, modUIKit.

Public Const DATAFILES_FORM As String = "pgDataFiles"
Private Const BEFORE_PROP As String = "DataFilesBefore"     ' a property of this front end: "key|path" lines
Private Const CARD_H As Long = 140              ' px, a file's card
Private Const TOP_Y As Long = 84                ' px, the first card

Private m_changed As Boolean        ' the files just changed: the page says so once
' Tests only (DataFilesTestPick): the file picked and the answer given in
' place of the windows, and what they would have shown.
Private m_test As Boolean
Private m_testPick As String
Private m_testYes As Boolean
Private m_testLog As String

' ---------------------------------------------------------------------------
' Build
' ---------------------------------------------------------------------------

' Build step: the page, a card for each file in DataFilesList. In a card, from
' the top: the file's name, what it holds, its full path (text that can be
' selected and copied) with Change at the right, and a dot and a line saying
' whether it opens. Above the cards, Check again and the way back to My
' settings; under them a line for news or a problem (alNote).
'   pageW, pageH   the app's page size, twips
Public Sub BuildDataFilesPage(ByVal pageW As Long, ByVal pageH As Long)
    Dim it As Variant, p() As String, c As Control, i As Long, x As Long, y As Long, w As Long, fx As Long, fw As Long
    NewForm "", 0, pageW, pageH
    Ev F, "OnLoad"
    x = Sp(SP_PAGE): w = pageW - 2 * x
    fx = x + Sp(SP_CARD_INSET): fw = w - 2 * Sp(SP_CARD_INSET)
    PageHeader "Data files", "The shared database files this copy of " & APP_NAME & " is linked to. Change points this copy at " & _
        "another file; other people's copies stay as they are.", x
    F.Controls("lblSubtitle").Caption = "The shared files this copy uses. Changing one here changes only this copy."
    Set c = Btn("btnBack", "My settings", pageW - x - px(232), px(24), px(112), px(32), "ghost"): Anchor c, 1, 0
    c.ControlTipText = "Back to My settings"
    Set c = Btn("btnCheck", "Check again", pageW - x - px(112), px(24), px(112), px(32), "outline"): Anchor c, 1, 0
    c.ControlTipText = "Check again whether each file opens"
    y = px(TOP_Y)
    For Each it In DataFilesList()
        i = i + 1
        p = Split(it, "|")
        Card "File" & i, p(1), x, y, w, px(CARD_H), , 2, 0
        Lbl "lblWhat" & i, p(3), fx, y + px(32), fw - px(128), px(18), 9, False, CLR_MUTED_FG
        Set c = RO("txtPath" & i, "", fx, y + px(56), fw - px(128), px(38)): Anchor c, 2, 0
        c.TopMargin = px(2)                     ' two lines for a long path, from the top
        Set c = Btn("btnChange" & i, "Change...", fx + fw - px(112), y + px(56), px(112), px(32), "outline"): Anchor c, 1, 0
        c.OnClick = "=ChangeFile(""" & p(0) & """)"
        c.ControlTipText = "Choose another file as the " & p(1)
        Lbl "lblDot" & i, ChrW(&H25CF), fx, y + px(100), px(16), px(18), 9, False, CLR_MUTED_FG
        Set c = Lbl("lblState" & i, "", fx + px(18), y + px(100), fw - px(18), px(34), 9): Anchor c, 2, 0
        c.TopMargin = 0
        y = y + px(CARD_H) + Sp(SP_CARD_GAP)
    Next
    Alert "alNote", x, y, w, px(56)
    SaveForm DATAFILES_FORM
End Sub

' ---------------------------------------------------------------------------
' The page
' ---------------------------------------------------------------------------

' Fill the page: each file's path and whether it opens now, and the line under
' the cards. A share that doesn't answer can take Windows a while.
' Errors: the engine's and the controls' (a file that can't be opened is
'   shown, not raised).
Public Sub DataFilesShow(frm As Form)
    Dim it As Variant, p() As String, i As Long, path As String, txt As String, clr As Long, strays As String
    Dim n As Long, d As String, src As String
    On Error GoTo Fail
    DoCmd.Hourglass True
    For Each it In DataFilesList()
        i = i + 1
        p = Split(it, "|")
        path = KitBackendPath(p(2))
        Select Case DataFileState(p(0))
            Case "ok"
                txt = "Connected." & ChangedText(path) & Spaced(DataFileFacts(p(0)))
                clr = CLR_GREEN_600
            Case "none"
                txt = "Not connected. This copy isn't linked to one."
                clr = CLR_WARN_TEXT
            Case "missing"
                txt = "Not found. The file has been moved or renamed, or this computer can't reach its folder."
                clr = CLR_ERROR
            Case Else
                txt = "Can't be opened. The file is there, but it is damaged, locked by another program or not the file it was."
                clr = CLR_ERROR
        End Select
        frm.Controls("txtPath" & i).Value = IIf(Len(path) > 0, path, "No file")
        frm.Controls("lblState" & i).Caption = Replace(txt, "&", "&&")
        frm.Controls("lblDot" & i).ForeColor = Th(clr)
    Next
    strays = StrayFiles()
    If Len(strays) > 0 Then
        ShowAlert frm, "alNote", "Some tables are still linked to " & Replace(ShortText(strays, 150), "&", "&&") & _
            ". Choose Change on the first file and pick it again.", "warning"
    ElseIf m_changed Then
        ShowAlert frm, "alNote", "This copy now uses the file you chose.", "success"
    Else
        HideAlert frm, "alNote"
    End If
    m_changed = False
    DoCmd.Hourglass False
    Exit Sub
Fail:
    n = Err.Number: d = Err.Description: src = Err.Source
    DoCmd.Hourglass False
    Err.Number = n: Err.Description = d: Err.Source = src
    RaiseAgain "modDataFiles.DataFilesShow", "file " & i
End Sub

' Whether file key can be used right now: "ok", "none" (not linked),
' "missing" (no file there) or "closed" (there, but it doesn't open).
Public Function DataFileState(ByVal key As String) As String
    Dim probe As String
    probe = Entry(key)(2)
    If Len(KitBackendPath(probe)) = 0 Then
        DataFileState = "none"
    ElseIf KitBackendReachable(probe) Then
        DataFileState = "ok"
    ElseIf FileExists(KitBackendPath(probe)) Then
        DataFileState = "closed"
    Else
        DataFileState = "missing"
    End If
End Function

' Point this copy at another file for key: steps 1 to 6 at the top of the
' module.
' Returns True when the app is about to start again on the new file; False
' when nothing changed (not allowed, cancelled, refused or put back), having
' said why.
' Errors: those of the checks before anything is changed.
Public Function DataFileChange(ByVal key As String) As Boolean
    Dim p() As String, oldPath As String, path As String, why As String, people As String
    Dim v As Variant, f As Variant, follow As Variant, n As Long, d As String, src As String, back As Boolean
    p = Entry(key)
    why = DataFileWho(key)
    If Len(why) > 0 Then Tell why, vbInformation: Exit Function
    oldPath = KitBackendPath(p(2))
    path = AskForFile("Choose the " & p(1), oldPath)
    If Len(path) = 0 Then Exit Function
    If StrComp(path, oldPath, vbTextCompare) = 0 And Len(StrayFiles()) = 0 Then
        Tell "This copy already uses that file.", vbInformation
        Exit Function
    End If
    DoCmd.Hourglass True
    why = DataFileProblem(key, path)
    DoCmd.Hourglass False
    If Len(why) > 0 Then
        Tell why & vbCrLf & vbCrLf & "Nothing was changed." & IIf(Len(oldPath) > 0, " This copy still uses:" & vbCrLf & oldPath, ""), vbExclamation
        Exit Function
    End If
    follow = DataFileFollow(key, path)
    If Not AskYes(ChangeQuestion(key, p(1), path, follow)) Then Exit Function

    On Error GoTo Fail
    people = PathsNow()
    SaveBefore people
    DataFileUse key, path
    For Each v In follow
        f = Split(v, "|")
        DataFileUse CStr(f(0)), CStr(f(1))
    Next
    DataFilesAfter PeopleMoved(people)
    DataFileChange = True
    Exit Function
Fail:
    n = Err.Number: d = Err.Description: src = Err.Source
    back = LinkBack(people)
    If back Then SaveBefore ""
    Err.Number = n: Err.Description = d: Err.Source = src
    LogError "modDataFiles.DataFileChange", key & ": " & path
    DoCmd.Hourglass False
    Tell "This copy couldn't be linked to that file (error " & n & "), and the error log has the details." & vbCrLf & vbCrLf & _
        IIf(back, "It still uses the files it used before.", "It couldn't be linked back to all of its files either. Close " & _
        APP_NAME & " and open it again: it tries again as it starts."), vbExclamation
End Function

' The question before a change: the file, what follows from it, and what else
' changes with it.
Private Function ChangeQuestion(ByVal key As String, ByVal title As String, ByVal path As String, ByVal follow As Variant) As String
    Dim s As String, v As Variant, f As Variant, notes As String
    s = "Use this file as the " & title & "?" & vbCrLf & path
    For Each v In follow
        f = Split(v, "|")
        If Len(f(1)) > 0 Then
            s = s & vbCrLf & vbCrLf & "The " & Entry(CStr(f(0)))(1) & " kept with it is used too:" & vbCrLf & f(1)
        Else
            s = s & vbCrLf & vbCrLf & "There is no " & Entry(CStr(f(0)))(1) & " with it, so this copy won't be linked to one until you choose it here."
        End If
    Next
    notes = DataFileNotes(key, path)
    If Len(notes) > 0 Then s = s & vbCrLf & vbCrLf & notes
    ChangeQuestion = s & vbCrLf & vbCrLf & "Only this copy changes. " & APP_NAME & " then starts again with it."
End Function

' ---------------------------------------------------------------------------
' Starting again, and going back
' ---------------------------------------------------------------------------

' The app has started with the files it is linked to: forget the ones before.
' Call it from the start-up once nothing can stop the app opening.
Public Sub DataFilesSettled()
    If Len(BeforeText()) = 0 Then Exit Sub
    SaveBefore ""
    m_changed = True
End Sub

' The app can't open with the files it is linked to. When they were just
' changed, link the ones it used before again.
' Returns True when it did, having said so: start up again. False when the
' files weren't just changed, or the ones before can't be linked (said too;
' the next start tries again).
Public Function DataFilesPutBack() As Boolean
    Dim s As String
    s = BeforeText()
    If Len(s) = 0 Then Exit Function
    If s = PathsNow() And Len(StrayFiles()) = 0 Then SaveBefore "": Exit Function
    If Not LinkBack(s) Then
        Tell APP_NAME & " couldn't open with the file just chosen, and it couldn't go back to the one before it, which may have " & _
            "been moved. Put that file back where it was, or ask your administrator:" & vbCrLf & Split(Split(s, vbLf)(0), "|")(1), vbExclamation
        Exit Function
    End If
    SaveBefore ""
    Tell APP_NAME & " couldn't open with the file just chosen, so this copy went back to the files it used before.", vbInformation
    DataFilesPutBack = True
End Function

' Link every file to where s ("key|path" lines) says it was. True when all of
' them are; a failure is logged and the rest are still tried.
Private Function LinkBack(ByVal s As String) As Boolean
    Dim v As Variant
    LinkBack = True
    If Len(s) = 0 Then Exit Function
    For Each v In Split(s, vbLf)
        If Not UseLogged(CStr(Split(v, "|")(0)), CStr(Split(v, "|")(1))) Then LinkBack = False
    Next
End Function

Private Function UseLogged(ByVal key As String, ByVal path As String) As Boolean
    On Error GoTo Fail
    DataFileUse key, path
    UseLogged = True
    Exit Function
Fail:
    LogError "modDataFiles.UseLogged", key & ": " & path
End Function

' Where every file is now, "key|path" lines in DataFilesList's order.
Private Function PathsNow() As String
    Dim it As Variant, p() As String
    For Each it In DataFilesList()
        p = Split(it, "|")
        PathsNow = PathsNow & IIf(Len(PathsNow) > 0, vbLf, "") & p(0) & "|" & KitBackendPath(p(2))
    Next
End Function

' True when the file people sign in from (key personnel) isn't where before
' (PathsNow) had it.
Private Function PeopleMoved(ByVal before As String) As Boolean
    Dim v As Variant, now As Variant, i As Long
    now = Split(PathsNow(), vbLf)
    For Each v In Split(before, vbLf)
        If Left$(v, 10) = "personnel|" Then PeopleMoved = (StrComp(v, now(i), vbTextCompare) <> 0)
        i = i + 1
    Next
End Function

' The property holding where the files were, "" when none is kept.
Private Function BeforeText() As String
    On Error Resume Next                        ' error 3270: no such property
    BeforeText = CurrentDb.Properties(BEFORE_PROP)
End Function

' Keep s as where the files were; "" forgets it.
' Errors: the engine's, when this front end can't be written.
Private Sub SaveBefore(ByVal s As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next                        ' error 3265: there is none
    db.Properties.Delete BEFORE_PROP
    On Error GoTo 0
    If Len(s) > 0 Then db.Properties.Append db.CreateProperty(BEFORE_PROP, dbMemo, s)
End Sub

' ---------------------------------------------------------------------------
' Helpers
' ---------------------------------------------------------------------------

' DataFilesList's entry for key, as an array (key, title, probe table, what it
' holds). Raises error 5 for a key it doesn't have.
Private Function Entry(ByVal key As String) As Variant
    Dim it As Variant
    For Each it In DataFilesList()
        If Split(it, "|")(0) = key Then Entry = Split(it, "|"): Exit Function
    Next
    Err.Raise 5, "modDataFiles", "There is no data file called " & key & "."
End Function

' A linked Access file that is none of the listed ones (a change cut short, by
' a lost connection say, can leave tables behind), or "".
Private Function StrayFiles() As String
    Dim nm As Variant, it As Variant, path As String, known As Object
    Set known = CreateObject("Scripting.Dictionary")
    known.CompareMode = 1
    For Each it In DataFilesList()
        known(KitBackendPath(CStr(Split(it, "|")(2)))) = True
    Next
    For Each nm In KitLinkedTables()
        path = KitBackendPath(CStr(nm))
        If Not known.Exists(path) Then StrayFiles = path: Exit Function
    Next
End Function

' " Last changed 30 Dec 2026 21:40.", or "" when Windows can't say.
Private Function ChangedText(ByVal path As String) As String
    On Error Resume Next
    ChangedText = " Last changed " & Format$(FileDateTime(path), "d mmm yyyy hh:nn") & "."
End Function

Private Function Spaced(ByVal s As String) As String
    If Len(s) > 0 Then Spaced = " " & s
End Function

' s cut to n characters, from the front: a path's end says the most.
Private Function ShortText(ByVal s As String, ByVal n As Long) As String
    If Len(s) <= n Then ShortText = s Else ShortText = ChrW(8230) & Right$(s, n - 1)
End Function

' Windows' Open window, in the folder of the file used now, or the test's
' pick. "" when cancelled.
Private Function AskForFile(ByVal title As String, ByVal nowPath As String) As String
    If m_test Then AskForFile = m_testPick: Exit Function
    If Len(nowPath) > 0 Then RememberFolder "datafiles", nowPath
    AskForFile = KitPickFile(title, "Access database|*.accdb", "datafiles")
End Function

' A message, or a line in the test's log.
Private Sub Tell(ByVal msg As String, ByVal style As VbMsgBoxStyle)
    If m_test Then
        m_testLog = m_testLog & "MSG: " & Replace(msg, vbCrLf, " ") & vbLf
    Else
        KitMsgBox msg, style, "Data files"
    End If
End Sub

' A question, No unless the person says Yes; or the test's answer.
Private Function AskYes(ByVal msg As String) As Boolean
    If m_test Then
        m_testLog = m_testLog & "ASK: " & Replace(msg, vbCrLf, " ") & vbLf
        AskYes = m_testYes
    Else
        AskYes = (KitMsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, "Data files") = vbYes)
    End If
End Function

' Tests only: from now on Change takes path as the file picked ("" cancels)
' and yes as the answer to its question, and its messages go to
' DataFilesTestLog, which starts empty. The checks and rights stay as they are.
Public Sub DataFilesTestPick(ByVal path As String, ByVal yes As Boolean)
    m_test = True
    m_testPick = path
    m_testYes = yes
    m_testLog = ""
End Sub

' Tests only: a line for each message ("MSG: ") and question ("ASK: ") since
' DataFilesTestPick.
Public Function DataFilesTestLog() As String
    DataFilesTestLog = m_testLog
End Function
