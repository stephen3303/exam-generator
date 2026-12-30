Option Compare Database
Option Explicit

' Exam Generator shell: the sidebar and the page host sfPage (ShellBuild).
' Its events go to the kit's modKitShell, which swaps pages from the timer
' (QueueNav), never while one of their own events is running. The splash
' opens it and stays over it while Form_Load finds the data file, signs the
' user in and reads their roles (AppStart, modSignIn); a user who can't
' use the app is told why and it closes.
'
' Owner: the shell (build phase 1). Depends on: modDataFiles, modErrors, modSignIn; the
' kit's modKitShell, modKitUI.

Private Sub Form_Load()
    Dim stage As String
    On Error GoTo Err_Handler
    DoCmd.Maximize
    stage = "start up"
    If Not AppStart() Then
        DoCmd.Quit acQuitSaveNone
        Exit Sub
    End If
    stage = "open the shell"
    DataFilesSettled                        ' the files it is linked to work: nothing to go back to
    SplashStatus "Opening the dashboard" & ChrW(8230)
    ShellLoad Me
    ShowPagesForRoles Me
    Exit Sub
Err_Handler:
    HandleError "frmMain.Form_Load", stage
    If stage = "start up" Then DoCmd.Quit acQuitSaveNone
End Sub

' A resize doesn't fire a table's OnCurrent, so recheck which tables need a
' scroll bar on every page shown (GridScrollAll).
Private Sub Form_Resize()
    On Error GoTo Err_Handler
    GridScrollAll Me
    Exit Sub
Err_Handler:
    HandleError "frmMain.Form_Resize"
End Sub

' Key of the page being shown (SetPalette reopens on it; the error log and
' KitHelp read it).
Public Property Get PageKey() As String
    PageKey = ShellPageKey()
End Property

' Go to page key once the calling event has finished. Not while the current
' page refuses to be left (CanLeavePage).
Public Sub QueueNav(ByVal key As String)
    ShellQueue Me, key
End Sub

' Reopen the window on page pg (after a palette switch).
Public Sub Reopen(ByVal pg As String)
    ShellReopen Me, pg
End Sub

' True when the current page can be swapped or closed.
Public Function CanLeavePage() As Boolean
    CanLeavePage = ShellCanLeave(Me)
End Function

' The page to show for key (the shell's RoutePage hook): a page the signed-in
' person's roles don't allow (Ctrl+K, a link) goes to the dashboard.
Public Function RoutePage(ByVal key As String) As String
    On Error GoTo Err_Handler
    If PageAllowed(key) Then RoutePage = key Else RoutePage = "dash"
    Exit Function
Err_Handler:
    HandleError "frmMain.RoutePage", key
    RoutePage = "dash"
End Function

' The form for a page no sidebar item opens (the shell's PageForm hook):
' My settings (a bottom link), its Data files page, and the question editor
' (opened from the question bank).
Public Function PageForm(ByVal key As String) As String
    On Error GoTo Err_Handler
    Select Case key
        Case "settings": PageForm = "pgMySettings"
        Case "datafiles": PageForm = "pgDataFiles"
        Case "qedit": PageForm = "pgQuestionEdit"
    End Select
    Exit Function
Err_Handler:
    HandleError "frmMain.PageForm", key
End Function

' Closing the window: not while the page refuses to be left, so Access
' doesn't drop the page's unsaved record or ask "close anyway?".
Private Sub Form_Unload(Cancel As Integer)
    On Error GoTo Err_Handler
    Cancel = Not ShellCanLeave(Me)
    Exit Sub
Err_Handler:
    HandleError "frmMain.Form_Unload"
End Sub

Private Sub Form_Timer()
    On Error GoTo Err_Handler
    ShellTimer Me
    Exit Sub
Err_Handler:
    HandleError "frmMain.Form_Timer"
End Sub
