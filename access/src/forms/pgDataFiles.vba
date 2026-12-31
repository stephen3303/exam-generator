Option Compare Database
Option Explicit

' Data files (BuildDataFilesPage in modDataFiles builds it): a page of My
' settings, for everyone. A card for each shared file this copy is linked to,
' with its path, whether it opens and Change. The work and the rules are in
' modDataFiles and modDataFilesApp.

Public Property Get HelpTopic() As String
    HelpTopic = "settings.files"
End Property

Private Sub Form_Load()
    On Error GoTo Err_Handler
    DataFilesShow Me
    Exit Sub
Err_Handler:
    HandleError "pgDataFiles.Form_Load"
End Sub

' A card's Change. When it goes through, the main window opens again on this
' page (from its timer, once this has finished).
Public Function ChangeFile(ByVal key As String)
    On Error GoTo Err_Handler
    If Not DataFileChange(key) Then DataFilesShow Me
    Exit Function
Err_Handler:
    HandleError "pgDataFiles.ChangeFile", key
End Function

Private Sub btnCheck_Click()
    On Error GoTo Err_Handler
    DataFilesShow Me
    KitToast "Checked the files again", "info"
    Exit Sub
Err_Handler:
    HandleError "pgDataFiles.btnCheck_Click"
End Sub

Private Sub btnBack_Click()
    On Error GoTo Err_Handler
    NavTo "settings"
    Exit Sub
Err_Handler:
    HandleError "pgDataFiles.btnBack_Click"
End Sub
