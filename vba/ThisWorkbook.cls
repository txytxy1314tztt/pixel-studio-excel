Option Explicit

Private Sub Workbook_Open()
    InitializeStudio
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    StopMedia
    On Error GoTo 0
End Sub
