Attribute VB_Name = "modRender"
Option Explicit

Private PreviousRows() As String
Private CacheReady As Boolean

Public Sub ResetRenderCache()
    CacheReady = False
    Erase PreviousRows
End Sub

Private Function HexToExcelColor(ByVal colorHex As String) As Long
    Dim r As Long, g As Long, b As Long
    r = CLng("&H" & Mid$(colorHex, 1, 2))
    g = CLng("&H" & Mid$(colorHex, 3, 2))
    b = CLng("&H" & Mid$(colorHex, 5, 2))
    HexToExcelColor = RGB(r, g, b)
End Function

Public Sub RenderFrameIndex(ByVal frameIndex As Long, Optional ByVal forceFull As Boolean = False)
    Dim ws As Worksheet
    Dim y As Long, x As Long, runStart As Long
    Dim currentRow As String, colorHex As String

    If Not FramesLoaded Then Err.Raise 5101, , "No converted media is loaded."
    If frameIndex < 0 Or frameIndex >= FrameCount Then Err.Raise 5102, , "Frame index is out of range."
    Set ws = ThisWorkbook.Worksheets("Canvas")

    If Not CacheReady Then
        ReDim PreviousRows(0 To FrameHeight - 1)
        forceFull = True
    End If

    Application.ScreenUpdating = False
    For y = 0 To FrameHeight - 1
        currentRow = FrameRows(frameIndex, y)
        If forceFull Or Not CacheReady Or currentRow <> PreviousRows(y) Then
            x = 0
            Do While x < FrameWidth
                colorHex = Mid$(currentRow, x * 6 + 1, 6)
                runStart = x
                Do While x + 1 < FrameWidth
                    If Mid$(currentRow, (x + 1) * 6 + 1, 6) <> colorHex Then Exit Do
                    x = x + 1
                Loop
                ws.Cells(y + 1, runStart + 1).Resize(1, x - runStart + 1).Interior.Color = HexToExcelColor(colorHex)
                x = x + 1
            Loop
            PreviousRows(y) = currentRow
        End If
    Next y
    CacheReady = True
    Application.ScreenUpdating = True
    DoEvents
End Sub

Public Sub RenderLoadedImage()
    If Not FramesLoaded Then Exit Sub
    RenderFrameIndex 0, True
    SetPlayerStatus "Image loaded", 1
End Sub
