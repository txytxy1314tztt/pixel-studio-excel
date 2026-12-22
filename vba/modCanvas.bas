Attribute VB_Name = "modCanvas"
Option Explicit

Public Sub CreateCanvas(Optional ByVal canvasWidth As Long = 64, Optional ByVal canvasHeight As Long = 36)
    Dim ws As Worksheet
    Dim pixelArea As Range

    If canvasWidth < 1 Or canvasHeight < 1 Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("Canvas")

    Application.ScreenUpdating = False
    ws.Cells.Clear
    Set pixelArea = ws.Range("A1").Resize(canvasHeight, canvasWidth)
    pixelArea.ColumnWidth = 2
    pixelArea.RowHeight = 12
    pixelArea.Interior.Color = RGB(0, 0, 0)
    pixelArea.Borders.LineStyle = xlNone

    With ws.Range("A" & canvasHeight + 2)
        .Value = "Stopped"
        .Font.Name = "Segoe UI"
        .Font.Size = 11
        .Font.Color = RGB(90, 90, 90)
    End With
    ws.Range("A" & canvasHeight + 3).Value = "Frame: 0"
    ws.Range("A" & canvasHeight + 4).Value = "Loop: OFF"
    AddCanvasButton ws, "Canvas_Play", "Play", "PlayMedia", ws.Range("A" & canvasHeight + 6).Left, ws.Range("A" & canvasHeight + 6).Top, RGB(33, 115, 70)
    AddCanvasButton ws, "Canvas_Pause", "Pause", "PauseMedia", ws.Range("H" & canvasHeight + 6).Left, ws.Range("H" & canvasHeight + 6).Top, RGB(210, 145, 35)
    AddCanvasButton ws, "Canvas_Stop", "Stop", "StopMedia", ws.Range("O" & canvasHeight + 6).Left, ws.Range("O" & canvasHeight + 6).Top, RGB(190, 55, 55)
    AddCanvasButton ws, "Canvas_Loop", "Loop", "ToggleLoop", ws.Range("V" & canvasHeight + 6).Left, ws.Range("V" & canvasHeight + 6).Top, RGB(45, 110, 200)
    AddCanvasButton ws, "Canvas_Home", "Home", "GoHome", ws.Range("AC" & canvasHeight + 6).Left, ws.Range("AC" & canvasHeight + 6).Top, RGB(80, 82, 86)
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 80
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ws.Range("A1").Select
    Application.ScreenUpdating = True
End Sub

Private Sub AddCanvasButton(ByVal ws As Worksheet, ByVal shapeName As String, ByVal caption As String, ByVal macroName As String, ByVal leftPos As Double, ByVal topPos As Double, ByVal fillColor As Long)
    Dim shp As Shape
    On Error Resume Next
    ws.Shapes(shapeName).Delete
    On Error GoTo 0
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, 72, 30)
    With shp
        .Name = shapeName
        .TextFrame2.TextRange.Text = caption
        .TextFrame2.TextRange.Font.Name = "Segoe UI"
        .TextFrame2.TextRange.Font.Size = 10
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = vbWhite
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .Fill.ForeColor.RGB = fillColor
        .Line.Visible = msoFalse
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroName
    End With
End Sub

Public Sub ClearCanvas()
    Dim w As Long, h As Long
    w = IIf(FrameWidth > 0, FrameWidth, 64)
    h = IIf(FrameHeight > 0, FrameHeight, 36)
    ThisWorkbook.Worksheets("Canvas").Range("A1").Resize(h, w).Interior.Color = RGB(0, 0, 0)
    ResetRenderCache
End Sub
