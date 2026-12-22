Attribute VB_Name = "modUI"
Option Explicit

Public UIConverting As Boolean

Public Sub InitializeStudio()
    On Error Resume Next
    If Len(CStr(ThisWorkbook.Worksheets("Home").Range("B2").Value)) = 0 Then CreateHomeUI
    If Len(CStr(ThisWorkbook.Worksheets("Config").Range("B2").Value)) = 0 Then CreateConfigUI
    ThisWorkbook.Worksheets("FrameData").Visible = xlSheetVeryHidden
    GoHome
    On Error GoTo 0
End Sub

Public Sub CreateHomeUI()
    Dim ws As Worksheet, i As Long
    Set ws = ThisWorkbook.Worksheets("Home")
    Application.ScreenUpdating = False
    ws.Cells.UnMerge
    ws.Cells.Clear
    For i = ws.Shapes.Count To 1 Step -1: ws.Shapes(i).Delete: Next i
    With ws.Range("A1:V38")
        .Interior.Color = RGB(21, 22, 24)
        .Font.Name = "Segoe UI"
        .Font.Color = RGB(235, 235, 240)
        .Font.Size = 11
    End With
    ws.Columns("A:V").ColumnWidth = 5
    ws.Rows("1:38").RowHeight = 22
    With ws.Range("B2:U4")
        .Merge: .Value = "Pixel Studio": .Font.Size = 30: .Font.Bold = True
    End With
    With ws.Range("B5:U5")
        .Merge: .Value = "Excel Pixel Animation": .Font.Color = RGB(150, 150, 158): .Font.Size = 12
    End With
    With ws.Range("B8:U21")
        .Merge: .Interior.Color = RGB(31, 32, 35)
        .Borders.Color = RGB(55, 56, 60): .Borders.Weight = xlThin
        .Value = "Import an image, GIF, or video to render it with Excel cells." & vbLf & vbLf & "Recommended: 64 × 36 at 10 FPS"
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .WrapText = True: .Font.Size = 14: .Font.Color = RGB(190, 190, 198)
    End With
    AddHomeButton ws, "UI_ImportImage", "Import Image", "ImportImage", "B24", RGB(33, 115, 70)
    AddHomeButton ws, "UI_ImportVideo", "Import Video", "ImportVideo", "G24", RGB(45, 110, 200)
    AddHomeButton ws, "UI_Play", "Play", "PlayMedia", "L24", RGB(90, 90, 95)
    AddHomeButton ws, "UI_Settings", "Settings", "OpenSettings", "Q24", RGB(90, 90, 95)
    AddHomeButton ws, "UI_Pause", "Pause", "PauseMedia", "B29", RGB(90, 90, 95)
    AddHomeButton ws, "UI_Stop", "Stop", "StopMedia", "G29", RGB(180, 62, 62)
    AddHomeButton ws, "UI_Loop", "Loop", "ToggleLoop", "L29", RGB(90, 90, 95)
    AddHomeButton ws, "UI_Canvas", "Open Canvas", "OpenCanvas", "Q29", RGB(90, 90, 95)
    With ws.Range("B35:U36")
        .Merge: .Value = "Ready": .Name = "HomeStatus"
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Font.Color = RGB(155, 155, 165)
    End With
    Application.ScreenUpdating = True
End Sub

Private Sub AddHomeButton(ByVal ws As Worksheet, ByVal shapeName As String, ByVal caption As String, ByVal macroName As String, ByVal anchor As String, ByVal fillColor As Long)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range(anchor).Left, ws.Range(anchor).Top, 130, 42)
    With shp
        .Name = shapeName: .TextFrame2.TextRange.Text = caption
        .TextFrame2.TextRange.Font.Name = "Segoe UI": .TextFrame2.TextRange.Font.Size = 12
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = vbWhite
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .Fill.ForeColor.RGB = fillColor: .Line.Visible = msoFalse
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroName
    End With
End Sub

Public Sub SetHomeStatus(ByVal statusText As String)
    On Error Resume Next
    ThisWorkbook.Worksheets("Home").Range("HomeStatus").Value = statusText
    On Error GoTo 0
End Sub

Public Sub GoHome()
    ThisWorkbook.Worksheets("Home").Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 90
End Sub

Public Sub OpenCanvas()
    ThisWorkbook.Worksheets("Canvas").Activate
End Sub
