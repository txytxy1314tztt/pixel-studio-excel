Attribute VB_Name = "modSettings"
Option Explicit

Public Sub CreateConfigUI()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Config")
    ws.Cells.Clear
    ws.Range("A1:H30").Interior.Color = RGB(247, 248, 250)
    ws.Range("A1:H30").Font.Name = "Segoe UI"
    ws.Columns("A:A").ColumnWidth = 3
    ws.Columns("B:B").ColumnWidth = 24
    ws.Columns("C:C").ColumnWidth = 18
    ws.Columns("D:H").ColumnWidth = 14
    ws.Rows("1:30").RowHeight = 23

    With ws.Range("B2:H3")
        .Merge
        .Value = "Pixel Studio Settings"
        .Font.Size = 22
        .Font.Bold = True
        .Font.Color = RGB(28, 28, 30)
        .VerticalAlignment = xlCenter
    End With
    ws.Range("B5").Value = "Parameter"
    ws.Range("C5").Value = "Value"
    With ws.Range("B5:C5")
        .Interior.Color = RGB(44, 62, 80)
        .Font.Color = vbWhite
        .Font.Bold = True
    End With
    ws.Range("B6:B12").Value = Application.Transpose(Array("Width", "Height", "FPS", "Color mode", "Playback speed", "Maximum duration (s)", "Render mode"))
    ws.Range("C6:C12").Value = Application.Transpose(Array(64, 36, 10, "RGB", 1, 10, "OPTIMIZED"))
    ws.Range("C6:C12").Interior.Color = RGB(255, 248, 220)
    ws.Range("B14:H14").Merge
    ws.Range("B14").Value = "Supported resolutions: 32×18, 64×36, 128×72, 256×144. Higher settings reduce the maximum safe frame count."
    ws.Range("B14").Font.Color = RGB(100, 100, 105)
    ws.Range("B14").Font.Italic = True
    ws.Range("B14").WrapText = True
    ws.Rows(14).RowHeight = 42

    ws.Range("B20").Value = "Development python.exe (optional)"
    ws.Range("C20").Value = ""
    ws.Range("C20").Interior.Color = RGB(255, 248, 220)
    ws.Range("C20").NumberFormat = "@"

    AddConfigButton ws, "Apply_Settings", "Apply Settings", "ApplySettings", ws.Range("B16").Left, ws.Range("B16").Top, RGB(33, 115, 70)
    AddConfigButton ws, "Back_Home", "Back to Home", "GoHome", ws.Range("D16").Left, ws.Range("D16").Top, RGB(80, 82, 86)
    ws.Activate
    ActiveWindow.DisplayGridlines = False
End Sub

Private Sub AddConfigButton(ByVal ws As Worksheet, ByVal shapeName As String, ByVal caption As String, ByVal macroName As String, ByVal leftPos As Double, ByVal topPos As Double, ByVal fillColor As Long)
    Dim shp As Shape
    On Error Resume Next
    ws.Shapes(shapeName).Delete
    On Error GoTo 0
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, 125, 34)
    With shp
        .Name = shapeName
        .TextFrame2.TextRange.Text = caption
        .TextFrame2.TextRange.Font.Name = "Segoe UI"
        .TextFrame2.TextRange.Font.Size = 11
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = vbWhite
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .Fill.ForeColor.RGB = fillColor
        .Line.Visible = msoFalse
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroName
    End With
End Sub

Public Sub ApplySettings()
    Dim ws As Worksheet
    Dim widthValue As Long, heightValue As Long, fpsValue As Long
    Dim speedValue As Double, durationValue As Double
    Dim modeValue As String, renderValue As String
    Dim fileNumber As Integer, settingsPath As String

    Set ws = ThisWorkbook.Worksheets("Config")
    widthValue = CLng(ws.Range("C6").Value)
    heightValue = CLng(ws.Range("C7").Value)
    fpsValue = CLng(ws.Range("C8").Value)
    modeValue = UCase$(Trim$(CStr(ws.Range("C9").Value)))
    speedValue = CDbl(ws.Range("C10").Value)
    durationValue = CDbl(ws.Range("C11").Value)
    renderValue = UCase$(Trim$(CStr(ws.Range("C12").Value)))

    If Not ((widthValue = 32 And heightValue = 18) Or (widthValue = 64 And heightValue = 36) Or (widthValue = 128 And heightValue = 72) Or (widthValue = 256 And heightValue = 144)) Then
        MsgBox "Choose a supported 16:9 resolution.", vbExclamation, "Pixel Studio": Exit Sub
    End If
    If fpsValue < 1 Or fpsValue > 20 Then MsgBox "FPS must be between 1 and 20.", vbExclamation: Exit Sub
    If modeValue <> "RGB" And modeValue <> "GRAYSCALE" And modeValue <> "MONOCHROME" Then MsgBox "Color mode must be RGB, GRAYSCALE, or MONOCHROME.", vbExclamation: Exit Sub
    If speedValue < 0.5 Or speedValue > 2 Then MsgBox "Playback speed must be between 0.5 and 2.", vbExclamation: Exit Sub
    If durationValue < 1 Or durationValue > 30 Then MsgBox "Maximum duration must be between 1 and 30 seconds.", vbExclamation: Exit Sub
    If renderValue <> "OPTIMIZED" And renderValue <> "FULL" Then MsgBox "Render mode must be OPTIMIZED or FULL.", vbExclamation: Exit Sub

    settingsPath = ThisWorkbook.Path & "\output\settings.csv"
    If Dir(ThisWorkbook.Path & "\output", vbDirectory) = "" Then MkDir ThisWorkbook.Path & "\output"
    fileNumber = FreeFile
    Open settingsPath For Output As #fileNumber
    Print #fileNumber, "Parameter,Value"
    Print #fileNumber, "Width," & widthValue
    Print #fileNumber, "Height," & heightValue
    Print #fileNumber, "FPS," & fpsValue
    Print #fileNumber, "ColorMode," & modeValue
    Print #fileNumber, "Speed," & Replace(CStr(speedValue), Application.DecimalSeparator, ".")
    Print #fileNumber, "MaxDuration," & Replace(CStr(durationValue), Application.DecimalSeparator, ".")
    Print #fileNumber, "RenderMode," & renderValue
    Close #fileNumber
    MsgBox "Settings saved.", vbInformation, "Pixel Studio"
End Sub

Public Sub OpenSettings()
    ThisWorkbook.Worksheets("Config").Activate
End Sub
