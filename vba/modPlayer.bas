Attribute VB_Name = "modPlayer"
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Public FrameWidth As Long
Public FrameHeight As Long
Public FrameCount As Long
Public FrameFPS As Double
Public PlaybackSpeed As Double
Public FramesLoaded As Boolean
Public FrameRows() As String

Private IsPlaying As Boolean
Private IsPaused As Boolean
Private StopRequested As Boolean
Private LoopEnabled As Boolean
Private CurrentFrame As Long

Private Function CsvValue(ByVal lineText As String) As String
    Dim parts As Variant
    parts = Split(lineText, ",", 2)
    If UBound(parts) >= 1 Then CsvValue = Replace(parts(1), """", "")
End Function

Public Sub LoadConvertedData()
    Dim fso As Object, stream As Object
    Dim basePath As String, lineText As String
    Dim parts As Variant, key As String, value As String
    Dim frameIndex As Long, rowIndex As Long

    basePath = ThisWorkbook.Path & "\output\"
    If Dir(basePath & "metadata.csv") = "" Or Dir(basePath & "frames.csv") = "" Then
        Err.Raise 5201, , "Converted frame files were not found."
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set stream = fso.OpenTextFile(basePath & "metadata.csv", 1, False, 0)
    If Not stream.AtEndOfStream Then stream.ReadLine
    Do While Not stream.AtEndOfStream
        lineText = stream.ReadLine
        parts = Split(lineText, ",", 2)
        If UBound(parts) >= 1 Then
            key = Replace(parts(0), """", "")
            value = Replace(parts(1), """", "")
            Select Case key
                Case "Width": FrameWidth = CLng(value)
                Case "Height": FrameHeight = CLng(value)
                Case "FrameCount": FrameCount = CLng(value)
                Case "FPS": FrameFPS = CDbl(value)
                Case "Speed": PlaybackSpeed = CDbl(value)
            End Select
        End If
    Loop
    stream.Close

    If FrameWidth < 1 Or FrameHeight < 1 Or FrameCount < 1 Then Err.Raise 5202, , "Converted metadata is invalid."
    If FrameFPS <= 0 Then FrameFPS = 10
    If PlaybackSpeed <= 0 Then PlaybackSpeed = 1
    ReDim FrameRows(0 To FrameCount - 1, 0 To FrameHeight - 1)

    Set stream = fso.OpenTextFile(basePath & "frames.csv", 1, False, 0)
    If Not stream.AtEndOfStream Then stream.ReadLine
    Do While Not stream.AtEndOfStream
        lineText = stream.ReadLine
        parts = Split(lineText, ",", 3)
        If UBound(parts) = 2 Then
            frameIndex = CLng(parts(0))
            rowIndex = CLng(parts(1))
            If frameIndex >= 0 And frameIndex < FrameCount And rowIndex >= 0 And rowIndex < FrameHeight Then
                FrameRows(frameIndex, rowIndex) = Replace(parts(2), """", "")
            End If
        End If
    Loop
    stream.Close

    FramesLoaded = True
    CurrentFrame = 0
    ResetRenderCache
    CreateCanvas FrameWidth, FrameHeight
    SetPlayerStatus "Ready", 0
End Sub

Public Sub SetPlayerStatus(ByVal statusText As String, ByVal shownFrame As Long)
    Dim ws As Worksheet, statusRow As Long
    Set ws = ThisWorkbook.Worksheets("Canvas")
    statusRow = FrameHeight + 2
    ws.Range("A" & statusRow).Value = statusText
    ws.Range("A" & statusRow + 1).Value = "Frame: " & shownFrame & " / " & FrameCount
    ws.Range("A" & statusRow + 2).Value = "Loop: " & IIf(LoopEnabled, "ON", "OFF")
    SetHomeStatus statusText
End Sub

Private Sub ResponsiveDelay(ByVal delayMs As Long)
    Dim elapsed As Long
    For elapsed = 1 To delayMs Step 10
        DoEvents
        If StopRequested Or IsPaused Then Exit Sub
        Sleep 10
    Next elapsed
End Sub

Public Sub PlayMedia()
    Dim delayMs As Long
    If Not FramesLoaded Then
        MsgBox "Import an image or video first.", vbInformation, "Pixel Studio"
        Exit Sub
    End If
    If FrameCount = 1 Then
        RenderFrameIndex 0, True
        SetPlayerStatus "Image loaded", 1
        Exit Sub
    End If
    If IsPlaying Then
        IsPaused = False
        SetPlayerStatus "Playing", CurrentFrame + 1
        Exit Sub
    End If

    On Error GoTo ErrorHandler
    IsPlaying = True
    IsPaused = False
    StopRequested = False
    delayMs = CLng(1000# / (FrameFPS * PlaybackSpeed))
    If delayMs < 10 Then delayMs = 10
    ThisWorkbook.Worksheets("Canvas").Activate

    Do
        DoEvents
        If StopRequested Then Exit Do
        If IsPaused Then
            Sleep 20
        Else
            RenderFrameIndex CurrentFrame, (CurrentFrame = 0)
            SetPlayerStatus "Playing", CurrentFrame + 1
            ResponsiveDelay delayMs
            If StopRequested Then Exit Do
            CurrentFrame = CurrentFrame + 1
            If CurrentFrame >= FrameCount Then
                If LoopEnabled Then
                    CurrentFrame = 0
                Else
                    Exit Do
                End If
            End If
        End If
    Loop

    If StopRequested Then
        CurrentFrame = 0
        ClearCanvas
        SetPlayerStatus "Stopped", 0
    Else
        CurrentFrame = FrameCount - 1
        SetPlayerStatus "Completed", FrameCount
    End If
    IsPlaying = False
    IsPaused = False
    StopRequested = False
    Exit Sub
ErrorHandler:
    IsPlaying = False
    IsPaused = False
    StopRequested = False
    MsgBox Err.Description, vbExclamation, "Pixel Studio"
End Sub

Public Sub PauseMedia()
    If IsPlaying Then
        IsPaused = True
        SetPlayerStatus "Paused", CurrentFrame + 1
    End If
End Sub

Public Sub StopMedia()
    StopRequested = True
    IsPaused = False
    If Not IsPlaying Then
        CurrentFrame = 0
        If FramesLoaded Then ClearCanvas
        SetPlayerStatus "Stopped", 0
        StopRequested = False
    End If
End Sub

Public Sub ToggleLoop()
    LoopEnabled = Not LoopEnabled
    SetPlayerStatus IIf(IsPlaying, "Playing", "Ready"), IIf(FramesLoaded, CurrentFrame + 1, 0)
End Sub

Public Function PlayerIsBusy() As Boolean
    PlayerIsBusy = IsPlaying
End Function
