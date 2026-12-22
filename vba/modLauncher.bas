Attribute VB_Name = "modLauncher"
Option Explicit

Private Function GetPythonPath() As String
    Dim configured As String
    configured = Trim$(CStr(ThisWorkbook.Worksheets("Config").Range("C20").Value))
    If configured <> "" And Dir(configured) <> "" Then
        GetPythonPath = configured
    Else
        GetPythonPath = "python"
    End If
End Function

Private Function RunConverter(ByVal scriptName As String) As Boolean
    Dim shell As Object
    Dim pythonPath As String, scriptPath As String, exePath As String
    Dim markerPath As String, command As String
    Dim exitCode As Long

    On Error GoTo ErrorHandler
    markerPath = ThisWorkbook.Path & "\output\conversion_success.flag"
    Select Case scriptName
        Case "image_converter.py": exePath = ThisWorkbook.Path & "\bin\ImageConverter.exe"
        Case "video_converter.py": exePath = ThisWorkbook.Path & "\bin\VideoConverter.exe"
        Case Else: Err.Raise 5301, , "Unknown converter."
    End Select
    If Dir(exePath) <> "" Then
        command = """" & exePath & """"
    Else
        pythonPath = GetPythonPath()
        scriptPath = ThisWorkbook.Path & "\scripts\" & scriptName
        If Dir(scriptPath) = "" Then Err.Raise 5302, , "Converter script was not found."
        command = """" & pythonPath & """ """ & scriptPath & """"
    End If
    If Dir(markerPath) <> "" Then Kill markerPath
    UIConverting = True
    SetHomeStatus "Converting media..."
    Set shell = CreateObject("WScript.Shell")
    shell.CurrentDirectory = ThisWorkbook.Path
    exitCode = shell.Run(command, 1, True)
    UIConverting = False
    If exitCode <> 0 Or Dir(markerPath) = "" Then
        SetHomeStatus "Conversion cancelled or failed"
        Exit Function
    End If
    Kill markerPath
    LoadConvertedData
    SetHomeStatus "Conversion completed"
    RunConverter = True
    Exit Function
ErrorHandler:
    UIConverting = False
    SetHomeStatus "Conversion error"
    MsgBox Err.Description, vbExclamation, "Pixel Studio"
End Function

Public Sub ImportImage()
    If PlayerIsBusy Then MsgBox "Stop playback before importing media.", vbInformation: Exit Sub
    If RunConverter("image_converter.py") Then
        RenderLoadedImage
        ThisWorkbook.Worksheets("Canvas").Activate
    End If
End Sub

Public Sub ImportVideo()
    If PlayerIsBusy Then MsgBox "Stop playback before importing media.", vbInformation: Exit Sub
    If RunConverter("video_converter.py") Then
        ThisWorkbook.Worksheets("Canvas").Activate
        MsgBox "Video frames are ready. Click Play to start.", vbInformation, "Pixel Studio"
    End If
End Sub
