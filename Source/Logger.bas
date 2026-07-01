Attribute VB_Name = "Logger"
Option Explicit

' =============================================================================
' AR-REPORT-PRO Logger
' -----------------------------------------------------------------------------
' Single responsibility: write session, info, warning, success, and error logs.
' This module does not show messages, read Excel, edit Word documents, or handle
' placeholder replacement.
' =============================================================================

Private mLogFilePath As String

Public Function StartLog() As Boolean
    On Error GoTo CleanFail

    If Not InitializeLogFile() Then
        StartLog = False
        Exit Function
    End If

    StartLog = WriteLog("START", Config.APP_NAME & " " & Config.APP_VERSION & " session started.")
    Exit Function

CleanFail:
    StartLog = False
End Function

Public Function EndLog(Optional ByVal message As String = "Session ended.") As Boolean
    EndLog = WriteLog("END", message)
End Function

Public Function Info(ByVal message As String) As Boolean
    Info = WriteLog("INFO", message)
End Function

Public Function Success(ByVal message As String) As Boolean
    Success = WriteLog("SUCCESS", message)
End Function

Public Function Warn(ByVal message As String) As Boolean
    Warn = WriteLog("WARN", message)
End Function

Public Function ErrorLog(ByVal sourceName As String, ByVal errorNumber As Long, _
                         ByVal errorDescription As String) As Boolean
    ErrorLog = WriteLog("ERROR", sourceName & " | " & CStr(errorNumber) & " | " & errorDescription)
End Function

Public Function CurrentLogFilePath() As String
    CurrentLogFilePath = mLogFilePath
End Function

Private Function InitializeLogFile() As Boolean
    On Error GoTo CleanFail

    If Len(mLogFilePath) > 0 Then
        InitializeLogFile = True
        Exit Function
    End If

    If Not FileManager.EnsureLogsFolder() Then
        InitializeLogFile = False
        Exit Function
    End If

    mLogFilePath = Config.GetLogFilePath()
    InitializeLogFile = (Len(mLogFilePath) > 0)
    Exit Function

CleanFail:
    InitializeLogFile = False
End Function

Private Function WriteLog(ByVal levelName As String, ByVal message As String) As Boolean
    On Error GoTo CleanFail

    Dim fileNumber As Integer

    If Not InitializeLogFile() Then
        WriteLog = False
        Exit Function
    End If

    fileNumber = FreeFile
    Open mLogFilePath For Append As #fileNumber
    Print #fileNumber, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " [" & levelName & "] " & message
    Close #fileNumber

    WriteLog = True
    Exit Function

CleanFail:
    On Error Resume Next
    If fileNumber <> 0 Then Close #fileNumber
    WriteLog = False
End Function
