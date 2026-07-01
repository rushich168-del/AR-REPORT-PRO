Attribute VB_Name = "Main"
Option Explicit

' Entry point macros only. Workflow logic belongs in ReportGenerator.

Public Sub GenerateStudentReports()
    On Error GoTo CleanFail

    Dim completed As Boolean

    Application.ScreenUpdating = False
    completed = ReportGenerator.GenerateReports()
    Application.ScreenUpdating = True

    If completed Then
        MsgBox "Student report generation completed." & vbCrLf & _
               "Please check the Output and Logs folders.", vbInformation, Config.APP_NAME
    Else
        MsgBox "Student report generation could not be completed." & vbCrLf & _
               "Please check the latest log file.", vbExclamation, Config.APP_NAME
    End If

    Exit Sub

CleanFail:
    Application.ScreenUpdating = True
    Logger.ErrorLog "Main.GenerateStudentReports", Err.Number, Err.Description
    MsgBox "Student report generation failed." & vbCrLf & _
           "Please check the latest log file.", vbCritical, Config.APP_NAME
End Sub
