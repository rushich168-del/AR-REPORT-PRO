Attribute VB_Name = "ReportGenerator"
Option Explicit

' =============================================================================
' AR-REPORT-PRO Report Generator
' -----------------------------------------------------------------------------
' Single responsibility: orchestrate the report generation workflow.
' This module delegates Excel reading, Word operations, placeholder replacement,
' PDF export, file handling, and logging to their dedicated modules.
' =============================================================================

Public Function GenerateReports(Optional ByVal providedStudents As Variant, _
                                Optional ByVal providedTemplatePath As String = vbNullString) As Boolean
    On Error GoTo FatalFail

    Dim students As Collection
    Dim student As Object
    Dim templatePath As String
    Dim totalStudents As Long
    Dim successCount As Long
    Dim failedCount As Long

    If Not Logger.StartLog() Then
        GenerateReports = False
        Exit Function
    End If

    If Not FileManager.EnsureProjectFolders() Then
        Logger.ErrorLog "ReportGenerator.GenerateReports", vbObjectError + 3301, _
                        "Unable to create required project folders."
        Logger.EndLog "Session ended with folder setup failure."
        GenerateReports = False
        Exit Function
    End If

    templatePath = ResolveTemplatePath(providedTemplatePath)
    Set students = ResolveStudents(providedStudents)
    totalStudents = students.Count

    Logger.Info "Total student record(s): " & CStr(totalStudents)

    If totalStudents = 0 Then
        Logger.Warn "No student records found. No reports were generated."
        Logger.EndLog "Session ended with no student records."
        GenerateReports = True
        Exit Function
    End If

    For Each student In students
        If GenerateSingleReport(student, templatePath) Then
            successCount = successCount + 1
        Else
            failedCount = failedCount + 1
        End If
    Next student

    WriteBatchSummary totalStudents, successCount, failedCount
    Logger.EndLog "Report generation session completed."

    GenerateReports = True
    Exit Function

FatalFail:
    Logger.ErrorLog "ReportGenerator.GenerateReports", Err.Number, Err.Description
    Logger.EndLog "Session ended with fatal error."
    GenerateReports = False
End Function

Private Function ResolveTemplatePath(ByVal providedTemplatePath As String) As String
    If Len(Trim$(providedTemplatePath)) > 0 Then
        ResolveTemplatePath = providedTemplatePath
    Else
        ResolveTemplatePath = Config.GetTemplatePath()
    End If
End Function

Private Function ResolveStudents(ByVal providedStudents As Variant) As Collection
    If IsMissing(providedStudents) Then
        Set ResolveStudents = ExcelReader.LoadStudentData()
    ElseIf IsObject(providedStudents) Then
        Set ResolveStudents = providedStudents
    Else
        Set ResolveStudents = ExcelReader.LoadStudentData()
    End If
End Function

Private Function GenerateSingleReport(ByVal student As Object, ByVal templatePath As String) As Boolean
    On Error GoTo StudentFail

    Dim reportDoc As Object
    Dim baseFileName As String
    Dim docxPath As String
    Dim pdfPath As String

    If Not WordEngine.OpenTemplateDocument(templatePath, reportDoc) Then
        LogStudentFailure student, "Unable to open Word template."
        GenerateSingleReport = False
        Exit Function
    End If

    If Not PlaceholderEngine.ReplacePlaceholders(reportDoc, student) Then
        LogStudentFailure student, "Unable to replace placeholders."
        WordEngine.CloseDocumentSafely reportDoc, False
        GenerateSingleReport = False
        Exit Function
    End If

    baseFileName = BuildReportFileName(student)
    docxPath = Config.JoinPath(Config.GetOutputFolder(), baseFileName & ".docx")
    pdfPath = Config.JoinPath(Config.GetOutputFolder(), baseFileName & ".pdf")

    If Not WordEngine.SaveDocumentAsDocx(reportDoc, docxPath) Then
        LogStudentFailure student, "Unable to save DOCX report."
        WordEngine.CloseDocumentSafely reportDoc, False
        GenerateSingleReport = False
        Exit Function
    End If

    If Not PDFExporter.ExportToPDF(reportDoc, pdfPath) Then
        LogStudentFailure student, "Unable to export PDF report."
        WordEngine.CloseDocumentSafely reportDoc, False
        GenerateSingleReport = False
        Exit Function
    End If

    WordEngine.CloseDocumentSafely reportDoc, False
    Logger.Success "Report generated for " & GetStudentIdentifier(student)
    GenerateSingleReport = True
    Exit Function

StudentFail:
    Logger.ErrorLog "ReportGenerator.GenerateSingleReport [" & GetStudentIdentifier(student) & "]", _
                    Err.Number, Err.Description
    On Error Resume Next
    WordEngine.CloseDocumentSafely reportDoc, False
    GenerateSingleReport = False
End Function

Private Sub WriteBatchSummary(ByVal totalStudents As Long, ByVal successCount As Long, ByVal failedCount As Long)
    Logger.Info "Batch summary:"
    Logger.Info "Total students: " & CStr(totalStudents)
    Logger.Info "Successful reports: " & CStr(successCount)
    Logger.Info "Failed reports: " & CStr(failedCount)
End Sub

Private Sub LogStudentFailure(ByVal student As Object, ByVal message As String)
    Logger.ErrorLog "ReportGenerator.GenerateSingleReport [" & GetStudentIdentifier(student) & "]", _
                    vbObjectError + 3302, message
End Sub

Private Function BuildReportFileName(ByVal student As Object) As String
    BuildReportFileName = "Report_" & _
                          FileManager.SafeFileName(GetStudentField(student, Config.REQUIRED_ID_COLUMN)) & "_" & _
                          FileManager.SafeFileName(GetStudentField(student, Config.REQUIRED_NAME_COLUMN)) & "_" & _
                          Config.GetTimestamp()
End Function

Private Function GetStudentIdentifier(ByVal student As Object) As String
    Dim studentId As String
    Dim studentName As String

    studentId = GetStudentField(student, Config.REQUIRED_ID_COLUMN)
    studentName = GetStudentField(student, Config.REQUIRED_NAME_COLUMN)

    If Len(studentId) > 0 And Len(studentName) > 0 Then
        GetStudentIdentifier = studentId & " - " & studentName
    ElseIf Len(studentId) > 0 Then
        GetStudentIdentifier = studentId
    ElseIf Len(studentName) > 0 Then
        GetStudentIdentifier = studentName
    Else
        GetStudentIdentifier = "Unknown student"
    End If
End Function

Private Function GetStudentField(ByVal student As Object, ByVal fieldName As String) As String
    On Error GoTo CleanFail

    If student Is Nothing Then
        GetStudentField = vbNullString
    ElseIf student.Exists(fieldName) Then
        GetStudentField = CStr(student(fieldName))
    Else
        GetStudentField = vbNullString
    End If
    Exit Function

CleanFail:
    GetStudentField = vbNullString
End Function
