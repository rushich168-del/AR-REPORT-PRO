Attribute VB_Name = "ExcelReader"
Option Explicit

' =============================================================================
' AR-REPORT-PRO Excel Reader
' -----------------------------------------------------------------------------
' Single responsibility: read student report data from Excel.
' Uses late binding only; no Excel object library reference is required.
' Returns a Collection of Scripting.Dictionary objects.
' =============================================================================

Private Const xlUp As Long = -4162
Private Const xlToLeft As Long = -4159

Public Function LoadStudentData() As Collection
    Set LoadStudentData = LoadStudents(Config.GetExcelPath(), Config.STUDENT_DATA_SHEET)
End Function

Public Function LoadStudents(ByVal workbookPath As String, ByVal sheetName As String) As Collection
    On Error GoTo CleanFail

    Dim excelApp As Object
    Dim workbook As Object
    Dim worksheet As Object
    Dim headers As Object
    Dim students As Collection
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim rowIndex As Long
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String

    FileManager.ValidateFileExists workbookPath, "Student data workbook"

    Set excelApp = CreateObject("Excel.Application")
    excelApp.Visible = False
    excelApp.DisplayAlerts = False

    Set workbook = excelApp.Workbooks.Open(workbookPath, False, True)
    Set worksheet = workbook.Worksheets(sheetName)
    Set headers = ReadHeaders(worksheet, lastColumn)
    ValidateRequiredHeaders headers

    lastRow = GetLastUsedRow(worksheet, headers)
    Set students = New Collection

    For rowIndex = 2 To lastRow
        If Not IsRowEmpty(worksheet, rowIndex, lastColumn) Then
            students.Add ReadStudentRow(worksheet, headers, rowIndex)
        End If
    Next rowIndex

    workbook.Close False
    excelApp.Quit

    Logger.Info CStr(students.Count) & " student record(s) loaded from Excel."
    Set LoadStudents = students
    Exit Function

CleanFail:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description

    CloseExcelSafely workbook, excelApp
    Logger.ErrorLog "ExcelReader.LoadStudents", errorNumber, errorDescription
    Err.Raise errorNumber, errorSource, errorDescription
End Function

Private Function ReadHeaders(ByVal worksheet As Object, ByRef lastColumn As Long) As Object
    Dim headers As Object
    Dim columnIndex As Long
    Dim headerText As String

    Set headers = CreateObject("Scripting.Dictionary")
    headers.CompareMode = vbTextCompare

    lastColumn = worksheet.Cells(1, worksheet.Columns.Count).End(xlToLeft).Column

    For columnIndex = 1 To lastColumn
        headerText = Trim$(CStr(worksheet.Cells(1, columnIndex).Value))
        If Len(headerText) > 0 Then
            headers(headerText) = columnIndex
        End If
    Next columnIndex

    Set ReadHeaders = headers
End Function

Private Sub ValidateRequiredHeaders(ByVal headers As Object)
    ValidateRequiredHeader headers, Config.REQUIRED_ID_COLUMN
    ValidateRequiredHeader headers, Config.REQUIRED_NAME_COLUMN
End Sub

Private Sub ValidateRequiredHeader(ByVal headers As Object, ByVal headerName As String)
    If Not headers.Exists(headerName) Then
        Err.Raise vbObjectError + 3101, "ExcelReader.ValidateRequiredHeader", _
                  "Missing required Excel column: " & headerName
    End If
End Sub

Private Function GetLastUsedRow(ByVal worksheet As Object, ByVal headers As Object) As Long
    GetLastUsedRow = worksheet.Cells(worksheet.Rows.Count, headers(Config.REQUIRED_ID_COLUMN)).End(xlUp).Row
End Function

Private Function IsRowEmpty(ByVal worksheet As Object, ByVal rowIndex As Long, ByVal lastColumn As Long) As Boolean
    Dim columnIndex As Long

    For columnIndex = 1 To lastColumn
        If Len(Trim$(CStr(worksheet.Cells(rowIndex, columnIndex).Value))) > 0 Then
            IsRowEmpty = False
            Exit Function
        End If
    Next columnIndex

    IsRowEmpty = True
End Function

Private Function ReadStudentRow(ByVal worksheet As Object, ByVal headers As Object, ByVal rowIndex As Long) As Object
    Dim student As Object
    Dim key As Variant

    Set student = CreateObject("Scripting.Dictionary")
    student.CompareMode = vbTextCompare

    For Each key In headers.Keys
        student(CStr(key)) = Trim$(CStr(worksheet.Cells(rowIndex, headers(CStr(key))).Value))
    Next key

    ValidateRequiredStudentValue student, Config.REQUIRED_ID_COLUMN, rowIndex
    ValidateRequiredStudentValue student, Config.REQUIRED_NAME_COLUMN, rowIndex

    Set ReadStudentRow = student
End Function

Private Sub ValidateRequiredStudentValue(ByVal student As Object, ByVal fieldName As String, ByVal rowIndex As Long)
    If Len(Trim$(CStr(student(fieldName)))) = 0 Then
        Err.Raise vbObjectError + 3102, "ExcelReader.ValidateRequiredStudentValue", _
                  "Empty " & fieldName & " at Excel row " & CStr(rowIndex)
    End If
End Sub

Private Sub CloseExcelSafely(ByVal workbook As Object, ByVal excelApp As Object)
    On Error Resume Next

    If Not workbook Is Nothing Then
        workbook.Close False
    End If

    If Not excelApp Is Nothing Then
        excelApp.Quit
    End If

    On Error GoTo 0
End Sub
