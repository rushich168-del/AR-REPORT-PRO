Attribute VB_Name = "Config"
Option Explicit

' =============================================================================
' AR-REPORT-PRO Configuration
' -----------------------------------------------------------------------------
' This module stores project constants and path helpers only.
' It does not create folders, show messages, or use user-specific hardcoded paths.
' Paths are derived from ThisDocument.Path whenever Word has a saved document.
' =============================================================================

' Project identity
Public Const APP_NAME As String = "AR-REPORT-PRO"
Public Const APP_VERSION As String = "v1.0-beta"

' Default file names
Public Const DEFAULT_TEMPLATE_NAME As String = "Student_Report_Template.docx"
Public Const DEFAULT_EXCEL_NAME As String = "Students.xlsx"

' Folder names
Public Const FOLDER_SOURCE As String = "Source"
Public Const FOLDER_TEMPLATES As String = "Templates"
Public Const FOLDER_EXCEL As String = "Excel"
Public Const FOLDER_OUTPUT As String = "Output"
Public Const FOLDER_LOGS As String = "Logs"
Public Const FOLDER_DOCUMENTATION As String = "Documentation"
Public Const FOLDER_TESTS As String = "Tests"
Public Const FOLDER_RELEASES As String = "Releases"

' Excel defaults
Public Const STUDENT_DATA_SHEET As String = "Students"
Public Const REQUIRED_ID_COLUMN As String = "StudentID"
Public Const REQUIRED_NAME_COLUMN As String = "StudentName"

' Backward-compatible aliases used by existing modules.
Public Const PRODUCT_NAME As String = APP_NAME
Public Const BUILD_DATE As String = "2026-07-02"
Public Const STUDENT_DATA_FILE As String = DEFAULT_EXCEL_NAME
Public Const TEMPLATE_FILE As String = DEFAULT_TEMPLATE_NAME

Public Function GetProjectRoot() As String
    ' If the macro document is saved in Templates, the project root is its parent.
    ' Otherwise, use the macro document folder as the root.
    Dim basePath As String

    basePath = ThisDocument.Path
    If Len(Trim$(basePath)) = 0 Then
        basePath = CurDir$
    End If

    If LCase$(GetLastPathPart(basePath)) = LCase$(FOLDER_TEMPLATES) Then
        GetProjectRoot = RemoveTrailingSlash(GetParentPath(basePath))
    Else
        GetProjectRoot = RemoveTrailingSlash(basePath)
    End If
End Function

Public Function GetTemplatePath() As String
    GetTemplatePath = CombinePath(GetProjectRoot(), FOLDER_TEMPLATES, DEFAULT_TEMPLATE_NAME)
End Function

Public Function GetExcelPath() As String
    GetExcelPath = CombinePath(GetProjectRoot(), FOLDER_EXCEL, DEFAULT_EXCEL_NAME)
End Function

Public Function GetOutputFolder() As String
    GetOutputFolder = CombinePath(GetProjectRoot(), FOLDER_OUTPUT)
End Function

Public Function GetLogsFolder() As String
    GetLogsFolder = CombinePath(GetProjectRoot(), FOLDER_LOGS)
End Function

Public Function GetLogFilePath() As String
    GetLogFilePath = CombinePath(GetLogsFolder(), APP_NAME & "_" & GetTimestamp() & ".log")
End Function

Public Function GetTimestamp() As String
    GetTimestamp = Format$(Now, "yyyy-mm-dd_hh-nn-ss")
End Function

Public Function IsDebugMode() As Boolean
    ' Change this to True while developing locally.
    IsDebugMode = False
End Function

' ---------------------------------------------------------------------------
' Compatibility wrappers for existing modules.
' New code should prefer the Get* functions above.
' ---------------------------------------------------------------------------

Public Function ProjectRoot() As String
    ProjectRoot = GetProjectRoot()
End Function

Public Function TemplatePath() As String
    TemplatePath = GetTemplatePath()
End Function

Public Function StudentDataPath() As String
    StudentDataPath = GetExcelPath()
End Function

Public Function SourceFolder() As String
    SourceFolder = CombinePath(GetProjectRoot(), FOLDER_SOURCE)
End Function

Public Function TemplatesFolder() As String
    TemplatesFolder = CombinePath(GetProjectRoot(), FOLDER_TEMPLATES)
End Function

Public Function ExcelFolder() As String
    ExcelFolder = CombinePath(GetProjectRoot(), FOLDER_EXCEL)
End Function

Public Function OutputFolder() As String
    OutputFolder = GetOutputFolder()
End Function

Public Function LogsFolder() As String
    LogsFolder = GetLogsFolder()
End Function

Public Function TimestampText() As String
    TimestampText = GetTimestamp()
End Function

Public Function JoinPath(ByVal leftPart As String, ByVal rightPart As String) As String
    JoinPath = CombinePath(leftPart, rightPart)
End Function

Public Sub EnsureProjectFolders()
    ' Intentionally left blank.
    ' Folder creation belongs in FileManager, not Config.
End Sub

' ---------------------------------------------------------------------------
' Internal path helpers
' ---------------------------------------------------------------------------

Private Function CombinePath(ByVal firstPart As String, ParamArray moreParts() As Variant) As String
    Dim output As String
    Dim index As Long
    Dim nextPart As String

    output = RemoveTrailingSlash(CStr(firstPart))

    For index = LBound(moreParts) To UBound(moreParts)
        nextPart = TrimSlashes(CStr(moreParts(index)))
        If Len(nextPart) > 0 Then
            If Len(output) > 0 Then
                output = output & Application.PathSeparator & nextPart
            Else
                output = nextPart
            End If
        End If
    Next index

    CombinePath = output
End Function

Private Function RemoveTrailingSlash(ByVal pathText As String) As String
    Do While Len(pathText) > 1 And Right$(pathText, 1) = Application.PathSeparator
        pathText = Left$(pathText, Len(pathText) - 1)
    Loop

    RemoveTrailingSlash = pathText
End Function

Private Function TrimSlashes(ByVal pathText As String) As String
    Do While Len(pathText) > 0 And Left$(pathText, 1) = Application.PathSeparator
        pathText = Mid$(pathText, 2)
    Loop

    Do While Len(pathText) > 0 And Right$(pathText, 1) = Application.PathSeparator
        pathText = Left$(pathText, Len(pathText) - 1)
    Loop

    TrimSlashes = pathText
End Function

Private Function GetLastPathPart(ByVal pathText As String) As String
    Dim cleanPath As String
    Dim parts() As String

    cleanPath = RemoveTrailingSlash(pathText)
    parts = Split(cleanPath, Application.PathSeparator)
    GetLastPathPart = parts(UBound(parts))
End Function

Private Function GetParentPath(ByVal pathText As String) As String
    Dim cleanPath As String
    Dim position As Long

    cleanPath = RemoveTrailingSlash(pathText)
    position = InStrRev(cleanPath, Application.PathSeparator)

    If position > 0 Then
        GetParentPath = Left$(cleanPath, position - 1)
    Else
        GetParentPath = cleanPath
    End If
End Function
