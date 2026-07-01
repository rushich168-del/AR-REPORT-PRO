Attribute VB_Name = "FileManager"
Option Explicit

' =============================================================================
' AR-REPORT-PRO File Manager
' -----------------------------------------------------------------------------
' Single responsibility: file system operations only.
' This module does not read Excel, modify Word documents, replace placeholders,
' export PDFs, show messages, or store configuration values.
' =============================================================================

Public Function EnsureProjectFolders() As Boolean
    On Error GoTo CleanFail

    EnsureProjectFolders = _
        EnsureFolder(Config.GetProjectRoot()) And _
        EnsureFolder(Config.SourceFolder()) And _
        EnsureFolder(Config.TemplatesFolder()) And _
        EnsureFolder(Config.ExcelFolder()) And _
        EnsureOutputFolder() And _
        EnsureLogsFolder() And _
        EnsureFolder(Config.JoinPath(Config.GetProjectRoot(), Config.FOLDER_DOCUMENTATION)) And _
        EnsureFolder(Config.JoinPath(Config.GetProjectRoot(), Config.FOLDER_TESTS)) And _
        EnsureFolder(Config.JoinPath(Config.GetProjectRoot(), Config.FOLDER_RELEASES))
    Exit Function

CleanFail:
    EnsureProjectFolders = False
End Function

Public Function EnsureOutputFolder() As Boolean
    EnsureOutputFolder = EnsureFolder(Config.GetOutputFolder())
End Function

Public Function EnsureLogsFolder() As Boolean
    EnsureLogsFolder = EnsureFolder(Config.GetLogsFolder())
End Function

Public Function EnsureFolder(ByVal folderPath As String) As Boolean
    On Error GoTo CleanFail

    Dim cleanPath As String
    Dim parentPath As String

    If Len(Trim$(folderPath)) = 0 Then
        EnsureFolder = False
        Exit Function
    End If

    cleanPath = RemoveTrailingPathSeparator(Trim$(folderPath))

    If FolderExists(cleanPath) Then
        EnsureFolder = True
        Exit Function
    End If

    parentPath = GetParentFolder(cleanPath)
    If Len(parentPath) > 0 And StrComp(parentPath, cleanPath, vbTextCompare) <> 0 Then
        If Not FolderExists(parentPath) Then
            If Not EnsureFolder(parentPath) Then
                EnsureFolder = False
                Exit Function
            End If
        End If
    End If

    MkDir cleanPath
    EnsureFolder = FolderExists(cleanPath)
    Exit Function

CleanFail:
    EnsureFolder = False
End Function

Public Function FileExists(ByVal filePath As String) As Boolean
    On Error GoTo CleanFail

    FileExists = (Len(Dir$(filePath, vbNormal Or vbReadOnly Or vbHidden Or vbSystem)) > 0)
    Exit Function

CleanFail:
    FileExists = False
End Function

Public Function FolderExists(ByVal folderPath As String) As Boolean
    On Error GoTo CleanFail

    FolderExists = (Len(Dir$(folderPath, vbDirectory)) > 0)
    Exit Function

CleanFail:
    FolderExists = False
End Function

Public Function CopyTemplateFile(ByVal sourceTemplatePath As String, ByVal destinationPath As String, _
                                 Optional ByVal overwriteExisting As Boolean = True) As Boolean
    On Error GoTo CleanFail

    If Not FileExists(sourceTemplatePath) Then
        CopyTemplateFile = False
        Exit Function
    End If

    If FileExists(destinationPath) Then
        If overwriteExisting Then
            Kill destinationPath
        Else
            CopyTemplateFile = False
            Exit Function
        End If
    End If

    FileCopy sourceTemplatePath, destinationPath
    CopyTemplateFile = FileExists(destinationPath)
    Exit Function

CleanFail:
    CopyTemplateFile = False
End Function

Public Function DeleteTemporaryFile(ByVal filePath As String) As Boolean
    On Error GoTo CleanFail

    If Len(Trim$(filePath)) = 0 Then
        DeleteTemporaryFile = False
        Exit Function
    End If

    If FileExists(filePath) Then
        Kill filePath
    End If

    DeleteTemporaryFile = Not FileExists(filePath)
    Exit Function

CleanFail:
    DeleteTemporaryFile = False
End Function

Public Function GetFileStatus(ByVal filePath As String) As String
    If FileExists(filePath) Then
        GetFileStatus = "Exists"
    Else
        GetFileStatus = "Missing"
    End If
End Function

Public Function GetFolderStatus(ByVal folderPath As String) As String
    If FolderExists(folderPath) Then
        GetFolderStatus = "Exists"
    Else
        GetFolderStatus = "Missing"
    End If
End Function

Public Function SafeFileName(ByVal textValue As String) As String
    Dim output As String
    Dim invalidChars As Variant
    Dim item As Variant

    output = Trim$(CStr(textValue))
    invalidChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    For Each item In invalidChars
        output = Replace(output, CStr(item), "_")
    Next item

    output = Replace(output, vbCr, "_")
    output = Replace(output, vbLf, "_")
    output = TrimRepeatedSpaces(output)

    If Len(output) = 0 Then
        output = "Report"
    End If

    SafeFileName = output
End Function

Public Sub ValidateFileExists(ByVal filePath As String, ByVal friendlyName As String)
    If Not FileExists(filePath) Then
        Err.Raise vbObjectError + 3001, "FileManager.ValidateFileExists", _
                  friendlyName & " not found: " & filePath
    End If
End Sub

Public Sub ValidateFolderExists(ByVal folderPath As String, ByVal friendlyName As String)
    If Not FolderExists(folderPath) Then
        Err.Raise vbObjectError + 3002, "FileManager.ValidateFolderExists", _
                  friendlyName & " not found: " & folderPath
    End If
End Sub

Private Function TrimRepeatedSpaces(ByVal textValue As String) As String
    Do While InStr(textValue, "  ") > 0
        textValue = Replace(textValue, "  ", " ")
    Loop

    TrimRepeatedSpaces = Trim$(textValue)
End Function

Private Function RemoveTrailingPathSeparator(ByVal folderPath As String) As String
    Do While Len(folderPath) > 1 And Right$(folderPath, 1) = Application.PathSeparator
        If IsDriveRoot(folderPath) Then Exit Do
        folderPath = Left$(folderPath, Len(folderPath) - 1)
    Loop

    RemoveTrailingPathSeparator = folderPath
End Function

Private Function GetParentFolder(ByVal folderPath As String) As String
    Dim separatorPosition As Long

    separatorPosition = InStrRev(folderPath, Application.PathSeparator)

    If separatorPosition = 0 Then
        GetParentFolder = ""
    ElseIf separatorPosition = 3 And Mid$(folderPath, 2, 1) = ":" Then
        GetParentFolder = Left$(folderPath, 3)
    Else
        GetParentFolder = Left$(folderPath, separatorPosition - 1)
    End If
End Function

Private Function IsDriveRoot(ByVal folderPath As String) As Boolean
    IsDriveRoot = (Len(folderPath) = 3 And Mid$(folderPath, 2, 1) = ":" And _
                   Right$(folderPath, 1) = Application.PathSeparator)
End Function
