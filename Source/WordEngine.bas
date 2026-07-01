Attribute VB_Name = "WordEngine"
Option Explicit

' =============================================================================
' AR-REPORT-PRO Word Engine
' -----------------------------------------------------------------------------
' Single responsibility: Word document operations only.
' This module opens template-based documents, saves DOCX files, and closes
' documents safely. It does not read Excel, replace placeholders, export PDFs,
' or show messages.
' =============================================================================

Private Const wdFormatXMLDocument As Long = 12

Public Function OpenTemplateDocument(ByVal templatePath As String, ByRef reportDoc As Object) As Boolean
    On Error GoTo CleanFail

    Set reportDoc = Nothing
    FileManager.ValidateFileExists templatePath, "Word report template"

    Set reportDoc = Documents.Add(Template:=templatePath, NewTemplate:=False, DocumentType:=0)
    OpenTemplateDocument = Not reportDoc Is Nothing

    If OpenTemplateDocument Then
        Logger.Info "Word template opened: " & templatePath
    End If

    Exit Function

CleanFail:
    Logger.ErrorLog "WordEngine.OpenTemplateDocument", Err.Number, Err.Description
    Set reportDoc = Nothing
    OpenTemplateDocument = False
End Function

Public Function SaveDocumentAsDocx(ByVal reportDoc As Object, ByVal docxPath As String) As Boolean
    On Error GoTo CleanFail

    If reportDoc Is Nothing Then
        SaveDocumentAsDocx = False
        Exit Function
    End If

    If Len(Trim$(docxPath)) = 0 Then
        SaveDocumentAsDocx = False
        Exit Function
    End If

    reportDoc.SaveAs2 FileName:=docxPath, FileFormat:=wdFormatXMLDocument
    SaveDocumentAsDocx = FileManager.FileExists(docxPath)

    If SaveDocumentAsDocx Then
        Logger.Success "Saved DOCX: " & docxPath
    End If

    Exit Function

CleanFail:
    Logger.ErrorLog "WordEngine.SaveDocumentAsDocx", Err.Number, Err.Description
    SaveDocumentAsDocx = False
End Function

Public Function CloseDocumentSafely(ByVal reportDoc As Object, Optional ByVal saveChanges As Boolean = False) As Boolean
    On Error GoTo CleanFail

    If reportDoc Is Nothing Then
        CloseDocumentSafely = True
        Exit Function
    End If

    reportDoc.Close SaveChanges:=saveChanges
    CloseDocumentSafely = True
    Exit Function

CleanFail:
    Logger.ErrorLog "WordEngine.CloseDocumentSafely", Err.Number, Err.Description
    CloseDocumentSafely = False
End Function

Public Function CreateReportDocument(ByVal templatePath As String, ByVal student As Object) As Object
    ' Compatibility wrapper. Placeholder replacement is intentionally handled
    ' outside WordEngine by PlaceholderEngine or orchestration modules.
    Dim reportDoc As Object

    If OpenTemplateDocument(templatePath, reportDoc) Then
        Set CreateReportDocument = reportDoc
    Else
        Set CreateReportDocument = Nothing
    End If
End Function
