Attribute VB_Name = "PDFExporter"
Option Explicit

' =============================================================================
' AR-REPORT-PRO PDF Exporter
' -----------------------------------------------------------------------------
' Single responsibility: export an existing Word document object to PDF.
' This module does not read Excel, replace placeholders, save DOCX files,
' configure folders, or show messages.
' =============================================================================

Private Const wdExportFormatPDF As Long = 17

Public Function ExportToPDF(ByVal reportDoc As Object, ByVal pdfPath As String) As Boolean
    On Error GoTo CleanFail

    If reportDoc Is Nothing Then
        ExportToPDF = False
        Exit Function
    End If

    If Len(Trim$(pdfPath)) = 0 Then
        ExportToPDF = False
        Exit Function
    End If

    reportDoc.ExportAsFixedFormat OutputFileName:=pdfPath, _
                                  ExportFormat:=wdExportFormatPDF, _
                                  OpenAfterExport:=False

    ExportToPDF = FileManager.FileExists(pdfPath)

    If ExportToPDF Then
        Logger.Success "Exported PDF: " & pdfPath
    Else
        Logger.Warn "PDF export completed but file was not found: " & pdfPath
    End If

    Exit Function

CleanFail:
    Logger.ErrorLog "PDFExporter.ExportToPDF", Err.Number, Err.Description
    ExportToPDF = False
End Function
