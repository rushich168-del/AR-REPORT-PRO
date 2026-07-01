# Import VBA Modules Into Word

1. Open Microsoft Word.
2. Create a blank document.
3. Save it as:

```text
AR-REPORT-PRO/Templates/AR-REPORT-PRO.docm
```

4. Press `Alt + F11`.
5. In the VBA editor, choose `File > Import File`.
6. Import these modules from `Source`:

```text
Config.bas
FileManager.bas
Logger.bas
ExcelReader.bas
PlaceholderEngine.bas
WordEngine.bas
PDFExporter.bas
ReportGenerator.bas
Main.bas
```

7. Save the `.docm`.
8. Run `GenerateStudentReports` from `Alt + F8`.

