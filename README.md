# AR-REPORT-PRO

AR-REPORT-PRO is a Word VBA automation product from AaryaRushi Automation Labs for generating professional student reports from Excel data using a Word report template.

Version: `v1.0-beta`

## Latest Test Result

```text
Result: PASS
Version: v1.0-beta
Entry macro: GenerateStudentReports
Output: DOCX + PDF
Students processed: 5
DOCX generated: 5
PDF generated: 5
Failed reports: 0
```

## Product Family

Completed products:

- AR-CERT-PRO v1.0
- AR-WORKSHEET-PRO v1.0
- AR-QUESTION-PRO v1.0
- AR-REPORT-PRO v1.0-beta

## Features

- Word VBA automation project.
- Uses Excel as the student data source.
- Uses a Word template with placeholders.
- Replaces placeholders such as `{{StudentName}}`.
- Generates one report per student.
- Exports every report as `.docx` and `.pdf`.
- Writes success and error logs.
- Uses late binding for Excel automation.
- Uses no external libraries.
- Keeps paths centralized in `Config.bas`.
- Handles errors safely with final success/failure messages.

## Folder Structure

```text
AR-REPORT-PRO/
  Source/
    Config.bas
    FileManager.bas
    Logger.bas
    ExcelReader.bas
    PlaceholderEngine.bas
    WordEngine.bas
    PDFExporter.bas
    ReportGenerator.bas
    Main.bas
  Templates/
  Excel/
  Output/
  Logs/
  Tests/
  Documentation/
  Releases/
  README.md
  .gitignore
```

## Required Files

Create these files before running the macro:

```text
Excel/StudentData.xlsx
Templates/StudentReportTemplate.docx
```

## Excel Structure

The workbook must contain a sheet named `Students`.

Required columns:

```text
StudentID
StudentName
```

Any additional column can be used as a placeholder. For example, an Excel column named `Class` can replace `{{Class}}` in the Word template.

## Word Template Placeholders

Use double braces around Excel column names:

```text
{{StudentName}}
{{StudentID}}
{{Class}}
{{AcademicYear}}
{{OverallGrade}}
{{TeacherRemarks}}
```

## Usage Steps

1. Create `Templates/AR-REPORT-PRO.docm` in Word.
2. Import every `.bas` file from `Source`.
3. Create `Excel/StudentData.xlsx` using the structure in `Documentation/Excel_Data_Structure.md`.
4. Create `Templates/StudentReportTemplate.docx` using placeholders from `Documentation/Template_Placeholders.md`.
5. Open `AR-REPORT-PRO.docm`.
6. Press `Alt + F8`.
7. Run `GenerateStudentReports`.

Generated reports are saved in `Output`. Logs are saved in `Logs`.

## Version

```text
ProductName = AR-REPORT-PRO
Version = v1.0-beta
BuildDate = 2026-07-02
```
