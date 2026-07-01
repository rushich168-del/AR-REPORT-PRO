# Manual Test Plan

## Test 1: Basic Report Generation

1. Create `Excel/StudentData.xlsx`.
2. Add sheet `Students`.
3. Add headers from `Documentation/Excel_Data_Structure.md`.
4. Create `Templates/StudentReportTemplate.docx`.
5. Add placeholders from `Documentation/Template_Placeholders.md`.
6. Import VBA modules into `Templates/AR-REPORT-PRO.docm`.
7. Run `GenerateStudentReports`.

Expected result:

- One `.docx` report is created per student in `Output`.
- One `.pdf` report is created per student in `Output`.
- A log file is created in `Logs`.

## Test 2: Missing Excel File

1. Rename or remove `Excel/StudentData.xlsx`.
2. Run `GenerateStudentReports`.

Expected result:

- Final failure message appears.
- Log records missing workbook error.

## Test 3: Missing Template

1. Rename or remove `Templates/StudentReportTemplate.docx`.
2. Run `GenerateStudentReports`.

Expected result:

- Final failure message appears.
- Log records missing template error.

## Test 4: Missing Required Column

1. Remove `StudentName` from the Excel header row.
2. Run `GenerateStudentReports`.

Expected result:

- Final failure message appears.
- Log identifies missing required column.

