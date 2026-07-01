# Template Placeholders

Create:

```text
AR-REPORT-PRO/Templates/StudentReportTemplate.docx
```

Use placeholders that match Excel column headers:

```text
Student Report

Name: {{StudentName}}
Student ID: {{StudentID}}
Class: {{Class}}
Section: {{Section}}
Roll No: {{RollNo}}
Academic Year: {{AcademicYear}}

Attendance: {{Attendance}}
Overall Grade: {{OverallGrade}}

Teacher Remarks:
{{TeacherRemarks}}
```

Rules:

- Placeholder names must match Excel headers.
- Use double braces: `{{ColumnName}}`.
- Keep the template as `.docx`.
- Keep the macro-enabled automation file separate as `AR-REPORT-PRO.docm`.

