# Prelim results extractor

Run **Run Extractor.cmd** on Windows. The extractor reads DOCX and PDF reports from
the folder containing the launcher and writes `Prelim Results - Extracted.xlsx` in that folder.
Keep `Prelim Results.xlsx` there or in its `Sample` subfolder. The extractor uses its five
columns and writes one row per student. Prison No. is the student ID and is stored
as text. Prelim results lists each subject, mark and grade on a separate line.

For a single report, run this in Windows PowerShell from the program folder:

    .\Extract-Results.ps1 -InputPath 'NA1 Semester 2 Progress Report.pdf'

Use `-WorkingFolder` to select a different template and input folder and
`-OutputPath` to select a different destination. Relative paths resolve from the
working folder. If the output exists, the extractor adds a numbered suffix. PDF processing uses the Windows English (United Kingdom) OCR
language pack. Check OCR-derived IDs and results against the report where the
template roster does not provide a match. Reports with missing student details
are skipped and reported on screen. Duplicate IDs keep the first report, with
files processed in filename order by default.
