FILE TO PDF CONVERTER - WINDOWS SETUP
======================================
1. Install Python 3.10+ from https://www.python.org/downloads/
   (tick "Add python.exe to PATH" during install)
2. Install LibreOffice (free) from https://www.libreoffice.org/
   - Needed only for Word, Excel, PowerPoint, RTF, HTML, OpenDocument files.
3. Open Command Prompt in this folder and run:
       pip install -r requirements.txt
4. Start the app:
       double-click run_gui.bat
   or:  python file_to_pdf_converter.py

USING THE APP
- Choose an INPUT folder (your 5-6k files, subfolders included).
- Choose an OUTPUT folder (must be different from the input).
- Tick "Scan only" first to see what file types you have, without converting.
- Click Start. Stop is safe: run again later and it resumes.

OUTPUT LAYOUT
  OutputFolder/
    PDF/            Word/       Excel/        PowerPoint/
    Images/         Text/       Web/          OpenDocument/
    Legacy Office/  report.csv
- Output names keep the original folder path, e.g.
  Invoices__2023__Jan__report_1a2b3c4d.pdf
- report.csv lists every file: detected type, status (ok / failed /
  unsupported), output location and error message if any.
- Original files are never changed, moved or deleted.

NOTES
- File types are detected from file content, not the extension.
- Files marked "unsupported" are archives, executables, or unknown binary data.
- Files marked "failed" are listed in report.csv for manual review.
