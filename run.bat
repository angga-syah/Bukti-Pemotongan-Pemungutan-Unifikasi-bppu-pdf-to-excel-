@echo off
echo PDF to Excel Converter - BPPU Documents
echo ==========================================
echo.
echo Installing required packages...
pip install pdfplumber pandas pywin32

echo.
echo Starting conversion process...
python pdf_to_excel.py

