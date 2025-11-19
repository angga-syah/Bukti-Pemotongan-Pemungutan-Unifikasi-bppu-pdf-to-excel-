import pdfplumber
import pandas as pd
import re
import os
from datetime import datetime, date
import logging
import win32com.client as win32

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('conversion_log.txt', encoding='utf-8'),
        logging.StreamHandler()
    ]
)

def convert_date_to_excel_date(date_str):
    """Convert '24 Januari 2025' to Excel datetime object"""
    months = {
        'januari': 1, 'februari': 2, 'maret': 3, 'april': 4,
        'mei': 5, 'juni': 6, 'juli': 7, 'agustus': 8,
        'september': 9, 'oktober': 10, 'november': 11, 'desember': 12
    }
    
    try:
        parts = date_str.lower().split()
        if len(parts) >= 3:
            day = int(parts[0])
            month = months.get(parts[1], 1)
            year = int(parts[2])
            return datetime(year, month, day)
    except:
        pass
    return None

def extract_number(text):
    """Extract number and remove dots/commas"""
    if not text:
        return ""
    # Remove dots and get numbers only
    numbers = re.sub(r'[^\d]', '', str(text))
    return numbers if numbers else ""

def extract_number_as_int(text):
    """Extract number and return as integer for Excel calculation"""
    if not text:
        return 0
    # Remove dots and get numbers only
    numbers = re.sub(r'[^\d]', '', str(text))
    try:
        return int(numbers) if numbers else 0
    except:
        return 0

def extract_data_from_pdf(pdf_path):
    """Extract data from single PDF file"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            # Get first page text
            page = pdf.pages[0]
            text = page.extract_text()
            
            if not text:
                raise Exception("No text extracted from PDF")
            
            data = {}
            
            # Extract NAMA PEMOTONG (C.3)
            nama_pattern = r'C\.3\s+NAMA PEMOTONG[^:]*:\s*([^\n]+)'
            nama_match = re.search(nama_pattern, text)
            data['nama_pemotong'] = nama_match.group(1).strip() if nama_match else ""
            
            # Extract NPWP PEMOTONG (C.1) - 16 digits
            npwp_pattern = r'C\.1\s+NPWP[^:]*:\s*0*(\d{15,16})'
            npwp_match = re.search(npwp_pattern, text)
            if npwp_match:
                npwp = npwp_match.group(1).zfill(16)  # Pad with zeros if needed
                data['npwp'] = npwp
            else:
                data['npwp'] = ""
            
            # Extract JENIS PPH (B.2)
            pph_pattern = r'B\.2\s+Jenis PPh[^:]*:\s*Pasal\s*(\d+)'
            pph_match = re.search(pph_pattern, text)
            data['jenis_pph'] = pph_match.group(1) if pph_match else ""

            # Extract KODE OBJEK PAJAK (B.3) - format: XX-XXX-XX (e.g., 24-104-42)
            kode_objek_pattern = r'(\d{2}-\d{3}-\d{2})'
            kode_objek_match = re.search(kode_objek_pattern, text)
            data['kode_objek_pajak'] = kode_objek_match.group(1) if kode_objek_match else ""

            # JENIS PENGHASILAN is fixed value 6 (as per Excel template)
            data['jenis_penghasilan'] = "6"
            
            # Extract DPP (B.5) - keep as integer for calculation
            dpp_pattern = r'B\.5.*?(\d{1,3}(?:\.\d{3})*\.000)'
            dpp_match = re.search(dpp_pattern, text, re.DOTALL)
            data['objek_potput'] = extract_number_as_int(dpp_match.group(1)) if dpp_match else 0
            
            # Extract PPH (B.7) - keep as integer for calculation
            # Find the table section B.3 to B.7
            table_match = re.search(r'B\.3\s+B\.4\s+B\.5\s+B\.6\s+B\.7\s*([^\n]*)\s*(\d{2}-\d{3}-\d{2})\s+([^0-9]*)\s+([\d.,]+)\s+(\d+)\s+([\d.,]+)', text, re.DOTALL)
            if table_match:
                pph_amount = table_match.group(6)  # Last number in the row (B.7)
                data['pph_potput'] = extract_number_as_int(pph_amount)
            else:
                data['pph_potput'] = 0
            
            # Extract NOMOR from the header table
            nomor_match = re.search(r'NOMOR\s+MASA PAJAK.*?\n\s*([A-Z0-9]{8,9})\s+(\d{2}-\d{4})', text, re.DOTALL)
            data['no_bukti'] = nomor_match.group(1) if nomor_match else ""
            
            # Extract TANGGAL (C.4) - return as Excel date object
            tanggal_pattern = r'C\.4\s+TANGGAL[^:]*:\s*(\d{1,2}\s+\w+\s+\d{4})'
            tanggal_match = re.search(tanggal_pattern, text)
            if tanggal_match:
                data['tanggal_bukti'] = convert_date_to_excel_date(tanggal_match.group(1))
            else:
                data['tanggal_bukti'] = None
            
            # Extract STATUS from header row (NORMAL or DIBATALKAN)
            status_match = re.search(r'(NORMAL|DIBATALKAN)', text)
            data['status'] = status_match.group(1) if status_match else ""
            
            # Empty fields as requested
            data['alamat'] = ""
            data['ntpn'] = ""
            
            return data
            
    except Exception as e:
        raise Exception(f"Error processing PDF: {str(e)}")

def process_all_pdfs():
    """Process all PDF files in current directory and subdirectories"""
    current_dir = os.getcwd()
    
    # Find all PDF files including in subdirectories
    pdf_files = []
    for root, dirs, files in os.walk(current_dir):
        for file in files:
            if file.lower().endswith('.pdf'):
                pdf_path = os.path.join(root, file)
                # Store relative path for cleaner logging
                relative_path = os.path.relpath(pdf_path, current_dir)
                pdf_files.append((pdf_path, relative_path))
    
    if not pdf_files:
        logging.error("No PDF files found in current directory and subdirectories")
        return
    
    logging.info(f"Found {len(pdf_files)} PDF files to process (including subdirectories)")
    
    # Show directory structure
    folders = set()
    for pdf_path, relative_path in pdf_files:
        folder = os.path.dirname(relative_path)
        if folder:
            folders.add(folder)
    
    if folders:
        logging.info(f"Subdirectories found: {', '.join(sorted(folders))}")
    
    # Data storage
    all_data = []
    successful_files = []
    failed_files = []
    
    for i, (pdf_path, relative_path) in enumerate(pdf_files, 1):
        try:
            logging.info(f"Processing {i}/{len(pdf_files)}: {relative_path}")
            
            data = extract_data_from_pdf(pdf_path)
            
            # Add to results
            row_data = [
                i,  # Nomor urut
                data['nama_pemotong'],
                data['npwp'],
                data['jenis_pph'],
                data['kode_objek_pajak'],
                data['jenis_penghasilan'],
                data['objek_potput'],
                data['pph_potput'],
                data['no_bukti'],
                data['tanggal_bukti'],
                data['alamat'],
                data['ntpn'],
                data['status']
            ]
            
            all_data.append(row_data)
            successful_files.append(relative_path)
            logging.info(f"✓ Successfully processed: {relative_path}")
            
        except Exception as e:
            failed_files.append(f"{relative_path}: {str(e)}")
            logging.error(f"✗ Failed to process {relative_path}: {str(e)}")
            continue
    
    # Create Excel file using Excel COM automation
    if all_data:
        columns = [
            ' ', 'NAMA PEMOTONG/ PEMUNGUT', 'NPWP', 'JENIS PPH',
            'KODE OBJEK PAJAK', 'JENIS PENGHASILAN', ' OBJEK POTPUT (Rupiah) ', ' PPH POTPUT ',
            'NO BUKTI', 'TANGGAL BUKTI', 'ALAMAT PEMOTONG/ PEMUNGUT',
            'NTPN', 'STATUS'
        ]
        
        # Generate output filename with timestamp
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_file = f"BPPU_Extracted_Data_{timestamp}.xlsx"
        output_path = os.path.abspath(output_file)
        
        try:
            # Kill any existing Excel processes first
            import subprocess
            try:
                subprocess.run('taskkill /f /im excel.exe', shell=True, capture_output=True)
                logging.info("Closed any running Excel processes")
            except:
                pass
            
            # Start Excel application with better error handling
            logging.info("Starting Excel application...")
            
            try:
                excel = win32.Dispatch('Excel.Application')
            except:
                # Try alternative method if direct dispatch fails
                excel = win32.gencache.EnsureDispatch('Excel.Application')
            
            excel.Visible = False  # Keep Excel hidden
            excel.DisplayAlerts = False  # Disable alerts
            excel.ScreenUpdating = False  # Faster processing
            
            # Create new workbook
            wb = excel.Workbooks.Add()
            ws = wb.Worksheets(1)
            ws.Name = "BPPU Data"
            
            # Write headers
            for col_idx, header in enumerate(columns, 1):
                ws.Cells(1, col_idx).Value = header
                ws.Cells(1, col_idx).Font.Bold = True
                ws.Cells(1, col_idx).Interior.Color = 0xD3D3D3  # Light gray background
            
            # Write data rows
            for row_idx, row_data in enumerate(all_data, 2):
                for col_idx, value in enumerate(row_data, 1):
                    if col_idx == 3:  # NPWP column - format as text to prevent scientific notation
                        ws.Cells(row_idx, col_idx).NumberFormat = "@"  # Text format
                        ws.Cells(row_idx, col_idx).Value = str(value)
                    elif col_idx == 7 or col_idx == 8:  # Amount columns (OBJEK POTPUT, PPH POTPUT)
                        ws.Cells(row_idx, col_idx).Value = value
                        ws.Cells(row_idx, col_idx).NumberFormat = "#.##0"  # Indonesian thousands separator
                    elif col_idx == 10:  # Date column (TANGGAL BUKTI)
                        if value:
                            # Set the datetime value
                            ws.Cells(row_idx, col_idx).Value = value
                            # Format as date only (no time) - this will display as 17-Jan-2025 style
                            ws.Cells(row_idx, col_idx).NumberFormat = "dd-mmm-yyyy"
                        else:
                            ws.Cells(row_idx, col_idx).Value = ""
                    else:
                        ws.Cells(row_idx, col_idx).Value = value
            
            # Auto-fit columns
            ws.Columns.AutoFit()

            # Set specific column widths
            ws.Columns(5).ColumnWidth = 18  # KODE OBJEK PAJAK
            ws.Columns(7).ColumnWidth = 18  # OBJEK POTPUT
            ws.Columns(8).ColumnWidth = 15  # PPH POTPUT
            ws.Columns(10).ColumnWidth = 18  # TANGGAL BUKTI
            
            # Save the file
            wb.SaveAs(output_path)
            wb.Close()
            excel.ScreenUpdating = True  # Re-enable screen updating
            excel.Quit()
            
            # Force cleanup
            excel = None
            wb = None
            ws = None
            
            logging.info(f"Excel file created: {output_file}")
            
        except Exception as e:
            logging.error(f"Error creating Excel file: {str(e)}")
            logging.info("Please make sure Excel is not currently running and try again.")
            # Try to cleanup Excel process if it failed
            try:
                if 'wb' in locals() and wb is not None:
                    wb.Close(SaveChanges=False)
                if 'excel' in locals() and excel is not None:
                    excel.ScreenUpdating = True
                    excel.Quit()
                    excel = None
            except:
                pass
        
    # Log summary
    logging.info("="*50)
    logging.info("CONVERSION SUMMARY")
    logging.info("="*50)
    logging.info(f"Total files processed: {len(pdf_files)}")
    logging.info(f"Successful: {len(successful_files)}")
    logging.info(f"Failed: {len(failed_files)}")
    
    if successful_files:
        logging.info("\nSuccessful files:")
        for file in successful_files:
            logging.info(f"  ✓ {file}")
    
    if failed_files:
        logging.info("\nFailed files:")
        for file in failed_files:
            logging.info(f"  ✗ {file}")
    
    logging.info("="*50)
    
    # Show completion message
    if all_data:
        print(f"\nConversion completed! Check the Excel file and 'conversion_log.txt'")
    else:
        print(f"\nNo data to process. Check 'conversion_log.txt' for details.")

if __name__ == "__main__":
    print("PDF to Excel Converter - BPPU Documents")
    print("="*40)
    process_all_pdfs()