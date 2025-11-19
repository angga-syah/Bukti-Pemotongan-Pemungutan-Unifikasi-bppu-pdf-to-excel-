# PDF to Excel Converter - BPPU Documents

> **Ekstrak dan eksport bukti potong unifikasi (BPPU) PPH 23/26 dari PDF ke Excel secara otomatis**

Konverter otomatis untuk mengekstrak data dari dokumen BPPU (Bukti Pemotongan Pajak Penghasilan) PDF ke format Excel.

## Fitur

- Mengekstrak data dari semua file PDF di folder dan subfolder
- Output Excel dengan format yang rapi (tanggal, angka ribuan)
- Log hasil konversi ke file `conversion_log.txt`
- Mendukung pemrosesan batch untuk banyak file sekaligus

## Data yang Diekstrak

![Data yang Diekstrak](assets/table-data.svg)

## Persyaratan

- Windows OS
- Python 3.x
- Microsoft Excel terinstal

## Instalasi

### 1. Install Python

1. Download Python dari [python.org/downloads](https://www.python.org/downloads/)
2. Jalankan installer
3. **PENTING**: Centang "Add Python to PATH" saat instalasi
4. Klik "Install Now"
5. Verifikasi instalasi:
   ```bash
   python --version
   ```

### 2. Install Dependencies

```bash
pip install pdfplumber pandas pywin32
```

## Cara Penggunaan

### Metode 1: Menggunakan run.bat (Recommended)

1. Letakkan file PDF BPPU di folder yang sama dengan script (atau di subfolder)
2. Double-click `run.bat`
3. Hasil Excel: `BPPU_Extracted_Data_[timestamp].xlsx`

### Metode 2: Manual

```bash
python pdf_to_excel.py
```

## Struktur Folder

```
pph 23/
├── pdf_to_excel.py      # Script utama
├── run.bat              # Batch file untuk menjalankan
├── README.md            # Dokumentasi
├── assets/              # Folder gambar
├── *.pdf                # File PDF BPPU
├── subfolder/           # Subfolder juga akan diproses
│   └── *.pdf
└── conversion_log.txt   # Log hasil (auto-generated)
```

## Output

- **Excel File**: `BPPU_Extracted_Data_[YYYYMMDD_HHMMSS].xlsx`
- **Log File**: `conversion_log.txt`

## Dependencies

![Dependencies](assets/table-deps.svg)

## Troubleshooting

![Troubleshooting](assets/table-troubleshoot.svg)

## License

Free to use for personal and commercial purposes.
