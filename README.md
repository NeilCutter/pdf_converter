# PDF Converter (`pdf_converter`)

A Python tool for Windows that converts PDF files in `assets/` into crisp, upright PNG images in `output/`, automatically detecting and fixing rotated or upside-down pages so text can be easily read.

## Features
- **Automatic orientation correction (`0°`, `90°`, `180°`, `270°` CW):**
  - **Digital PDFs:** Reads embedded text direction vectors directly via PyMuPDF.
  - **Scanned PDFs:** Uses Windows 10/11's built-in OCR (`Windows.Media.Ocr`) with gibberish-resistant English readability scoring and automatic watermark margin cropping.
  - **Blurry / low-contrast scans:** Two-pass adaptive probing (`144 DPI` -> `220 DPI`) with a confidence guard to avoid accidental flips.
- **No external OCR installation required** on Windows 10/11.
- **Organized output:** Saves converted pages to `output/<pdf_name>/page_001.png`, `page_002.png`, etc.

## Requirements
- Windows 10 or Windows 11 (with an installed Windows OCR language pack, e.g. `en-US`)
- Python 3.10+

## Installation
```powershell
pip install -r requirements.txt
```

## Usage
Place your PDF files in `assets/` and run:
```powershell
python convert_pdfs.py
```

### Optional arguments
```powershell
python convert_pdfs.py --input assets --output output --dpi 200
```
- `-i`, `--input`: Directory containing input `.pdf` files (default: `./assets`)
- `-o`, `--output`: Directory where PNG folders will be created (default: `./output`)
- `--dpi`: Output PNG resolution in DPI (default: `200`)
