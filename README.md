# Devnagari PDF Text Extractor

A Python-based desktop application to extract Devnagari (Hindi) text from PDF files. It automatically handles both searchable standard PDFs and scanned image PDFs using Tesseract OCR.

## Features
- User-friendly Graphical Interface (GUI).
- Extracts text natively from Unicode PDFs directly and fast.
- Automatically falls back to OCR for scanned or image-based PDF pages (checks if page content < 50 characters).
- Supports parsing Devnagari script (Hindi).
- Supports exporting to Text (`.txt`) and Word (`.docx`).
- Preserves page mappings (one PDF page to one Word document page / delimited in text file).

## Prerequisites
1. **Python 3.8+** installed on your system.
2. **Tesseract-OCR** engine installed on your Windows machine with the **Devanagari** (`hin`) and **Sanskrit** (`san`) language data.

## Installation Instructions
See : https://tesseract-ocr.github.io/tessdoc/Installation.html

### 1. Install Tesseract OCR (Windows)
Tesseract OCR is required to read text from scanned images using the default OCR Strategy.
1. Download the Windows installer for Tesseract from here: [UB-Mannheim Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki) (e.g., `tesseract-ocr-w64-setup-5.5.0...exe`).
2. Run the installer. 
3. **CRITICAL STEP**: During installation, when prompted to select components, expand the **Additional language data (download)** section and check both **Hindi/Devanagari** (`hin`) and **Sanskrit** (`san`).
4. Keep the default installation path (e.g., `C:\Program Files\Tesseract-OCR`). The application looks for it there. If you install it elsewhere, you may need to add its folder to your system PATH via Advanced System Settings.

### 2. Install Python Dependencies
Open your terminal or command prompt in the project directory and run:

```bash
pip install -r requirements.txt
```

This will install the following packages:
- `PyMuPDF` (For reading PDF metadata and text directly)
- `pytesseract` (Python wrapper for Tesseract-OCR engine)
- `python-docx` (For generating the Office Word document)
- `Pillow` (For image processing and formatting between PyMuPDF and Tesseract)

## How to use
1. Run the application from your terminal:
   ```bash
   python pdf_text_extractor.py
   ```
2. In the UI:
   - Click **Browse** next to Input PDF to select your source `.pdf` file.
   - Choose your desired **Output Format** (`.docx` or `.txt`).
   - The **Output Folder** will auto-fill to the same folder as the input PDF, but you can change it by clicking **Browse**.
   - Click the **Extract Text** button.
3. The tool will process the PDF page by page. Native text is extracted instantly, while image-based pages will take slightly longer as they run through OCR processing.
4. You will see a progress bar and receive a success popup when the file has been successfully written to your folder.
