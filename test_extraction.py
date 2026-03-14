import fitz
import pytesseract
from PIL import Image
import os
import sys

# Paths for tesseract
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

pdf_path = r"d:\project\hindi-text-extractor\Durga Saptashati - Kavach.pdf"

print("--- PyMuPDF Direct Extraction (Page 0) ---")
doc = fitz.open(pdf_path)
page = doc[0]
text = page.get_text("text")
print(text[:500])

print("\n\n--- OCR Extraction (Page 0) ---")
pix = page.get_pixmap(dpi=300)
img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
try:
    ocr_text = pytesseract.image_to_string(img, lang='hin+eng')
    print(ocr_text[:500])
except Exception as e:
    print("OCR failed:", e)

# Let's find some user quoted text
print("\n\n--- Checking for problematic text ---")
print("िेवता" in text, "PyMuPDF has िेवता")
print("िेवता" in ocr_text, "OCR has िेवता")
print("देवता" in text, "PyMuPDF has देवता")
print("देवता" in ocr_text, "OCR has देवता")
