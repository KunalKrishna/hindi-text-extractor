import sys
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from abc import ABC, abstractmethod

try:
    import fitz  # PyMuPDF
    import pytesseract
    from PIL import Image
    from docx import Document
    from docx.shared import Pt
except ImportError as e:
    print(f"Missing Dependencies. Please install required packages using requirements.txt\nError: {e}")
    pass

# Common paths for Tesseract on Windows
TESSERACT_PATHS = [
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    r"C:\Users\User\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"
]

def find_tesseract():
    for path in TESSERACT_PATHS:
        if os.path.exists(path):
            return path
    return "tesseract" # Fallback to PATH

# Configure Tesseract path
try:
    pytesseract.pytesseract.tesseract_cmd = find_tesseract()
except NameError:
    pass

# ==========================================
# OCR Strategy Pattern Implementation
# ==========================================

class OCRStrategy(ABC):
    """Abstract base class for OCR extraction strategies."""
    @abstractmethod
    def extract_text(self, img: 'Image.Image', lang_hint: str) -> str:
        pass

class TesseractOCRStrategy(OCRStrategy):
    """Concrete strategy for Tesseract OCR."""
    def extract_text(self, img: 'Image.Image', lang_hint: str = 'san+hin+eng') -> str:
        try:
            return pytesseract.image_to_string(img, lang=lang_hint)
        except pytesseract.TesseractNotFoundError:
            return ("[OCR Failed: Tesseract executable not found. "
                    "Please install Tesseract-OCR and ensure it is in your PATH.]\n")
        except Exception as e:
            return f"[Tesseract OCR Error: {str(e)}]\n"

class PaddleOCRStrategy(OCRStrategy):
    """Concrete strategy for PaddleOCR."""
    def __init__(self):
        self.ocr = None
        try:
            from paddleocr import PaddleOCR
            import logging
            # Suppress debug logs from paddleocr
            logging.getLogger('ppocr').setLevel(logging.ERROR)
            # PaddleOCR supports 'sa' for Sanskrit but 'hi' often covers Devanagari 
            # We use 'hi' as Devanagari covers both Hindi and Sanskrit
            self.ocr = PaddleOCR(use_textline_orientation=True, lang='hi')
        except ImportError:
            pass

    def extract_text(self, img: 'Image.Image', lang_hint: str = 'hi') -> str:
        if not self.ocr:
            return "[OCR Failed: PaddleOCR is not installed. Run 'pip install paddleocr paddlepaddle']\n"
        try:
            import numpy as np
            img_np = np.array(img)
            result = self.ocr.ocr(img_np, cls=True)
            texts = []
            if result and result[0]:
                for line in result[0]:
                    if line and len(line) > 1 and len(line[1]) > 0:
                        texts.append(line[1][0])
            return "\n".join(texts)
        except Exception as e:
            return f"[PaddleOCR Error: {str(e)}]\n"

class EasyOCRStrategy(OCRStrategy):
    """Concrete strategy for EasyOCR."""
    def __init__(self):
        self.reader = None
        try:
            import easyocr
            self.reader = easyocr.Reader(['hi', 'en'])
        except ImportError:
            pass

    def extract_text(self, img: 'Image.Image', lang_hint: str = None) -> str:
        if not self.reader:
            return "[OCR Failed: EasyOCR is not installed. Run 'pip install easyocr']\n"
        try:
            import numpy as np
            img_np = np.array(img)
            result = self.reader.readtext(img_np, detail=0)
            return "\n".join(result)
        except Exception as e:
            return f"[EasyOCR Error: {str(e)}]\n"

class AmazonTextractStrategy(OCRStrategy):
    """Placeholder strategy for Amazon Textract."""
    def extract_text(self, img: 'Image.Image', lang_hint: str = None) -> str:
        return "[OCR Strategy Pending: Amazon Textract support is planned for a future release.]\n"

class OCRContext:
    """Context wrapper that uses an OCRStrategy."""
    def __init__(self, strategy: OCRStrategy):
        self._strategy = strategy
        
    def set_strategy(self, strategy: OCRStrategy):
        self._strategy = strategy
        
    def execute_ocr(self, img: 'Image.Image', lang_hint: str = 'san+hin+eng') -> str:
        return self._strategy.extract_text(img, lang_hint)

# ==========================================
# Application GUI
# ==========================================

class PDFExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Devnagari PDF Text Extractor")
        self.root.geometry("680x600")
        self.root.resizable(False, False)
        
        self.input_pdf = tk.StringVar()
        self.extraction_mode = tk.StringVar(value="ocr")
        self.ocr_engine = tk.StringVar(value="tesseract")
        self.output_format = tk.StringVar(value="docx")
        self.output_dir = tk.StringVar()
        
        self.setup_ui()
        self.check_dependencies()

    def check_dependencies(self):
        missing = []
        try:
            import fitz
        except ImportError:
            missing.append("PyMuPDF (pymupdf)")
        try:
            import pytesseract
        except ImportError:
            missing.append("pytesseract")
        try:
            import docx
        except ImportError:
            missing.append("python-docx")
        try:
            from PIL import Image
        except ImportError:
            missing.append("Pillow")
            
        if missing:
            msg = "The following core dependencies are missing:\n" + "\n".join(missing)
            msg += "\n\nPlease run: pip install -r requirements.txt"
            messagebox.showerror("Missing Dependencies", msg)
            self.root.destroy()
            sys.exit(1)

    def setup_ui(self):
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Title
        title_label = ttk.Label(main_frame, text="Devnagari PDF Text Extractor", font=("Helvetica", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 15))

        # Input PDF
        ttk.Label(main_frame, text="Input PDF:").grid(row=1, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.input_pdf, width=55).grid(row=1, column=1, padx=10, pady=5)
        ttk.Button(main_frame, text="Browse", command=self.browse_input).grid(row=1, column=2, pady=5)

        # Extraction Mode
        ttk.Label(main_frame, text="Extraction Mode:").grid(row=2, column=0, sticky=tk.W, pady=5)
        mode_frame = ttk.Frame(main_frame)
        mode_frame.grid(row=2, column=1, columnspan=2, sticky=tk.W, pady=5)
        ttk.Radiobutton(mode_frame, text="OCR Extraction (Default)", variable=self.extraction_mode, value="ocr").pack(side=tk.TOP, anchor=tk.W, pady=2)
        ttk.Radiobutton(mode_frame, text="PyMuPDF Direct Extraction", variable=self.extraction_mode, value="direct").pack(side=tk.TOP, anchor=tk.W, pady=2)
        ttk.Radiobutton(mode_frame, text="Direct Text Extraction & OCR as Fallback", variable=self.extraction_mode, value="fallback").pack(side=tk.TOP, anchor=tk.W, pady=2)

        # OCR Engine
        ttk.Label(main_frame, text="OCR Engine:").grid(row=3, column=0, sticky=tk.W, pady=5)
        engine_frame = ttk.Frame(main_frame)
        engine_frame.grid(row=3, column=1, columnspan=2, sticky=tk.W, pady=5)
        
        engines = [
            ("Tesseract OCR", "tesseract"),
            ("PaddleOCR", "paddle"),
            ("EasyOCR", "easyocr"),
            ("Amazon Textract (Future)", "textract")
        ]
        
        self.engine_combo = ttk.Combobox(engine_frame, textvariable=self.ocr_engine, state="readonly", width=35)
        self.engine_combo['values'] = [name for name, val in engines]
        # Set mapping dictionary to convert display name to value
        self.engine_mapping = {name: val for name, val in engines}
        # default to Tesseract
        self.engine_combo.set(engines[0][0])
        self.engine_combo.pack(side=tk.LEFT, anchor=tk.W)

        # Output Format
        ttk.Label(main_frame, text="Output Format:").grid(row=4, column=0, sticky=tk.W, pady=10)
        format_frame = ttk.Frame(main_frame)
        format_frame.grid(row=4, column=1, sticky=tk.W, pady=10)
        ttk.Radiobutton(format_frame, text="Word Document (.docx)", variable=self.output_format, value="docx").pack(side=tk.LEFT, padx=(0, 20))
        ttk.Radiobutton(format_frame, text="Text File (.txt)", variable=self.output_format, value="txt").pack(side=tk.LEFT)

        # Output Directory
        ttk.Label(main_frame, text="Output Folder:").grid(row=5, column=0, sticky=tk.W, pady=10)
        ttk.Entry(main_frame, textvariable=self.output_dir, width=55).grid(row=5, column=1, padx=10, pady=10)
        ttk.Button(main_frame, text="Browse", command=self.browse_output).grid(row=5, column=2, pady=10)

        # Action Button
        self.extract_btn = ttk.Button(main_frame, text="Extract Text", command=self.start_extraction)
        self.extract_btn.grid(row=6, column=0, columnspan=3, pady=20, ipadx=20, ipady=5)

        # Progress
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(main_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.grid(row=7, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        
        self.status_var = tk.StringVar(value="Ready to extract. Waiting for input.")
        ttk.Label(main_frame, textvariable=self.status_var, wraplength=640).grid(row=8, column=0, columnspan=3, sticky=tk.W)

    def browse_input(self):
        filename = filedialog.askopenfilename(
            title="Select PDF",
            filetypes=(("PDF files", "*.pdf"), ("All files", "*.*"))
        )
        if filename:
            self.input_pdf.set(filename)
            # Auto-fill output directory if it's empty
            if not self.output_dir.get():
                self.output_dir.set(os.path.dirname(filename))

    def browse_output(self):
        dirname = filedialog.askdirectory(title="Select Output Folder")
        if dirname:
            self.output_dir.set(dirname)

    def get_selected_ocr_engine_code(self):
        display_name = self.engine_combo.get()
        return self.engine_mapping.get(display_name, "tesseract")

    def start_extraction(self):
        pdf_path = self.input_pdf.get()
        out_dir = self.output_dir.get()
        
        if not pdf_path or not os.path.exists(pdf_path):
            messagebox.showerror("Error", "Please select a valid input PDF file.")
            return
        if not out_dir or not os.path.isdir(out_dir):
            messagebox.showerror("Error", "Please select a valid output folder.")
            return

        self.extract_btn.state(['disabled'])
        self.progress_var.set(0)
        self.status_var.set("Initializing engines, please wait...")
        
        # Run in separate thread to keep UI responsive
        engine_code = self.get_selected_ocr_engine_code()
        threading.Thread(target=self.extract_process, args=(pdf_path, out_dir, self.output_format.get(), self.extraction_mode.get(), engine_code), daemon=True).start()

    def get_ocr_strategy(self, engine_code: str) -> OCRStrategy:
        if engine_code == "paddle":
            return PaddleOCRStrategy()
        elif engine_code == "easyocr":
            return EasyOCRStrategy()
        elif engine_code == "textract":
            return AmazonTextractStrategy()
        else:
            return TesseractOCRStrategy()

    def extract_process(self, pdf_path, out_dir, fmt, mode, engine_code):
        try:
            base_name = os.path.basename(pdf_path)
            name_without_ext = os.path.splitext(base_name)[0]
            
            # Setup the OCR context strategy
            ocr_strategy = self.get_ocr_strategy(engine_code)
            ocr_context = OCRContext(ocr_strategy)
            
            doc = fitz.open(pdf_path)
            total_pages = len(doc)
            
            extracted_pages = []
            
            for i, page in enumerate(doc):
                self.root.after(0, self.status_var.set, f"Processing page {i+1} of {total_pages}...")
                text = ""
                
                if mode == "direct":
                    text = page.get_text("text").strip()
                elif mode == "ocr":
                    self.root.after(0, self.status_var.set, f"Page {i+1}: Running OCR ({engine_code})...")
                    pix = page.get_pixmap(dpi=300)
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    text = ocr_context.execute_ocr(img, lang_hint='san+hin+eng')
                elif mode == "fallback":
                    # 1. Try extracting unicode text natively
                    text = page.get_text("text").strip()
                    
                    # 2. If it yields little or no text, fallback to OCR
                    if len(text) < 50:
                        self.root.after(0, self.status_var.set, f"Page {i+1} empty/image. Running OCR fallback ({engine_code})...")
                        # Render page as an image
                        pix = page.get_pixmap(dpi=300)
                        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        text = ocr_context.execute_ocr(img, lang_hint='san+hin+eng')
                
                extracted_pages.append(text.strip())
                
                # Update progress
                progress = ((i + 1) / total_pages) * 100
                self.root.after(0, self.progress_var.set, progress)

            # Save Output
            self.root.after(0, self.status_var.set, "Saving document...")
            
            if fmt == "docx":
                out_path = os.path.join(out_dir, f"{name_without_ext}_extracted.docx")
                self.save_as_docx(extracted_pages, out_path)
            else:
                out_path = os.path.join(out_dir, f"{name_without_ext}_extracted.txt")
                self.save_as_txt(extracted_pages, out_path)
                
            self.root.after(0, self.finish_processing, f"Success! File saved to:\n{out_path}", "Extraction Complete")
            
        except Exception as e:
            self.root.after(0, self.finish_processing, f"An unexpected error occurred:\n{str(e)}", "Error")
            
    def save_as_docx(self, pages, out_path):
        doc = Document()
        
        # Try to set a default font that supports Devanagari (like Mangal or Nirmala UI)
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Nirmala UI'
        font.size = Pt(11)
        
        for i, page_text in enumerate(pages):
            if page_text:
                doc.add_paragraph(page_text)
            else:
                doc.add_paragraph("[Blank Page]")
                
            # Map each pdf page to each separate doc page using a page break, except the last one
            if i < len(pages) - 1:
                doc.add_page_break()
                
        doc.save(out_path)

    def save_as_txt(self, pages, out_path):
        with open(out_path, "w", encoding="utf-8") as f:
            for i, page_text in enumerate(pages):
                if i > 0:
                    f.write(f"\n\n{'='*50}\n--- Page {i+1} ---\n{'='*50}\n\n")
                else:
                    f.write(f"{'='*50}\n--- Page 1 ---\n{'='*50}\n\n")
                    
                if page_text:
                    f.write(page_text)
                else:
                    f.write("[Blank Page]")

    def finish_processing(self, msg, title):
        self.progress_var.set(100)
        self.extract_btn.state(['!disabled'])
        self.status_var.set("Ready.")
        if title == "Error":
            messagebox.showerror(title, msg)
        else:
            messagebox.showinfo(title, msg)

if __name__ == "__main__":
    root = tk.Tk()
    
    # Simple styling setup
    style = ttk.Style(root)
    # Using a modern theme if available
    available_themes = style.theme_names()
    if 'clam' in available_themes:
        style.theme_use('clam')
        
    app = PDFExtractorApp(root)
    root.mainloop()
