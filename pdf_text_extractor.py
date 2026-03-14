import sys
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import fitz  # PyMuPDF
    import pytesseract
    from PIL import Image
    from docx import Document
    from docx.shared import Pt
except ImportError as e:
    # We delay the exit to allow the UI to show an error or we just handle it if someone runs it from terminal
    print(f"Missing Dependencies. Please install required packages using requirements.txt\nError: {e}")
    # Don't exit immediately so the UI can still show the error if we want, but basically it will fail to run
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
    pass # In case pytesseract wasn't imported properly

class PDFExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Devnagari PDF Text Extractor")
        self.root.geometry("650x450")
        self.root.resizable(False, False)
        
        self.input_pdf = tk.StringVar()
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
            msg = "The following dependencies are missing:\n" + "\n".join(missing)
            msg += "\n\nPlease run: pip install -r requirements.txt"
            messagebox.showerror("Missing Dependencies", msg)
            self.root.destroy()
            sys.exit(1)

    def setup_ui(self):
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Title
        title_label = ttk.Label(main_frame, text="Devnagari PDF Text Extractor", font=("Helvetica", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))

        # Input PDF
        ttk.Label(main_frame, text="Input PDF:").grid(row=1, column=0, sticky=tk.W, pady=10)
        ttk.Entry(main_frame, textvariable=self.input_pdf, width=55).grid(row=1, column=1, padx=10, pady=10)
        ttk.Button(main_frame, text="Browse", command=self.browse_input).grid(row=1, column=2, pady=10)

        # Output Format
        ttk.Label(main_frame, text="Output Format:").grid(row=2, column=0, sticky=tk.W, pady=10)
        format_frame = ttk.Frame(main_frame)
        format_frame.grid(row=2, column=1, sticky=tk.W, pady=10)
        ttk.Radiobutton(format_frame, text="Word Document (.docx)", variable=self.output_format, value="docx").pack(side=tk.LEFT, padx=(0, 20))
        ttk.Radiobutton(format_frame, text="Text File (.txt)", variable=self.output_format, value="txt").pack(side=tk.LEFT)

        # Output Directory
        ttk.Label(main_frame, text="Output Folder:").grid(row=3, column=0, sticky=tk.W, pady=10)
        ttk.Entry(main_frame, textvariable=self.output_dir, width=55).grid(row=3, column=1, padx=10, pady=10)
        ttk.Button(main_frame, text="Browse", command=self.browse_output).grid(row=3, column=2, pady=10)

        # Action Button
        self.extract_btn = ttk.Button(main_frame, text="Extract Text", command=self.start_extraction)
        self.extract_btn.grid(row=4, column=0, columnspan=3, pady=30, ipadx=20, ipady=5)

        # Progress
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(main_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.grid(row=5, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        
        self.status_var = tk.StringVar(value="Ready to extract. Waiting for input.")
        ttk.Label(main_frame, textvariable=self.status_var, wraplength=600).grid(row=6, column=0, columnspan=3, sticky=tk.W)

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
        self.status_var.set("Starting extraction process...")
        
        # Run in separate thread to keep UI responsive
        threading.Thread(target=self.extract_process, args=(pdf_path, out_dir, self.output_format.get()), daemon=True).start()

    def extract_process(self, pdf_path, out_dir, fmt):
        try:
            base_name = os.path.basename(pdf_path)
            name_without_ext = os.path.splitext(base_name)[0]
            
            doc = fitz.open(pdf_path)
            total_pages = len(doc)
            
            extracted_pages = []
            
            for i, page in enumerate(doc):
                self.root.after(0, self.status_var.set, f"Processing page {i+1} of {total_pages}...")
                
                # 1. Try extracting unicode text natively
                text = page.get_text("text").strip()
                
                # 2. If it yields little or no text, it might be an image/scanned page
                if len(text) < 50:
                    self.root.after(0, self.status_var.set, f"Page {i+1} appears to be an image. Running OCR (Devnagari)...")
                    
                    # Render page as an image
                    pix = page.get_pixmap(dpi=300)
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    
                    try:
                        # Use 'hin' for Hindi/Devnagari (and 'eng' optionally for english fragments)
                        # We use 'hin+eng' to get a mix if necessary
                        text = pytesseract.image_to_string(img, lang='hin+eng')
                    except pytesseract.TesseractNotFoundError:
                        text = (f"[OCR Failed on Page {i+1}: Tesseract executable not found. "
                                "Please install Tesseract-OCR and ensure it is in your PATH.]\n")
                    except Exception as e:
                        text = f"[OCR Error on Page {i+1}: {str(e)}]\n"
                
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
