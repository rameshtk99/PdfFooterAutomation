import os
import json
from io import BytesIO
from datetime import date
from PyPDF2 import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import tkinter as tk
from tkinter import filedialog, messagebox
import tkinter.font as tkFont

# Register Unicode font for PDF
pdfmetrics.registerFont(TTFont('NotoSans', 'preeti.ttf'))

# optional win32 for Excel->PDF
try:
    import win32com.client
    HAVE_WIN32 = True
except:
    HAVE_WIN32 = False
    
root = tk.Tk()
root.title("PDF Footer Automation")

# Add logo icon (must be .ico file for Windows)
try:
    root.iconbitmap("logo.ico")
except Exception as e:
    print("Icon load failed:", e)

# ---------------- PDF & Excel Utilities ----------------
def export_excel_to_pdf(excel_path, pdf_path, sheet_index=1):
    if not HAVE_WIN32:
        raise RuntimeError("pywin32 not available. Install pywin32 to use Excel automation.")
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    wb = excel.Workbooks.Open(os.path.abspath(excel_path))
    try:
        ws = wb.Worksheets(sheet_index)
        ws.ExportAsFixedFormat(0, os.path.abspath(pdf_path))
    finally:
        wb.Close(False)
        excel.Quit()

def make_footer_overlay_stream(page_width, page_height, footer_items,
                               page_num, total_pages,
                               left_margin=36, right_margin=36, bottom_margin=24,
                               font='NotoSans', size1=13, size2=13, line_gap=4):

    packet = BytesIO()
    c = canvas.Canvas(packet, pagesize=(page_width, page_height))

    ncols = len(footer_items)
    avail_w = page_width - left_margin - right_margin
    col_w = avail_w / ncols

    y_line2 = bottom_margin + size2
    y_line1 = y_line2 + size2 + line_gap

    for i, (line1, line2) in enumerate(footer_items):
        x_center = left_margin + (i * col_w) + col_w / 2.0
        line1 = line1.replace("{page}", str(page_num)).replace("{total}", str(total_pages))
        line2 = line2.replace("{page}", str(page_num)).replace("{total}", str(total_pages))
        c.setFont(font, size1)
        c.drawCentredString(x_center, y_line1, line1)
        c.setFont(font, size2)
        c.drawCentredString(x_center, y_line2, line2)

    c.save()
    packet.seek(0)
    return packet

def add_footer_to_pdf(input_pdf_path, output_pdf_path, footer_items):
    reader = PdfReader(input_pdf_path)
    writer = PdfWriter()
    total = len(reader.pages)

    for idx, page in enumerate(reader.pages):
        mediabox = page.mediabox
        page_w = float(mediabox[2]) - float(mediabox[0])
        page_h = float(mediabox[3]) - float(mediabox[1])
        overlay_stream = make_footer_overlay_stream(page_w, page_h, footer_items, idx+1, total)
        overlay_pdf = PdfReader(overlay_stream)
        overlay_page = overlay_pdf.pages[0]
        page.merge_page(overlay_page)
        writer.add_page(page)

    with open(output_pdf_path, "wb") as f_out:
        writer.write(f_out)

# ---------------- Tkinter GUI ----------------
class FooterApp:
    def __init__(self, root):
        self.root = root
        root.title("PDF Footer Automation")
        root.geometry("700x500")

        # Bigger Preeti font for input fields
        self.preeti_font = tkFont.Font(family="Preeti", size=16)

        # File selection
        tk.Label(root, text="Source PDF / Excel:").pack(pady=5)
        self.src_var = tk.StringVar()
        tk.Entry(root, textvariable=self.src_var, width=80).pack()
        tk.Button(root, text="Browse", command=self.browse_src).pack(pady=2)

        tk.Label(root, text="Destination PDF:").pack(pady=5)
        self.dest_var = tk.StringVar()
        tk.Entry(root, textvariable=self.dest_var, width=80).pack()
        tk.Button(root, text="Browse", command=self.browse_dest).pack(pady=2)

        # Column input
        tk.Label(root, text="Number of Footer Columns:").pack(pady=5)
        self.col_count_var = tk.IntVar(value=5)
        tk.Entry(root, textvariable=self.col_count_var, width=10).pack()
        tk.Button(root, text="Set Columns", command=self.set_columns).pack(pady=5)

        # Footer entry fields placeholder
        self.entries_frame = None
        self.footer_entries = []

        # Run button
        tk.Button(root, text="Add Footer", command=self.run, bg="green", fg="white").pack(pady=15)

        # Try auto-load draft at startup
        self.load_draft(auto=True)

    def browse_src(self):
        file = filedialog.askopenfilename(filetypes=[("PDF and Excel files", "*.pdf;*.xlsx")])
        if file:
            self.src_var.set(file)

    def browse_dest(self):
        file = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF files","*.pdf")])
        if file:
            self.dest_var.set(file)

    def set_columns(self):
        self.footer_entries = []
        col_count = self.col_count_var.get()
        if hasattr(self, 'entries_frame') and self.entries_frame:
            self.entries_frame.destroy()

        self.entries_frame = tk.Frame(self.root)
        self.entries_frame.pack(pady=10)

        for i in range(col_count):
            tk.Label(self.entries_frame, text=f"Column {i+1} Line 1:").grid(row=i, column=0, sticky="e")
            line1_var = tk.StringVar()
            tk.Entry(self.entries_frame, textvariable=line1_var, width=25, font=self.preeti_font).grid(row=i, column=1)
            
            tk.Label(self.entries_frame, text=f"Column {i+1} Line 2:").grid(row=i, column=2, sticky="e")
            line2_var = tk.StringVar()
            tk.Entry(self.entries_frame, textvariable=line2_var, width=25, font=self.preeti_font).grid(row=i, column=3)
            
            self.footer_entries.append((line1_var, line2_var))

    def save_draft(self):
        data = {
            "src": self.src_var.get(),
            "dest": self.dest_var.get(),
            "columns": self.col_count_var.get(),
            "footers": [(l1.get(), l2.get()) for l1, l2 in self.footer_entries]
        }
        try:
            with open("footer_draft.json", "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            messagebox.showerror("Error", f"Could not save draft: {e}")

    def load_draft(self, auto=False):
        try:
            if not os.path.exists("footer_draft.json"):
                return
            with open("footer_draft.json", "r", encoding="utf-8") as f:
                data = json.load(f)

            self.src_var.set(data.get("src", ""))
            self.dest_var.set(data.get("dest", ""))
            self.col_count_var.set(data.get("columns", 5))

            self.set_columns()
            for (line1_var, line2_var), (val1, val2) in zip(self.footer_entries, data.get("footers", [])):
                line1_var.set(val1)
                line2_var.set(val2)

            if not auto:
                messagebox.showinfo("Draft Loaded", "Footer draft loaded successfully!")
        except Exception as e:
            if not auto:
                messagebox.showerror("Error", f"Could not load draft: {e}")

    def run(self):
        src = self.src_var.get()
        dest = self.dest_var.get()
        if not src or not dest:
            messagebox.showerror("Error", "Please select source and destination files")
            return

        if not self.footer_entries:
            messagebox.showerror("Error", "Please set number of columns and fill footer values")
            return

        try:
            footer_items = []
            for line1_var, line2_var in self.footer_entries:
                line1 = line1_var.get()
                line2 = line2_var.get()
                footer_items.append((line1, line2))

            temp_pdf = None
            if src.lower().endswith(".xlsx"):
                temp_pdf = os.path.splitext(dest)[0] + "_temp_input.pdf"
                export_excel_to_pdf(src, temp_pdf)
                input_pdf = temp_pdf
            else:
                input_pdf = src

            add_footer_to_pdf(input_pdf, dest, footer_items)

            if temp_pdf and os.path.exists(temp_pdf):
                os.remove(temp_pdf)

            # save draft automatically after success
            self.save_draft()

            messagebox.showinfo("Success", f"Footer added successfully!\nOutput: {dest}")
        except Exception as e:
            messagebox.showerror("Error", str(e))

# ---------------- Run App ----------------
if __name__ == "__main__":
    root = tk.Tk()
    app = FooterApp(root)
    root.mainloop()
