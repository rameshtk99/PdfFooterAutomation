import os
from io import BytesIO
from datetime import date
from PyPDF2 import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


# register Unicode font
pdfmetrics.registerFont(TTFont('NotoSans', 'preeti.ttf'))

# optional win32 for Excel->PDF
try:
    import win32com.client
    HAVE_WIN32 = True
except:
    HAVE_WIN32 = False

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
                               font='NotoSans', size1=8, size2=9, line_gap=4):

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

def default_footer_items():
    today = date.today().isoformat()
    return [
        ("Aoj:yfks", "/d]z kf]v/]n"),
        ("समीक्षक", "sf]iffWoIf"),
        ("शाखा", "दमक"),
        ("मिति", today),
        ("पृष्ठ", "{page}/{total}")
    ]
