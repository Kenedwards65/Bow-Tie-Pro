#!/usr/bin/env python3
"""
BowTie Pro — Excel Export Server
Run this script once, then use the Excel export button in bowtie-pro.html.

Usage:
    python3 bowtie_excel_server.py

Listens on http://localhost:7743
Press Ctrl+C to stop.
"""

import base64
import io
import json
from http.server import BaseHTTPRequestHandler, HTTPServer
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                                  GradientFill)
    from openpyxl.utils import get_column_letter
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.worksheet.page import PageMargins, PrintPageSetup
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    exit(1)

try:
    from PIL import Image as PILImage
except ImportError:
    print("WARNING: Pillow not installed — image scaling disabled. Run: pip install Pillow")
    PILImage = None

PORT = 7743

# ── Colour helpers ────────────────────────────────────────────────────────────
def fill(hex_colour):
    return PatternFill("solid", fgColor=hex_colour.lstrip("#"))

def font(bold=False, colour="1a1a18", size=10, italic=False):
    return Font(bold=bold, color=colour.lstrip("#"), size=size,
                italic=italic, name="Arial")

def border(colour="CCCCCC", style="thin"):
    s = Side(style=style, color=colour.lstrip("#"))
    return Border(left=s, right=s, top=s, bottom=s)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

THIN_BORDER = border()

# HOC palette  (fill, font colour)
HOC = {
    "Elimination":    ("EAF3DE", "27500A"),
    "Substitution":   ("EEEDFE", "3C3489"),
    "Engineering":    ("E6F1FB", "0C447C"),
    "Administrative": ("FAEEDA", "633806"),
    "PPE":            ("FAECE7", "712B13"),
}
CRITICAL_FILL   = "FAEEDA"
CRITICAL_COLOUR = "854F0B"
THREAT_FILL     = "E6F1FB"
THREAT_COLOUR   = "0C447C"
CONS_FILL       = "FAECE7"
CONS_COLOUR     = "712B13"
HEADER_FILL     = "185FA5"
HEADER_COLOUR   = "FFFFFF"
SUBHEAD_FILL    = "1D3557"


def set_a3_landscape(ws):
    """Apply A3 landscape page setup with 10 mm margins."""
    ws.page_setup.paperSize  = 8          # A3
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage  = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins = PageMargins(
        left=0.39, right=0.39, top=0.39, bottom=0.39,
        header=0.2, footer=0.2
    )


def styled_cell(ws, row, col, value, bold=False, fg=None, fc=None,
                sz=10, h_align="left", v_align="center",
                wrap=False, italic=False, b=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(bold=bold, color=(fc or "1A1A18"), size=sz,
                       italic=italic, name="Arial")
    c.alignment = Alignment(horizontal=h_align, vertical=v_align,
                             wrap_text=wrap)
    if fg:
        c.fill = PatternFill("solid", fgColor=fg.lstrip("#"))
    c.border = b or THIN_BORDER
    return c


def build_xlsx(data: dict) -> bytes:
    hazard    = data.get("hazard", "")
    top_event = data.get("topEvent", "")
    industry  = data.get("industry", "General")
    threats   = data.get("threats", [])
    consequences = data.get("consequences", [])
    controls  = data.get("controls", [])
    png_b64   = data.get("png", "")          # base64-encoded PNG of the diagram
    date_str  = datetime.now().strftime("%d/%m/%Y")

    wb = openpyxl.Workbook()

    # ── SHEET 1 : BOW-TIE DIAGRAM ─────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Bow-Tie Diagram"
    set_a3_landscape(ws1)

    # Title row
    ws1.row_dimensions[1].height = 22
    styled_cell(ws1, 1, 1, "BOW-TIE ANALYSIS",
                bold=True, fg=HEADER_FILL, fc=HEADER_COLOUR, sz=14,
                h_align="left")
    ws1.merge_cells("A1:K1")

    # Metadata rows
    ws1.row_dimensions[2].height = 16
    ws1.row_dimensions[3].height = 16
    ws1.row_dimensions[4].height = 16

    styled_cell(ws1, 2, 1,  "Hazard:",    bold=True, sz=10)
    styled_cell(ws1, 2, 2,  hazard,       sz=10, wrap=True)
    ws1.merge_cells("B2:F2")
    styled_cell(ws1, 2, 8,  "Date:",      bold=True, sz=10)
    styled_cell(ws1, 2, 9,  date_str,     sz=10)

    styled_cell(ws1, 3, 1,  "Top Event:", bold=True, sz=10)
    styled_cell(ws1, 3, 2,  top_event,    sz=10, wrap=True)
    ws1.merge_cells("B3:F3")
    styled_cell(ws1, 3, 8,  "Industry:",  bold=True, sz=10)
    styled_cell(ws1, 3, 9,  industry,     sz=10)

    styled_cell(ws1, 4, 1,  "Controls:", bold=True, sz=10)
    styled_cell(ws1, 4, 2,  len(controls), sz=10)
    styled_cell(ws1, 4, 4,  "Critical controls:", bold=True, sz=10)
    ws1.merge_cells("D4:E4")
    crit_count = sum(1 for c in controls if c.get("critical"))
    styled_cell(ws1, 4, 6,  crit_count,  bold=True,
                fg=CRITICAL_FILL, fc=CRITICAL_COLOUR, sz=10)

    # Spacer row
    ws1.row_dimensions[5].height = 6

    # Embed diagram image if provided
    img_start_row = 6
    if png_b64:
        try:
            png_bytes = base64.b64decode(png_b64)
            # Resize to ~A3 printable width (≈1100px at screen res) using Pillow
            if PILImage:
                pil = PILImage.open(io.BytesIO(png_bytes))
                target_w = 1100
                ratio     = target_w / pil.width
                target_h  = int(pil.height * ratio)
                pil       = pil.resize((target_w, target_h), PILImage.LANCZOS)
                buf = io.BytesIO()
                pil.save(buf, format="PNG")
                png_bytes = buf.getvalue()

            img = XLImage(io.BytesIO(png_bytes))
            # Size the image to span ~10 columns and ~40 rows
            img.width  = 1100   # px — openpyxl uses pixels here
            img.height = 778    # px  (A3 landscape aspect ~1.414:1)
            ws1.add_image(img, "A6")

            # Reserve rows for the image (~40 rows of height 20)
            for r in range(6, 46):
                ws1.row_dimensions[r].height = 20
            img_start_row = 46
        except Exception as e:
            styled_cell(ws1, 6, 1,
                        f"[Diagram image could not be embedded: {e}]",
                        italic=True, fc="888888")

    # Column widths for sheet 1
    for col, w in enumerate([18, 30, 12, 12, 12, 12, 12, 10, 18, 12, 12], 1):
        ws1.column_dimensions[get_column_letter(col)].width = w

    # ── SHEET 2 : CONTROL REGISTER ────────────────────────────────────────────
    ws2 = wb.create_sheet("Control Register")
    set_a3_landscape(ws2)

    # Header
    ws2.row_dimensions[1].height = 22
    styled_cell(ws2, 1, 1, "CONTROL REGISTER — BOW-TIE ANALYSIS",
                bold=True, fg=HEADER_FILL, fc=HEADER_COLOUR, sz=13)
    ws2.merge_cells("A1:G1")

    ws2.row_dimensions[2].height = 15
    styled_cell(ws2, 2, 1, "Hazard:", bold=True, sz=9)
    styled_cell(ws2, 2, 2, hazard,    sz=9, wrap=True)
    ws2.merge_cells("B2:D2")
    styled_cell(ws2, 2, 5, "Top Event:", bold=True, sz=9)
    styled_cell(ws2, 2, 6, top_event,   sz=9, wrap=True)
    ws2.merge_cells("F2:G2")

    # Column headers row 3
    ws2.row_dimensions[3].height = 18
    headers = ["#", "Control Description", "HOC Level",
               "Side", "Critical", "Linked Threats", "Linked Consequences"]
    for col, h in enumerate(headers, 1):
        styled_cell(ws2, 3, col, h,
                    bold=True, fg=SUBHEAD_FILL, fc=HEADER_COLOUR,
                    sz=9, h_align="center")

    # Control rows
    prev_controls = [c for c in controls if c.get("side") == "Prevention"]
    rec_controls  = [c for c in controls if c.get("side") == "Recovery"]

    for i, ctrl in enumerate(controls):
        row = i + 4
        ws2.row_dimensions[row].height = max(
            15, min(40, len(ctrl.get("name", "")) // 4 * 5 + 15))
        even = i % 2 == 0
        bg   = "F9F8F5" if even else "FFFFFF"

        hoc        = ctrl.get("hoc", "")
        hoc_fill_c, hoc_font_c = HOC.get(hoc, ("F5F4F0", "333333"))
        critical   = ctrl.get("critical", False)
        side       = ctrl.get("side", "")
        linked_th  = " | ".join(threats) if side == "Prevention" else "—"
        linked_co  = " | ".join(consequences) if side == "Recovery" else "—"

        styled_cell(ws2, row, 1, i + 1,     sz=9, h_align="center", fg=bg)
        styled_cell(ws2, row, 2, ctrl.get("name", ""),
                    bold=critical, sz=9, wrap=True, fg=bg)
        styled_cell(ws2, row, 3, hoc,
                    sz=9, h_align="center",
                    fg=hoc_fill_c, fc=hoc_font_c, bold=True)
        styled_cell(ws2, row, 4, side,
                    sz=9, h_align="center", fg=bg)
        if critical:
            styled_cell(ws2, row, 5, "⚑ CRITICAL",
                        bold=True, sz=9, h_align="center",
                        fg=CRITICAL_FILL, fc=CRITICAL_COLOUR)
        else:
            styled_cell(ws2, row, 5, "—", sz=9, h_align="center", fg=bg)
        styled_cell(ws2, row, 6, linked_th,  sz=8, wrap=True, fg=bg)
        styled_cell(ws2, row, 7, linked_co,  sz=8, wrap=True, fg=bg)

    # Column widths sheet 2
    for col, w in enumerate([5, 45, 16, 12, 14, 40, 40], 1):
        ws2.column_dimensions[get_column_letter(col)].width = w

    # ── SHEET 3 : THREATS & CONSEQUENCES ──────────────────────────────────────
    ws3 = wb.create_sheet("Threats & Consequences")
    set_a3_landscape(ws3)

    ws3.row_dimensions[1].height = 22
    styled_cell(ws3, 1, 1, "THREATS & CONSEQUENCES",
                bold=True, fg=HEADER_FILL, fc=HEADER_COLOUR, sz=13)
    ws3.merge_cells("A1:D1")

    ws3.row_dimensions[2].height = 15
    styled_cell(ws3, 2, 1, "Hazard:",    bold=True, sz=9)
    styled_cell(ws3, 2, 2, hazard,       sz=9, wrap=True)
    ws3.merge_cells("B2:D2")
    ws3.row_dimensions[3].height = 15
    styled_cell(ws3, 3, 1, "Top Event:", bold=True, sz=9)
    styled_cell(ws3, 3, 2, top_event,    sz=9, wrap=True)
    ws3.merge_cells("B3:D3")

    # Threats
    ws3.row_dimensions[5].height = 16
    styled_cell(ws3, 5, 1, f"THREATS ({len(threats)})",
                bold=True, fg=HEADER_FILL, fc=HEADER_COLOUR, sz=10)
    ws3.merge_cells("A5:D5")

    for i, t in enumerate(threats):
        row = i + 6
        ws3.row_dimensions[row].height = max(14, len(t) // 5 * 4 + 14)
        even = i % 2 == 0
        styled_cell(ws3, row, 1, f"T{i+1}", bold=True, sz=9,
                    h_align="center",
                    fg=THREAT_FILL if even else "EEF5FB",
                    fc=THREAT_COLOUR)
        c = ws3.cell(row=row, column=2, value=t)
        c.font      = Font(size=9, name="Arial",
                           color=THREAT_COLOUR)
        c.fill      = PatternFill("solid",
                                  fgColor=THREAT_FILL if even else "EEF5FB")
        c.alignment = Alignment(vertical="center", wrap_text=True)
        c.border    = THIN_BORDER
        ws3.merge_cells(f"B{row}:D{row}")

    # Consequences
    cons_start = len(threats) + 8
    ws3.row_dimensions[cons_start].height = 16
    styled_cell(ws3, cons_start, 1, f"CONSEQUENCES ({len(consequences)})",
                bold=True, fg="993C1D", fc=HEADER_COLOUR, sz=10)
    ws3.merge_cells(f"A{cons_start}:D{cons_start}")

    for i, co in enumerate(consequences):
        row = cons_start + 1 + i
        ws3.row_dimensions[row].height = max(14, len(co) // 5 * 4 + 14)
        even = i % 2 == 0
        styled_cell(ws3, row, 1, f"C{i+1}", bold=True, sz=9,
                    h_align="center",
                    fg=CONS_FILL if even else "FDF3EF",
                    fc=CONS_COLOUR)
        c = ws3.cell(row=row, column=2, value=co)
        c.font      = Font(size=9, name="Arial", color=CONS_COLOUR)
        c.fill      = PatternFill("solid",
                                  fgColor=CONS_FILL if even else "FDF3EF")
        c.alignment = Alignment(vertical="center", wrap_text=True)
        c.border    = THIN_BORDER
        ws3.merge_cells(f"B{row}:D{row}")

    for col, w in enumerate([6, 60, 10, 10], 1):
        ws3.column_dimensions[get_column_letter(col)].width = w

    # ── SHEET 4 : PREVENTION CONTROLS ─────────────────────────────────────────
    ws4 = wb.create_sheet("Prevention Controls")
    set_a3_landscape(ws4)
    ws4.row_dimensions[1].height = 22
    styled_cell(ws4, 1, 1, "PREVENTION CONTROLS",
                bold=True, fg="0F6E56", fc=HEADER_COLOUR, sz=13)
    ws4.merge_cells("A1:E1")
    headers4 = ["#", "Control Description", "HOC Level",
                "Critical", "Linked Threats"]
    ws4.row_dimensions[2].height = 16
    for col, h in enumerate(headers4, 1):
        styled_cell(ws4, 2, col, h, bold=True,
                    fg=SUBHEAD_FILL, fc=HEADER_COLOUR, sz=9, h_align="center")
    for i, ctrl in enumerate(prev_controls):
        row = i + 3
        ws4.row_dimensions[row].height = max(15, len(ctrl.get("name",""))//4*4+15)
        hoc = ctrl.get("hoc", "")
        hf, hc = HOC.get(hoc, ("F5F4F0", "333333"))
        critical = ctrl.get("critical", False)
        bg = "F9F8F5" if i % 2 == 0 else "FFFFFF"
        styled_cell(ws4, row, 1, i+1,          sz=9, h_align="center", fg=bg)
        styled_cell(ws4, row, 2, ctrl.get("name",""),
                    bold=critical, sz=9, wrap=True, fg=bg)
        styled_cell(ws4, row, 3, hoc, sz=9, h_align="center",
                    fg=hf, fc=hc, bold=True)
        if critical:
            styled_cell(ws4, row, 4, "⚑ CRITICAL", bold=True, sz=9,
                        h_align="center", fg=CRITICAL_FILL, fc=CRITICAL_COLOUR)
        else:
            styled_cell(ws4, row, 4, "—", sz=9, h_align="center", fg=bg)
        styled_cell(ws4, row, 5, " | ".join(threats) or "—",
                    sz=8, wrap=True, fg=bg)
    for col, w in enumerate([5, 45, 16, 14, 55], 1):
        ws4.column_dimensions[get_column_letter(col)].width = w

    # ── SHEET 5 : RECOVERY CONTROLS ───────────────────────────────────────────
    ws5 = wb.create_sheet("Recovery Controls")
    set_a3_landscape(ws5)
    ws5.row_dimensions[1].height = 22
    styled_cell(ws5, 1, 1, "RECOVERY CONTROLS",
                bold=True, fg="993C1D", fc=HEADER_COLOUR, sz=13)
    ws5.merge_cells("A1:E1")
    headers5 = ["#", "Control Description", "HOC Level",
                "Critical", "Linked Consequences"]
    ws5.row_dimensions[2].height = 16
    for col, h in enumerate(headers5, 1):
        styled_cell(ws5, 2, col, h, bold=True,
                    fg=SUBHEAD_FILL, fc=HEADER_COLOUR, sz=9, h_align="center")
    for i, ctrl in enumerate(rec_controls):
        row = i + 3
        ws5.row_dimensions[row].height = max(15, len(ctrl.get("name",""))//4*4+15)
        hoc = ctrl.get("hoc", "")
        hf, hc = HOC.get(hoc, ("F5F4F0", "333333"))
        critical = ctrl.get("critical", False)
        bg = "F9F8F5" if i % 2 == 0 else "FFFFFF"
        styled_cell(ws5, row, 1, i+1, sz=9, h_align="center", fg=bg)
        styled_cell(ws5, row, 2, ctrl.get("name",""),
                    bold=critical, sz=9, wrap=True, fg=bg)
        styled_cell(ws5, row, 3, hoc, sz=9, h_align="center",
                    fg=hf, fc=hc, bold=True)
        if critical:
            styled_cell(ws5, row, 4, "⚑ CRITICAL", bold=True, sz=9,
                        h_align="center", fg=CRITICAL_FILL, fc=CRITICAL_COLOUR)
        else:
            styled_cell(ws5, row, 4, "—", sz=9, h_align="center", fg=bg)
        styled_cell(ws5, row, 5, " | ".join(consequences) or "—",
                    sz=8, wrap=True, fg=bg)
    for col, w in enumerate([5, 45, 16, 14, 55], 1):
        ws5.column_dimensions[get_column_letter(col)].width = w

    # Write to bytes
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── HTTP Handler ──────────────────────────────────────────────────────────────
class Handler(BaseHTTPRequestHandler):

    def log_message(self, format, *args):
        pass  # suppress default access logs

    def do_OPTIONS(self):
        self.send_response(200)
        self._cors()
        self.end_headers()

    def do_POST(self):
        if self.path != "/export-excel":
            self.send_response(404); self.end_headers(); return

        length  = int(self.headers.get("Content-Length", 0))
        payload = self.rfile.read(length)

        try:
            data    = json.loads(payload)
            xlsx_bytes = build_xlsx(data)
            self.send_response(200)
            self._cors()
            self.send_header("Content-Type",
                             "application/vnd.openxmlformats-officedocument"
                             ".spreadsheetml.sheet")
            self.send_header("Content-Disposition",
                             'attachment; filename="bowtie.xlsx"')
            self.send_header("Content-Length", str(len(xlsx_bytes)))
            self.end_headers()
            self.wfile.write(xlsx_bytes)
            print(f"  ✓ Excel exported — {len(xlsx_bytes)//1024} KB")
        except Exception as e:
            print(f"  ✗ Error: {e}")
            self.send_response(500)
            self._cors()
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(str(e).encode())

    def _cors(self):
        self.send_header("Access-Control-Allow-Origin",  "*")
        self.send_header("Access-Control-Allow-Methods", "POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")


if __name__ == "__main__":
    server = HTTPServer(("localhost", PORT), Handler)
    print(f"BowTie Pro Excel Server running on http://localhost:{PORT}")
    print("Open bowtie-pro.html in your browser, then click the Excel button.")
    print("Press Ctrl+C to stop.\n")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServer stopped.")
