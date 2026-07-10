"""
HVAC Billing Engine  –  Airzone HVAC Systems
=============================================
Pure Python — NO xlwings, NO Microsoft Excel installation required.
Works with Excel 2007+ files, opens fine in Google Docs too.

Generates:
  output/Invoice_<Client>_<DDMMYYYY>_001.xlsx
  output/Invoice_<Client>_<DDMMYYYY>_001.pdf

HOW TO RUN (Windows):
  1) pip install openpyxl num2words pillow
  2) Install LibreOffice (free, no Excel/Office needed):
       https://www.libreoffice.org/download/download/
     Use the default install location — the script auto-detects:
       C:\\Program Files\\LibreOffice\\program\\soffice.exe
     If you installed it somewhere else, set an environment variable:
       setx SOFFICE_PATH "D:\\Apps\\LibreOffice\\program\\soffice.exe"
     (open a new terminal after using setx so it takes effect)
  3) python billing_engine.py

WHY LIBREOFFICE INSTEAD OF A HAND-BUILT PDF LAYOUT:
  Earlier versions of this script rebuilt the invoice layout from scratch in
  reportlab, guessing at fixed row numbers (e.g. "the declaration is always
  on row 45"). That only works for the exact item count it was tested with —
  add or remove an item and every hardcoded row below the item table points
  at the wrong cell, which is why the declaration/stamp block kept breaking.
  This version instead converts the ACTUAL formatted Excel sheet straight to
  PDF using LibreOffice in headless mode. Whatever you see in the .xlsx is
  exactly what lands in the .pdf — no separate layout to keep in sync.

CHANGELOG (this version):
  - FIX: header row ("Sr." / "Particulars") was missing its top border line;
    the whole header row now gets the same border box as the other columns.
  - FIX: the company stamp is embedded into the worksheet (images/stamp.jpg),
    positioned automatically between "For AIRZONE HVAC SYSTEMS" and
    "Authorized Signatory" wherever those rows land after items are
    inserted, and now scaled to the image's real aspect ratio instead of
    being force-squashed into a square.
  - FIX: "Email ID" lines under the company address now get a little
    top/bottom padding instead of looking cramped.
  - FIX (this update): the workbook template has a second, unrelated leftover
    sheet ("Sheet2" — an old invoice for a different client) that Excel
    always considered "visible". Every previous PDF export therefore
    silently included that old invoice as extra pages after the real one.
    The PDF step now works off a temporary single-sheet copy so only the
    actual invoice is exported — your source template.xlsx is untouched.
  - FIX (this update): the sheet has no print area / fit-to-page set, so a
    direct print or "Save as PDF" from Excel/LibreOffice used to spill the
    18-column-wide sheet across multiple pages. The PDF export now sets an
    explicit print area and "fit to 1 page wide" before converting, so the
    invoice always prints as a clean single page-width document.
  - REMOVED: the old reportlab-based export_pdf() and its hardcoded row
    numbers. PDF generation is now a straight LibreOffice conversion of the
    real worksheet (see export_pdf() below).
"""

import os, re, sys, shutil, subprocess, tempfile, datetime
from copy import copy
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.drawing.image import Image as XLImage
from num2words import num2words

# ─────────────────────────────────────────────────────────────────────────────
# INPUT PAYLOAD  –  update these for each new invoice
# ─────────────────────────────────────────────────────────────────────────────
invoice_data = {
    "client_name": "Swasti_Vinayaka",
    "discount"   : 40000.0,
    "gst_rate"   : 18,
    "items": [
        {"site":"Hi Site",  "desc":"6 HP - Side Discharge Outdoor Units (RXMQ6ARV16)", "hsn":"8415",   "qty":1,  "unit":"Nos", "rate":120124},
        {"site":"Hi Site",  "desc":"2.5 Tr 4 - Way Cassette unit",                     "hsn":"8415",   "qty":1,  "unit":"Nos", "rate":54300},
        {"site":"Low Site", "desc":"Supply & Installation 40mm CPVC Drain pipe",        "hsn":"998715", "qty":24, "unit":"Rmt", "rate":300},
        {"site":"Low Site", "desc":"Core Cutting",                                      "hsn":"998715", "qty":5,  "unit":"Nos", "rate":1500},
    ]
}

TEMPLATE_NAME = "template.xlsx"
OUTPUT_DIR    = "output"
IMAGES_DIR    = "images"
STAMP_FILE    = "stamp.jpg"
HI_SNOWPLOW   = 25
LO_SNOWPLOW   = 29
FOOTER_START  = 26
HEADER_ROW    = 24   # "Sr. / Particulars / HSN.../ Amount" row — fixed, never shifts

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ─────────────────────────────────────────────────────────────────────────────
# STYLE CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────
thin = Side(border_style='thin')
ITEM_ROW_FONT    = Font(name='Cambria', size=8)
ITEM_ROW_HEIGHT  = 10.0
ITEM_ROW_BORDERS = {
    1:  Border(left=thin, right=thin),
    2:  Border(left=thin),
    8:  Border(left=thin, right=thin),
    9:  Border(left=thin, right=thin),
    10: Border(right=thin),
    11: Border(right=thin),
    12: Border(left=thin, right=thin),
    13: Border(left=thin),
}

# ─────────────────────────────────────────────────────────────────────────────
# XLSX HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def copy_cell_style(src, tgt):
    if src.has_style:
        tgt.font = copy(src.font); tgt.border = copy(src.border)
        tgt.fill = copy(src.fill); tgt.alignment = copy(src.alignment)
        tgt.number_format = src.number_format

def clear_cell(cell):
    cell.value = None; cell.font = copy(ITEM_ROW_FONT)
    cell.border = Border(); cell.fill = PatternFill()
    cell.alignment = Alignment(); cell.number_format = 'General'

def apply_item_row_style(ws, row):
    for col in range(1, 18):
        cell = ws.cell(row=row, column=col)
        if isinstance(cell, openpyxl.cell.cell.MergedCell): continue
        cell.border = ITEM_ROW_BORDERS.get(col, Border())
        cell.font   = copy(ITEM_ROW_FONT)
    ws.row_dimensions[row].height = ITEM_ROW_HEIGHT

def shift_rows_down(ws, from_row, cur_max, max_col=18):
    for r in range(cur_max, from_row - 1, -1):
        for col in range(1, max_col + 1):
            src = ws.cell(row=r, column=col)
            tgt = ws.cell(row=r + 1, column=col)
            if isinstance(src, openpyxl.cell.cell.MergedCell): continue
            if isinstance(tgt, openpyxl.cell.cell.MergedCell): continue
            tgt.value = src.value; copy_cell_style(src, tgt); clear_cell(src)
        rd = ws.row_dimensions.get(r)
        ws.row_dimensions[r + 1].height = rd.height if rd else None
        if rd: rd.height = None
    to_remove = []; new_merges = []
    for m in list(ws.merged_cells.ranges):
        if m.min_row >= from_row:
            to_remove.append(str(m))
            new_merges.append((m.min_row+1, m.min_col, m.max_row+1, m.max_col))
    for ref in to_remove: ws.merged_cells.remove(ref)
    for (r1,c1,r2,c2) in new_merges:
        ws.merge_cells(start_row=r1,start_column=c1,end_row=r2,end_column=c2)
    return cur_max + 1

def insert_item_row(ws, at_row, cur_max):
    cur_max = shift_rows_down(ws, at_row, cur_max)
    apply_item_row_style(ws, at_row)
    ws.merge_cells(start_row=at_row, start_column=2, end_row=at_row, end_column=7)
    return cur_max

def W(ws, row, col_letter, value, bold=False, h=None, numfmt=None, fname='Cambria', fsize=8):
    col  = column_index_from_string(col_letter)
    cell = ws.cell(row=row, column=col)
    if isinstance(cell, openpyxl.cell.cell.MergedCell):
        for rng in ws.merged_cells.ranges:
            if rng.min_row<=row<=rng.max_row and rng.min_col<=col<=rng.max_col:
                cell = ws.cell(row=rng.min_row, column=rng.min_col); break
    if isinstance(cell, openpyxl.cell.cell.MergedCell): return
    cell.value = value
    f = copy(cell.font) if cell.has_style else Font()
    f.bold = bold; f.name = fname; f.size = fsize; cell.font = f
    if numfmt: cell.number_format = numfmt
    if h:
        al = copy(cell.alignment) if cell.has_style else Alignment()
        al.horizontal = {'c':'center','r':'right','l':'left'}.get(h,h)
        cell.alignment = al

def make_output_path(data):
    out_dir  = os.path.join(BASE_DIR, OUTPUT_DIR)
    os.makedirs(out_dir, exist_ok=True)
    client   = re.sub(r'[^\w]', '_', data.get("client_name", "Client"))
    date_str = datetime.date.today().strftime("%d%m%Y")
    base     = f"Invoice_{client}_{date_str}"
    for f in os.listdir(out_dir):
        if f.startswith(base):
            try: os.remove(os.path.join(out_dir, f))
            except: pass
    return os.path.join(out_dir, f"{base}_001.xlsx")

# ─────────────────────────────────────────────────────────────────────────────
# FIX #1 — header row top border ("Sr." / "Particulars" were missing it)
# ─────────────────────────────────────────────────────────────────────────────
def fix_header_top_border(ws, header_row=HEADER_ROW, last_col=12):
    """Make sure every cell across the header row has a full box border,
    matching whatever the right-hand columns (HSN/Qty/Unit/Rate/Amount)
    already had. This specifically restores the missing top border over
    'Sr.' and 'Particulars'."""
    for col in range(1, last_col + 1):
        cell = ws.cell(row=header_row, column=col)
        if isinstance(cell, openpyxl.cell.cell.MergedCell):
            continue
        b = cell.border
        cell.border = Border(
            left  = b.left   if (b.left   and b.left.style)   else thin,
            right = b.right  if (b.right  and b.right.style)  else thin,
            top   = thin,
            bottom= b.bottom if (b.bottom and b.bottom.style) else thin,
        )

# ─────────────────────────────────────────────────────────────────────────────
# FIX #2 — breathing room around the "Email ID" lines
# ─────────────────────────────────────────────────────────────────────────────
def fix_email_spacing(ws):
    """Adds a little top/bottom padding around the two Email ID rows so they
    don't look squeezed between the address block above and 'To,' below."""
    if ws.row_dimensions[11].height is not None:
        ws.row_dimensions[11].height = max(ws.row_dimensions[11].height, 7)
    if ws.row_dimensions[12].height is not None:
        ws.row_dimensions[12].height = max(ws.row_dimensions[12].height, 11)
    if ws.row_dimensions[13].height is not None:
        ws.row_dimensions[13].height = max(ws.row_dimensions[13].height, 11)

# ─────────────────────────────────────────────────────────────────────────────
# FIX #3 — actually embed the company stamp into the Excel file
# ─────────────────────────────────────────────────────────────────────────────
def insert_stamp(ws, images_dir=IMAGES_DIR, stamp_file=STAMP_FILE, target_width=90):
    """Finds 'For AIRZONE HVAC SYSTEMS' and 'Authorized Signatory' wherever
    they've ended up (their row shifts depending on how many items were
    inserted above them) and drops the stamp image in between, in the same
    column. Height is scaled to match the image's real aspect ratio so a
    non-square stamp.jpg doesn't get stretched. Returns True if the stamp
    was inserted, False if stamp.jpg wasn't found."""
    stamp_path = os.path.join(BASE_DIR, images_dir, stamp_file)
    if not os.path.exists(stamp_path):
        print(f"    ⚠️  Stamp not found at {stamp_path} — skipping stamp insert.")
        return False

    for_row = sign_row = col = None
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if v == 'For AIRZONE HVAC SYSTEMS':
                for_row, col = r, c
            elif v == 'Authorized Signatory':
                sign_row = r

    if not (for_row and sign_row):
        print("    ⚠️  Couldn't locate signature block — skipping stamp insert.")
        return False

    img = XLImage(stamp_path)
    # Preserve the stamp's real aspect ratio instead of forcing a square.
    try:
        orig_w, orig_h = img.width, img.height
        width  = target_width
        height = target_width * (orig_h / orig_w) if orig_w else target_width
    except Exception:
        width = height = target_width
    img.width, img.height = width, height

    mid_row = for_row + max(1, (sign_row - for_row) // 2)
    anchor  = f"{get_column_letter(col)}{mid_row}"
    ws.add_image(img, anchor)
    return True

# ─────────────────────────────────────────────────────────────────────────────
# PDF EXPORTER  —  real LibreOffice conversion of the actual worksheet
# ─────────────────────────────────────────────────────────────────────────────
def find_soffice():
    """Locate the LibreOffice CLI binary on Windows/macOS/Linux."""
    env_path = os.environ.get("SOFFICE_PATH")
    if env_path and os.path.exists(env_path):
        return env_path

    which = shutil.which("soffice") or shutil.which("soffice.exe")
    if which:
        return which

    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice",
        "/opt/libreoffice/program/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    return None

def export_pdf(excel_path, pdf_path, sheet_name=None):
    """Converts the ACTUAL formatted worksheet to PDF via LibreOffice headless
    mode — no separate hand-built layout, so nothing can drift out of sync
    with the .xlsx. Any other sheets in the workbook (e.g. leftover/unrelated
    sheets from the template) are excluded from the export by working off a
    temporary single-sheet copy; the real .xlsx on disk is left untouched."""
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError(
            "LibreOffice was not found. Install it from "
            "https://www.libreoffice.org/download/download/ (default install "
            "location is auto-detected), or set an environment variable "
            "SOFFICE_PATH pointing at soffice.exe."
        )

    wb = load_workbook(excel_path)
    ws = wb[sheet_name] if sheet_name else wb.active
    target_title = ws.title

    # Drop every other sheet so the PDF contains only the real invoice —
    # the template carries a leftover, unrelated second sheet that would
    # otherwise get exported as extra pages.
    for name in list(wb.sheetnames):
        if name != target_title:
            del wb[name]
    ws = wb[target_title]

    # Fit the sheet to one page wide (it's ~18 narrow columns) while leaving
    # the page height unconstrained so items are never squeezed/cut off.
    last_col_letter = get_column_letter(max(ws.max_column, 18))
    ws.print_area = f"A1:{last_col_letter}{ws.max_row}"
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left   = 0.3
    ws.page_margins.right  = 0.3
    ws.page_margins.top    = 0.3
    ws.page_margins.bottom = 0.3

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_xlsx = os.path.join(tmp_dir, "invoice_for_pdf.xlsx")
        wb.save(tmp_xlsx)

        result = subprocess.run(
            [soffice, "--headless", "--norestore", "--convert-to", "pdf",
             "--outdir", tmp_dir, tmp_xlsx],
            capture_output=True, text=True, timeout=120,
        )
        tmp_pdf = os.path.join(tmp_dir, "invoice_for_pdf.pdf")
        if result.returncode != 0 or not os.path.exists(tmp_pdf):
            raise RuntimeError(
                f"LibreOffice PDF conversion failed.\n"
                f"stdout: {result.stdout}\nstderr: {result.stderr}"
            )
        shutil.copy(tmp_pdf, pdf_path)
    return True

# ─────────────────────────────────────────────────────────────────────────────
# MAIN INVOICE GENERATOR
# ─────────────────────────────────────────────────────────────────────────────
def generate_invoice(data, template_name=TEMPLATE_NAME):
    template_path = os.path.join(BASE_DIR, template_name)
    excel_path    = make_output_path(data)
    pdf_path      = excel_path.replace(".xlsx", ".pdf")

    print(f"\n📋  Template : {template_path}")
    print(f"📂  Output   : {excel_path}\n")

    if not os.path.exists(template_path):
        print(f"❌  template.xlsx not found at:\n    {template_path}")
        print("    Put template.xlsx in the same folder as billing_engine.py")
        return

    wb      = load_workbook(template_path)
    ws      = wb.active
    cur_max = ws.max_row

    # ── Unmerge all footer merged ranges (save offsets to re-apply later) ─── #
    footer_merges = []
    for m in list(ws.merged_cells.ranges):
        if m.min_row >= FOOTER_START:
            footer_merges.append({
                'r1_off': m.min_row - FOOTER_START, 'c1': m.min_col,
                'r2_off': m.max_row - FOOTER_START, 'c2': m.max_col,
            })
    for fm in footer_merges:
        r1 = FOOTER_START + fm['r1_off']; r2 = FOOTER_START + fm['r2_off']
        ws.unmerge_cells(f"{get_column_letter(fm['c1'])}{r1}:{get_column_letter(fm['c2'])}{r2}")

    # ── Write site sections ───────────────────────────────────────────────── #
    def write_section(items, site_name, snowplow):
        nonlocal cur_max
        n = 0; subtotal = 0
        cur_max = insert_item_row(ws, snowplow, cur_max); n += 1
        W(ws, snowplow, 'B', site_name, bold=True)
        for seq, item in enumerate(items, 1):
            ins = snowplow + n
            cur_max = insert_item_row(ws, ins, cur_max); n += 1
            r = ins; amount = item['qty'] * item['rate']; subtotal += amount
            W(ws,r,'A',seq,h='c');         W(ws,r,'B',item['desc'],h='l')
            W(ws,r,'H',item['hsn'],h='c'); W(ws,r,'I',item['qty'],h='c')
            W(ws,r,'J',item['unit'],h='c')
            W(ws,r,'K',item['rate'],h='r', numfmt='#,##0.00')
            W(ws,r,'L',amount,      h='r', numfmt='#,##0.00')
        gst = subtotal * data['gst_rate'] / 100
        return n, subtotal, gst, subtotal + gst

    hi_items = [i for i in data['items'] if i['site'] == 'Hi Site']
    lo_items = [i for i in data['items'] if i['site'] == 'Low Site']

    n_hi = n_lo = 0
    hi_sub = hi_gst = hi_total = 0.0
    lo_sub = lo_gst = lo_total = 0.0

    if hi_items:
        n_hi, hi_sub, hi_gst, hi_total = write_section(hi_items, 'Hi Site', HI_SNOWPLOW)
    if lo_items:
        n_lo, lo_sub, lo_gst, lo_total = write_section(lo_items, 'Low Site', LO_SNOWPLOW + n_hi)

    combined    = hi_total + lo_total
    discount    = data.get('discount', 0.0)
    grand_total = combined - discount

    # ── Re-apply footer merges at new positions ───────────────────────────── #
    nf = FOOTER_START + n_hi + n_lo
    for fm in footer_merges:
        ws.merge_cells(start_row=nf+fm['r1_off'], start_column=fm['c1'],
                       end_row  =nf+fm['r2_off'], end_column  =fm['c2'])

    # ── Write footer values ───────────────────────────────────────────────── #
    f_hi_gross=26+n_hi;      f_hi_gst=27+n_hi;      f_hi_tot=28+n_hi
    f_lo_gross=30+n_hi+n_lo; f_lo_gst=31+n_hi+n_lo; f_lo_tot=32+n_hi+n_lo
    f_hi_comb=33+n_hi+n_lo;  f_combined=34+n_hi+n_lo
    f_discount=35+n_hi+n_lo; f_grand=36+n_hi+n_lo;  f_words=37+n_hi+n_lo

    W(ws,f_hi_gross,'L',hi_sub,               h='r',numfmt='#,##0.00')
    W(ws,f_hi_gst,  'L',hi_gst,               h='r',numfmt='#,##0.00')
    W(ws,f_hi_tot,  'L',hi_total,              h='r',numfmt='#,##0.00',bold=True)
    W(ws,f_lo_gross,'L',lo_sub,               h='r',numfmt='#,##0.00')
    W(ws,f_lo_gst,  'L',lo_gst,               h='r',numfmt='#,##0.00')
    W(ws,f_lo_tot,  'L',lo_total,              h='r',numfmt='#,##0.00',bold=True)
    W(ws,f_hi_comb, 'L',hi_total,              h='r',numfmt='#,##0.00',bold=True)
    W(ws,f_combined,'L',combined,              h='r',numfmt='#,##0.00',bold=True)
    W(ws,f_discount,'L',discount,              h='r',numfmt='#,##0.00')
    W(ws,f_grand,   'L',round(grand_total,2),  h='r',numfmt='#,##0.00',bold=True)
    rupees = num2words(round(grand_total), lang='en_IN').title() + ' Only'
    W(ws,f_words,'C',rupees,bold=True)

    # ── Apply the fixes ─────────────────────────────────────────────────────── #
    fix_header_top_border(ws)      # Sr./Particulars missing top border
    fix_email_spacing(ws)          # Email ID lines were cramped
    stamp_ok = insert_stamp(ws)    # embed images/stamp.jpg near the signature

    # ── Save Excel ────────────────────────────────────────────────────────── #
    print('💾  Saving Excel …')
    wb.save(excel_path)
    print(f'    ✅  {excel_path}')
    if stamp_ok:
        print('    ✅  Stamp embedded')

    # ── Export PDF (real LibreOffice conversion of the actual sheet) ──────── #
    print('📄  Generating PDF …')
    try:
        export_pdf(excel_path, pdf_path, sheet_name=ws.title)
        print(f'    ✅  {pdf_path}')
    except Exception as e:
        print(f'    ❌  PDF failed: {e}')

    # ── Summary ───────────────────────────────────────────────────────────── #
    sep = '─' * 54
    print(f'\n{sep}')
    print(f'  Hi Subtotal        : ₹{hi_sub:>12,.2f}')
    print(f'  Hi GST @{data["gst_rate"]}%       : ₹{hi_gst:>12,.2f}')
    print(f'  Hi Site Total      : ₹{hi_total:>12,.2f}')
    print(f'  Low Subtotal       : ₹{lo_sub:>12,.2f}')
    print(f'  Low GST @{data["gst_rate"]}%      : ₹{lo_gst:>12,.2f}')
    print(f'  Low Site Total     : ₹{lo_total:>12,.2f}')
    print(f'  Hi + Lo Combined   : ₹{combined:>12,.2f}')
    print(f'  Discount           : ₹{discount:>12,.2f}')
    print(f'  Grand Total        : ₹{grand_total:>12,.2f}')
    print(f'  In Words : {rupees}')
    print(sep)


if __name__ == '__main__':
    generate_invoice(invoice_data)