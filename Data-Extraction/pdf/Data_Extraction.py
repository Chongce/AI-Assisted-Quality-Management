import re
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import PatternFill

pdf_path = r"C:\Users\ce\Desktop\SM\format coversion\3.pdf"
output_path = r"C:\Users\ce\Desktop\SM\format coversion\3.xlsx"


def to_hex(color):
    """Convert a PDF colour (gray, RGB or CMYK) to an Excel hex string like 'FF0000'."""
    if color is None:
        return None
    if isinstance(color, (int, float)):
        color = (color,)
    if len(color) == 1:
        g = color[0]
        rgb = (g, g, g)
    elif len(color) == 3:
        rgb = tuple(color)
    elif len(color) == 4:
        c, m, y, k = color
        rgb = ((1 - c) * (1 - k), (1 - m) * (1 - k), (1 - y) * (1 - k))
    else:
        return None
    return "%02X%02X%02X" % tuple(max(0, min(255, round(v * 255))) for v in rgb)


def fill_for_cell(page, bbox):
    """Find the filled rectangle that covers the centre of a table cell."""
    x0, top, x1, bottom = bbox
    cx, cy = (x0 + x1) / 2, (top + bottom) / 2
    for rect in page.rects:
        if not rect.get("fill"):
            continue
        if rect["x0"] <= cx <= rect["x1"] and rect["top"] <= cy <= rect["bottom"]:
            hex_color = to_hex(rect.get("non_stroking_color"))
            if hex_color:
                return hex_color
    return None


NUMBER_RE = re.compile(r"^[-+]?\d{1,3}(,\d{3})*(\.\d+)?$|^[-+]?\d+(\.\d+)?$")
PERCENT_RE = re.compile(r"^([-+]?\d+(\.\d+)?)\s*%$")


def convert_value(text):
    """Return (value, number_format). Numbers and percentages become real Excel numbers."""
    s = text.strip()
    if s == "":
        return None, None

    m = PERCENT_RE.match(s)
    if m:
        number = float(m.group(1))
        decimals = len(m.group(1).split(".")[1]) if "." in m.group(1) else 0
        fmt = "0" + ("." + "0" * decimals if decimals else "") + "%"
        return number / 100, fmt          # 100% is stored as 1 and shown as 100%

    if NUMBER_RE.match(s):
        clean = s.replace(",", "")
        if "." in clean:
            decimals = len(clean.split(".")[1])
            return float(clean), "0." + "0" * decimals
        return int(clean), "0"

    return text, None                      # plain text stays as it is


def extract_table_cells(page, table):
    """Return a list of rows, each a list of (text, hex_colour) tuples."""
    rows = []
    for row in table.rows:
        out_row = []
        for cell_bbox in row.cells:
            if cell_bbox is None:          # part of a merged cell
                out_row.append(("", None))
                continue
            text = page.crop(cell_bbox).extract_text() or ""
            out_row.append((text, fill_for_cell(page, cell_bbox)))
        rows.append(out_row)
    return rows


all_rows = []
header = None
table_count = 0

with pdfplumber.open(pdf_path) as pdf:
    for page in pdf.pages:
        for table in page.find_tables():
            rows = extract_table_cells(page, table)
            if not rows:
                continue
            table_count += 1

            if header is None:
                header = rows[0]
                all_rows.append(header)
                data_rows = rows[1:]
            else:
                # Skip the repeated header row in later tables
                if [t for t, _ in rows[0]] == [t for t, _ in header]:
                    data_rows = rows[1:]
                else:
                    data_rows = rows
            all_rows.extend(data_rows)

print(f"Found {table_count} table(s). Combined {len(all_rows)} rows.")

wb = Workbook()
ws = wb.active
ws.title = "Combined"

for r_idx, row in enumerate(all_rows, start=1):
    for c_idx, (text, hex_color) in enumerate(row, start=1):
        value, number_format = convert_value(text)
        cell = ws.cell(row=r_idx, column=c_idx, value=value)
        if number_format:
            cell.number_format = number_format
        if hex_color:
            cell.fill = PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")

wb.save(output_path)
print(f"Done! Saved to: {output_path}")