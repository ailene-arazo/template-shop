"""Shared Ubewise styling helpers for building spreadsheet templates with openpyxl."""
import pathlib
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.drawing.image import Image as XLImage

REPO = pathlib.Path(__file__).resolve().parents[4]
LOGO = REPO / "branding" / "logo" / "ubewise-logo-color.png"
MASCOT = REPO / "branding" / "logo" / "ube-buddy-mascot.png"
LOGO_ON_PURPLE = REPO / "branding" / "logo" / "ubewise-logo-on-purple.png"

UBE, UBE_L, YELLOW, CORAL, PINK, TEAL, COBALT, BLACK = (
    "6B3FA0", "E6D9F5", "ECE21C", "EC532B", "F4C2D0", "80CEC3", "198BD6", "121212")
INPUT = "FFFBD6"      # pale sunny yellow = "type here"
SOFT = "FAF7FD"
GRAY = "6B6B6B"
LINE = "DCD3EA"
FONT = "Arial"        # available in Excel and Google Sheets

PESO = '"₱"#,##0.00'
MONEY = '#,##0.00'
DATE = 'mmm d, yyyy'
PCT = '0%'


def F(color=BLACK, size=10, bold=False, italic=False):
    return Font(name=FONT, size=size, bold=bold, italic=italic, color=color)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


_side = Side(style="thin", color=LINE)
BOX = Border(left=_side, right=_side, top=_side, bottom=_side)


def q(sheet):
    """Quoted sheet prefix for formulas, e.g. q('Quarterly Tax') -> "'Quarterly Tax'!"."""
    return "'" + sheet.replace("'", "''") + "'!"


def base(ws, widths, tab=UBE, gridlines=False):
    ws.sheet_properties.tabColor = tab
    ws.sheet_view.showGridLines = gridlines
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def title(ws, text, subtitle, last_col):
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 20
    for c in range(1, last_col + 1):
        ws.cell(1, c).fill = fill(UBE)
        ws.cell(2, c).fill = fill(UBE_L)
    a = ws.cell(1, 1, text)
    a.font = F("FFFFFF", 16, True)
    a.alignment = Alignment(vertical="center", indent=1)
    b = ws.cell(2, 1, subtitle)
    b.font = F(UBE, 9, italic=True)
    b.alignment = Alignment(vertical="center", indent=1)


def headers(ws, row, col, labels, height=32, color=UBE, text="FFFFFF"):
    ws.row_dimensions[row].height = height
    for i, lab in enumerate(labels):
        c = ws.cell(row, col + i, lab)
        c.font = F(text, 9, True)
        c.fill = fill(color)
        c.border = BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def inp(c, fmt=None):
    """Style a cell as an input (yellow)."""
    c.fill = fill(INPUT)
    c.border = BOX
    c.font = F()
    if fmt:
        c.number_format = fmt


def calc(c, fmt=None, bold=False, color=BLACK):
    """Style a calculated cell (white)."""
    c.border = BOX
    c.font = F(color, bold=bold)
    if fmt:
        c.number_format = fmt


def label(ws, ref, text, size=10, bold=False, color=BLACK, italic=False, wrap=False):
    c = ws[ref]
    c.value = text
    c.font = F(color, size, bold, italic)
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def dropdown(ws, source, ref, strict=True):
    """List dropdown. `source` is a range like "Settings!$F$5:$F$20" or a literal '"Yes,No"'."""
    dv = DataValidation(type="list", formula1=source, allow_blank=True, showErrorMessage=strict)
    if strict:
        dv.errorTitle = "Please pick from the list"
        dv.error = "Choose one of the options in the dropdown."
    ws.add_data_validation(dv)
    dv.add(ref)


def image(ws, path, anchor, height):
    img = XLImage(str(path))
    ratio = height / img.height
    img.height = height
    img.width = int(img.width * ratio)
    ws.add_image(img, anchor)


def tile(ws, row, col, span, caption, value, sub, fmt, color):
    """A 3-row KPI tile: caption / big value / small sub-line, merged across `span` columns."""
    c1, c2 = get_column_letter(col), get_column_letter(col + span - 1)
    for r, (val, font, h) in enumerate([(caption, F(UBE, 9, True), 18),
                                        (value, F(BLACK, 18, True), 30),
                                        (sub, F(GRAY, 8), 16)]):
        rr = row + r
        ws.merge_cells(f"{c1}{rr}:{c2}{rr}")
        for cc in range(col, col + span):
            ws.cell(rr, cc).fill = fill(color)
        cell = ws[f"{c1}{rr}"]
        cell.value = val
        cell.font = font
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        if r == 1 and fmt:
            cell.number_format = fmt
        ws.row_dimensions[rr].height = max(ws.row_dimensions[rr].height or 0, h)


def start_here(ws, product, tagline, steps, good_to_know, disclaimer):
    base(ws, {"A": 3, "B": 100, "C": 24})
    ws.sheet_properties.tabColor = YELLOW
    image(ws, LOGO, "B2", 56)
    image(ws, MASCOT, "C6", 110)
    ws.row_dimensions[2].height = 48
    r = 5
    label(ws, f"B{r}", product, 18, True, UBE); r += 1
    label(ws, f"B{r}", tagline, 11, color=BLACK); r += 2
    label(ws, f"B{r}", "How to use it", 13, True, UBE); r += 1
    for i, s in enumerate(steps, 1):
        label(ws, f"B{r}", f"{i}.  {s}", 10, wrap=True)
        ws.row_dimensions[r].height = 28 if len(s) > 95 else 18
        r += 1
    r += 1
    label(ws, f"B{r}", "Colors", 13, True, UBE); r += 1
    c = label(ws, f"B{r}", "  Yellow cells: type here", 10); inp(c); r += 1
    c = label(ws, f"B{r}", "  White cells: calculated automatically, so please don't type over them", 10)
    calc(c); r += 2
    label(ws, f"B{r}", "Good to know", 13, True, UBE); r += 1
    for g in good_to_know:
        label(ws, f"B{r}", f"•  {g}", 10, wrap=True)
        ws.row_dimensions[r].height = 28 if len(g) > 95 else 18
        r += 1
    r += 1
    label(ws, f"B{r}", disclaimer, 8, color=GRAY, italic=True, wrap=True)
    ws.row_dimensions[r].height = 40
    r += 2
    label(ws, f"B{r}", "Works in Microsoft Excel (2010 or newer) and Google Sheets (File → Import → Upload).", 9, color=GRAY)
    r += 1
    label(ws, f"B{r}", "Made with 💜 by Ubewise · Smart tools. Sweet wins.", 9, True, UBE)


def finish(wb):
    wb.properties.creator = "Ubewise"
    wb.properties.lastModifiedBy = "Ubewise"
    wb.properties.company = None
    wb.calculation.fullCalcOnLoad = True
