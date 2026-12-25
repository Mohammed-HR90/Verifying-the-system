"""Shared Excel formatting helpers (no VBA, openpyxl only)."""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

NAVY = "1F3864"
BLUE = "2F5597"
LIGHT = "D9E2F3"
PALE = "EEF3FA"
GREEN = "C6EFCE"
AMBER = "FFEB9C"
RED = "FFC7CE"
GREY = "F2F2F2"
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")      # editable input
CALC_FILL = PatternFill("solid", fgColor="EDEDED")       # formula / locked
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
SUB_FILL = PatternFill("solid", fgColor=LIGHT)
WARN_FILL = PatternFill("solid", fgColor=AMBER)

THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FONT = "Calibri"


import urllib.parse

def safe_url(url):
    """Return an Excel-safe URI: drop trailing descriptive text and percent-encode non-ASCII."""
    if url is None:
        return None
    url = str(url)
    url = url.split(" ", 1)[0] if " " in url else url
    return urllib.parse.quote(url, safe="/:?&=#%+-._~()[]")

def display(text):
    """Turn a bilingual 'AR | EN' string into a live three-view formula.

    AR shows Arabic, EN shows English, BILINGUAL shows both, and the system
    switch SYS_VIEW_SWITCH forces the bilingual fallback when it is off.
    Strings that are not exactly 'AR | EN' are returned unchanged.
    """
    if not isinstance(text, str) or text.count(" | ") != 1:
        return text
    ar, en = text.split(" | ")
    if not ar.strip() or not en.strip():
        return text
    esc = lambda s: s.replace('"', '""')
    a, e = esc(ar), esc(en)
    return (f'=IF(T_SYS_VIEW_SWITCH<>1,"{a} | {e}",'
            f'IF(VIEW_MODE="AR","{a}",IF(VIEW_MODE="EN","{e}","{a} | {e}")))')


def title(ws, text, ncols, row=1, size=14):
    ws.cell(row=row, column=1, value=display(text))
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max(1, ncols))
    c = ws.cell(row=row, column=1)
    c.font = Font(name=FONT, bold=True, size=size, color="FFFFFF")
    c.fill = HEAD_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[row].height = 30


def subtitle(ws, row, text, ncols, height=34):
    ws.cell(row=row, column=1, value=display(text))
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max(1, ncols))
    c = ws.cell(row=row, column=1)
    c.font = Font(name=FONT, italic=True, size=9, color="404040")
    c.fill = PatternFill("solid", fgColor=PALE)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[row].height = height


def section(ws, row, text, ncols):
    ws.cell(row=row, column=1, value=display(text))
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max(1, ncols))
    c = ws.cell(row=row, column=1)
    c.font = Font(name=FONT, bold=True, size=11, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


def header_row(ws, row, headers, widths=None, height=42, fill=HEAD_FILL):
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = Font(name=FONT, bold=True, size=9, color="FFFFFF")
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
    ws.row_dimensions[row].height = height
    if widths:
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w


def write_rows(ws, start_row, rows, numfmt=None, band=True, font_size=9):
    for r_off, row in enumerate(rows):
        r = start_row + r_off
        for c_off, val in enumerate(row, start=1):
            c = ws.cell(row=r, column=c_off, value=val)
            c.font = Font(name=FONT, size=font_size)
            c.border = BOX
            c.alignment = Alignment(vertical="top", wrap_text=False)
            if band and r_off % 2 == 1:
                c.fill = PatternFill("solid", fgColor=GREY)
        if numfmt:
            for col, fmt in numfmt.items():
                ws.cell(row=r, column=col).number_format = fmt
    return start_row + len(rows)


def make_table(ws, ref, name, style="TableStyleMedium2", show_row_stripes=True):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=show_row_stripes,
                                      showColumnStripes=False, showFirstColumn=False,
                                      showLastColumn=False)
    ws.add_table(t)
    return t


def dv_list(ws, ref, source, title="Select a value", msg=None, allow_blank=True):
    # OOXML stores validation formulas WITHOUT the leading '='. A leading '='
    # in <formula1> is a known Excel repair trigger (the rule is dropped on
    # open), so strip it here once for every caller.
    if isinstance(source, str) and source.startswith("="):
        source = source[1:]
    dv = DataValidation(type="list", formula1=source, allow_blank=allow_blank,
                        showDropDown=False, showErrorMessage=True, showInputMessage=True)
    dv.errorTitle = "Invalid value / قيمة غير صحيحة"
    dv.error = "Choose an item from the list. / اختر من القائمة."
    dv.promptTitle = title
    dv.prompt = msg or "Pick from the validated list. / اختر من القائمة المعتمدة."
    ws.add_data_validation(dv)
    dv.add(ref)
    return dv


def dv_custom(ws, ref, formula, error="Value violates the validation rule."):
    if isinstance(formula, str) and formula.startswith("="):
        formula = formula[1:]
    dv = DataValidation(type="custom", formula1=formula, allow_blank=True,
                        showErrorMessage=True)
    dv.errorTitle = "Validation failed / فشل التحقق"
    dv.error = error
    ws.add_data_validation(dv)
    dv.add(ref)
    return dv


def dv_whole(ws, ref, minimum=0, maximum=1000000, error="Whole number out of range."):
    dv = DataValidation(type="whole", operator="between", formula1=str(minimum),
                        formula2=str(maximum), allow_blank=True, showErrorMessage=True)
    dv.errorTitle = "Out of range / خارج النطاق"
    dv.error = error
    ws.add_data_validation(dv)
    dv.add(ref)
    return dv


def cf_equal(ws, ref, value, fill, font_color="9C0006", bold=False):
    ws.conditional_formatting.add(
        ref, CellIsRule(operator="equal", formula=[str(value)],
                        fill=PatternFill("solid", bgColor=fill),
                        font=Font(name=FONT, color=font_color, bold=bold)))


def cf_formula(ws, ref, formula, fill, font_color="9C0006", bold=False):
    ws.conditional_formatting.add(
        ref, FormulaRule(formula=[formula],
                         fill=PatternFill("solid", bgColor=fill),
                         font=Font(name=FONT, color=font_color, bold=bold)))


def cf_databar(ws, ref):
    ws.conditional_formatting.add(ref, ColorScaleRule(
        start_type="min", start_color="F8696B",
        mid_type="percentile", mid_value=50, mid_color="FFEB84",
        end_type="max", end_color="63BE7B"))


def lock_sheet(ws, password=None):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                c.protection = Protection(locked=True)
    ws.protection.sheet = True
    if password:
        ws.protection.password = password
    ws.protection.formatColumns = False
    ws.protection.formatRows = False


def print_setup(ws, landscape=True, fit_width=1):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = fit_width
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True


def note(ws, row, ncols, text):
    ws.cell(row=row, column=1, value=text)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max(1, ncols))
    c = ws.cell(row=row, column=1)
    c.font = Font(name=FONT, size=8, italic=True, color="595959")
    c.alignment = Alignment(vertical="top", wrap_text=True, indent=1)
    ws.row_dimensions[row].height = max(14, 12 * (1 + len(text) // 150))
