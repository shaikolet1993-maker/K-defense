#!/usr/bin/env python3
"""K Defense Financial Model Builder — Feroldi Style + Profit First"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# ─── Palette — Feroldi Pastel Style ──────────────────────────────────────────
C_HEADER_BG   = "1F3864"   # dark navy — main titles
C_HEADER_FG   = "FFFFFF"
C_SUBHDR_BG   = "2F5496"   # medium blue — month column headers
C_SUBHDR_FG   = "FFFFFF"
C_SECTION_BG  = "FF9900"   # orange — section dividers (Feroldi style)
C_SECTION_FG  = "FFFFFF"   # white text on orange

# Feroldi row-type colors:
C_INCOME_ROW  = "9FC5E8"   # light blue  — income / revenue rows
C_EXPENSE_ROW = "EA9999"   # light red   — expense rows
C_PROFIT_ROW  = "B6D7A8"   # light green — profit / total rows
C_PROFIT_BG   = "B6D7A8"   # alias kept for compatibility
C_NEUTRAL     = "F3F3F3"   # light gray  — neutral rows
C_HIGHLIGHT   = "FFF2CC"   # light yellow — highlights

C_INPUT_FG    = "0000FF"   # blue  — hard-coded inputs
C_FORMULA_FG  = "000000"   # black — formulas
C_LINK_FG     = "008000"   # green — cross-sheet links
C_TOTAL_BG    = "FFF2CC"   # light yellow — totals / highlights
C_ALT_BG      = "F5F5F5"   # light grey — kept for compatibility

MONTHS_HE = ["ינואר","פברואר","מרץ","אפריל","מאי","יוני",
              "יולי","אוגוסט","ספטמבר","אוקטובר","נובמבר","דצמבר"]

FMT_ILS   = '#,##0 ₪;(#,##0 ₪);"-"'
FMT_ILS0  = '#,##0;(#,##0);"-"'
FMT_PCT   = '0.0%;(0.0%);"-"'
FMT_INT   = '#,##0;(#,##0);"-"'


def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, color="000000", size=11, italic=False):
    return Font(bold=bold, color=color, size=size, italic=italic, name="Arial")

def border_thin():
    s = Side(style='thin', color='CCCCCC')
    return Border(left=s, right=s, top=s, bottom=s)

def border_medium_bottom():
    s = Side(style='medium', color='888888')
    t = Side(style='thin', color='CCCCCC')
    return Border(left=t, right=t, top=t, bottom=s)

def align(h='right', v='center', wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def set_col_width(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width


def header_cell(ws, row, col, value, bg=C_HEADER_BG, fg=C_HEADER_FG,
                bold=True, size=11, h='center', num_format=None, span=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font(bold=bold, color=fg, size=size)
    c.fill = fill(bg)
    c.alignment = align(h=h)
    c.border = border_thin()
    if num_format:
        c.number_format = num_format
    if span:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=col+span-1)
    return c


def input_cell(ws, row, col, value=None, num_format=FMT_ILS):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font(color=C_INPUT_FG)
    c.alignment = align()
    c.border = border_thin()
    c.number_format = num_format
    return c


def formula_cell(ws, row, col, formula, num_format=FMT_ILS, bg=None,
                 bold=False, color=C_FORMULA_FG):
    c = ws.cell(row=row, column=col, value=formula)
    c.font = font(color=color, bold=bold)
    c.alignment = align()
    c.border = border_thin()
    c.number_format = num_format
    if bg:
        c.fill = fill(bg)
    return c


def label_cell(ws, row, col, value, bold=False, bg=None, indent=0,
               size=11, color="000000"):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font(bold=bold, color=color, size=size)
    c.alignment = Alignment(horizontal='right', vertical='center', indent=indent)
    c.border = border_thin()
    if bg:
        c.fill = fill(bg)
    return c


def section_header(ws, row, col, value, ncols):
    """Orange section divider row — Feroldi style."""
    for c in range(col, col+ncols):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill(C_SECTION_BG)
        cell.border = border_thin()
    c = ws.cell(row=row, column=col, value=value)
    c.font = font(bold=True, size=11, color=C_SECTION_FG)
    c.alignment = align(h='right')
    return c


def freeze_and_rtl(ws, freeze_cell="A2"):
    ws.sheet_view.rightToLeft = True
    ws.freeze_panes = freeze_cell


def _ytd_cell(ws, row, col, cl_f, cl_l, bg=None, bold=True, color=C_FORMULA_FG,
              num_format=FMT_ILS, link_color=False):
    ytd = ws.cell(row, col, f"=SUM({cl_f}{row}:{cl_l}{row})")
    ytd.font = font(bold=bold, color=C_LINK_FG if link_color else color)
    ytd.number_format = num_format
    ytd.alignment = align()
    ytd.border = border_thin()
    if bg:
        ytd.fill = fill(bg)
    return ytd


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 1 – הגדרות (Settings)
# ═══════════════════════════════════════════════════════════════════════════════
def build_settings(wb):
    ws = wb.create_sheet("הגדרות")
    freeze_and_rtl(ws)
    ws.sheet_properties.tabColor = "4472C4"

    ws.merge_cells("A1:C1")
    c = ws["A1"]
    c.value = "K Defense — הגדרות ומחירון"
    c.font = font(bold=True, size=14, color=C_HEADER_FG)
    c.fill = fill(C_HEADER_BG)
    c.alignment = align(h='center')
    ws.row_dimensions[1].height = 28

    set_col_width(ws, 1, 34)
    set_col_width(ws, 2, 22)
    set_col_width(ws, 3, 28)

    def row(r, label, value, note="", fmt=FMT_ILS):
        label_cell(ws, r, 1, label)
        c = input_cell(ws, r, 2, value, num_format=fmt)
        label_cell(ws, r, 3, note, color="666666")
        return c

    r = 3
    section_header(ws, r, 1, "מחירי מוצרים", 3); r += 1
    ws.cell(r, 1, "מוצר").font = font(bold=True, color=C_HEADER_FG)
    ws.cell(r, 2, "מחיר (₪)").font = font(bold=True, color=C_HEADER_FG)
    ws.cell(r, 3, "הערות").font = font(bold=True, color=C_HEADER_FG)
    for col in [1, 2, 3]:
        ws.cell(r, col).fill = fill(C_SUBHDR_BG)
        ws.cell(r, col).alignment = align(h='center')
    r += 1
    row(r, "מנוי חודשי",      350, "לחודש"); r += 1          # B5
    row(r, "חבילת 10 שיעורים", 500, "חד פעמי"); r += 1       # B6
    row(r, "שיעור ניסיון",      99, "חד פעמי"); r += 1        # B7
    row(r, "שיעור בודד",        60, "walk-in"); r += 1         # B8
    row(r, "קורס/סדנה",          0, "מילוי ידני לפי מקרה"); r += 1  # B9

    r += 1
    section_header(ws, r, 1, "הגדרות בעל עסק", 3); r += 1
    row(r, "משיכת בעלים יעד (₪/חודש)", 10000, "10,000 ₪"); r += 1     # B12 (r was 11 after section, then +1 = 12? Let me recount)
    row(r, "% הפקדה פנסיה",   0.125, "12.5% מהמשיכה", fmt=FMT_PCT); r += 1   # B13

    r += 1
    section_header(ws, r, 1, "הוצאות קבועות עסק", 3); r += 1
    row(r, "שכירות אולם (₪/חודש)",   3500, ""); r += 1     # B16
    row(r, "ביטוח עסק (₪/חודש)",      200, ""); r += 1     # B17
    row(r, "רואה חשבון (₪/חודש)",     400, "ממוצע שנתי"); r += 1  # B18
    row(r, "תוכנה / CRM (₪/חודש)",    150, ""); r += 1     # B19
    row(r, "רכב (₪/חודש)",            800, "דלק + תחזוקה"); r += 1  # B20
    row(r, "הדרכה / קורסים (₪/חודש)", 200, "ממוצע"); r += 1   # B21
    row(r, "ציוד (₪/חודש)",           150, "ממוצע"); r += 1    # B22
    row(r, "משרד / שונות (₪/חודש)",   100, ""); r += 1         # B23

    r += 1
    section_header(ws, r, 1, "Profit First — הגדרות הקצאה", 3); r += 1
    row(r, "% רווח (Profit)",            0.05, "5% מכל הכנסה — לחשבון רווח", fmt=FMT_PCT); r += 1   # B26
    row(r, "% שכר בעלים (Owner Comp)",  0.50, "50% — שכר לבעלים",           fmt=FMT_PCT); r += 1   # B27
    row(r, "% מס (Tax Reserve)",         0.20, "20% — לחסכון מס",            fmt=FMT_PCT); r += 1   # B28
    row(r, "% הוצאות תפעול (OpEx)",     0.25, "25% — הוצאות עסק",           fmt=FMT_PCT); r += 1   # B29

    # Validation: total must = 100%
    label_cell(ws, r, 1, "סה\"כ (חייב = 100%)", bold=True)
    c = ws.cell(r, 2, "=B26+B27+B28+B29")
    c.font = font(bold=True, color="CC0000")
    c.number_format = FMT_PCT
    c.alignment = align()
    c.border = border_thin()
    label_cell(ws, r, 3, "שנה % כך שסה\"כ = 100%", color="CC0000")

    c = ws.cell(2, 3, "← שנה ערכים כחולים בלבד")
    c.font = font(italic=True, color="AA4400", size=9)

    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 2 – הכנסות (Revenue)
# ═══════════════════════════════════════════════════════════════════════════════
def build_revenue(wb):
    ws = wb.create_sheet("הכנסות")
    freeze_and_rtl(ws)
    ws.sheet_properties.tabColor = "70AD47"

    COL_MONTH  = 1
    COL_MNTH   = 2
    COL_PKG    = 3
    COL_TRIAL  = 4
    COL_SINGLE = 5
    COL_OTHER  = 6
    COL_TOTAL  = 7

    set_col_width(ws, COL_MONTH,  14)
    set_col_width(ws, COL_MNTH,   18)
    set_col_width(ws, COL_PKG,    22)
    set_col_width(ws, COL_TRIAL,  18)
    set_col_width(ws, COL_SINGLE, 18)
    set_col_width(ws, COL_OTHER,  20)
    set_col_width(ws, COL_TOTAL,  20)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
    c = ws.cell(1, 1, "K Defense — הכנסות חודשיות")
    c.font = font(bold=True, size=14, color=C_HEADER_FG)
    c.fill = fill(C_HEADER_BG)
    c.alignment = align(h='center')
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=7)
    c = ws.cell(2, 1,
        "מחירים לפי הגדרות: מנוי 350₪ | חבילה 500₪ | ניסיון 99₪ | בודד 60₪")
    c.font = font(size=9, color="555555", italic=True)
    c.alignment = align(h='center')

    r = 3
    headers = ["חודש", "מנויים חודשיים\n(כמות)", "חבילות 10\n(כמות)",
               "שיעורי ניסיון\n(כמות)", "שיעורים בודדים\n(כמות)",
               "הכנסות אחרות (₪)", "סה\"כ הכנסות"]
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(r, ci, h)
        cell.font = font(bold=True, color=C_HEADER_FG, size=10)
        cell.fill = fill(C_SUBHDR_BG)
        cell.alignment = align(h='center', wrap=True)
        cell.border = border_thin()
    ws.row_dimensions[r].height = 36

    # Price row (row 4)
    r = 4
    label_cell(ws, r, COL_MONTH, "מחיר ליחידה", bold=True, bg=C_NEUTRAL)
    for col, ref in [(COL_MNTH, "הגדרות!B5"),
                     (COL_PKG,  "הגדרות!B6"),
                     (COL_TRIAL,"הגדרות!B7"),
                     (COL_SINGLE,"הגדרות!B8")]:
        c = ws.cell(r, col, f"={ref}")
        c.font = font(color=C_LINK_FG, bold=True)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.fill = fill(C_NEUTRAL)
        c.border = border_thin()
    for col in [COL_OTHER, COL_TOTAL]:
        ws.cell(r, col).fill = fill(C_NEUTRAL)
        ws.cell(r, col).border = border_thin()

    PRICE_ROW = 4
    DATA_START = 5

    for mi, month in enumerate(MONTHS_HE):
        row_n = DATA_START + mi

        label_cell(ws, row_n, COL_MONTH, month, bold=True, bg=C_INCOME_ROW)

        for col in [COL_MNTH, COL_PKG, COL_TRIAL, COL_SINGLE]:
            c = ws.cell(row_n, col, 0)
            c.font = font(color=C_INPUT_FG)
            c.number_format = FMT_INT
            c.alignment = align()
            c.border = border_thin()
            c.fill = fill(C_INCOME_ROW)

        c = ws.cell(row_n, COL_OTHER, 0)
        c.font = font(color=C_INPUT_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_INCOME_ROW)

        mn_col  = get_column_letter(COL_MNTH)
        pk_col  = get_column_letter(COL_PKG)
        tr_col  = get_column_letter(COL_TRIAL)
        sg_col  = get_column_letter(COL_SINGLE)
        ot_col  = get_column_letter(COL_OTHER)
        p_row   = PRICE_ROW

        formula = (f"={mn_col}{row_n}*{mn_col}{p_row}"
                   f"+{pk_col}{row_n}*{pk_col}{p_row}"
                   f"+{tr_col}{row_n}*{tr_col}{p_row}"
                   f"+{sg_col}{row_n}*{sg_col}{p_row}"
                   f"+{ot_col}{row_n}")
        formula_cell(ws, row_n, COL_TOTAL, formula,
                     num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)

    # Annual totals row
    r = DATA_START + 12
    label_cell(ws, r, COL_MONTH, "סה\"כ שנתי", bold=True, bg=C_HEADER_BG)
    ws.cell(r, COL_MONTH).font = font(bold=True, color=C_HEADER_FG)

    for col in [COL_MNTH, COL_PKG, COL_TRIAL, COL_SINGLE]:
        cl = get_column_letter(col)
        formula_cell(ws, r, col,
                     f"=SUM({cl}{DATA_START}:{cl}{DATA_START+11})",
                     num_format=FMT_INT, bg=C_HEADER_BG, bold=True,
                     color=C_HEADER_FG)

    ot_l = get_column_letter(COL_OTHER)
    tt_l = get_column_letter(COL_TOTAL)
    formula_cell(ws, r, COL_OTHER,
                 f"=SUM({ot_l}{DATA_START}:{ot_l}{DATA_START+11})",
                 num_format=FMT_ILS, bg=C_HEADER_BG, bold=True, color=C_HEADER_FG)
    formula_cell(ws, r, COL_TOTAL,
                 f"=SUM({tt_l}{DATA_START}:{tt_l}{DATA_START+11})",
                 num_format=FMT_ILS, bg=C_HEADER_BG, bold=True, color=C_HEADER_FG)

    ws.freeze_panes = "B5"
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 3 – הוצאות עסקיות (Business Expenses)
# ═══════════════════════════════════════════════════════════════════════════════
def build_biz_expenses(wb):
    ws = wb.create_sheet("הוצאות עסקיות")
    freeze_and_rtl(ws)
    ws.sheet_properties.tabColor = "FF0000"

    FIXED_EXPENSES = [
        ("שכירות אולם",       "הגדרות!B16", False),
        ("פייסבוק / פרסום",   None,          False),
        ("ביטוח עסק",         "הגדרות!B17", False),
        ("רואה חשבון",        "הגדרות!B18", False),
        ("תוכנה / CRM",       "הגדרות!B19", False),
        ("ציוד",              "הגדרות!B22", False),
        ("רכב",               "הגדרות!B20", False),
        ("הדרכה / קורסים",    "הגדרות!B21", False),
        ("משרד / שונות",      "הגדרות!B23", False),
    ]
    EMPLOYEE_ROWS = [
        ("עובד 1 — שם",  None, True),
        ("עובד 2 — שם",  None, True),
        ("עובד 3 — שם",  None, True),
    ]
    OWNER_ROWS = [
        ("משיכת בעלים",   "הגדרות!B12", False),
        ("הפקדה פנסיונית","=הגדרות!B12*הגדרות!B13", False),
    ]

    all_rows = (
        [("הוצאות קבועות", None, "section")] +
        FIXED_EXPENSES +
        [("עובדים", None, "section")] +
        EMPLOYEE_ROWS +
        [("בעל עסק", None, "section")] +
        OWNER_ROWS
    )

    COL_CAT = 1
    MONTH_START = 2
    COL_TOTAL = 14

    set_col_width(ws, COL_CAT, 26)
    for m in range(12):
        set_col_width(ws, MONTH_START+m, 14)
    set_col_width(ws, COL_TOTAL, 16)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
    c = ws.cell(1, 1, "K Defense — הוצאות עסקיות")
    c.font = font(bold=True, size=14, color=C_HEADER_FG)
    c.fill = fill(C_HEADER_BG)
    c.alignment = align(h='center')
    ws.row_dimensions[1].height = 28

    r = 2
    header_cell(ws, r, COL_CAT, "קטגוריה", bg=C_SUBHDR_BG)
    for mi, m in enumerate(MONTHS_HE):
        header_cell(ws, r, MONTH_START+mi, m, bg=C_SUBHDR_BG)
    header_cell(ws, r, COL_TOTAL, "סה\"כ שנתי", bg=C_SUBHDR_BG)
    ws.row_dimensions[r].height = 22

    DATA_START = 3
    actual_data_rows = []

    r = DATA_START
    for item in all_rows:
        label, ref, kind = item

        if kind == "section":
            section_header(ws, r, COL_CAT, label, 14)
            r += 1
            continue

        actual_data_rows.append(r)

        label_cell(ws, r, COL_CAT, label, bg=C_EXPENSE_ROW)

        for mi in range(12):
            col = MONTH_START + mi

            if kind == True:
                c = ws.cell(r, col, 0)
                c.font = font(color=C_INPUT_FG)
                c.number_format = FMT_ILS
                c.alignment = align()
                c.border = border_thin()
                c.fill = fill(C_EXPENSE_ROW)
            elif ref is None:
                c = ws.cell(r, col, 0)
                c.font = font(color=C_INPUT_FG)
                c.number_format = FMT_ILS
                c.alignment = align()
                c.border = border_thin()
                c.fill = fill(C_EXPENSE_ROW)
            elif ref.startswith("="):
                formula_cell(ws, r, col, ref,
                             num_format=FMT_ILS, bg=C_EXPENSE_ROW, color=C_LINK_FG)
            else:
                c = ws.cell(r, col, f"={ref}")
                c.font = font(color=C_LINK_FG)
                c.number_format = FMT_ILS
                c.alignment = align()
                c.border = border_thin()
                c.fill = fill(C_EXPENSE_ROW)

        first_mc = get_column_letter(MONTH_START)
        last_mc  = get_column_letter(MONTH_START+11)
        formula_cell(ws, r, COL_TOTAL,
                     f"=SUM({first_mc}{r}:{last_mc}{r})",
                     num_format=FMT_ILS, bg=C_TOTAL_BG, bold=True)
        r += 1

    # Grand total row
    label_cell(ws, r, COL_CAT, "סה\"כ הוצאות", bold=True, bg=C_HEADER_BG)
    ws.cell(r, COL_CAT).font = font(bold=True, color=C_HEADER_FG)

    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        refs = "+".join(f"{cl}{dr}" for dr in actual_data_rows)
        formula_cell(ws, r, col, f"={refs}",
                     num_format=FMT_ILS, bg=C_HEADER_BG, bold=True,
                     color=C_HEADER_FG)

    tc = get_column_letter(COL_TOTAL)
    refs_total = "+".join(f"{tc}{dr}" for dr in actual_data_rows)
    formula_cell(ws, r, COL_TOTAL, f"={refs_total}",
                 num_format=FMT_ILS, bg=C_HEADER_BG, bold=True, color=C_HEADER_FG)

    ws.freeze_panes = "B3"
    ws._kd_grand_total_row = r
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 4 – רווח והפסד (P&L)
# ═══════════════════════════════════════════════════════════════════════════════
def build_pl(wb, rev_ws, exp_ws):
    ws = wb.create_sheet("רווח והפסד")
    freeze_and_rtl(ws)
    ws.sheet_properties.tabColor = "FFC000"

    COL_LABEL = 1
    MONTH_START = 2
    COL_YTD = 14

    set_col_width(ws, COL_LABEL, 28)
    for m in range(12):
        set_col_width(ws, MONTH_START+m, 14)
    set_col_width(ws, COL_YTD, 16)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
    c = ws.cell(1, 1, "K Defense — רווח והפסד")
    c.font = font(bold=True, size=14, color=C_HEADER_FG)
    c.fill = fill(C_HEADER_BG)
    c.alignment = align(h='center')
    ws.row_dimensions[1].height = 28

    r = 2
    header_cell(ws, r, COL_LABEL, "סעיף", bg=C_SUBHDR_BG)
    for mi, m in enumerate(MONTHS_HE):
        header_cell(ws, r, MONTH_START+mi, m, bg=C_SUBHDR_BG)
    header_cell(ws, r, COL_YTD, "YTD שנתי", bg=C_SUBHDR_BG)

    cl_f = get_column_letter(MONTH_START)
    cl_l = get_column_letter(MONTH_START+11)

    # ── Revenue section ────────────────────────────────────────────────────────
    r = 3
    section_header(ws, r, COL_LABEL, "הכנסות", 14)

    REV_DATA_START = 5
    rev_labels = ["מנויים חודשיים", "חבילות 10 שיעורים",
                  "שיעורי ניסיון", "שיעורים בודדים", "הכנסות אחרות"]

    r = 4
    rev_row_refs = {}
    for ri, lbl in enumerate(rev_labels):
        label_cell(ws, r, COL_LABEL, lbl, indent=1, bg=C_INCOME_ROW)
        for mi in range(12):
            col = MONTH_START + mi
            rev_src_row = REV_DATA_START + mi
            if lbl == "מנויים חודשיים":
                val = f"=הכנסות!B{rev_src_row}*הגדרות!B5"
            elif lbl == "חבילות 10 שיעורים":
                val = f"=הכנסות!C{rev_src_row}*הגדרות!B6"
            elif lbl == "שיעורי ניסיון":
                val = f"=הכנסות!D{rev_src_row}*הגדרות!B7"
            elif lbl == "שיעורים בודדים":
                val = f"=הכנסות!E{rev_src_row}*הגדרות!B8"
            else:
                val = f"=הכנסות!F{rev_src_row}"
            c = ws.cell(r, col, val)
            c.font = font(color=C_LINK_FG)
            c.number_format = FMT_ILS
            c.alignment = align()
            c.border = border_thin()
            c.fill = fill(C_INCOME_ROW)
        ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
        ytd.font = font(color=C_LINK_FG, bold=True)
        ytd.number_format = FMT_ILS
        ytd.alignment = align()
        ytd.border = border_thin()
        ytd.fill = fill(C_INCOME_ROW)
        rev_row_refs[lbl] = r
        r += 1

    # Total Revenue
    TOTAL_REV_ROW = r
    rev_data_rows = list(rev_row_refs.values())
    label_cell(ws, r, COL_LABEL, "סה\"כ הכנסות", bold=True, bg=C_PROFIT_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        refs = "+".join(f"{cl}{dr}" for dr in rev_data_rows)
        formula_cell(ws, r, col, f"={refs}",
                     num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"=SUM({cl_f}{r}:{cl_l}{r})",
                 num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    r += 1

    # ── Expense section ────────────────────────────────────────────────────────
    section_header(ws, r, COL_LABEL, "הוצאות", 14)
    r += 1

    EXP_GRAND_ROW = exp_ws._kd_grand_total_row
    exp_actual_rows = list(range(4, 13)) + list(range(14, 17)) + list(range(18, 20))
    exp_labels = [
        "שכירות אולם", "פייסבוק / פרסום", "ביטוח עסק", "רואה חשבון",
        "תוכנה / CRM", "ציוד", "רכב", "הדרכה / קורסים", "משרד / שונות",
        "עובד 1", "עובד 2", "עובד 3",
        "משיכת בעלים", "הפקדה פנסיונית"
    ]

    exp_pl_rows = []
    for ei, (elbl, erow) in enumerate(zip(exp_labels, exp_actual_rows)):
        label_cell(ws, r, COL_LABEL, elbl, indent=1, bg=C_EXPENSE_ROW)
        for mi in range(12):
            col = MONTH_START + mi
            src_col = get_column_letter(2 + mi)
            c = ws.cell(r, col, f"=הוצאות עסקיות!{src_col}{erow}")
            c.font = font(color=C_LINK_FG)
            c.number_format = FMT_ILS
            c.alignment = align()
            c.border = border_thin()
            c.fill = fill(C_EXPENSE_ROW)
        ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
        ytd.font = font(color=C_LINK_FG, bold=True)
        ytd.number_format = FMT_ILS
        ytd.alignment = align()
        ytd.border = border_thin()
        ytd.fill = fill(C_EXPENSE_ROW)
        exp_pl_rows.append(r)
        r += 1

    # Total Expenses
    TOTAL_EXP_ROW = r
    label_cell(ws, r, COL_LABEL, "סה\"כ הוצאות", bold=True, bg=C_EXPENSE_ROW)
    ws.cell(r, COL_LABEL).font = font(bold=True, color="000000")
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        refs = "+".join(f"{cl}{dr}" for dr in exp_pl_rows)
        formula_cell(ws, r, col, f"={refs}",
                     num_format=FMT_ILS, bg=C_EXPENSE_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"=SUM({cl_f}{r}:{cl_l}{r})",
                 num_format=FMT_ILS, bg=C_EXPENSE_ROW, bold=True)
    r += 1

    # ── Profitability section ──────────────────────────────────────────────────
    section_header(ws, r, COL_LABEL, "רווחיות", 14)
    r += 1

    OP_ROW = r
    label_cell(ws, r, COL_LABEL, "רווח תפעולי", bold=True, bg=C_PROFIT_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        formula_cell(ws, r, col,
                     f"={cl}{TOTAL_REV_ROW}-{cl}{TOTAL_EXP_ROW}",
                     num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"=SUM({cl_f}{r}:{cl_l}{r})",
                 num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    r += 1

    MARGIN_ROW = r
    label_cell(ws, r, COL_LABEL, "מרווח רווח (%)", bg=C_NEUTRAL)
    for mi in range(12):
        col = MONTH_START + mi
        op_cl = get_column_letter(col)
        c = ws.cell(r, col,
                    f"=IF({op_cl}{TOTAL_REV_ROW}=0,0,"
                    f"{op_cl}{OP_ROW}/{op_cl}{TOTAL_REV_ROW})")
        c.font = font(color=C_FORMULA_FG)
        c.number_format = FMT_PCT
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_NEUTRAL)
    c = ws.cell(r, COL_YTD,
                f"=IF(SUM({cl_f}{TOTAL_REV_ROW}:{cl_l}{TOTAL_REV_ROW})=0,0,"
                f"SUM({cl_f}{OP_ROW}:{cl_l}{OP_ROW})/"
                f"SUM({cl_f}{TOTAL_REV_ROW}:{cl_l}{TOTAL_REV_ROW}))")
    c.font = font(bold=True)
    c.number_format = FMT_PCT
    c.alignment = align()
    c.border = border_thin()
    c.fill = fill(C_NEUTRAL)

    ws.freeze_panes = "B3"
    ws._kd_total_rev_row = TOTAL_REV_ROW
    ws._kd_total_exp_row = TOTAL_EXP_ROW
    ws._kd_op_row = OP_ROW
    ws._kd_month_start = MONTH_START
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 5 – תזרים מזומנים (Cash Flow)
# ═══════════════════════════════════════════════════════════════════════════════
def build_cashflow(wb, pl_ws):
    ws = wb.create_sheet("תזרים מזומנים")
    freeze_and_rtl(ws)
    ws.sheet_properties.tabColor = "00B0F0"

    COL_LABEL = 1
    MONTH_START = 2
    COL_YTD = 14

    set_col_width(ws, COL_LABEL, 34)
    for m in range(12):
        set_col_width(ws, MONTH_START+m, 14)
    set_col_width(ws, COL_YTD, 16)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
    c = ws.cell(1, 1, "K Defense — תזרים מזומנים")
    c.font = font(bold=True, size=14, color=C_HEADER_FG)
    c.fill = fill(C_HEADER_BG)
    c.alignment = align(h='center')
    ws.row_dimensions[1].height = 28

    r = 2
    header_cell(ws, r, COL_LABEL, "סעיף", bg=C_SUBHDR_BG)
    for mi, m in enumerate(MONTHS_HE):
        header_cell(ws, r, MONTH_START+mi, m, bg=C_SUBHDR_BG)
    header_cell(ws, r, COL_YTD, "YTD", bg=C_SUBHDR_BG)

    TREV = pl_ws._kd_total_rev_row
    TEXP = pl_ws._kd_total_exp_row
    OP   = pl_ws._kd_op_row

    cl_f = get_column_letter(MONTH_START)
    cl_l = get_column_letter(MONTH_START+11)

    r = 3
    section_header(ws, r, COL_LABEL, "פעילות שוטפת", 14)
    r += 1

    OPEN_ROW = r
    label_cell(ws, r, COL_LABEL, "יתרת פתיחה", bg=C_NEUTRAL)
    c = ws.cell(r, MONTH_START, 0)
    c.font = font(color=C_INPUT_FG)
    c.number_format = FMT_ILS
    c.alignment = align()
    c.border = border_thin()
    c.fill = fill(C_NEUTRAL)
    for mi in range(1, 12):
        col = MONTH_START + mi
        c = ws.cell(r, col, None)  # will be filled after closing balance
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_NEUTRAL)
    ytd = ws.cell(r, COL_YTD, f"={get_column_letter(MONTH_START)}{r}")
    ytd.font = font()
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_NEUTRAL)
    r += 1

    INFLOW_ROW = r
    label_cell(ws, r, COL_LABEL, "תקבולים (הכנסות)", bg=C_INCOME_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        c = ws.cell(r, col, f"=רווח והפסד!{cl}{TREV}")
        c.font = font(color=C_LINK_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_INCOME_ROW)
    ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
    ytd.font = font(bold=True, color=C_LINK_FG)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_INCOME_ROW)
    r += 1

    OUTFLOW_ROW = r
    label_cell(ws, r, COL_LABEL, "תשלומים (הוצאות)", bg=C_EXPENSE_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        c = ws.cell(r, col, f"=רווח והפסד!{cl}{TEXP}")
        c.font = font(color=C_LINK_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_EXPENSE_ROW)
    ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
    ytd.font = font(bold=True, color=C_LINK_FG)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_EXPENSE_ROW)
    r += 1

    NET_OP_ROW = r
    label_cell(ws, r, COL_LABEL, "תזרים נטו מפעילות שוטפת", bold=True, bg=C_PROFIT_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        formula_cell(ws, r, col,
                     f"={cl}{INFLOW_ROW}-{cl}{OUTFLOW_ROW}",
                     num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"=SUM({cl_f}{r}:{cl_l}{r})",
                 num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    r += 1

    CLOSE_ROW = r
    label_cell(ws, r, COL_LABEL, "יתרת סגירה", bold=True, bg=C_PROFIT_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        open_cl = get_column_letter(col)
        formula_cell(ws, r, col,
                     f"={open_cl}{OPEN_ROW}+{open_cl}{NET_OP_ROW}",
                     num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"={get_column_letter(MONTH_START+11)}{r}",
                 num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)

    # Fill opening balance for months 2-12
    for mi in range(1, 12):
        col = MONTH_START + mi
        prev_col = get_column_letter(col - 1)
        c = ws.cell(OPEN_ROW, col, f"={prev_col}{CLOSE_ROW}")
        c.font = font(color=C_FORMULA_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_NEUTRAL)
    r += 1

    # ── Tax reserves section (informational) ──────────────────────────────────
    r += 1
    section_header(ws, r, COL_LABEL, "הפרשות מס מומלצות (לידיעה בלבד)", 14)
    r += 1

    tax_rows = [
        ("מע\"מ לשלם (17% מהכנסות)",       f"=רווח והפסד!{{cl}}{TREV}*0.17"),
        ("ביטוח לאומי (~12% משכר בעלים)", "=הגדרות!B12*0.12"),
        ("מס הכנסה (~10% משכר בעלים)",    "=הגדרות!B12*0.10"),
    ]

    tax_actual_rows = []
    for tax_label, tax_formula_tmpl in tax_rows:
        label_cell(ws, r, COL_LABEL, tax_label, bg=C_EXPENSE_ROW)
        for mi in range(12):
            col = MONTH_START + mi
            cl = get_column_letter(col)
            formula = tax_formula_tmpl.replace("{cl}", cl)
            c = ws.cell(r, col, formula)
            c.font = font(color=C_FORMULA_FG)
            c.number_format = FMT_ILS
            c.alignment = align()
            c.border = border_thin()
            c.fill = fill(C_EXPENSE_ROW)
        ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
        ytd.font = font(bold=True)
        ytd.number_format = FMT_ILS
        ytd.alignment = align()
        ytd.border = border_thin()
        ytd.fill = fill(C_EXPENSE_ROW)
        tax_actual_rows.append(r)
        r += 1

    # Total to reserve
    label_cell(ws, r, COL_LABEL, "סה\"כ לשמור בצד למס", bold=True, bg=C_EXPENSE_ROW)
    ws.cell(r, COL_LABEL).font = font(bold=True)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        refs = "+".join(f"{cl}{tr}" for tr in tax_actual_rows)
        formula_cell(ws, r, col, f"={refs}",
                     num_format=FMT_ILS, bg=C_EXPENSE_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"=SUM({cl_f}{r}:{cl_l}{r})",
                 num_format=FMT_ILS, bg=C_EXPENSE_ROW, bold=True)

    ws.freeze_panes = "B3"
    ws._kd_close_row = CLOSE_ROW
    ws._kd_month_start = MONTH_START
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 6 – הקצאה חודשית — Profit First
# ═══════════════════════════════════════════════════════════════════════════════
def build_profit_first(wb, exp_ws):
    ws = wb.create_sheet("הקצאה חודשית")
    freeze_and_rtl(ws)
    ws.sheet_properties.tabColor = "70AD47"

    COL_LABEL = 1
    MONTH_START = 2
    COL_YTD = 14

    set_col_width(ws, COL_LABEL, 34)
    for m in range(12):
        set_col_width(ws, MONTH_START+m, 14)
    set_col_width(ws, COL_YTD, 18)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
    c = ws.cell(1, 1, "K Defense — הקצאה חודשית (Profit First)")
    c.font = font(bold=True, size=14, color=C_HEADER_FG)
    c.fill = fill(C_HEADER_BG)
    c.alignment = align(h='center')
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=14)
    c = ws.cell(2, 1,
        "Profit First: כל שקל שנכנס מתחלק לדליים — רווח, שכר, מס, הוצאות תפעול")
    c.font = font(size=9, color="555555", italic=True)
    c.alignment = align(h='center')

    r = 3
    header_cell(ws, r, COL_LABEL, "סעיף", bg=C_SUBHDR_BG)
    for mi, m in enumerate(MONTHS_HE):
        header_cell(ws, r, MONTH_START+mi, m, bg=C_SUBHDR_BG)
    header_cell(ws, r, COL_YTD, "סה\"כ שנתי", bg=C_SUBHDR_BG)
    ws.row_dimensions[r].height = 22

    cl_f = get_column_letter(MONTH_START)
    cl_l = get_column_letter(MONTH_START+11)

    def pf_row(r, label, formula_tmpl, bg, link=False, is_input=False):
        label_cell(ws, r, COL_LABEL, label, bg=bg)
        for mi in range(12):
            col = MONTH_START + mi
            cl = get_column_letter(col)
            formula = formula_tmpl.replace("{cl}", cl).replace("{mi}", str(mi))
            if is_input:
                c = ws.cell(r, col, 0)
                c.font = font(color=C_INPUT_FG)
            else:
                c = ws.cell(r, col, formula)
                c.font = font(color=C_LINK_FG if link else C_FORMULA_FG)
            c.number_format = FMT_ILS
            c.alignment = align()
            c.border = border_thin()
            c.fill = fill(bg)
        ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
        ytd.font = font(bold=True, color=C_LINK_FG if link else C_FORMULA_FG)
        ytd.number_format = FMT_ILS
        ytd.alignment = align()
        ytd.border = border_thin()
        ytd.fill = fill(bg)

    # Section 1: Income
    r = 4
    section_header(ws, r, COL_LABEL, "הכנסות גולמיות", 14)
    r += 1

    INCOME_ROW = r
    pf_row(r, "סה\"כ הכנסות חודשי",
           "=הכנסות!G{5_plus_mi}".replace("{5_plus_mi}", ""),
           C_INCOME_ROW, link=True)
    # Override: the formula needs the right row per month
    for mi in range(12):
        col = MONTH_START + mi
        rev_row = 5 + mi
        c = ws.cell(r, col, f"=הכנסות!G{rev_row}")
        c.font = font(color=C_LINK_FG, bold=True)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_INCOME_ROW)
    ws.cell(r, COL_LABEL).font = font(bold=True)
    r += 1

    # Section 2: Target allocation
    section_header(ws, r, COL_LABEL, "יעד הקצאה (לפי הגדרות Profit First)", 14)
    r += 1

    PROFIT_TARGET = r
    pf_row(r, "רווח (Profit) — יעד",
           "={cl}" + str(INCOME_ROW) + "*הגדרות!B26",
           C_PROFIT_ROW)
    r += 1

    COMP_TARGET = r
    pf_row(r, "שכר בעלים (Owner Comp) — יעד",
           "={cl}" + str(INCOME_ROW) + "*הגדרות!B27",
           C_INCOME_ROW)
    r += 1

    TAX_TARGET = r
    pf_row(r, "מס (Tax Reserve) — יעד",
           "={cl}" + str(INCOME_ROW) + "*הגדרות!B28",
           C_EXPENSE_ROW)
    r += 1

    OPEX_TARGET = r
    pf_row(r, "הוצאות תפעול (OpEx) — יעד",
           "={cl}" + str(INCOME_ROW) + "*הגדרות!B29",
           C_NEUTRAL)
    r += 1

    # Total allocation
    label_cell(ws, r, COL_LABEL, "סה\"כ הקצאות (צריך = הכנסות)", bold=True, bg=C_TOTAL_BG)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        formula_cell(ws, r, col,
                     f"={cl}{PROFIT_TARGET}+{cl}{COMP_TARGET}+{cl}{TAX_TARGET}+{cl}{OPEX_TARGET}",
                     num_format=FMT_ILS, bg=C_TOTAL_BG, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"=SUM({cl_f}{r}:{cl_l}{r})",
                 num_format=FMT_ILS, bg=C_TOTAL_BG, bold=True)
    r += 1

    # Section 3: Actual
    section_header(ws, r, COL_LABEL, "בפועל (Actual)", 14)
    r += 1

    PROFIT_ACTUAL = r
    pf_row(r, "רווח ששמרתם בצד (₪)", "", C_PROFIT_ROW, is_input=True)
    r += 1

    OWNER_ROW_IN_EXP = exp_ws._kd_grand_total_row - 2  # משיכת בעלים row = 18
    COMP_ACTUAL = r
    label_cell(ws, r, COL_LABEL, "שכר בעלים בפועל (₪)", bg=C_INCOME_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        src_col = get_column_letter(2 + mi)
        c = ws.cell(r, col, f"=הוצאות עסקיות!{src_col}{OWNER_ROW_IN_EXP}")
        c.font = font(color=C_LINK_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_INCOME_ROW)
    ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
    ytd.font = font(bold=True, color=C_LINK_FG)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_INCOME_ROW)
    r += 1

    TAX_ACTUAL = r
    pf_row(r, "מס שהפרשתם בפועל (₪)", "", C_EXPENSE_ROW, is_input=True)
    r += 1

    EXP_GRAND_ROW = exp_ws._kd_grand_total_row
    OPEX_ACTUAL = r
    label_cell(ws, r, COL_LABEL, "הוצאות תפעול בפועל (₪)", bg=C_NEUTRAL)
    for mi in range(12):
        col = MONTH_START + mi
        src_col = get_column_letter(2 + mi)
        c = ws.cell(r, col, f"=הוצאות עסקיות!{src_col}{EXP_GRAND_ROW}")
        c.font = font(color=C_LINK_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_NEUTRAL)
    ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
    ytd.font = font(bold=True, color=C_LINK_FG)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_NEUTRAL)
    r += 1

    # Section 4: Gaps
    section_header(ws, r, COL_LABEL, "פער (יעד - בפועל)  |  + = חסרון", 14)
    r += 1

    gap_defs = [
        ("פער רווח",              PROFIT_TARGET, PROFIT_ACTUAL, C_PROFIT_ROW),
        ("פער שכר בעלים",         COMP_TARGET,   COMP_ACTUAL,   C_INCOME_ROW),
        ("פער מס",                TAX_TARGET,    TAX_ACTUAL,    C_EXPENSE_ROW),
        ("פער הוצאות תפעול",      OPEX_TARGET,   OPEX_ACTUAL,   C_NEUTRAL),
    ]
    for gap_label, tgt, act, bg in gap_defs:
        label_cell(ws, r, COL_LABEL, gap_label, bg=bg)
        for mi in range(12):
            col = MONTH_START + mi
            cl = get_column_letter(col)
            c = ws.cell(r, col, f"={cl}{tgt}-{cl}{act}")
            c.font = font(color=C_FORMULA_FG)
            c.number_format = FMT_ILS
            c.alignment = align()
            c.border = border_thin()
            c.fill = fill(bg)
        ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
        ytd.font = font(bold=True)
        ytd.number_format = FMT_ILS
        ytd.alignment = align()
        ytd.border = border_thin()
        ytd.fill = fill(bg)
        r += 1

    ws.freeze_panes = "B4"
    ws._kd_income_row = INCOME_ROW
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 7 – מאזן (Balance Sheet)
# ═══════════════════════════════════════════════════════════════════════════════
def build_balance_sheet(wb, cf_ws):
    ws = wb.create_sheet("מאזן")
    freeze_and_rtl(ws)
    ws.sheet_properties.tabColor = "7030A0"

    COL_LABEL = 1
    MONTH_START = 2
    COL_YTD = 14

    set_col_width(ws, COL_LABEL, 28)
    for m in range(12):
        set_col_width(ws, MONTH_START+m, 14)
    set_col_width(ws, COL_YTD, 16)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
    c = ws.cell(1, 1, "K Defense — מאזן")
    c.font = font(bold=True, size=14, color=C_HEADER_FG)
    c.fill = fill(C_HEADER_BG)
    c.alignment = align(h='center')
    ws.row_dimensions[1].height = 28

    r = 2
    header_cell(ws, r, COL_LABEL, "סעיף", bg=C_SUBHDR_BG)
    for mi, m in enumerate(MONTHS_HE):
        header_cell(ws, r, MONTH_START+mi, m, bg=C_SUBHDR_BG)
    header_cell(ws, r, COL_YTD, "סוף שנה", bg=C_SUBHDR_BG)

    CLOSE_ROW = cf_ws._kd_close_row
    cl_f = get_column_letter(MONTH_START)
    cl_l = get_column_letter(MONTH_START+11)

    r = 3
    section_header(ws, r, COL_LABEL, "נכסים (Assets)", 14)
    r += 1

    CASH_ROW = r
    label_cell(ws, r, COL_LABEL, "מזומן בבנק", bg=C_INCOME_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        c = ws.cell(r, col, f"=תזרים מזומנים!{cl}{CLOSE_ROW}")
        c.font = font(color=C_LINK_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_INCOME_ROW)
    cl_last = get_column_letter(MONTH_START+11)
    ytd = ws.cell(r, COL_YTD, f"=תזרים מזומנים!{cl_last}{CLOSE_ROW}")
    ytd.font = font(color=C_LINK_FG, bold=True)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_INCOME_ROW)
    r += 1

    RECV_ROW = r
    label_cell(ws, r, COL_LABEL, "חייבים (לקוחות שטרם שילמו)", bg=C_INCOME_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        c = ws.cell(r, col, 0)
        c.font = font(color=C_INPUT_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_INCOME_ROW)
    ytd = ws.cell(r, COL_YTD, f"={get_column_letter(MONTH_START+11)}{r}")
    ytd.font = font(bold=True)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_INCOME_ROW)
    r += 1

    EQUIP_ROW = r
    label_cell(ws, r, COL_LABEL, "ציוד (נטו)", bg=C_INCOME_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        c = ws.cell(r, col, 0)
        c.font = font(color=C_INPUT_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_INCOME_ROW)
    ytd = ws.cell(r, COL_YTD, f"={get_column_letter(MONTH_START+11)}{r}")
    ytd.font = font(bold=True)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_INCOME_ROW)
    r += 1

    TOT_ASSET_ROW = r
    label_cell(ws, r, COL_LABEL, "סה\"כ נכסים", bold=True, bg=C_PROFIT_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        formula_cell(ws, r, col,
                     f"={cl}{CASH_ROW}+{cl}{RECV_ROW}+{cl}{EQUIP_ROW}",
                     num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"={get_column_letter(MONTH_START+11)}{r}",
                 num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    r += 1

    section_header(ws, r, COL_LABEL, "התחייבויות (Liabilities)", 14)
    r += 1

    PAYABLE_ROW = r
    label_cell(ws, r, COL_LABEL, "ספקים (זכאים)", bg=C_EXPENSE_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        c = ws.cell(r, col, 0)
        c.font = font(color=C_INPUT_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_EXPENSE_ROW)
    ytd = ws.cell(r, COL_YTD, f"={get_column_letter(MONTH_START+11)}{r}")
    ytd.font = font(bold=True)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_EXPENSE_ROW)
    r += 1

    TOT_LIAB_ROW = r
    label_cell(ws, r, COL_LABEL, "סה\"כ התחייבויות", bold=True, bg=C_EXPENSE_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        formula_cell(ws, r, col, f"={cl}{PAYABLE_ROW}",
                     num_format=FMT_ILS, bg=C_EXPENSE_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"={get_column_letter(MONTH_START+11)}{r}",
                 num_format=FMT_ILS, bg=C_EXPENSE_ROW, bold=True)
    r += 1

    section_header(ws, r, COL_LABEL, "הון עצמי (Equity)", 14)
    r += 1

    EQUITY_ROW = r
    label_cell(ws, r, COL_LABEL, "הון עצמי", bold=True, bg=C_PROFIT_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        formula_cell(ws, r, col,
                     f"={cl}{TOT_ASSET_ROW}-{cl}{TOT_LIAB_ROW}",
                     num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"={get_column_letter(MONTH_START+11)}{r}",
                 num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    r += 1

    CHECK_ROW = r
    label_cell(ws, r, COL_LABEL, "בדיקת איזון (0 = תקין)", bold=True, bg=C_NEUTRAL)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        c = ws.cell(r, col,
                    f"={cl}{TOT_ASSET_ROW}-{cl}{TOT_LIAB_ROW}-{cl}{EQUITY_ROW}")
        c.font = font(bold=True, color="FF0000")
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_NEUTRAL)
    cl = get_column_letter(MONTH_START+11)
    c = ws.cell(r, COL_YTD,
                f"={cl}{TOT_ASSET_ROW}-{cl}{TOT_LIAB_ROW}-{cl}{EQUITY_ROW}")
    c.font = font(bold=True, color="FF0000")
    c.number_format = FMT_ILS
    c.alignment = align()
    c.border = border_thin()
    c.fill = fill(C_NEUTRAL)

    ws.freeze_panes = "B3"
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 8 – הוצאות אישיות (Personal Expenses)
# ═══════════════════════════════════════════════════════════════════════════════
def build_personal(wb):
    ws = wb.create_sheet("הוצאות אישיות")
    freeze_and_rtl(ws)
    ws.sheet_properties.tabColor = "FF7F50"

    COL_LABEL = 1
    MONTH_START = 2
    COL_YTD = 14

    set_col_width(ws, COL_LABEL, 28)
    for m in range(12):
        set_col_width(ws, MONTH_START+m, 14)
    set_col_width(ws, COL_YTD, 16)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
    c = ws.cell(1, 1, "K Defense — הוצאות והכנסות אישיות")
    c.font = font(bold=True, size=14, color=C_HEADER_FG)
    c.fill = fill(C_HEADER_BG)
    c.alignment = align(h='center')
    ws.row_dimensions[1].height = 28

    r = 2
    header_cell(ws, r, COL_LABEL, "סעיף", bg=C_SUBHDR_BG)
    for mi, m in enumerate(MONTHS_HE):
        header_cell(ws, r, MONTH_START+mi, m, bg=C_SUBHDR_BG)
    header_cell(ws, r, COL_YTD, "YTD", bg=C_SUBHDR_BG)

    cl_f = get_column_letter(MONTH_START)
    cl_l = get_column_letter(MONTH_START+11)

    r = 3
    section_header(ws, r, COL_LABEL, "הכנסות אישיות", 14)
    r += 1

    DRAW_ROW = r
    label_cell(ws, r, COL_LABEL, "משיכת בעלים מהעסק", bg=C_INCOME_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        c = ws.cell(r, col, "=הגדרות!B12")
        c.font = font(color=C_LINK_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_INCOME_ROW)
    ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
    ytd.font = font(color=C_LINK_FG, bold=True)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_INCOME_ROW)
    r += 1

    OTHER_INC_ROW = r
    label_cell(ws, r, COL_LABEL, "הכנסות אחרות (₪)", bg=C_INCOME_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        c = ws.cell(r, col, 0)
        c.font = font(color=C_INPUT_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_INCOME_ROW)
    ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
    ytd.font = font(bold=True)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_INCOME_ROW)
    r += 1

    TOT_INC_ROW = r
    label_cell(ws, r, COL_LABEL, "סה\"כ הכנסות אישיות", bold=True, bg=C_PROFIT_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        formula_cell(ws, r, col,
                     f"={cl}{DRAW_ROW}+{cl}{OTHER_INC_ROW}",
                     num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"=SUM({cl_f}{r}:{cl_l}{r})",
                 num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    r += 1

    section_header(ws, r, COL_LABEL, "הוצאות אישיות", 14)
    r += 1

    PERSONAL_EXPENSES = [
        "שכירות / משכנתא",
        "מזון",
        "רכב (דלק, ביטוח, תחזוקה)",
        "חשבונות (חשמל, מים, אינטרנט)",
        "ביטוח בריאות / סיעוד",
        "ילדים (גן, חינוך)",
        "בילויים / פנאי",
        "ביגוד",
        "חיסכון / השקעות",
        "הוצאות אחרות",
    ]

    exp_pers_rows = []
    for label in PERSONAL_EXPENSES:
        label_cell(ws, r, COL_LABEL, label, bg=C_EXPENSE_ROW)
        for mi in range(12):
            col = MONTH_START + mi
            c = ws.cell(r, col, 0)
            c.font = font(color=C_INPUT_FG)
            c.number_format = FMT_ILS
            c.alignment = align()
            c.border = border_thin()
            c.fill = fill(C_EXPENSE_ROW)
        ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
        ytd.font = font(bold=True)
        ytd.number_format = FMT_ILS
        ytd.alignment = align()
        ytd.border = border_thin()
        ytd.fill = fill(C_EXPENSE_ROW)
        exp_pers_rows.append(r)
        r += 1

    TOT_EXP_ROW = r
    label_cell(ws, r, COL_LABEL, "סה\"כ הוצאות אישיות", bold=True, bg=C_EXPENSE_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        refs = "+".join(f"{cl}{dr}" for dr in exp_pers_rows)
        formula_cell(ws, r, col, f"={refs}",
                     num_format=FMT_ILS, bg=C_EXPENSE_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"=SUM({cl_f}{r}:{cl_l}{r})",
                 num_format=FMT_ILS, bg=C_EXPENSE_ROW, bold=True)
    r += 1

    section_header(ws, r, COL_LABEL, "תזרים אישי", 14)
    r += 1

    NET_PERS_ROW = r
    label_cell(ws, r, COL_LABEL, "תזרים נטו אישי", bold=True, bg=C_PROFIT_ROW)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        formula_cell(ws, r, col,
                     f"={cl}{TOT_INC_ROW}-{cl}{TOT_EXP_ROW}",
                     num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    formula_cell(ws, r, COL_YTD,
                 f"=SUM({cl_f}{r}:{cl_l}{r})",
                 num_format=FMT_ILS, bg=C_PROFIT_ROW, bold=True)
    r += 1

    TARGET_ROW = r
    label_cell(ws, r, COL_LABEL, "יעד משיכה (₪/חודש)", bg=C_NEUTRAL)
    for mi in range(12):
        col = MONTH_START + mi
        c = ws.cell(r, col, "=הגדרות!B12")
        c.font = font(color=C_LINK_FG)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_NEUTRAL)
    ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
    ytd.font = font(color=C_LINK_FG, bold=True)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_NEUTRAL)
    r += 1

    DIFF_ROW = r
    label_cell(ws, r, COL_LABEL, "פער מהיעד (+ = עודף, - = חסר)", bg=C_NEUTRAL)
    for mi in range(12):
        col = MONTH_START + mi
        cl = get_column_letter(col)
        c = ws.cell(r, col, f"={cl}{DRAW_ROW}-{cl}{TARGET_ROW}")
        c.font = font(color=C_FORMULA_FG, bold=True)
        c.number_format = FMT_ILS
        c.alignment = align()
        c.border = border_thin()
        c.fill = fill(C_NEUTRAL)
    ytd = ws.cell(r, COL_YTD, f"=SUM({cl_f}{r}:{cl_l}{r})")
    ytd.font = font(bold=True)
    ytd.number_format = FMT_ILS
    ytd.alignment = align()
    ytd.border = border_thin()
    ytd.fill = fill(C_NEUTRAL)

    ws.freeze_panes = "B3"
    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 9 – דאשבורד (Dashboard)
# ═══════════════════════════════════════════════════════════════════════════════
def build_dashboard(wb, pl_ws, cf_ws, exp_ws):
    ws = wb.create_sheet("דאשבורד")
    freeze_and_rtl(ws)
    ws.sheet_properties.tabColor = "FFC000"

    TREV  = pl_ws._kd_total_rev_row
    TEXP  = pl_ws._kd_total_exp_row
    OP    = pl_ws._kd_op_row
    CLOSE = cf_ws._kd_close_row
    MS    = cf_ws._kd_month_start

    set_col_width(ws, 1, 30)
    set_col_width(ws, 2, 16)
    set_col_width(ws, 3, 22)
    set_col_width(ws, 4, 22)

    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value = "K Defense — דאשבורד מנהלים"
    c.font = font(bold=True, size=16, color=C_HEADER_FG)
    c.fill = fill(C_HEADER_BG)
    c.alignment = align(h='center')
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:D2")
    c = ws["A2"]
    c.value = "עדכן את גיליון ההכנסות והוצאות — הדאשבורד יתעדכן אוטומטית"
    c.font = font(italic=True, size=10, color="666666")
    c.alignment = align(h='center')

    def kpi_block(start_row, start_col, title, formula, fmt, bg=C_INCOME_ROW, note=""):
        ws.merge_cells(start_row=start_row, start_column=start_col,
                       end_row=start_row, end_column=start_col+1)
        c = ws.cell(start_row, start_col, title)
        c.font = font(bold=True, size=10, color=C_HEADER_FG)
        c.fill = fill(C_SUBHDR_BG)
        c.alignment = align(h='center')
        c.border = border_thin()

        ws.merge_cells(start_row=start_row+1, start_column=start_col,
                       end_row=start_row+1, end_column=start_col+1)
        c2 = ws.cell(start_row+1, start_col, formula)
        c2.font = Font(bold=True, size=18, color="1F3864", name="Arial")
        c2.number_format = fmt
        c2.alignment = align(h='center')
        c2.border = border_thin()
        c2.fill = fill(bg)
        ws.row_dimensions[start_row+1].height = 30

        if note:
            ws.merge_cells(start_row=start_row+2, start_column=start_col,
                           end_row=start_row+2, end_column=start_col+1)
            c3 = ws.cell(start_row+2, start_col, note)
            c3.font = font(size=9, italic=True, color="666666")
            c3.alignment = align(h='center')
            c3.border = border_thin()

    # Month selector
    r = 4
    ws.cell(r, 1, "בחר חודש לצפייה:").font = font(bold=True, size=11)
    ws.cell(r, 1).alignment = align(h='right')
    c = ws.cell(r, 2, 1)
    c.font = font(color=C_INPUT_FG, size=14, bold=True)
    c.number_format = FMT_INT
    c.alignment = align(h='center')
    c.border = border_thin()
    c.fill = fill(C_INCOME_ROW)
    ws.cell(r, 3, "(1=ינואר עד 12=דצמבר)").font = font(size=9, color="666666", italic=True)
    MONTH_SEL_COL = get_column_letter(2)

    r = 6
    rev_formula = (f"=INDEX(רווח והפסד!{get_column_letter(MS)}{TREV}:"
                   f"{get_column_letter(MS+11)}{TREV},1,{MONTH_SEL_COL}{4})")
    kpi_block(r, 1, "הכנסות (חודש נבחר)", rev_formula, FMT_ILS, bg=C_INCOME_ROW)

    exp_formula = (f"=INDEX(רווח והפסד!{get_column_letter(MS)}{TEXP}:"
                   f"{get_column_letter(MS+11)}{TEXP},1,{MONTH_SEL_COL}{4})")
    kpi_block(r, 3, "הוצאות (חודש נבחר)", exp_formula, FMT_ILS, bg=C_EXPENSE_ROW)

    r = 10
    op_formula = (f"=INDEX(רווח והפסד!{get_column_letter(MS)}{OP}:"
                  f"{get_column_letter(MS+11)}{OP},1,{MONTH_SEL_COL}{4})")
    kpi_block(r, 1, "רווח תפעולי (חודש נבחר)", op_formula, FMT_ILS, bg=C_PROFIT_ROW)

    cash_formula = (f"=INDEX(תזרים מזומנים!{get_column_letter(MS)}{CLOSE}:"
                    f"{get_column_letter(MS+11)}{CLOSE},1,{MONTH_SEL_COL}{4})")
    kpi_block(r, 3, "יתרת מזומן (סוף חודש)", cash_formula, FMT_ILS, bg=C_PROFIT_ROW)

    r = 14
    ytd_rev_simple = f"=רווח והפסד!{get_column_letter(MS+12)}{TREV}"
    kpi_block(r, 1, "הכנסות YTD (שנה שלמה)", ytd_rev_simple, FMT_ILS,
              bg=C_INCOME_ROW, note="סה\"כ שנתי")

    ytd_op = f"=רווח והפסד!{get_column_letter(MS+12)}{OP}"
    kpi_block(r, 3, "רווח תפעולי YTD", ytd_op, FMT_ILS,
              bg=C_PROFIT_ROW, note="סה\"כ שנתי")

    r = 18
    draw_formula = "=הגדרות!B12"
    kpi_block(r, 1, "משיכת בעלים (יעד)", draw_formula, FMT_ILS,
              bg=C_INCOME_ROW, note="יעד קבוע")

    margin_formula = (f"=IF(רווח והפסד!{get_column_letter(MS+12)}{TREV}=0,0,"
                      f"רווח והפסד!{get_column_letter(MS+12)}{OP}/"
                      f"רווח והפסד!{get_column_letter(MS+12)}{TREV})")
    kpi_block(r, 3, "מרווח רווח (שנתי)", margin_formula, FMT_PCT,
              bg=C_PROFIT_ROW)

    # ── Profit First panel ────────────────────────────────────────────────────
    r = 22
    ws.merge_cells(f"A{r}:D{r}")
    section_header(ws, r, 1, "Profit First — יעדי הקצאה שנתית", 4)
    r += 1

    ANNUAL_INC_REF = f"רווח והפסד!{get_column_letter(MS+12)}{TREV}"

    pf_items = [
        ("רווח (Profit)",          "הגדרות!B26", C_PROFIT_ROW),
        ("שכר בעלים (Owner Comp)", "הגדרות!B27", C_INCOME_ROW),
        ("מס (Tax Reserve)",       "הגדרות!B28", C_EXPENSE_ROW),
        ("הוצאות תפעול (OpEx)",    "הגדרות!B29", C_NEUTRAL),
    ]

    # Sub-headers for PF table
    label_cell(ws, r, 1, "דלי", bold=True, bg=C_SUBHDR_BG, color=C_HEADER_FG)
    ws.cell(r, 1).fill = fill(C_SUBHDR_BG)
    ws.cell(r, 1).font = font(bold=True, color=C_HEADER_FG)
    c = ws.cell(r, 2, "% יעד")
    c.font = font(bold=True, color=C_HEADER_FG)
    c.fill = fill(C_SUBHDR_BG)
    c.alignment = align(h='center')
    c.border = border_thin()
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    c = ws.cell(r, 3, "סכום שנתי (₪)")
    c.font = font(bold=True, color=C_HEADER_FG)
    c.fill = fill(C_SUBHDR_BG)
    c.alignment = align(h='center')
    c.border = border_thin()
    r += 1

    for pf_label, pct_ref, bg in pf_items:
        label_cell(ws, r, 1, pf_label, bold=True, bg=bg)
        c = ws.cell(r, 2, f"={pct_ref}")
        c.font = font(bold=True, color=C_LINK_FG)
        c.number_format = FMT_PCT
        c.alignment = align(h='center')
        c.border = border_thin()
        c.fill = fill(bg)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        c = ws.cell(r, 3, f"={ANNUAL_INC_REF}*{pct_ref}")
        c.font = font(bold=True, size=13)
        c.number_format = FMT_ILS
        c.alignment = align(h='center')
        c.border = border_thin()
        c.fill = fill(bg)
        ws.row_dimensions[r].height = 22
        r += 1

    # Total check
    label_cell(ws, r, 1, "סה\"כ", bold=True, bg=C_TOTAL_BG)
    c = ws.cell(r, 2, "=הגדרות!B26+הגדרות!B27+הגדרות!B28+הגדרות!B29")
    c.font = font(bold=True, color="CC0000")
    c.number_format = FMT_PCT
    c.alignment = align(h='center')
    c.border = border_thin()
    c.fill = fill(C_TOTAL_BG)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    c = ws.cell(r, 3, f"={ANNUAL_INC_REF}")
    c.font = font(bold=True, size=13)
    c.number_format = FMT_ILS
    c.alignment = align(h='center')
    c.border = border_thin()
    c.fill = fill(C_TOTAL_BG)
    r += 2

    ws.merge_cells(f"A{r}:D{r}")
    c = ws.cell(r, 1, "צבעים: כחול = קלט | שחור = נוסחה | ירוק = קישור מגיליון אחר  |  "
                       "שורות: כחול = הכנסה | אדום = הוצאה | ירוק = רווח")
    c.font = font(size=9, italic=True, color="444444")
    c.alignment = align(h='center')

    return ws


# ═══════════════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════════════
def main():
    wb = Workbook()
    wb.remove(wb.active)

    settings_ws = build_settings(wb)
    rev_ws      = build_revenue(wb)
    exp_ws      = build_biz_expenses(wb)
    pl_ws       = build_pl(wb, rev_ws, exp_ws)
    cf_ws       = build_cashflow(wb, pl_ws)
    pf_ws       = build_profit_first(wb, exp_ws)
    bs_ws       = build_balance_sheet(wb, cf_ws)
    pers_ws     = build_personal(wb)
    dash_ws     = build_dashboard(wb, pl_ws, cf_ws, exp_ws)

    # Move Dashboard to first position
    wb.move_sheet("דאשבורד", offset=-8)

    output_path = r"C:\Users\97250\Desktop\עסק K defense\K_Defense_Financial_Model.xlsx"
    wb.save(output_path)
    print("Saved: " + output_path)
    return output_path


if __name__ == "__main__":
    main()
