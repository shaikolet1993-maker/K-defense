#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build K Defense 2026 comprehensive Excel P&L file."""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "פירוט הכנסות והוצאות"
ws.sheet_view.rightToLeft = True

# ── Color palette ──────────────────────────────────────────────────────────────
BIZ_HEADER_BG   = "1A1A2E"   # navy – main business header
BIZ_HEADER_FG   = "FFFFFF"
PERS_HEADER_BG  = "16213E"   # dark blue – personal header
PERS_HEADER_FG  = "FFFFFF"
SUB1_BG         = "0F3460"   # medium blue – subsection (הכנסות/הוצאות)
SUB1_FG         = "FFFFFF"
SUB2_BG         = "E8F4FD"   # light blue – sub-subsection (שיווק, שכירות…)
SUB2_FG         = "0F3460"
TOTAL_BG        = "D6EAF8"   # light blue – totals
TOTAL_FG        = "154360"
GROSSPFT_BG     = "D5F5E3"   # light green – gross/operating profit
GROSSPFT_FG     = "1D8348"
SUMMARY_BG      = "FDF2E9"   # light orange – summary
SUMMARY_FG      = "784212"
DATA_BG_ODD     = "FFFFFF"
DATA_BG_EVEN    = "F8F9FA"
MONTHS_BG       = "2C3E50"
MONTHS_FG       = "FFFFFF"

# ── Helpers ────────────────────────────────────────────────────────────────────
thin  = Side(style="thin",   color="CCCCCC")
thick = Side(style="medium", color="999999")

def border(top=None, bottom=None, left=None, right=None):
    return Border(top=top, bottom=bottom, left=left, right=right)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, color="000000", size=10):
    return Font(bold=bold, color=color, size=size, name="Arial")

def align(horizontal="right", vertical="center", wrap=True):
    return Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap,
                     readingOrder=2)   # RTL

def num_fmt(ws_cell, fmt="number"):
    if fmt == "number":
        ws_cell.number_format = '#,##0;(#,##0);"-"'
    elif fmt == "pct":
        ws_cell.number_format = '0.0%'

COL_A, COL_B = 1, 2   # category, detail
MONTH_START   = 3      # C = Jan
MONTH_END     = 14     # N = Dec
COL_TOTAL     = 15     # O = Full year

MONTHS_HE = ["ינואר","פברואר","מרץ","אפריל","מאי","יוני",
             "יולי","אוגוסט","ספטמבר","אוקטובר","נובמבר","דצמבר"]

# set column widths
ws.column_dimensions["A"].width = 30
ws.column_dimensions["B"].width = 18
for c in range(3, 16):
    ws.column_dimensions[get_column_letter(c)].width = 11

def _cell(r, c, value="", bg=None, fg="000000", bold=False, size=10,
          h_align="right", fmt=None, border_b=None, border_t=None):
    cell = ws.cell(row=r, column=c, value=value)
    if bg:
        cell.fill = fill(bg)
    cell.font  = font(bold=bold, color=fg, size=size)
    cell.alignment = align(horizontal=h_align)
    if fmt:
        num_fmt(cell, fmt)
    if border_b:
        cell.border = border(bottom=border_b)
    if border_t:
        cell.border = border(top=border_t)
    return cell

# ── Row builders ───────────────────────────────────────────────────────────────
def section_row(r, label, bg=BIZ_HEADER_BG, fg=BIZ_HEADER_FG, size=12):
    """Full-width dark header spanning A:O."""
    ws.row_dimensions[r].height = 20
    for c in range(1, 16):
        _cell(r, c, bg=bg, fg=fg, bold=True, size=size)
    ws.cell(row=r, column=1).value = label
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=15)
    ws.cell(row=r, column=1).alignment = Alignment(
        horizontal="right", vertical="center", readingOrder=2)

def sub1_row(r, label, bg=SUB1_BG, fg=SUB1_FG):
    """Subsection header (e.g. הכנסות עסקיות)."""
    ws.row_dimensions[r].height = 18
    for c in range(1, 16):
        _cell(r, c, bg=bg, fg=fg, bold=True)
    ws.cell(row=r, column=1).value = label
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.cell(row=r, column=1).alignment = Alignment(
        horizontal="right", vertical="center", readingOrder=2)

def sub2_row(r, label):
    """Sub-subsection header (e.g. שיווק ומכירות)."""
    ws.row_dimensions[r].height = 16
    for c in range(1, 16):
        _cell(r, c, bg=SUB2_BG, fg=SUB2_FG, bold=True)
    ws.cell(row=r, column=1).value = "   " + label
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.cell(row=r, column=1).alignment = Alignment(
        horizontal="right", vertical="center", readingOrder=2)

def data_row(r, category, detail="", values=None, indent=6):
    """Normal data row. values = list of 12 numbers (Jan-Dec)."""
    ws.row_dimensions[r].height = 15
    bg = DATA_BG_ODD if r % 2 == 1 else DATA_BG_EVEN
    _cell(r, COL_A, "   " * (indent // 3) + category, bg=bg)
    _cell(r, COL_B, detail, bg=bg, fg="555555")
    for i, col in enumerate(range(MONTH_START, MONTH_END + 1)):
        val = values[i] if (values and i < len(values) and values[i]) else None
        c = _cell(r, col, val, bg=bg, h_align="center")
        num_fmt(c, "number")
    # annual total formula
    tc = ws.cell(row=r, column=COL_TOTAL)
    tc.value = f"=SUM({get_column_letter(MONTH_START)}{r}:{get_column_letter(MONTH_END)}{r})"
    tc.fill  = fill(bg)
    tc.font  = font(bold=True)
    tc.alignment = align(horizontal="center")
    num_fmt(tc, "number")

def total_row(r, label, sum_range_rows, bg=TOTAL_BG, fg=TOTAL_FG, bold=True,
              detail=""):
    """Subtotal row summing specified rows."""
    ws.row_dimensions[r].height = 16
    _cell(r, COL_A, label, bg=bg, fg=fg, bold=bold)
    _cell(r, COL_B, detail, bg=bg, fg=fg)
    for col in range(MONTH_START, MONTH_END + 1):
        col_l = get_column_letter(col)
        parts = [f"{col_l}{rr}" for rr in sum_range_rows]
        formula = "=" + "+".join(parts)
        c = ws.cell(row=r, column=col, value=formula)
        c.fill = fill(bg)
        c.font = font(bold=bold, color=fg)
        c.alignment = align(horizontal="center")
        num_fmt(c, "number")
    tc = ws.cell(row=r, column=COL_TOTAL)
    tc.value = f"=SUM({get_column_letter(MONTH_START)}{r}:{get_column_letter(MONTH_END)}{r})"
    tc.fill  = fill(bg)
    tc.font  = font(bold=True, color=fg)
    tc.alignment = align(horizontal="center")
    num_fmt(tc, "number")

def formula_row(r, label, formula_template, bg=GROSSPFT_BG, fg=GROSSPFT_FG,
                fmt="number", detail=""):
    """Row with a per-column formula. formula_template uses {col} and {r}."""
    ws.row_dimensions[r].height = 16
    _cell(r, COL_A, label, bg=bg, fg=fg, bold=True)
    _cell(r, COL_B, detail, bg=bg, fg=fg)
    for col in range(MONTH_START, MONTH_END + 1):
        col_l = get_column_letter(col)
        formula = formula_template.format(col=col_l, r=r)
        c = ws.cell(row=r, column=col, value=formula)
        c.fill = fill(bg)
        c.font = font(bold=True, color=fg)
        c.alignment = align(horizontal="center")
        num_fmt(c, fmt)
    tc = ws.cell(row=r, column=COL_TOTAL)
    formula_total = formula_template.format(col="O", r=r)
    # For annual totals on derived rows use SUM
    tc.value = f"=SUM({get_column_letter(MONTH_START)}{r}:{get_column_letter(MONTH_END)}{r})"
    tc.fill  = fill(bg)
    tc.font  = font(bold=True, color=fg)
    tc.alignment = align(horizontal="center")
    num_fmt(tc, fmt)

def blank_row(r, height=8):
    ws.row_dimensions[r].height = height

# ── Header row (row 1 = title, row 2 = columns) ────────────────────────────────
ws.row_dimensions[1].height = 28
for c in range(1, 16):
    _cell(1, c, bg=BIZ_HEADER_BG)
ws.cell(row=1, column=1).value  = "K Defense — פירוט הכנסות והוצאות 2026"
ws.cell(row=1, column=1).font   = font(bold=True, color="FFFFFF", size=14)
ws.cell(row=1, column=1).alignment = Alignment(horizontal="right", vertical="center", readingOrder=2)
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)

ws.row_dimensions[2].height = 22
for c in range(1, 16):
    ws.cell(row=2, column=c).fill = fill(MONTHS_BG)
    ws.cell(row=2, column=c).font = font(bold=True, color=MONTHS_FG)
    ws.cell(row=2, column=c).alignment = align(horizontal="center")
ws.cell(row=2, column=1).value = "קטגוריה"
ws.cell(row=2, column=2).value = "ספק / פרט"
for i, m in enumerate(MONTHS_HE):
    ws.cell(row=2, column=3 + i).value = m
ws.cell(row=2, column=15).value = "שנה מלאה"

# ══════════════════════════════════════════════════════════════════════════════
# BUSINESS SECTION
# ══════════════════════════════════════════════════════════════════════════════
# Jan=0 Feb=1 Mar=2 Apr=3 May=4  (indices into 12-element list)
def v12(*args):
    """Build a 12-element list from positional (Jan..Dec) values."""
    lst = [None] * 12
    for i, val in enumerate(args):
        if i < 12:
            lst[i] = val if val else None
    return lst

r = 3
section_row(r, "⬛  עסק K Defense")

# ── Business Income ────────────────────────────────────────────────────────────
r += 1; sub1_row(r, "הכנסות עסקיות")

INC_START = r + 1

r += 1; ROW_MANUYIM = r
data_row(r, "מנויים בית ספר", values=v12(0, 0, 0, 0, 1875))

r += 1; ROW_SADNAOT = r
data_row(r, "סדנאות מיוחדות", values=v12(2665, 413, 13475, 10574, 6313))

r += 1; ROW_MILUIM = r
data_row(r, "מילואים", values=v12(9803, 13320, 8701, 498, 8915))

r += 1; ROW_INC_OTHER = r
data_row(r, "הכנסות אחרות")

INC_END = r

r += 1; ROW_TOTAL_INC = r
total_row(r, 'סה"כ הכנסות', list(range(INC_START, INC_END + 1)),
          bg="1A5276", fg="FFFFFF")

r += 1; ROW_NET_VAT = r
formula_row(r, "נטו לאחר מע\"מ 18%",
            "={col}" + str(ROW_TOTAL_INC) + "/1.18",
            bg="D6EAF8", fg="154360")

# ── COGS ───────────────────────────────────────────────────────────────────────
r += 1; blank_row(r)
r += 1; sub1_row(r, "עלות המכר  (COGS)")

COGS_START = r + 1

r += 1; ROW_COGS_MAN = r
data_row(r, "עלות ישירה — מנויים", values=v12(904, 887, 887, 887, 887))

r += 1; ROW_COGS_SAD = r
data_row(r, "עלות ישירה — סדנאות", values=v12(0, 0, 840, 662, 0))

COGS_END = r

r += 1; ROW_TOTAL_COGS = r
total_row(r, 'סה"כ עלות המכר', list(range(COGS_START, COGS_END + 1)),
          bg="1A5276", fg="FFFFFF")

# Gross profit
r += 1; blank_row(r)
r += 1; ROW_GROSS = r
formula_row(r, "רווח גולמי  |  Gross Profit",
            "={col}" + str(ROW_TOTAL_INC) + "-{col}" + str(ROW_TOTAL_COGS),
            bg=GROSSPFT_BG, fg=GROSSPFT_FG)

r += 1; ROW_GROSS_PCT = r
formula_row(r, "מרג'ין גולמי %",
            "=IFERROR({col}" + str(ROW_GROSS) + "/{col}" + str(ROW_TOTAL_INC) + ",\"-\")",
            bg=GROSSPFT_BG, fg=GROSSPFT_FG, fmt="pct")

# ── OpEx section ───────────────────────────────────────────────────────────────
r += 1; blank_row(r)
r += 1; sub1_row(r, "הוצאות תפעוליות  (OpEx)")

OPEX_ROWS = []   # collect all expense detail rows for total

# שיווק ומכירות
r += 1; sub2_row(r, "שיווק ומכירות")
r += 1; ROW_META = r;   OPEX_ROWS.append(r)
data_row(r, "Meta (פייסבוק/אינסטגרם)", values=v12(0, 0, 1870, 2698, 1444))
r += 1; ROW_GADS = r;   OPEX_ROWS.append(r)
data_row(r, "Google Ads")
r += 1; OPEX_ROWS.append(r)
data_row(r, "מעצב גרפי")
r += 1; OPEX_ROWS.append(r)
data_row(r, "שיווק אחר", values=v12(0, 0, 4130, 4130, 4130))

# שכירות ואנרגיה
r += 1; sub2_row(r, "שכירות ואנרגיה")
r += 1; OPEX_ROWS.append(r)
data_row(r, "שכירות", values=v12(0, 0, 2500, 5000, 1250))
r += 1; OPEX_ROWS.append(r)
data_row(r, "חשמל")
r += 1; OPEX_ROWS.append(r)
data_row(r, "ועד בניין", values=v12(0, 0, 0, 218, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "ביטוחים", values=v12(0, 0, 256, 257, 0))

# ציוד ואחזקה
r += 1; sub2_row(r, "ציוד ואחזקה")
r += 1; OPEX_ROWS.append(r)
data_row(r, "ציוד ספורטיבי", values=v12(154, 0, 0, 0, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "תחזוקה ותיקונים")
r += 1; OPEX_ROWS.append(r)
data_row(r, "ריהוט וציוד משרדי")

# שכר עובדים
r += 1; sub2_row(r, "שכר עובדים")
r += 1; OPEX_ROWS.append(r)
data_row(r, "עובד 1", values=v12(0, 0, 2655, 3717, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "עובד 2")
r += 1; OPEX_ROWS.append(r)
data_row(r, "עובד 3")
r += 1; OPEX_ROWS.append(r)
data_row(r, "עובד 4")
r += 1; OPEX_ROWS.append(r)
data_row(r, "שון חורובצקי", values=v12(0, 0, 0, 82, 82))

# מנהלה וכלליות
r += 1; sub2_row(r, "מנהלה וכלליות")
r += 1; OPEX_ROWS.append(r)
data_row(r, "רו\"ח / חשב", values=v12(861, 861, 1333, 472, 472))
r += 1; OPEX_ROWS.append(r)
data_row(r, "ביטוח מקצועי (איילון)")
r += 1; OPEX_ROWS.append(r)
data_row(r, "יועץ מס / ייעוץ משפטי")
r += 1; OPEX_ROWS.append(r)
data_row(r, "אפליקציות וטכנולוגיה", detail="sumit, monday, arbox, CRM, AI, canva…",
         values=v12(256, 63, 98, 191, 60))
r += 1; OPEX_ROWS.append(r)
data_row(r, "טלפון", values=v12(47, 45, 55, 55, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "ציוד מחשוב/טלפונים")
r += 1; OPEX_ROWS.append(r)
data_row(r, "ציוד משרדי", values=v12(1944, 0, 0, 0, 0))

# הדרכות ופיתוח
r += 1; sub2_row(r, "הדרכות ופיתוח")
r += 1; OPEX_ROWS.append(r)
data_row(r, "קבלני משנה (ספרטן)", values=v12(9101, 0, 0, 0, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "הדרכות (הוואנה ואחר)", values=v12(130, 0, 250, 0, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "קורסים והדרכות")
r += 1; OPEX_ROWS.append(r)
data_row(r, "השתלמויות")
r += 1; OPEX_ROWS.append(r)
data_row(r, "ספרות מקצועית")

# רכב ותחבורה עסקי
r += 1; sub2_row(r, "רכב ותחבורה עסקי")
r += 1; OPEX_ROWS.append(r)
data_row(r, "רכב — דלק", values=v12(409, 359, 1152, 648, 461))
r += 1; OPEX_ROWS.append(r)
data_row(r, "רכב — טיפולים/מוסך", values=v12(1361, 0, 532, 0, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "רכב — רישוי/הכשרות", values=v12(158, 158, 1665, 158, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "רכב — כבישי אגרה/חניות", values=v12(60, 786, 107, 126, 1))
r += 1; OPEX_ROWS.append(r)
data_row(r, "נסיעות עסקיות", values=v12(4932, 1618, 0, 0, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "ביטוח נסיעות")

# שכר הנהלה
r += 1; sub2_row(r, "שכר הנהלה")
r += 1; OPEX_ROWS.append(r)
data_row(r, "קופת גמל/קרן פנסיה")
r += 1; OPEX_ROWS.append(r)
data_row(r, "קרן השתלמות")
r += 1; OPEX_ROWS.append(r)
data_row(r, "שכר חודשי")

# רשויות
r += 1; sub2_row(r, "רשויות")
r += 1; OPEX_ROWS.append(r)
data_row(r, "מע\"מ")
r += 1; OPEX_ROWS.append(r)
data_row(r, "ביטוח לאומי")
r += 1; OPEX_ROWS.append(r)
data_row(r, "מס הכנסה")

# שונות עסקי
r += 1; sub2_row(r, "שונות עסקי")
r += 1; OPEX_ROWS.append(r)
data_row(r, "ביגוד עבודה", values=v12(741, 0, 0, 0, 0))
r += 1; OPEX_ROWS.append(r)
data_row(r, "ארוחות וכיבודים")
r += 1; OPEX_ROWS.append(r)
data_row(r, "הוצאות מזומן")

# הוצאות מימון עסקי
r += 1; sub2_row(r, "הוצאות מימון עסקי")
r += 1; OPEX_ROWS.append(r)
data_row(r, "הלוואת רכב (החזר) / ריבית", values=v12(1081, 1068, 1021, 1068, 945))
r += 1; OPEX_ROWS.append(r)
data_row(r, "הלוואה — קורסי שיווק", values=v12(0, 0, 0, 0, 3613))
r += 1; OPEX_ROWS.append(r)
data_row(r, "עמלות וחיובים")

# ── OpEx total + Operating profit ─────────────────────────────────────────────
r += 1; blank_row(r)
r += 1; ROW_TOTAL_OPEX = r
total_row(r, 'סה"כ הוצאות תפעוליות', OPEX_ROWS,
          bg="1A5276", fg="FFFFFF")

r += 1; blank_row(r)
r += 1; ROW_OPERATING = r
formula_row(r, "רווח תפעולי  |  Operating Income",
            "={col}" + str(ROW_GROSS) + "-{col}" + str(ROW_TOTAL_OPEX),
            bg=GROSSPFT_BG, fg=GROSSPFT_FG)

r += 1; ROW_OP_PCT = r
formula_row(r, "מרג'ין תפעולי %",
            "=IFERROR({col}" + str(ROW_OPERATING) + "/{col}" + str(ROW_TOTAL_INC) + ",\"-\")",
            bg=GROSSPFT_BG, fg=GROSSPFT_FG, fmt="pct")

# ══════════════════════════════════════════════════════════════════════════════
# PERSONAL SECTION
# ══════════════════════════════════════════════════════════════════════════════
r += 1; blank_row(r)
r += 1; blank_row(r)
r += 1; section_row(r, "👤  אישי", bg=PERS_HEADER_BG)

# Personal income
r += 1; sub1_row(r, "הכנסות אישיות")
PERS_INC_START = r + 1

r += 1; data_row(r, "הכנסה מהעסק")
r += 1; data_row(r, "מילואים / משכורת")
r += 1; data_row(r, "השקעות / שכ\"ד")
r += 1; data_row(r, "ביטוח לאומי")
r += 1; data_row(r, "קיצבאות/העברות")
r += 1; data_row(r, "אחר")

PERS_INC_END = r

r += 1; ROW_TOTAL_PERS_INC = r
total_row(r, 'סה"כ הכנסות אישיות', list(range(PERS_INC_START, PERS_INC_END + 1)),
          bg="1A5276", fg="FFFFFF")

# Personal expenses
r += 1; blank_row(r)
r += 1; sub1_row(r, "הוצאות אישיות")

PERS_EXP_ROWS = []

# דיור ומגורים
r += 1; sub2_row(r, "דיור ומגורים")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "שכ\"ד", values=v12(4300, 0, 0, 0, 0))
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "ארנונה")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "מים/ביוב")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "חשמל")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "גז")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "אינטרנט/טלוויזיה/כבלים", values=v12(119, 119, 119, 119, 119))
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "טלפונים")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "ביטוח דירה/תכולה")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "אחזקה ותיקונים")

# משק בית
r += 1; sub2_row(r, "משק בית")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "מזון ומצרכים", values=v12(0, 161, 775, 527, 191))
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "ביגוד/הנעלה")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "כלי בית/ריהוט")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "ספורט")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "שירותים")

# חינוך וילדים
r += 1; sub2_row(r, "חינוך וילדים")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "גנים")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "בית הספר")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "חוגים")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "וועדים")

# בריאות
r += 1; sub2_row(r, "בריאות")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "קופת חולים", values=v12(41, 40, 40, 41, 0))
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "ביטוחי בריאות (הראל תאונות אישיות+סיעודי)",
         values=v12(384, 384, 383, 370, 266))
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "שירותי רפואה (טר\"מ + סופר פארם)")

# רכב ותחבורה אישי
r += 1; sub2_row(r, "רכב ותחבורה אישי")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "רישוי/ביטוח")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "דלק")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "טיפולים ותחזוקה")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "כבישי אגרה/חניות")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "תחבורה ציבורית")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "נסיעות לחו\"ל")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "ביטוח נסיעות")

# בילוי ופנאי
r += 1; sub2_row(r, "בילוי ופנאי")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "מסעדות", values=v12(1403, 1777, 380, 36, 0))
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "בילויים/אירועים", values=v12(859, 862, 0, 0, 174))
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "חופשות")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "פארמה", values=v12(514, 0, 0, 0, 72))

# מותרות
r += 1; sub2_row(r, "מותרות")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "אירועים")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "וולט/אוכל בחוץ")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "פנאי")

# שונות
r += 1; sub2_row(r, "שונות")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "מתנות")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "תרומות")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "מזומן")

# החזרי הלוואות
r += 1; sub2_row(r, "החזרי הלוואות")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "משכנתא")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "הלוואה להשקעה בדובאי (קרן + ריבית)",
         values=v12(1895, 1872, 1784, 1872, 0))
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "קרן הוכשטיין", values=v12(2000, 2000, 2000, 2000, 2000))
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "הלוואת בלון — מינוף קופות")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "הלוואה על רכבים")
r += 1; PERS_EXP_ROWS.append(r)
data_row(r, "עמלות וחיובים")

# Personal totals
r += 1; blank_row(r)
r += 1; ROW_TOTAL_PERS_EXP = r
total_row(r, 'סה"כ הוצאות אישיות', PERS_EXP_ROWS,
          bg="1A5276", fg="FFFFFF")

r += 1; ROW_PERS_BALANCE = r
formula_row(r, "יתרה אישית  (הכנסות פחות הוצאות)",
            "={col}" + str(ROW_TOTAL_PERS_INC) + "-{col}" + str(ROW_TOTAL_PERS_EXP),
            bg=GROSSPFT_BG, fg=GROSSPFT_FG)

# ══════════════════════════════════════════════════════════════════════════════
# SUMMARY
# ══════════════════════════════════════════════════════════════════════════════
r += 1; blank_row(r)
r += 1; blank_row(r)
r += 1; section_row(r, "סיכום כולל", bg="784212", fg="FFFFFF")

r += 1
_cell(r, 1, "רווח תפעולי עסקי", bg=SUMMARY_BG, fg=SUMMARY_FG, bold=True)
for col in range(MONTH_START, MONTH_END + 1):
    c = ws.cell(row=r, column=col)
    c.value = f"={get_column_letter(col)}{ROW_OPERATING}"
    c.fill = fill(SUMMARY_BG); c.font = font(bold=True, color=SUMMARY_FG)
    c.alignment = align(horizontal="center"); num_fmt(c, "number")
tc = ws.cell(row=r, column=COL_TOTAL)
tc.value = f"={get_column_letter(COL_TOTAL)}{ROW_OPERATING}"
tc.fill = fill(SUMMARY_BG); tc.font = font(bold=True, color=SUMMARY_FG)
tc.alignment = align(horizontal="center"); num_fmt(tc, "number")

r += 1
_cell(r, 1, "הכנסות אישיות נוספות", bg=SUMMARY_BG, fg=SUMMARY_FG, bold=True)
for col in range(MONTH_START, MONTH_END + 1):
    c = ws.cell(row=r, column=col)
    c.value = f"={get_column_letter(col)}{ROW_TOTAL_PERS_INC}"
    c.fill = fill(SUMMARY_BG); c.font = font(bold=True, color=SUMMARY_FG)
    c.alignment = align(horizontal="center"); num_fmt(c, "number")
tc = ws.cell(row=r, column=COL_TOTAL)
tc.value = f"={get_column_letter(COL_TOTAL)}{ROW_TOTAL_PERS_INC}"
tc.fill = fill(SUMMARY_BG); tc.font = font(bold=True, color=SUMMARY_FG)
tc.alignment = align(horizontal="center"); num_fmt(tc, "number")

r += 1; ROW_SUM_PERS_EXP = r
_cell(r, 1, 'סה"כ הוצאות אישיות', bg=SUMMARY_BG, fg=SUMMARY_FG, bold=True)
for col in range(MONTH_START, MONTH_END + 1):
    c = ws.cell(row=r, column=col)
    c.value = f"={get_column_letter(col)}{ROW_TOTAL_PERS_EXP}"
    c.fill = fill(SUMMARY_BG); c.font = font(bold=True, color=SUMMARY_FG)
    c.alignment = align(horizontal="center"); num_fmt(c, "number")
tc = ws.cell(row=r, column=COL_TOTAL)
tc.value = f"={get_column_letter(COL_TOTAL)}{ROW_TOTAL_PERS_EXP}"
tc.fill = fill(SUMMARY_BG); tc.font = font(bold=True, color=SUMMARY_FG)
tc.alignment = align(horizontal="center"); num_fmt(tc, "number")

r += 1
ROW_CASHFLOW = r
for col in range(1, 16):
    _cell(r, col, bg="784212", fg="FFFFFF", bold=True, size=11)
ws.cell(row=r, column=1).value = "תזרים נטו חודשי"
ws.cell(row=r, column=1).alignment = Alignment(
    horizontal="right", vertical="center", readingOrder=2)
REF_OP   = ROW_OPERATING
REF_PINC = ROW_TOTAL_PERS_INC
REF_PEXP = ROW_TOTAL_PERS_EXP
for col in range(MONTH_START, MONTH_END + 1):
    cl = get_column_letter(col)
    c = ws.cell(row=r, column=col)
    c.value = f"={cl}{REF_OP}+{cl}{REF_PINC}-{cl}{REF_PEXP}"
    c.fill = fill("784212"); c.font = font(bold=True, color="FFFFFF", size=11)
    c.alignment = align(horizontal="center"); num_fmt(c, "number")
tc = ws.cell(row=r, column=COL_TOTAL)
tc.value = (f"=SUM({get_column_letter(MONTH_START)}{r}:"
            f"{get_column_letter(MONTH_END)}{r})")
tc.fill = fill("784212"); tc.font = font(bold=True, color="FFFFFF", size=11)
tc.alignment = align(horizontal="center"); num_fmt(tc, "number")

# ── Freeze panes & print setup ─────────────────────────────────────────────────
ws.freeze_panes = "C3"
ws.print_title_rows = "1:2"
wb.save("/home/user/K-defense/k_defense_2026.xlsx")
print("✓ Saved: /home/user/K-defense/k_defense_2026.xlsx")
