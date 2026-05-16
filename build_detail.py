from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUTPUT = r"C:\Users\97250\Desktop\עסק K defense\תחילת עבודה עם קלוד כללי\פירוט_מלא_עסק_ואישי.xlsx"

H_BG="1F3864"; H_FG="FFFFFF"
S_BG="2E75B6"; S_FG="FFFFFF"
REV_BG="C6EFCE"; REV_FG="276221"
EXP_BG="FFC7CE"; EXP_FG="9C0006"
PRF_BG="A9D18E"; PRF_FG="1E4620"
MRG_BG="FFEB9C"; MRG_FG="9C5700"
FY_BG="EAD1DC"; FY_FG="4A0050"
LBL_BG="D6E4F7"; LBL_FG="1F3864"
NUM_FMT='#,##0;(#,##0);"-"'
PCT_FMT='0.0%;(0.0%);"-"'
MONTHS=["ינואר","פברואר","מרץ","אפריל","מאי","יוני",
        "יולי","אוגוסט","ספטמבר","אוקטובר","נובמבר","דצמבר"]

def mk_font(fg, bold=True, sz=11): return Font(name="Calibri", bold=bold, color=fg, size=sz)
def mk_fill(bg): return PatternFill("solid", start_color=bg, end_color=bg)
def ctr(): return Alignment(horizontal="center", vertical="center", wrap_text=True)
def rt(): return Alignment(horizontal="right", vertical="center")
def lt(): return Alignment(horizontal="left", vertical="center")

wb = Workbook()

# ─── Settings ──────────────────────────────────────────────────────────────
ws_s = wb.active; ws_s.title = "⚙ Settings"
ws_s.sheet_view.rightToLeft = True
ws_s.column_dimensions["A"].width = 20
ws_s.column_dimensions["B"].width = 18

def srow(r, label, val=None, header=False):
    c = ws_s.cell(r, 1, label)
    if header:
        c.fill = mk_fill(H_BG); c.font = mk_font(H_FG); c.alignment = ctr()
        ws_s.merge_cells(f"A{r}:B{r}")
    else:
        c.font = mk_font("000000", bold=True); c.alignment = rt()
        if val is not None:
            d = ws_s.cell(r, 2, val)
            d.font = Font(name="Calibri", size=11, color="0000FF", bold=True)
            d.alignment = ctr()

srow(1, "הגדרות", header=True); ws_s.row_dimensions[1].height = 22
srow(2, "מטבע", "₪")
srow(3, "שנה", 2026)

# ─── Main sheet helpers ────────────────────────────────────────────────────
ws = wb.create_sheet("פירוט הכנסות והוצאות")
ws.sheet_view.rightToLeft = True
ws.freeze_panes = "C3"
ws.column_dimensions["A"].width = 38
ws.column_dimensions["B"].width = 22
for ci in range(3, 15):
    ws.column_dimensions[get_column_letter(ci)].width = 13
ws.column_dimensions["O"].width = 16

DATA_COLS = range(3, 15)   # C–N (12 months)
ALL_COLS  = range(1, 16)   # A–O

def cell(r, c): return ws.cell(row=r, column=c)

def paint_row(r, bg, fg, bold=True, sz=11, num_fmt=None):
    for c in ALL_COLS:
        cl = cell(r, c)
        cl.fill = mk_fill(FY_BG if c == 15 else bg)
        cl.font = mk_font(FY_FG if c == 15 else fg, bold=bold, sz=sz)
        if num_fmt and c >= 3:
            cl.number_format = num_fmt

def section_hdr(r, text, sz=13):
    paint_row(r, H_BG, H_FG, sz=sz)
    ws.merge_cells(f"A{r}:O{r}")
    c = cell(r, 1); c.value = text; c.alignment = ctr()
    ws.row_dimensions[r].height = 24

def rev_hdr(r, text):
    paint_row(r, REV_BG, REV_FG)
    cell(r, 1).value = text; cell(r, 1).alignment = rt()
    ws.row_dimensions[r].height = 20

def exp_hdr(r, text):
    paint_row(r, EXP_BG, EXP_FG)
    cell(r, 1).value = text; cell(r, 1).alignment = rt()
    ws.row_dimensions[r].height = 20

def sub_hdr(r, text):
    paint_row(r, LBL_BG, LBL_FG)
    cell(r, 1).value = "   " + text; cell(r, 1).alignment = rt()
    ws.row_dimensions[r].height = 18

def data_row(r, label, supplier=""):
    cell(r, 1).value = "      " + label
    cell(r, 1).font = mk_font("000000", bold=False); cell(r, 1).alignment = rt()
    cell(r, 1).fill = mk_fill("FFFFFF")
    if supplier:
        cell(r, 2).value = supplier
        cell(r, 2).font = mk_font("0000FF", bold=False); cell(r, 2).alignment = rt()
    cell(r, 2).fill = mk_fill("FAFAFA")
    for c in DATA_COLS:
        cl = cell(r, c); cl.number_format = NUM_FMT
        cl.fill = mk_fill("FFFFFF"); cl.font = mk_font("000000", bold=False)
    # Full Year
    fy = cell(r, 15)
    fy.value = f"=SUM(C{r}:N{r})"
    fy.fill = mk_fill(FY_BG); fy.font = mk_font(FY_FG, bold=False)
    fy.number_format = NUM_FMT

def total_row(r, fr, to, label, bg=PRF_BG, fg=PRF_FG, sz=11):
    cell(r, 1).value = label; cell(r, 1).fill = mk_fill(bg)
    cell(r, 1).font = mk_font(fg, bold=True, sz=sz); cell(r, 1).alignment = rt()
    cell(r, 2).fill = mk_fill(bg)
    for c in DATA_COLS:
        cl = ws.cell(r, c)
        cl.value = f"=SUM({get_column_letter(c)}{fr}:{get_column_letter(c)}{to})"
        cl.fill = mk_fill(bg); cl.font = mk_font(fg, bold=True)
        cl.number_format = NUM_FMT
    fy = cell(r, 15)
    fy.value = f"=SUM(C{r}:N{r})"
    fy.fill = mk_fill(FY_BG); fy.font = mk_font(FY_FG, bold=True)
    fy.number_format = NUM_FMT

def calc_row(r, label, formula_fn, bg=PRF_BG, fg=PRF_FG, sz=11, fmt=NUM_FMT):
    cell(r, 1).value = label; cell(r, 1).fill = mk_fill(bg)
    cell(r, 1).font = mk_font(fg, bold=True, sz=sz); cell(r, 1).alignment = rt()
    cell(r, 2).fill = mk_fill(bg)
    for c in DATA_COLS:
        cl = cell(r, c)
        cl.value = formula_fn(get_column_letter(c))
        cl.fill = mk_fill(bg); cl.font = mk_font(fg, bold=True)
        cl.number_format = fmt
    fy = cell(r, 15)
    fy.value = formula_fn("O")  # Full Year uses same formula referencing O column values
    fy.fill = mk_fill(FY_BG); fy.font = mk_font(FY_FG, bold=True)
    fy.number_format = fmt
    ws.row_dimensions[r].height = 20

def double_border(r):
    top = Border(top=Side(border_style="double"))
    for c in range(1, 16):
        cell(r, c).border = top

R = {}
row = 1

# ── Row 1: Title ─────────────────────────────────────────────────────────
ws.merge_cells(f"A1:O1")
c = cell(1, 1)
c.value = '=CONCATENATE("פירוט הכנסות והוצאות — עסק K Defense ואישי  |  ",\'⚙ Settings\'!B3," ","\'⚙ Settings\'!B2)'
c.fill = mk_fill(H_BG); c.font = mk_font(H_FG, sz=14); c.alignment = ctr()
ws.row_dimensions[1].height = 28
row = 2

# ── Row 2: Month headers ──────────────────────────────────────────────────
cell(2,1).value="קטגוריה"; cell(2,1).fill=mk_fill(S_BG); cell(2,1).font=mk_font(S_FG); cell(2,1).alignment=ctr()
cell(2,2).value="ספק / פרט"; cell(2,2).fill=mk_fill(S_BG); cell(2,2).font=mk_font(S_FG); cell(2,2).alignment=ctr()
for i,m in enumerate(MONTHS):
    c=cell(2,3+i); c.value=m; c.fill=mk_fill(S_BG); c.font=mk_font(S_FG); c.alignment=ctr()
fy=cell(2,15); fy.value="שנה מלאה"; fy.fill=mk_fill(FY_BG); fy.font=mk_font(FY_FG); fy.alignment=ctr()
ws.row_dimensions[2].height = 22
row = 4  # skip row 3 (empty)

# ════════════════════════════════════════
#  PART 1 — עסק K Defense
# ════════════════════════════════════════
section_hdr(row, "⬛   עסק K Defense"); row += 1

# הכנסות עסקיות
rev_hdr(row, "הכנסות עסקיות"); row += 1
income_start = row
for item in ["מנויים בית ספר", "סדנאות מיוחדות", "מילואים", "הכנסות אחרות"]:
    data_row(row, item); row += 1
income_end = row - 1
R["total_income"] = row
total_row(row, income_start, income_end, 'סה"כ הכנסות'); row += 2  # +1 empty

# עלות המכר
exp_hdr(row, "עלות המכר  (COGS)"); row += 1
cogs_start = row
for item in ["עלות ישירה — מנויים", "עלות ישירה — סדנאות"]:
    data_row(row, item); row += 1
cogs_end = row - 1
R["total_cogs"] = row
total_row(row, cogs_start, cogs_end, 'סה"כ עלות המכר'); row += 2

# רווח גולמי
R["gross_profit"] = row
double_border(row)
ti = R["total_income"]; tc = R["total_cogs"]
calc_row(row, "רווח גולמי  |  Gross Profit",
         lambda cl: f"={cl}{ti}-{cl}{tc}", sz=12)
row += 1

R["gross_margin"] = row
calc_row(row, "מרג'ין גולמי %",
         lambda cl: f"=IFERROR({cl}{R['gross_profit']}/{cl}{R['total_income']},0)",
         bg=MRG_BG, fg=MRG_FG, fmt=PCT_FMT)
row += 2

# הוצאות תפעוליות
exp_hdr(row, "הוצאות תפעוליות  (OpEx)"); row += 1
opex_start = row

sub_hdr(row, "שיווק ומכירות"); row += 1
for item in ["Meta (פייסבוק/אינסטגרם)", "Google Ads", "מעצב גרפי", "שיווק אחר"]:
    data_row(row, item); row += 1

sub_hdr(row, "שכירות ואנרגיה"); row += 1
for item in ["שכירות", "חשמל", "ועד בניין", "ביטוחים"]:
    data_row(row, item); row += 1

sub_hdr(row, "ציוד ואחזקה"); row += 1
for item in ["ציוד ספורטיבי", "תחזוקה ותיקונים"]:
    data_row(row, item); row += 1

sub_hdr(row, "שכר עובדים"); row += 1
for item in ["עובד 1", "עובד 2", "עובד 3", "עובד 4"]:
    data_row(row, item); row += 1

sub_hdr(row, "מנהלה וכלליות"); row += 1
for item in ['רו"ח / חשב', "יועץ מס", "אפליקציות וטכנולוגיה", "טלפון", "ציוד משרדי"]:
    data_row(row, item); row += 1

opex_end = row - 1; row += 1

R["total_opex"] = row
total_row(row, opex_start, opex_end, 'סה"כ הוצאות תפעוליות'); row += 2

# רווח תפעולי
R["op_income"] = row
double_border(row)
gp = R["gross_profit"]; to_ = R["total_opex"]
calc_row(row, "רווח תפעולי  |  Operating Income",
         lambda cl: f"={cl}{gp}-{cl}{to_}", sz=12)
row += 1

R["op_margin"] = row
calc_row(row, "מרג'ין תפעולי %",
         lambda cl: f"=IFERROR({cl}{R['op_income']}/{cl}{R['total_income']},0)",
         bg=MRG_BG, fg=MRG_FG, fmt=PCT_FMT)
row += 3

# ════════════════════════════════════════
#  PART 2 — אישי
# ════════════════════════════════════════
section_hdr(row, "🏠   אישי"); row += 1

rev_hdr(row, "הכנסות אישיות"); row += 1
pi_start = row
for item in ['הכנסה מהעסק', 'מילואים / משכורת', 'השקעות / שכ"ד', 'ביטוח לאומי', 'אחר']:
    data_row(row, item); row += 1
pi_end = row - 1
R["total_pers_income"] = row
total_row(row, pi_start, pi_end, 'סה"כ הכנסות אישיות'); row += 2

exp_hdr(row, "הוצאות אישיות"); row += 1
pe_start = row

sub_hdr(row, "דיור ומגורים"); row += 1
for item in ['שכ"ד', 'ארנונה', 'מים / ביוב', 'חשמל', 'גז',
             'אינטרנט / טלוויזיה / כבלים', 'טלפונים', 'ביטוח דירה / תכולה', 'אחזקה ותיקונים']:
    data_row(row, item); row += 1
row += 1

sub_hdr(row, "משק בית"); row += 1
for item in ['מזון ומצרכים', 'ביגוד / הנעלה', 'כלי בית / ריהוט', 'שירותים']:
    data_row(row, item); row += 1
row += 1

sub_hdr(row, "חינוך וילדים"); row += 1
for item in ['גנים', 'בית הספר', 'חוגים', 'וועדים']:
    data_row(row, item); row += 1
row += 1

sub_hdr(row, "בריאות"); row += 1
for item in ['קופת חולים', 'ביטוחי בריאות', 'שירותי רפואה']:
    data_row(row, item); row += 1
row += 1

sub_hdr(row, "רכב ותחבורה"); row += 1
for item in ['רישוי / ביטוח', 'דלק', 'טיפולים ותחזוקה', 'כבישי אגרה / חניות', 'תחבורה ציבורית']:
    data_row(row, item); row += 1
row += 1

sub_hdr(row, "בילוי ופנאי"); row += 1
for item in ['מסעדות', 'בילויים / אירועים', 'חופשות', 'פארמה']:
    data_row(row, item); row += 1
row += 1

sub_hdr(row, "שונות"); row += 1
for item in ['מתנות', 'תרומות', 'מזומן']:
    data_row(row, item); row += 1
row += 1

sub_hdr(row, "החזרי הלוואות"); row += 1
for item in ['משכנתא', 'הלוואה להשקעה בדובאי', 'קרן הוכשטיין',
             'הלוואת בלון — מינוף קופות', 'הלוואה על רכבים', 'עמלות וחיובים']:
    data_row(row, item); row += 1

pe_end = row - 1; row += 1

R["total_pers_exp"] = row
total_row(row, pe_start, pe_end, 'סה"כ הוצאות אישיות'); row += 1

R["pers_balance"] = row
double_border(row)
calc_row(row, "יתרה אישית  (הכנסות פחות הוצאות)",
         lambda cl: f"={cl}{R['total_pers_income']}-{cl}{R['total_pers_exp']}",
         sz=12)
row += 3

# ════════════════════════════════════════
#  PART 3 — סיכום כולל
# ════════════════════════════════════════
section_hdr(row, "📊   סיכום כולל"); row += 1

ref_items = [
    ("רווח תפעולי עסקי",       R["op_income"]),
    ("הכנסות אישיות נוספות",   R["total_pers_income"]),
    ('סה"כ הוצאות אישיות',     R["total_pers_exp"]),
]
for label, ref_r in ref_items:
    cell(row, 1).value = label
    cell(row, 1).fill = mk_fill("F2F2F2"); cell(row, 1).font = mk_font("000000", bold=False)
    cell(row, 1).alignment = rt()
    for c in DATA_COLS:
        cl = cell(row, c)
        cl.value = f"={get_column_letter(c)}{ref_r}"
        cl.fill = mk_fill("F2F2F2"); cl.font = mk_font("000000", bold=False)
        cl.number_format = NUM_FMT
    fy = cell(row, 15)
    fy.value = f"=O{ref_r}"
    fy.fill = mk_fill(FY_BG); fy.font = mk_font(FY_FG, bold=False)
    fy.number_format = NUM_FMT
    row += 1

row += 1
R["net_cashflow"] = row
double_border(row)
oi = R["op_income"]; pe = R["total_pers_exp"]
calc_row(row, "תזרים נטו חודשי",
         lambda cl: f"={cl}{oi}-{cl}{pe}", sz=13)
ws.row_dimensions[row].height = 24
row += 1

# ─── Bridge sheet (סיכום לES) ──────────────────────────────────────────────
ws_b = wb.create_sheet("🔗 סיכום לES")
ws_b.sheet_view.rightToLeft = True
ws_b.column_dimensions["A"].width = 32
ws_b.column_dimensions["B"].width = 16
for ci in range(3, 15):
    ws_b.column_dimensions[get_column_letter(ci)].width = 13
ws_b.column_dimensions["O"].width = 16

# Header row
cell_b = lambda r, c: ws_b.cell(row=r, column=c)
for c in range(1, 16):
    cl = cell_b(1, c)
    cl.fill = mk_fill(H_BG); cl.font = mk_font(H_FG); cl.alignment = ctr()
cell_b(1, 1).value = "גשר לתקציר מנהלים — Executive Summary"
ws_b.merge_cells("A1:O1")
ws_b.row_dimensions[1].height = 22

cell_b(2, 1).value = "פריט"; cell_b(2, 1).fill = mk_fill(S_BG); cell_b(2, 1).font = mk_font(S_FG); cell_b(2, 1).alignment = ctr()
for i, m in enumerate(MONTHS):
    c = cell_b(2, 3+i); c.value = m; c.fill = mk_fill(S_BG); c.font = mk_font(S_FG); c.alignment = ctr()
cell_b(2, 2).value = "Full Year"; cell_b(2, 2).fill = mk_fill(FY_BG); cell_b(2, 2).font = mk_font(FY_FG); cell_b(2, 2).alignment = ctr()

BRIDGE_ROWS = [
    ("סה\"כ הכנסות עסקיות",     R["total_income"],      REV_BG, REV_FG, NUM_FMT),
    ("סה\"כ עלות המכר",         R["total_cogs"],        EXP_BG, EXP_FG, NUM_FMT),
    ("רווח גולמי",              R["gross_profit"],      PRF_BG, PRF_FG, NUM_FMT),
    ("מרג'ין גולמי %",          R["gross_margin"],      MRG_BG, MRG_FG, PCT_FMT),
    ("סה\"כ הוצאות תפעוליות",   R["total_opex"],        EXP_BG, EXP_FG, NUM_FMT),
    ("רווח תפעולי",             R["op_income"],         PRF_BG, PRF_FG, NUM_FMT),
    ("מרג'ין תפעולי %",         R["op_margin"],         MRG_BG, MRG_FG, PCT_FMT),
    ("הכנסות אישיות",           R["total_pers_income"], REV_BG, REV_FG, NUM_FMT),
    ("הוצאות אישיות",           R["total_pers_exp"],    EXP_BG, EXP_FG, NUM_FMT),
    ("יתרה אישית",              R["pers_balance"],      PRF_BG, PRF_FG, NUM_FMT),
    ("תזרים נטו",               R["net_cashflow"],      PRF_BG, PRF_FG, NUM_FMT),
]
SHEET_NAME = "פירוט הכנסות והוצאות"
for br, (label, src_row, bg, fg, fmt) in enumerate(BRIDGE_ROWS, start=3):
    cell_b(br, 1).value = label
    cell_b(br, 1).fill = mk_fill(bg); cell_b(br, 1).font = mk_font(fg); cell_b(br, 1).alignment = rt()
    for c in DATA_COLS:
        cl = cell_b(br, c)
        cl.value = f"='{SHEET_NAME}'!{get_column_letter(c)}{src_row}"
        cl.fill = mk_fill(bg); cl.font = mk_font(fg, bold=False)
        cl.number_format = fmt
    fy = cell_b(br, 2)  # Full Year in col B on bridge
    fy.value = f"='{SHEET_NAME}'!O{src_row}"
    fy.fill = mk_fill(FY_BG); fy.font = mk_font(FY_FG, bold=True)
    fy.number_format = fmt

wb.save(OUTPUT)
print("SAVED:", OUTPUT)
print("Key rows:", R)
print("Total rows used:", row)
