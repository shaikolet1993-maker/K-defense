"""
Rebuild the "פירוט הכנסות והוצאות" sheet in K_Defense_מרכז_פיננסי.xlsx
with full category detail, Brian Feroldi color scheme, and updated cross-references.
"""
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
import copy, re

SRC = "/home/user/K-defense/K_Defense_מרכז_פיננסי.xlsx"
DST = "/home/user/K-defense/K_Defense_מרכז_פיננסי.xlsx"

# ─── COLORS (Feroldi palette) ─────────────────────────────────────────────────
C = {
    "title_fill":   "1F3864",  # dark navy
    "title_font":   "FFFFFF",
    "hdr_fill":     "2E75B6",  # medium blue
    "hdr_font":     "FFFFFF",
    "fy_fill":      "EAD1DC",  # pink/full-year
    "fy_font":      "4A0050",
    "sec_fill":     "1F3864",  # section = same as title
    "sec_font":     "FFFFFF",
    "sub_fill":     "BDD7EE",  # light blue subsection
    "sub_font":     "000000",
    "grp_fill":     "DDEBF7",  # very light blue group
    "grp_font":     "000000",
    "inc_fill":     "C6EFCE",  # light green income
    "inc_font":     "276221",
    "exp_fill":     "FFC7CE",  # light red expense
    "exp_font":     "9C0006",
    "sum_g_fill":   "A9D18E",  # medium green sum
    "sum_g_font":   "1E4620",
    "sum_r_fill":   "FF9999",  # medium red sum
    "sum_r_font":   "9C0006",
    "pct_fill":     "FFEB9C",  # yellow %
    "pct_font":     "9C5700",
    "net_fill":     "5B9BD5",  # medium blue net result
    "net_font":     "FFFFFF",
    "empty_fill":   "FFFFFF",
    "empty_font":   "000000",
}

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(hex_color, bold=False, size=10, italic=False):
    return Font(name="Calibri", color=hex_color, bold=bold, size=size, italic=italic)

def align_right():
    return Alignment(horizontal="right", vertical="center", wrap_text=False)

def align_left():
    return Alignment(horizontal="left", vertical="center", wrap_text=False)

# ─── MONTH COLUMNS ────────────────────────────────────────────────────────────
MONTHS = ["ינואר","פברואר","מרץ","אפריל","מאי","יוני","יולי","אוגוסט","ספטמבר","אוקטובר","נובמבר","דצמבר"]
# A=1, B=2, C=3..N=14, O=15
COL_A, COL_B = 1, 2
COL_JAN = 3   # C
COL_DEC = 14  # N
COL_FY  = 15  # O

def col(month_idx):  # 0-based
    return COL_JAN + month_idx

def mcol(c):  # column index → letter
    return get_column_letter(c)

def fy_formula(row):
    return f"=SUM({mcol(COL_JAN)}{row}:{mcol(COL_DEC)}{row})"

def month_formula(row, col_idx, formula_str):
    return formula_str.replace("RC", f"{mcol(col_idx)}{row}")

# ─── 2026 data (Jan=C..May=G) ─────────────────────────────────────────────────
# Values confirmed from the original K Defense 2026 sheet
DATA = {}  # keyed by (label_key, month_idx 0..4)

def d(label, jan=None, feb=None, mar=None, apr=None, may=None):
    for i, v in enumerate([jan, feb, mar, apr, may]):
        if v is not None:
            DATA[(label, i)] = v

# Business income
d("מנויים בית ספר",                   may=1875)
d("סדנאות מיוחדות",  jan=2665, feb=413, mar=13475, apr=10574, may=6313)
d("מילואים",          jan=9803, feb=13320, mar=8701, apr=498,   may=8915)
# COGS
d("עלות מנויים",      jan=904,  feb=887,  mar=887,  apr=887,   may=887)
d("עלות סדנאות",                        mar=840,  apr=662)
# OpEx — marketing
d("Meta",                               mar=1870, apr=2698, may=1444)
d("שיווק אחר",                          mar=4130, apr=4130, may=4130)
# rent
d("שכירות",                             mar=2500, apr=5000, may=1250)
d("ועד בניין",                                     apr=218)
d("ביטוחים",                            mar=256,  apr=257)
# equipment
d("ציוד ספורטיבי",    jan=154)
# payroll
d("עובד 1",                             mar=2655, apr=3717)
d("שון חורובצקי",                                  apr=82,   may=82)
# admin
d("רו\"ח",            jan=861,  feb=861,  mar=1333, apr=472,   may=472)
d("אפליקציות",        jan=256,  feb=63,   mar=98,   apr=191,   may=60)
d("טלפון עסקי",       jan=47,   feb=45,   mar=55,   apr=55)
d("ציוד משרדי",       jan=1944)
# training
d("ספרטן",            jan=9101)
d("הוואנה",           jan=130,            mar=250)
# vehicle
d("דלק עסקי",         jan=409,  feb=359,  mar=1152, apr=648,   may=461)
d("טיפולים עסקי",     jan=1361,           mar=532)
d("רישוי עסקי",       jan=158,  feb=158,  mar=1665, apr=158)
d("אגרה עסקי",        jan=60,   feb=786,  mar=107,  apr=126,   may=1)
d("נסיעות עסקיות",    jan=4932, feb=1618)
# misc biz
d("ביגוד עבודה",      jan=741)
# finance
d("הלוואת רכב",       jan=1081, feb=1068, mar=1021, apr=1068,  may=945)
d("הלוואת שיווק",                                              may=3613)
# Personal income — none confirmed for 2026
# Personal expenses
d("שכ\"ד",            jan=4300)
d("אינטרנט",          jan=119,  feb=119,  mar=119,  apr=119,   may=119)
d("מזון",                       feb=161,  mar=775,  apr=527,   may=191)
d("קופת חולים",       jan=41,   feb=40,   mar=40,   apr=41)
d("ביטוח בריאות",     jan=384,  feb=384,  mar=383,  apr=370,   may=266)
d("מסעדות",           jan=1403, feb=1777, mar=380,  apr=36)
d("בילויים",          jan=859,  feb=862,                       may=174)
d("פארמה",            jan=514,                                 may=72)
d("הלוואת דובאי",     jan=1895, feb=1872, mar=1784, apr=1872)
d("קרן הוכשטיין",     jan=2000, feb=2000, mar=2000, apr=2000,  may=2000)


# ─── ROW BUILDER ──────────────────────────────────────────────────────────────

class SheetBuilder:
    def __init__(self, ws):
        self.ws = ws
        self.r = 0
        self.named_rows = {}  # label → row number

    def next(self):
        self.r += 1
        return self.r

    def apply(self, row, col, value, fill_color, font_color, bold=False, size=10, italic=False, num_fmt=None, h_align="right"):
        cell = self.ws.cell(row=row, column=col, value=value)
        cell.fill = fill(fill_color)
        cell.font = font(font_color, bold=bold, size=size, italic=italic)
        cell.alignment = Alignment(horizontal=h_align, vertical="center")
        if num_fmt:
            cell.number_format = num_fmt
        return cell

    def row_title(self, text, height=22):
        r = self.next()
        self.ws.row_dimensions[r].height = height
        self.apply(r, COL_A, text, C["title_fill"], C["title_font"], bold=True, size=12, h_align="center")
        for c in range(COL_B, COL_FY+1):
            self.apply(r, c, None, C["title_fill"], C["title_font"])
        self.ws.merge_cells(start_row=r, start_column=COL_A, end_row=r, end_column=COL_FY)

    def row_headers(self, height=16):
        r = self.next()
        self.ws.row_dimensions[r].height = height
        self.apply(r, COL_A, "קטגוריה", C["hdr_fill"], C["hdr_font"], bold=True, h_align="right")
        self.apply(r, COL_B, "ספק / פרט", C["hdr_fill"], C["hdr_font"], bold=True, h_align="right")
        for i, m in enumerate(MONTHS):
            self.apply(r, COL_JAN+i, m, C["hdr_fill"], C["hdr_font"], bold=True, h_align="center")
        self.apply(r, COL_FY, "שנה מלאה", C["fy_fill"], C["fy_font"], bold=True, h_align="center")

    def row_empty(self, height=6):
        r = self.next()
        self.ws.row_dimensions[r].height = height
        for c in range(COL_A, COL_FY+1):
            self.apply(r, c, None, C["empty_fill"], C["empty_font"])

    def row_section(self, text, height=18):
        r = self.next()
        self.ws.row_dimensions[r].height = height
        self.apply(r, COL_A, text, C["sec_fill"], C["sec_font"], bold=True, size=11, h_align="right")
        for c in range(COL_B, COL_FY+1):
            self.apply(r, c, None, C["sec_fill"], C["sec_font"])

    def row_subsection(self, text, height=15):
        r = self.next()
        self.ws.row_dimensions[r].height = height
        self.apply(r, COL_A, text, C["sub_fill"], C["sub_font"], bold=True, h_align="right")
        for c in range(COL_B, COL_FY+1):
            self.apply(r, c, None, C["sub_fill"], C["sub_font"])

    def row_group(self, text, height=13):
        r = self.next()
        self.ws.row_dimensions[r].height = height
        self.apply(r, COL_A, "   "+text, C["grp_fill"], C["grp_font"], bold=True, italic=True, h_align="right")
        for c in range(COL_B, COL_FY+1):
            self.apply(r, c, None, C["grp_fill"], C["grp_font"])

    def row_data(self, text, data_key, fill_color, font_color, provider=None, indent=6, height=13, bold=False):
        r = self.next()
        self.ws.row_dimensions[r].height = height
        self.apply(r, COL_A, " "*indent + text, fill_color, font_color, bold=bold, h_align="right")
        self.apply(r, COL_B, provider, fill_color, font_color, h_align="right")
        for i in range(12):
            v = DATA.get((data_key, i), None)
            self.apply(r, COL_JAN+i, v, fill_color, font_color, bold=bold,
                       num_fmt="#,##0" if v is not None else "General", h_align="center")
        # full year
        self.apply(r, COL_FY, fy_formula(r), C["fy_fill"], C["fy_font"], bold=True,
                   num_fmt="#,##0", h_align="center")
        self.named_rows[data_key] = r
        return r

    def row_inc(self, text, data_key, provider=None):
        return self.row_data(text, data_key, C["inc_fill"], C["inc_font"], provider=provider)

    def row_exp(self, text, data_key, provider=None):
        return self.row_data(text, data_key, C["exp_fill"], C["exp_font"], provider=provider)

    def row_sum(self, label, formula_ranges, fill_c, font_c, named_key=None, pct=False, height=14):
        """
        formula_ranges: list of (start_row, end_row) or explicit sum formula per col
        """
        r = self.next()
        self.ws.row_dimensions[r].height = height
        self.apply(r, COL_A, label, fill_c, font_c, bold=True, h_align="right")
        self.apply(r, COL_B, None, fill_c, font_c)
        for ci in range(COL_JAN, COL_DEC+1):
            col_letter = mcol(ci)
            parts = "+".join(
                f"SUM({col_letter}{s}:{col_letter}{e})" for s, e in formula_ranges
            )
            formula = f"={parts}"
            num_fmt = "0.0%" if pct else "#,##0"
            self.apply(r, ci, formula, fill_c, font_c, bold=True, num_fmt=num_fmt, h_align="center")
        fy = f"=SUM({mcol(COL_JAN)}{r}:{mcol(COL_DEC)}{r})"
        self.apply(r, COL_FY, fy, C["fy_fill"], C["fy_font"], bold=True, num_fmt="#,##0", h_align="center")
        if named_key:
            self.named_rows[named_key] = r
        return r

    def row_calc(self, label, formula_template, fill_c, font_c, named_key=None, pct=False, height=14):
        """formula_template uses {col}{r1} {col}{r2} placeholders where we substitute per column"""
        r = self.next()
        self.ws.row_dimensions[r].height = height
        self.apply(r, COL_A, label, fill_c, font_c, bold=True, h_align="right")
        self.apply(r, COL_B, None, fill_c, font_c)
        for ci in range(COL_JAN, COL_DEC+1):
            cl = mcol(ci)
            # substitute {C} with column letter, keeps row numbers as-is
            formula = formula_template.replace("{C}", cl)
            num_fmt = "0.0%" if pct else "#,##0"
            self.apply(r, ci, formula, fill_c, font_c, bold=True, num_fmt=num_fmt, h_align="center")
        fy_f = formula_template.replace("{C}", mcol(COL_FY))
        self.apply(r, COL_FY, fy_f, C["fy_fill"], C["fy_font"], bold=True, num_fmt="0.0%" if pct else "#,##0", h_align="center")
        if named_key:
            self.named_rows[named_key] = r
        return r


# ─── MAIN BUILD ───────────────────────────────────────────────────────────────

def build():
    wb = openpyxl.load_workbook(SRC)
    ws_name = "פירוט הכנסות והוצאות"

    # Delete old sheet and recreate
    if ws_name in wb.sheetnames:
        old_idx = wb.sheetnames.index(ws_name)
        del wb[ws_name]
        ws = wb.create_sheet(ws_name, old_idx)
    else:
        ws = wb.create_sheet(ws_name)

    ws.sheet_view.rightToLeft = True

    # Column widths
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 22
    for i in range(12):
        ws.column_dimensions[get_column_letter(COL_JAN+i)].width = 11
    ws.column_dimensions[get_column_letter(COL_FY)].width = 13

    B = SheetBuilder(ws)

    # ── Row 1: Title ──────────────────────────────────────────────────────────
    B.row_title("פירוט הכנסות והוצאות — עסק K Defense ואישי  |  2026")
    B.row_headers()
    B.row_empty()

    # ── BUSINESS SECTION ──────────────────────────────────────────────────────
    B.row_section("⬛   עסק K Defense")

    # Income
    B.row_subsection("הכנסות עסקיות")
    r_man   = B.row_inc("מנויים בית ספר",       "מנויים בית ספר")
    r_sad   = B.row_inc("סדנאות מיוחדות",       "סדנאות מיוחדות")
    r_mil   = B.row_inc("מילואים",               "מילואים")
    r_oth   = B.row_inc("הכנסות אחרות",          "__inc_other")
    R_INC_TOTAL = B.row_sum('סה"כ הכנסות',
        [(r_man, r_oth)], C["sum_g_fill"], C["sum_g_font"], named_key="inc_total")
    R_NET_VAT = B.row_calc(
        'נטו לאחר מע"מ 18%',
        f"={{C}}{R_INC_TOTAL}/1.18",
        C["pct_fill"], C["pct_font"], named_key="net_vat")

    B.row_empty()

    # COGS
    B.row_subsection("עלות המכר  (COGS)")
    r_c1 = B.row_exp("עלות ישירה — מנויים",  "עלות מנויים")
    r_c2 = B.row_exp("עלות ישירה — סדנאות",  "עלות סדנאות")
    R_COGS = B.row_sum('סה"כ עלות המכר',
        [(r_c1, r_c2)], C["sum_r_fill"], C["sum_r_font"], named_key="cogs_total")

    B.row_empty()

    R_GROSS = B.row_calc(
        "רווח גולמי  |  Gross Profit",
        f"={{C}}{R_INC_TOTAL}-{{C}}{R_COGS}",
        C["sum_g_fill"], C["sum_g_font"], named_key="gross_profit")
    R_GROSS_PCT = B.row_calc(
        "מרג'ין גולמי %",
        f"=IFERROR({{C}}{R_GROSS}/{{C}}{R_INC_TOTAL},\"-\")",
        C["pct_fill"], C["pct_font"], named_key="gross_pct", pct=True)

    B.row_empty()

    # OpEx
    B.row_subsection("הוצאות תפעוליות  (OpEx)")

    B.row_group("שיווק ומכירות")
    r_meta  = B.row_exp("Meta (פייסבוק / אינסטגרם)", "Meta")
    r_gadv  = B.row_exp("Google Ads",                 "__gadv")
    r_dsn   = B.row_exp("מעצב גרפי",                  "__designer")
    r_mktx  = B.row_exp("שיווק אחר",                  "שיווק אחר")
    opex_marketing = (r_meta, r_mktx)

    B.row_group("שכירות ואנרגיה")
    r_rent  = B.row_exp("שכירות",       "שכירות")
    r_elec  = B.row_exp("חשמל",         "__elec_biz")
    r_vaad  = B.row_exp("ועד בניין",    "ועד בניין")
    r_ins   = B.row_exp("ביטוחים",      "ביטוחים")
    opex_rent = (r_rent, r_ins)

    B.row_group("ציוד ואחזקה")
    r_equip = B.row_exp("ציוד ספורטיבי",        "ציוד ספורטיבי")
    r_maint = B.row_exp("תחזוקה ותיקונים",      "__maint")
    r_furn  = B.row_exp("ריהוט וציוד משרדי",    "__furn")
    opex_equip = (r_equip, r_furn)

    B.row_group("שכר עובדים")
    r_w1 = B.row_exp("עובד 1",           "עובד 1")
    r_w2 = B.row_exp("עובד 2",           "__worker2")
    r_w3 = B.row_exp("עובד 3",           "__worker3")
    r_w4 = B.row_exp("עובד 4",           "__worker4")
    r_sh = B.row_exp("שון חורובצקי",     "שון חורובצקי")
    opex_wages = (r_w1, r_sh)

    B.row_group("מנהלה וכלליות")
    r_acc   = B.row_exp("רו\"ח / חשב",                   "רו\"ח",    provider="")
    r_ins2  = B.row_exp("ביטוח מקצועי (איילון)",         "__ins_prof")
    r_tax   = B.row_exp("יועץ מס / ייעוץ משפטי",        "__taxcons")
    r_apps  = B.row_exp("אפליקציות וטכנולוגיה",          "אפליקציות", provider="sumit, monday, arbox, CRM, AI, canva…")
    r_tel   = B.row_exp("טלפון",                          "טלפון עסקי")
    r_comp  = B.row_exp("ציוד מחשוב / טלפונים",          "__comp")
    r_off   = B.row_exp("ציוד משרדי",                    "ציוד משרדי")
    opex_admin = (r_acc, r_off)

    B.row_group("הדרכות ופיתוח")
    r_spar  = B.row_exp("קבלני משנה (ספרטן)",            "ספרטן")
    r_hav   = B.row_exp("הדרכות (הוואנה ואחר)",          "הוואנה")
    r_course= B.row_exp("קורסים והדרכות",                 "__courses")
    r_train = B.row_exp("השתלמויות",                       "__training")
    r_books = B.row_exp("ספרות מקצועית",                  "__books")
    opex_train = (r_spar, r_books)

    B.row_group("רכב ותחבורה עסקי")
    r_fuel  = B.row_exp("רכב — דלק",                     "דלק עסקי")
    r_gara  = B.row_exp("רכב — טיפולים / מוסך",          "טיפולים עסקי")
    r_lic   = B.row_exp("רכב — רישוי / הכשרות",          "רישוי עסקי")
    r_toll  = B.row_exp("רכב — כבישי אגרה / חניות",      "אגרה עסקי")
    r_trip  = B.row_exp("נסיעות עסקיות",                  "נסיעות עסקיות")
    r_tins  = B.row_exp("ביטוח נסיעות",                   "__travel_ins")
    opex_vehicle = (r_fuel, r_tins)

    B.row_group("שכר הנהלה")
    r_pen   = B.row_exp("קופת גמל / קרן פנסיה",          "__pension")
    r_fund  = B.row_exp("קרן השתלמות",                    "__fund")
    r_sal   = B.row_exp("שכר חודשי",                      "__salary_mgmt")
    opex_mgmt = (r_pen, r_sal)

    B.row_group("רשויות")
    r_vat   = B.row_exp("מע\"מ",                          "__vat")
    r_bitu  = B.row_exp("ביטוח לאומי",                    "__bituach")
    r_incx  = B.row_exp("מס הכנסה",                       "__income_tax")
    opex_auth = (r_vat, r_incx)

    B.row_group("שונות עסקי")
    r_cloth = B.row_exp("ביגוד עבודה",                    "ביגוד עבודה")
    r_meals = B.row_exp("ארוחות וכיבודים",                "__meals")
    r_cash  = B.row_exp("הוצאות מזומן",                   "__cash_biz")
    opex_misc = (r_cloth, r_cash)

    B.row_group("הוצאות מימון עסקי")
    r_car_loan = B.row_exp("הלוואת רכב (החזר) / ריבית",  "הלוואת רכב")
    r_mkt_loan = B.row_exp("הלוואה — קורסי שיווק",       "הלוואת שיווק")
    r_fees  = B.row_exp("עמלות וחיובים",                  "__fees_biz")
    opex_fin = (r_car_loan, r_fees)

    B.row_empty()

    # Collect all opex data rows for sum
    opex_ranges = [
        opex_marketing, opex_rent, opex_equip, opex_wages, opex_admin,
        opex_train, opex_vehicle, opex_mgmt, opex_auth, opex_misc, opex_fin,
    ]
    R_OPEX = B.row_sum('סה"כ הוצאות תפעוליות',
        opex_ranges, C["sum_r_fill"], C["sum_r_font"], named_key="opex_total")

    B.row_empty()

    R_OP_INC = B.row_calc(
        "רווח תפעולי  |  Operating Income",
        f"={{C}}{R_GROSS}-{{C}}{R_OPEX}",
        C["sum_g_fill"], C["sum_g_font"], named_key="op_income")
    R_OP_PCT = B.row_calc(
        "מרג'ין תפעולי %",
        f"=IFERROR({{C}}{R_OP_INC}/{{C}}{R_INC_TOTAL},\"-\")",
        C["pct_fill"], C["pct_font"], named_key="op_pct", pct=True)

    B.row_empty()
    B.row_empty()

    # ── PERSONAL SECTION ──────────────────────────────────────────────────────
    B.row_section("🏠   אישי")

    B.row_subsection("הכנסות אישיות")
    r_pi1 = B.row_inc("הכנסה מהעסק",         "__pi_biz")
    r_pi2 = B.row_inc("מילואים / משכורת",    "__pi_mil")
    r_pi3 = B.row_inc("השקעות / שכ\"ד",      "__pi_inv")
    r_pi4 = B.row_inc("ביטוח לאומי",          "__pi_bitu")
    r_pi5 = B.row_inc("קיצבאות / העברות",    "__pi_trans")
    r_pi6 = B.row_inc("אחר",                  "__pi_other")
    R_PINC = B.row_sum('סה"כ הכנסות אישיות',
        [(r_pi1, r_pi6)], C["sum_g_fill"], C["sum_g_font"], named_key="personal_inc")

    B.row_empty()

    B.row_subsection("הוצאות אישיות")

    B.row_group("דיור ומגורים")
    r_rent_p = B.row_exp("שכ\"ד",                        "שכ\"ד")
    r_arn   = B.row_exp("ארנונה",                         "__arnona")
    r_water = B.row_exp("מים / ביוב",                    "__water")
    r_elec2 = B.row_exp("חשמל",                           "__elec_home")
    r_gas   = B.row_exp("גז",                             "__gas")
    r_inet  = B.row_exp("אינטרנט / טלוויזיה / כבלים",   "אינטרנט")
    r_tel2  = B.row_exp("טלפונים",                        "__phones_home")
    r_dins  = B.row_exp("ביטוח דירה / תכולה",            "__home_ins")
    r_maint2= B.row_exp("אחזקה ותיקונים",                "__home_maint")
    pers_housing = (r_rent_p, r_maint2)

    B.row_group("משק בית")
    r_food  = B.row_exp("מזון ומצרכים",                  "מזון")
    r_cloth2= B.row_exp("ביגוד / הנעלה",                 "__clothing")
    r_furn2 = B.row_exp("כלי בית / ריהוט",               "__home_furn")
    r_sport = B.row_exp("ספורט",                          "__sport")
    r_srv   = B.row_exp("שירותים",                        "__services")
    pers_household = (r_food, r_srv)

    B.row_group("חינוך וילדים")
    r_gan   = B.row_exp("גנים",                           "__gan")
    r_sch   = B.row_exp("בית הספר",                       "__school")
    r_chug  = B.row_exp("חוגים",                          "__chugim")
    r_vaad2 = B.row_exp("וועדים",                         "__vaadim")
    pers_edu = (r_gan, r_vaad2)

    B.row_group("בריאות")
    r_hmo   = B.row_exp("קופת חולים",                    "קופת חולים")
    r_hins  = B.row_exp("ביטוחי בריאות (הראל תאונות אישיות+סיעודי)", "ביטוח בריאות")
    r_hmed  = B.row_exp("שירותי רפואה (טר\"מ + סופר פארם)", "__medical")
    pers_health = (r_hmo, r_hmed)

    B.row_group("רכב ותחבורה אישי")
    r_lic2  = B.row_exp("רישוי / ביטוח",                 "__car_lic")
    r_fuel2 = B.row_exp("דלק",                            "__fuel_home")
    r_gara2 = B.row_exp("טיפולים ותחזוקה",               "__car_maint")
    r_toll2 = B.row_exp("כבישי אגרה / חניות",            "__toll_home")
    r_pub   = B.row_exp("תחבורה ציבורית",                 "__public_trans")
    r_abroad= B.row_exp("נסיעות לחו\"ל",                  "__abroad")
    r_tins2 = B.row_exp("ביטוח נסיעות",                   "__travel_ins2")
    pers_car = (r_lic2, r_tins2)

    B.row_group("בילוי ופנאי")
    r_rest  = B.row_exp("מסעדות",                         "מסעדות")
    r_ent   = B.row_exp("בילויים / אירועים",              "בילויים")
    r_vac   = B.row_exp("חופשות",                         "__vacations")
    r_pharm = B.row_exp("פארמה",                          "פארמה")
    pers_leisure = (r_rest, r_pharm)

    B.row_group("מותרות")
    r_event = B.row_exp("אירועים",                        "__events")
    r_wolt  = B.row_exp("וולט / אוכל בחוץ",              "__wolt")
    r_fun   = B.row_exp("פנאי",                           "__fun")
    pers_luxury = (r_event, r_fun)

    B.row_group("שונות")
    r_gift  = B.row_exp("מתנות",                          "__gifts")
    r_don   = B.row_exp("תרומות",                         "__donations")
    r_cash2 = B.row_exp("מזומן",                          "__cash_home")
    pers_misc = (r_gift, r_cash2)

    B.row_group("החזרי הלוואות")
    r_mort  = B.row_exp("משכנתא",                         "__mortgage")
    r_dub   = B.row_exp("הלוואה להשקעה בדובאי (קרן + ריבית)", "הלוואת דובאי")
    r_hoch  = B.row_exp("קרן הוכשטיין",                  "קרן הוכשטיין")
    r_bal   = B.row_exp("הלוואת בלון — מינוף קופות",    "__balloon")
    r_carl  = B.row_exp("הלוואה על רכבים",               "__car_loans")
    r_fees2 = B.row_exp("עמלות וחיובים",                  "__fees_home")
    pers_loans = (r_mort, r_fees2)

    B.row_empty()

    pers_ranges = [
        pers_housing, pers_household, pers_edu, pers_health,
        pers_car, pers_leisure, pers_luxury, pers_misc, pers_loans,
    ]
    R_PEXP = B.row_sum('סה"כ הוצאות אישיות',
        pers_ranges, C["sum_r_fill"], C["sum_r_font"], named_key="personal_exp")
    R_PBAL = B.row_calc(
        "יתרה אישית  (הכנסות פחות הוצאות)",
        f"={{C}}{R_PINC}-{{C}}{R_PEXP}",
        C["sum_g_fill"], C["sum_g_font"], named_key="personal_bal")

    B.row_empty()
    B.row_empty()

    # ── SUMMARY ───────────────────────────────────────────────────────────────
    B.row_section("📊   סיכום כולל")

    def ref_row(named):
        return B.named_rows[named]

    R_S1 = B.row_calc("רווח תפעולי עסקי",
        f"={{C}}{R_OP_INC}", C["sum_g_fill"], C["sum_g_font"], named_key="sum_op")
    R_S2 = B.row_calc("הכנסות אישיות נוספות",
        f"={{C}}{R_PINC}", C["inc_fill"], C["inc_font"], named_key="sum_pinc")
    R_S3 = B.row_calc("סה\"כ הוצאות אישיות",
        f"={{C}}{R_PEXP}", C["sum_r_fill"], C["sum_r_font"], named_key="sum_pexp")

    B.row_empty(height=3)

    B.row_calc("תזרים נטו חודשי",
        f"={{C}}{R_OP_INC}+{{C}}{R_PINC}-{{C}}{R_PEXP}",
        C["net_fill"], C["net_font"], named_key="net_monthly")

    # ── UPDATE OTHER SHEETS ───────────────────────────────────────────────────
    nr = B.named_rows

    def sheet_ref(row, col_letter="C"):
        return f"='פירוט הכנסות והוצאות'!{col_letter}{row}"

    # helper: replace old row-ref formulas in a sheet
    def update_refs(ws_other, mapping):
        """mapping: {old_row: new_row} - update all references to the detail sheet"""
        for row in ws_other.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str) and "פירוט הכנסות והוצאות" in cell.value:
                    new_val = cell.value
                    # Replace row numbers (sort descending to avoid double-replacement)
                    for old_r, new_r in sorted(mapping.items(), reverse=True):
                        # match !XY<old_r> pattern
                        new_val = re.sub(
                            rf"(!'פירוט הכנסות והוצאות'![A-Z]{{1,2}}){old_r}\b",
                            lambda m, nr=new_r: m.group(1) + str(nr),
                            new_val
                        )
                    cell.value = new_val

    # Old → New row mapping (based on original 125-row sheet)
    ROW_MAP = {
        10: nr["inc_total"],
        15: nr["cogs_total"],
        17: nr["gross_profit"],
        18: nr["gross_pct"],
        46: nr["opex_total"],
        48: nr["op_income"],
        49: nr["op_pct"],
        59: nr["personal_inc"],
        116: nr["personal_exp"],
        117: nr["personal_bal"],
        120: nr.get("net_monthly", nr["op_income"]),
        121: nr["sum_op"],
        122: nr["sum_pinc"],
        123: nr["sum_pexp"],
        125: nr["net_monthly"],
    }

    for sname in ["🔗 סיכום לES", "תקציר מנהלים", "🔗 Feroldi Bridge"]:
        if sname in wb.sheetnames:
            update_refs(wb[sname], ROW_MAP)

    wb.save(DST)
    print(f"✅ Saved {DST}")
    print(f"   Total rows: {B.r}")
    print(f"   Key rows: inc_total={nr['inc_total']}, cogs={nr['cogs_total']}, "
          f"gross={nr['gross_profit']}, opex={nr['opex_total']}, "
          f"op_inc={nr['op_income']}, pinc={nr['personal_inc']}, "
          f"pexp={nr['personal_exp']}")

if __name__ == "__main__":
    build()
