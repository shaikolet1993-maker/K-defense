"""
Combines all 3 financial Excel files into one workbook.
Copies cells (value, style, merge, col/row dimensions) and rewrites
external-workbook formula references to within-workbook references.
"""
import copy, re
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

FOLDER = r"C:\Users\97250\Desktop\עסק K defense\תחילת עבודה עם קלוד כללי"
OUTPUT = FOLDER + r"\K_Defense_מרכז_פיננסי.xlsx"

# Source files and which sheets to include (in desired order)
SOURCES = [
    # (filename, [sheets to include, or None = all])
    ("פירוט_מלא_עסק_ואישי.xlsx",              None),           # all 3 sheets
    ("Executive_Summary_v2_תקציר_מנהלים.xlsx", ["תקציר מנהלים", "🔗 Feroldi Bridge"]),  # skip its Settings
    ("Brian_Feroldi_Monthly.xlsx",               ["Income Statement", "Balance Sheet",
                                                   "Cash Flow Statement", "Key Metrics"]),  # skip Settings
]

# ── Copy helpers ─────────────────────────────────────────────────────────────

def copy_cell_style(src, dst):
    if not src.has_style:
        return
    dst.font      = copy.copy(src.font)
    dst.fill      = copy.copy(src.fill)
    dst.alignment = copy.copy(src.alignment)
    dst.border    = copy.copy(src.border)
    dst.number_format = src.number_format

def fix_refs(formula):
    """Remove [filename.xlsx] from external workbook references."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    # '[SomeFile.xlsx]Sheet Name' → 'Sheet Name'
    formula = re.sub(r"'\[.*?\.xlsx\]", "'", formula)
    # [SomeFile.xlsx]SheetName (no quotes) → SheetName
    formula = re.sub(r"\[.*?\.xlsx\]", "", formula)
    return formula

def copy_sheet(src_ws, dst_ws):
    # Cells
    for row in src_ws.iter_rows():
        for c in row:
            nc = dst_ws.cell(row=c.row, column=c.column)
            nc.value = fix_refs(c.value) if isinstance(c.value, str) else c.value
            copy_cell_style(c, nc)

    # Merged cells
    for mr in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(mr))

    # Column widths
    for col, dim in src_ws.column_dimensions.items():
        dst_ws.column_dimensions[col].width = dim.width
        if dim.hidden:
            dst_ws.column_dimensions[col].hidden = True

    # Row heights
    for row, dim in src_ws.row_dimensions.items():
        if dim.height:
            dst_ws.row_dimensions[row].height = dim.height

    # RTL + freeze
    try:
        dst_ws.sheet_view.rightToLeft = src_ws.sheet_view.rightToLeft
    except Exception:
        pass
    if src_ws.freeze_panes:
        dst_ws.freeze_panes = src_ws.freeze_panes

# ── Build combined workbook ───────────────────────────────────────────────────

wb_out = Workbook()
wb_out.remove(wb_out.active)   # remove default Sheet

added_settings = False

for filename, sheet_filter in SOURCES:
    path = FOLDER + "\\" + filename
    wb_src = load_workbook(path)

    for shname in wb_src.sheetnames:
        # Settings: include only from first file
        if "Settings" in shname or "setting" in shname.lower():
            if added_settings:
                continue
            added_settings = True

        if sheet_filter is not None and shname not in sheet_filter:
            continue

        # Avoid duplicate sheet names
        target_name = shname
        attempt = 2
        while target_name in wb_out.sheetnames:
            target_name = f"{shname} ({attempt})"
            attempt += 1

        dst = wb_out.create_sheet(target_name)
        copy_sheet(wb_src[shname], dst)

wb_out.save(OUTPUT)
with open(r"C:\Users\97250\AppData\Local\Temp\combine_result.txt", "w", encoding="utf-8") as fh:
    fh.write(f"SAVED: {OUTPUT}\n")
    fh.write(f"Sheets: {wb_out.sheetnames}\n")
print("Done - see combine_result.txt")
