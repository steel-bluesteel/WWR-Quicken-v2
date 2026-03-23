"""
WWR Cash Flow Workpaper — Formatting.
Rewritten to match the reference workpaper (v1 - January (Formatted).xlsx).
Apply to every sheet. Never change cell values or formulas — only visual properties.
"""
from datetime import datetime
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from openpyxl.styles.colors import Color
from openpyxl.utils import get_column_letter

# ═══════════════════════════════════════════
# CELL BACKGROUND FILLS  (FF prefix = fully opaque)
# ═══════════════════════════════════════════
FILL_NONE = PatternFill(fill_type=None)
FILL_SECTION = PatternFill('solid', fgColor='FFD6E4F0')   # Light blue — section labels
FILL_ALT_ROW = PatternFill('solid', fgColor='FFF2F2F2')   # Light gray — zebra striping
FILL_SUBTOTAL = PatternFill('solid', fgColor='FFE2EFDA')   # Light green — subtotal rows
FILL_TOTAL = PatternFill('solid', fgColor='FFBDD7EE')      # Medium blue — total/grand rows
FILL_ACTUAL = PatternFill('solid', fgColor='FFE2EFDA')     # Green tint — ACTUAL header
FILL_PROJECTED = PatternFill('solid', fgColor='FFFFF2CC')  # Yellow tint — PROJECTED header

# ═══════════════════════════════════════════
# FONT COLORS — Financial Modeling Convention (FF prefix)
# ═══════════════════════════════════════════
# Blue  = hardcoded input (raw number typed by a human)
# Green = formula referencing a DIFFERENT sheet (contains "!")
# Black = formula on SAME sheet, or text label
COLOR_HARDCODED = 'FF0000FF'
COLOR_CROSS_REF = 'FF008000'
COLOR_FORMULA = 'FF000000'
COLOR_LABEL = 'FF000000'

# ═══════════════════════════════════════════
# TITLE FONTS (rows 1-3) — FF prefix
# ═══════════════════════════════════════════
FONT_TITLE_1 = Font(name='Calibri', size=14, bold=True, color='FF1F3864')   # Row 1: navy bold 14pt
FONT_TITLE_2 = Font(name='Calibri', size=12, bold=False, color='FF1F3864')  # Row 2: navy 12pt
FONT_TITLE_3 = Font(name='Calibri', size=11, bold=False, color='FF404040')  # Row 3: dark gray 11pt

# ═══════════════════════════════════════════
# NUMBER FORMAT — Accounting, no $, no decimals
# ═══════════════════════════════════════════
NUM_FMT = '_(* #,##0_);_(* \\(#,##0\\);_(* \\-??_);_(@_)'
DATE_FMT = 'mmm'

# ═══════════════════════════════════════════
# TAB COLORS — FF prefix
# ═══════════════════════════════════════════
TAB_COLORS = {
    'Cash Flow Summary': 'FF1F3864',
    '2025 Summary by Month': 'FF2E75B6',
    'Inflows': 'FF548235',
    'Outflows': 'FFC00000',
    '2025 Cash & Liquidity': 'FF7030A0',
}
TAB_COLOR_DATA_SET = 'FF808080'

# ═══════════════════════════════════════════
# SECTION HEADER LABELS (colon-terminated section dividers)
# ═══════════════════════════════════════════
SECTION_HEADER_LABELS = {
    'property draws:', 'contributions:', 'other:',
    'inflows:', 'outflows:',
    'cash flow from operations:', 'cash flow from financing activities:',
    'cash flow from investing activities:',
}

# ═══════════════════════════════════════════
# ROW-TYPE CLASSIFIERS
# ═══════════════════════════════════════════
# Subtotal labels: green fill, bold label, thin top+bottom on data
SUBTOTAL_KEYWORDS = [
    'net cash provided', 'net cash flow provided',
    'total inflows', 'total outflows',
]

# Total/Grand labels: blue fill, bold label, special borders
TOTAL_KEYWORDS = [
    'net change in cash', 'projected ending cash',
    'cash & liquidity - beginning', 'beginning cash balance',
    'cash & liquidity - ending',
]

# Net row: no fill, bold label, thin top+bottom on data
NET_KEYWORDS = ['net cashflow']


# ═══════════════════════════════════════════
# HELPERS
# ═══════════════════════════════════════════

def _get_font_color(cell):
    """Determine font color based on financial modeling convention."""
    v = cell.value
    if v is None:
        return None
    if isinstance(v, str) and v.strip().startswith('='):
        return COLOR_CROSS_REF if '!' in v else COLOR_FORMULA
    if isinstance(v, (int, float)):
        return COLOR_HARDCODED
    return COLOR_LABEL


def _set_font(cell, size=12, bold=False, color=None):
    """Set font on cell. If color is None, auto-detect from value."""
    if color is None:
        color = _get_font_color(cell) or COLOR_LABEL
    cell.font = Font(name='Calibri', size=size, bold=bold, color=color)


def _set_border(cell, top=None, bottom=None):
    """Set top/bottom borders, preserving left/right."""
    b = cell.border
    cell.border = Border(
        top=Side(style=top) if top else b.top,
        bottom=Side(style=bottom) if bottom else b.bottom,
        left=b.left,
        right=b.right,
    )


def _row_label(ws, row):
    """Get lowercase combined text of cols A+B for row classification."""
    a = str(ws.cell(row=row, column=1).value or '').strip().lower()
    b = str(ws.cell(row=row, column=2).value or '').strip().lower()
    return a + ' ' + b


def _is_row_empty(ws, row, max_col=15):
    """True if every cell in the row (cols 1..max_col) is blank."""
    for c in range(1, max_col + 1):
        v = ws.cell(row=row, column=c).value
        if v is not None and str(v).strip():
            return False
    return True


def _is_section_header(ws, row):
    """True if row is a section divider (e.g. 'Property Draws:', 'Inflows:')."""
    a = str(ws.cell(row=row, column=1).value or '').strip().lower()
    b = str(ws.cell(row=row, column=2).value or '').strip().lower()
    return a in SECTION_HEADER_LABELS or b in SECTION_HEADER_LABELS


def _classify_row(ws, row):
    """Return row classification: 'section', 'subtotal', 'total', 'net',
    'grand_total_formula', 'beginning', 'ending', 'check', 'change', or None."""
    label = _row_label(ws, row)

    # Section headers
    if _is_section_header(ws, row):
        return 'section'

    # Subtotals (green)
    for kw in SUBTOTAL_KEYWORDS:
        if kw in label:
            return 'subtotal'

    # Totals (blue)
    if 'cash & liquidity - beginning' in label or 'beginning cash balance' in label:
        return 'beginning'
    if 'cash & liquidity - ending' in label:
        return 'ending'
    if 'net change in cash' in label:
        return 'net_change'
    if 'projected ending cash' in label:
        return 'projected_ending'
    if 'total available' in label:
        return 'total_available'

    # Net cashflow (no fill)
    for kw in NET_KEYWORDS:
        if kw in label:
            return 'net'

    # Check row
    a = str(ws.cell(row=row, column=1).value or '').strip().lower()
    if a == 'check':
        return 'check'

    # Change row
    if 'change:' in label or 'change: month' in label:
        return 'change'

    # Unlabelled SUM-formula total rows (e.g. Inflows/Outflows row 52, Liquidity row 15)
    a_val = str(ws.cell(row=row, column=1).value or '').strip()
    b_val = str(ws.cell(row=row, column=2).value or '').strip()
    a_is_label = a_val and not a_val.startswith('=')
    b_is_label = b_val and not b_val.startswith('=')
    if not a_is_label and not b_is_label:
        sum_count = 0
        for c in range(2, min(ws.max_column + 1, 16)):
            v = ws.cell(row=row, column=c).value
            if isinstance(v, str) and v.strip().upper().startswith('=SUM('):
                sum_count += 1
        if sum_count >= 2:
            return 'grand_total_formula'

    # "Total" in label (catch-all)
    if 'total' in label and 'subtotal' not in label:
        return 'subtotal'

    return None


def _is_special(ws, row):
    """True if row has special formatting (not a regular data row)."""
    return _classify_row(ws, row) is not None


# ═══════════════════════════════════════════
# FORMATTING STEPS
# ═══════════════════════════════════════════

def _apply_font_colors(ws, data_size=12):
    """Step 1: Set font color + size 12 on every cell with a value (rows 4+)."""
    for row in ws.iter_rows(min_row=4, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            if cell.value is not None and cell.value != '':
                _set_font(cell, size=data_size)


def _clear_styles(ws, start_row, end_row, start_col, end_col):
    """Clear fills and borders in the data region for a fresh start."""
    no_border = Border()
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = FILL_NONE
            cell.border = no_border


def _clean_header_rows(ws, header_rows, max_col):
    """Reset stale template formatting (bold, borders) on header rows.
    After this, the ACTUAL/PROJECTED/month/TOTAL functions apply fresh styling
    only to cells that have values."""
    no_border = Border()
    for r in header_rows:
        if r > ws.max_row:
            continue
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            # Reset font to default (not bold, size 11, theme font color)
            cell.font = Font(name='Calibri', size=12, bold=False, color=COLOR_LABEL)
            cell.border = no_border
            # Only clear fill on cells with no value — preserve template theme fills
            # on cells that DO have content (they'll get re-styled by header functions)
            if cell.value is None:
                cell.fill = FILL_NONE


def _apply_zebra(ws, start_row, end_row, start_col, end_col):
    """Zebra-stripe every other non-special, non-empty data row."""
    data_rows = []
    for r in range(start_row, end_row + 1):
        if _is_special(ws, r):
            continue
        if _is_row_empty(ws, r, end_col):
            continue
        data_rows.append(r)

    for i, r in enumerate(data_rows):
        if i % 2 == 1:
            for c in range(start_col, end_col + 1):
                ws.cell(row=r, column=c).fill = FILL_ALT_ROW


def _apply_section_headers(ws, end_col):
    """Section header rows: light blue fill, bold label."""
    for r in range(1, ws.max_row + 1):
        if not _is_section_header(ws, r):
            continue
        for c in range(1, end_col + 1):
            ws.cell(row=r, column=c).fill = FILL_SECTION
        # Bold the label cells
        for c in [1, 2]:
            cell = ws.cell(row=r, column=c)
            if cell.value:
                _set_font(cell, size=12, bold=True)


def _apply_row_styles(ws, end_col, sheet_type):
    """Apply fills, borders, bold based on row classification."""
    for r in range(1, ws.max_row + 1):
        cls = _classify_row(ws, r)
        if cls is None or cls == 'section':
            continue

        if cls == 'subtotal':
            # Green fill, bold label, thin top+bottom on data cols
            for c in range(1, end_col + 1):
                cell = ws.cell(row=r, column=c)
                cell.fill = FILL_SUBTOTAL
            # Bold label
            for c in [1, 2]:
                cell = ws.cell(row=r, column=c)
                if cell.value:
                    _set_font(cell, size=12, bold=True)
            # Thin borders on data cells
            for c in range(1, end_col + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None and isinstance(cell.value, (int, float, str)):
                    v = cell.value
                    if isinstance(v, (int, float)) or (isinstance(v, str) and v.strip().startswith('=')):
                        _set_border(cell, top='thin', bottom='thin')

        elif cls == 'beginning':
            # Blue fill, bold label, thin bottom on data (medium on CFS)
            for c in range(1, end_col + 1):
                ws.cell(row=r, column=c).fill = FILL_TOTAL
            for c in [1, 2]:
                cell = ws.cell(row=r, column=c)
                if cell.value:
                    _set_font(cell, size=12, bold=True)
            bdr_style = 'medium' if 'cash flow summary' in sheet_type else 'thin'
            for c in range(2, end_col + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    _set_border(cell, bottom=bdr_style)

        elif cls == 'ending':
            # Blue fill, bold label, thin top + double bottom on data
            for c in range(1, end_col + 1):
                ws.cell(row=r, column=c).fill = FILL_TOTAL
            for c in [1, 2]:
                cell = ws.cell(row=r, column=c)
                if cell.value:
                    _set_font(cell, size=12, bold=True)
            for c in range(2, end_col + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    _set_border(cell, top='thin', bottom='double')

        elif cls == 'projected_ending':
            # Blue fill, bold label, double bottom on data (no thin top)
            for c in range(1, end_col + 1):
                ws.cell(row=r, column=c).fill = FILL_TOTAL
            for c in [1, 2]:
                cell = ws.cell(row=r, column=c)
                if cell.value:
                    _set_font(cell, size=12, bold=True)
            for c in range(2, end_col + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    _set_border(cell, bottom='double')

        elif cls == 'net_change':
            # Blue fill, bold label, medium bottom on data
            for c in range(1, end_col + 1):
                ws.cell(row=r, column=c).fill = FILL_TOTAL
            for c in [1, 2]:
                cell = ws.cell(row=r, column=c)
                if cell.value:
                    _set_font(cell, size=12, bold=True)
            for c in range(2, end_col + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    _set_border(cell, bottom='medium')

        elif cls == 'net':
            # No fill, bold label, thin top+bottom on data
            for c in [1, 2]:
                cell = ws.cell(row=r, column=c)
                if cell.value:
                    _set_font(cell, size=12, bold=True)
            for c in range(2, end_col + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    _set_border(cell, top='thin', bottom='thin')

        elif cls == 'total_available':
            # No fill, thin top + double bottom on data
            for c in range(2, end_col + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    _set_border(cell, top='thin', bottom='double')

        elif cls == 'grand_total_formula':
            # Blue fill, thin top + double bottom on data (Inflows/Outflows/Liquidity totals)
            for c in range(1, end_col + 1):
                cell = ws.cell(row=r, column=c)
                cell.fill = FILL_TOTAL
                if cell.value is not None:
                    _set_border(cell, top='thin', bottom='double')

        elif cls == 'check':
            # No fill, bold label only
            cell = ws.cell(row=r, column=1)
            if cell.value:
                _set_font(cell, size=11, bold=True)

        elif cls == 'change':
            # No fill, double bottom on data cells that have values
            for c in range(2, end_col + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    _set_border(cell, bottom='double')


def _apply_actual_projected(ws, header_rows):
    """ACTUAL/PROJECTED headers: merge+center, green/yellow fills, colored fonts, thick borders.
    TOTAL header: theme gray fill, thick borders."""
    THICK = Side(style='thick')
    THICK_BORDER = Border(top=THICK, bottom=THICK, left=THICK, right=THICK)

    for hr in header_rows:
        if hr > ws.max_row:
            continue

        # Collect merged ranges on this header row
        merged_ranges = []
        for mc in list(ws.merged_cells.ranges):
            if mc.min_row <= hr <= mc.max_row:
                val = ws.cell(mc.min_row, mc.min_col).value
                if val:
                    merged_ranges.append((mc, str(val).upper()))

        # Process merged ACTUAL / PROJECTED ranges
        for mc, label in merged_ranges:
            if 'ACTUAL' in label:
                fill = FILL_ACTUAL
                font = Font(name='Calibri', size=11, bold=True, color='FF006100')
            elif 'PROJECTED' in label or 'PROJ' in label:
                fill = FILL_PROJECTED
                font = Font(name='Calibri', size=11, bold=True, color='FF996600')
            else:
                continue

            # The generator already merges these cells.
            # Apply center alignment to the top-left (value) cell.
            top_left = ws.cell(mc.min_row, mc.min_col)
            top_left.alignment = Alignment(horizontal='center', vertical='center')
            top_left.fill = fill
            top_left.font = font

            # Apply fill + thick border to every cell in the merged range
            for r in range(mc.min_row, mc.max_row + 1):
                for c in range(mc.min_col, mc.max_col + 1):
                    cell = ws.cell(row=r, column=c)
                    cell.fill = fill
                    # Build per-cell border: thick on outer edges of the merge range
                    cell.border = Border(
                        top=THICK if r == mc.min_row else Side(),
                        bottom=THICK if r == mc.max_row else Side(),
                        left=THICK if c == mc.min_col else Side(),
                        right=THICK if c == mc.max_col else Side(),
                    )

        # Process unmerged ACTUAL/PROJECTED cells (fallback)
        merged_cols = set()
        for mc, _ in merged_ranges:
            for c in range(mc.min_col, mc.max_col + 1):
                merged_cols.add(c)

        for col in range(1, ws.max_column + 1):
            if col in merged_cols:
                continue
            cell = ws.cell(row=hr, column=col)
            val = str(cell.value or '').upper().strip()
            if 'ACTUAL' in val:
                cell.fill = FILL_ACTUAL
                cell.font = Font(name='Calibri', size=11, bold=True, color='FF006100')
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = THICK_BORDER
            elif 'PROJECTED' in val or 'PROJ' in val:
                cell.fill = FILL_PROJECTED
                cell.font = Font(name='Calibri', size=11, bold=True, color='FF996600')
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = THICK_BORDER


def _apply_total_header(ws, header_rows, month_rows):
    """Style the TOTAL column header on Summary/Inflows/Outflows sheets.
    The TOTAL text appears in the same row as ACTUAL/PROJECTED,
    and 'Total' appears in the month row below it.
    Process month_rows first so the ACTUAL/PROJECTED-row TOTAL styling wins.
    TOTAL gets thick full border to match ACTUAL/PROJECTED."""
    THICK = Side(style='thick')
    THICK_BORDER = Border(top=THICK, bottom=THICK, left=THICK, right=THICK)

    # 1. Style the 'Total' label in the month header row (bold, medium borders)
    for mr in month_rows:
        if mr > ws.max_row:
            continue
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=mr, column=col)
            val = str(cell.value or '').strip().lower()
            if val == 'total':
                _set_font(cell, size=12, bold=True, color=COLOR_LABEL)
                _set_border(cell, top='medium', bottom='medium')

    # 2. Style the 'TOTAL' header in the ACTUAL/PROJECTED row (runs LAST to win)
    for hr in header_rows:
        if hr > ws.max_row:
            continue
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=hr, column=col)
            val = str(cell.value or '').upper().strip()
            if val == 'TOTAL':
                # Gray fill + dark font, 11pt bold + thick borders
                cell.fill = PatternFill('solid', fgColor=Color(theme=9, tint=0.59999389629810485))
                cell.font = Font(name='Calibri', size=11, bold=True,
                                 color=Color(theme=9, tint=-0.249977111117893))
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = THICK_BORDER


def _apply_month_headers(ws, header_rows):
    """Format the month name header row: bold 12pt, medium bottom border."""
    for hr in header_rows:
        if hr > ws.max_row:
            continue
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=hr, column=col)
            if isinstance(cell.value, datetime):
                cell.number_format = DATE_FMT
                _set_font(cell, size=12, bold=True, color=COLOR_LABEL)
                _set_border(cell, bottom='medium')


COLOR_RED = 'FFFF0000'

# Property codes that should display in red font (flagged items)
RED_FONT_PROPERTIES = {'2060/2061'}


def _apply_red_font_overrides(ws, sheet_name):
    """Apply red font to specific flagged rows on Outflows,
    and to the 'check' row on Cash & Liquidity."""
    name = sheet_name.lower()

    for r in range(1, ws.max_row + 1):
        apply_red = False

        # Outflows: red font on specific property codes
        if 'outflows' in name:
            a_val = str(ws.cell(row=r, column=1).value or '').strip()
            if a_val in RED_FONT_PROPERTIES:
                apply_red = True

        # Cash & Liquidity: red font on the 'check' row
        if 'liquidity' in name:
            if _classify_row(ws, r) == 'check':
                apply_red = True

        if apply_red:
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None and cell.value != '':
                    cell.font = Font(
                        name='Calibri',
                        size=cell.font.size or 12,
                        bold=cell.font.bold or False,
                        color=COLOR_RED,
                    )


def _apply_titles(ws):
    """Rows 1-3: title styling."""
    fonts = [FONT_TITLE_1, FONT_TITLE_2, FONT_TITLE_3]
    for r in range(1, min(4, ws.max_row + 1)):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value:
                cell.font = fonts[r - 1]


def _apply_number_format(ws, start_row, end_row, start_col, end_col):
    """Accounting number format (no $, no decimals) + right-align on numeric/formula cells."""
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            v = cell.value
            if v is None:
                continue
            if isinstance(v, (int, float)) or (isinstance(v, str) and v.strip().startswith('=')):
                cell.number_format = NUM_FMT
                cell.alignment = Alignment(horizontal='right')


def _set_column_widths(ws, sheet_name):
    """Column widths matching the corrected workpaper."""
    name = sheet_name.lower()
    if 'data set' in name:
        widths = {'A': 26, 'B': 20, 'C': 31, 'D': 6, 'E': 29, 'F': 28, 'G': 33, 'H': 4, 'I': 13, 'J': 16, 'K': 13}
    elif 'cash flow summary' in name:
        widths = {'A': 63, 'B': 17}
        for c in range(3, 16):
            widths[get_column_letter(c)] = 13
    elif 'inflows' in name:
        widths = {'A': 17, 'B': 34}
        for c in range(3, 16):
            widths[get_column_letter(c)] = 13
    elif 'outflows' in name:
        widths = {'A': 20, 'B': 32}
        for c in range(3, 16):
            widths[get_column_letter(c)] = 13
    elif 'liquidity' in name:
        widths = {'A': 41}
        for c in range(2, 15):
            widths[get_column_letter(c)] = 13
    elif 'summary' in name:
        widths = {'A': 40}
        for c in range(2, 16):
            widths[get_column_letter(c)] = 13
    else:
        return

    for letter, w in widths.items():
        ws.column_dimensions[letter].width = w


# ═══════════════════════════════════════════
# SHEET-SPECIFIC REGION DEFINITIONS
# ═══════════════════════════════════════════

def _get_region(ws, sheet_name):
    """Return (data_start_row, data_end_row, data_start_col, data_end_col, fill_start_col, fill_end_col).
    fill_end_col controls how far fills/zebra extend (differs from data_end_col on CFS).
    Returns None for sheets that don't get data-region formatting."""
    name = sheet_name.lower()
    mr = ws.max_row
    if 'cash flow summary' in name:
        # CFS: fills only on cols A-B; data (number fmt) on col B only
        return (5, min(mr, 35), 2, 2, 1, 2)
    if 'inflows' in name or 'outflows' in name:
        return (7, min(mr, 60), 3, 15, 1, 15)
    if 'liquidity' in name:
        return (7, min(mr, 25), 2, 14, 1, 14)
    if 'summary' in name:
        return (8, min(mr, 45), 2, 14, 1, 14)
    return None


# ═══════════════════════════════════════════
# MAIN ENTRY POINT
# ═══════════════════════════════════════════

def format_workbook(wb):
    """Apply WWR Cash Flow formatting to the entire workbook.
    Never changes cell values or formulas — only visual properties."""

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        name = sheet_name.lower()

        # ── Tab color ──
        if 'data set' in name:
            ws.sheet_properties.tabColor = TAB_COLOR_DATA_SET
        else:
            for key, color in TAB_COLORS.items():
                if key.lower() in name or name in key.lower():
                    ws.sheet_properties.tabColor = color
                    break
            else:
                ws.sheet_properties.tabColor = TAB_COLOR_DATA_SET

        # ── Column widths ──
        _set_column_widths(ws, sheet_name)

        # ── Data Set sheets: minimal formatting ──
        if 'data set' in name:
            _apply_titles(ws)
            ws.freeze_panes = None
            continue

        # ── Determine data region ──
        region = _get_region(ws, sheet_name)
        if region:
            dr_start, dr_end, dc_start, dc_end, fill_start, fill_end = region
        else:
            dr_start, dr_end, dc_start, dc_end, fill_start, fill_end = 4, ws.max_row, 2, ws.max_column, 1, ws.max_column

        # ── Step 1: Font colors (size 12, color by value type) ──
        _apply_font_colors(ws, data_size=12)

        # ── Step 2: Clear fills + borders, then zebra-stripe ──
        # Only clear/zebra within fill_end (CFS: cols A-B only)
        _clear_styles(ws, dr_start, dr_end, fill_start, fill_end)
        _apply_zebra(ws, dr_start, dr_end, fill_start, fill_end)

        # ── Step 3: Number format ──
        _apply_number_format(ws, dr_start, dr_end, dc_start, dc_end)

        # ── Step 4: Section headers ──
        # Section headers use fill_end to control fill extent
        _apply_section_headers(ws, fill_end)

        # ── Step 5: Row-type styling (subtotals, totals, net, etc.) ──
        # Row styles use fill_end for fills/borders
        _apply_row_styles(ws, fill_end, name)

        # ── Step 6: Clean header rows, then apply ACTUAL/PROJECTED + TOTAL ──
        if 'inflows' in name or 'outflows' in name:
            _clean_header_rows(ws, header_rows=[4, 5, 6], max_col=ws.max_column)
            _apply_actual_projected(ws, header_rows=[4, 5])
            _apply_total_header(ws, header_rows=[4, 5], month_rows=[5, 6])
            _apply_month_headers(ws, header_rows=[5, 6])
            if ws.max_row >= 6:
                for c in range(2, 16):
                    ws.cell(row=6, column=c).fill = FILL_SECTION  # B6:O6 shaded blue
        elif 'summary' in name and 'cash flow' not in name:
            _clean_header_rows(ws, header_rows=[4, 5, 6], max_col=ws.max_column)
            _apply_actual_projected(ws, header_rows=[4, 5])
            _apply_total_header(ws, header_rows=[4, 5], month_rows=[5, 6])
            _apply_month_headers(ws, header_rows=[5, 6])
            if ws.max_row >= 6:
                for c in range(2, 16):
                    ws.cell(row=6, column=c).fill = FILL_SECTION  # B6:O6 shaded blue
        elif 'liquidity' in name:
            _apply_month_headers(ws, header_rows=[4, 5])

        # ── Step 7: Red font overrides ──
        _apply_red_font_overrides(ws, sheet_name)

        # ── Step 8: Titles ──
        _apply_titles(ws)

        # ── Step 9: No freeze panes; hide gridlines ──
        ws.freeze_panes = None
        ws.sheet_view.showGridLines = False

    return wb