"""
Horizon Fitness — Daily & Weekly Workout Planner (Horizon Dark Theme).

3-Tab Architecture matching Horizon.xlsx & Assignment_Planner.xlsx:
  1. [01] WEEKLY PLANNER    — 2x4 Card Grid: Week Overview (auto-synced) + Sunday-Saturday
                              Daily Strength & Cardio Trackers
  2. [02] LOG & ANALYTICS   — Weekly Volume & Split KPIs, Charts + 80-Row PR & Workout Log
  3. [03] LIBRARY & SETUP   — Editable Muscle Groups, Exercise Library, Settings & Guide
"""

from functools import lru_cache
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import DoughnutChart, BarChart, Reference
from openpyxl.chart.label import DataLabel, DataLabelList
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
from openpyxl.drawing.text import (
    Paragraph,
    ParagraphProperties,
    CharacterProperties,
    Font as DrawFont,
)


# ==============================================================================
# HORIZON MONOCHROME + EMBER/GOLD PALETTE
# ==============================================================================
PALETTE = {
    "chaos":     "0F0F0F",
    "shoewax":   "2B2B2B",
    "thunder":   "4D4D4D",
    "dull":      "717171",
    "spanish":   "979797",
    "dust":      "BCBCBC",
    "cloud":     "DEDEDE",
    "input_bg":  "1B1B1B",
    "elev_sub":  "222222",
    "zebra_bg":  "242424",
    "grid_bg":   "141414",
    "grid_line": "292929",
    "hairline":  "383838",
    "border":    "4D4D4D",
    "root":      "270902",
    "choc":      "4A0D02",
    "copper":    "7E1902",
    "crimson":   "B52D02",
    "exub":      "D65505",
    "orange":    "F79E3A",
    "yellow":    "FDDF84",
}

FONT_FAMILY = "Arial"
HUD_FONT = "Courier New"

DAYS = [
    ("SUNDAY",    0, PALETTE["crimson"]),
    ("MONDAY",    1, PALETTE["exub"]),
    ("TUESDAY",   2, PALETTE["orange"]),
    ("WEDNESDAY", 3, PALETTE["yellow"]),
    ("THURSDAY",  4, PALETTE["exub"]),
    ("FRIDAY",    5, PALETTE["orange"]),
    ("SATURDAY",  6, PALETTE["yellow"]),
]

STRENGTH_ROWS = 8
CARDIO_ROWS = 8
LOG_START = 19
LOG_END = 98  # 80 historical / PR log rows

DEFAULT_MUSCLE_GROUPS = [
    "rest day", "chest", "back", "shoulders", "bicep", "tricep",
    "legs", "glutes", "core", "full body", "upper body", "lower body",
]

DEFAULT_CARDIO_TYPES = [
    "hiit", "walk", "outdoor walk", "run", "outdoor run",
    "treadmill", "rowing", "cycling", "stairmaster", "jump rope",
]

DEFAULT_EXERCISES = [
    "overhead press", "barbell high row", "incline bench press", "hammercurl",
    "planks", "russian twists", "oblique press", "sit ups",
    "hip thrusts", "rdl", "bulgarian split squat", "squats",
    "deadlift", "lat pulldown", "bench press", "bicep curls",
]

# Pre-populated sample week matching the reference workout template
SAMPLE_WEEK = {
    "SUNDAY": {
        "mg1": "rest day", "mg2": "", "cardio_sum": "",
        "strength": [],
        "cardio": [],
    },
    "MONDAY": {
        "mg1": "chest", "mg2": "bicep", "cardio_sum": "hiit",
        "strength": [
            (4, "overhead press", "40 lb", 12, ""),
            (4, "barbell high row", "35 lb", 15, ""),
            (4, "hammercurl", "30 lb", 12, ""),
        ],
        "cardio": [
            ("warm-up", "5 min", "3.5 speed"),
            ("sprint", "30 sec", "7 speed"),
            ("rest", "30 sec", ""),
            ("sprint", "1 min", "8 speed"),
            ("rest", "30 sec", ""),
            ("sprint", "1 min", "8 speed"),
            ("rest", "30 sec", ""),
            ("sprint", "1.5 min", "8 speed"),
        ],
    },
    "TUESDAY": {
        "mg1": "core", "mg2": "", "cardio_sum": "walk",
        "strength": [
            (2, "planks", "", "", "60 sec"),
            (3, "russian twists", "15 lb", 12, ""),
            (4, "oblique press", "70 lb", 10, ""),
            (4, "sit ups", "", 25, ""),
        ],
        "cardio": [
            ("walk", "30 min", "3 speed"),
        ],
    },
    "WEDNESDAY": {
        "mg1": "legs", "mg2": "glutes", "cardio_sum": "walk",
        "strength": [
            (4, "hip thrusts", "70 lb", 12, ""),
            (4, "rdl", "150 lb", 12, ""),
            (3, "bulgarian split squat", "15 lb", 10, ""),
        ],
        "cardio": [
            ("outdoor walk", "", "reach 10k steps"),
        ],
    },
    "THURSDAY": {
        "mg1": "core", "mg2": "", "cardio_sum": "rowing",
        "strength": [
            (2, "planks", "", "", "60 sec"),
            (3, "russian twists", "15 lb", 12, ""),
            (4, "oblique press", "70 lb", 10, ""),
            (4, "sit ups", "", 25, ""),
        ],
        "cardio": [
            ("rowing machine", "15 min", "3 weight"),
        ],
    },
    "FRIDAY": {
        "mg1": "legs", "mg2": "glutes", "cardio_sum": "walk",
        "strength": [
            (3, "hip thrusts", "80 lb", 10, ""),
            (3, "rdl", "160 lb", 10, ""),
            (3, "bulgarian split squat", "20 lb", 12, ""),
        ],
        "cardio": [
            ("treadmill", "30 mins", "2 incline, 3 speed"),
        ],
    },
    "SATURDAY": {
        "mg1": "chest", "mg2": "back", "cardio_sum": "run",
        "strength": [
            (4, "overhead press", "40 lb", 12, ""),
            (4, "barbell high row", "35 lb", 15, ""),
            (3, "incline bench press", "70 lb", 8, ""),
        ],
        "cardio": [
            ("outdoor run", "1 hour", ""),
        ],
    },
}

# Card grid placement on [01] WEEKLY PLANNER:
# 4 card slots horizontally, each 6 columns wide, separated by 1 spacer col.
# Slot 0: cols  2..7   (B..G)
# Slot 1: cols  9..14  (I..N)
# Slot 2: cols 16..21  (P..U)
# Slot 3: cols 23..28  (W..AB)
# Vertical blocks:
#   Top block:    rows  6..29 (24 rows) -> WEEK OVERVIEW, SUNDAY, MONDAY, TUESDAY
#   Bottom block: rows 31..54 (24 rows) -> WEDNESDAY, THURSDAY, FRIDAY, SATURDAY
DAY_CARD_POS = {
    "SUNDAY":    (6,  9),
    "MONDAY":    (6,  16),
    "TUESDAY":   (6,  23),
    "WEDNESDAY": (31, 2),
    "THURSDAY":  (31, 9),
    "FRIDAY":    (31, 16),
    "SATURDAY":  (31, 23),
}


# ==============================================================================
# UNIVERSAL CHECKBOX & STYLING HELPERS (HORIZON DESIGN SYSTEM)
# ==============================================================================
def is_checked(cell_ref):
    return f'OR({cell_ref}=TRUE,{cell_ref}=1,{cell_ref}="x",{cell_ref}="X",{cell_ref}="✓")'


@lru_cache(maxsize=None)
def side(color=PALETTE["border"], style="thin"):
    return Side(border_style=style, color=color)


@lru_cache(maxsize=None)
def box_border(color=PALETTE["border"], style="thin"):
    s = side(color, style)
    return Border(left=s, right=s, top=s, bottom=s)


@lru_cache(maxsize=None)
def row_border(left_c=None, right_c=None, top_c=None, bot_c=PALETTE["hairline"], bot_style="thin"):
    return Border(
        left=side(left_c) if left_c else None,
        right=side(right_c) if right_c else None,
        top=side(top_c) if top_c else None,
        bottom=side(bot_c, bot_style) if bot_c else None,
    )


@lru_cache(maxsize=None)
def fill(hex_color):
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


@lru_cache(maxsize=None)
def font(size=9.0, color=PALETTE["cloud"], bold=False, italic=False, strike=False, family=None):
    return Font(name=family or FONT_FAMILY, size=size, color=color, bold=bold, italic=italic, strike=strike)


def paint_canvas(ws, max_row, max_col, bg_color=PALETTE["chaos"]):
    ws.views.sheetView[0].showGridLines = False
    ws.views.sheetView[0].zoomScale = 100
    bg = fill(bg_color)
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            ws.cell(row=r, column=c).fill = bg


def style_range(
    ws, cell_range, bg=None, fg=None, sz=None, bold=None,
    italic=None, align=None, border=None, num_fmt=None, font_name=None,
):
    c_fill = fill(bg) if bg else None
    c_font = (
        font(
            size=sz if sz is not None else 9.0,
            color=fg if fg is not None else PALETTE["cloud"],
            bold=bold if bold is not None else False,
            italic=italic if italic is not None else False,
            family=font_name,
        )
        if any(x is not None for x in (fg, sz, bold, italic, font_name))
        else None
    )
    for row in ws[cell_range]:
        for cell in row:
            if c_fill is not None:
                cell.fill = c_fill
            if c_font is not None:
                cell.font = c_font
            if align:
                cell.alignment = align
            if border:
                cell.border = border
            if num_fmt:
                cell.number_format = num_fmt


def apply_cell_border_grid(ws, r1, c1, r2, c2, outer=PALETTE["thunder"], inner=PALETTE["hairline"], top_accent=None):
    """Apply clean grid borders inside a card: outer card border + hairline internal grid."""
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            top_s = side(top_accent, "medium") if (r == r1 and top_accent) else side(outer if r == r1 else inner)
            bot_s = side(outer if r == r2 else inner)
            lft_s = side(outer if c == c1 else inner)
            rgt_s = side(outer if c == c2 else inner)
            cell.border = Border(left=lft_s, right=rgt_s, top=top_s, bottom=bot_s)


def make_card_box(
    ws, top_row, left_col, bot_row, right_col,
    bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=None,
):
    bg_fill = fill(bg)
    edge = side(border_color, "thin")
    top_edge = side(top_accent if top_accent else border_color, "medium" if top_accent else "thin")
    for r in range(top_row, bot_row + 1):
        for c in range(left_col, right_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = bg_fill
            cell.border = Border(
                left=edge if c == left_col else None,
                right=edge if c == right_col else None,
                top=top_edge if r == top_row else None,
                bottom=edge if r == bot_row else None,
            )


def configure_page(ws, landscape=True, fit_height=1):
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_margins.left = 0.2
    ws.page_margins.right = 0.2
    ws.page_margins.top = 0.2
    ws.page_margins.bottom = 0.2


def protect_sheet(ws, unlocked_ranges=(), allow_filter=False):
    """Lock formula/layout cells and unlock only user-input ranges (no password)."""
    unlocked = Protection(locked=False)
    for rng in unlocked_ranges:
        for row in ws[rng]:
            for cell in row:
                cell.protection = unlocked
    ws.protection.sheet = True
    ws.protection.objects = True
    ws.protection.scenarios = True
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.autoFilter = not allow_filter
    ws.protection.sort = not allow_filter


def rich_text_props(color_hex, size_pt=8.5, bold=False, spc=0, font_name=None):
    cp = CharacterProperties(
        sz=int(size_pt * 100),
        b=bold,
        spc=spc,
        solidFill=color_hex,
        latin=DrawFont(typeface=font_name or FONT_FAMILY),
    )
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def style_chart_mono(
    chart, title_text=None, title_color=PALETTE["cloud"],
    show_legend=True, legend_pos="b", hide_x=False, hide_y=False,
):
    if title_text:
        chart.title = title_text
        if chart.title and chart.title.tx and chart.title.tx.rich:
            for p in chart.title.tx.rich.p:
                p.pPr = ParagraphProperties(
                    defRPr=CharacterProperties(sz=900, b=True, spc=50, solidFill=title_color, latin=DrawFont(typeface=HUD_FONT))
                )
                for r in p.r:
                    r.rPr = CharacterProperties(sz=900, b=True, spc=50, solidFill=title_color, latin=DrawFont(typeface=HUD_FONT))
    else:
        chart.title = None

    chart.graphical_properties = GraphicalProperties(
        solidFill=PALETTE["shoewax"],
        ln=LineProperties(solidFill=PALETTE["hairline"], w=4500),
    )
    if chart.plot_area is not None:
        chart.plot_area.graphicalProperties = GraphicalProperties(
            solidFill=PALETTE["shoewax"],
            ln=LineProperties(noFill=True),
        )

    if not show_legend:
        chart.legend = None
    elif chart.legend is not None:
        chart.legend.position = legend_pos
        chart.legend.txPr = rich_text_props(PALETTE["dust"], size_pt=7.5, bold=False)

    for ax_attr, hide_ax in (("x_axis", hide_x), ("y_axis", hide_y)):
        ax = getattr(chart, ax_attr, None)
        if ax is not None:
            if hide_ax:
                ax.delete = True
            else:
                ax.majorTickMark = "none"
                ax.minorTickMark = "none"
                ax.txPr = rich_text_props(PALETTE["spanish"], size_pt=7.5, bold=False)
                ax.graphicalProperties = GraphicalProperties(
                    ln=LineProperties(solidFill=PALETTE["hairline"], w=4000)
                )
                if ax.majorGridlines is not None:
                    ax.majorGridlines.spPr = GraphicalProperties(
                        ln=LineProperties(solidFill=PALETTE["grid_line"], w=2800)
                    )


def anchor_chart(ws, chart, c1, r1, c2, r2, pad_x=25000, pad_y=20000):
    anchor = TwoCellAnchor(
        _from=AnchorMarker(col=c1 - 1, colOff=pad_x, row=r1 - 1, rowOff=pad_y),
        to=AnchorMarker(col=c2, colOff=-pad_x, row=r2, rowOff=-pad_y),
    )
    ws.add_chart(chart, anchor)


def add_nav_bar(ws, active_tab, nav_spans):
    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 25
    for sheet_name, label, c1, c2 in nav_spans:
        if c2 > c1:
            ws.merge_cells(start_row=2, start_column=c1, end_row=2, end_column=c2)
        is_active = sheet_name == active_tab
        disp = f"▸ {label}" if is_active else label
        ws.cell(row=2, column=c1, value=f'=HYPERLINK("#\'{sheet_name}\'!A1","{disp}")')
        bg = PALETTE["shoewax"] if is_active else PALETTE["grid_bg"]
        fg = PALETTE["orange"] if is_active else PALETTE["dull"]
        bdr = Border(
            left=side(PALETTE["hairline"] if is_active else PALETTE["grid_line"]),
            right=side(PALETTE["hairline"] if is_active else PALETTE["grid_line"]),
            top=side(PALETTE["hairline"] if is_active else PALETTE["grid_line"]),
            bottom=side(PALETTE["exub"], "thick") if is_active else side(PALETTE["hairline"]),
        )
        rng = f"{get_column_letter(c1)}2:{get_column_letter(c2)}2"
        style_range(
            ws, rng, bg=bg, fg=fg, sz=8, bold=is_active,
            align=Alignment(horizontal="center", vertical="center"),
            border=bdr, font_name=HUD_FONT,
        )


def add_footer_guide(
    ws, row_idx, c1, c2,
    text="[GUIDE]  DARK WELLS = TYPE / PICK DROPDOWN   •   \"—\" = AUTO FORMULA   •   PR / DONE = ✓ / 1 / x   •   TODAY = Ctrl+;",
):
    ws.row_dimensions[row_idx].height = 16
    ws.merge_cells(start_row=row_idx, start_column=c1, end_row=row_idx, end_column=c2)
    ws.cell(row=row_idx, column=c1, value=text)
    rng = f"{get_column_letter(c1)}{row_idx}:{get_column_letter(c2)}{row_idx}"
    style_range(
        ws, rng, bg=PALETTE["chaos"], fg=PALETTE["dull"], sz=7.5, bold=False,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )


def add_tip(ws, cell_range, title, message):
    dv = DataValidation(allow_blank=True)
    dv.showInputMessage = True
    dv.promptTitle = title
    dv.prompt = message
    ws.add_data_validation(dv)
    dv.add(cell_range)


def add_dropdown(ws, sqref, formula1, title=None, prompt=None, allow_custom=False):
    dv = DataValidation(type="list", formula1=formula1, allow_blank=True)
    if allow_custom:
        dv.errorStyle = "information"
        dv.showErrorMessage = False
    if title or prompt:
        dv.showInputMessage = True
        dv.promptTitle = title or ""
        dv.prompt = prompt or ""
    ws.add_data_validation(dv)
    dv.add(sqref)
    return dv


def attach_check_ux(ws, cell_range, top_left_cell, checked_fill=PALETTE["yellow"], checked_fg=PALETTE["chaos"], font_sz=8.5):
    dv = DataValidation(type="list", formula1="=_Engine!$AA$2:$AA$2", allow_blank=True)
    dv.showDropDown = False
    dv.errorStyle = "information"
    dv.showErrorMessage = False
    dv.showInputMessage = True
    dv.promptTitle = "Mark PR / Done"
    dv.prompt = "Pick ✓ from dropdown, or type 1 or x (Del to clear)."
    ws.add_data_validation(dv)
    dv.add(cell_range)

    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(
            formula=[is_checked(top_left_cell)],
            stopIfTrue=True,
            fill=fill(checked_fill),
            font=font(font_sz, checked_fg, bold=True, family=HUD_FONT),
        ),
    )


def card_refs_for_day(day_name):
    """Return exact cell coordinates for a daily card on 'Weekly Planner'."""
    r0, c0 = DAY_CARD_POS[day_name]
    c_lbl_end = c0 + 1
    c_val_start = c0 + 2
    c_end = c0 + 5
    return {
        "r0": r0,
        "c0": c0,
        "date": f"{get_column_letter(c_val_start)}{r0 + 1}",
        "mg1": f"{get_column_letter(c_val_start)}{r0 + 2}",
        "mg2": f"{get_column_letter(c_val_start)}{r0 + 3}",
        "cardio_sum": f"{get_column_letter(c_val_start)}{r0 + 4}",
        "str_start": r0 + 6,
        "str_end": r0 + 6 + STRENGTH_ROWS - 1,
        "crd_start": r0 + 6 + STRENGTH_ROWS + 2,
        "crd_end": r0 + 6 + STRENGTH_ROWS + 2 + CARDIO_ROWS - 1,
        "sets_col": get_column_letter(c0),
        "ex_col": get_column_letter(c0 + 1),
        "wt_col": get_column_letter(c0 + 3),
        "rep_col": get_column_letter(c0 + 4),
        "tm_col": get_column_letter(c0 + 5),
        "crd_ex_col": get_column_letter(c0),
        "crd_tm_col": get_column_letter(c0 + 3),
        "crd_nt_col": get_column_letter(c0 + 4),
        "c_lbl_end": c_lbl_end,
        "c_val_start": c_val_start,
        "c_end": c_end,
    }


# ==============================================================================
# HIDDEN _ENGINE SHEET
# ==============================================================================
def build_engine_sheet(wb):
    ws = wb.create_sheet("_Engine")
    ws.sheet_state = "hidden"

    wp = "'Weekly Planner'!"
    headers = [
        "Day", "MuscleGroup1", "MuscleGroup2", "CardioType",
        "IsRestDay", "HasWorkout", "StrengthExercises", "Total Sets",
        "Cardio Entries", "EstVolume",
    ]
    for idx, h in enumerate(headers, start=1):
        ws.cell(row=1, column=idx, value=h)

    for idx, (day_name, _, _) in enumerate(DAYS, start=2):
        ref = card_refs_for_day(day_name)
        s1, s2 = ref["str_start"], ref["str_end"]
        c1, c2 = ref["crd_start"], ref["crd_end"]
        sc, ec, wc, rc = ref["sets_col"], ref["ex_col"], ref["wt_col"], ref["rep_col"]
        cec = ref["crd_ex_col"]

        mg1_ref = f"{wp}{ref['mg1']}"
        mg2_ref = f"{wp}{ref['mg2']}"
        cs_ref = f"{wp}{ref['cardio_sum']}"

        ws.cell(row=idx, column=1, value=day_name.title())
        ws.cell(row=idx, column=2, value=f'=IF({mg1_ref}="","",LOWER(TRIM({mg1_ref})))')
        ws.cell(row=idx, column=3, value=f'=IF({mg2_ref}="","",LOWER(TRIM({mg2_ref})))')
        ws.cell(row=idx, column=4, value=f'=IF({cs_ref}="","",LOWER(TRIM({cs_ref})))')
        ws.cell(row=idx, column=5, value=f'=IF(OR(B{idx}="rest day",B{idx}="rest"),1,0)')
        ws.cell(row=idx, column=7, value=f'=COUNTA({wp}{ec}{s1}:{ec}{s2})')
        ws.cell(row=idx, column=8, value=f'=SUM({wp}{sc}{s1}:{sc}{s2})')
        ws.cell(row=idx, column=9, value=f'=COUNTA({wp}{cec}{c1}:{cec}{c2})')
        ws.cell(
            row=idx, column=6,
            value=f'=IF(AND(E{idx}=0,OR(G{idx}>0,I{idx}>0,B{idx}<>"",D{idx}<>"")),1,0)',
        )

        # Parse numeric weight from either number (40) or text ("40 lb" / "40 kg")
        vol_terms = []
        for r_ex in range(s1, s2 + 1):
            w_ref = f"{wp}{wc}{r_ex}"
            s_ref = f"{wp}{sc}{r_ex}"
            rep_ref = f"{wp}{rc}{r_ex}"
            parsed_w = f'IF(ISNUMBER({w_ref}),{w_ref},IFERROR(VALUE(LEFT(TRIM({w_ref}),FIND(" ",TRIM({w_ref})&" ")-1)),0))'
            vol_terms.append(f'IF(AND(ISNUMBER({s_ref}),ISNUMBER({rep_ref})),{s_ref}*{rep_ref}*{parsed_w},0)')
        ws.cell(row=idx, column=10, value="=" + "+".join(vol_terms))

    # Weekly KPI summary (Cols L:M)
    ws["L1"], ws["M1"] = "Metric", "Value"
    ws["L2"], ws["M2"] = "WorkoutDays", "=SUM(F2:F8)"
    ws["L3"], ws["M3"] = "RestDays", "=SUM(E2:E8)"
    ws["L4"], ws["M4"] = "StrengthExercises", "=SUM(G2:G8)"
    ws["L5"], ws["M5"] = "TotalSets", "=SUM(H2:H8)"
    ws["L6"], ws["M6"] = "CardioEntries", "=SUM(I2:I8)"
    ws["L7"], ws["M7"] = "TotalVolume", "=SUM(J2:J8)"

    # Split breakdown for Doughnut chart (Cols O:P)
    ws["O1"], ws["P1"] = "Focus", "Days"
    focus_groups = [
        ("Chest / Back", 'COUNTIF(B2:B8,"chest")+COUNTIF(B2:B8,"back")+COUNTIF(C2:C8,"chest")+COUNTIF(C2:C8,"back")'),
        ("Legs / Glutes", 'COUNTIF(B2:B8,"legs")+COUNTIF(B2:B8,"glutes")+COUNTIF(C2:C8,"legs")+COUNTIF(C2:C8,"glutes")'),
        ("Core", 'COUNTIF(B2:B8,"core")+COUNTIF(C2:C8,"core")'),
        ("Arms / Shoulders", 'COUNTIF(B2:B8,"bicep")+COUNTIF(B2:B8,"tricep")+COUNTIF(B2:B8,"shoulders")+COUNTIF(C2:C8,"bicep")+COUNTIF(C2:C8,"tricep")+COUNTIF(C2:C8,"shoulders")'),
        ("Rest / Recovery", "M3"),
    ]
    for i, (lbl, fml) in enumerate(focus_groups, start=2):
        ws.cell(row=i, column=15, value=lbl)
        ws.cell(row=i, column=16, value=f"={fml}")

    # Dropdown helpers (Cols AA:AC)
    ws["AA1"], ws["AA2"] = "Check", "✓"
    ws["AB1"], ws["AB2"], ws["AB3"] = "Units", "lb", "kg"
    protect_sheet(ws)


# ==============================================================================
# TAB 1: [01] WEEKLY PLANNER — 2x4 CARD GRID IN HORIZON DARK THEME
# ==============================================================================
def build_week_overview_card(ws):
    r0, c0 = 6, 2
    c_end = c0 + 5

    # Header (Row 6)
    ws.merge_cells(start_row=r0, start_column=c0, end_row=r0, end_column=c_end)
    ws.cell(row=r0, column=c0, value="[ WEEK OVERVIEW ]")
    style_range(
        ws, f"{get_column_letter(c0)}{r0}:{get_column_letter(c_end)}{r0}",
        bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"),
        font_name=HUD_FONT,
    )

    # 7 days x 3 rows = rows 7..27
    for idx, (day_name, _, accent_c) in enumerate(DAYS):
        dr = r0 + 1 + idx * 3
        dref = card_refs_for_day(day_name)

        # Day Badge (Cols 0..1 across 3 rows)
        ws.merge_cells(start_row=dr, start_column=c0, end_row=dr + 2, end_column=c0 + 1)
        ws.cell(row=dr, column=c0, value=day_name)
        style_range(
            ws, f"{get_column_letter(c0)}{dr}:{get_column_letter(c0+1)}{dr+2}",
            bg=PALETTE["elev_sub"], fg=accent_c, sz=8, bold=True,
            align=Alignment(horizontal="center", vertical="center"),
            font_name=HUD_FONT,
        )

        # MUSCLE GROUPS label (Col 2 across 2 rows)
        ws.merge_cells(start_row=dr, start_column=c0 + 2, end_row=dr + 1, end_column=c0 + 2)
        ws.cell(row=dr, column=c0 + 2, value="MUSCLE GROUPS")
        style_range(
            ws, f"{get_column_letter(c0+2)}{dr}:{get_column_letter(c0+2)}{dr+1}",
            bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True,
            align=Alignment(horizontal="center", vertical="center"),
            font_name=HUD_FONT,
        )

        # Auto-synced Muscle Groups 1 & 2 (Cols 3..5)
        ws.merge_cells(start_row=dr, start_column=c0 + 3, end_row=dr, end_column=c_end)
        ws.merge_cells(start_row=dr + 1, start_column=c0 + 3, end_row=dr + 1, end_column=c_end)
        ws.cell(row=dr, column=c0 + 3, value=f'=IF({dref["mg1"]}="","—",{dref["mg1"]})')
        ws.cell(row=dr + 1, column=c0 + 3, value=f'=IF({dref["mg2"]}="","",{dref["mg2"]})')
        style_range(
            ws, f"{get_column_letter(c0+3)}{dr}:{get_column_letter(c_end)}{dr+1}",
            bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=False,
            align=Alignment(horizontal="center", vertical="center"),
        )

        # CARDIO label + Auto-synced Cardio summary (Row dr+2)
        ws.cell(row=dr + 2, column=c0 + 2, value="CARDIO")
        style_range(
            ws, f"{get_column_letter(c0+2)}{dr+2}:{get_column_letter(c0+2)}{dr+2}",
            bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True,
            align=Alignment(horizontal="center", vertical="center"),
            font_name=HUD_FONT,
        )
        ws.merge_cells(start_row=dr + 2, start_column=c0 + 3, end_row=dr + 2, end_column=c_end)
        ws.cell(row=dr + 2, column=c0 + 3, value=f'=IF({dref["cardio_sum"]}="","—",{dref["cardio_sum"]})')
        style_range(
            ws, f"{get_column_letter(c0+3)}{dr+2}:{get_column_letter(c_end)}{dr+2}",
            bg=PALETTE["zebra_bg"], fg=PALETTE["dust"], sz=8.5, bold=False,
            align=Alignment(horizontal="center", vertical="center"),
        )

        # Highlight "rest day" subtly
        ws.conditional_formatting.add(
            f"{get_column_letter(c0+3)}{dr}:{get_column_letter(c_end)}{dr}",
            CellIsRule(operator="equal", formula=['"rest day"'], stopIfTrue=True,
                       font=font(8.5, PALETTE["dull"], italic=True)),
        )

    # Bottom 2 rows (Rows 28..29) inside Week Overview card: Live Weekly Pulse
    ws.merge_cells(start_row=r0 + 22, start_column=c0, end_row=r0 + 22, end_column=c_end)
    ws.cell(row=r0 + 22, column=c0, value="[ WEEKLY PULSE ]")
    style_range(
        ws, f"{get_column_letter(c0)}{r0+22}:{get_column_letter(c_end)}{r0+22}",
        bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=7.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )

    ws.merge_cells(start_row=r0 + 23, start_column=c0, end_row=r0 + 23, end_column=c_end)
    ws.cell(
        row=r0 + 23, column=c0,
        value='="ACTIVE: "&_Engine!M2&"/7d  •  SETS: "&_Engine!M5&"  •  CARDIO: "&_Engine!M6',
    )
    style_range(
        ws, f"{get_column_letter(c0)}{r0+23}:{get_column_letter(c_end)}{r0+23}",
        bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=8, bold=True,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )

    apply_cell_border_grid(ws, r0, c0, r0 + 23, c_end, outer=PALETTE["thunder"], inner=PALETTE["hairline"], top_accent=PALETTE["exub"])


def build_day_card(ws, day_name, day_offset, accent_c):
    r0, c0 = DAY_CARD_POS[day_name]
    c1 = c0 + 1
    c2 = c0 + 2
    c3 = c0 + 3
    c4 = c0 + 4
    c5 = c0 + 5
    sample = SAMPLE_WEEK[day_name]

    # Row 0: Day Title
    ws.merge_cells(start_row=r0, start_column=c0, end_row=r0, end_column=c5)
    ws.cell(row=r0, column=c0, value=f"[ {day_name} ]")
    style_range(
        ws, f"{get_column_letter(c0)}{r0}:{get_column_letter(c5)}{r0}",
        bg=PALETTE["elev_sub"], fg=accent_c, sz=8.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"),
        font_name=HUD_FONT,
    )

    # Row 1: DATE
    ws.merge_cells(start_row=r0 + 1, start_column=c0, end_row=r0 + 1, end_column=c1)
    ws.merge_cells(start_row=r0 + 1, start_column=c2, end_row=r0 + 1, end_column=c5)
    ws.cell(row=r0 + 1, column=c0, value="DATE")
    ws.cell(row=r0 + 1, column=c2, value=f"=$K$4+{day_offset}")
    style_range(
        ws, f"{get_column_letter(c0)}{r0+1}:{get_column_letter(c1)}{r0+1}",
        bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )
    style_range(
        ws, f"{get_column_letter(c2)}{r0+1}:{get_column_letter(c5)}{r0+1}",
        bg=PALETTE["input_bg"], fg=PALETTE["dust"], sz=8, bold=True,
        align=Alignment(horizontal="center", vertical="center"),
        num_fmt="mmm dd, yyyy", font_name=HUD_FONT,
    )

    # Rows 2..3: MUSCLE GROUPS (2 lines)
    ws.merge_cells(start_row=r0 + 2, start_column=c0, end_row=r0 + 3, end_column=c1)
    ws.merge_cells(start_row=r0 + 2, start_column=c2, end_row=r0 + 2, end_column=c5)
    ws.merge_cells(start_row=r0 + 3, start_column=c2, end_row=r0 + 3, end_column=c5)
    ws.cell(row=r0 + 2, column=c0, value="MUSCLE GROUPS")
    ws.cell(row=r0 + 2, column=c2, value=sample["mg1"] or None)
    ws.cell(row=r0 + 3, column=c2, value=sample["mg2"] or None)
    style_range(
        ws, f"{get_column_letter(c0)}{r0+2}:{get_column_letter(c1)}{r0+3}",
        bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )
    style_range(
        ws, f"{get_column_letter(c2)}{r0+2}:{get_column_letter(c5)}{r0+3}",
        bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=8.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"),
    )
    ws.conditional_formatting.add(
        f"{get_column_letter(c2)}{r0+2}:{get_column_letter(c5)}{r0+2}",
        CellIsRule(operator="equal", formula=['"rest day"'], stopIfTrue=True,
                   font=font(8.5, PALETTE["dull"], italic=True)),
    )

    # Row 4: CARDIO summary
    ws.merge_cells(start_row=r0 + 4, start_column=c0, end_row=r0 + 4, end_column=c1)
    ws.merge_cells(start_row=r0 + 4, start_column=c2, end_row=r0 + 4, end_column=c5)
    ws.cell(row=r0 + 4, column=c0, value="CARDIO")
    ws.cell(row=r0 + 4, column=c2, value=sample["cardio_sum"] or None)
    style_range(
        ws, f"{get_column_letter(c0)}{r0+4}:{get_column_letter(c1)}{r0+4}",
        bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )
    style_range(
        ws, f"{get_column_letter(c2)}{r0+4}:{get_column_letter(c5)}{r0+4}",
        bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"),
    )

    # Row 5: Strength Table Header
    r_sh = r0 + 5
    ws.cell(row=r_sh, column=c0, value="SETS")
    ws.merge_cells(start_row=r_sh, start_column=c1, end_row=r_sh, end_column=c2)
    ws.cell(row=r_sh, column=c1, value="EXERCISE")
    ws.cell(row=r_sh, column=c3, value="WEIGHT")
    ws.cell(row=r_sh, column=c4, value="REPS")
    ws.cell(row=r_sh, column=c5, value="TIME")
    style_range(
        ws, f"{get_column_letter(c0)}{r_sh}:{get_column_letter(c5)}{r_sh}",
        bg=PALETTE["elev_sub"], fg=accent_c, sz=7.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )

    # Rows 6..13: 8 Strength Exercise Rows
    str_start = r0 + 6
    for i in range(STRENGTH_ROWS):
        r = str_start + i
        bg_r = PALETTE["input_bg"] if i % 2 == 0 else PALETTE["zebra_bg"]
        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)

        if i < len(sample["strength"]):
            sets_v, ex_v, wt_v, rep_v, tm_v = sample["strength"][i]
            ws.cell(row=r, column=c0, value=sets_v)
            ws.cell(row=r, column=c1, value=ex_v)
            ws.cell(row=r, column=c3, value=wt_v or None)
            ws.cell(row=r, column=c4, value=rep_v if rep_v != "" else None)
            ws.cell(row=r, column=c5, value=tm_v or None)

        style_range(
            ws, f"{get_column_letter(c0)}{r}:{get_column_letter(c0)}{r}",
            bg=bg_r, fg=PALETTE["orange"], sz=8.5, bold=True,
            align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
        )
        style_range(
            ws, f"{get_column_letter(c1)}{r}:{get_column_letter(c2)}{r}",
            bg=bg_r, fg=PALETTE["cloud"], sz=8.5, bold=False,
            align=Alignment(horizontal="center", vertical="center"),
        )
        style_range(
            ws, f"{get_column_letter(c3)}{r}:{get_column_letter(c5)}{r}",
            bg=bg_r, fg=PALETTE["dust"], sz=8.5, bold=False,
            align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
        )

    # Row 14: CARDIO Section Banner
    r_cb = str_start + STRENGTH_ROWS
    ws.merge_cells(start_row=r_cb, start_column=c0, end_row=r_cb, end_column=c5)
    ws.cell(row=r_cb, column=c0, value="CARDIO")
    style_range(
        ws, f"{get_column_letter(c0)}{r_cb}:{get_column_letter(c5)}{r_cb}",
        bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=7.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )

    # Row 15: Cardio Table Header
    r_ch = r_cb + 1
    ws.merge_cells(start_row=r_ch, start_column=c0, end_row=r_ch, end_column=c2)
    ws.cell(row=r_ch, column=c0, value="EXERCISE")
    ws.cell(row=r_ch, column=c3, value="TIME")
    ws.merge_cells(start_row=r_ch, start_column=c4, end_row=r_ch, end_column=c5)
    ws.cell(row=r_ch, column=c4, value="NOTES")
    style_range(
        ws, f"{get_column_letter(c0)}{r_ch}:{get_column_letter(c5)}{r_ch}",
        bg=PALETTE["elev_sub"], fg=accent_c, sz=7.5, bold=True,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )

    # Rows 16..23: 8 Cardio Rows
    crd_start = r_ch + 1
    for i in range(CARDIO_ROWS):
        r = crd_start + i
        bg_r = PALETTE["input_bg"] if i % 2 == 0 else PALETTE["zebra_bg"]
        ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c2)
        ws.merge_cells(start_row=r, start_column=c4, end_row=r, end_column=c5)

        if i < len(sample["cardio"]):
            ex_v, tm_v, nt_v = sample["cardio"][i]
            ws.cell(row=r, column=c0, value=ex_v)
            ws.cell(row=r, column=c3, value=tm_v or None)
            ws.cell(row=r, column=c4, value=nt_v or None)

        style_range(
            ws, f"{get_column_letter(c0)}{r}:{get_column_letter(c2)}{r}",
            bg=bg_r, fg=PALETTE["cloud"], sz=8.5, bold=False,
            align=Alignment(horizontal="center", vertical="center"),
        )
        style_range(
            ws, f"{get_column_letter(c3)}{r}:{get_column_letter(c3)}{r}",
            bg=bg_r, fg=PALETTE["orange"], sz=8.5, bold=False,
            align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
        )
        style_range(
            ws, f"{get_column_letter(c4)}{r}:{get_column_letter(c5)}{r}",
            bg=bg_r, fg=PALETTE["spanish"], sz=8, bold=False,
            align=Alignment(horizontal="center", vertical="center"),
        )

    apply_cell_border_grid(ws, r0, c0, r0 + 23, c5, outer=PALETTE["thunder"], inner=PALETTE["hairline"], top_accent=accent_c)

    # Custom-allowed dropdowns & helpful tooltips
    mg_rng = f"{get_column_letter(c2)}{r0+2}:{get_column_letter(c2)}{r0+3}"
    add_dropdown(ws, mg_rng, "='Library & Setup'!$B$8:$B$23",
                 "Muscle Group", "Pick a muscle group from [03] LIBRARY & SETUP or type your own.", allow_custom=True)
    add_dropdown(ws, f"{get_column_letter(c2)}{r0+4}", "='Library & Setup'!$D$8:$D$23",
                 "Cardio Focus", "Pick a cardio focus or type your own.", allow_custom=True)
    add_dropdown(ws, f"{get_column_letter(c1)}{str_start}:{get_column_letter(c1)}{str_start+STRENGTH_ROWS-1}",
                 "='Library & Setup'!$C$8:$C$23", "Exercise", "Pick from library or type any exercise.", allow_custom=True)
    add_dropdown(ws, f"{get_column_letter(c0)}{crd_start}:{get_column_letter(c0)}{crd_start+CARDIO_ROWS-1}",
                 "='Library & Setup'!$D$8:$D$23", "Cardio Exercise", "Pick from library or type any cardio activity.", allow_custom=True)

    return [
        f"{get_column_letter(c2)}{r0+1}:{get_column_letter(c5)}{r0+4}",
        f"{get_column_letter(c0)}{str_start}:{get_column_letter(c5)}{str_start+STRENGTH_ROWS-1}",
        f"{get_column_letter(c0)}{crd_start}:{get_column_letter(c5)}{crd_start+CARDIO_ROWS-1}",
    ]


def build_weekly_planner_tab(wb, nav_spans):
    ws = wb.create_sheet("Weekly Planner", 0)
    configure_page(ws, landscape=True, fit_height=1)
    paint_canvas(ws, 57, 29)

    # 4 card slots x 6 cols + 3 spacer cols + 2 outer margins = 29 cols (A..AC)
    ws.column_dimensions["A"].width = 2.0
    ws.column_dimensions["AC"].width = 2.0
    for sp_col in ("H", "O", "V"):
        ws.column_dimensions[sp_col].width = 1.8

    slot_widths = [6.0, 6.5, 13.5, 8.5, 6.5, 8.0]  # 49.0 per card
    for slot_start in (2, 9, 16, 23):
        for offset, w in enumerate(slot_widths):
            ws.column_dimensions[get_column_letter(slot_start + offset)].width = w

    add_nav_bar(ws, "Weekly Planner", nav_spans)
    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 26

    # Top Title & Week Controls Banner (Row 4, B4:AB4)
    make_card_box(ws, 4, 2, 4, 28, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B4:H4")
    ws["B4"] = "HORIZON FITNESS  //  WORKOUT PLANNER"
    style_range(ws, "B4:H4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)

    ws.merge_cells("I4:J4")
    ws["I4"] = "WEEK OF:"
    style_range(ws, "I4:J4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True,
                align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)

    ws.merge_cells("K4:M4")
    ws["K4"] = "=TODAY()-WEEKDAY(TODAY())+1"
    style_range(ws, "K4:M4", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["exub"]), num_fmt="yyyy-mm-dd", font_name=HUD_FONT)
    add_tip(ws, "K4:M4", "Week Start Date", "Defaults to this Sunday. Type any date (YYYY-MM-DD) to shift all 7 day dates automatically.")

    ws.merge_cells("N4:U4")
    ws["N4"] = '="WORKOUT DAYS: "&_Engine!M2&"/7   •   REST DAYS: "&_Engine!M3&"   •   STRENGTH EXERCISES: "&_Engine!M4'
    style_range(ws, "N4:U4", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True,
                align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)

    ws.merge_cells("V4:AB4")
    ws["V4"] = '="TOTAL SETS: "&_Engine!M5&"   •   CARDIO SESSIONS: "&_Engine!M6'
    style_range(ws, "V4:AB4", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    ws.row_dimensions[5].height = 7
    for r in range(6, 30):
        ws.row_dimensions[r].height = 17.5
    ws.row_dimensions[30].height = 8
    for r in range(31, 55):
        ws.row_dimensions[r].height = 17.5
    ws.row_dimensions[55].height = 6

    build_week_overview_card(ws)
    unlocked = ["K4:M4"]
    for day_name, day_offset, accent_c in DAYS:
        unlocked.extend(build_day_card(ws, day_name, day_offset, accent_c))

    add_footer_guide(
        ws, 56, 2, 28,
        "[GUIDE]  DARK WELLS = TYPE / PICK DROPDOWN   •   WEEK OVERVIEW AUTO-SYNCS FROM DAILY CARDS   •   CHANGE 'WEEK OF' DATE TO SHIFT ALL DAYS",
    )
    protect_sheet(ws, unlocked_ranges=unlocked, allow_filter=False)


# ==============================================================================
# TAB 2: [02] LOG & ANALYTICS — WEEKLY METRICS, CHARTS & 80-ROW PR LOG
# ==============================================================================
def build_analytics_log_tab(wb, nav_spans):
    ws = wb.create_sheet("Log & Analytics")
    configure_page(ws, landscape=True, fit_height=0)
    ws.print_title_rows = "18:18"
    paint_canvas(ws, LOG_END + 3, 12)

    col_widths = {
        "A": 2.0,
        "B": 11.5,   # DATE
        "C": 11.0,   # DAY
        "D": 14.5,   # MUSCLE GROUP
        "E": 22.0,   # EXERCISE
        "F": 8.0,    # SETS
        "G": 10.5,   # WEIGHT
        "H": 8.0,    # REPS
        "I": 10.5,   # TIME / DIST
        "J": 7.5,    # PR ✓
        "K": 30.5,   # NOTES
        "L": 2.0,
    }
    for c_let, w in col_widths.items():
        ws.column_dimensions[c_let].width = w

    add_nav_bar(ws, "Log & Analytics", nav_spans)
    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B4:H4")
    ws["B4"] = "HORIZON FITNESS  //  WEEKLY ANALYTICS & PERSONAL RECORD LOG"
    style_range(ws, "B4:H4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.merge_cells("I4:K4")
    ws["I4"] = '="EST. WEEKLY VOLUME: "&TEXT(_Engine!M7,"#,##0")&" "&\'Library & Setup\'!$J$9'
    style_range(ws, "I4:K4", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    ws.row_dimensions[5].height = 7
    for r in range(6, 17):
        ws.row_dimensions[r].height = 19.0
    ws.row_dimensions[17].height = 7

    # Card 1 (B6:D16): Weekly KPI Summary
    make_card_box(ws, 6, 2, 16, 4, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B6:D6")
    ws["B6"] = "[ WEEKLY SNAPSHOT ]"
    style_range(ws, "B6:D6", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    ws.merge_cells("B7:D7")
    ws["B7"] = "=_Engine!M2/7"
    style_range(ws, "B7:D7", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=14, bold=True,
                align=Alignment(horizontal="center", vertical="center"), num_fmt="0%", font_name=HUD_FONT)

    ws.merge_cells("B8:D8")
    ws["B8"] = '=REPT("■",_Engine!M2)&REPT("□",7-_Engine!M2)&"  ACTIVE"'
    style_range(ws, "B8:D8", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    kpis = [
        (9,  "WORKOUT DAYS",   "=_Engine!M2", "#,##0", PALETTE["cloud"]),
        (10, "REST DAYS",      "=_Engine!M3", "#,##0", PALETTE["dust"]),
        (11, "EXERCISES",      "=_Engine!M4", "#,##0", PALETTE["orange"]),
        (12, "TOTAL SETS",     "=_Engine!M5", "#,##0", PALETTE["yellow"]),
        (13, "CARDIO ENTRIES", "=_Engine!M6", "#,##0", PALETTE["orange"]),
        (14, "EST. VOLUME",    "=_Engine!M7", "#,##0", PALETTE["cloud"]),
        (15, "LOGGED ENTRIES", f'=COUNTA(E{LOG_START}:E{LOG_END})', "#,##0", PALETTE["dust"]),
        (16, "PERSONAL RECS",  f'=SUMPRODUCT(--((J{LOG_START}:J{LOG_END}=TRUE)+(J{LOG_START}:J{LOG_END}=1)+(J{LOG_START}:J{LOG_END}="x")+(J{LOG_START}:J{LOG_END}="X")+(J{LOG_START}:J{LOG_END}="✓")>0))', "#,##0", PALETTE["yellow"]),
    ]
    for r, lbl, fml, fmt, fg_c in kpis:
        ws.merge_cells(f"B{r}:C{r}")
        ws.cell(row=r, column=2, value=lbl)
        ws.cell(row=r, column=4, value=fml)
        bot_c = PALETTE["thunder"] if r == 16 else PALETTE["hairline"]
        style_range(ws, f"B{r}:C{r}", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"D{r}:D{r}", bg=PALETTE["shoewax"], fg=fg_c, sz=9, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt=fmt, font_name=HUD_FONT)

    # Card 2 (E6:H16): Bar Chart — Sets & Cardio per Day
    make_card_box(ws, 6, 5, 16, 8, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells("E6:H6")
    ws["E6"] = "[ WEEKLY SETS & CARDIO BY DAY ]"
    style_range(ws, "E6:H6", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.gapWidth = 55
    bar.add_data(Reference(ws.parent["_Engine"], min_col=8, min_row=1, max_row=8), titles_from_data=True)
    bar.add_data(Reference(ws.parent["_Engine"], min_col=9, min_row=1, max_row=8), titles_from_data=True)
    bar.set_categories(Reference(ws.parent["_Engine"], min_col=1, min_row=2, max_row=8))
    style_chart_mono(bar, title_text=None, show_legend=True, legend_pos="b")
    if len(bar.series) >= 2:
        bar.series[0].graphicalProperties.solidFill = PALETTE["exub"]
        bar.series[0].graphicalProperties.line.noFill = True
        bar.series[1].graphicalProperties.solidFill = PALETTE["yellow"]
        bar.series[1].graphicalProperties.line.noFill = True
    anchor_chart(ws, bar, 5, 7, 8, 16)

    # Card 3 (I6:K16): Doughnut Chart — Muscle Split Breakdown
    make_card_box(ws, 6, 9, 16, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["yellow"])
    ws.merge_cells("I6:K6")
    ws["I6"] = "[ WEEKLY FOCUS BREAKDOWN ]"
    style_range(ws, "I6:K6", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["yellow"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    don = DoughnutChart()
    don.holeSize = 55
    don.add_data(Reference(ws.parent["_Engine"], min_col=16, min_row=1, max_row=6), titles_from_data=True)
    don.set_categories(Reference(ws.parent["_Engine"], min_col=15, min_row=2, max_row=6))
    style_chart_mono(don, title_text=None, show_legend=True, legend_pos="b")
    slice_colors = [PALETTE["exub"], PALETTE["orange"], PALETTE["copper"], PALETTE["crimson"], PALETTE["thunder"]]
    for idx, sc in enumerate(slice_colors):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = sc
        pt.graphicalProperties.line.solidFill = PALETTE["shoewax"]
        pt.graphicalProperties.line.width = 18000
        don.series[0].dPt.append(pt)
    don.series[0].dLbls = DataLabelList()
    don.series[0].dLbls.showPercent = True
    don.series[0].dLbls.showCatName = False
    don.series[0].dLbls.showSerName = False
    don.series[0].dLbls.showVal = False
    don.series[0].dLbls.showLegendKey = False
    don.series[0].dLbls.txPr = rich_text_props(PALETTE["cloud"], size_pt=7.5, bold=True)
    dark_lbl = DataLabel(idx=1, showPercent=True, showVal=False, showCatName=False, showSerName=False, showLegendKey=False)
    dark_lbl.txPr = rich_text_props(PALETTE["chaos"], size_pt=7.5, bold=True)
    don.series[0].dLbls.dLbl = [dark_lbl]
    anchor_chart(ws, don, 9, 7, 11, 16)

    # Historical / PR Workout Log Table (B18:K98)
    ws.row_dimensions[18].height = 23
    log_headers = [
        (2, "DATE"), (3, "DAY"), (4, "MUSCLE GROUP"), (5, "EXERCISE"),
        (6, "SETS"), (7, "WEIGHT"), (8, "REPS"), (9, "TIME / DIST"),
        (10, "PR ✓"), (11, "NOTES"),
    ]
    hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]),
                     top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))
    for col_i, h_txt in log_headers:
        c = ws.cell(row=18, column=col_i, value=h_txt)
        c.fill = fill(PALETTE["elev_sub"])
        c.font = font(8, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = hdr_bdr

    ws.auto_filter.ref = f"B18:K{LOG_END}"

    for r in range(LOG_START, LOG_END + 1):
        ws.row_dimensions[r].height = 19.5
        is_even = (r - LOG_START) % 2 == 0
        inp_bg = PALETTE["input_bg"] if is_even else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if r == LOG_END else PALETTE["hairline"]

        ws.cell(row=r, column=3, value=f'=IF(B{r}="","",UPPER(TEXT(B{r},"ddd")))')

        for col_i in range(2, 12):
            cell = ws.cell(row=r, column=col_i)
            if col_i == 3:
                c_bg = PALETTE["shoewax"] if is_even else PALETTE["elev_sub"]
            elif col_i == 10:
                c_bg = PALETTE["chaos"]
            else:
                c_bg = inp_bg
            cell.fill = fill(c_bg)

            is_hud = col_i in (2, 3, 6, 7, 8, 9, 10)
            ah = "left" if col_i in (5, 11) else "center"
            cell.font = font(
                8.5 if col_i not in (5, 11) else 9,
                PALETTE["orange"] if col_i == 3 else PALETTE["cloud"],
                bold=(col_i in (3, 6, 10)),
                family=HUD_FONT if is_hud else FONT_FAMILY,
            )
            cell.alignment = Alignment(horizontal=ah, vertical="center", indent=1 if ah == "left" else 0)
            cell.border = row_border(
                left_c=PALETTE["thunder"] if col_i == 2 else (PALETTE["hairline"] if col_i == 3 else None),
                right_c=PALETTE["thunder"] if col_i == 11 else None,
                bot_c=bot_c,
            )
        ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"

    add_dropdown(ws, f"D{LOG_START}:D{LOG_END}", "='Library & Setup'!$B$8:$B$23",
                 "Muscle Group", "Pick a muscle group or type your own.", allow_custom=True)
    add_dropdown(ws, f"E{LOG_START}:E{LOG_END}", "='Library & Setup'!$C$8:$C$23",
                 "Exercise", "Pick from library or type any strength/cardio exercise.", allow_custom=True)
    attach_check_ux(ws, f"J{LOG_START}:J{LOG_END}", f"J{LOG_START}", PALETTE["yellow"], PALETTE["chaos"], 8.5)
    add_tip(ws, f"B{LOG_START}:B{LOG_END}", "Workout Date", "Type YYYY-MM-DD (or Ctrl+; for Today). Day auto-calculates in Col C.")

    add_footer_guide(
        ws, LOG_END + 1, 2, 11,
        "[GUIDE]  LOG WORKOUTS & PRs BELOW   •   CHARTS SYNC LIVE FROM [01] WEEKLY PLANNER   •   PR COLUMN = ✓ / 1 / x",
    )
    protect_sheet(
        ws,
        unlocked_ranges=(f"B{LOG_START}:B{LOG_END}", f"D{LOG_START}:K{LOG_END}"),
        allow_filter=True,
    )


# ==============================================================================
# TAB 3: [03] LIBRARY & SETUP — EDITABLE LISTS, SETTINGS & GUIDE
# ==============================================================================
def build_library_setup_tab(wb, nav_spans):
    ws = wb.create_sheet("Library & Setup")
    configure_page(ws, landscape=True, fit_height=1)
    paint_canvas(ws, 42, 12)

    col_widths = {
        "A": 2.0,
        "B": 17.5,  # MUSCLE GROUPS
        "C": 23.0,  # STRENGTH EXERCISES
        "D": 17.5,  # CARDIO TYPES
        "E": 2.5,
        "F": 17.0,  # SHORTCUT KEY
        "G": 24.0,  # SHORTCUT DESCRIPTION
        "H": 2.5,
        "I": 20.0,  # SETTINGS / GUIDE
        "J": 16.0,
        "K": 18.5,
        "L": 2.0,
    }
    for c_let, w in col_widths.items():
        ws.column_dimensions[c_let].width = w

    add_nav_bar(ws, "Library & Setup", nav_spans)
    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["yellow"])
    ws.merge_cells("B4:K4")
    ws["B4"] = "HORIZON FITNESS  //  EXERCISE LIBRARY, PREFERENCES & QUICK GUIDE"
    style_range(ws, "B4:K4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.row_dimensions[5].height = 7

    for r in range(6, 40):
        ws.row_dimensions[r].height = 18.5

    # [01] EDITABLE DROPDOWN LIBRARIES (B6:D24)
    make_card_box(ws, 6, 2, 24, 4, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B6:D6")
    ws["B6"] = "[01] EDITABLE DROPDOWN LIBRARIES"
    style_range(ws, "B6:D6", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    ws["B7"], ws["C7"], ws["D7"] = "MUSCLE GROUPS", "STRENGTH EXERCISES", "CARDIO TYPES"
    style_range(ws, "B7:D7", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    for idx in range(16):
        r = 8 + idx
        bg_l = PALETTE["input_bg"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        if idx < len(DEFAULT_MUSCLE_GROUPS):
            ws.cell(row=r, column=2, value=DEFAULT_MUSCLE_GROUPS[idx])
        if idx < len(DEFAULT_EXERCISES):
            ws.cell(row=r, column=3, value=DEFAULT_EXERCISES[idx])
        if idx < len(DEFAULT_CARDIO_TYPES):
            ws.cell(row=r, column=4, value=DEFAULT_CARDIO_TYPES[idx])

        style_range(ws, f"B{r}:D{r}", bg=bg_l, fg=PALETTE["cloud"], sz=8.5,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]))
        ws.cell(row=r, column=4).border = row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"])

    ws.merge_cells("B24:D24")
    ws["B24"] = "Edit B8:D23 to customize dropdowns, or type custom items directly on [01]."
    style_range(ws, "B24:D24", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, italic=True,
                align=Alignment(horizontal="center", vertical="center", wrap_text=True),
                border=box_border(PALETTE["thunder"]))

    # [02] WEEKLY VOLUME BY DAY (B27:D36)
    make_card_box(ws, 27, 2, 36, 4, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells("B27:D27")
    ws["B27"] = "[02] WEEKLY DAY-BY-DAY SUMMARY"
    style_range(ws, "B27:D27", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    ws["B28"], ws["C28"], ws["D28"] = "DAY", "SETS", "EST. VOLUME"
    style_range(ws, "B28:D28", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    for idx, (day_name, _, accent_c) in enumerate(DAYS):
        r = 29 + idx
        eng_r = 2 + idx
        bg_s = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        ws.cell(row=r, column=2, value=day_name)
        ws.cell(row=r, column=3, value=f"=_Engine!H{eng_r}")
        ws.cell(row=r, column=4, value=f"=_Engine!J{eng_r}")
        style_range(ws, f"B{r}:B{r}", bg=bg_s, fg=accent_c, sz=8, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
        style_range(ws, f"C{r}:C{r}", bg=bg_s, fg=PALETTE["cloud"], sz=8.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]), num_fmt="#,##0", font_name=HUD_FONT)
        style_range(ws, f"D{r}:D{r}", bg=bg_s, fg=PALETTE["orange"], sz=8.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]), num_fmt="#,##0", font_name=HUD_FONT)

    ws["B36"], ws["C36"], ws["D36"] = "WEEK TOTAL", "=_Engine!M5", "=_Engine!M7"
    style_range(ws, "B36:B36", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "C36:D36", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), num_fmt="#,##0", font_name=HUD_FONT)

    # [03] SHORTCUTS & TIPS (F6:G24)
    make_card_box(ws, 6, 6, 24, 7, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["yellow"])
    ws.merge_cells("F6:G6")
    ws["F6"] = "[03] SHORTCUTS & TIPS"
    style_range(ws, "F6:G6", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["yellow"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    shortcuts = [
        ("Ctrl + ;",        "Insert Today's Date"),
        ("Alt + Down",      "Open Exercise Dropdown"),
        ("1 / x / ✓",       "Mark PR in Log Tab"),
        ("40 lb  or  40",   "Both Parse into Volume"),
        ("WEEK OF (K4)",    "Shifts All 7 Day Dates"),
        ("Delete",          "Clear Any Workout Well"),
        ("rest day",        "Auto-Counts as Rest Day"),
        ("Row 18 ▼",        "Filter / Sort PR Log"),
        ("Auto-Sync",       "Week Overview Reads Days"),
    ]
    for idx, (k_txt, v_txt) in enumerate(shortcuts):
        r1 = 7 + idx * 2
        r2 = r1 + 1
        ws.merge_cells(f"F{r1}:F{r2}")
        ws.merge_cells(f"G{r1}:G{r2}")
        ws.cell(row=r1, column=6, value=k_txt)
        ws.cell(row=r1, column=7, value=v_txt)
        bot_s = PALETTE["thunder"] if r2 == 24 else PALETTE["hairline"]
        bg_s = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        style_range(ws, f"F{r1}:F{r2}", bg=bg_s, fg=PALETTE["orange"], sz=8, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=bot_s),
                    font_name=HUD_FONT)
        style_range(ws, f"G{r1}:G{r2}", bg=bg_s, fg=PALETTE["dust"], sz=8,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=bot_s))

    # [04] PREFERENCES (I6:K10)
    make_card_box(ws, 6, 9, 10, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("I6:K6")
    ws["I6"] = "[04] WORKOUT PREFERENCES"
    style_range(ws, "I6:K6", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    ws.merge_cells("I7:I7")
    ws["I7"] = "SETTING"
    ws.merge_cells("J7:K7")
    ws["J7"] = "VALUE"
    style_range(ws, "I7:K7", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    ws["I8"] = "Today's Date"
    ws.merge_cells("J8:K8")
    ws["J8"] = "=TODAY()"
    ws["I9"] = "Weight Unit"
    ws.merge_cells("J9:K9")
    ws["J9"] = "lb"
    ws["I10"] = "Weekly Target Days"
    ws.merge_cells("J10:K10")
    ws["J10"] = 5

    for r_s, fmt_s in [(8, "yyyy-mm-dd"), (9, None), (10, '0" days"')]:
        bot_s = PALETTE["thunder"] if r_s == 10 else PALETTE["hairline"]
        style_range(ws, f"I{r_s}:I{r_s}", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8.5,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(left_c=PALETTE["thunder"], bot_c=bot_s))
        style_range(ws, f"J{r_s}:K{r_s}", bg=PALETTE["input_bg"], fg=PALETTE["orange"] if r_s < 10 else PALETTE["cloud"],
                    sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["hairline"], right_c=PALETTE["thunder"], bot_c=bot_s),
                    num_fmt=fmt_s, font_name=HUD_FONT)

    add_dropdown(ws, "J9", "=_Engine!$AB$2:$AB$3", "Weight Unit", "Choose lb or kg for display labels.")

    # [06] WEEKLY TARGET TRACKER (F27:K36)
    make_card_box(ws, 27, 6, 36, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["yellow"])
    ws.merge_cells("F27:K27")
    ws["F27"] = "[06] WEEKLY GOAL & RECOVERY STATUS"
    style_range(ws, "F27:K27", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["yellow"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    ws.merge_cells("F28:G28")
    ws["F28"] = "GOAL METRIC"
    ws.merge_cells("H28:I28")
    ws["H28"] = "CURRENT"
    ws.merge_cells("J28:K28")
    ws["J28"] = "STATUS / TARGET"
    style_range(ws, "F28:K28", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    goal_rows = [
        (29, "Active Workout Days", "=_Engine!M2", "#,##0\" days\"", '=IF(_Engine!M2>=J10,"✓ TARGET MET ("&J10&"d)","NEED "&(J10-_Engine!M2)&" MORE")'),
        (30, "Rest & Recovery Days", "=_Engine!M3", "#,##0\" days\"", '=IF(_Engine!M3>=1,"✓ RECOVERY SCHEDULED","NO REST DAY SET")'),
        (31, "Avg Sets / Active Day", "=IFERROR(_Engine!M5/_Engine!M2,0)", "0.0\" sets\"", '"WEEKLY TOTAL: "&_Engine!M5&" sets"'),
        (32, "Avg Volume / Active Day", "=IFERROR(_Engine!M7/_Engine!M2,0)", "#,##0", '"UNIT: "&J9'),
        (33, "Cardio Sessions Planned", "=_Engine!M6", "#,##0\" entries\"", '=IF(_Engine!M6>0,"✓ CARDIO ACTIVE","ADD CARDIO ON [01]")'),
        (34, "Strength Exercises", "=_Engine!M4", "#,##0\" moves\"", '"ACROSS "&_Engine!M2&" WORKOUT DAYS"'),
    ]
    for rg_i, m_lbl, cur_fml, cur_fmt, st_fml in goal_rows:
        bg_g = PALETTE["shoewax"] if rg_i % 2 == 1 else PALETTE["zebra_bg"]
        ws.merge_cells(f"F{rg_i}:G{rg_i}")
        ws.merge_cells(f"H{rg_i}:I{rg_i}")
        ws.merge_cells(f"J{rg_i}:K{rg_i}")
        ws.cell(row=rg_i, column=6, value=m_lbl)
        ws.cell(row=rg_i, column=8, value=cur_fml)
        ws.cell(row=rg_i, column=10, value="=" + st_fml.lstrip("="))
        style_range(ws, f"F{rg_i}:G{rg_i}", bg=bg_g, fg=PALETTE["dust"], sz=8.5,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]))
        style_range(ws, f"H{rg_i}:I{rg_i}", bg=bg_g, fg=PALETTE["orange"], sz=8.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]),
                    num_fmt=cur_fmt, font_name=HUD_FONT)
        style_range(ws, f"J{rg_i}:K{rg_i}", bg=bg_g, fg=PALETTE["cloud"], sz=8, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]),
                    font_name=HUD_FONT)

    ws.merge_cells("F35:K36")
    ws["F35"] = '=REPT("■",MIN(7,_Engine!M2))&REPT("□",MAX(0,7-_Engine!M2))&"   WEEKLY COMPLETION: "&TEXT(_Engine!M2/7,"0%")'
    style_range(ws, "F35:K36", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=9, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    # [05] QUICK START GUIDE (I12:K24)
    make_card_box(ws, 12, 9, 24, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells("I12:K12")
    ws["I12"] = "[05] QUICK START GUIDE"
    style_range(ws, "I12:K12", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    guide_steps = [
        ("1. SET YOUR WEEK",      "Edit 'WEEK OF' (K4) on [01] WEEKLY PLANNER. All 7 daily card dates update automatically."),
        ("2. PLAN EACH DAY",      "Pick or type Muscle Groups & Cardio Focus in each day card. WEEK OVERVIEW mirrors them live."),
        ("3. LOG SETS & CARDIO",  "Fill SETS, EXERCISE, WEIGHT, REPS, or TIME. Both '40 lb' and '40' feed Volume analytics."),
        ("4. TRACK ANALYTICS",    "Open [02] LOG & ANALYTICS for your weekly sets chart, muscle split, and 80-row PR log."),
    ]
    rg = 13
    for ttl, body in guide_steps:
        ws.merge_cells(start_row=rg, start_column=9, end_row=rg, end_column=11)
        ws.cell(row=rg, column=9, value=ttl)
        style_range(ws, f"I{rg}:K{rg}", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8, bold=True,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]),
                    font_name=HUD_FONT)
        rg += 1
        ws.merge_cells(start_row=rg, start_column=9, end_row=rg + 1, end_column=11)
        ws.cell(row=rg, column=9, value=body)
        is_last = (rg + 1) >= 24
        style_range(ws, f"I{rg}:K{rg+1}", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8,
                    align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"],
                                      bot_c=PALETTE["thunder"] if is_last else PALETTE["hairline"]))
        rg += 2

    add_footer_guide(
        ws, 38, 2, 11,
        "[GUIDE]  FORMULAS & CHARTS LOCKED SAFE   •   EDIT LIBRARIES (B8:D23) & PREFERENCES (J8:J10) ANYTIME",
    )
    protect_sheet(ws, unlocked_ranges=("B8:D23", "J8:K10"), allow_filter=False)


# ==============================================================================
# BUILD WORKBOOK
# ==============================================================================
def build_workbook(output_path="Workout_Planner.xlsx"):
    wb = openpyxl.Workbook()
    default_ws = wb.active

    nav_weekly = [
        ("Weekly Planner",  "[01] WEEKLY PLANNER",  2,  10),
        ("Log & Analytics", "[02] LOG & ANALYTICS", 11, 19),
        ("Library & Setup", "[03] LIBRARY & SETUP", 20, 28),
    ]
    nav_10col = [
        ("Weekly Planner",  "[01] WEEKLY PLANNER",  2,  4),
        ("Log & Analytics", "[02] LOG & ANALYTICS", 5,  8),
        ("Library & Setup", "[03] LIBRARY & SETUP", 9,  11),
    ]

    build_engine_sheet(wb)
    build_weekly_planner_tab(wb, nav_weekly)
    build_analytics_log_tab(wb, nav_10col)
    build_library_setup_tab(wb, nav_10col)

    wb.remove(default_ws)
    wb.active = 0
    wb.save(output_path)
    print(f"Generated {output_path} successfully.")


if __name__ == "__main__":
    build_workbook()
