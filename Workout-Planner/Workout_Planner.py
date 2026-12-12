"""
Horizon Fitness — Single-Page Weekly Workout Planner & Live Analysis (Horizon Dark Theme).

Single-Page Architecture (204.0 Total Width / 200.0 Content Width):
  - [ Weekly Planner ] (Visible):
      * Top Banner: Title, Week Start Date selector, Weight Unit selector, Live Weekly Pulse
      * 2x4 Card Grid: Week Overview (auto-synced) + Sunday-Saturday Daily Strength & Cardio
        Trackers with Done ✓ toggles
      * Integrated Weekly Analysis Dashboard (4 aligned cards):
          1. Weekly Snapshot & KPIs (Completion %, Active/Rest Days, Sets, Cardio, Est. Volume)
          2. Day-by-Day Analysis Table (Sets, Cardio, Est. Volume per day + Totals)
          3. Sets & Cardio by Day (Clustered Bar Chart)
          4. Muscle Focus Split (Doughnut Chart)
  - [ _Engine ] (Hidden): Aggregation formulas & dropdown source lists
"""

from functools import lru_cache
import openpyxl
from openpyxl.comments import Comment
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

ANALYSIS_TOP = 4
ANALYSIS_BOT = 15
TOP_GRID_ROW = 17
BOT_GRID_ROW = 42

# Card grid placement on 'Weekly Planner':
# 4 card slots horizontally, each 6 columns wide (48.5), separated by 1 spacer col (2.0).
DAY_CARD_POS = {
    "SUNDAY":    (TOP_GRID_ROW, 9),
    "MONDAY":    (TOP_GRID_ROW, 16),
    "TUESDAY":   (TOP_GRID_ROW, 23),
    "WEDNESDAY": (BOT_GRID_ROW, 2),
    "THURSDAY":  (BOT_GRID_ROW, 9),
    "FRIDAY":    (BOT_GRID_ROW, 16),
    "SATURDAY":  (BOT_GRID_ROW, 23),
}


# ==============================================================================
# UNIVERSAL CHECKBOX & CACHED STYLING HELPERS (HORIZON DESIGN SYSTEM)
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


@lru_cache(maxsize=None)
def align_obj(horizontal="center", vertical="center", indent=0, wrap_text=False):
    return Alignment(horizontal=horizontal, vertical=vertical, indent=indent, wrap_text=wrap_text)


def iter_cells(ws, cell_range):
    """Yield every Cell in an openpyxl range or single-cell reference."""
    cells_or_rows = ws[cell_range]
    if hasattr(cells_or_rows, "value"):
        yield cells_or_rows
        return
    for row in cells_or_rows:
        for cell in row:
            yield cell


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
    for cell in iter_cells(ws, cell_range):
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
            top_s = side(top_accent, "medium") if (r == r1 and top_accent) else side(outer if r == r1 else inner)
            bot_s = side(outer if r == r2 else inner)
            lft_s = side(outer if c == c1 else inner)
            rgt_s = side(outer if c == c2 else inner)
            ws.cell(row=r, column=c).border = Border(left=lft_s, right=rgt_s, top=top_s, bottom=bot_s)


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


def configure_page(ws, landscape=True, fit_height=1, print_area=None):
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_margins.left = 0.2
    ws.page_margins.right = 0.2
    ws.page_margins.top = 0.2
    ws.page_margins.bottom = 0.2
    if print_area:
        ws.print_area = print_area


def protect_sheet(ws, unlocked_ranges=(), allow_filter=False):
    """Lock formula/layout cells and unlock only user-input ranges (no password)."""
    unlocked = Protection(locked=False)
    for rng in unlocked_ranges:
        for cell in iter_cells(ws, rng):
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
    chart.visible_cells_only = False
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


def anchor_chart(ws, chart, c1, r1, c2, r2, pad_x=20000, pad_y=15000):
    anchor = TwoCellAnchor(
        _from=AnchorMarker(col=c1 - 1, colOff=pad_x, row=r1 - 1, rowOff=pad_y),
        to=AnchorMarker(col=c2, colOff=-pad_x, row=r2, rowOff=-pad_y),
    )
    ws.add_chart(chart, anchor)


def add_footer_guide(ws, row_idx, c1, c2, text):
    ws.row_dimensions[row_idx].height = 16
    ws.merge_cells(start_row=row_idx, start_column=c1, end_row=row_idx, end_column=c2)
    ws.cell(row=row_idx, column=c1, value=text)
    rng = f"{get_column_letter(c1)}{row_idx}:{get_column_letter(c2)}{row_idx}"
    style_range(
        ws, rng, bg=PALETTE["chaos"], fg=PALETTE["dull"], sz=7.5, bold=False,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )


def inline_list(items):
    """Format a Python sequence as an Excel/Google Sheets inline DataValidation list."""
    return '"' + ",".join(str(x) for x in items) + '"'


def add_tip(ws, cell_range, title, message):
    """Attach a hover-only Cell Comment/Note to the top-left cell (avoids empty type=None DataValidation)."""
    top_left = cell_range.split(":")[0]
    cmt = Comment(f"{title}\n{message}", "Horizon")
    cmt.width = 240
    cmt.height = 72
    ws[top_left].comment = cmt


def add_date_picker(ws, sqref, title=None, message=None):
    """Attach Date DataValidation so Google Sheets recognizes and validates date edits."""
    dv = DataValidation(
        type="date",
        operator="between",
        formula1="DATE(2000,1,1)",
        formula2="DATE(2099,12,31)",
        allow_blank=True,
        errorStyle="information",
        showErrorMessage=False,
    )
    if title or message:
        dv.showInputMessage = True
        dv.promptTitle = title or ""
        dv.prompt = message or ""
    ws.add_data_validation(dv)
    dv.add(sqref)
    if title and message:
        add_tip(ws, sqref, title, message)
    return dv


def make_dropdown(ws, formula1, title=None, prompt=None, allow_custom=False):
    dv = DataValidation(type="list", formula1=formula1, allow_blank=True)
    if allow_custom:
        dv.errorStyle = "information"
        dv.showErrorMessage = False
    if title or prompt:
        dv.showInputMessage = True
        dv.promptTitle = title or ""
        dv.prompt = prompt or ""
    ws.add_data_validation(dv)
    return dv


def make_check_dv(ws, title="Day Complete", prompt="Pick ✓ from dropdown, or type 1 or x when workout is finished."):
    dv = DataValidation(type="list", formula1='"✓"', allow_blank=True)
    dv.showDropDown = False
    dv.errorStyle = "information"
    dv.showErrorMessage = False
    dv.showInputMessage = True
    dv.promptTitle = title
    dv.prompt = prompt
    ws.add_data_validation(dv)
    return dv


def attach_check_ux(ws, cell_range, top_left_cell, checked_fill=PALETTE["exub"], checked_fg=PALETTE["cloud"], font_sz=8.5, dv=None):
    if dv is None:
        dv = make_check_dv(ws)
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
    c_val_start = c0 + 2
    return {
        "r0": r0,
        "c0": c0,
        "date": f"{get_column_letter(c_val_start)}{r0 + 1}",
        "done": f"{get_column_letter(c0 + 5)}{r0 + 1}",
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
    }


# ==============================================================================
# HIDDEN _ENGINE SHEET (FORMULAS + DROPDOWN LISTS)
# ==============================================================================
def build_engine_sheet(wb):
    ws = wb.create_sheet("_Engine")
    ws.sheet_state = "hidden"

    wp = "'Weekly Planner'!"
    headers = [
        "Day", "MuscleGroup1", "MuscleGroup2", "CardioType",
        "IsRestDay", "HasWorkout", "StrengthExercises", "Total Sets",
        "Cardio Entries", "EstVolume", "IsDone",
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
        dn_ref = f"{wp}{ref['done']}"

        ws.cell(row=idx, column=1, value=day_name[:3].title())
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

        # Parse numeric weight cleanly from 40, "40 lb", "40lb", "40 lbs", "40 kg", "40kg"
        vol_terms = []
        for r_ex in range(s1, s2 + 1):
            w_ref = f"{wp}{wc}{r_ex}"
            s_ref = f"{wp}{sc}{r_ex}"
            rep_ref = f"{wp}{rc}{r_ex}"
            clean_w = f'TRIM(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(LOWER(TRIM({w_ref})),"lbs",""),"lb",""),"kg",""))'
            parsed_w = f'IF(ISNUMBER({w_ref}),{w_ref},IFERROR(VALUE({clean_w}),0))'
            vol_terms.append(f'IF(AND(ISNUMBER({s_ref}),ISNUMBER({rep_ref})),{s_ref}*{rep_ref}*{parsed_w},0)')
        ws.cell(row=idx, column=10, value="=" + "+".join(vol_terms))
        ws.cell(row=idx, column=11, value=f'=IF(AND(F{idx}=1,{is_checked(dn_ref)}),1,0)')

    # Weekly KPI summary (Cols L:M)
    ws["L1"], ws["M1"] = "Metric", "Value"
    ws["L2"], ws["M2"] = "WorkoutDays", "=SUM(F2:F8)"
    ws["L3"], ws["M3"] = "RestDays", "=SUM(E2:E8)"
    ws["L4"], ws["M4"] = "StrengthExercises", "=SUM(G2:G8)"
    ws["L5"], ws["M5"] = "TotalSets", "=SUM(H2:H8)"
    ws["L6"], ws["M6"] = "CardioEntries", "=SUM(I2:I8)"
    ws["L7"], ws["M7"] = "TotalVolume", "=SUM(J2:J8)"
    ws["L8"], ws["M8"] = "CompletedDays", "=SUM(K2:K8)"

    # Split breakdown for Doughnut chart (Cols O:P)
    ws["O1"], ws["P1"] = "Focus", "Days"
    focus_groups = [
        ("Chest / Back", 'COUNTIF(B2:B8,"chest")+COUNTIF(B2:B8,"back")+COUNTIF(C2:C8,"chest")+COUNTIF(C2:C8,"back")'),
        ("Legs / Glutes", 'COUNTIF(B2:B8,"legs")+COUNTIF(B2:B8,"glutes")+COUNTIF(C2:C8,"legs")+COUNTIF(C2:C8,"glutes")'),
        ("Core", 'COUNTIF(B2:B8,"core")+COUNTIF(C2:C8,"core")'),
        ("Arms / Shoulders", 'COUNTIF(B2:B8,"bicep")+COUNTIF(B2:B8,"tricep")+COUNTIF(B2:B8,"shoulders")+COUNTIF(C2:C8,"bicep")+COUNTIF(C2:C8,"tricep")+COUNTIF(C2:C8,"shoulders")'),
        ("Rest / Recovery", "M3"),
        ("No Plan Yet", "IF(SUM(P2:P6)=0,1,0)"),
    ]
    for i, (lbl, fml) in enumerate(focus_groups, start=2):
        ws.cell(row=i, column=15, value=lbl)
        ws.cell(row=i, column=16, value=f"={fml}")

    # Dropdown source lists (Cols AA:AE)
    ws["AA1"], ws["AA2"] = "Check", "✓"
    ws["AB1"], ws["AB2"], ws["AB3"] = "Units", "lb", "kg"
    ws["AC1"], ws["AD1"], ws["AE1"] = "MuscleGroups", "StrengthExercises", "CardioTypes"
    for i, val in enumerate(DEFAULT_MUSCLE_GROUPS, start=2):
        ws.cell(row=i, column=29, value=val)
    for i, val in enumerate(DEFAULT_EXERCISES, start=2):
        ws.cell(row=i, column=30, value=val)
    for i, val in enumerate(DEFAULT_CARDIO_TYPES, start=2):
        ws.cell(row=i, column=31, value=val)

    protect_sheet(ws)


# ==============================================================================
# WEEKLY PLANNER CARDS (TOP 2x4 GRID)
# ==============================================================================
def build_week_overview_card(ws):
    r0, c0 = TOP_GRID_ROW, 2
    c_end = c0 + 5

    ws.merge_cells(start_row=r0, start_column=c0, end_row=r0, end_column=c_end)
    ws.cell(row=r0, column=c0, value="[ WEEK OVERVIEW ]")
    style_range(
        ws, f"{get_column_letter(c0)}{r0}:{get_column_letter(c_end)}{r0}",
        bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )

    for idx, (day_name, _, accent_c) in enumerate(DAYS):
        dr = r0 + 1 + idx * 3
        dref = card_refs_for_day(day_name)

        ws.merge_cells(start_row=dr, start_column=c0, end_row=dr + 2, end_column=c0 + 1)
        ws.cell(row=dr, column=c0, value=f'=IF({is_checked(dref["done"])},"✓ {day_name}","{day_name}")')
        badge_rng = f"{get_column_letter(c0)}{dr}:{get_column_letter(c0+1)}{dr+2}"
        style_range(
            ws, badge_rng, bg=PALETTE["elev_sub"], fg=accent_c, sz=8, bold=True,
            align=align_obj("center", "center"), font_name=HUD_FONT,
        )
        ws.conditional_formatting.add(
            badge_rng,
            FormulaRule(
                formula=[is_checked(dref["done"])],
                stopIfTrue=True,
                fill=fill(PALETTE["choc"]),
                font=font(8, PALETTE["yellow"], bold=True, family=HUD_FONT),
            ),
        )

        ws.merge_cells(start_row=dr, start_column=c0 + 2, end_row=dr + 1, end_column=c0 + 2)
        ws.cell(row=dr, column=c0 + 2, value="MUSCLE GROUPS")
        style_range(
            ws, f"{get_column_letter(c0+2)}{dr}:{get_column_letter(c0+2)}{dr+1}",
            bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True,
            align=align_obj("center", "center"), font_name=HUD_FONT,
        )

        ws.merge_cells(start_row=dr, start_column=c0 + 3, end_row=dr, end_column=c_end)
        ws.merge_cells(start_row=dr + 1, start_column=c0 + 3, end_row=dr + 1, end_column=c_end)
        ws.cell(row=dr, column=c0 + 3, value=f'=IF({dref["mg1"]}="","—",{dref["mg1"]})')
        ws.cell(row=dr + 1, column=c0 + 3, value=f'=IF({dref["mg2"]}="","",{dref["mg2"]})')
        style_range(
            ws, f"{get_column_letter(c0+3)}{dr}:{get_column_letter(c_end)}{dr+1}",
            bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=False,
            align=align_obj("center", "center"),
        )

        ws.cell(row=dr + 2, column=c0 + 2, value="CARDIO")
        style_range(
            ws, f"{get_column_letter(c0+2)}{dr+2}:{get_column_letter(c0+2)}{dr+2}",
            bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True,
            align=align_obj("center", "center"), font_name=HUD_FONT,
        )
        ws.merge_cells(start_row=dr + 2, start_column=c0 + 3, end_row=dr + 2, end_column=c_end)
        ws.cell(row=dr + 2, column=c0 + 3, value=f'=IF({dref["cardio_sum"]}="","—",{dref["cardio_sum"]})')
        style_range(
            ws, f"{get_column_letter(c0+3)}{dr+2}:{get_column_letter(c_end)}{dr+2}",
            bg=PALETTE["zebra_bg"], fg=PALETTE["dust"], sz=8.5, bold=False,
            align=align_obj("center", "center"),
        )

        ws.conditional_formatting.add(
            f"{get_column_letter(c0+3)}{dr}:{get_column_letter(c_end)}{dr}",
            CellIsRule(operator="equal", formula=['"rest day"'], stopIfTrue=True,
                       font=font(8.5, PALETTE["dull"], italic=True)),
        )

    ws.merge_cells(start_row=r0 + 22, start_column=c0, end_row=r0 + 22, end_column=c_end)
    ws.cell(row=r0 + 22, column=c0, value="[ WEEKLY PULSE ]")
    style_range(
        ws, f"{get_column_letter(c0)}{r0+22}:{get_column_letter(c_end)}{r0+22}",
        bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=7.5, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )

    ws.merge_cells(start_row=r0 + 23, start_column=c0, end_row=r0 + 23, end_column=c_end)
    ws.cell(
        row=r0 + 23, column=c0,
        value='="DONE: "&_Engine!M8&"/"&_Engine!M2&"  •  SETS: "&_Engine!M5&"  •  CARDIO: "&_Engine!M6',
    )
    style_range(
        ws, f"{get_column_letter(c0)}{r0+23}:{get_column_letter(c_end)}{r0+23}",
        bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=8, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )

    apply_cell_border_grid(ws, r0, c0, r0 + 23, c_end, outer=PALETTE["thunder"], inner=PALETTE["hairline"], top_accent=PALETTE["exub"])


def build_day_card(ws, day_name, day_offset, accent_c, shared_dvs):
    r0, c0 = DAY_CARD_POS[day_name]
    c1, c2, c3, c4, c5 = c0 + 1, c0 + 2, c0 + 3, c0 + 4, c0 + 5
    done_cell = f"{get_column_letter(c5)}{r0+1}"

    # Row 0: Day Title
    ws.merge_cells(start_row=r0, start_column=c0, end_row=r0, end_column=c5)
    ws.cell(row=r0, column=c0, value=f"[ {day_name} ]")
    hdr_rng = f"{get_column_letter(c0)}{r0}:{get_column_letter(c5)}{r0}"
    style_range(
        ws, hdr_rng, bg=PALETTE["elev_sub"], fg=accent_c, sz=8.5, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )
    ws.conditional_formatting.add(
        hdr_rng,
        FormulaRule(
            formula=[is_checked(done_cell)],
            stopIfTrue=True,
            fill=fill(PALETTE["choc"]),
            font=font(8.5, PALETTE["yellow"], bold=True, family=HUD_FONT),
        ),
    )

    # Row 1: DATE | <date> | DONE | [✓]
    ws.merge_cells(start_row=r0 + 1, start_column=c0, end_row=r0 + 1, end_column=c1)
    ws.merge_cells(start_row=r0 + 1, start_column=c2, end_row=r0 + 1, end_column=c3)
    ws.cell(row=r0 + 1, column=c0, value="DATE")
    ws.cell(row=r0 + 1, column=c2, value=f"=$K$2+{day_offset}")
    ws.cell(row=r0 + 1, column=c4, value="DONE")
    style_range(
        ws, f"{get_column_letter(c0)}{r0+1}:{get_column_letter(c1)}{r0+1}",
        bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )
    style_range(
        ws, f"{get_column_letter(c2)}{r0+1}:{get_column_letter(c3)}{r0+1}",
        bg=PALETTE["input_bg"], fg=PALETTE["dust"], sz=8, bold=True,
        align=align_obj("center", "center"), num_fmt="mmm dd, yyyy", font_name=HUD_FONT,
    )
    style_range(
        ws, f"{get_column_letter(c4)}{r0+1}:{get_column_letter(c4)}{r0+1}",
        bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )
    style_range(
        ws, done_cell,
        bg=PALETTE["chaos"], fg=PALETTE["cloud"], sz=8.5, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )
    attach_check_ux(ws, done_cell, done_cell, PALETTE["exub"], PALETTE["cloud"], 8.5, dv=shared_dvs["done"])

    # Rows 2..3: MUSCLE GROUPS (2 lines)
    ws.merge_cells(start_row=r0 + 2, start_column=c0, end_row=r0 + 3, end_column=c1)
    ws.merge_cells(start_row=r0 + 2, start_column=c2, end_row=r0 + 2, end_column=c5)
    ws.merge_cells(start_row=r0 + 3, start_column=c2, end_row=r0 + 3, end_column=c5)
    ws.cell(row=r0 + 2, column=c0, value="MUSCLE GROUPS")
    style_range(
        ws, f"{get_column_letter(c0)}{r0+2}:{get_column_letter(c1)}{r0+3}",
        bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )
    style_range(
        ws, f"{get_column_letter(c2)}{r0+2}:{get_column_letter(c5)}{r0+3}",
        bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=8.5, bold=True,
        align=align_obj("center", "center"),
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
    style_range(
        ws, f"{get_column_letter(c0)}{r0+4}:{get_column_letter(c1)}{r0+4}",
        bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )
    style_range(
        ws, f"{get_column_letter(c2)}{r0+4}:{get_column_letter(c5)}{r0+4}",
        bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
        align=align_obj("center", "center"),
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
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )

    # Rows 6..13: 8 Strength Exercise Rows
    str_start = r0 + 6
    for i in range(STRENGTH_ROWS):
        r = str_start + i
        bg_r = PALETTE["input_bg"] if i % 2 == 0 else PALETTE["zebra_bg"]
        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        style_range(
            ws, f"{get_column_letter(c0)}{r}:{get_column_letter(c0)}{r}",
            bg=bg_r, fg=PALETTE["orange"], sz=8.5, bold=True,
            align=align_obj("center", "center"), font_name=HUD_FONT,
        )
        style_range(
            ws, f"{get_column_letter(c1)}{r}:{get_column_letter(c2)}{r}",
            bg=bg_r, fg=PALETTE["cloud"], sz=8.5, bold=False,
            align=align_obj("center", "center"),
        )
        style_range(
            ws, f"{get_column_letter(c3)}{r}:{get_column_letter(c5)}{r}",
            bg=bg_r, fg=PALETTE["dust"], sz=8.5, bold=False,
            align=align_obj("center", "center"), font_name=HUD_FONT,
        )

    # Row 14: CARDIO Section Banner
    r_cb = str_start + STRENGTH_ROWS
    ws.merge_cells(start_row=r_cb, start_column=c0, end_row=r_cb, end_column=c5)
    ws.cell(row=r_cb, column=c0, value="CARDIO")
    style_range(
        ws, f"{get_column_letter(c0)}{r_cb}:{get_column_letter(c5)}{r_cb}",
        bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=7.5, bold=True,
        align=align_obj("center", "center"), font_name=HUD_FONT,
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
        align=align_obj("center", "center"), font_name=HUD_FONT,
    )

    # Rows 16..23: 8 Cardio Rows
    crd_start = r_ch + 1
    for i in range(CARDIO_ROWS):
        r = crd_start + i
        bg_r = PALETTE["input_bg"] if i % 2 == 0 else PALETTE["zebra_bg"]
        ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c2)
        ws.merge_cells(start_row=r, start_column=c4, end_row=r, end_column=c5)
        style_range(
            ws, f"{get_column_letter(c0)}{r}:{get_column_letter(c2)}{r}",
            bg=bg_r, fg=PALETTE["cloud"], sz=8.5, bold=False,
            align=align_obj("center", "center"),
        )
        style_range(
            ws, f"{get_column_letter(c3)}{r}:{get_column_letter(c3)}{r}",
            bg=bg_r, fg=PALETTE["orange"], sz=8.5, bold=False,
            align=align_obj("center", "center"), font_name=HUD_FONT,
        )
        style_range(
            ws, f"{get_column_letter(c4)}{r}:{get_column_letter(c5)}{r}",
            bg=bg_r, fg=PALETTE["spanish"], sz=8, bold=False,
            align=align_obj("center", "center"),
        )

    apply_cell_border_grid(ws, r0, c0, r0 + 23, c5, outer=PALETTE["thunder"], inner=PALETTE["hairline"], top_accent=accent_c)

    shared_dvs["mg"].add(f"{get_column_letter(c2)}{r0+2}:{get_column_letter(c2)}{r0+3}")
    shared_dvs["cardio"].add(f"{get_column_letter(c2)}{r0+4}")
    shared_dvs["str_ex"].add(f"{get_column_letter(c1)}{str_start}:{get_column_letter(c1)}{str_start+STRENGTH_ROWS-1}")
    shared_dvs["cardio"].add(f"{get_column_letter(c0)}{crd_start}:{get_column_letter(c0)}{crd_start+CARDIO_ROWS-1}")

    return [
        f"{get_column_letter(c2)}{r0+1}:{get_column_letter(c3)}{r0+1}",
        done_cell,
        f"{get_column_letter(c2)}{r0+2}:{get_column_letter(c5)}{r0+4}",
        f"{get_column_letter(c0)}{str_start}:{get_column_letter(c5)}{str_start+STRENGTH_ROWS-1}",
        f"{get_column_letter(c0)}{crd_start}:{get_column_letter(c5)}{crd_start+CARDIO_ROWS-1}",
    ]


# ==============================================================================
# INTEGRATED ANALYSIS SECTION (4 ALIGNED CARDS ON ROWS 54..65)
# ==============================================================================
def build_analysis_section(ws):
    r_top = ANALYSIS_TOP
    r_bot = ANALYSIS_BOT

    # ------------------------------------------------------------------
    # ANALYSIS CARD 1 (B4:G15): [ WEEKLY SNAPSHOT ]
    # ------------------------------------------------------------------
    make_card_box(ws, r_top, 2, r_bot, 7, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells(f"B{r_top}:G{r_top}")
    ws[f"B{r_top}"] = "[ WEEKLY SNAPSHOT ]"
    style_range(ws, f"B{r_top}:G{r_top}", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    r_pct = r_top + 1
    r_bar = r_top + 2
    ws.merge_cells(f"B{r_pct}:G{r_pct}")
    ws[f"B{r_pct}"] = "=IFERROR(_Engine!M8/_Engine!M2,0)"
    style_range(ws, f"B{r_pct}:G{r_pct}", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=13.5, bold=True,
                align=align_obj("center", "center"), num_fmt="0%", font_name=HUD_FONT)

    ws.merge_cells(f"B{r_bar}:G{r_bar}")
    ws[f"B{r_bar}"] = '="DONE "&_Engine!M8&"/"&_Engine!M2&"  "&REPT("■",MIN(7,_Engine!M8))&REPT("□",MAX(0,_Engine!M2-_Engine!M8))'
    style_range(ws, f"B{r_bar}:G{r_bar}", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    snap_kpis = [
        (r_top + 3,  "PLANNED WORKOUT DAYS", "=_Engine!M2", '0" / 7d"', PALETTE["cloud"]),
        (r_top + 4,  "COMPLETED DAYS",       "=_Engine!M8", '0" days"', PALETTE["yellow"]),
        (r_top + 5,  "REST & RECOVERY DAYS", "=_Engine!M3", '0" days"', PALETTE["dust"]),
        (r_top + 6,  "STRENGTH EXERCISES",   "=_Engine!M4", "#,##0",     PALETTE["orange"]),
        (r_top + 7,  "TOTAL STRENGTH SETS",  "=_Engine!M5", "#,##0",     PALETTE["yellow"]),
        (r_top + 8,  "CARDIO ENTRIES",       "=_Engine!M6", "#,##0",     PALETTE["orange"]),
        (r_top + 9,  "AVG SETS / DAY",       "=IFERROR(_Engine!M5/_Engine!M2,0)", "0.0", PALETTE["dust"]),
        (r_top + 10, "AVG VOLUME / DAY",     "=IFERROR(_Engine!M7/_Engine!M2,0)", "#,##0", PALETTE["dust"]),
        (r_top + 11, "EST. WEEKLY VOLUME",   "=_Engine!M7", "#,##0",     PALETTE["cloud"]),
    ]
    for r, lbl, fml, fmt, fg_c in snap_kpis:
        ws.merge_cells(f"B{r}:E{r}")
        ws.merge_cells(f"F{r}:G{r}")
        ws.cell(row=r, column=2, value=lbl)
        ws.cell(row=r, column=6, value=fml)
        bot_c = PALETTE["thunder"] if r == r_bot else PALETTE["hairline"]
        bg_k = PALETTE["shoewax"] if r % 2 == 1 else PALETTE["zebra_bg"]
        style_range(ws, f"B{r}:E{r}", bg=bg_k, fg=PALETTE["spanish"], sz=8, bold=True,
                    align=align_obj("left", "center", indent=1),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"F{r}:G{r}", bg=bg_k, fg=fg_c, sz=9, bold=True,
                    align=align_obj("center", "center"),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt=fmt, font_name=HUD_FONT)

    # ------------------------------------------------------------------
    # ANALYSIS CARD 2 (I4:N15): [ DAY-BY-DAY ANALYSIS ]
    # ------------------------------------------------------------------
    make_card_box(ws, r_top, 9, r_bot, 14, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells(f"I{r_top}:N{r_top}")
    ws[f"I{r_top}"] = "[ DAY-BY-DAY ANALYSIS ]"
    style_range(ws, f"I{r_top}:N{r_top}", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    r_sub = r_top + 1
    ws.merge_cells(f"I{r_sub}:J{r_sub}")
    ws[f"I{r_sub}"] = "DAY"
    ws[f"K{r_sub}"] = "SETS"
    ws[f"L{r_sub}"] = "CARDIO"
    ws.merge_cells(f"M{r_sub}:N{r_sub}")
    ws[f"M{r_sub}"] = "EST. VOL"
    style_range(ws, f"I{r_sub}:N{r_sub}", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=align_obj("center", "center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    for idx, (day_name, _, accent_c) in enumerate(DAYS):
        r = r_top + 2 + idx
        eng_r = 2 + idx
        bg_d = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        ws.merge_cells(f"I{r}:J{r}")
        ws.merge_cells(f"M{r}:N{r}")
        ws.cell(row=r, column=9, value=f'=IF(_Engine!K{eng_r}=1,"✓ {day_name}","{day_name}")')
        ws.cell(row=r, column=11, value=f"=_Engine!H{eng_r}")
        ws.cell(row=r, column=12, value=f"=_Engine!I{eng_r}")
        ws.cell(row=r, column=13, value=f"=_Engine!J{eng_r}")

        style_range(ws, f"I{r}:J{r}", bg=bg_d, fg=accent_c, sz=8, bold=True,
                    align=align_obj("center", "center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
        ws.conditional_formatting.add(
            f"I{r}:J{r}",
            FormulaRule(formula=[f'INDIRECT("_Engine!K{eng_r}")=1'], stopIfTrue=True,
                        fill=fill(PALETTE["choc"]), font=font(8, PALETTE["yellow"], bold=True, family=HUD_FONT)),
        )
        style_range(ws, f"K{r}:K{r}", bg=bg_d, fg=PALETTE["cloud"], sz=8.5, bold=True,
                    align=align_obj("center", "center"),
                    border=row_border(right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]), num_fmt="#,##0", font_name=HUD_FONT)
        style_range(ws, f"L{r}:L{r}", bg=bg_d, fg=PALETTE["dust"], sz=8.5, bold=True,
                    align=align_obj("center", "center"),
                    border=row_border(right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]), num_fmt="#,##0", font_name=HUD_FONT)
        style_range(ws, f"M{r}:N{r}", bg=bg_d, fg=PALETTE["orange"], sz=8.5, bold=True,
                    align=align_obj("center", "center"),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]), num_fmt="#,##0", font_name=HUD_FONT)

    r_tot = r_top + 9
    ws.merge_cells(f"I{r_tot}:J{r_tot}")
    ws.merge_cells(f"M{r_tot}:N{r_tot}")
    ws[f"I{r_tot}"], ws[f"K{r_tot}"], ws[f"L{r_tot}"], ws[f"M{r_tot}"] = "WEEK TOTAL", "=_Engine!M5", "=_Engine!M6", "=_Engine!M7"
    style_range(ws, f"I{r_tot}:J{r_tot}", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8, bold=True,
                align=align_obj("center", "center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
    style_range(ws, f"K{r_tot}:L{r_tot}", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=row_border(right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]), num_fmt="#,##0", font_name=HUD_FONT)
    style_range(ws, f"M{r_tot}:N{r_tot}", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]), num_fmt="#,##0", font_name=HUD_FONT)

    r_unit = r_top + 10
    ws.merge_cells(f"I{r_unit}:L{r_unit}")
    ws.merge_cells(f"M{r_unit}:N{r_unit}")
    ws[f"I{r_unit}"] = "WEIGHT UNIT"
    ws[f"M{r_unit}"] = "=P2"
    style_range(ws, f"I{r_unit}:L{r_unit}", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True,
                align=align_obj("left", "center", indent=1),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
    style_range(ws, f"M{r_unit}:N{r_unit}", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)

    ws.merge_cells(f"I{r_bot}:N{r_bot}")
    ws[f"I{r_bot}"] = '=IF(_Engine!M2=0,"ADD EXERCISES BELOW TO POPULATE ANALYSIS",IF(_Engine!M8=_Engine!M2,"✓ ALL PLANNED WORKOUTS COMPLETED","REMAINING ACTIVE DAYS: "&MAX(0,_Engine!M2-_Engine!M8)))'
    style_range(ws, f"I{r_bot}:N{r_bot}", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=align_obj("center", "center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)

    # ------------------------------------------------------------------
    # ANALYSIS CARD 3 (P4:U15): [ SETS & CARDIO BY DAY ]
    # ------------------------------------------------------------------
    make_card_box(ws, r_top, 16, r_bot, 21, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["yellow"])
    ws.merge_cells(f"P{r_top}:U{r_top}")
    ws[f"P{r_top}"] = "[ SETS & CARDIO BY DAY ]"
    style_range(ws, f"P{r_top}:U{r_top}", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["yellow"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.gapWidth = 55
    bar.add_data(Reference(ws.parent["_Engine"], min_col=8, min_row=1, max_row=8), titles_from_data=True)
    bar.add_data(Reference(ws.parent["_Engine"], min_col=9, min_row=1, max_row=8), titles_from_data=True)
    bar.set_categories(Reference(ws.parent["_Engine"], min_col=1, min_row=2, max_row=8))
    bar.y_axis.scaling.min = 0
    style_chart_mono(bar, title_text=None, show_legend=True, legend_pos="b")
    if len(bar.series) >= 2:
        bar.series[0].graphicalProperties.solidFill = PALETTE["exub"]
        bar.series[0].graphicalProperties.line.noFill = True
        bar.series[1].graphicalProperties.solidFill = PALETTE["yellow"]
        bar.series[1].graphicalProperties.line.noFill = True
    anchor_chart(ws, bar, 16, r_top + 1, 21, r_bot)

    # ------------------------------------------------------------------
    # ANALYSIS CARD 4 (W4:AB15): [ MUSCLE FOCUS SPLIT ]
    # ------------------------------------------------------------------
    make_card_box(ws, r_top, 23, r_bot, 28, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells(f"W{r_top}:AB{r_top}")
    ws[f"W{r_top}"] = "[ MUSCLE FOCUS SPLIT ]"
    style_range(ws, f"W{r_top}:AB{r_top}", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    don = DoughnutChart()
    don.holeSize = 55
    don.add_data(Reference(ws.parent["_Engine"], min_col=16, min_row=1, max_row=7), titles_from_data=True)
    don.set_categories(Reference(ws.parent["_Engine"], min_col=15, min_row=2, max_row=7))
    style_chart_mono(don, title_text=None, show_legend=True, legend_pos="b")
    slice_colors = [
        PALETTE["exub"], PALETTE["orange"], PALETTE["copper"],
        PALETTE["crimson"], PALETTE["thunder"], PALETTE["hairline"],
    ]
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
    empty_lbl = DataLabel(idx=5, showPercent=False, showVal=False, showCatName=False, showSerName=False, showLegendKey=False)
    don.series[0].dLbls.dLbl = [dark_lbl, empty_lbl]
    anchor_chart(ws, don, 23, r_top + 1, 28, r_bot)


# ==============================================================================
# BUILD SINGLE-PAGE WEEKLY PLANNER SHEET
# ==============================================================================
def build_weekly_planner_tab(wb):
    ws = wb.create_sheet("Weekly Planner", 0)
    configure_page(ws, landscape=True, fit_height=1, print_area="B1:AB67")
    paint_canvas(ws, 67, 29)

    ws.column_dimensions["A"].width = 2.0
    ws.column_dimensions["AC"].width = 2.0
    for sp_col in ("H", "O", "V"):
        ws.column_dimensions[sp_col].width = 2.0

    slot_widths = [6.0, 6.5, 13.5, 8.5, 6.0, 8.0]  # 48.5 per card -> 200.0 content / 204.0 total
    for slot_start in (2, 9, 16, 23):
        for offset, w in enumerate(slot_widths):
            ws.column_dimensions[get_column_letter(slot_start + offset)].width = w

    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 28

    # Top Title & Controls Banner (Row 2, B2:AB2)
    make_card_box(ws, 2, 2, 2, 28, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B2:H2")
    ws["B2"] = "HORIZON FITNESS  //  WORKOUT PLANNER"
    style_range(ws, "B2:H2", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True,
                align=align_obj("left", "center", indent=1), font_name=HUD_FONT)

    ws.merge_cells("I2:J2")
    ws["I2"] = "WEEK OF:"
    style_range(ws, "I2:J2", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True,
                align=align_obj("right", "center"), font_name=HUD_FONT)

    ws.merge_cells("K2:M2")
    ws["K2"] = "=TODAY()-WEEKDAY(TODAY())+1"
    style_range(ws, "K2:M2", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=box_border(PALETTE["exub"]), num_fmt="yyyy-mm-dd", font_name=HUD_FONT)
    add_date_picker(ws, "K2", "Week Start Date", "Defaults to this Sunday. Type any date (YYYY-MM-DD) to shift all 7 day dates automatically.")

    ws.merge_cells("N2:O2")
    ws["N2"] = "UNIT:"
    style_range(ws, "N2:O2", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True,
                align=align_obj("right", "center"), font_name=HUD_FONT)

    ws["P2"] = "lb"
    style_range(ws, "P2", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)
    dv_unit = make_dropdown(ws, inline_list(["lb", "kg"]), "Weight Unit", "Pick lb or kg.")
    dv_unit.add("P2")

    ws.merge_cells("Q2:U2")
    ws["Q2"] = '="ACTIVE: "&_Engine!M2&"/7  •  SETS: "&_Engine!M5&"  •  CARDIO: "&_Engine!M6'
    style_range(ws, "Q2:U2", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True,
                align=align_obj("center", "center"), font_name=HUD_FONT)

    ws.merge_cells("V2:AB2")
    ws["V2"] = '="COMPLETED: "&_Engine!M8&"/"&_Engine!M2&"  "&REPT("■",MIN(7,_Engine!M8))&REPT("□",MAX(0,_Engine!M2-_Engine!M8))'
    style_range(ws, "V2:AB2", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=align_obj("center", "center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    ws.row_dimensions[3].height = 7
    for r in range(ANALYSIS_TOP, ANALYSIS_BOT + 1):
        ws.row_dimensions[r].height = 18.5
    ws.row_dimensions[16].height = 8
    for r in range(TOP_GRID_ROW, TOP_GRID_ROW + 24):
        ws.row_dimensions[r].height = 17.0
    ws.row_dimensions[TOP_GRID_ROW + 24].height = 7
    for r in range(BOT_GRID_ROW, BOT_GRID_ROW + 24):
        ws.row_dimensions[r].height = 17.0
    ws.row_dimensions[66].height = 6

    shared_dvs = {
        "done": make_check_dv(ws, "Day Complete", "Pick ✓ from dropdown, or type 1 or x when workout is finished."),
        "mg": make_dropdown(ws, inline_list(DEFAULT_MUSCLE_GROUPS), "Muscle Group", "Pick a muscle group or type your own.", allow_custom=True),
        "str_ex": make_dropdown(ws, inline_list(DEFAULT_EXERCISES), "Exercise", "Pick an exercise or type your own.", allow_custom=True),
        "cardio": make_dropdown(ws, inline_list(DEFAULT_CARDIO_TYPES), "Cardio", "Pick a cardio type or type your own.", allow_custom=True),
    }

    build_analysis_section(ws)
    build_week_overview_card(ws)
    unlocked = ["K2:M2", "P2"]
    for day_name, day_offset, accent_c in DAYS:
        unlocked.extend(build_day_card(ws, day_name, day_offset, accent_c, shared_dvs))

    add_footer_guide(
        ws, 67, 2, 28,
        "[GUIDE]  DARK WELLS = TYPE / PICK DROPDOWN   •   DONE = ✓ / 1 / x   •   WEEK OVERVIEW & ANALYSIS SYNC LIVE   •   EDIT 'WEEK OF' TO SHIFT DATES",
    )
    protect_sheet(ws, unlocked_ranges=unlocked, allow_filter=False)


# ==============================================================================
# BUILD WORKBOOK
# ==============================================================================
def build_workbook(output_path="Workout_Planner.xlsx"):
    wb = openpyxl.Workbook()
    default_ws = wb.active

    build_engine_sheet(wb)
    build_weekly_planner_tab(wb)

    wb.remove(default_ws)
    wb.active = 0
    wb.save(output_path)
    print(f"Generated {output_path} successfully.")


if __name__ == "__main__":
    build_workbook()
