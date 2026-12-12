"""
Horizon — Editorial Dark Monochrome Habit, Sleep, Life-Admin & Annual Tracker.

Palette (7 Exact Monochrome Shades):
- Chaos Black   #0F0F0F (Canvas & recessed check tiles)
- Shoe Wax      #2B2B2B (Elevated cards & chart surfaces)
- Thunder       #4D4D4D (Secondary headers, chart tracks & subtle dividers)
- Dull          #717171 (Input borders, muted accents & mid-tones)
- Spanish Grey  #979797 (Axis labels & secondary subtitles)
- Dust to Dust  #BCBCBC (Secondary highlights & active readouts)
- Kingly Cloud  #DEDEDE (Primary typography, chart bars & active pills)
"""

import datetime
from functools import lru_cache
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule, CellIsRule, Rule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, DoughnutChart, AreaChart, Reference
from openpyxl.chart.label import DataLabel, DataLabelList
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.series import SeriesLabel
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
# EDITORIAL MONOCHROME PALETTE (CHAOS BLACK -> KINGLY CLOUD)
# ==============================================================================
PALETTE = {
    "chaos": "0F0F0F",     # Chaos Black — deep matte canvas & empty tiles
    "shoewax": "2B2B2B",   # Shoe Wax — elevated cards & chart surfaces
    "thunder": "4D4D4D",   # Thunder — secondary headers, tracks & dividers
    "dull": "717171",      # Dull — input borders, subtle fills & data bars
    "spanish": "979797",   # Spanish Grey — muted labels, axis ticks
    "dust": "BCBCBC",      # Dust to Dust — secondary values & subtitles
    "cloud": "DEDEDE",     # Kingly Cloud — primary text, bars & active pills
    "input_bg": "1B1B1B",  # Recessed matte input well
    "elev_sub": "222222",  # Sleek charcoal sub-headers (replaces heavy grey slabs)
    "zebra_bg": "242424",  # Subtle zebra row contrast
    "grid_bg": "141414",   # Subtle recessed inactive nav / weekend grid bg
    "grid_line": "292929", # Whisper-thin plot gridlines & inner matrix borders
    "hairline": "383838",  # Whisper-thin horizontal table & chart divider
    "dim_bg": "090909",    # Out-of-month dimmed background
    "border": "4D4D4D",    # Thunder outer card border
    "root": "270902",      # Root Brew — deep dark ember shade
    "choc": "4A0D02",      # Lonely Chocolate — subtle shaded wave fill
    "copper": "7E1902",    # New Kenyan Copper — low-tier warm accent
    "crimson": "B52D02",   # Crimson Velvet Sunset — urgent, overdue & W1
    "exub": "D65505",      # Exuberance — primary accent, bars & rings
    "orange": "F79E3A",    # Chat Orange — glowing trend lines, timelines & Today
    "yellow": "FDDF84",    # Swedish Yellow — 100% goal hits & peak highlights
}

FONT_FAMILY = "Arial"      # Universal sans-serif (zero-install for dense text)
HUD_FONT = "Courier New"   # Universal retro-HUD monospace (zero-install)
HABIT_ROWS = list(range(16, 31))  # 15 slots on Daily Habit Tracker

# (Title, Header Bg, Header Fg, Check Fill, Check Fg)
LIFE_AREAS = [
    ("HEALTH",          PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["crimson"], PALETTE["cloud"]),
    ("RELATIONSHIPS",   PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["exub"],    PALETTE["cloud"]),
    ("CAREER",          PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["orange"],  PALETTE["chaos"]),
    ("FINANCE",         PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["yellow"],  PALETTE["chaos"]),
    ("SELF CARE",       PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["crimson"], PALETTE["cloud"]),
    ("PERSONAL GROWTH", PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["orange"],  PALETTE["chaos"]),
]
MONTH_ABBRS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTHS_LIST = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]
YEARS_LIST = [str(y) for y in range(2025, 2033)]
DAYS_LIST = [str(d) for d in range(1, 32)]
PRIORITIES_LIST = ["Urgent", "High", "Medium", "Low"]
HABIT_PRIORITIES_LIST = ["High", "Medium", "Low"]
STATUSES_LIST = ["New", "In Progress", "Review", "On Hold", "Complete"]
TASK_CATEGORIES_LIST = ["Daily Task", "Deep Work", "Health & Fuel", "Operations", "Learning", "Personal", "Admin"]
TASK_TYPES_LIST = ["Daily Task", "Weekly", "One-Time"]
BILL_CATEGORIES_LIST = ["Housing", "Utilities", "Subscriptions", "Health", "Living", "Debt", "Other"]
CURRENCIES_LIST = ["$", "₹", "€", "£", "¥", "A$", "C$", "CHF"]
GOAL_PRESETS_LIST = [
    "5", "10", "15", "20", "21", "25", "28", "30", "31",
    "30 sec", "60 sec", "5 min", "10 min", "15 min", "20 min", "30 min", "45 min", "1 hr", "2 hr",
]
TASK_PROG_LIST = ["0%", "25%", "50%", "75%", "100%"]
OWNER_PRESETS_LIST = ["Me", "Team", "Work", "Home"]
BEDTIMES_LIST = [
    "8:00 PM", "8:30 PM", "9:00 PM", "9:30 PM", "10:00 PM", "10:30 PM",
    "11:00 PM", "11:30 PM", "12:00 AM", "12:30 AM", "1:00 AM", "1:30 AM",
    "2:00 AM", "2:30 AM", "3:00 AM",
]
WAKETIMES_LIST = [
    "4:00 AM", "4:30 AM", "5:00 AM", "5:30 AM", "6:00 AM", "6:30 AM",
    "7:00 AM", "7:30 AM", "8:00 AM", "8:30 AM", "9:00 AM", "9:30 AM",
    "10:00 AM", "10:30 AM", "11:00 AM", "11:30 AM", "12:00 PM",
]
EVENT_TIMES_LIST = [
    "6:00 AM", "7:00 AM", "8:00 AM", "8:30 AM", "9:00 AM", "9:30 AM",
    "10:00 AM", "10:30 AM", "11:00 AM", "11:30 AM", "12:00 PM", "12:30 PM",
    "1:00 PM", "1:30 PM", "2:00 PM", "2:30 PM", "3:00 PM", "3:30 PM",
    "4:00 PM", "4:30 PM", "5:00 PM", "5:30 PM", "6:00 PM", "7:00 PM",
    "8:00 PM", "9:00 PM", "10:00 PM",
]


CURRENCY_CF_SPECS = (
    ("₹",   '"₹"#,##0.00',   '"₹"#,##0'),
    ("€",   '"€"#,##0.00',   '"€"#,##0'),
    ("£",   '"£"#,##0.00',   '"£"#,##0'),
    ("¥",   '"¥"#,##0',      '"¥"#,##0'),
    ("A$",  '"A$"#,##0.00',  '"A$"#,##0'),
    ("C$",  '"C$"#,##0.00',  '"C$"#,##0'),
    ("CHF", '"CHF "#,##0.00', '"CHF "#,##0'),
)


def add_currency_cf(ws, dec_ranges=(), int_ranges=(), same_sheet=False):
    """Apply dynamic currency number-format rules based on 'Bills & Finance'!$N$4."""
    cur_expr = '$N$4' if same_sheet else 'INDIRECT("\'Bills & Finance\'!$N$4")'
    for cur_idx, (cur_sym, fmt_dec, fmt_int) in enumerate(CURRENCY_CF_SPECS):
        fml = f'{cur_expr}="{cur_sym}"'
        for rng in dec_ranges:
            ws.conditional_formatting.add(
                rng,
                Rule(type="expression", formula=[fml], dxf=DifferentialStyle(numFmt=NumberFormat(numFmtId=165 + cur_idx * 2, formatCode=fmt_dec))),
            )
        for rng in int_ranges:
            ws.conditional_formatting.add(
                rng,
                Rule(type="expression", formula=[fml], dxf=DifferentialStyle(numFmt=NumberFormat(numFmtId=166 + cur_idx * 2, formatCode=fmt_int))),
            )


def inline_list(items):
    """Format a Python sequence as an Excel/Google Sheets inline DataValidation list."""
    return '"' + ",".join(str(x) for x in items) + '"'


def add_dropdown(ws, sqref, items_or_formula, allow_blank=True, allow_custom=False):
    """Attach an inline or range-based list DataValidation compatible with Excel and Google Sheets."""
    formula1 = inline_list(items_or_formula) if isinstance(items_or_formula, (list, tuple)) else items_or_formula
    dv = DataValidation(type="list", formula1=formula1, allow_blank=allow_blank)
    dv.showDropDown = False
    dv.showInputMessage = False
    if allow_custom:
        dv.errorStyle = "information"
        dv.showErrorMessage = False
    ws.add_data_validation(dv)
    dv.add(sqref)
    return dv


def add_date_picker(ws, sqref):
    """Attach Date DataValidation so Google Sheets enables the double-click calendar date picker."""
    dv = DataValidation(
        type="date",
        operator="between",
        formula1="DATE(2000,1,1)",
        formula2="DATE(2099,12,31)",
        allow_blank=True,
        errorStyle="information",
        showErrorMessage=False,
    )
    dv.showInputMessage = False
    ws.add_data_validation(dv)
    dv.add(sqref)
    return dv


# ==============================================================================
# UNIVERSAL CHECKBOX / TOGGLE HELPERS (✓, 1, x, X, or TRUE)
# ==============================================================================
def count_checked(rng):
    return f'SUMPRODUCT(--(({rng}=TRUE)+({rng}=1)+({rng}="x")+({rng}="X")+({rng}="✓")>0))'


def is_checked(cell_ref):
    return f'OR({cell_ref}=TRUE,{cell_ref}=1,{cell_ref}="x",{cell_ref}="X",{cell_ref}="✓")'


def task_open_mask(prefix=""):
    """Boolean mask for non-empty Task Tracker rows that are neither checked nor Status='Complete'."""
    return (
        f'({prefix}$D$13:$D$47<>"")*'
        f'({prefix}$B$13:$B$47<>TRUE)*({prefix}$B$13:$B$47<>1)*({prefix}$B$13:$B$47<>"x")*'
        f'({prefix}$B$13:$B$47<>"X")*({prefix}$B$13:$B$47<>"✓")*({prefix}$G$13:$G$47<>"Complete")'
    )


def attach_check_ux(ws, cell_range, top_left_cell, checked_fill, checked_fg=PALETTE["chaos"], font_sz=8.5, with_dropdown=True):
    if with_dropdown:
        dv = DataValidation(type="list", formula1='"✓"', allow_blank=True)
        dv.showDropDown = False
        dv.errorStyle = "information"
        dv.showErrorMessage = False
        dv.showInputMessage = False
        ws.add_data_validation(dv)
        dv.add(cell_range)

    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(
            formula=[is_checked(top_left_cell)],
            stopIfTrue=True,
            fill=fill(checked_fill),
            font=font(font_sz, checked_fg, bold=True),
        ),
    )


def add_tip(ws, cell_range, title, message):
    """Attach a hover-only Cell Comment/Note to the top-left cell (disappears when mouse moves off)."""
    top_left = cell_range.split(":")[0]
    cmt = Comment(f"{title}\n{message}", "Horizon")
    cmt.width = 240
    cmt.height = 72
    ws[top_left].comment = cmt


def add_percent_tier_cf(ws, cell_range, font_sz=8.5):
    """Apply crisp dark-safe Ember tier pills for percentage columns (replaces washed-out white gradient DataBars)."""
    tiers = [
        ("greaterThanOrEqual", ["1"],    PALETTE["yellow"], PALETTE["chaos"]),
        ("greaterThanOrEqual", ["0.75"], PALETTE["orange"], PALETTE["chaos"]),
        ("greaterThanOrEqual", ["0.5"],  PALETTE["exub"],   PALETTE["cloud"]),
        ("greaterThan",        ["0"],    PALETTE["choc"],   PALETTE["cloud"]),
    ]
    for op, fml, bg_c, fg_c in tiers:
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(operator=op, formula=fml, stopIfTrue=True, fill=fill(bg_c), font=font(font_sz, fg_c, bold=True, family=HUD_FONT)),
        )


def add_footer_guide(
    ws, row_idx, c1, c2,
    text="[GUIDE]  DARK WELLS = TYPE / DROPDOWN   •   \"—\" / GRAY = AUTO FORMULA   •   CHECKBOX = ✓ / 1 / x   •   TODAY = Ctrl+;",
):
    """Render a subtle 1-line Retro-HUD legend along the bottom margin inside the print area."""
    ws.row_dimensions[row_idx].height = 15
    ws.merge_cells(start_row=row_idx, start_column=c1, end_row=row_idx, end_column=c2)
    ws.cell(row=row_idx, column=c1, value=text)
    rng = f"{get_column_letter(c1)}{row_idx}:{get_column_letter(c2)}{row_idx}"
    style_range(
        ws, rng, bg=PALETTE["chaos"], fg=PALETTE["dull"], sz=7.5, bold=False,
        align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT,
    )


def hide_empty_donut_track_label(series):
    """Show Completed % cleanly without labeling the inactive 100% grey track."""
    series.dLbls = DataLabelList()
    series.dLbls.showPercent = True
    series.dLbls.showVal = False
    series.dLbls.showCatName = False
    series.dLbls.showSerName = False
    series.dLbls.showLegendKey = False
    series.dLbls.dLbl = [
        DataLabel(idx=0, showPercent=True, showVal=False, showCatName=False, showSerName=False, showLegendKey=False),
        DataLabel(idx=1, showPercent=False, showVal=False, showCatName=False, showSerName=False, showLegendKey=False),
    ]


# ==============================================================================
# STYLING & CHART HELPERS
# ==============================================================================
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
def font(size=9.5, color=PALETTE["cloud"], bold=False, italic=False, strike=False, family=None):
    return Font(name=family or FONT_FAMILY, size=size, color=color, bold=bold, italic=italic, strike=strike)


def paint_canvas(ws, max_row, max_col, bg_color=PALETTE["chaos"]):
    ws.views.sheetView[0].showGridLines = False
    ws.views.sheetView[0].showRuler = False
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
            size=sz if sz is not None else 9.5,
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
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.15
    ws.page_margins.bottom = 0.15


def rich_text_props(color_hex, size_pt=9, bold=True, spc=0, font_name=None):
    cp = CharacterProperties(
        sz=int(size_pt * 100),
        b=bold,
        spc=spc,
        solidFill=color_hex,
        latin=DrawFont(typeface=font_name or FONT_FAMILY),
    )
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def style_chart_mono(
    chart,
    title_text=None,
    title_color=PALETTE["cloud"],
    show_legend=False,
    hide_x=False,
    hide_y=False,
):
    """Dark Shoe Wax (#2B2B2B) chart cards with Thunder (#4D4D4D) hairlines."""
    chart.visible_cells_only = False
    if title_text:
        chart.title = title_text
        if chart.title and chart.title.tx and chart.title.tx.rich:
            for p in chart.title.tx.rich.p:
                p.pPr = ParagraphProperties(
                    defRPr=CharacterProperties(sz=950, b=True, spc=60, solidFill=title_color, latin=DrawFont(typeface=HUD_FONT))
                )
                for r in p.r:
                    r.rPr = CharacterProperties(sz=950, b=True, spc=60, solidFill=title_color, latin=DrawFont(typeface=HUD_FONT))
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
        chart.legend.position = "b"
        chart.legend.txPr = rich_text_props(PALETTE["dust"], size_pt=8, bold=False)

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


def anchor_chart(ws, chart, c1, r1, c2, r2):
    """Lock chart bounds directly to exact spreadsheet cell edges (1-indexed inclusive)."""
    anchor = TwoCellAnchor(
        _from=AnchorMarker(col=c1 - 1, colOff=0, row=r1 - 1, rowOff=0),
        to=AnchorMarker(col=c2, colOff=0, row=r2, rowOff=0),
    )
    ws.add_chart(chart, anchor)


def add_nav_bar(ws, active_tab, custom_spans=None):
    if custom_spans is None:
        tabs = [
            ("Daily Habit Tracker",  "[01] HABITS",    2,  3),
            ("Task Tracker",         "[02] TASKS",     4,  5),
            ("Planner & Schedule",   "[03] PLANNER",   6,  7),
            ("Sleep & Wellness Log", "[04] SLEEP LOG", 8,  9),
            ("Bills & Finance",      "[05] BILLS",    10, 11),
            ("Monthly Calendar",     "[06] CALENDAR", 12, 13),
            ("Monthly Dashboard",    "[07] MONTHLY",  14, 14),
            ("Annual Dashboard",     "[08] ANNUAL",   15, 15),
        ]
    else:
        tabs = custom_spans

    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 28
    for sheet_name, label, c1, c2 in tabs:
        if c2 > c1:
            ws.merge_cells(start_row=2, start_column=c1, end_row=2, end_column=c2)
        is_active = sheet_name == active_tab
        disp_lbl = f"▸ {label}" if is_active else label
        ws.cell(row=2, column=c1, value=f'=HYPERLINK("#\'{sheet_name}\'!A1","{disp_lbl}")')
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


def protect_sheet(ws, unlocked_ranges, allow_filter=False):
    """Enable password-free sheet protection while unlocking only input wells."""
    unlocked = Protection(locked=False)
    for rng in unlocked_ranges:
        cells = ws[rng]
        if not isinstance(cells, tuple):
            cells.protection = unlocked
        else:
            for row in cells:
                if isinstance(row, tuple):
                    for cell in row:
                        cell.protection = unlocked
                else:
                    row.protection = unlocked
    ws.protection.sheet = True
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = False
    ws.protection.autoFilter = not allow_filter
    ws.protection.sort = not allow_filter
    ws.protection.objects = False


# ==============================================================================
# BUILD WORKBOOK
# ==============================================================================
def build_workbook(output_path="Horizon.xlsx"):
    wb = openpyxl.Workbook()

    ws_daily = wb.active
    ws_daily.title = "Daily Habit Tracker"
    ws_daily.sheet_properties.tabColor = PALETTE["shoewax"]

    ws_tasks = wb.create_sheet("Task Tracker")
    ws_tasks.sheet_properties.tabColor = PALETTE["elev_sub"]

    ws_planner = wb.create_sheet("Planner & Schedule")
    ws_planner.sheet_properties.tabColor = PALETTE["shoewax"]

    ws_sleep = wb.create_sheet("Sleep & Wellness Log")
    ws_sleep.sheet_properties.tabColor = PALETTE["elev_sub"]

    ws_bills = wb.create_sheet("Bills & Finance")
    ws_bills.sheet_properties.tabColor = PALETTE["shoewax"]

    ws_cal = wb.create_sheet("Monthly Calendar")
    ws_cal.sheet_properties.tabColor = PALETTE["crimson"]

    ws_dash = wb.create_sheet("Monthly Dashboard")
    ws_dash.sheet_properties.tabColor = PALETTE["exub"]

    ws_annual = wb.create_sheet("Annual Dashboard")
    ws_annual.sheet_properties.tabColor = PALETTE["orange"]

    ws_eng = wb.create_sheet("Telemetry_Engine")
    ws_eng.sheet_properties.tabColor = PALETTE["chaos"]

    build_telemetry_engine(ws_eng)
    build_daily_tracker(ws_daily)
    build_sleep_log(ws_sleep)
    build_task_tracker(ws_tasks)
    build_monthly_calendar(ws_cal)
    build_planner_schedule(ws_planner)
    build_bills_finance(ws_bills)
    build_monthly_dashboard(ws_dash)
    build_annual_dashboard(ws_annual)

    ws_eng.sheet_state = "hidden"
    ws_eng.protection.sheet = True
    wb.security.lockStructure = True

    protect_sheet(ws_daily, ["O4:Q4", "R4:S4", "V4", "AE4:AM4", "C16:E30", "F16:AJ30"])
    protect_sheet(ws_tasks, ["B13:P47"], allow_filter=True)
    ws_tasks.protection.sort = False
    protect_sheet(ws_cal, [])
    protect_sheet(ws_planner, ["B11:I30", "K11:Q30"])
    protect_sheet(ws_sleep, ["I6:O6", "D11:E41"])
    protect_sheet(ws_bills, ["N4", "L7", "B11:M30", "P11:Q30"])
    protect_sheet(ws_dash, [])
    protect_sheet(ws_annual, ["G10:J21"])

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    for sheet in (ws_dash, ws_daily, ws_sleep, ws_tasks, ws_cal, ws_planner, ws_bills, ws_annual):
        sheet.views.sheetView[0].showZeros = True
        sheet.views.sheetView[0].showRuler = False
        sheet.views.sheetView[0].zoomScale = 80

    ws_dash.print_area = "A1:Q45"
    ws_daily.print_area = "A1:AN39"
    ws_sleep.print_area = "A1:AE57"
    ws_tasks.print_area = "A1:Q51"
    ws_cal.print_area = "A1:Q37"
    ws_planner.print_area = "A1:R34"
    ws_bills.print_area = "A1:R47"
    ws_annual.print_area = "A1:P37"

    for ws_obj, cell_ref in [
        (ws_dash, "B4"),
        (ws_daily, "C16"),
        (ws_sleep, "D11"),
        (ws_tasks, "D13"),
        (ws_cal, "C11"),
        (ws_planner, "B11"),
        (ws_bills, "B11"),
        (ws_annual, "G10"),
    ]:
        ws_obj.views.sheetView[0].selection[0].activeCell = cell_ref
        ws_obj.views.sheetView[0].selection[0].sqref = cell_ref

    wb.save(output_path)
    return output_path


# ------------------------------------------------------------------------------
# TELEMETRY_ENGINE
# ------------------------------------------------------------------------------
def build_telemetry_engine(ws):
    ws.views.sheetView[0].showGridLines = True
    ws["A1"] = "HORIZON TELEMETRY ENGINE (DO NOT DELETE)"

    ws["A2"] = "Active Habits"
    ws["B2"] = "=COUNTA('Daily Habit Tracker'!C16:C30)"
    ws["A4"] = "Elapsed Days"
    ws["B4"] = "=MIN(IF(DAY('Daily Habit Tracker'!$W$4)=1,DAY(EOMONTH('Daily Habit Tracker'!$W$4,0)),31),MAX(F4:AJ4))"
    ws["A5"] = "Completed Check-ins"
    ws["B5"] = "=SUM('Daily Habit Tracker'!F32:AJ32)"
    ws["A6"] = "Total Goal Sum"
    ws["B6"] = "=SUM(O85:O99)"
    ws["A7"] = "Possible Elapsed"
    ws["B7"] = "=B2*B4"
    ws["A8"] = "Monthly Completion %"
    ws["B8"] = "=IF(B7=0,0,B5/B7)"
    ws["A9"] = "Goal Target Attainment %"
    ws["B9"] = "=IF(B6=0,B8,MIN(1,B5/B6))"
    ws["A10"] = "Today Date"
    ws["B10"] = "=TODAY()"

    for d in range(1, 32):
        col_idx = 5 + d
        col = get_column_letter(col_idx)
        ws.cell(row=3, column=col_idx, value=f"D{d:02d}")
        rng_d = f"'Daily Habit Tracker'!{col}16:{col}30"
        ws.cell(row=4, column=col_idx, value=f"=IF({count_checked(rng_d)}>0,{d},0)")

    for r in HABIT_ROWS:
        ws.cell(row=r, column=3, value=f"='Daily Habit Tracker'!C{r}")
        for d in range(1, 32):
            col_idx = 5 + d
            col = get_column_letter(col_idx)
            prev_col = get_column_letter(col_idx - 1)
            ref_cell = f"'Daily Habit Tracker'!{col}{r}"
            if d == 1:
                ws.cell(row=r, column=col_idx, value=f"=IF({is_checked(ref_cell)},1,0)")
            else:
                ws.cell(row=r, column=col_idx, value=f"=IF({is_checked(ref_cell)},{prev_col}{r}+1,0)")

    ws["B34"] = "Segment"; ws["C34"] = "Value"
    ws["B35"] = "Completed"; ws["C35"] = "=B8"
    ws["B36"] = "Remaining"; ws["C36"] = "=1-C35"

    ws["B39"] = "Week"; ws["C39"] = "Completed"; ws["D39"] = "Possible"; ws["E39"] = "Done %"; ws["F39"] = "Remaining %"
    wk_cols = [
        ("Week 1", "F",  "L",  "=7*$B$2"),
        ("Week 2", "M",  "S",  "=7*$B$2"),
        ("Week 3", "T",  "Z",  "=7*$B$2"),
        ("Week 4", "AA", "AG", "=7*$B$2"),
        ("Week 5", "AH", "AJ", "=IF(DAY('Daily Habit Tracker'!$W$4)=1,MAX(0,DAY(EOMONTH('Daily Habit Tracker'!$W$4,0))-28),3)*$B$2"),
    ]
    for idx, (wn, cs, ce, poss_fml) in enumerate(wk_cols, start=40):
        ws.cell(row=idx, column=2, value=wn)
        ws.cell(row=idx, column=3, value=f"=SUM('Daily Habit Tracker'!{cs}32:{ce}32)")
        ws.cell(row=idx, column=4, value=poss_fml)
        ws.cell(row=idx, column=5, value=f"=IFERROR(C{idx}/D{idx},0)")
        ws.cell(row=idx, column=6, value=f"=1-E{idx}")

    for idx in range(5):
        r_eng = 40 + idx
        c_lbl = 8 + idx * 2
        c_val = c_lbl + 1
        ws.cell(row=39, column=c_lbl, value=f"W{idx+1} Seg")
        ws.cell(row=39, column=c_val, value=f"W{idx+1}")
        ws.cell(row=40, column=c_lbl, value="Done")
        ws.cell(row=40, column=c_val, value=f"=E{r_eng}")
        ws.cell(row=41, column=c_lbl, value="Left")
        ws.cell(row=41, column=c_val, value=f"=F{r_eng}")

    ws["B46"] = "Day"; ws["C46"] = "Daily %"
    for d in range(1, 32):
        r = 46 + d
        col = get_column_letter(5 + d)
        ws.cell(row=r, column=2, value=f"='Daily Habit Tracker'!{col}14")
        ws.cell(row=r, column=3, value=f"='Daily Habit Tracker'!{col}31")

    ws["B84"] = "Rank"; ws["C84"] = "Score"; ws["D84"] = "Habit"; ws["E84"] = "% Done"; ws["F84"] = "Done"; ws["G84"] = "Goal"
    ws["J84"] = "SrcHabit"; ws["K84"] = "SrcPct"; ws["L84"] = "TieScore"; ws["M84"] = "SrcDone"; ws["N84"] = "SrcGoal"; ws["O84"] = "EffGoal"

    for i, src_r in enumerate(HABIT_ROWS):
        r = 85 + i
        rk = i + 1
        ws.cell(row=r, column=10, value=f'=IF(\'Daily Habit Tracker\'!C{src_r}="","",\'Daily Habit Tracker\'!C{src_r})')
        ws.cell(row=r, column=11, value=f'=IF(\'Daily Habit Tracker\'!C{src_r}="",-1,\'Daily Habit Tracker\'!AK{src_r})')
        ws.cell(row=r, column=12, value=f"=K{r}+(20-{rk})*0.00001")
        ws.cell(row=r, column=13, value=f"={count_checked(chr(39)+'Daily Habit Tracker'+chr(39)+'!F'+str(src_r)+':AJ'+str(src_r))}")
        ws.cell(row=r, column=14, value=f'=IF(\'Daily Habit Tracker\'!E{src_r}="",0,IF(ISNUMBER(\'Daily Habit Tracker\'!E{src_r}),\'Daily Habit Tracker\'!E{src_r},IFERROR(VALUE(\'Daily Habit Tracker\'!E{src_r}),0)))')
        ws.cell(row=r, column=15, value=f'=IF(J{r}="",0,IF(N{r}>0,N{r},$B$4))')

        ws.cell(row=r, column=2, value=rk)
        ws.cell(row=r, column=3, value=f"=LARGE($L$85:$L$99,B{r})")
        ws.cell(row=r, column=4, value=f'=IF(INDEX($K$85:$K$99,MATCH(C{r},$L$85:$L$99,0))<0,"",INDEX($J$85:$J$99,MATCH(C{r},$L$85:$L$99,0)))')
        ws.cell(row=r, column=5, value=f'=IF(D{r}="",0,INDEX($K$85:$K$99,MATCH(C{r},$L$85:$L$99,0)))')
        ws.cell(row=r, column=6, value=f"=INDEX($M$85:$M$99,MATCH(C{r},$L$85:$L$99,0))")
        ws.cell(row=r, column=7, value=f"=INDEX($N$85:$N$99,MATCH(C{r},$L$85:$L$99,0))")

    # Habit Priority Summary (B101:D104)
    ws["B101"] = "HabitPriority"; ws["C101"] = "Count"; ws["D101"] = "AvgPct"
    for idx, hp_name in enumerate(["High", "Medium", "Low"], start=102):
        ws.cell(row=idx, column=2, value=hp_name)
        ws.cell(row=idx, column=3, value=f'=COUNTIFS(\'Daily Habit Tracker\'!$C$16:$C$30,"<>",\'Daily Habit Tracker\'!$D$16:$D$30,B{idx})')
        ws.cell(row=idx, column=4, value=f'=IFERROR(AVERAGEIFS(\'Daily Habit Tracker\'!$AK$16:$AK$30,\'Daily Habit Tracker\'!$C$16:$C$30,"<>",\'Daily Habit Tracker\'!$D$16:$D$30,B{idx}),0)')

    ws["AQ4"] = "Priority"; ws["AR4"] = "Count"
    for idx, p_name in enumerate(["Urgent", "High", "Medium", "Low"], start=5):
        ws.cell(row=idx, column=43, value=p_name)
        ws.cell(row=idx, column=44, value=f"=COUNTIFS('Task Tracker'!$D$13:$D$47,\"<>\",'Task Tracker'!$F$13:$F$47,AQ{idx})")

    ws["AQ11"] = "Status"; ws["AR11"] = "Count"
    ws.cell(row=12, column=43, value="Complete")
    ws.cell(row=12, column=44, value="=SUM($CA$13:$CA$47)")
    not_done_mask = "($CA$13:$CA$47=0)"
    for idx, s_name in enumerate(["In Progress", "Review", "On Hold", "New"], start=13):
        ws.cell(row=idx, column=43, value=s_name)
        if s_name == "New":
            ws.cell(
                row=idx, column=44,
                value=f"=SUMPRODUCT(--(('Task Tracker'!$D$13:$D$47<>\"\")*{not_done_mask}*(('Task Tracker'!$G$13:$G$47=\"New\")+('Task Tracker'!$G$13:$G$47=\"\")+(('Task Tracker'!$G$13:$G$47=\"Complete\")*($CB$13:$CB$47=1))>0)))",
            )
        else:
            ws.cell(
                row=idx, column=44,
                value=f"=SUMPRODUCT(--(('Task Tracker'!$D$13:$D$47<>\"\")*{not_done_mask}*('Task Tracker'!$G$13:$G$47=AQ{idx})*($CB$13:$CB$47=0)))",
            )

    ws["AS12"] = "UrgentPendingFlag"
    for r in range(13, 48):
        ws.cell(
            row=r, column=45,
            value=f'=IF(AND(\'Task Tracker\'!D{r}<>"",\'Task Tracker\'!F{r}="Urgent",CA{r}=0),1,0)',
        )

    ws["AQ19"] = "Annual Seg"; ws["AR19"] = "Value"
    ws["AQ20"] = "Completed"; ws["AR20"] = "=AVERAGE('Annual Dashboard'!C10:'Annual Dashboard'!C21)"
    ws["AQ21"] = "Remaining"; ws["AR21"] = "=1-AR20"

    ws["AQ31"] = "Task Category"; ws["AR31"] = "Count"
    for idx, tc_name in enumerate(TASK_CATEGORIES_LIST, start=32):
        ws.cell(row=idx, column=43, value=tc_name)
        ws.cell(row=idx, column=44, value=f"=COUNTIFS('Task Tracker'!$D$13:$D$47,\"<>\",'Task Tracker'!$H$13:$H$47,AQ{idx})")

    ws["AQ39"] = "Task Seg"; ws["AR39"] = "Rate"
    ws["AQ40"] = "Done";     ws["AR40"] = "=IF(AR49=0,0,'Task Tracker'!B7)"
    ws["AQ41"] = "Open";     ws["AR41"] = "=1-AR40"

    ws["AQ48"] = "Metric";           ws["AR48"] = "Value"
    ws["AQ49"] = "TotalTasks";       ws["AR49"] = "=COUNTA('Task Tracker'!$D$13:$D$47)"
    ws["AQ50"] = "DoneTasks";        ws["AR50"] = "=AR12"
    ws["AQ51"] = "OpenTasks";        ws["AR51"] = "=AR49-AR50"
    ws["AQ52"] = "DueTodayTasks";    ws["AR52"] = "=COUNTIF(BK13:BK47,B10)"
    ws["AQ53"] = "OverdueTasks";     ws["AR53"] = '=COUNTIFS(BK13:BK47,">0",BK13:BK47,"<"&B10)'
    ws["AQ54"] = "EventsTotal";      ws["AR54"] = "=COUNTA('Planner & Schedule'!$C$11:$C$30)"
    ws["AQ55"] = "EventsDone";       ws["AR55"] = f"={count_checked(chr(39) + 'Planner & Schedule' + chr(39) + '!$I$11:$I$30')}"
    ws["AQ56"] = "BillsPaidPct";     ws["AR56"] = "=IFERROR('Bills & Finance'!E7/'Bills & Finance'!B7,0)"
    ws["AQ57"] = "OpenEvents";       ws["AR57"] = "=AR54-AR55"

    # Task Owner & Timing Telemetry (AQ59:AR71)
    ws["AQ59"] = "Task Owner"; ws["AR59"] = "Count"
    for idx, ow_name in enumerate(["Me", "Team", "Work", "Home"], start=60):
        ws.cell(row=idx, column=43, value=ow_name)
        ws.cell(row=idx, column=44, value=f'=COUNTIFS(\'Task Tracker\'!$D$13:$D$47,"<>",\'Task Tracker\'!$J$13:$J$47,AQ{idx})')
    ws.cell(row=64, column=43, value="Other")
    ws.cell(row=64, column=44, value="=MAX(0,AR49-SUM(AR60:AR63))")

    ws["AQ66"] = "TimingMetric"; ws["AR66"] = "Value"
    ws["AQ67"] = "AvgTurnaroundDays"; ws["AR67"] = "=IFERROR(AVERAGE(BW13:BW47),0)"
    ws["AQ68"] = "OnTimeRate";        ws["AR68"] = "=IFERROR(AVERAGE(BX13:BX47),0)"
    ws["AQ69"] = "OnTimeCount";       ws["AR69"] = "=COUNT(BX13:BX47)"
    ws["AQ70"] = "DailyTasksTotal";   ws["AR70"] = '=SUMPRODUCT(--((\'Task Tracker\'!$D$13:$D$47<>"")*((\'Task Tracker\'!$I$13:$I$47="Daily Task")+(\'Task Tracker\'!$H$13:$H$47="Daily Task")>0)))'
    ws["AQ71"] = "DailyTasksDone";    ws["AR71"] = '=SUMPRODUCT(--((\'Task Tracker\'!$D$13:$D$47<>"")*((\'Task Tracker\'!$I$13:$I$47="Daily Task")+(\'Task Tracker\'!$H$13:$H$47="Daily Task")>0)*($CA$13:$CA$47=1)))'

    # Bills by Category Telemetry from [05] BILLS (AQ82:AT89)
    ws["AQ82"] = "BillCategory"; ws["AR82"] = "Actual"; ws["AS82"] = "Paid"; ws["AT82"] = "Count"
    bill_cats = ["Housing", "Utilities", "Subscriptions", "Health", "Living", "Debt", "Other"]
    for idx, bc_name in enumerate(bill_cats, start=83):
        ws.cell(row=idx, column=43, value=bc_name)
        ws.cell(row=idx, column=44, value=f"=SUMIFS('Bills & Finance'!$K$11:$K$30,'Bills & Finance'!$G$11:$G$30,AQ{idx})")
        ws.cell(
            row=idx, column=45,
            value=f"=SUMPRODUCT(('Bills & Finance'!$G$11:$G$30=AQ{idx})*(('Bills & Finance'!$M$11:$M$30=TRUE)+('Bills & Finance'!$M$11:$M$30=1)+('Bills & Finance'!$M$11:$M$30=\"x\")+('Bills & Finance'!$M$11:$M$30=\"X\")+('Bills & Finance'!$M$11:$M$30=\"✓\")>0),'Bills & Finance'!$K$11:$K$30)",
        )
        ws.cell(row=idx, column=46, value=f"=COUNTIFS('Bills & Finance'!$C$11:$C$30,\"<>\",'Bills & Finance'!$G$11:$G$30,AQ{idx})")

    months = ["January","February","March","April","May","June","July","August","September","October","November","December"]
    ws["AT4"] = "Months"
    for i, m in enumerate(months, start=5):
        ws.cell(row=i, column=46, value=m)

    ws["AU4"] = "Priorities"
    for i, v in enumerate(["Urgent","High","Medium","Low"], start=5):
        ws.cell(row=i, column=47, value=v)

    ws["AV4"] = "Statuses"
    for i, v in enumerate(["New","In Progress","Review","On Hold","Complete"], start=5):
        ws.cell(row=i, column=48, value=v)

    ws["AW4"] = "Categories"
    for i, v in enumerate(TASK_CATEGORIES_LIST, start=5):
        ws.cell(row=i, column=49, value=v)

    ws["AX4"] = "BillCategories"
    for i, v in enumerate(bill_cats, start=5):
        ws.cell(row=i, column=50, value=v)

    ws["AY4"] = "Check"; ws["AY5"] = "✓"

    ws["AZ4"] = "Bedtime"
    bed_times = [
        datetime.time(20, 0), datetime.time(20, 30), datetime.time(21, 0), datetime.time(21, 30),
        datetime.time(22, 0), datetime.time(22, 30), datetime.time(23, 0), datetime.time(23, 30),
        datetime.time(0, 0),  datetime.time(0, 30),  datetime.time(1, 0),  datetime.time(1, 30),
        datetime.time(2, 0),  datetime.time(2, 30),  datetime.time(3, 0),
    ]
    for i, t in enumerate(bed_times, start=5):
        c = ws.cell(row=i, column=52, value=t); c.number_format = "h:mm AM/PM"

    ws["BA4"] = "WakeTime"
    wake_times = [
        datetime.time(4, 0),  datetime.time(4, 30),  datetime.time(5, 0),  datetime.time(5, 30),
        datetime.time(6, 0),  datetime.time(6, 30),  datetime.time(7, 0),  datetime.time(7, 30),
        datetime.time(8, 0),  datetime.time(8, 30),  datetime.time(9, 0),  datetime.time(9, 30),
        datetime.time(10, 0), datetime.time(10, 30), datetime.time(11, 0), datetime.time(11, 30),
        datetime.time(12, 0),
    ]
    for i, t in enumerate(wake_times, start=5):
        c = ws.cell(row=i, column=53, value=t); c.number_format = "h:mm AM/PM"

    ws["BB4"] = "Years"
    for i, yr in enumerate(range(2025, 2033), start=5):
        ws.cell(row=i, column=54, value=yr)

    ws["BC4"] = "HabitPriorities"
    for i, hp in enumerate(["High", "Medium", "Low"], start=5):
        ws.cell(row=i, column=55, value=hp)

    ws["BD4"] = "Currencies"
    currencies = ["$", "₹", "€", "£", "¥", "A$", "C$", "CHF"]
    for i, cur in enumerate(currencies, start=5):
        ws.cell(row=i, column=56, value=cur)

    ws["CF4"] = "DaysOfMonth"
    for d_num in range(1, 32):
        ws.cell(row=4 + d_num, column=84, value=d_num)

    ws["BE4"] = "Ratings1to5"
    for i, v in enumerate([1, 2, 3, 4, 5], start=5):
        ws.cell(row=i, column=57, value=v)

    ws["BF4"] = "WaterGlasses"
    for i, v in enumerate([0, 2, 4, 6, 7, 8, 9, 10, 12, 14, 16, 20], start=5):
        ws.cell(row=i, column=58, value=v)

    ws["BG4"] = "GoalDays"
    for i, v in enumerate([5, 10, 15, 20, 21, 25, 28, 30, 31], start=5):
        ws.cell(row=i, column=59, value=v)

    ws["BH4"] = "TimeSlots"
    slot_idx = 5
    for hr in range(6, 23):
        for mn in (0, 30):
            if hr == 22 and mn == 30:
                continue
            c = ws.cell(row=slot_idx, column=60, value=datetime.time(hr, mn))
            c.number_format = "h:mm AM/PM"
            slot_idx += 1

    ws["BI4"] = "TaskProgress"
    for i, pct in enumerate([0.0, 0.25, 0.5, 0.75, 1.0], start=5):
        c = ws.cell(row=i, column=61, value=pct)
        c.number_format = "0%"

    ws["BJ4"] = "OwnerPresets"
    for i, ow in enumerate(["Me", "Team", "Work", "Home"], start=5):
        ws.cell(row=i, column=62, value=ow)

    # Indexed open-item due dates & Task execution timing
    ws["BK12"] = "OpenTaskDueDate"
    ws["BN12"] = "FocusScore"
    ws["BW12"] = "TurnaroundDays"
    ws["BX12"] = "OnTimeFlag"
    ws["BY12"] = "ProgNumBlank"
    ws["BZ12"] = "ProgNumZero"
    ws["CA12"] = "EffectiveDone"
    ws["CB12"] = "IsExpired"
    for idx, r in enumerate(range(13, 48)):
        ws.cell(row=r, column=78, value=f'=IF(\'Task Tracker\'!N{r}="",0,IF(ISNUMBER(\'Task Tracker\'!N{r}),\'Task Tracker\'!N{r},IFERROR(VALUE(\'Task Tracker\'!N{r}),0)))')
        ws.cell(
            row=r, column=80,
            value=(
                f'=IF(\'Task Tracker\'!P{r}="",0,'
                f'IF(OR(\'Task Tracker\'!I{r}="Daily Task",\'Task Tracker\'!H{r}="Daily Task"),IF(\'Task Tracker\'!P{r}<$B$10,1,0),'
                f'IF(\'Task Tracker\'!I{r}="Weekly",IF(\'Task Tracker\'!P{r}<($B$10-WEEKDAY($B$10,1)+1),1,0),0)))'
            ),
        )
        raw_done = f"OR({is_checked(f'\'Task Tracker\'!B{r}')},'Task Tracker'!G{r}=\"Complete\",BZ{r}>=1)"
        ws.cell(row=r, column=79, value=f'=IF(AND(\'Task Tracker\'!D{r}<>"",{raw_done},CB{r}=0),1,0)')
        ws.cell(row=r, column=77, value=f'=IF(\'Task Tracker\'!N{r}="","",IF(CB{r}=1,0,BZ{r}))')
        open_cond = f'AND(\'Task Tracker\'!D{r}<>"",CA{r}=0)'
        ws.cell(row=r, column=63, value=f'=IF(AND({open_cond},\'Task Tracker\'!L{r}<>""),\'Task Tracker\'!L{r},"")')
        due_expr = f'IF(\'Task Tracker\'!L{r}<>"",100000-\'Task Tracker\'!L{r},IF(OR(\'Task Tracker\'!I{r}="Daily Task",\'Task Tracker\'!H{r}="Daily Task"),100000-$B$10,1000))'
        pri_expr = f'IF(\'Task Tracker\'!F{r}="Urgent",500,IF(\'Task Tracker\'!F{r}="High",200,IF(\'Task Tracker\'!F{r}="Medium",50,0)))'
        tie_val = round((50 - idx) * 0.0001, 4)
        ws.cell(row=r, column=66, value=f'=IF({open_cond},{due_expr}+{pri_expr}+{tie_val},-1)')
        ws.cell(row=r, column=75, value=f'=IF(AND(\'Task Tracker\'!K{r}<>"",\'Task Tracker\'!P{r}<>""),MAX(0,\'Task Tracker\'!P{r}-\'Task Tracker\'!K{r}),"")')
        ws.cell(row=r, column=76, value=f'=IF(AND(\'Task Tracker\'!D{r}<>"",\'Task Tracker\'!L{r}<>"",\'Task Tracker\'!P{r}<>"",CA{r}=1),IF(\'Task Tracker\'!P{r}<=\'Task Tracker\'!L{r},1,0),"")')

    # Top 5 Active Focus Queue (BO..BU, rows 13..17)
    for col_i, h_txt in [(67,"FocusRank"),(68,"Score"),(69,"Task"),(70,"Priority"),(71,"Due"),(72,"Left"),(73,"Status")]:
        ws.cell(row=12, column=col_i, value=h_txt)
    for rk in range(1, 6):
        rr = 12 + rk
        ws.cell(row=rr, column=67, value=rk)
        ws.cell(row=rr, column=68, value=f"=LARGE($BN$13:$BN$47,BO{rr})")
        ws.cell(row=rr, column=69, value=f'=IF(BP{rr}<0,"",INDEX(\'Task Tracker\'!$D$13:$D$47,MATCH(BP{rr},$BN$13:$BN$47,0)))')
        for col_i, src_col in [(70,"F"),(71,"L"),(72,"M"),(73,"G")]:
            idx_expr = f"INDEX('Task Tracker'!${src_col}$13:${src_col}$47,MATCH(BP{rr},$BN$13:$BN$47,0))"
            ws.cell(row=rr, column=col_i, value=f'=IF(BQ{rr}="","",IF({idx_expr}="","—",{idx_expr}))')

    # Indexed open bills from [05] BILLS (20 rows: 11..30)
    ws["BL10"] = "OpenBillDueDate"
    for r in range(11, 31):
        bill_open = f'AND(\'Bills & Finance\'!C{r}<>"",NOT({is_checked(f"\'Bills & Finance\'!M{r}")}))'
        ws.cell(row=r, column=64, value=f'=IF(AND({bill_open},\'Bills & Finance\'!B{r}<>""),\'Bills & Finance\'!B{r},"")')

    # Indexed open events from [03] PLANNER (20 rows: 11..30)
    ws["BM10"] = "OpenEventDate"
    for r in range(11, 31):
        ws.cell(
            row=r, column=65,
            value=f'=IF(AND(\'Planner & Schedule\'!C{r}<>"",\'Planner & Schedule\'!B{r}<>"",NOT({is_checked(f"\'Planner & Schedule\'!I{r}")})),\'Planner & Schedule\'!B{r},"")',
        )


# ------------------------------------------------------------------------------
# 1. MONTHLY DASHBOARD
# ------------------------------------------------------------------------------
def build_monthly_dashboard(ws):
    paint_canvas(ws, 45, 17)
    configure_page(ws, landscape=True, fit_height=1)

    for c in range(2, 17):
        ws.column_dimensions[get_column_letter(c)].width = 15.5 if c == 12 else 11.75
    ws.column_dimensions["A"].width = 2.5
    ws.column_dimensions["Q"].width = 2.5

    nav_spans_md = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  3),
        ("Task Tracker",         "[02] TASKS",     4,  5),
        ("Planner & Schedule",   "[03] PLANNER",   6,  7),
        ("Sleep & Wellness Log", "[04] SLEEP LOG", 8,  9),
        ("Bills & Finance",      "[05] BILLS",    10, 11),
        ("Monthly Calendar",     "[06] CALENDAR", 12, 12),
        ("Monthly Dashboard",    "[07] MONTHLY",  13, 14),
        ("Annual Dashboard",     "[08] ANNUAL",   15, 16),
    ]
    add_nav_bar(ws, "Monthly Dashboard", custom_spans=nav_spans_md)

    ws.row_dimensions[3].height = 10
    for r in range(4, 12):
        ws.row_dimensions[r].height = 19.5

    # Top Left Hero Month Card (Click Month badge to jump directly to Month/Year/Day selectors in [01])
    make_card_box(ws, 4, 2, 11, 4, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:D5"); ws["B4"] = '=HYPERLINK("#\'Daily Habit Tracker\'!O4",UPPER(\'Daily Habit Tracker\'!O4)&" ▸")'
    hero_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "thick"), bottom=side(PALETTE["hairline"]))
    style_range(ws, "B4:D5", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=17, bold=True, align=Alignment(horizontal="center", vertical="center"), border=hero_hdr_bdr, font_name=HUD_FONT)
    add_tip(ws, "B4:D5", "Active Month", "Click to jump to [01] HABITS to pick Month, Year & Day.")

    hero_rows = [
        (6,  "YEAR",   "='Daily Habit Tracker'!R4", None,       PALETTE["cloud"]),
        (7,  "HABITS", "=Telemetry_Engine!B8",       "0.0%",     PALETTE["orange"]),
        (8,  "TASKS",  "='Task Tracker'!B7",         "0.0%",     PALETTE["yellow"]),
        (9,  "SLEEP",  "='Sleep & Wellness Log'!B6",  '0.0" hrs"', PALETTE["cloud"]),
        (10, "BILLS",  "=Telemetry_Engine!AR56",     "0.0%",     PALETTE["dust"]),
        (11, "STATUS", '=IF(AND(Telemetry_Engine!B4=0,Telemetry_Engine!AR49=0),"READY",IF(Telemetry_Engine!B8>=0.75,"ON TRACK",IF(Telemetry_Engine!B8>=0.5,"STEADY","NEEDS LIFT")))', None, PALETTE["dust"]),
    ]
    for r, lbl, fml, nf, fg_c in hero_rows:
        bot_c = PALETTE["thunder"] if r == 11 else PALETTE["hairline"]
        ws[f"B{r}"] = lbl; ws.merge_cells(f"C{r}:D{r}"); ws[f"C{r}"] = fml
        style_range(ws, f"B{r}:B{r}", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"C{r}:D{r}", bg=PALETTE["shoewax"], fg=fg_c, sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt=nf, font_name=HUD_FONT)

    # Top Center: Smooth Area Wave Chart
    area_prog = AreaChart()
    area_prog.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=3, min_row=46, max_row=77), titles_from_data=True)
    area_prog.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=2, min_row=47, max_row=77))
    area_prog.y_axis.scaling.min = 0; area_prog.y_axis.scaling.max = 1; area_prog.y_axis.number_format = "0%"
    style_chart_mono(area_prog, "HORIZON  //  PROGRESS OVER TIME (DAILY WAVE)", PALETTE["cloud"], show_legend=False)
    if area_prog.series:
        s = area_prog.series[0]
        s.graphicalProperties.solidFill = PALETTE["choc"]
        s.graphicalProperties.line.solidFill = PALETTE["orange"]
        s.graphicalProperties.line.width = 26000
        if hasattr(s, "smooth"):
            s.smooth = True
    anchor_chart(ws, area_prog, 5, 4, 13, 11)

    # Top Right: Monthly Habits Donut Ring
    m_donut = DoughnutChart()
    m_donut.holeSize = 66
    m_donut.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=3, min_row=34, max_row=36), titles_from_data=True)
    m_donut.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=2, min_row=35, max_row=36))
    style_chart_mono(m_donut, "MONTHLY HABITS", PALETTE["cloud"], show_legend=True)
    if m_donut.series:
        dp0 = DataPoint(idx=0); dp0.graphicalProperties.solidFill = PALETTE["exub"]; dp0.graphicalProperties.line.solidFill = PALETTE["shoewax"]
        dp1 = DataPoint(idx=1); dp1.graphicalProperties.solidFill = PALETTE["thunder"]; dp1.graphicalProperties.line.solidFill = PALETTE["shoewax"]
        m_donut.series[0].dPt = [dp0, dp1]
        hide_empty_donut_track_label(m_donut.series[0])
        m_donut.series[0].dLbls.txPr = rich_text_props(PALETTE["cloud"], size_pt=8, bold=True)
    anchor_chart(ws, m_donut, 14, 4, 16, 11)

    # Monthly Intention / Quote Banner synced from Daily Habit Tracker FOCUS
    ws.row_dimensions[12].height = 8
    ws.row_dimensions[13].height = 20
    ws.row_dimensions[14].height = 8
    ws.merge_cells("B13:C13"); ws["B13"] = "[ FOCUS / QUOTE ]"
    ws.merge_cells("D13:P13"); ws["D13"] = '=IF(\'Daily Habit Tracker\'!AE4="","Start in [01] HABITS  —  Type habits, pick Month & Year, or set your monthly FOCUS quote",\'Daily Habit Tracker\'!AE4)'
    focus_bdr = Border(left=side(PALETTE["exub"], "medium"), right=side(PALETTE["thunder"]), top=side(PALETTE["thunder"]), bottom=side(PALETTE["thunder"]))
    style_range(ws, "B13:C13", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=focus_bdr, font_name=HUD_FONT)
    style_range(ws, "D13:P13", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=9.5, italic=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=box_border(PALETTE["thunder"]))

    for r in range(15, 33):
        ws.row_dimensions[r].height = 18

    hdr_accent = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))

    # Pillar 1 Left (B15:F32): Habit Consistency Rankings + Top 5 Habits
    bar_rank = BarChart()
    bar_rank.type = "bar"; bar_rank.gapWidth = 54
    bar_rank.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=5, min_row=84, max_row=99), titles_from_data=True)
    bar_rank.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=4, min_row=85, max_row=99))
    bar_rank.x_axis.scaling.orientation = "maxMin"
    bar_rank.y_axis.scaling.min = 0; bar_rank.y_axis.scaling.max = 1; bar_rank.y_axis.number_format = "0%"
    style_chart_mono(bar_rank, "HABIT CONSISTENCY RANKINGS", PALETTE["cloud"], show_legend=False)
    if bar_rank.series:
        bar_rank.series[0].graphicalProperties.solidFill = PALETTE["exub"]
        bar_rank.series[0].graphicalProperties.line.noFill = True
    anchor_chart(ws, bar_rank, 2, 15, 6, 25)

    ws.merge_cells("B27:F27"); ws["B27"] = "[ TOP 5 HABITS  //  AUTO FROM 01 ]"
    style_range(ws, "B27:F27", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=hdr_accent, font_name=HUD_FONT)
    for idx in range(5):
        r = 28 + idx
        eng_r = 85 + idx
        r_bg = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == 4 else PALETTE["hairline"]
        ws[f"B{r}"] = f"=Telemetry_Engine!B{eng_r}"
        ws.merge_cells(f"C{r}:E{r}"); ws[f"C{r}"] = f"=Telemetry_Engine!D{eng_r}"
        ws[f"F{r}"] = f'=IF(C{r}="","—",Telemetry_Engine!E{eng_r})'
        style_range(ws, f"B{r}:B{r}", bg=r_bg, fg=PALETTE["spanish"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"C{r}:E{r}", bg=r_bg, fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(bot_c=bot_c))
        style_range(ws, f"F{r}:F{r}", bg=r_bg, fg=PALETTE["dust"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt="0%", font_name=HUD_FONT)
    add_percent_tier_cf(ws, "F28:F32", font_sz=8.5)

    # Pillar 2 Center (G15:K32): Bills Spend by Category [05] + Task Command Snapshot
    bill_bar = BarChart()
    bill_bar.type = "bar"; bill_bar.gapWidth = 46
    bill_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=82, max_row=89), titles_from_data=True)
    bill_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=83, max_row=89))
    bill_bar.x_axis.scaling.orientation = "maxMin"
    bill_bar.y_axis.scaling.min = 0; bill_bar.y_axis.number_format = "#,##0.##"
    style_chart_mono(bill_bar, "BILLS BY CATEGORY  //  [05] LIVE", PALETTE["cloud"], show_legend=False)
    if bill_bar.series:
        pts = []
        for idx, sc in enumerate([PALETTE["crimson"], PALETTE["exub"], PALETTE["orange"], PALETTE["yellow"], PALETTE["exub"], PALETTE["copper"], PALETTE["thunder"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = sc; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        bill_bar.series[0].dPt = pts
    anchor_chart(ws, bill_bar, 7, 15, 11, 25)

    ws.merge_cells("G27:K27"); ws["G27"] = "[ TASK COMMAND SNAPSHOT  //  FROM 02 ]"
    style_range(ws, "G27:K27", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=hdr_accent, font_name=HUD_FONT)

    task_snap = [
        (28, "Total / Open",    '=Telemetry_Engine!AR49&" Total"', '=Telemetry_Engine!AR51&" Open"', None,  PALETTE["cloud"], PALETTE["dust"]),
        (29, "Done / On-Time",  '=Telemetry_Engine!AR50&" Done"',  '=IF(Telemetry_Engine!AR69=0,"—",TEXT(Telemetry_Engine!AR68,"0%")&" OT")', None, PALETTE["yellow"], PALETTE["orange"]),
        (30, "Today / Overdue", '=Telemetry_Engine!AR52&" Today"', '=Telemetry_Engine!AR53&" Late"', None, PALETTE["orange"], PALETTE["dust"]),
        (31, "Top Urgent",      "=IF('Task Tracker'!L4=\"\",\"All Clear\",'Task Tracker'!L4)", None, None, PALETTE["cloud"], PALETTE["cloud"]),
        (32, "Next Queue #1",   '=IF(Telemetry_Engine!BQ13="","All Clear",Telemetry_Engine!BQ13)', '=IF(Telemetry_Engine!BQ13="","—",Telemetry_Engine!BT13)', '0"d";-0"d";"TODAY";@', PALETTE["cloud"], PALETTE["orange"]),
    ]
    for r, lbl, v1, v2, nf2, fg1, fg2 in task_snap:
        r_bg = PALETTE["shoewax"] if r % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if r == 32 else PALETTE["hairline"]
        ws.merge_cells(f"G{r}:H{r}"); ws[f"G{r}"] = lbl
        style_range(ws, f"G{r}:H{r}", bg=r_bg, fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c))
        if v2 is None:
            ws.merge_cells(f"I{r}:K{r}"); ws[f"I{r}"] = v1
            style_range(ws, f"I{r}:K{r}", bg=r_bg, fg=fg1, sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c))
        else:
            ws.merge_cells(f"I{r}:J{r}"); ws[f"I{r}"] = v1; ws[f"K{r}"] = v2
            style_range(ws, f"I{r}:J{r}", bg=r_bg, fg=fg1, sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), font_name=HUD_FONT)
            style_range(ws, f"K{r}:K{r}", bg=r_bg, fg=fg2, sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt=nf2, font_name=HUD_FONT)
    ws.conditional_formatting.add(
        "K30:K30",
        FormulaRule(formula=['INDIRECT("Telemetry_Engine!$AR$53")>0'], fill=fill(PALETTE["crimson"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )

    # Pillar 3 Right (L15:P32): Tasks by Owner [02] + Wellness & Planner Snapshot
    owner_bar = BarChart()
    owner_bar.type = "bar"; owner_bar.gapWidth = 46
    owner_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=59, max_row=64), titles_from_data=True)
    owner_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=60, max_row=64))
    owner_bar.x_axis.scaling.orientation = "maxMin"
    owner_bar.y_axis.scaling.min = 0; owner_bar.y_axis.majorUnit = 1; owner_bar.y_axis.number_format = "#,##0"
    style_chart_mono(owner_bar, "TASKS BY OWNER  //  [02] LIVE", PALETTE["cloud"], show_legend=False)
    if owner_bar.series:
        pts = []
        for idx, cc in enumerate([PALETTE["exub"], PALETTE["orange"], PALETTE["yellow"], PALETTE["crimson"], PALETTE["thunder"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = cc; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        owner_bar.series[0].dPt = pts
    anchor_chart(ws, owner_bar, 12, 15, 16, 25)

    ws.merge_cells("L27:P27"); ws["L27"] = "[ WELLNESS & PLANNER  //  03, 04, 05 ]"
    style_range(ws, "L27:P27", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=hdr_accent, font_name=HUD_FONT)

    wp_snap = [
        (28, "Sleep / Goal Hit", "='Sleep & Wellness Log'!B6",        "='Sleep & Wellness Log'!P6", '0.0" hrs"', "0%",     PALETTE["cloud"], PALETTE["orange"]),
        (29, "Best Night Sleep", "='Sleep & Wellness Log'!X6",        '=IF(\'Sleep & Wellness Log\'!B6>=\'Sleep & Wellness Log\'!I6,"ON GOAL","UNDER")', '0.0" hrs"', None, PALETTE["dust"], PALETTE["spanish"]),
        (30, "Open Events",      '=Telemetry_Engine!AR57&" Open"',    "=IF(Telemetry_Engine!AR54=0,0,Telemetry_Engine!AR57/Telemetry_Engine!AR54)", None, "0%", PALETTE["cloud"], PALETTE["dust"]),
        (31, "Events Done",      "='Planner & Schedule'!H31",          "=IF(Telemetry_Engine!AR54=0,0,Telemetry_Engine!AR55/Telemetry_Engine!AR54)", None, "0%", PALETTE["cloud"], PALETTE["yellow"]),
        (32, "Bills Paid",       "='Bills & Finance'!E7",             "=Telemetry_Engine!AR56",      "$#,##0",   "0%",     PALETTE["yellow"], PALETTE["orange"]),
    ]
    for r, lbl, v1, v2, nf1, nf2, fg1, fg2 in wp_snap:
        r_bg = PALETTE["shoewax"] if r % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if r == 32 else PALETTE["hairline"]
        ws.merge_cells(f"L{r}:M{r}"); ws[f"L{r}"] = lbl
        ws.merge_cells(f"N{r}:O{r}"); ws[f"N{r}"] = v1
        ws[f"P{r}"] = v2
        style_range(ws, f"L{r}:M{r}", bg=r_bg, fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c))
        style_range(ws, f"N{r}:O{r}", bg=r_bg, fg=fg1, sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt=nf1, font_name=HUD_FONT)
        style_range(ws, f"P{r}:P{r}", bg=r_bg, fg=fg2, sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt=nf2, font_name=HUD_FONT)
    add_currency_cf(ws, int_ranges=("N32:O32",))

    # Bottom: 5 Monochrome Weekly Habit Lift Rings
    ws.row_dimensions[32].height = 18
    ws.row_dimensions[33].height = 10
    ws.row_dimensions[34].height = 20
    for r in range(35, 44):
        ws.row_dimensions[r].height = 18

    wk_meta = [
        (2,  "[W1] DAYS 1–7",   PALETTE["crimson"], 8),
        (5,  "[W2] DAYS 8–14",  PALETTE["exub"],    10),
        (8,  "[W3] DAYS 15–21", PALETTE["orange"],  12),
        (11, "[W4] DAYS 22–28", PALETTE["yellow"],  14),
        (14, "[W5] DAYS 29–31", PALETTE["exub"],    16),
    ]
    for w_idx, (c1, w_ttl, ring_col, eng_col) in enumerate(wk_meta):
        c_end = c1 + 2
        l1, l3 = get_column_letter(c1), get_column_letter(c_end)
        ws.merge_cells(f"{l1}34:{l3}34"); ws[f"{l1}34"] = w_ttl
        wk_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(ring_col, "medium"), bottom=side(PALETTE["thunder"]))
        style_range(ws, f"{l1}34:{l3}34", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=wk_bdr, font_name=HUD_FONT)

        w_don = DoughnutChart()
        w_don.holeSize = 66
        w_don.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=eng_col + 1, min_row=39, max_row=41), titles_from_data=True)
        w_don.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=eng_col, min_row=40, max_row=41))
        style_chart_mono(w_don, f"WEEK {w_idx+1} HABIT LIFT", PALETTE["dust"], show_legend=False)
        if w_don.series:
            dp0 = DataPoint(idx=0); dp0.graphicalProperties.solidFill = ring_col; dp0.graphicalProperties.line.solidFill = PALETTE["shoewax"]
            dp1 = DataPoint(idx=1); dp1.graphicalProperties.solidFill = PALETTE["thunder"]; dp1.graphicalProperties.line.solidFill = PALETTE["shoewax"]
            w_don.series[0].dPt = [dp0, dp1]
            hide_empty_donut_track_label(w_don.series[0])
            w_don.series[0].dLbls.txPr = rich_text_props(PALETTE["cloud"], size_pt=7.5, bold=True)
        anchor_chart(ws, w_don, c1, 35, c_end, 43)

    add_footer_guide(ws, 44, 2, 16, "[GUIDE]  100% AUTO-SYNCED DASHBOARD   •   CLICK MONTH BADGE TO EDIT START DATE IN [01]")


# ------------------------------------------------------------------------------
# 2. DAILY HABIT TRACKER
# ------------------------------------------------------------------------------
def build_daily_tracker(ws):
    paint_canvas(ws, 39, 40)
    configure_page(ws, landscape=True, fit_height=1)

    ws.column_dimensions["A"].width = 2.5
    ws.column_dimensions["B"].width = 4.0
    ws.column_dimensions["C"].width = 24.5
    ws.column_dimensions["D"].width = 7.8
    ws.column_dimensions["E"].width = 8.8
    for c in range(6, 37):
        ws.column_dimensions[get_column_letter(c)].width = 3.6
    ws.column_dimensions["AK"].width = 7.75
    ws.column_dimensions["AL"].width = 7.8
    ws.column_dimensions["AM"].width = 7.75
    ws.column_dimensions["AN"].width = 2.5

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  6),
        ("Task Tracker",         "[02] TASKS",     7, 11),
        ("Planner & Schedule",   "[03] PLANNER",  12, 16),
        ("Sleep & Wellness Log", "[04] SLEEP LOG",17, 21),
        ("Bills & Finance",      "[05] BILLS",    22, 25),
        ("Monthly Calendar",     "[06] CALENDAR", 26, 30),
        ("Monthly Dashboard",    "[07] MONTHLY",  31, 35),
        ("Annual Dashboard",     "[08] ANNUAL",   36, 39),
    ]
    add_nav_bar(ws, "Daily Habit Tracker", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    ws.row_dimensions[5].height = 20
    make_card_box(ws, 4, 2, 5, 39, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])

    ws.merge_cells("B4:L4")
    ws["B4"] = "HORIZON  //  31-DAY HABIT MATRIX"
    style_range(ws, "B4:L4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=11.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)

    today_dt = datetime.date.today()
    ws.merge_cells("M4:N4"); ws["M4"] = "MONTH:"
    ws.merge_cells("O4:Q4"); ws["O4"] = today_dt.strftime("%B")
    ws.merge_cells("R4:S4"); ws["R4"] = today_dt.year
    ws.merge_cells("T4:U4"); ws["T4"] = "DAY:"
    ws["V4"] = 1
    ws.merge_cells("W4:AA4")
    ws["W4"] = "=DATE(VALUE(R4),MATCH(O4,Telemetry_Engine!$AT$5:$AT$16,0),MIN(VALUE(V4),DAY(EOMONTH(DATE(VALUE(R4),MATCH(O4,Telemetry_Engine!$AT$5:$AT$16,0),1),0))))"
    ws.merge_cells("AB4:AD4"); ws["AB4"] = "FOCUS:"
    ws.merge_cells("AE4:AM4"); ws["AE4"] = None

    style_range(ws, "M4:N4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "O4:Q4", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), font_name=HUD_FONT)
    style_range(ws, "R4:S4", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), font_name=HUD_FONT)
    style_range(ws, "T4:U4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "V4:V4", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), font_name=HUD_FONT)
    style_range(ws, "W4:AA4", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]), num_fmt='"→ "mmm dd, yyyy', font_name=HUD_FONT)
    style_range(ws, "AB4:AD4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "AE4:AM4", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=box_border(PALETTE["dull"]))

    add_dropdown(ws, "O4", MONTHS_LIST, allow_blank=False)
    add_dropdown(ws, "R4", YEARS_LIST, allow_blank=False, allow_custom=True)
    add_dropdown(ws, "V4", DAYS_LIST, allow_blank=False)
    add_tip(ws, "O4", "1. Select Month", "Pick month (January–December).")
    add_tip(ws, "R4", "2. Select Year", "Pick tracking year (2025–2032).")
    add_tip(ws, "V4", "3. Select Start Day", "Pick start day (1–31). Default is 1.")
    add_tip(ws, "W4", "Auto Start Date", "Auto-calculated from Month, Year & Day selectors.")
    add_tip(ws, "AE4", "Monthly Focus / Quote", "Sets your monthly theme or quote on both sheets.")

    ws.merge_cells("B5:L5")
    ws["B5"] = "1. Pick Month, Year & Day   •   2. Enter Habits & Goals   •   3. Type 1 / x (or ✓) daily — Del clears"
    style_range(ws, "B5:L5", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8.5, italic=True, align=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("M5:P5"); ws["M5"] = "MONTHLY PROGRESS:"
    ws.merge_cells("Q5:T5"); ws["Q5"] = "=Telemetry_Engine!B8"
    ws.merge_cells("U5:X5"); ws["U5"] = "COMPLETED:"
    ws.merge_cells("Y5:AB5"); ws["Y5"] = "=Telemetry_Engine!B5"
    ws.merge_cells("AC5:AH5"); ws["AC5"] = "ELAPSED DAYS:"
    ws.merge_cells("AI5:AM5"); ws["AI5"] = '=Telemetry_Engine!B4&" / "&IF(DAY($W$4)=1,DAY(EOMONTH($W$4,0)),31)'

    style_range(ws, "M5:P5", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "Q5:T5", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=9.5, bold=True, align=Alignment(horizontal="center", vertical="center"), num_fmt="0.0%", font_name=HUD_FONT)
    style_range(ws, "U5:X5", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "Y5:AB5", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=9.5, bold=True, align=Alignment(horizontal="center", vertical="center"), num_fmt='0" done"', font_name=HUD_FONT)
    style_range(ws, "AC5:AH5", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "AI5:AM5", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)

    for r in range(6, 13):
        ws.row_dimensions[r].height = 14.5
    make_card_box(ws, 6, 2, 12, 5, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B6:E8"); ws["B6"] = "[ DAILY COMPLETION ]\nSTATISTICS"
    style_range(ws, "B6:E8", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
    ws.merge_cells("B9:E10"); ws["B9"] = "=Telemetry_Engine!B8"
    style_range(ws, "B9:E10", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=17, bold=True, align=Alignment(horizontal="center", vertical="center"), num_fmt="0.0%", font_name=HUD_FONT)
    ws.merge_cells("B11:E12"); ws["B11"] = '=REPT("■",ROUND(Telemetry_Engine!B8*12,0))&REPT("□",12-ROUND(Telemetry_Engine!B8*12,0))'
    style_range(ws, "B11:E12", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)

    top_bar = BarChart()
    top_bar.type = "col"; top_bar.grouping = "clustered"; top_bar.gapWidth = 35
    top_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=3, min_row=46, max_row=77), titles_from_data=True)
    top_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=2, min_row=47, max_row=77))
    top_bar.y_axis.scaling.min = 0; top_bar.y_axis.scaling.max = 1; top_bar.y_axis.number_format = "0%"
    style_chart_mono(top_bar, None, PALETTE["cloud"], show_legend=False, hide_x=True, hide_y=False)
    if top_bar.series:
        wk_bar_cols = (
            [PALETTE["crimson"]]*7 + [PALETTE["exub"]]*7 +
            [PALETTE["orange"]]*7 + [PALETTE["exub"]]*7 + [PALETTE["yellow"]]*3
        )
        pts = []
        for idx, c_hex in enumerate(wk_bar_cols):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = c_hex; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        top_bar.series[0].dPt = pts
    anchor_chart(ws, top_bar, 6, 6, 36, 12)

    # Top-Right Summary Card directly above % DONE | CURRENT STREAK | BEST STREAK
    make_card_box(ws, 6, 37, 12, 39, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells("AK6:AM7"); ws["AK6"] = "ACTIVE HABITS"
    ws.merge_cells("AK8:AM9"); ws["AK8"] = '=Telemetry_Engine!B2&" / 15"'
    ws.merge_cells("AK10:AM10"); ws["AK10"] = "PEAK STREAK"
    ws.merge_cells("AK11:AM12"); ws["AK11"] = '=MAX(AM16:AM30)&" days"'
    style_range(ws, "AK6:AM7", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
    style_range(ws, "AK8:AM9", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "AK10:AM10", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "AK11:AM12", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=9.5, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)

    ws.row_dimensions[13].height = 20
    ws.row_dimensions[14].height = 18
    ws.row_dimensions[15].height = 18

    ws.merge_cells("B13:C15"); ws["B13"] = "[ DAILY HABITS  (TYPE) ]"
    style_range(ws, "B13:C15", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"])), font_name=HUD_FONT)
    ws.merge_cells("D13:D15"); ws["D13"] = "PRIORITY\n▼"
    style_range(ws, "D13:D15", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    ws.merge_cells("E13:E15"); ws["E13"] = "GOAL\n▼"
    style_range(ws, "E13:E15", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    week_defs = [
        ("[ DAYS 1–7 ]",   6,  12, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["crimson"], PALETTE["cloud"]),
        ("[ DAYS 8–14 ]",  13, 19, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["exub"],    PALETTE["cloud"]),
        ("[ DAYS 15–21 ]", 20, 26, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["orange"],  PALETTE["chaos"]),
        ("[ DAYS 22–28 ]", 27, 33, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["yellow"],  PALETTE["chaos"]),
        ("[ 29–31 ]",      34, 36, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["exub"],    PALETTE["cloud"]),
    ]
    for w_lbl, c1, c2, h_bg, h_fg, wk_col, _ in week_defs:
        ws.merge_cells(start_row=13, start_column=c1, end_row=13, end_column=c2)
        ws.cell(row=13, column=c1, value=w_lbl)
        rng = f"{get_column_letter(c1)}13:{get_column_letter(c2)}13"
        wk_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(wk_col, "medium"), bottom=side(PALETTE["thunder"]))
        style_range(ws, rng, bg=h_bg, fg=h_fg, sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=wk_bdr, font_name=HUD_FONT)

    for col_idx, ttl in [(37, "% DONE\n(AUTO)"), (38, "CUR STRK\n(AUTO)"), (39, "BEST STRK\n(AUTO)")]:
        c_l = get_column_letter(col_idx)
        ws.merge_cells(f"{c_l}13:{c_l}15"); ws[f"{c_l}13"] = ttl
        style_range(ws, f"{c_l}13:{c_l}15", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7, bold=True,
                    align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for d in range(1, 32):
        col_idx = 5 + d
        col = get_column_letter(col_idx)
        prev_col = get_column_letter(col_idx - 1)
        c14 = ws.cell(row=14, column=col_idx, value="=$W$4" if d == 1 else f"={prev_col}14+1")
        c14.number_format = "d"; c14.fill = fill(PALETTE["shoewax"]); c14.font = font(8, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c14.alignment = Alignment(horizontal="center", vertical="center"); c14.border = box_border(PALETTE["thunder"])

        c15 = ws.cell(row=15, column=col_idx, value=f'=LEFT(TEXT({col}14,"ddd"),1)')
        c15.fill = fill(PALETTE["chaos"]); c15.font = font(7.5, PALETTE["spanish"], bold=True, family=HUD_FONT)
        c15.alignment = Alignment(horizontal="center", vertical="center"); c15.border = box_border(PALETTE["thunder"])

    ws.conditional_formatting.add("F14:AJ14", FormulaRule(formula=["F14=TODAY()"], fill=fill(PALETTE["orange"]), font=font(8, PALETTE["chaos"], bold=True)))
    ws.conditional_formatting.add("F15:AJ15", CellIsRule(operator="equal", formula=['"S"'], fill=fill(PALETTE["shoewax"]), font=font(8, PALETTE["dust"], bold=True)))

    for idx, r in enumerate(HABIT_ROWS):
        ws.row_dimensions[r].height = 21.0
        row_bg = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        inp_bg = PALETTE["input_bg"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        chk_bg_idle = PALETTE["chaos"] if idx % 2 == 0 else "171717"

        bot_c = PALETTE["thunder"] if r == 30 else PALETTE["hairline"]
        c_num = ws.cell(row=r, column=2, value=idx + 1)
        c_num.fill = fill(row_bg); c_num.font = font(8.5, PALETTE["spanish"], bold=True, family=HUD_FONT)
        c_num.alignment = Alignment(horizontal="center", vertical="center"); c_num.border = row_border(left_c=PALETTE["thunder"], bot_c=bot_c)

        c_nm = ws.cell(row=r, column=3, value=None)
        c_nm.fill = fill(inp_bg); c_nm.font = font(9.5, PALETTE["cloud"])
        c_nm.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True); c_nm.border = row_border(bot_c=bot_c)

        c_pri = ws.cell(row=r, column=4, value=None)
        c_pri.fill = fill(inp_bg); c_pri.font = font(8, PALETTE["dust"], bold=True)
        c_pri.alignment = Alignment(horizontal="center", vertical="center"); c_pri.border = row_border(bot_c=bot_c)

        c_gl = ws.cell(row=r, column=5, value=None)
        c_gl.number_format = "General"
        c_gl.fill = fill(inp_bg); c_gl.font = font(8.5, PALETTE["dust"], bold=True, family=HUD_FONT)
        c_gl.alignment = Alignment(horizontal="center", vertical="center"); c_gl.border = row_border(right_c=PALETTE["thunder"], bot_c=bot_c)

        for d in range(1, 32):
            cell = ws.cell(row=r, column=5 + d, value=None)
            cell.fill = fill(chk_bg_idle); cell.font = font(8.5, PALETTE["cloud"], bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center"); cell.border = box_border(PALETTE["hairline"])

        done_cnt = f'Telemetry_Engine!$M${85 + idx}'
        goal_num = f'Telemetry_Engine!$N${85 + idx}'
        c_pct = ws.cell(
            row=r, column=37,
            value=f'=IF(C{r}="","—",IF({goal_num}>0,MIN(1,{done_cnt}/{goal_num}),IF(Telemetry_Engine!$B$4=0,0,{done_cnt}/Telemetry_Engine!$B$4)))',
        )
        c_pct.number_format = "0%"; c_pct.fill = fill(row_bg); c_pct.font = font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c_pct.alignment = Alignment(horizontal="center", vertical="center"); c_pct.border = row_border(left_c=PALETTE["thunder"], bot_c=bot_c)

        c_cur = ws.cell(row=r, column=38, value=f'=IF(C{r}="","—",IF(Telemetry_Engine!$B$4=0,0,INDEX(Telemetry_Engine!F{r}:AJ{r},1,Telemetry_Engine!$B$4)))')
        c_cur.number_format = "0"; c_cur.fill = fill(row_bg); c_cur.font = font(8.5, PALETTE["dust"], bold=True, family=HUD_FONT)
        c_cur.alignment = Alignment(horizontal="center", vertical="center"); c_cur.border = row_border(left_c=PALETTE["hairline"], bot_c=bot_c)

        c_bst = ws.cell(row=r, column=39, value=f'=IF(C{r}="","—",MAX(Telemetry_Engine!F{r}:AJ{r}))')
        c_bst.number_format = "0"; c_bst.fill = fill(row_bg); c_bst.font = font(8.5, PALETTE["spanish"], bold=True, family=HUD_FONT)
        c_bst.alignment = Alignment(horizontal="center", vertical="center"); c_bst.border = row_border(left_c=PALETTE["hairline"], right_c=PALETTE["thunder"], bot_c=bot_c)

    add_dropdown(ws, "D16:D30", HABIT_PRIORITIES_LIST, allow_blank=True)
    add_tip(ws, "C16:C30", "Daily Habit Name", "Type a daily habit (e.g. Read 20 mins), then set Goal & log 1 / x daily.")
    add_tip(ws, "D16:D30", "Habit Priority", "Optional: High, Medium, or Low.")
    ws.conditional_formatting.add("D16:D30", CellIsRule(operator="equal", formula=['"High"'],   stopIfTrue=True, fill=fill(PALETTE["crimson"]), font=font(8, PALETTE["cloud"], bold=True)))
    ws.conditional_formatting.add("D16:D30", CellIsRule(operator="equal", formula=['"Medium"'], stopIfTrue=True, fill=fill(PALETTE["orange"]),  font=font(8, PALETTE["chaos"], bold=True)))
    ws.conditional_formatting.add("D16:D30", CellIsRule(operator="equal", formula=['"Low"'],    stopIfTrue=True, fill=fill(PALETTE["copper"]),  font=font(8, PALETTE["cloud"], bold=True)))

    add_dropdown(ws, "E16:E30", GOAL_PRESETS_LIST, allow_blank=True, allow_custom=True)
    add_tip(ws, "E16:E30", "Habit Goal (Days or Duration)", "Pick a preset or type a number (e.g. 20) OR duration (e.g. 30 min, 45 sec, 1 hr).")

    for _, c1, c2, _, _, chk_bg, chk_fg in week_defs:
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        attach_check_ux(ws, f"{l1}16:{l2}30", f"{l1}16", chk_bg, checked_fg=chk_fg, font_sz=8.5, with_dropdown=False)

    # Full-column Today highlight & Out-of-month dimming (e.g. Feb 29-31 or Apr 31)
    today_col_bdr = Border(left=side(PALETTE["orange"], "thin"), right=side(PALETTE["orange"], "thin"), top=side(PALETTE["hairline"]), bottom=side(PALETTE["hairline"]))
    ws.conditional_formatting.add("F16:AJ30", FormulaRule(formula=["F$14=TODAY()"], fill=fill("262626"), border=today_col_bdr))
    ws.conditional_formatting.add("F16:AJ34", FormulaRule(formula=["AND(DAY($W$4)=1,MONTH(F$14)<>MONTH($W$4))"], fill=fill(PALETTE["dim_bg"]), font=font(8, PALETTE["thunder"])))
    ws.conditional_formatting.add("F14:AJ15", FormulaRule(formula=["AND(DAY($W$4)=1,MONTH(F$14)<>MONTH($W$4))"], fill=fill(PALETTE["dim_bg"]), font=font(8, PALETTE["thunder"])))

    ws.conditional_formatting.add("AK16:AM30", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8.5, PALETTE["thunder"], family=HUD_FONT)))
    goal_e16 = 'IF($E16="",0,IF(ISNUMBER($E16),$E16,IFERROR(VALUE($E16),0)))'
    ws.conditional_formatting.add(
        "AK16:AK30",
        FormulaRule(formula=[f'AND({goal_e16}>0,{count_checked("F16:AJ16")}>={goal_e16})'], stopIfTrue=True, fill=fill(PALETTE["yellow"]), font=font(8.5, PALETTE["chaos"], bold=True, family=HUD_FONT)),
    )
    add_percent_tier_cf(ws, "AK16:AK30", font_sz=8.5)
    add_tip(ws, "AK16:AM30", "Auto-Calculated Stats", "Updates automatically from your daily 1 / x check-ins. Do not type here.")

    ws.row_dimensions[31].height = 18.5
    ws.row_dimensions[32].height = 17.5
    ws.row_dimensions[33].height = 17.5
    ws.row_dimensions[34].height = 18.5

    ws.merge_cells("B31:E31"); ws["B31"] = "DAILY COMPLETION %"
    ws.merge_cells("B32:E32"); ws["B32"] = "DAILY COMPLETED COUNT"
    ws.merge_cells("B33:E33"); ws["B33"] = "DAILY REMAINING (LEFT)"
    ws.merge_cells("B34:E34"); ws["B34"] = "WEEKLY PROGRESS"
    style_range(ws, "B31:E31", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "B32:E32", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "B33:E33", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "B34:E34", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for d in range(1, 32):
        col_idx = 5 + d
        col = get_column_letter(col_idx)
        c31 = ws.cell(row=31, column=col_idx, value=f"=IF(Telemetry_Engine!$B$2=0,0,{count_checked(f'{col}16:{col}30')}/Telemetry_Engine!$B$2)")
        c31.number_format = "0%"; c31.fill = fill(PALETTE["shoewax"]); c31.font = font(7, PALETTE["dust"], bold=True)
        c31.alignment = Alignment(horizontal="center", vertical="center"); c31.border = box_border(PALETTE["thunder"])

        c32 = ws.cell(row=32, column=col_idx, value=f"={count_checked(f'{col}16:{col}30')}")
        c32.fill = fill(PALETTE["chaos"]); c32.font = font(7.5, PALETTE["cloud"], bold=True)
        c32.alignment = Alignment(horizontal="center", vertical="center"); c32.border = box_border(PALETTE["thunder"])

        c33 = ws.cell(row=33, column=col_idx, value=f"=IF(Telemetry_Engine!$B$2=0,0,MAX(0,Telemetry_Engine!$B$2-{col}32))")
        c33.fill = fill(PALETTE["chaos"]); c33.font = font(7.5, PALETTE["spanish"], bold=True)
        c33.alignment = Alignment(horizontal="center", vertical="center"); c33.border = box_border(PALETTE["thunder"])

    for w_idx, (w_lbl, c1, c2, _, _, _, _) in enumerate(week_defs):
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        eng_r = 40 + w_idx
        ws.merge_cells(f"{l1}34:{l2}34")
        ws[f"{l1}34"] = (
            f'=Telemetry_Engine!C{eng_r}&"/"&Telemetry_Engine!D{eng_r}&" • "&TEXT(IFERROR(Telemetry_Engine!E{eng_r},0),"0%")'
            if w_idx == 4 else
            f'=Telemetry_Engine!C{eng_r}&" / "&Telemetry_Engine!D{eng_r}&"  •  "&TEXT(IFERROR(Telemetry_Engine!E{eng_r},0),"0%")'
        )
        style_range(ws, f"{l1}34:{l2}34", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=7.5 if w_idx == 4 else 8, bold=True,
                    align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]))
        ws.conditional_formatting.add(f"{l1}34:{l2}34", FormulaRule(formula=[f'INDIRECT("Telemetry_Engine!$E${eng_r}")>=0.75'], fill=fill(PALETTE["yellow"]), font=font(7.5 if w_idx == 4 else 8, PALETTE["chaos"], bold=True)))
        ws.conditional_formatting.add(f"{l1}34:{l2}34", FormulaRule(formula=[f'AND(INDIRECT("Telemetry_Engine!$E${eng_r}")>0,INDIRECT("Telemetry_Engine!$E${eng_r}")<0.75)'], fill=fill(PALETTE["exub"]), font=font(7.5 if w_idx == 4 else 8, PALETTE["cloud"], bold=True)))

    ws.merge_cells("AK31:AM34"); ws["AK31"] = "=Telemetry_Engine!B8"
    overall_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "thick"), bottom=side(PALETTE["thunder"]))
    style_range(ws, "AK31:AM34", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=12.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=overall_bdr, num_fmt="0.0%", font_name=HUD_FONT)

    ws.row_dimensions[35].height = 7.5
    ws.row_dimensions[36].height = 18.0
    ws.row_dimensions[37].height = 20.5

    ws.merge_cells("B36:E36"); ws["B36"] = "[ HABIT TELEMETRY ]"
    ws.merge_cells("B37:E37"); ws["B37"] = "PRIORITY & TARGET PACE"
    style_range(ws, "B36:E36", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["hairline"])), font_name=HUD_FONT)
    style_range(ws, "B37:E37", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    pri_cards = [
        (6,  15, "HIGH PRIORITY HABITS",   102, PALETTE["crimson"]),
        (16, 25, "MEDIUM PRIORITY HABITS", 103, PALETTE["orange"]),
        (26, 36, "LOW PRIORITY HABITS",    104, PALETTE["copper"]),
    ]
    for c1, c2, p_ttl, eng_r, p_acc in pri_cards:
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        ws.merge_cells(f"{l1}36:{l2}36"); ws[f"{l1}36"] = p_ttl
        ws.merge_cells(f"{l1}37:{l2}37")
        ws[f"{l1}37"] = f'=Telemetry_Engine!C{eng_r}&" Habits  •  "&TEXT(Telemetry_Engine!D{eng_r},"0%")&" Avg"'
        style_range(ws, f"{l1}36:{l2}36", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(p_acc, "medium"), bottom=side(PALETTE["hairline"])), font_name=HUD_FONT)
        style_range(ws, f"{l1}37:{l2}37", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    ws.merge_cells("AK36:AM36"); ws["AK36"] = "GOAL TARGET PACE"
    ws.merge_cells("AK37:AM37"); ws["AK37"] = '=IF(Telemetry_Engine!B6=0,"—",Telemetry_Engine!B9)'
    style_range(ws, "AK36:AM36", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["orange"], "medium"), bottom=side(PALETTE["hairline"])), font_name=HUD_FONT)
    style_range(ws, "AK37:AM37", bg=PALETTE["shoewax"], fg=PALETTE["yellow"], sz=10, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), num_fmt="0.0%", font_name=HUD_FONT)

    add_footer_guide(
        ws, 38, 2, 39,
        "[GUIDE]  DARK WELLS = TYPE   •   \"—\" / GRAY = AUTO FORMULA   •   LOG HABITS = TYPE 1 OR x (Del CLEARS)   •   TODAY = Ctrl+;",
    )


# ------------------------------------------------------------------------------
# 3. SLEEP & WELLNESS LOG (SLEEP HOURS & 24H TIMELINE)
# ------------------------------------------------------------------------------
def build_sleep_log(ws):
    paint_canvas(ws, 57, 31)
    configure_page(ws, landscape=True, fit_height=1)

    ws.column_dimensions["A"].width = 2.5
    ws.column_dimensions["B"].width = 9.5
    ws.column_dimensions["C"].width = 13.0
    ws.column_dimensions["D"].width = 13.0
    ws.column_dimensions["E"].width = 13.0
    for c in range(6, 30):
        ws.column_dimensions[get_column_letter(c)].width = 4.85
    ws.column_dimensions["AD"].width = 15.1
    ws.column_dimensions["AE"].width = 2.5

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  4),
        ("Task Tracker",         "[02] TASKS",     5,  8),
        ("Planner & Schedule",   "[03] PLANNER",   9, 12),
        ("Sleep & Wellness Log", "[04] SLEEP LOG",13, 16),
        ("Bills & Finance",      "[05] BILLS",    17, 20),
        ("Monthly Calendar",     "[06] CALENDAR", 21, 24),
        ("Monthly Dashboard",    "[07] MONTHLY",  25, 28),
        ("Annual Dashboard",     "[08] ANNUAL",   29, 30),
    ]
    add_nav_bar(ws, "Sleep & Wellness Log", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    ws.row_dimensions[5].height = 18
    ws.row_dimensions[6].height = 24
    ws.row_dimensions[7].height = 8

    make_card_box(ws, 4, 2, 4, 30, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:W4")
    ws["B4"] = "HORIZON  //  SLEEP LOG & 24H TIMELINE  •  PICK BEDTIME & WAKE TIME"
    style_range(ws, "B4:W4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.merge_cells("X4:AD4")
    ws["X4"] = '="Month: "&\'Daily Habit Tracker\'!O4&" "&\'Daily Habit Tracker\'!R4'
    style_range(ws, "X4:AD4", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    kpis = [
        (2,  8,  "AVG SLEEP TIME",    "=IFERROR(AVERAGE(AD11:AD41),0)",                            '0.0" hrs"', PALETTE["exub"],   False),
        (9,  15, "SLEEP GOAL (EDIT)", 8.0,                                                        '0.0" hrs"', PALETTE["dust"],   True),
        (16, 23, "GOAL HIT RATE",     '=IFERROR(COUNTIFS(AD11:AD41,">="&$I$6)/COUNT(AD11:AD41),0)', "0%",       PALETTE["orange"], False),
        (24, 30, "BEST NIGHT SLEEP",  "=IFERROR(MAX(AD11:AD41),0)",                                '0.0" hrs"', PALETTE["yellow"], False),
    ]
    for c1, c2, lbl, val, nfmt, accent, is_inp in kpis:
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        bg_c = PALETTE["input_bg"] if is_inp else PALETTE["shoewax"]
        make_card_box(ws, 5, c1, 6, c2, bg=bg_c, border_color=PALETTE["thunder"], top_accent=accent)
        ws.merge_cells(f"{l1}5:{l2}5"); ws.merge_cells(f"{l1}6:{l2}6")
        ws[f"{l1}5"] = lbl; ws[f"{l1}6"] = val
        style_range(ws, f"{l1}5:{l2}5", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)
        style_range(ws, f"{l1}6:{l2}6", bg=bg_c, fg=PALETTE["cloud"] if accent in (PALETTE["exub"], PALETTE["orange"]) else accent, sz=12.5, bold=True, align=Alignment(horizontal="center", vertical="center"),
                    border=box_border(PALETTE["dull"]) if is_inp else None, num_fmt=nfmt, font_name=HUD_FONT)

    ws.row_dimensions[8].height = 20
    ws.row_dimensions[9].height = 18
    ws.row_dimensions[10].height = 18

    for col_l, hdr in [("B","DAY"),("C","DATE"),("D","BEDTIME\n▼"),("E","WAKE\nTIME ▼")]:
        ws.merge_cells(f"{col_l}8:{col_l}10"); ws[f"{col_l}8"] = hdr
        style_range(ws, f"{col_l}8:{col_l}10", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=7.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    ws.merge_cells("F8:Q8"); ws["F8"] = "[ SLEEP TIMELINE ]  •  AM (12a–11a)"
    style_range(ws, "F8:Q8", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    ws.merge_cells("R8:AC8"); ws["R8"] = "PM (12p–11p)"
    style_range(ws, "R8:AC8", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for h in range(24):
        col_l = get_column_letter(6 + h)
        hr_disp = 12 if (h % 12 == 0) else (h % 12)
        ws.merge_cells(f"{col_l}9:{col_l}10"); ws[f"{col_l}9"] = hr_disp
        is_qtr = (h % 6 == 0)
        hr_bdr = Border(left=side(PALETTE["thunder"] if is_qtr else PALETTE["hairline"]), right=side(PALETTE["hairline"]), top=side(PALETTE["thunder"]), bottom=side(PALETTE["thunder"]))
        style_range(ws, f"{col_l}9:{col_l}10", bg=PALETTE["chaos"], fg=PALETTE["dust"] if is_qtr else PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=hr_bdr, font_name=HUD_FONT)

    ws.merge_cells("AD8:AD10"); ws["AD8"] = "TOTAL\nSLEEP"
    style_range(ws, "AD8:AD10", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for d in range(1, 32):
        r = 10 + d
        ws.row_dimensions[r].height = 16.0
        row_bg = PALETTE["shoewax"] if d % 2 == 1 else PALETTE["input_bg"]
        bot_c = PALETTE["thunder"] if d == 31 else PALETTE["hairline"]

        c_date = ws.cell(row=r, column=3, value="='Daily Habit Tracker'!$W$4" if d == 1 else f"=C{r-1}+1")
        c_date.number_format = "mmm dd"; c_date.fill = fill(row_bg); c_date.font = font(8.5, PALETTE["cloud"], bold=True)
        c_date.alignment = Alignment(horizontal="center", vertical="center"); c_date.border = row_border(bot_c=bot_c)

        c_day = ws.cell(row=r, column=2, value=f'=TEXT(C{r},"ddd")')
        c_day.fill = fill(row_bg); c_day.font = font(8.5, PALETTE["spanish"], bold=True)
        c_day.alignment = Alignment(horizontal="center", vertical="center"); c_day.border = row_border(left_c=PALETTE["thunder"], bot_c=bot_c)

        for col_i in (4, 5):
            c_t = ws.cell(row=r, column=col_i, value=None)
            c_t.fill = fill(PALETTE["input_bg"]); c_t.font = font(8, PALETTE["cloud"] if col_i == 4 else PALETTE["dust"], bold=True)
            c_t.alignment = Alignment(horizontal="center", vertical="center"); c_t.number_format = "h:mm AM/PM"
            c_t.border = row_border(right_c=PALETTE["thunder"] if col_i == 5 else None, bot_c=bot_c)

        for h in range(24):
            c_h = ws.cell(row=r, column=6 + h, value=None)
            c_h.fill = fill(PALETTE["chaos"])
            c_h.border = Border(
                left=side(PALETTE["hairline"] if h % 6 == 0 else PALETTE["grid_line"]),
                right=side(PALETTE["grid_line"]),
                top=side(PALETTE["grid_line"]),
                bottom=side(bot_c if d == 31 else PALETTE["grid_line"]),
            )

        bed_val = f'IF(ISNUMBER(D{r}),D{r},IFERROR(TIMEVALUE(D{r}),0))'
        wake_val = f'IF(ISNUMBER(E{r}),E{r},IFERROR(TIMEVALUE(E{r}),0))'
        c_tot = ws.cell(row=r, column=30, value=f'=IF(OR(D{r}="",E{r}=""),"—",ROUND(MOD({wake_val}-{bed_val},1)*24,1))')
        c_tot.number_format = '0.0" h"'; c_tot.fill = fill(PALETTE["shoewax"]); c_tot.font = font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c_tot.alignment = Alignment(horizontal="center", vertical="center"); c_tot.border = row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=bot_c)

    add_dropdown(ws, "D11:D41", BEDTIMES_LIST, allow_blank=True, allow_custom=True)
    add_dropdown(ws, "E11:E41", WAKETIMES_LIST, allow_blank=True, allow_custom=True)
    dv_sgoal = DataValidation(type="decimal", operator="between", formula1=4, formula2=12, allow_blank=False)
    dv_sgoal.showInputMessage = False
    ws.add_data_validation(dv_sgoal)
    dv_sgoal.add("I6")
    add_tip(ws, "D11:D41", "Bedtime", "Pick a preset or type any time (e.g. 10:45 PM).")
    add_tip(ws, "E11:E41", "Wake Time", "Pick a preset or type any time (e.g. 6:45 AM).")
    add_tip(ws, "I6", "Sleep Goal", "Target nightly sleep hours (4.0–12.0).")
    add_tip(ws, "AD11:AD41", "Auto Sleep Hours", "Calculates automatically once you pick Bedtime & Wake Time.")
    ws.conditional_formatting.add("AD11:AD41", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8.5, PALETTE["thunder"])))

    bed_hr = "MOD(ROUND((HOUR($D11)*60+MINUTE($D11))/60,0),24)"
    wake_hr = "MOD(ROUND((HOUR($E11)*60+MINUTE($E11))/60,0),24)"
    sleep_cf_formula = (
        f'AND($D11<>"",$E11<>"",$D11<>$E11,'
        f'IF({bed_hr}<{wake_hr},'
        f'AND((COLUMN()-6)>={bed_hr},(COLUMN()-6)<{wake_hr}),'
        f'OR((COLUMN()-6)>={bed_hr},(COLUMN()-6)<{wake_hr})))'
    )
    ws.conditional_formatting.add("F11:AC41", FormulaRule(formula=[sleep_cf_formula], stopIfTrue=True, fill=fill(PALETTE["orange"])))
    ws.conditional_formatting.add("C11:C41", FormulaRule(formula=["C11=TODAY()"], stopIfTrue=True, fill=fill(PALETTE["orange"]), font=font(8.5, PALETTE["chaos"], bold=True)))
    ws.conditional_formatting.add("B11:AD41", FormulaRule(formula=["$C11=TODAY()"], fill=fill("262626")))
    ws.conditional_formatting.add("AD11:AD41", CellIsRule(operator="greaterThanOrEqual", formula=["$I$6"], fill=fill(PALETTE["yellow"]), font=font(8.5, PALETTE["chaos"], bold=True)))
    ws.conditional_formatting.add("B39:AD41", FormulaRule(formula=["AND(DAY($C$11)=1,MONTH($C39)<>MONTH($C$11))"], stopIfTrue=True, fill=fill(PALETTE["dim_bg"]), font=font(8, PALETTE["thunder"])))

    ws.row_dimensions[42].height = 6
    ws.row_dimensions[43].height = 20
    ws.row_dimensions[44].height = 6
    ws.merge_cells("B43:E43"); ws["B43"] = "[ SLEEP INSIGHTS ]"
    ws.merge_cells("F43:AD43")
    ws["F43"] = (
        '="AVG VS GOAL: "&IF(COUNT(AD11:AD41)=0,"0.0h",TEXT(B6-I6,"+0.0;-0.0;0.0")&"h")'
        '&"   •   BEST NIGHT: "&TEXT(IFERROR(MAX(AD11:AD41),0),"0.0")&" hrs"'
        '&"   •   NIGHTS LOGGED: "&COUNT(AD11:AD41)&" / 31"'
    )
    style_range(ws, "B43:E43", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=Border(left=side(PALETTE["exub"], "medium"), right=side(PALETTE["thunder"]), top=side(PALETTE["thunder"]), bottom=side(PALETTE["thunder"])), font_name=HUD_FONT)
    style_range(ws, "F43:AD43", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for r in range(45, 56):
        ws.row_dimensions[r].height = 15.5

    sleep_wave = AreaChart()
    sleep_wave.add_data(Reference(ws, min_col=30, min_row=11, max_row=41), titles_from_data=False)
    sleep_wave.set_categories(Reference(ws, min_col=3, min_row=11, max_row=41))
    sleep_wave.y_axis.scaling.min = 0; sleep_wave.y_axis.scaling.max = 12; sleep_wave.y_axis.number_format = '0.0" h"'
    style_chart_mono(sleep_wave, "SLEEP CONSISTENCY WAVE  //  HOURS PER NIGHT", PALETTE["cloud"], show_legend=False)
    if sleep_wave.series:
        s = sleep_wave.series[0]
        s.title = SeriesLabel(v="Sleep Hrs")
        s.graphicalProperties.solidFill = PALETTE["choc"]
        s.graphicalProperties.line.solidFill = PALETTE["orange"]
        s.graphicalProperties.line.width = 26000
        if hasattr(s, "smooth"):
            s.smooth = True
    anchor_chart(ws, sleep_wave, 2, 45, 30, 55)

    add_footer_guide(ws, 56, 2, 30)
    ws.row_dimensions[57].height = 8


# ------------------------------------------------------------------------------
# 4. TASK TRACKER (PRO EXECUTIVE WORKSPACE)
# ------------------------------------------------------------------------------
def build_task_tracker(ws):
    paint_canvas(ws, 51, 17)
    configure_page(ws, landscape=True, fit_height=1)

    col_widths = {
        1: 2.5,  2: 5.8,  3: 7.5,  4: 22.5, 5: 21.5, 6: 10.0, 7: 12.0, 8: 14.0,
        9: 9.5,  10: 9.5, 11: 10.2, 12: 10.2, 13: 8.0, 14: 7.8, 15: 11.5, 16: 10.0, 17: 2.5,
    }
    for c, w in col_widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  3),
        ("Task Tracker",         "[02] TASKS",     4,  5),
        ("Planner & Schedule",   "[03] PLANNER",   6,  7),
        ("Sleep & Wellness Log", "[04] SLEEP LOG", 8,  9),
        ("Bills & Finance",      "[05] BILLS",    10, 11),
        ("Monthly Calendar",     "[06] CALENDAR", 12, 13),
        ("Monthly Dashboard",    "[07] MONTHLY",  14, 15),
        ("Annual Dashboard",     "[08] ANNUAL",   16, 16),
    ]
    add_nav_bar(ws, "Task Tracker", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 16, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:I4")
    ws["B4"] = "HORIZON  //  TASK COMMAND MATRIX  •  CHECK [✓] OR PICK STATUS"
    style_range(ws, "B4:I4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.merge_cells("J4:K4"); ws["J4"] = "TOP URGENT:"
    ws.merge_cells("L4:P4"); ws["L4"] = '=IFERROR(INDEX(D13:D47,MATCH(1,Telemetry_Engine!AS13:AS47,0)),"All Urgent Clear")'
    style_range(ws, "J4:K4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "L4:P4", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]))

    ws.row_dimensions[5].height = 7
    for r in range(6, 12):
        ws.row_dimensions[r].height = 20.5

    # Top-Left: Hero % Complete Card (B6:C11) + Operational KPI Stack (D6:D11)
    make_card_box(ws, 6, 2, 10, 3, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B6:C6"); ws["B6"] = "[ % DONE ]"
    ws.merge_cells("B7:C8"); ws["B7"] = "=IFERROR(Telemetry_Engine!AR12/COUNTA(D13:D47),0)"
    ws.merge_cells("B9:C9"); ws["B9"] = '=REPT("■",ROUND(B7*8,0))&REPT("□",8-ROUND(B7*8,0))'
    ws.merge_cells("B10:C10"); ws["B10"] = '=Telemetry_Engine!AR12&" / "&COUNTA(D13:D47)&" Done"'
    style_range(ws, "B6:C6", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
    style_range(ws, "B7:C8", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=16, bold=True, align=Alignment(horizontal="center", vertical="center"), num_fmt="0.0%", font_name=HUD_FONT)
    style_range(ws, "B9:C9", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "B10:C10", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)

    ws.merge_cells("B11:C11"); ws["B11"] = "TODAY:"
    ws["D11"] = "=TODAY()"
    style_range(ws, "B11:C11", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "D11:D11", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), num_fmt="yyyy-mm-dd", font_name=HUD_FONT)

    due_today_fml = "COUNTIF(Telemetry_Engine!$BK$13:$BK$47,$D$11)"
    overdue_fml = 'COUNTIFS(Telemetry_Engine!$BK$13:$BK$47,">0",Telemetry_Engine!$BK$13:$BK$47,"<"&$D$11)'
    kpi_lines = [
        (6,  '="TOTAL TASKS : "&COUNTA(D13:D47)', PALETTE["cloud"]),
        (7,  '="OPEN TASKS  : "&(COUNTA(D13:D47)-Telemetry_Engine!AR12)', PALETTE["cloud"]),
        (8,  '="COMPLETED   : "&Telemetry_Engine!AR12', PALETTE["yellow"]),
        (9,  f'="DUE TODAY   : "&{due_today_fml}', PALETTE["orange"]),
        (10, f'="OVERDUE     : "&{overdue_fml}', PALETTE["dust"]),
    ]
    for r_k, fml, fg_c in kpi_lines:
        ws[f"D{r_k}"] = fml
        style_range(ws, f"D{r_k}:D{r_k}", bg=PALETTE["shoewax"], fg=fg_c, sz=8.5, bold=True,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"] if r_k == 6 else None, bot_c=PALETTE["hairline"]),
                    font_name=HUD_FONT)
    ws.conditional_formatting.add(
        "D10:D10",
        FormulaRule(formula=['INDIRECT("Telemetry_Engine!$AR$53")>0'],
                    fill=fill(PALETTE["crimson"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )

    # Top Center-Left: Tasks by Status Donut (E6:G11)
    st_don = DoughnutChart()
    st_don.holeSize = 60
    st_don.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=11, max_row=16), titles_from_data=True)
    st_don.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=12, max_row=16))
    style_chart_mono(st_don, "TASKS BY STATUS", PALETTE["cloud"], show_legend=True)
    if st_don.legend is not None:
        st_don.legend.txPr = rich_text_props(PALETTE["dust"], size_pt=7.2, bold=False)
    if st_don.series:
        pts = []
        for idx, sc in enumerate([PALETTE["yellow"], PALETTE["exub"], PALETTE["orange"], PALETTE["copper"], PALETTE["thunder"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = sc; dp.graphicalProperties.line.solidFill = PALETTE["shoewax"]
            pts.append(dp)
        st_don.series[0].dPt = pts
        st_don.series[0].dLbls = DataLabelList()
        st_don.series[0].dLbls.showPercent = True; st_don.series[0].dLbls.showVal = False
        st_don.series[0].dLbls.showCatName = False; st_don.series[0].dLbls.showSerName = False; st_don.series[0].dLbls.showLegendKey = False
        st_don.series[0].dLbls.txPr = rich_text_props(PALETTE["cloud"], size_pt=7.5, bold=True)
    anchor_chart(ws, st_don, 5, 6, 7, 11)

    # Top Center-Right: Tasks by Priority Bar (H6:K11)
    pr_bar = BarChart()
    pr_bar.type = "bar"; pr_bar.gapWidth = 48
    pr_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=4, max_row=8), titles_from_data=True)
    pr_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=5, max_row=8))
    pr_bar.x_axis.scaling.orientation = "maxMin"
    pr_bar.y_axis.scaling.min = 0; pr_bar.y_axis.majorUnit = 1; pr_bar.y_axis.number_format = "#,##0"
    style_chart_mono(pr_bar, "TASKS BY PRIORITY", PALETTE["cloud"], show_legend=False)
    if pr_bar.series:
        pts = []
        for idx, pc in enumerate([PALETTE["crimson"], PALETTE["exub"], PALETTE["orange"], PALETTE["copper"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = pc; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        pr_bar.series[0].dPt = pts
    anchor_chart(ws, pr_bar, 8, 6, 11, 11)

    # Top Far-Right: Workload by Category Bar (L6:P11)
    cat_bar = BarChart()
    cat_bar.type = "bar"; cat_bar.gapWidth = 44
    cat_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=31, max_row=38), titles_from_data=True)
    cat_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=32, max_row=38))
    cat_bar.x_axis.scaling.orientation = "maxMin"
    cat_bar.y_axis.scaling.min = 0; cat_bar.y_axis.majorUnit = 1; cat_bar.y_axis.number_format = "#,##0"
    style_chart_mono(cat_bar, "TASKS BY CATEGORY", PALETTE["cloud"], show_legend=False)
    if cat_bar.series:
        pts = []
        for idx, cc in enumerate([PALETTE["yellow"], PALETTE["exub"], PALETTE["orange"], PALETTE["crimson"], PALETTE["yellow"], PALETTE["exub"], PALETTE["copper"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = cc; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        cat_bar.series[0].dPt = pts
    anchor_chart(ws, cat_bar, 12, 6, 16, 11)

    # Task Matrix Table Header (Row 12) with Native AutoFilter
    ws.row_dimensions[12].height = 22
    t_hdrs = [
        (2, "DONE"), (3, "ID"), (4, "TASK NAME"), (5, "DESCRIPTION / NOTES"),
        (6, "PRIORITY"), (7, "STATUS"), (8, "CATEGORY"), (9, "TYPE"),
        (10, "OWNER"), (11, "START"), (12, "DUE DATE"), (13, "LEFT"),
        (14, "PROG %"), (15, "PROGRESS BAR"), (16, "DONE DATE"),
    ]
    todo_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))
    for c_idx, ttl in t_hdrs:
        c = ws.cell(row=12, column=c_idx, value=ttl)
        c.fill = fill(PALETTE["elev_sub"]); c.font = font(7.5, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c.alignment = Alignment(horizontal="center", vertical="center"); c.border = todo_hdr_bdr
    ws.auto_filter.ref = "B12:P47"

    # 35 Task Rows (Rows 13..47)
    for i in range(35):
        r = 13 + i
        ws.row_dimensions[r].height = 17.5
        row_bg = PALETTE["shoewax"] if i % 2 == 0 else PALETTE["zebra_bg"]
        inp_bg = PALETTE["input_bg"] if i % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if i == 34 else PALETTE["hairline"]

        ws.cell(row=r, column=2, value=None)
        ws.cell(row=r, column=3, value=f"TSK-{i+1:02d}")
        ws.cell(
            row=r, column=13,
            value=(
                f'=IF(Telemetry_Engine!CA{r}=1,"DONE",'
                f'IF(L{r}<>"",L{r}-$D$11,IF(OR(I{r}="Daily Task",H{r}="Daily Task"),"DAILY",IF(I{r}="Weekly","WEEKLY","—"))))'
            ),
        )
        ws.cell(
            row=r, column=15,
            value=f'=IF(D{r}="","—",REPT("■",ROUND(MIN(1,MAX(0,IF(Telemetry_Engine!CA{r}=1,1,IF(Telemetry_Engine!CB{r}=1,0,Telemetry_Engine!BZ{r}))))*8,0))&REPT("□",8-ROUND(MIN(1,MAX(0,IF(Telemetry_Engine!CA{r}=1,1,IF(Telemetry_Engine!CB{r}=1,0,Telemetry_Engine!BZ{r}))))*8,0)))',
        )

        for col_idx in range(2, 17):
            cell = ws.cell(row=r, column=col_idx)
            if col_idx == 2:
                c_bg = PALETTE["chaos"]
            elif col_idx in (3, 13, 15):
                c_bg = row_bg
            else:
                c_bg = inp_bg
            cell.fill = fill(c_bg)

            is_hud = col_idx in (2, 3, 11, 12, 13, 14, 15, 16)
            is_bold = col_idx in (2, 3, 6, 7, 9, 13, 14, 15)
            fg_col = PALETTE["spanish"] if col_idx == 3 else (PALETTE["orange"] if col_idx == 15 else PALETTE["cloud"])
            sz_pt = 9 if col_idx in (4, 5) else 8.5
            cell.font = font(sz_pt, fg_col, bold=is_bold, family=HUD_FONT if is_hud else FONT_FAMILY)

            ah = "left" if col_idx in (4, 5) else "center"
            cell.alignment = Alignment(horizontal=ah, vertical="center", indent=1 if ah == "left" else 0, wrap_text=(col_idx in (4, 5)))
            cell.border = row_border(
                left_c=PALETTE["thunder"] if col_idx == 2 else (PALETTE["hairline"] if col_idx in (3, 13, 15) else None),
                right_c=PALETTE["thunder"] if col_idx == 16 else None,
                bot_c=bot_c,
            )

        ws.cell(row=r, column=11).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=12).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=13).number_format = '0"d";-0"d";"TODAY"'
        ws.cell(row=r, column=14).number_format = "0%"
        ws.cell(row=r, column=16).number_format = "yyyy-mm-dd"

    prog_n13 = 'IF($N13="",0,IF(ISNUMBER($N13),$N13,IFERROR(VALUE($N13),0)))'
    is_daily_cf = 'OR($I13="Daily Task",$H13="Daily Task")'
    is_weekly_cf = 'AND($I13="Weekly",$H13<>"Daily Task")'
    not_expired_cf = f'IF($P13="",TRUE,IF({is_daily_cf},$P13>=TODAY(),IF({is_weekly_cf},$P13>=(TODAY()-WEEKDAY(TODAY(),1)+1),TRUE)))'
    active_done_cf = f'AND(OR({is_checked("B13")},$G13="Complete",{prog_n13}>=1),{not_expired_cf})'

    add_dropdown(ws, "B13:B47", ["✓"], allow_blank=True, allow_custom=True)
    add_tip(ws, "B13:B47", "Quick Done", "Pick ✓ (or type 1/x). With DONE DATE (P) or Horizon_AutoReset.gs, Daily/Weekly checkboxes reset automatically.")
    ws.conditional_formatting.add(
        "B13:B47",
        FormulaRule(formula=[f'AND({is_checked("B13")},NOT({not_expired_cf}))'], stopIfTrue=True, fill=fill(PALETTE["chaos"]), font=font(8.5, PALETTE["dull"], bold=False)),
    )
    ws.conditional_formatting.add(
        "B13:B47",
        FormulaRule(formula=[active_done_cf], stopIfTrue=True, fill=fill(PALETTE["exub"]), font=font(8.5, PALETTE["cloud"], bold=True)),
    )
    add_tip(ws, "C13:C47", "Task ID", "Auto-numbered task ID (kept unlocked so row sorting works smoothly).")
    add_tip(ws, "D13:D47", "Task Name", "Type your task here — charts, calendar, focus queue & progress bar activate automatically.")
    add_date_picker(ws, "K13:L47")
    add_tip(ws, "K13:L47", "Start / Due Date", "Double-click for date picker or type date (e.g. 2026-12-10). Due tasks sync to [06] CALENDAR.")
    add_tip(ws, "M13:M47", "Auto Days Left / Daily", "Shows countdown vs Today, DAILY/WEEKLY cadence, or DONE when finished.")
    add_tip(ws, "O13:O47", "Auto LED Progress Bar", "Updates automatically from PROG % or DONE [✓]. Do not type here.")
    add_date_picker(ws, "P13:P47")
    add_tip(ws, "P13:P47", "Completion Date (Auto-Reset)", "Stamp Today (Ctrl+; or double-click). Daily tasks auto-reset next day; Weekly tasks auto-reset next Sunday.")

    add_dropdown(ws, "F13:F47", PRIORITIES_LIST, allow_blank=True)
    add_dropdown(ws, "G13:G47", STATUSES_LIST, allow_blank=True)
    add_dropdown(ws, "H13:H47", TASK_CATEGORIES_LIST, allow_blank=True)
    add_dropdown(ws, "I13:I47", TASK_TYPES_LIST, allow_blank=True, allow_custom=True)
    add_dropdown(ws, "J13:J47", OWNER_PRESETS_LIST, allow_blank=True, allow_custom=True)
    add_dropdown(ws, "N13:N47", TASK_PROG_LIST, allow_blank=True, allow_custom=True)
    add_tip(ws, "I13:I47", "Task Type", "Daily Task (resets daily), Weekly (resets weekly), or One-Time.")
    add_tip(ws, "J13:J47", "Owner / Tag", "Pick a preset (Me/Team/Work/Home) or type any name.")
    add_tip(ws, "N13:N47", "Task Progress %", "Pick 0%–100% or type any %. Checking DONE [✓] or 100% completes task.")

    # Priority, Status & Task Type Pills
    for val, bg_c, fg_c in [
        ('"Urgent"', PALETTE["crimson"], PALETTE["cloud"]),
        ('"High"',   PALETTE["exub"],    PALETTE["cloud"]),
        ('"Medium"', PALETTE["orange"],  PALETTE["chaos"]),
        ('"Low"',    PALETTE["copper"],  PALETTE["cloud"]),
    ]:
        ws.conditional_formatting.add("F13:F47", CellIsRule(operator="equal", formula=[val], fill=fill(bg_c), font=font(8, fg_c, bold=True)))

    for val, bg_c, fg_c in [
        ('"Complete"',    PALETTE["yellow"],  PALETTE["chaos"]),
        ('"In Progress"', PALETTE["exub"],    PALETTE["cloud"]),
        ('"Review"',      PALETTE["orange"],  PALETTE["chaos"]),
        ('"On Hold"',     PALETTE["copper"],  PALETTE["cloud"]),
        ('"New"',         PALETTE["thunder"], PALETTE["cloud"]),
    ]:
        ws.conditional_formatting.add("G13:G47", CellIsRule(operator="equal", formula=[val], fill=fill(bg_c), font=font(8, fg_c, bold=True)))

    ws.conditional_formatting.add("I13:I47", CellIsRule(operator="equal", formula=['"Daily Task"'], fill=fill(PALETTE["choc"]), font=font(8, PALETTE["orange"], bold=True)))
    ws.conditional_formatting.add("I13:I47", CellIsRule(operator="equal", formula=['"Weekly"'],     fill=fill(PALETTE["elev_sub"]), font=font(8, PALETTE["yellow"], bold=True)))

    # Muted auto placeholders, Daily/Weekly badges, Completion Strikethrough & Progress Bar highlights
    ws.conditional_formatting.add("M13:M47", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
    ws.conditional_formatting.add("O13:O47", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
    ws.conditional_formatting.add("M13:M47", CellIsRule(operator="equal", formula=['"DONE"'], stopIfTrue=True, fill=fill(PALETTE["shoewax"]), font=font(8, PALETTE["yellow"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("M13:M47", CellIsRule(operator="equal", formula=['"DAILY"'], stopIfTrue=True, fill=fill(PALETTE["choc"]), font=font(8, PALETTE["orange"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("M13:M47", CellIsRule(operator="equal", formula=['"WEEKLY"'], stopIfTrue=True, fill=fill(PALETTE["elev_sub"]), font=font(8, PALETTE["yellow"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("M13:M47", CellIsRule(operator="lessThan", formula=["0"], stopIfTrue=True, fill=fill(PALETTE["crimson"]), font=font(8, PALETTE["cloud"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("M13:M47", CellIsRule(operator="between", formula=["0", "2"], stopIfTrue=True, fill=fill(PALETTE["yellow"]), font=font(8, PALETTE["chaos"], bold=True, family=HUD_FONT)))

    done_row_formula = f'AND($D13<>"",{active_done_cf})'
    for rng in ["C13:E47", "H13:L47", "N13:N47", "P13:P47"]:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[done_row_formula], stopIfTrue=True, font=font(8.5, PALETTE["dull"], strike=True)))
    ws.conditional_formatting.add("O13:O47", FormulaRule(formula=[done_row_formula], stopIfTrue=True, font=font(8.5, PALETTE["yellow"], bold=True, family=HUD_FONT)))

    # Task Table Footer (Row 48)
    ws.row_dimensions[48].height = 21
    ws.merge_cells("B48:L48")
    ws["B48"] = f'="OPEN: "&(COUNTA(D13:D47)-Telemetry_Engine!AR12)&"   •   IN PROGRESS: "&Telemetry_Engine!AR13&"   •   DAILY: "&Telemetry_Engine!AR71&"/"&Telemetry_Engine!AR70&"   •   COMPLETED: "&Telemetry_Engine!AR12&"   •   OVERDUE: "&{overdue_fml}'
    ws["M48"] = "AVG:"
    ws["N48"] = "=IFERROR(AVERAGE(Telemetry_Engine!BY13:BY47),0)"
    ws.merge_cells("O48:P48"); ws["O48"] = '=REPT("■",ROUND(N48*8,0))&REPT("□",8-ROUND(N48*8,0))'
    style_range(ws, "B48:L48", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "M48:M48", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=row_border(top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "N48:N48", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), num_fmt="0%", font_name=HUD_FONT)
    style_range(ws, "O48:P48", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)

    # Row 49: Execution Timing & Owner Split Telemetry (wires up OWNER, START & DONE DATE)
    ws.row_dimensions[49].height = 19
    ws.merge_cells("B49:G49")
    ws["B49"] = '="ON-TIME RATE: "&IF(Telemetry_Engine!AR69=0,"—",TEXT(Telemetry_Engine!AR68,"0%"))&"   •   AVG TURNAROUND: "&IF(COUNT(Telemetry_Engine!BW13:BW47)=0,"—",TEXT(Telemetry_Engine!AR67,"0.0")&" days")'
    ws.merge_cells("H49:P49")
    ws["H49"] = '="OWNER SPLIT  //  ME: "&Telemetry_Engine!AR60&"   •   TEAM: "&Telemetry_Engine!AR61&"   •   WORK: "&Telemetry_Engine!AR62&"   •   HOME: "&Telemetry_Engine!AR63&"   •   OTHER: "&Telemetry_Engine!AR64&"  "'
    style_range(ws, "B49:G49", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=7.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "H49:P49", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)

    add_footer_guide(ws, 50, 2, 16, "[GUIDE]  CLICK ROW 12 ARROWS TO FILTER/SORT   •   PICK TYPE = DAILY TASK FOR RECURRING TASKS   •   CHECK [✓] OR COMPLETE TO FINISH   •   TODAY = Ctrl+;")
    ws.row_dimensions[51].height = 8


# ------------------------------------------------------------------------------
# 5. MONTHLY CALENDAR (DEDICATED FULL-PAGE AUTO CALENDAR)
# ------------------------------------------------------------------------------
def build_monthly_calendar(ws):
    paint_canvas(ws, 37, 17)
    configure_page(ws, landscape=True, fit_height=1)

    ws.column_dimensions["A"].width = 2.5
    ws.column_dimensions["B"].width = 5.0
    for c in range(3, 17):
        ws.column_dimensions[get_column_letter(c)].width = 12.5
    ws.column_dimensions["Q"].width = 2.5

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  3),
        ("Task Tracker",         "[02] TASKS",     4,  5),
        ("Planner & Schedule",   "[03] PLANNER",   6,  7),
        ("Sleep & Wellness Log", "[04] SLEEP LOG", 8,  9),
        ("Bills & Finance",      "[05] BILLS",    10, 10),
        ("Monthly Calendar",     "[06] CALENDAR", 11, 12),
        ("Monthly Dashboard",    "[07] MONTHLY",  13, 14),
        ("Annual Dashboard",     "[08] ANNUAL",   15, 16),
    ]
    add_nav_bar(ws, "Monthly Calendar", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 16, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:L4")
    ws["B4"] = "HORIZON  //  MONTHLY CALENDAR  •  AUTO-SYNCED TO TASKS [02], EVENTS [03] & BILLS [05]"
    style_range(ws, "B4:L4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.merge_cells("M4:P4")
    ws["M4"] = '="ACTIVE: "&UPPER(\'Daily Habit Tracker\'!O4)&" "&\'Daily Habit Tracker\'!R4'
    style_range(ws, "M4:P4", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    # Top Live Summary Strip (Rows 6..7)
    ws.row_dimensions[5].height = 4
    ws.row_dimensions[6].height = 16
    ws.row_dimensions[7].height = 20
    m_start_expr = "DATE(YEAR('Daily Habit Tracker'!$W$4),MONTH('Daily Habit Tracker'!$W$4),1)"
    m_end_expr = "EOMONTH('Daily Habit Tracker'!$W$4,0)"
    t_over_expr = 'COUNTIFS(Telemetry_Engine!$BK$13:$BK$47,">0",Telemetry_Engine!$BK$13:$BK$47,"<"&Telemetry_Engine!$B$10)'
    b_over_expr = 'COUNTIFS(Telemetry_Engine!$BL$11:$BL$30,">0",Telemetry_Engine!$BL$11:$BL$30,"<"&Telemetry_Engine!$B$10)'

    cal_kpis = [
        (2,  5,  "OPEN TASKS THIS MONTH",  f'=COUNTIFS(Telemetry_Engine!$BK$13:$BK$47,">="&{m_start_expr},Telemetry_Engine!$BK$13:$BK$47,"<="&{m_end_expr})&" Due"', PALETTE["orange"]),
        (6,  9,  "OPEN EVENTS THIS MONTH", f'=COUNTIFS(Telemetry_Engine!$BM$11:$BM$30,">="&{m_start_expr},Telemetry_Engine!$BM$11:$BM$30,"<="&{m_end_expr})&" Events"', PALETTE["yellow"]),
        (10, 12, "UNPAID BILLS THIS MONTH",f'=COUNTIFS(Telemetry_Engine!$BL$11:$BL$30,">="&{m_start_expr},Telemetry_Engine!$BL$11:$BL$30,"<="&{m_end_expr})&" Bills"', PALETTE["exub"]),
        (13, 16, "OVERDUE (TASKS + BILLS)",f'=({t_over_expr}+{b_over_expr})&" Overdue"', PALETTE["crimson"]),
    ]
    for c1, c2, lbl, fml, acc_c in cal_kpis:
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        make_card_box(ws, 6, c1, 7, c2, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=acc_c)
        ws.merge_cells(f"{l1}6:{l2}6"); ws[f"{l1}6"] = lbl
        ws.merge_cells(f"{l1}7:{l2}7"); ws[f"{l1}7"] = fml
        style_range(ws, f"{l1}6:{l2}6", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=acc_c, bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
        style_range(ws, f"{l1}7:{l2}7", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=9.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)

    ws.conditional_formatting.add(
        "M7:P7",
        FormulaRule(formula=['VALUE(LEFT(M7,FIND(" ",M7)-1))>0'], fill=fill(PALETTE["crimson"]), font=font(9.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )

    # Calendar Grid Header (Rows 9..10)
    ws.row_dimensions[8].height = 5
    ws.row_dimensions[9].height = 18
    ws.row_dimensions[10].height = 17
    sec_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))

    ws.merge_cells("B9:P9")
    ws["B9"] = '="[ MONTHLY CALENDAR ]  •  "&UPPER(\'Daily Habit Tracker\'!O4)&" "&\'Daily Habit Tracker\'!R4&"   (▸ TASK   •   • EVENT   •   $ BILL)"'
    style_range(ws, "B9:P9", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)

    ws["B10"] = "WK"
    style_range(ws, "B10:B10", bg=PALETTE["chaos"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    for dow_idx, dow_lbl in enumerate(["SUNDAY", "MONDAY", "TUESDAY", "WEDNESDAY", "THURSDAY", "FRIDAY", "SATURDAY"]):
        c1 = 3 + dow_idx * 2
        c2 = c1 + 1
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        ws.merge_cells(f"{l1}10:{l2}10")
        ws[f"{l1}10"] = dow_lbl
        style_range(ws, f"{l1}10:{l2}10", bg=PALETTE["elev_sub"], fg=PALETTE["dust"] if dow_idx in (0, 6) else PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    cal_start_expr = f"({m_start_expr}-(WEEKDAY({m_start_expr},1)-1))"
    for wk in range(6):
        r_date = 11 + wk * 4
        r_l1 = r_date + 1
        r_l2 = r_date + 2
        r_l3 = r_date + 3
        ws.row_dimensions[r_date].height = 20.0
        ws.row_dimensions[r_l1].height = 34.0
        ws.row_dimensions[r_l2].height = 34.0
        ws.row_dimensions[r_l3].height = 34.0

        ws.merge_cells(f"B{r_date}:B{r_l3}")
        ws[f"B{r_date}"] = f"W{wk+1}"
        style_range(ws, f"B{r_date}:B{r_l3}", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

        for dow in range(7):
            c1 = 3 + dow * 2
            c2 = c1 + 1
            l1, l2 = get_column_letter(c1), get_column_letter(c2)
            offset = wk * 7 + dow
            d_ref = f"{l2}{r_date}"

            ws[d_ref] = f"={cal_start_expr}+{offset}"
            t_cnt = f"COUNTIF(Telemetry_Engine!$BK$13:$BK$47,{d_ref})"
            e_cnt = f"COUNTIF(Telemetry_Engine!$BM$11:$BM$30,{d_ref})"
            b_cnt = f"COUNTIF(Telemetry_Engine!$BL$11:$BL$30,{d_ref})"

            ws[f"{l1}{r_date}"] = (
                f"=IF(MONTH({d_ref})<>MONTH('Daily Habit Tracker'!$W$4),\"\","
                f"IF(({t_cnt}+{e_cnt}+{b_cnt})=0,\"\","
                f"TRIM(IF({t_cnt}>0,{t_cnt}&\"T \",\"\")&IF({e_cnt}>0,{e_cnt}&\"E \",\"\")&IF({b_cnt}>0,{b_cnt}&\"B\",\"\"))))"
            )
            ws.merge_cells(f"{l1}{r_l1}:{l2}{r_l1}")
            ws[f"{l1}{r_l1}"] = (
                f"=IF(MONTH({d_ref})<>MONTH('Daily Habit Tracker'!$W$4),\"\","
                f"IFERROR(\"▸ \"&INDEX('Task Tracker'!$D$13:$D$47,MATCH({d_ref},Telemetry_Engine!$BK$13:$BK$47,0)),\"\"))"
            )
            ws.merge_cells(f"{l1}{r_l2}:{l2}{r_l2}")
            ws[f"{l1}{r_l2}"] = (
                f"=IF(MONTH({d_ref})<>MONTH('Daily Habit Tracker'!$W$4),\"\","
                f"IFERROR(\"• \"&INDEX('Planner & Schedule'!$C$11:$C$30,MATCH({d_ref},Telemetry_Engine!$BM$11:$BM$30,0)),\"\"))"
            )
            ws.merge_cells(f"{l1}{r_l3}:{l2}{r_l3}")
            ws[f"{l1}{r_l3}"] = (
                f"=IF(MONTH({d_ref})<>MONTH('Daily Habit Tracker'!$W$4),\"\","
                f"IFERROR(\"$ \"&INDEX('Bills & Finance'!$C$11:$C$30,MATCH({d_ref},Telemetry_Engine!$BL$11:$BL$30,0)),\"\"))"
            )

            hdr_bg = PALETTE["shoewax"] if dow in (0, 6) else PALETTE["input_bg"]
            style_range(
                ws, f"{l1}{r_date}:{l1}{r_date}", bg=hdr_bg, fg=PALETTE["orange"], sz=7.5, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1),
                border=Border(left=side(PALETTE["thunder"]), top=side(PALETTE["thunder"]), bottom=side(PALETTE["hairline"])),
                font_name=HUD_FONT,
            )
            style_range(
                ws, f"{d_ref}:{d_ref}", bg=hdr_bg, fg=PALETTE["cloud"], sz=9, bold=True,
                align=Alignment(horizontal="right", vertical="center"),
                border=Border(right=side(PALETTE["thunder"]), top=side(PALETTE["thunder"]), bottom=side(PALETTE["hairline"])),
                num_fmt="d", font_name=HUD_FONT,
            )
            style_range(
                ws, f"{l1}{r_l1}:{l2}{r_l1}", bg=PALETTE["chaos"], fg=PALETTE["yellow"], sz=8, bold=False,
                align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True),
                border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"])),
            )
            style_range(
                ws, f"{l1}{r_l2}:{l2}{r_l2}", bg=PALETTE["chaos"], fg=PALETTE["dust"], sz=8, bold=False,
                align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True),
                border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"])),
            )
            style_range(
                ws, f"{l1}{r_l3}:{l2}{r_l3}", bg=PALETTE["chaos"], fg=PALETTE["orange"], sz=8, bold=False,
                align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True),
                border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), bottom=side(PALETTE["thunder"])),
            )

            d_abs = f"${l2}${r_date}"
            ws.conditional_formatting.add(
                f"{l1}{r_date}:{l2}{r_l3}",
                FormulaRule(formula=[f"MONTH({d_abs})<>MONTH($J$19)"], stopIfTrue=True, fill=fill(PALETTE["dim_bg"]), font=font(8, PALETTE["thunder"], family=HUD_FONT)),
            )
            ws.conditional_formatting.add(
                f"{l1}{r_l1}:{l2}{r_l3}",
                FormulaRule(formula=[f'AND(MONTH({d_abs})=MONTH($J$19),OR(${l1}${r_l1}<>"",${l1}${r_l2}<>"",${l1}${r_l3}<>""))'], fill=fill(PALETTE["choc"]), font=font(8, PALETTE["yellow"], bold=True)),
            )

        date_cols_sqref = " ".join(f"{get_column_letter(4 + d * 2)}{r_date}" for d in range(7))
        ws.conditional_formatting.add(
            date_cols_sqref,
            FormulaRule(formula=[f"D{r_date}=TODAY()"], stopIfTrue=True, fill=fill(PALETTE["orange"]), font=font(9, PALETTE["chaos"], bold=True, family=HUD_FONT)),
        )

    add_tip(ws, "C11:P34", "Auto Monthly Calendar", "Auto-synced to Tasks [02], Events [03] & Bills [05]. Completed items clear automatically.")
    ws.row_dimensions[35].height = 4
    add_footer_guide(ws, 36, 2, 16, "[GUIDE]  100% AUTO-SYNCED CALENDAR   •   ADD TASKS IN [02], EVENTS IN [03], BILLS IN [05]   •   COMPLETED ITEMS CLEAR AUTOMATICALLY")
    ws.row_dimensions[37].height = 8


# ------------------------------------------------------------------------------
# 6. PLANNER & SCHEDULE (RADAR + 20 EVENTS + WEEKLY FOCUS NOTES)
# ------------------------------------------------------------------------------
def build_planner_schedule(ws):
    paint_canvas(ws, 34, 18)
    configure_page(ws, landscape=True, fit_height=1)

    col_widths = {
        1: 2.5,  2: 11.5,
        3: 13.4, 4: 13.4, 5: 13.4, 6: 13.4, 7: 13.4, 8: 11.5, 9: 9.4,
        10: 2.0,
        11: 11.0, 12: 13.2, 13: 13.2, 14: 10.5, 15: 11.4, 16: 10.5, 17: 8.8,
        18: 2.5,
    }
    for c, w in col_widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  3),
        ("Task Tracker",         "[02] TASKS",     4,  5),
        ("Planner & Schedule",   "[03] PLANNER",   6,  7),
        ("Sleep & Wellness Log", "[04] SLEEP LOG", 8,  9),
        ("Bills & Finance",      "[05] BILLS",    10, 11),
        ("Monthly Calendar",     "[06] CALENDAR", 12, 13),
        ("Monthly Dashboard",    "[07] MONTHLY",  14, 15),
        ("Annual Dashboard",     "[08] ANNUAL",   16, 17),
    ]
    add_nav_bar(ws, "Planner & Schedule", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 17, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:M4")
    ws["B4"] = "HORIZON  //  PLANNER, EVENTS & WEEKLY FOCUS"
    style_range(ws, "B4:M4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.merge_cells("N4:Q4")
    ws["N4"] = '="ACTIVE: "&UPPER(\'Daily Habit Tracker\'!O4)&" "&\'Daily Habit Tracker\'!R4'
    style_range(ws, "N4:Q4", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    # Top Planner Radar KPI Strip (Rows 6..7)
    ws.row_dimensions[5].height = 6
    ws.row_dimensions[6].height = 16
    ws.row_dimensions[7].height = 22
    t_next7 = 'COUNTIFS(Telemetry_Engine!$BK$13:$BK$47,">="&Telemetry_Engine!$B$10,Telemetry_Engine!$BK$13:$BK$47,"<="&(Telemetry_Engine!$B$10+7))'
    t_over = 'COUNTIFS(Telemetry_Engine!$BK$13:$BK$47,">0",Telemetry_Engine!$BK$13:$BK$47,"<"&Telemetry_Engine!$B$10)'
    b_over = 'COUNTIFS(Telemetry_Engine!$BL$11:$BL$30,">0",Telemetry_Engine!$BL$11:$BL$30,"<"&Telemetry_Engine!$B$10)'

    radar_kpis = [
        (2,  4,  "TASKS DUE NEXT 7D",  f'={t_next7}&" Open"',                None,      PALETTE["orange"]),
        (5,  7,  "OVERDUE ITEMS",      f'=({t_over}+{b_over})&" Overdue"',    None,      PALETTE["crimson"]),
        (8,  9,  "BILLS PAID [05]",    "=Telemetry_Engine!AR56",              "0%",      PALETTE["yellow"]),
        (11, 12, "OPEN EVENTS",        '=Telemetry_Engine!AR57&" Open"',      None,      PALETTE["exub"]),
        (13, 15, "MONTH HABIT %",      "=Telemetry_Engine!B8",                "0.0%",    PALETTE["orange"]),
        (16, 17, "AVG SLEEP [04]",     "='Sleep & Wellness Log'!B6",          '0.0" h"', PALETTE["dust"]),
    ]
    for c1, c2, lbl, val_fml, nf, acc_c in radar_kpis:
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        make_card_box(ws, 6, c1, 7, c2, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=acc_c)
        ws.merge_cells(f"{l1}6:{l2}6"); ws[f"{l1}6"] = lbl
        ws.merge_cells(f"{l1}7:{l2}7"); ws[f"{l1}7"] = val_fml
        style_range(ws, f"{l1}6:{l2}6", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=acc_c, bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
        style_range(ws, f"{l1}7:{l2}7", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=9.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), num_fmt=nf, font_name=HUD_FONT)

    ws.conditional_formatting.add(
        "E7:G7",
        FormulaRule(formula=['VALUE(LEFT(E7,FIND(" ",E7)-1))>0'], fill=fill(PALETTE["crimson"]), font=font(9.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )

    ws.row_dimensions[8].height = 8
    ws.row_dimensions[9].height = 21
    ws.row_dimensions[10].height = 19
    sec_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))

    # Left (B9:I31): EVENTS & APPOINTMENTS (20 Rows: 11..30)
    ws.merge_cells("B9:I9"); ws["B9"] = "[ EVENTS & APPOINTMENTS  //  20 SLOTS  •  SYNC TO [06] CALENDAR ]"
    style_range(ws, "B9:I9", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)

    ws["B10"] = "DATE"; ws.merge_cells("C10:G10"); ws["C10"] = "EVENT / APPOINTMENT"; ws["H10"] = "TIME ▼"; ws["I10"] = "DONE ✓"
    style_range(ws, "B10:I10", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for idx in range(20):
        r = 11 + idx
        ws.row_dimensions[r].height = 18.5
        inp_bg = PALETTE["input_bg"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == 19 else PALETTE["hairline"]
        ws.merge_cells(f"C{r}:G{r}")
        style_range(ws, f"B{r}:B{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"C{r}:G{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=9, align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), border=row_border(bot_c=bot_c))
        style_range(ws, f"H{r}:H{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"I{r}:I{r}", bg=PALETTE["chaos"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]))
        ws[f"B{r}"].number_format = "yyyy-mm-dd"
        ws[f"H{r}"].number_format = "h:mm AM/PM"

    ws.row_dimensions[31].height = 20.5
    ws.merge_cells("B31:G31"); ws["B31"] = "EVENTS COMPLETED:"
    ws.merge_cells("H31:I31"); ws["H31"] = f'={count_checked("I11:I30")}&" / "&COUNTA(C11:C30)'
    style_range(ws, "B31:G31", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=row_border(left_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "H31:I31", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    add_date_picker(ws, "B11:B30")
    add_tip(ws, "B11:B30", "Event Date", "Double-click for date picker or type date (e.g. 2026-12-10) — appears on [06] CALENDAR.")
    add_dropdown(ws, "H11:H30", EVENT_TIMES_LIST, allow_blank=True, allow_custom=True)
    add_tip(ws, "H11:H30", "Event Time", "Pick a preset time or type any time.")
    attach_check_ux(ws, "I11:I30", "I11", PALETTE["exub"], checked_fg=PALETTE["cloud"], font_sz=8.5)
    ws.conditional_formatting.add("B11:H30", FormulaRule(formula=[f'AND($C11<>"",{is_checked("I11")})'], stopIfTrue=True, font=font(8.5, PALETTE["dull"], strike=True)))
    ws.conditional_formatting.add("B11:B30", FormulaRule(formula=[f'AND($B11<>"",$B11<TODAY(),NOT({is_checked("I11")}))'], fill=fill(PALETTE["crimson"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)))

    # Right (K9:Q31): WEEKLY FOCUS & NOTES SCRATCHPAD (20 Rows: 11..30)
    ws.merge_cells("K9:Q9"); ws["K9"] = "[ WEEKLY FOCUS & NOTES  //  SCRATCHPAD ]"
    style_range(ws, "K9:Q9", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)
    ws.merge_cells("K10:Q10"); ws["K10"] = "KEY PRIORITIES, REMINDERS & MEETING NOTES"
    style_range(ws, "K10:Q10", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    for idx in range(20):
        r = 11 + idx
        inp_bg = PALETTE["input_bg"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == 19 else PALETTE["hairline"]
        ws.merge_cells(f"K{r}:Q{r}")
        style_range(ws, f"K{r}:Q{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=9, align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=bot_c))
    ws.merge_cells("K31:Q31"); ws["K31"] = '=COUNTA(K11:K30)&" / 20 Notes Logged"'
    style_range(ws, "K31:Q31", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    add_tip(ws, "K11:Q30", "Weekly Focus & Notes", "Jot down weekly priorities, meeting prep, or quick reminders.")

    ws.row_dimensions[32].height = 6
    add_footer_guide(ws, 33, 2, 17, "[GUIDE]  ADD UP TO 20 EVENTS   •   EVENT DATES SYNC TO [06] CALENDAR   •   CHECK [✓] TO CLEAR FROM CALENDAR   •   TODAY = Ctrl+;")


# ------------------------------------------------------------------------------
# 6. BILLS & FINANCE (20 BILLS + BUDGET + CATEGORY BREAKDOWN)
# ------------------------------------------------------------------------------
def build_bills_finance(ws):
    paint_canvas(ws, 47, 18)
    configure_page(ws, landscape=True, fit_height=1)

    col_widths = {
        1: 2.5,  2: 13.0,
        3: 12.0, 4: 12.0, 5: 12.0, 6: 12.0,
        7: 11.0, 8: 11.0,
        9: 11.0, 10: 11.0,
        11: 11.0, 12: 11.0,
        13: 9.0,
        14: 10.5, 15: 10.5,
        16: 11.5, 17: 11.5,
        18: 2.5,
    }
    for c, w in col_widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  3),
        ("Task Tracker",         "[02] TASKS",     4,  5),
        ("Planner & Schedule",   "[03] PLANNER",   6,  7),
        ("Sleep & Wellness Log", "[04] SLEEP LOG", 8,  9),
        ("Bills & Finance",      "[05] BILLS",    10, 11),
        ("Monthly Calendar",     "[06] CALENDAR", 12, 13),
        ("Monthly Dashboard",    "[07] MONTHLY",  14, 15),
        ("Annual Dashboard",     "[08] ANNUAL",   16, 17),
    ]
    add_nav_bar(ws, "Bills & Finance", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 17, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:K4")
    ws["B4"] = "HORIZON  //  MONTHLY BILLS, SUBSCRIPTIONS & BUDGET MATRIX"
    style_range(ws, "B4:K4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)

    ws.merge_cells("L4:M4"); ws["L4"] = "CURRENCY ▼"
    ws["N4"] = "$"
    ws.merge_cells("O4:Q4"); ws["O4"] = '="ACTIVE: "&UPPER(\'Daily Habit Tracker\'!O4)&" "&\'Daily Habit Tracker\'!R4'
    style_range(ws, "L4:M4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "N4:N4", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=10, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), font_name=HUD_FONT)
    style_range(ws, "O4:Q4", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    add_dropdown(ws, "N4", CURRENCIES_LIST, allow_blank=False, allow_custom=True)
    add_tip(ws, "N4", "Select Currency", "Pick $, ₹, €, £, ¥, A$, C$, CHF (or type any symbol).")

    # Top KPI Strip (Rows 6..7)
    ws.row_dimensions[5].height = 6
    ws.row_dimensions[6].height = 17
    ws.row_dimensions[7].height = 23
    ws.row_dimensions[8].height = 7

    bill_kpis = [
        (2,  4,  "TOTAL BILLS",           "=SUM(K11:K30)",                                                                        "$#,##0.00", PALETTE["exub"],    False),
        (5,  7,  "PAID SO FAR",           '=SUMPRODUCT(--((M11:M30=TRUE)+(M11:M30=1)+(M11:M30="x")+(M11:M30="X")+(M11:M30="✓")>0),K11:K30)', "$#,##0.00", PALETTE["orange"],  False),
        (8,  9,  "REMAINING DUE",         "=B7-E7",                                                                               "$#,##0.00", PALETTE["crimson"], False),
        (10, 11, "PAID RATE",             "=IFERROR(E7/B7,0)",                                                                    "0.0%",      PALETTE["yellow"],  False),
        (12, 14, "MONTHLY BUDGET (EDIT)", None,                                                                                   "$#,##0.00", PALETTE["dust"],    True),
        (15, 17, "BUDGET VARIANCE",       '=IF(OR(L7="",L7=0),"SET BUDGET",L7-B7)',                                               "$#,##0.00", PALETTE["exub"],    False),
    ]
    for c1, c2, lbl, val, nfmt, acc, is_inp in bill_kpis:
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        bg_c = PALETTE["input_bg"] if is_inp else PALETTE["shoewax"]
        make_card_box(ws, 6, c1, 7, c2, bg=bg_c, border_color=PALETTE["thunder"], top_accent=acc)
        ws.merge_cells(f"{l1}6:{l2}6"); ws.merge_cells(f"{l1}7:{l2}7")
        ws[f"{l1}6"] = lbl; ws[f"{l1}7"] = val
        style_range(ws, f"{l1}6:{l2}6", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)
        style_range(ws, f"{l1}7:{l2}7", bg=bg_c, fg=PALETTE["cloud"] if not is_inp else PALETTE["orange"], sz=11.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["dull"]) if is_inp else None, num_fmt=nfmt, font_name=HUD_FONT)

    add_tip(ws, "L7", "Monthly Bills Budget", "Optional: type your monthly bills budget cap to track remaining variance.")

    # Main 20-Row Bills Table (Rows 9..31)
    ws.row_dimensions[9].height = 20
    ws.row_dimensions[10].height = 19
    sec_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))
    ws.merge_cells("B9:Q9"); ws["B9"] = "[ MONTHLY BILLS & SUBSCRIPTIONS  //  20 SLOTS  •  DUE DATES SYNC TO [06] CALENDAR ]"
    style_range(ws, "B9:Q9", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)

    ws["B10"] = "DUE DATE"
    ws.merge_cells("C10:F10"); ws["C10"] = "BILL / SUBSCRIPTION"
    ws.merge_cells("G10:H10"); ws["G10"] = "CATEGORY ▼"
    ws.merge_cells("I10:J10"); ws["I10"] = "BUDGET / EST"
    ws.merge_cells("K10:L10"); ws["K10"] = "ACTUAL AMT"
    ws["M10"] = "PAID ✓"
    ws.merge_cells("N10:O10"); ws["N10"] = "STATUS (AUTO)"
    ws.merge_cells("P10:Q10"); ws["P10"] = "NOTES / CYCLE"
    style_range(ws, "B10:Q10", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for idx in range(20):
        r = 11 + idx
        ws.row_dimensions[r].height = 18.0
        inp_bg = PALETTE["input_bg"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        row_bg = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == 19 else PALETTE["hairline"]

        ws.merge_cells(f"C{r}:F{r}")
        ws.merge_cells(f"G{r}:H{r}")
        ws.merge_cells(f"I{r}:J{r}")
        ws.merge_cells(f"K{r}:L{r}")
        ws.merge_cells(f"N{r}:O{r}")
        ws.merge_cells(f"P{r}:Q{r}")

        ws[f"N{r}"] = (
            f'=IF(C{r}="","—",IF(OR(M{r}=TRUE,M{r}=1,M{r}="x",M{r}="X",M{r}="✓"),"PAID",'
            f'IF(AND(B{r}<>"",B{r}<Telemetry_Engine!$B$10),"OVERDUE",'
            f'IF(AND(B{r}<>"",B{r}<=Telemetry_Engine!$B$10+3),"DUE SOON","UPCOMING"))))'
        )

        style_range(ws, f"B{r}:B{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c), num_fmt="yyyy-mm-dd", font_name=HUD_FONT)
        style_range(ws, f"C{r}:F{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=9, align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), border=row_border(bot_c=bot_c))
        style_range(ws, f"G{r}:H{r}", bg=inp_bg, fg=PALETTE["dust"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c))
        style_range(ws, f"I{r}:J{r}", bg=inp_bg, fg=PALETTE["spanish"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="$#,##0.00", font_name=HUD_FONT)
        style_range(ws, f"K{r}:L{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="$#,##0.00", font_name=HUD_FONT)
        style_range(ws, f"M{r}:M{r}", bg=PALETTE["chaos"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]))
        style_range(ws, f"N{r}:O{r}", bg=row_bg, fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["hairline"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"P{r}:Q{r}", bg=inp_bg, fg=PALETTE["spanish"], sz=8.5, align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), border=row_border(left_c=PALETTE["hairline"], right_c=PALETTE["thunder"], bot_c=bot_c))

    ws.row_dimensions[31].height = 20.5
    ws.merge_cells("B31:H31"); ws["B31"] = '=COUNTA(C11:C30)&" ACTIVE BILLS   •   "&' + count_checked("M11:M30") + '&" PAID"'
    ws.merge_cells("I31:J31"); ws["I31"] = "=SUM(I11:I30)"
    ws.merge_cells("K31:L31"); ws["K31"] = "=SUM(K11:K30)"
    ws.merge_cells("M31:Q31"); ws["M31"] = '="VARIANCE VS EST: "&IF(I31-K31<0,"-"&N4&TEXT(ABS(I31-K31),"#,##0"),N4&TEXT(I31-K31,"#,##0"))'
    style_range(ws, "B31:H31", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "I31:J31", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), num_fmt="$#,##0.00", font_name=HUD_FONT)
    style_range(ws, "K31:L31", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), num_fmt="$#,##0.00", font_name=HUD_FONT)
    style_range(ws, "M31:Q31", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)

    add_date_picker(ws, "B11:B30")
    add_dropdown(ws, "G11:G30", BILL_CATEGORIES_LIST, allow_blank=True)
    add_tip(ws, "B11:B30", "Bill Due Date", "Double-click for date picker or type due date (e.g. 2026-12-15) — syncs to [06] CALENDAR.")
    attach_check_ux(ws, "M11:M30", "M11", PALETTE["exub"], checked_fg=PALETTE["cloud"], font_sz=8.5)

    ws.conditional_formatting.add("B11:L30", FormulaRule(formula=[f'AND($C11<>"",{is_checked("M11")})'], stopIfTrue=True, font=font(8.5, PALETTE["dull"], strike=True)))
    ws.conditional_formatting.add("B11:B30", FormulaRule(formula=[f'AND($B11<>"",$B11<TODAY(),NOT({is_checked("M11")}))'], stopIfTrue=True, fill=fill(PALETTE["crimson"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("B11:B30", FormulaRule(formula=[f'AND($B11<>"",$B11>=TODAY(),$B11<=TODAY()+3,NOT({is_checked("M11")}))'], fill=fill(PALETTE["yellow"]), font=font(8.5, PALETTE["chaos"], bold=True, family=HUD_FONT)))

    ws.conditional_formatting.add("N11:O30", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
    for st_val, bg_c, fg_c in [
        ('"PAID"',     PALETTE["yellow"],  PALETTE["chaos"]),
        ('"OVERDUE"',  PALETTE["crimson"], PALETTE["cloud"]),
        ('"DUE SOON"', PALETTE["orange"],  PALETTE["chaos"]),
        ('"UPCOMING"', PALETTE["thunder"], PALETTE["cloud"]),
    ]:
        ws.conditional_formatting.add("N11:O30", CellIsRule(operator="equal", formula=[st_val], stopIfTrue=True, fill=fill(bg_c), font=font(8, fg_c, bold=True, family=HUD_FONT)))

    # Bottom Zone (33..45): Category Breakdown Table (B33:H42) + Category Bar Chart (I33:Q45)
    ws.row_dimensions[32].height = 8
    ws.row_dimensions[33].height = 20
    ws.row_dimensions[34].height = 18

    ws.merge_cells("B33:H33"); ws["B33"] = "[ SPENDING BY CATEGORY  //  AUTO BREAKDOWN ]"
    style_range(ws, "B33:H33", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)
    ws.merge_cells("B34:C34"); ws["B34"] = "CATEGORY"
    ws["D34"] = "COUNT"
    ws.merge_cells("E34:F34"); ws["E34"] = "ACTUAL"
    ws["G34"] = "PAID"
    ws["H34"] = "SHARE"
    style_range(ws, "B34:H34", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for idx in range(7):
        r = 35 + idx
        eng_r = 83 + idx
        ws.row_dimensions[r].height = 18.0
        r_bg = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == 6 else PALETTE["hairline"]
        ws.merge_cells(f"B{r}:C{r}"); ws.merge_cells(f"E{r}:F{r}")
        ws[f"B{r}"] = f"=Telemetry_Engine!AQ{eng_r}"
        ws[f"D{r}"] = f"=Telemetry_Engine!AT{eng_r}"
        ws[f"E{r}"] = f"=Telemetry_Engine!AR{eng_r}"
        ws[f"G{r}"] = f"=Telemetry_Engine!AS{eng_r}"
        ws[f"H{r}"] = f"=IFERROR(E{r}/$B$7,0)"
        style_range(ws, f"B{r}:C{r}", bg=r_bg, fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c))
        style_range(ws, f"D{r}:D{r}", bg=r_bg, fg=PALETTE["spanish"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"E{r}:F{r}", bg=r_bg, fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="$#,##0.00", font_name=HUD_FONT)
        style_range(ws, f"G{r}:G{r}", bg=r_bg, fg=PALETTE["dust"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="$#,##0", font_name=HUD_FONT)
        style_range(ws, f"H{r}:H{r}", bg=r_bg, fg=PALETTE["yellow"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt="0%", font_name=HUD_FONT)

    ws.row_dimensions[42].height = 19.5
    ws.merge_cells("B42:H42"); ws["B42"] = '="TOP CATEGORY: "&IF($B$7=0,"—",INDEX(B35:B41,MATCH(MAX(E35:E41),E35:E41,0)))'
    style_range(ws, "B42:H42", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)

    for r in range(43, 46):
        ws.row_dimensions[r].height = 17.5
    ws.merge_cells("B43:E43"); ws["B43"] = "ALERT WATCH"
    ws.merge_cells("F43:H43"); ws["F43"] = '=COUNTIF(N11:N30,"OVERDUE")&" Late  •  "&COUNTIF(N11:N30,"DUE SOON")&" Soon"'
    ws.merge_cells("B44:E44"); ws["B44"] = "OPEN BILLS"
    ws.merge_cells("F44:H44"); ws["F44"] = '=(COUNTIF(N11:N30,"OVERDUE")+COUNTIF(N11:N30,"DUE SOON")+COUNTIF(N11:N30,"UPCOMING"))&" Unpaid"'
    style_range(ws, "B43:E43", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
    style_range(ws, "F43:H43", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
    style_range(ws, "B44:E44", bg=PALETTE["zebra_bg"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "F44:H44", bg=PALETTE["zebra_bg"], fg=PALETTE["yellow"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)

    bill_cat_bar = BarChart()
    bill_cat_bar.type = "bar"; bill_cat_bar.gapWidth = 44
    bill_cat_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=82, max_row=89), titles_from_data=True)
    bill_cat_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=83, max_row=89))
    bill_cat_bar.x_axis.scaling.orientation = "maxMin"
    bill_cat_bar.y_axis.scaling.min = 0; bill_cat_bar.y_axis.number_format = "#,##0.##"
    style_chart_mono(bill_cat_bar, "BILLS SPEND BY CATEGORY", PALETTE["cloud"], show_legend=False)
    if bill_cat_bar.series:
        pts = []
        for idx, cc in enumerate([PALETTE["crimson"], PALETTE["exub"], PALETTE["orange"], PALETTE["yellow"], PALETTE["exub"], PALETTE["copper"], PALETTE["thunder"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = cc; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        bill_cat_bar.series[0].dPt = pts
    anchor_chart(ws, bill_cat_bar, 9, 33, 17, 44)

    add_currency_cf(ws, dec_ranges=("B7:I7", "L7:Q7", "I11:L30", "I31:L31", "E35:F41"), int_ranges=("G35:G41",), same_sheet=True)

    add_footer_guide(ws, 46, 2, 17, "[GUIDE]  ADD UP TO 20 BILLS   •   DUE DATES SYNC TO [06] CALENDAR   •   PICK CURRENCY IN N4   •   TODAY = Ctrl+;")


# ------------------------------------------------------------------------------
# 5. ANNUAL DASHBOARD
# ------------------------------------------------------------------------------
def build_annual_dashboard(ws):
    paint_canvas(ws, 37, 16)
    configure_page(ws, landscape=True, fit_height=1)

    col_widths = {
        1: 2.5,
        2: 11.25, 3: 11.25, 4: 11.25, 5: 11.25, 6: 13.0,
        7: 11.25, 8: 11.25, 9: 11.25, 10: 13.0,
        11: 15.05, 12: 15.05, 13: 15.05, 14: 15.05, 15: 15.05,
        16: 2.5,
    }
    for c, w in col_widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    add_nav_bar(ws, "Annual Dashboard")

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 15, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:O4")
    ws["B4"] = "HORIZON  //  ANNUAL COMMAND OVERVIEW  •  12-MONTH HABITS, SLEEP, TASKS & BILLS ARCHIVE"
    style_range(ws, "B4:O4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)

    # Row 5-7: True Annual Executive KPI Command Strip (B6:O7)
    ws.row_dimensions[5].height = 6
    ws.row_dimensions[6].height = 16
    ws.row_dimensions[7].height = 22
    ann_kpis = [
        (2,  4,  "ANNUAL HABIT AVG",    '=IFERROR(AVERAGEIF(C10:C21,">0"),0)', "0.0%",      PALETTE["exub"]),
        (5,  7,  "ANNUAL AVG SLEEP",    '=IFERROR(AVERAGEIF(D10:D21,">0"),0)', '0.0" hrs"', PALETTE["orange"]),
        (8,  11, "ANNUAL AVG TASKS %",  '=IFERROR(AVERAGEIF(E10:E21,">0"),0)', "0.0%",      PALETTE["yellow"]),
        (12, 15, "ANNUAL TOTAL BILLS",  "=SUM(F10:F21)",                      "$#,##0",    PALETTE["copper"]),
    ]
    for c1, c2, lbl, fml, nf, acc_c in ann_kpis:
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        make_card_box(ws, 6, c1, 7, c2, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=acc_c)
        ws.merge_cells(f"{l1}6:{l2}6"); ws[f"{l1}6"] = lbl
        ws.merge_cells(f"{l1}7:{l2}7"); ws[f"{l1}7"] = fml
        style_range(ws, f"{l1}6:{l2}6", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=acc_c, bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
        style_range(ws, f"{l1}7:{l2}7", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), num_fmt=nf, font_name=HUD_FONT)

    ws.row_dimensions[8].height = 7
    ws.row_dimensions[9].height = 24

    hdrs_ann = [
        ("B", "MONTH"),
        ("C", "HABIT %\n(LIVE)"),
        ("D", "SLEEP\n(LIVE)"),
        ("E", "TASKS %\n(LIVE)"),
        ("F", "BILLS\n(LIVE)"),
        ("G", "ARCH HAB\n(EDIT)"),
        ("H", "ARCH HRS\n(EDIT)"),
        ("I", "ARCH TSK\n(EDIT)"),
        ("J", "ARCH BILL\n(EDIT)"),
    ]
    for col_l, txt in hdrs_ann:
        ws[f"{col_l}9"] = txt
        style_range(ws, f"{col_l}9:{col_l}9", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=7, bold=True, align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"])), font_name=HUD_FONT)

    for idx, m_abbr in enumerate(MONTH_ABBRS):
        r = 10 + idx
        m_num = idx + 1
        ws.row_dimensions[r].height = 17.5
        r_bg = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == 11 else PALETTE["hairline"]
        ws[f"B{r}"] = m_abbr
        ws[f"C{r}"] = f'=IF(MONTH(\'Daily Habit Tracker\'!$W$4)={m_num},Telemetry_Engine!B8,IF(G{r}="",0,G{r}))'
        ws[f"D{r}"] = f'=IF(MONTH(\'Daily Habit Tracker\'!$W$4)={m_num},\'Sleep & Wellness Log\'!B6,IF(H{r}="",0,H{r}))'
        ws[f"E{r}"] = f'=IF(MONTH(\'Daily Habit Tracker\'!$W$4)={m_num},\'Task Tracker\'!B7,IF(I{r}="",0,I{r}))'
        ws[f"F{r}"] = f'=IF(MONTH(\'Daily Habit Tracker\'!$W$4)={m_num},\'Bills & Finance\'!B7,IF(J{r}="",0,J{r}))'
        for col_l in ("G", "H", "I", "J"):
            ws[f"{col_l}{r}"] = None
        style_range(ws, f"B{r}:B{r}", bg=r_bg, fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"C{r}:C{r}", bg=r_bg, fg=PALETTE["dust"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="0%", font_name=HUD_FONT)
        style_range(ws, f"D{r}:D{r}", bg=r_bg, fg=PALETTE["spanish"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt='0.0"h"', font_name=HUD_FONT)
        style_range(ws, f"E{r}:E{r}", bg=r_bg, fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="0%", font_name=HUD_FONT)
        style_range(ws, f"F{r}:F{r}", bg=r_bg, fg=PALETTE["yellow"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="$#,##0", font_name=HUD_FONT)
        style_range(ws, f"G{r}:G{r}", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="0%", font_name=HUD_FONT)
        style_range(ws, f"H{r}:H{r}", bg=PALETTE["input_bg"], fg=PALETTE["dust"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="0.0", font_name=HUD_FONT)
        style_range(ws, f"I{r}:I{r}", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="0%", font_name=HUD_FONT)
        style_range(ws, f"J{r}:J{r}", bg=PALETTE["input_bg"], fg=PALETTE["yellow"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt="$#,##0", font_name=HUD_FONT)

    ws.conditional_formatting.add(
        "B10:J21",
        FormulaRule(formula=['MONTH(INDIRECT("\'Daily Habit Tracker\'!$W$4"))=(ROW()-9)'], fill=fill(PALETTE["choc"]), font=font(8.5, PALETTE["yellow"], bold=True, family=HUD_FONT)),
    )
    add_currency_cf(ws, int_ranges=("L7:O7", "F10:F21", "J10:J21"))

    add_tip(ws, "G10:G21", "Archive Habit %", "Log past months' final habit completion % (e.g. 82%) once a month ends.")
    add_tip(ws, "H10:H21", "Archive Sleep Hrs", "Log past months' average sleep hours (e.g. 7.6) once a month ends.")
    add_tip(ws, "I10:I21", "Archive Tasks %", "Log past months' task completion % (e.g. 90%) once a month ends.")
    add_tip(ws, "J10:J21", "Archive Bills Total", "Log past months' total bills amount once a month ends.")

    ann_bar = BarChart()
    ann_bar.type = "col"; ann_bar.gapWidth = 45
    ann_bar.add_data(Reference(ws, min_col=3, min_row=9, max_row=21), titles_from_data=True)
    ann_bar.set_categories(Reference(ws, min_col=2, min_row=10, max_row=21))
    ann_bar.y_axis.scaling.min = 0; ann_bar.y_axis.scaling.max = 1; ann_bar.y_axis.number_format = "0%"
    style_chart_mono(ann_bar, "ANNUAL DAILY HABITS COMPLETION (%)", PALETTE["cloud"], show_legend=False)
    if ann_bar.series:
        ann_bar.series[0].graphicalProperties.solidFill = PALETTE["exub"]
        ann_bar.series[0].graphicalProperties.line.noFill = True
    anchor_chart(ws, ann_bar, 11, 9, 15, 21)

    ws.row_dimensions[22].height = 8
    for r in range(23, 36):
        ws.row_dimensions[r].height = 17.5

    sleep_ann = AreaChart()
    sleep_ann.add_data(Reference(ws, min_col=4, min_row=9, max_row=21), titles_from_data=True)
    sleep_ann.set_categories(Reference(ws, min_col=2, min_row=10, max_row=21))
    sleep_ann.y_axis.scaling.min = 0; sleep_ann.y_axis.scaling.max = 10; sleep_ann.y_axis.number_format = '0.0" h"'
    style_chart_mono(sleep_ann, "ANNUAL SLEEP TREND  //  AVG HRS", PALETTE["cloud"], show_legend=False)
    if sleep_ann.series:
        s = sleep_ann.series[0]
        s.graphicalProperties.solidFill = PALETTE["choc"]
        s.graphicalProperties.line.solidFill = PALETTE["orange"]
        s.graphicalProperties.line.width = 26000
        if hasattr(s, "smooth"):
            s.smooth = True
    anchor_chart(ws, sleep_ann, 2, 23, 6, 35)

    tasks_ann = BarChart()
    tasks_ann.type = "col"; tasks_ann.gapWidth = 45
    tasks_ann.add_data(Reference(ws, min_col=5, min_row=9, max_row=21), titles_from_data=True)
    tasks_ann.set_categories(Reference(ws, min_col=2, min_row=10, max_row=21))
    tasks_ann.y_axis.scaling.min = 0; tasks_ann.y_axis.scaling.max = 1; tasks_ann.y_axis.number_format = "0%"
    style_chart_mono(tasks_ann, "ANNUAL TASKS COMPLETION (%)", PALETTE["cloud"], show_legend=False)
    if tasks_ann.series:
        tasks_ann.series[0].graphicalProperties.solidFill = PALETTE["yellow"]
        tasks_ann.series[0].graphicalProperties.line.noFill = True
    anchor_chart(ws, tasks_ann, 7, 23, 10, 35)

    bills_ann = BarChart()
    bills_ann.type = "col"; bills_ann.gapWidth = 45
    bills_ann.add_data(Reference(ws, min_col=6, min_row=9, max_row=21), titles_from_data=True)
    bills_ann.set_categories(Reference(ws, min_col=2, min_row=10, max_row=21))
    bills_ann.y_axis.scaling.min = 0; bills_ann.y_axis.number_format = "#,##0.##"
    style_chart_mono(bills_ann, "ANNUAL BILLS SPEND  //  12-MONTH TREND", PALETTE["cloud"], show_legend=False)
    if bills_ann.series:
        bills_ann.series[0].graphicalProperties.solidFill = PALETTE["orange"]
        bills_ann.series[0].graphicalProperties.line.noFill = True
    anchor_chart(ws, bills_ann, 11, 23, 15, 35)

    add_footer_guide(ws, 36, 2, 15, "[GUIDE]  LOG PAST MONTHS IN ARCHIVE COLS (G–J)   •   CURRENT MONTH SYNCS AUTOMATICALLY FROM [01]–[05]")


if __name__ == "__main__":
    out = build_workbook("Horizon.xlsx")
    print(f"Successfully generated: {out}")
