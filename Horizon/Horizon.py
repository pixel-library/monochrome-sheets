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
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule, CellIsRule, Rule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, DoughnutChart, AreaChart, Reference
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
        f'({prefix}$D$13:$D$34<>"")*'
        f'({prefix}$B$13:$B$34<>TRUE)*({prefix}$B$13:$B$34<>1)*({prefix}$B$13:$B$34<>"x")*'
        f'({prefix}$B$13:$B$34<>"X")*({prefix}$B$13:$B$34<>"✓")*({prefix}$G$13:$G$34<>"Complete")'
    )


def attach_check_ux(ws, cell_range, top_left_cell, checked_fill, checked_fg=PALETTE["chaos"], font_sz=8.5):
    dv = DataValidation(type="list", formula1="=Telemetry_Engine!$AY$5:$AY$5", allow_blank=True)
    dv.showDropDown = False
    dv.showInputMessage = True
    dv.promptTitle = "Quick Check"
    dv.prompt = "Pick ✓ from dropdown, or type 1 / x (Del to clear)."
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
    """Attach a non-blocking Excel input prompt tooltip to a cell or range."""
    dv = DataValidation(allow_blank=True)
    dv.showInputMessage = True
    dv.promptTitle = title
    dv.prompt = message
    ws.add_data_validation(dv)
    dv.add(cell_range)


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
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25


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
            ("Planner & Bills",      "[03] PLANNER",   6,  7),
            ("Sleep & Wellness Log", "[04] SLEEP LOG", 8,  9),
            ("Monthly Dashboard",    "[05] MONTHLY",  10, 12),
            ("Annual Dashboard",     "[06] ANNUAL",   13, 15),
        ]
    else:
        tabs = custom_spans

    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 28
    for sheet_name, label, c1, c2 in tabs:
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

    ws_planner = wb.create_sheet("Planner & Bills")
    ws_planner.sheet_properties.tabColor = PALETTE["shoewax"]

    ws_sleep = wb.create_sheet("Sleep & Wellness Log")
    ws_sleep.sheet_properties.tabColor = PALETTE["elev_sub"]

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
    build_planner_bills(ws_planner)
    build_monthly_dashboard(ws_dash)
    build_annual_dashboard(ws_annual)

    ws_eng.sheet_state = "hidden"
    ws_eng.protection.sheet = True
    wb.security.lockStructure = True

    protect_sheet(ws_daily, ["O4:Q4", "R4:S4", "AE4:AQ4", "C16:E30", "F16:AN30", "F36:AN38"])
    protect_sheet(ws_tasks, ["B13:B47", "D13:K47", "M13:M47", "O13:O47"], allow_filter=True)
    protect_sheet(ws_planner, ["C23:I39", "K23:Q32", "Q35", "K37:Q46"])
    protect_sheet(ws_sleep, ["G6:K6", "D11:E41"])
    protect_sheet(ws_dash, ["B35:P38"])
    protect_sheet(ws_annual, ["F10:G21", "M17:O21", "B36:M41"])

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    for sheet in (ws_dash, ws_daily, ws_sleep, ws_tasks, ws_planner, ws_annual):
        sheet.views.sheetView[0].showZeros = True
        sheet.views.sheetView[0].showRuler = False

    ws_dash.print_area = "A1:Q46"
    ws_daily.print_area = "A1:AR40"
    ws_sleep.print_area = "A1:AH57"
    ws_tasks.print_area = "A1:P50"
    ws_planner.print_area = "A1:R49"
    ws_annual.print_area = "A1:P44"

    for ws_obj, cell_ref in [
        (ws_dash, "B35"),
        (ws_daily, "C16"),
        (ws_sleep, "D11"),
        (ws_tasks, "D13"),
        (ws_planner, "C23"),
        (ws_annual, "F10"),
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
    ws["B4"] = "=MAX(F4:AN4)"
    ws["A5"] = "Completed Check-ins"
    ws["B5"] = "=SUM('Daily Habit Tracker'!F32:AN32)"
    ws["A6"] = "Total Goal Sum"
    ws["B6"] = "=SUM('Daily Habit Tracker'!E16:E30)"
    ws["A7"] = "Possible Elapsed"
    ws["B7"] = "=B2*B4"
    ws["A8"] = "Monthly Completion %"
    ws["B8"] = "=IF(B7=0,0,B5/B7)"
    ws["A10"] = "Today Date"
    ws["B10"] = "=TODAY()"

    for d in range(1, 36):
        col_idx = 5 + d
        col = get_column_letter(col_idx)
        ws.cell(row=3, column=col_idx, value=f"D{d:02d}")
        rng_d = f"'Daily Habit Tracker'!{col}16:{col}30"
        ws.cell(row=4, column=col_idx, value=f"=IF({count_checked(rng_d)}>0,{d},0)")

    for r in HABIT_ROWS:
        ws.cell(row=r, column=3, value=f"='Daily Habit Tracker'!C{r}")
        for d in range(1, 36):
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
    wk_cols = [("Week 1","F","L"),("Week 2","M","S"),("Week 3","T","Z"),("Week 4","AA","AG"),("Week 5","AH","AN")]
    for idx, (wn, cs, ce) in enumerate(wk_cols, start=40):
        ws.cell(row=idx, column=2, value=wn)
        ws.cell(row=idx, column=3, value=f"=SUM('Daily Habit Tracker'!{cs}32:{ce}32)")
        ws.cell(row=idx, column=4, value="=7*$B$2")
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
    for d in range(1, 36):
        r = 46 + d
        col = get_column_letter(5 + d)
        ws.cell(row=r, column=2, value=f"='Daily Habit Tracker'!{col}14")
        ws.cell(row=r, column=3, value=f"='Daily Habit Tracker'!{col}31")

    ws["B84"] = "Rank"; ws["C84"] = "Score"; ws["D84"] = "Habit"; ws["E84"] = "% Done"; ws["F84"] = "Done"; ws["G84"] = "Goal"
    ws["J84"] = "SrcHabit"; ws["K84"] = "SrcPct"; ws["L84"] = "TieScore"; ws["M84"] = "SrcDone"; ws["N84"] = "SrcGoal"

    for i, src_r in enumerate(HABIT_ROWS):
        r = 85 + i
        rk = i + 1
        ws.cell(row=r, column=10, value=f'=IF(\'Daily Habit Tracker\'!C{src_r}="","",\'Daily Habit Tracker\'!C{src_r})')
        ws.cell(row=r, column=11, value=f'=IF(\'Daily Habit Tracker\'!C{src_r}="",-1,\'Daily Habit Tracker\'!AO{src_r})')
        ws.cell(row=r, column=12, value=f"=K{r}+(20-{rk})*0.00001")
        ws.cell(row=r, column=13, value=f"={count_checked(chr(39)+'Daily Habit Tracker'+chr(39)+'!F'+str(src_r)+':AN'+str(src_r))}")
        ws.cell(row=r, column=14, value=f"='Daily Habit Tracker'!E{src_r}")

        ws.cell(row=r, column=2, value=rk)
        ws.cell(row=r, column=3, value=f"=LARGE($L$85:$L$99,B{r})")
        ws.cell(row=r, column=4, value=f'=IF(INDEX($K$85:$K$99,MATCH(C{r},$L$85:$L$99,0))<0,"",INDEX($J$85:$J$99,MATCH(C{r},$L$85:$L$99,0)))')
        ws.cell(row=r, column=5, value=f'=IF(D{r}="",0,INDEX($K$85:$K$99,MATCH(C{r},$L$85:$L$99,0)))')
        ws.cell(row=r, column=6, value=f"=INDEX($M$85:$M$99,MATCH(C{r},$L$85:$L$99,0))")
        ws.cell(row=r, column=7, value=f"=INDEX($N$85:$N$99,MATCH(C{r},$L$85:$L$99,0))")

    ws["AQ4"] = "Priority"; ws["AR4"] = "Count"
    for idx, p_name in enumerate(["Urgent", "High", "Medium", "Low"], start=5):
        ws.cell(row=idx, column=43, value=p_name)
        ws.cell(row=idx, column=44, value=f"=COUNTIFS('Task Tracker'!$D$13:$D$47,\"<>\",'Task Tracker'!$F$13:$F$47,AQ{idx})")

    ws["AQ11"] = "Status"; ws["AR11"] = "Count"
    ws.cell(row=12, column=43, value="Complete")
    ws.cell(
        row=12, column=44,
        value="=SUMPRODUCT(--(('Task Tracker'!$D$13:$D$47<>\"\")*(('Task Tracker'!$B$13:$B$47=TRUE)+('Task Tracker'!$B$13:$B$47=1)+('Task Tracker'!$B$13:$B$47=\"x\")+('Task Tracker'!$B$13:$B$47=\"X\")+('Task Tracker'!$B$13:$B$47=\"✓\")+('Task Tracker'!$G$13:$G$47=\"Complete\")>0)))",
    )
    for idx, s_name in enumerate(["In Progress", "Review", "On Hold", "New"], start=13):
        ws.cell(row=idx, column=43, value=s_name)
        if s_name == "New":
            ws.cell(
                row=idx, column=44,
                value="=SUMPRODUCT(--(('Task Tracker'!$D$13:$D$47<>\"\")*(('Task Tracker'!$B$13:$B$47<>TRUE)*('Task Tracker'!$B$13:$B$47<>1)*('Task Tracker'!$B$13:$B$47<>\"x\")*('Task Tracker'!$B$13:$B$47<>\"X\")*('Task Tracker'!$B$13:$B$47<>\"✓\"))*(('Task Tracker'!$G$13:$G$47=\"New\")+('Task Tracker'!$G$13:$G$47=\"\")>0)))",
            )
        else:
            ws.cell(
                row=idx, column=44,
                value=f"=SUMPRODUCT(--(('Task Tracker'!$D$13:$D$47<>\"\")*(('Task Tracker'!$B$13:$B$47<>TRUE)*('Task Tracker'!$B$13:$B$47<>1)*('Task Tracker'!$B$13:$B$47<>\"x\")*('Task Tracker'!$B$13:$B$47<>\"X\")*('Task Tracker'!$B$13:$B$47<>\"✓\"))*('Task Tracker'!$G$13:$G$47=AQ{idx})))",
            )

    ws["AS12"] = "UrgentPendingFlag"
    for r in range(13, 48):
        ws.cell(
            row=r, column=45,
            value=f'=IF(AND(\'Task Tracker\'!D{r}<>"",\'Task Tracker\'!F{r}="Urgent",NOT({is_checked(f"\'Task Tracker\'!B{r}")}),\'Task Tracker\'!G{r}<>"Complete"),1,0)',
        )

    ws["AQ19"] = "Annual Seg"; ws["AR19"] = "Value"
    ws["AQ20"] = "Completed"; ws["AR20"] = "=AVERAGE('Annual Dashboard'!C10:'Annual Dashboard'!C21)"
    ws["AQ21"] = "Remaining"; ws["AR21"] = "=1-AR20"

    ws["AQ23"] = "Life Area"; ws["AR23"] = "% Complete"
    area_cols = [("Health","B"),("Relationships","D"),("Career","F"),("Finance","H"),("Self Care","J"),("Growth","L")]
    for idx, (a_name, a_col) in enumerate(area_cols, start=24):
        ws.cell(row=idx, column=43, value=a_name)
        ws.cell(row=idx, column=44, value=f"='Annual Dashboard'!{a_col}42")

    ws["AQ31"] = "Task Category"; ws["AR31"] = "Count"
    task_cats = ["Deep Work","Health & Fuel","Operations","Learning","Personal","Admin"]
    for idx, tc_name in enumerate(task_cats, start=32):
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
    ws["AQ54"] = "EventsTotal";      ws["AR54"] = "=COUNTA('Planner & Bills'!$L$23:$L$32)"
    ws["AQ55"] = "EventsDone";       ws["AR55"] = f"={count_checked(chr(39) + 'Planner & Bills' + chr(39) + '!$Q$23:$Q$32')}"
    ws["AQ56"] = "BillsPaidPct";     ws["AR56"] = "=IFERROR('Planner & Bills'!N47/'Planner & Bills'!L47,0)"
    ws["AQ57"] = "TimeBlocksBooked"; ws["AR57"] = "=COUNTA('Planner & Bills'!$C$23:$I$39)"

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
    for i, v in enumerate(task_cats, start=5):
        ws.cell(row=i, column=49, value=v)

    ws["AX4"] = "BillCategories"
    for i, v in enumerate(["Housing","Utilities","Subscriptions","Health","Living","Debt","Other"], start=5):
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
    for i, cur in enumerate(["$", "₹", "€", "£"], start=5):
        ws.cell(row=i, column=56, value=cur)

    ws["BE4"] = "Ratings1to5"
    for i, v in enumerate([1, 2, 3, 4, 5], start=5):
        ws.cell(row=i, column=57, value=v)

    ws["BF4"] = "WaterGlasses"
    for i, v in enumerate([0, 2, 4, 6, 7, 8, 9, 10, 12, 14, 16, 20], start=5):
        ws.cell(row=i, column=58, value=v)

    ws["BG4"] = "GoalDays"
    for i, v in enumerate([5, 10, 15, 20, 21, 25, 28, 30, 31, 35], start=5):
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

    # Indexed open-item due dates for fast non-volatile COUNTIF/COUNTIFS across Calendar, Radar & Focus Queue
    ws["BK12"] = "OpenTaskDueDate"
    ws["BN12"] = "FocusScore"
    for idx, r in enumerate(range(13, 48)):
        open_cond = f'AND(\'Task Tracker\'!D{r}<>"",NOT({is_checked(f"\'Task Tracker\'!B{r}")}),\'Task Tracker\'!G{r}<>"Complete")'
        ws.cell(row=r, column=63, value=f'=IF({open_cond},\'Task Tracker\'!K{r},"")')
        due_expr = f'IF(\'Task Tracker\'!K{r}="",1000,100000-\'Task Tracker\'!K{r})'
        pri_expr = f'IF(\'Task Tracker\'!F{r}="Urgent",500,IF(\'Task Tracker\'!F{r}="High",200,IF(\'Task Tracker\'!F{r}="Medium",50,0)))'
        tie_val = round((50 - idx) * 0.0001, 4)
        ws.cell(row=r, column=66, value=f'=IF({open_cond},{due_expr}+{pri_expr}+{tie_val},-1)')

    # Top 5 Active Focus Queue (BO..BU, rows 13..17)
    for col_i, h_txt in [(67,"FocusRank"),(68,"Score"),(69,"Task"),(70,"Priority"),(71,"Due"),(72,"Left"),(73,"Status")]:
        ws.cell(row=12, column=col_i, value=h_txt)
    for rk in range(1, 6):
        rr = 12 + rk
        ws.cell(row=rr, column=67, value=rk)
        ws.cell(row=rr, column=68, value=f"=LARGE($BN$13:$BN$47,BO{rr})")
        ws.cell(row=rr, column=69, value=f'=IF(BP{rr}<0,"",INDEX(\'Task Tracker\'!$D$13:$D$47,MATCH(BP{rr},$BN$13:$BN$47,0)))')
        for col_i, src_col in [(70,"F"),(71,"K"),(72,"L"),(73,"G")]:
            idx_expr = f"INDEX('Task Tracker'!${src_col}$13:${src_col}$47,MATCH(BP{rr},$BN$13:$BN$47,0))"
            ws.cell(row=rr, column=col_i, value=f'=IF(BQ{rr}="","",IF({idx_expr}="","—",{idx_expr}))')

    ws["BL36"] = "OpenBillDueDate"
    for r in range(37, 47):
        ws.cell(
            row=r, column=64,
            value=f'=IF(AND(\'Planner & Bills\'!L{r}<>"",NOT({is_checked(f"\'Planner & Bills\'!Q{r}")})),\'Planner & Bills\'!K{r},"")',
        )

    ws["BM22"] = "OpenEventDate"
    for r in range(23, 33):
        ws.cell(
            row=r, column=65,
            value=f'=IF(AND(\'Planner & Bills\'!L{r}<>"",NOT({is_checked(f"\'Planner & Bills\'!Q{r}")})),\'Planner & Bills\'!K{r},"")',
        )


# ------------------------------------------------------------------------------
# 1. MONTHLY DASHBOARD
# ------------------------------------------------------------------------------
def build_monthly_dashboard(ws):
    paint_canvas(ws, 46, 17)
    configure_page(ws, landscape=True, fit_height=1)

    for c in range(2, 17):
        ws.column_dimensions[get_column_letter(c)].width = 12.0
    ws.column_dimensions["A"].width = 2.5
    ws.column_dimensions["Q"].width = 2.5

    nav_spans_md = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  4),
        ("Task Tracker",         "[02] TASKS",     5,  6),
        ("Planner & Bills",      "[03] PLANNER",   7,  8),
        ("Sleep & Wellness Log", "[04] SLEEP LOG", 9, 11),
        ("Monthly Dashboard",    "[05] MONTHLY",  12, 13),
        ("Annual Dashboard",     "[06] ANNUAL",   14, 16),
    ]
    add_nav_bar(ws, "Monthly Dashboard", custom_spans=nav_spans_md)

    ws.row_dimensions[3].height = 10
    for r in range(4, 12):
        ws.row_dimensions[r].height = 19.5

    # Top Left Hero Month Card (Editorial Dark Shoe Wax + Candlelight Ember Top Accent)
    make_card_box(ws, 4, 2, 11, 4, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:D5"); ws["B4"] = "=UPPER('Daily Habit Tracker'!O4)"
    hero_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "thick"), bottom=side(PALETTE["hairline"]))
    style_range(ws, "B4:D5", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=18, bold=True, align=Alignment(horizontal="center", vertical="center"), border=hero_hdr_bdr, font_name=HUD_FONT)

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
    area_prog.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=3, min_row=46, max_row=81), titles_from_data=True)
    area_prog.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=2, min_row=47, max_row=81))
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

    # Pillar 2 Center (G15:K32): Tasks by Status Bar + Task Command Snapshot
    st_bar = BarChart()
    st_bar.type = "bar"; st_bar.gapWidth = 46
    st_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=11, max_row=16), titles_from_data=True)
    st_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=12, max_row=16))
    st_bar.x_axis.scaling.orientation = "maxMin"
    st_bar.y_axis.scaling.min = 0; st_bar.y_axis.majorUnit = 1; st_bar.y_axis.number_format = "#,##0"
    style_chart_mono(st_bar, "TASKS BY STATUS  //  [02] LIVE", PALETTE["cloud"], show_legend=False)
    if st_bar.series:
        pts = []
        for idx, sc in enumerate([PALETTE["yellow"], PALETTE["exub"], PALETTE["orange"], PALETTE["copper"], PALETTE["thunder"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = sc; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        st_bar.series[0].dPt = pts
    anchor_chart(ws, st_bar, 7, 15, 11, 25)

    ws.merge_cells("G27:K27"); ws["G27"] = "[ TASK COMMAND SNAPSHOT  //  FROM 02 ]"
    style_range(ws, "G27:K27", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=hdr_accent, font_name=HUD_FONT)

    task_snap = [
        (28, "Total / Open",    '=Telemetry_Engine!AR49&" Total"', '=Telemetry_Engine!AR51&" Open"', None,  PALETTE["cloud"], PALETTE["dust"]),
        (29, "Completed",       '=Telemetry_Engine!AR50&" Done"',  "='Task Tracker'!B7",           "0.0%", PALETTE["yellow"], PALETTE["orange"]),
        (30, "Today / Overdue", '=Telemetry_Engine!AR52&" Today"', '=Telemetry_Engine!AR53&" Late"', None, PALETTE["orange"], PALETTE["dust"]),
        (31, "Top Urgent",      "=IF('Task Tracker'!L4=\"\",\"All Clear\",'Task Tracker'!L4)", None, None, PALETTE["cloud"], PALETTE["cloud"]),
        (32, "Next Queue #1",   '=IF(Telemetry_Engine!BQ13="","All Clear",Telemetry_Engine!BQ13)', '=IF(Telemetry_Engine!BQ13="","—",Telemetry_Engine!BT13)', None, PALETTE["cloud"], PALETTE["orange"]),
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
        FormulaRule(formula=["Telemetry_Engine!$AR$53>0"], fill=fill(PALETTE["crimson"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )

    # Pillar 3 Right (L15:P32): Tasks by Category Bar + Wellness & Planner Snapshot
    cat_bar = BarChart()
    cat_bar.type = "bar"; cat_bar.gapWidth = 46
    cat_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=31, max_row=37), titles_from_data=True)
    cat_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=32, max_row=37))
    cat_bar.x_axis.scaling.orientation = "maxMin"
    cat_bar.y_axis.scaling.min = 0; cat_bar.y_axis.majorUnit = 1; cat_bar.y_axis.number_format = "#,##0"
    style_chart_mono(cat_bar, "TASKS BY CATEGORY  //  WORKLOAD", PALETTE["cloud"], show_legend=False)
    if cat_bar.series:
        pts = []
        for idx, cc in enumerate([PALETTE["exub"], PALETTE["orange"], PALETTE["yellow"], PALETTE["crimson"], PALETTE["copper"], PALETTE["choc"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = cc; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        cat_bar.series[0].dPt = pts
    anchor_chart(ws, cat_bar, 12, 15, 16, 25)

    ws.merge_cells("L27:P27"); ws["L27"] = "[ WELLNESS & PLANNER  //  03 & 04 ]"
    style_range(ws, "L27:P27", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=hdr_accent, font_name=HUD_FONT)

    wp_snap = [
        (28, "Sleep / Goal Hit", "='Sleep & Wellness Log'!B6",        "='Sleep & Wellness Log'!L6", '0.0" hrs"', "0%",     PALETTE["cloud"], PALETTE["orange"]),
        (29, "Water / Mood",     "='Sleep & Wellness Log'!R6",        "='Sleep & Wellness Log'!W6", '0.0" gls"', '0.0"/5"', PALETTE["dust"], PALETTE["spanish"]),
        (30, "Time-Blocks",      '=Telemetry_Engine!AR57&" / 119"',    "=Telemetry_Engine!AR57/119",  None,       "0%",     PALETTE["cloud"], PALETTE["dust"]),
        (31, "Events Done",      "='Planner & Bills'!P33",             "=IF(Telemetry_Engine!AR54=0,0,Telemetry_Engine!AR55/Telemetry_Engine!AR54)", None, "0%", PALETTE["cloud"], PALETTE["yellow"]),
        (32, "Bills Paid",       "='Planner & Bills'!N47",             "=Telemetry_Engine!AR56",      "$#,##0",   "0%",     PALETTE["yellow"], PALETTE["orange"]),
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
    for cur_idx, (cur_sym, fmt_int) in enumerate([("₹", '"₹"#,##0'), ("€", '"€"#,##0'), ("£", '"£"#,##0')]):
        ws.conditional_formatting.add(
            "N32:O32",
            Rule(
                type="expression",
                formula=[f"'Planner & Bills'!$Q$35=\"{cur_sym}\""],
                dxf=DifferentialStyle(numFmt=NumberFormat(numFmtId=166 + cur_idx * 2, formatCode=fmt_int)),
            ),
        )

    # Bottom: 5 Weekly Goals + 5 Monochrome Rings
    ws.row_dimensions[32].height = 18
    ws.row_dimensions[33].height = 10
    ws.row_dimensions[34].height = 20
    for r in range(35, 39):
        ws.row_dimensions[r].height = 17.5
    for r in range(39, 46):
        ws.row_dimensions[r].height = 18

    wk_meta = [
        (2,  "[W1] GOALS (+✓)", PALETTE["crimson"], PALETTE["cloud"], PALETTE["elev_sub"], PALETTE["crimson"], 8),
        (5,  "[W2] GOALS (+✓)", PALETTE["exub"],    PALETTE["cloud"], PALETTE["elev_sub"], PALETTE["exub"],    10),
        (8,  "[W3] GOALS (+✓)", PALETTE["orange"],  PALETTE["chaos"], PALETTE["elev_sub"], PALETTE["orange"],  12),
        (11, "[W4] GOALS (+✓)", PALETTE["yellow"],  PALETTE["chaos"], PALETTE["elev_sub"], PALETTE["yellow"],  14),
        (14, "[W5] GOALS (+✓)", PALETTE["exub"],    PALETTE["cloud"], PALETTE["elev_sub"], PALETTE["exub"],    16),
    ]
    for w_idx, (c1, w_ttl, chk_bg, chk_fg, hdr_bg, ring_col, eng_col) in enumerate(wk_meta):
        c_end = c1 + 2
        l1, l2, l3 = get_column_letter(c1), get_column_letter(c1 + 1), get_column_letter(c_end)
        ws.merge_cells(f"{l1}34:{l3}34"); ws[f"{l1}34"] = w_ttl
        wk_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(ring_col, "medium"), bottom=side(PALETTE["thunder"]))
        style_range(ws, f"{l1}34:{l3}34", bg=hdr_bg, fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=wk_bdr, font_name=HUD_FONT)

        for r in range(35, 39):
            bot_c = PALETTE["thunder"] if r == 38 else PALETTE["hairline"]
            ws.merge_cells(f"{l1}{r}:{l2}{r}")
            ws[f"{l1}{r}"] = None; ws[f"{l3}{r}"] = None
            style_range(ws, f"{l1}{r}:{l2}{r}", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c))
            style_range(ws, f"{l3}{r}:{l3}{r}", bg=PALETTE["chaos"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]))

        attach_check_ux(ws, f"{l3}35:{l3}38", f"{l3}35", chk_bg, checked_fg=chk_fg, font_sz=8)
        ws.conditional_formatting.add(
            f"{l1}35:{l2}38",
            FormulaRule(formula=[f'AND({l1}35<>"",{is_checked(f"{l3}35")})'], font=font(8, PALETTE["dull"], strike=True)),
        )

        w_don = DoughnutChart()
        w_don.holeSize = 66
        w_don.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=eng_col + 1, min_row=39, max_row=41), titles_from_data=True)
        w_don.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=eng_col, min_row=40, max_row=41))
        style_chart_mono(w_don, f"WEEK {w_idx+1} LIFT", PALETTE["dust"], show_legend=False)
        if w_don.series:
            dp0 = DataPoint(idx=0); dp0.graphicalProperties.solidFill = ring_col; dp0.graphicalProperties.line.solidFill = PALETTE["shoewax"]
            dp1 = DataPoint(idx=1); dp1.graphicalProperties.solidFill = PALETTE["thunder"]; dp1.graphicalProperties.line.solidFill = PALETTE["shoewax"]
            w_don.series[0].dPt = [dp0, dp1]
            hide_empty_donut_track_label(w_don.series[0])
            w_don.series[0].dLbls.txPr = rich_text_props(PALETTE["cloud"], size_pt=7.5, bold=True)
        anchor_chart(ws, w_don, c1, 39, c_end, 44)

    add_footer_guide(ws, 45, 2, 16)


# ------------------------------------------------------------------------------
# 2. DAILY HABIT TRACKER
# ------------------------------------------------------------------------------
def build_daily_tracker(ws):
    paint_canvas(ws, 40, 44)
    configure_page(ws, landscape=True, fit_height=1)

    ws.column_dimensions["A"].width = 2.5
    ws.column_dimensions["B"].width = 4.0
    ws.column_dimensions["C"].width = 25.0
    ws.column_dimensions["D"].width = 7.8
    ws.column_dimensions["E"].width = 6.1
    for c in range(6, 41):
        ws.column_dimensions[get_column_letter(c)].width = 3.25
    ws.column_dimensions["AO"].width = 7.75
    ws.column_dimensions["AP"].width = 7.8
    ws.column_dimensions["AQ"].width = 7.8
    ws.column_dimensions["AR"].width = 2.5

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  8),
        ("Task Tracker",         "[02] TASKS",     9, 15),
        ("Planner & Bills",      "[03] PLANNER",  16, 22),
        ("Sleep & Wellness Log", "[04] SLEEP LOG",23, 29),
        ("Monthly Dashboard",    "[05] MONTHLY",  30, 36),
        ("Annual Dashboard",     "[06] ANNUAL",   37, 43),
    ]
    add_nav_bar(ws, "Daily Habit Tracker", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    ws.row_dimensions[5].height = 20
    make_card_box(ws, 4, 2, 5, 43, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])

    ws.merge_cells("B4:L4")
    ws["B4"] = "HORIZON  //  35-DAY HABIT MATRIX"
    style_range(ws, "B4:L4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=11.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)

    ws.merge_cells("M4:N4"); ws["M4"] = "MONTH:"
    ws.merge_cells("O4:Q4"); ws["O4"] = "December"
    ws.merge_cells("R4:S4"); ws["R4"] = 2026
    ws.merge_cells("T4:V4"); ws["T4"] = "START DATE:"
    ws.merge_cells("W4:AA4"); ws["W4"] = "=DATE(R4,MATCH(O4,Telemetry_Engine!$AT$5:$AT$16,0),1)"
    ws.merge_cells("AB4:AD4"); ws["AB4"] = "FOCUS:"
    ws.merge_cells("AE4:AQ4"); ws["AE4"] = None

    style_range(ws, "M4:N4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "O4:Q4", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), font_name=HUD_FONT)
    style_range(ws, "R4:S4", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)
    style_range(ws, "T4:V4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "W4:AA4", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), num_fmt="mmm dd, yyyy", font_name=HUD_FONT)
    style_range(ws, "AB4:AD4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "AE4:AQ4", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=box_border(PALETTE["dull"]))

    dv_mon = DataValidation(type="list", formula1="=Telemetry_Engine!$AT$5:$AT$16", allow_blank=False)
    dv_mon.showInputMessage = True; dv_mon.promptTitle = "Select Month"; dv_mon.prompt = "Pick month to auto-update calendar & dashboards."
    dv_yr = DataValidation(type="list", formula1="=Telemetry_Engine!$BB$5:$BB$12", allow_blank=False)
    dv_yr.showInputMessage = True; dv_yr.promptTitle = "Select Year"; dv_yr.prompt = "Pick tracking year (2025–2032)."
    ws.add_data_validation(dv_mon); dv_mon.add("O4")
    ws.add_data_validation(dv_yr); dv_yr.add("R4")
    add_tip(ws, "AE4", "Monthly Focus / Quote", "Sets your monthly theme or quote on both sheets.")

    ws.merge_cells("B5:L5")
    ws["B5"] = "1. Pick Month & Year   •   2. Enter Habits & Goals   •   3. Log ✓ (or 1 / x) daily — Del clears"
    style_range(ws, "B5:L5", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8.5, italic=True, align=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("M5:Q5"); ws["M5"] = "MONTHLY PROGRESS:"
    ws.merge_cells("R5:U5"); ws["R5"] = "=Telemetry_Engine!B8"
    ws.merge_cells("V5:AA5"); ws["V5"] = "COMPLETED:"
    ws.merge_cells("AB5:AE5"); ws["AB5"] = "=Telemetry_Engine!B5"
    ws.merge_cells("AF5:AJ5"); ws["AF5"] = "ELAPSED DAYS:"
    ws.merge_cells("AK5:AQ5"); ws["AK5"] = '=Telemetry_Engine!B4&" / 35"'

    style_range(ws, "M5:Q5", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "R5:U5", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=9.5, bold=True, align=Alignment(horizontal="center", vertical="center"), num_fmt="0.0%", font_name=HUD_FONT)
    style_range(ws, "V5:AA5", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "AB5:AE5", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=9.5, bold=True, align=Alignment(horizontal="center", vertical="center"), num_fmt='0" done"', font_name=HUD_FONT)
    style_range(ws, "AF5:AJ5", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "AK5:AQ5", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)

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
    top_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=3, min_row=46, max_row=81), titles_from_data=True)
    top_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=2, min_row=47, max_row=81))
    top_bar.y_axis.scaling.min = 0; top_bar.y_axis.scaling.max = 1; top_bar.y_axis.number_format = "0%"
    style_chart_mono(top_bar, None, PALETTE["cloud"], show_legend=False, hide_x=True, hide_y=False)
    if top_bar.series:
        wk_bar_cols = (
            [PALETTE["crimson"]]*7 + [PALETTE["exub"]]*7 +
            [PALETTE["orange"]]*7 + [PALETTE["exub"]]*7 + [PALETTE["yellow"]]*7
        )
        pts = []
        for idx, c_hex in enumerate(wk_bar_cols):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = c_hex; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        top_bar.series[0].dPt = pts
    anchor_chart(ws, top_bar, 6, 6, 40, 12)

    # Top-Right Summary Card directly above % DONE | CURRENT STREAK | BEST STREAK
    make_card_box(ws, 6, 41, 12, 43, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells("AO6:AQ7"); ws["AO6"] = "ACTIVE HABITS"
    ws.merge_cells("AO8:AQ9"); ws["AO8"] = '=Telemetry_Engine!B2&" / 15"'
    ws.merge_cells("AO10:AQ10"); ws["AO10"] = "PEAK STREAK"
    ws.merge_cells("AO11:AQ12"); ws["AO11"] = '=MAX(AQ16:AQ30)&" days"'
    style_range(ws, "AO6:AQ7", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
    style_range(ws, "AO8:AQ9", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "AO10:AQ10", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "AO11:AQ12", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=9.5, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)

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
        ("[ WEEK 1 ]", 6,  12, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["crimson"], PALETTE["cloud"]),
        ("[ WEEK 2 ]", 13, 19, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["exub"],    PALETTE["cloud"]),
        ("[ WEEK 3 ]", 20, 26, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["orange"],  PALETTE["chaos"]),
        ("[ WEEK 4 ]", 27, 33, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["yellow"],  PALETTE["chaos"]),
        ("[ WEEK 5 ]", 34, 40, PALETTE["elev_sub"], PALETTE["cloud"], PALETTE["exub"],    PALETTE["cloud"]),
    ]
    for w_lbl, c1, c2, h_bg, h_fg, wk_col, _ in week_defs:
        ws.merge_cells(start_row=13, start_column=c1, end_row=13, end_column=c2)
        ws.cell(row=13, column=c1, value=w_lbl)
        rng = f"{get_column_letter(c1)}13:{get_column_letter(c2)}13"
        wk_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(wk_col, "medium"), bottom=side(PALETTE["thunder"]))
        style_range(ws, rng, bg=h_bg, fg=h_fg, sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=wk_bdr, font_name=HUD_FONT)

    for col_idx, ttl in [(41, "% DONE\n(AUTO)"), (42, "CUR STRK\n(AUTO)"), (43, "BEST STRK\n(AUTO)")]:
        c_l = get_column_letter(col_idx)
        ws.merge_cells(f"{c_l}13:{c_l}15"); ws[f"{c_l}13"] = ttl
        style_range(ws, f"{c_l}13:{c_l}15", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7, bold=True,
                    align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for d in range(1, 36):
        col_idx = 5 + d
        col = get_column_letter(col_idx)
        prev_col = get_column_letter(col_idx - 1)
        c14 = ws.cell(row=14, column=col_idx, value="=$W$4" if d == 1 else f"={prev_col}14+1")
        c14.number_format = "d"; c14.fill = fill(PALETTE["shoewax"]); c14.font = font(8, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c14.alignment = Alignment(horizontal="center", vertical="center"); c14.border = box_border(PALETTE["thunder"])

        c15 = ws.cell(row=15, column=col_idx, value=f'=LEFT(TEXT({col}14,"ddd"),1)')
        c15.fill = fill(PALETTE["chaos"]); c15.font = font(7.5, PALETTE["spanish"], bold=True, family=HUD_FONT)
        c15.alignment = Alignment(horizontal="center", vertical="center"); c15.border = box_border(PALETTE["thunder"])

    ws.conditional_formatting.add("F14:AN14", FormulaRule(formula=["F14=Telemetry_Engine!$B$10"], fill=fill(PALETTE["orange"]), font=font(8, PALETTE["chaos"], bold=True)))
    ws.conditional_formatting.add("F15:AN15", CellIsRule(operator="equal", formula=['"S"'], fill=fill(PALETTE["shoewax"]), font=font(8, PALETTE["dust"], bold=True)))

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
        c_gl.fill = fill(inp_bg); c_gl.font = font(8.5, PALETTE["dust"], bold=True, family=HUD_FONT)
        c_gl.alignment = Alignment(horizontal="center", vertical="center"); c_gl.border = row_border(right_c=PALETTE["thunder"], bot_c=bot_c)

        for d in range(1, 36):
            cell = ws.cell(row=r, column=5 + d, value=None)
            cell.fill = fill(chk_bg_idle); cell.font = font(8.5, PALETTE["cloud"], bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center"); cell.border = box_border(PALETTE["hairline"])

        c_pct = ws.cell(row=r, column=41, value=f'=IF(C{r}="","—",IF(Telemetry_Engine!$B$4=0,0,{count_checked(f"F{r}:AN{r}")}/Telemetry_Engine!$B$4))')
        c_pct.number_format = "0%"; c_pct.fill = fill(row_bg); c_pct.font = font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c_pct.alignment = Alignment(horizontal="center", vertical="center"); c_pct.border = row_border(left_c=PALETTE["thunder"], bot_c=bot_c)

        c_cur = ws.cell(row=r, column=42, value=f'=IF(C{r}="","—",IF(Telemetry_Engine!$B$4=0,0,INDEX(Telemetry_Engine!F{r}:AN{r},1,Telemetry_Engine!$B$4)))')
        c_cur.number_format = "0"; c_cur.fill = fill(row_bg); c_cur.font = font(8.5, PALETTE["dust"], bold=True, family=HUD_FONT)
        c_cur.alignment = Alignment(horizontal="center", vertical="center"); c_cur.border = row_border(left_c=PALETTE["hairline"], bot_c=bot_c)

        c_bst = ws.cell(row=r, column=43, value=f'=IF(C{r}="","—",MAX(Telemetry_Engine!F{r}:AN{r}))')
        c_bst.number_format = "0"; c_bst.fill = fill(row_bg); c_bst.font = font(8.5, PALETTE["spanish"], bold=True, family=HUD_FONT)
        c_bst.alignment = Alignment(horizontal="center", vertical="center"); c_bst.border = row_border(left_c=PALETTE["hairline"], right_c=PALETTE["thunder"], bot_c=bot_c)

    dv_hpri = DataValidation(type="list", formula1="=Telemetry_Engine!$BC$5:$BC$7", allow_blank=True)
    dv_hpri.showInputMessage = True; dv_hpri.promptTitle = "Habit Priority"; dv_hpri.prompt = "Optional: High, Medium, or Low."
    ws.add_data_validation(dv_hpri); dv_hpri.add("D16:D30")
    add_tip(ws, "C16:C30", "Daily Habit Name", "Type a daily habit (e.g. Read 20 mins), then set Goal & log ✓ daily.")
    ws.conditional_formatting.add("D16:D30", CellIsRule(operator="equal", formula=['"High"'],   stopIfTrue=True, fill=fill(PALETTE["crimson"]), font=font(8, PALETTE["cloud"], bold=True)))
    ws.conditional_formatting.add("D16:D30", CellIsRule(operator="equal", formula=['"Medium"'], stopIfTrue=True, fill=fill(PALETTE["orange"]),  font=font(8, PALETTE["chaos"], bold=True)))
    ws.conditional_formatting.add("D16:D30", CellIsRule(operator="equal", formula=['"Low"'],    stopIfTrue=True, fill=fill(PALETTE["copper"]),  font=font(8, PALETTE["cloud"], bold=True)))

    dv_goal = DataValidation(type="list", formula1="=Telemetry_Engine!$BG$5:$BG$14", allow_blank=True, errorStyle="information")
    dv_goal.showErrorMessage = False; dv_goal.showInputMessage = True
    dv_goal.promptTitle = "Monthly Target Days"; dv_goal.prompt = "Pick a preset (5–35) or type any day count."
    ws.add_data_validation(dv_goal); dv_goal.add("E16:E30")

    for _, c1, c2, _, _, chk_bg, chk_fg in week_defs:
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        attach_check_ux(ws, f"{l1}16:{l2}30", f"{l1}16", chk_bg, checked_fg=chk_fg, font_sz=8.5)

    # Full-column Today highlight & Out-of-month rollover dimming (after checkmarks so ✓ fills stay bright)
    today_col_bdr = Border(left=side(PALETTE["orange"], "thin"), right=side(PALETTE["orange"], "thin"), top=side(PALETTE["hairline"]), bottom=side(PALETTE["hairline"]))
    ws.conditional_formatting.add("F16:AN30", FormulaRule(formula=["F$14=Telemetry_Engine!$B$10"], fill=fill("262626"), border=today_col_bdr))
    ws.conditional_formatting.add("F16:AN38", FormulaRule(formula=["MONTH(F$14)<>MONTH($W$4)"], fill=fill(PALETTE["dim_bg"]), font=font(8, PALETTE["thunder"])))
    ws.conditional_formatting.add("F14:AN15", FormulaRule(formula=["MONTH(F$14)<>MONTH($W$4)"], fill=fill(PALETTE["dim_bg"]), font=font(8, PALETTE["thunder"])))

    ws.conditional_formatting.add("AO16:AQ30", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8.5, PALETTE["thunder"], family=HUD_FONT)))
    ws.conditional_formatting.add(
        "AO16:AO30",
        FormulaRule(formula=[f'AND($E16>0,{count_checked("F16:AN16")}>=$E16)'], stopIfTrue=True, fill=fill(PALETTE["yellow"]), font=font(8.5, PALETTE["chaos"], bold=True, family=HUD_FONT)),
    )
    add_percent_tier_cf(ws, "AO16:AO30", font_sz=8.5)
    add_tip(ws, "AO16:AQ30", "Auto-Calculated Stats", "Updates automatically from your daily ✓ checkmarks. Do not type here.")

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

    for d in range(1, 36):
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
        ws[f"{l1}34"] = f'=Telemetry_Engine!C{eng_r}&" / "&Telemetry_Engine!D{eng_r}&"  •  "&TEXT(IFERROR(Telemetry_Engine!E{eng_r},0),"0%")'
        style_range(ws, f"{l1}34:{l2}34", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True,
                    align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]))
        ws.conditional_formatting.add(f"{l1}34:{l2}34", FormulaRule(formula=[f"Telemetry_Engine!$E${eng_r}>=0.75"], fill=fill(PALETTE["yellow"]), font=font(8, PALETTE["chaos"], bold=True)))
        ws.conditional_formatting.add(f"{l1}34:{l2}34", FormulaRule(formula=[f"AND(Telemetry_Engine!$E${eng_r}>0,Telemetry_Engine!$E${eng_r}<0.75)"], fill=fill(PALETTE["exub"]), font=font(8, PALETTE["cloud"], bold=True)))

    ws.merge_cells("AO31:AQ34"); ws["AO31"] = "=Telemetry_Engine!B8"
    overall_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "thick"), bottom=side(PALETTE["thunder"]))
    style_range(ws, "AO31:AQ34", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=12.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=overall_bdr, num_fmt="0.0%", font_name=HUD_FONT)

    ws.row_dimensions[35].height = 7.5
    strip_defs = [
        (36, "MOOD (1–5) ▼",    "0", PALETTE["shoewax"], PALETTE["cloud"],   "=IFERROR(AVERAGE(F36:AN36),0)"),
        (37, "ENERGY (1–5) ▼",  "0", PALETTE["shoewax"], PALETTE["dust"],    "=IFERROR(AVERAGE(F37:AN37),0)"),
        (38, "WATER (GLS) ▼",   "0", PALETTE["shoewax"], PALETTE["spanish"], "=IFERROR(AVERAGE(F38:AN38),0)"),
    ]
    for r, lbl, nfmt, bg_c, fg_c, avg_f in strip_defs:
        ws.row_dimensions[r].height = 19.5
        ws.merge_cells(f"B{r}:E{r}"); ws[f"B{r}"] = lbl
        style_range(ws, f"B{r}:E{r}", bg=bg_c, fg=fg_c, sz=8, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
        for d in range(1, 36):
            c = ws.cell(row=r, column=5 + d, value=None)
            c.fill = fill(PALETTE["input_bg"]); c.font = font(8, PALETTE["cloud"], bold=True)
            c.alignment = Alignment(horizontal="center", vertical="center"); c.number_format = nfmt; c.border = box_border(PALETTE["thunder"])
        ws.merge_cells(f"AO{r}:AQ{r}"); ws[f"AO{r}"] = avg_f
        style_range(ws, f"AO{r}:AQ{r}", bg=PALETTE["shoewax"], fg=fg_c, sz=9, bold=True,
                    align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), num_fmt="0.0", font_name=HUD_FONT)

    dv_15 = DataValidation(type="list", formula1="=Telemetry_Engine!$BE$5:$BE$9", allow_blank=True)
    dv_15.showInputMessage = True; dv_15.promptTitle = "Score (1–5)"; dv_15.prompt = "Pick 1 (Low) to 5 (Peak) — syncs to Sleep Log."
    ws.add_data_validation(dv_15); dv_15.add("F36:AN37")
    dv_wat = DataValidation(type="list", formula1="=Telemetry_Engine!$BF$5:$BF$16", allow_blank=True, errorStyle="information")
    dv_wat.showErrorMessage = False; dv_wat.showInputMessage = True
    dv_wat.promptTitle = "Water Intake"; dv_wat.prompt = "Pick preset glass count or type any integer."
    ws.add_data_validation(dv_wat); dv_wat.add("F38:AN38")

    add_footer_guide(ws, 39, 2, 43)


# ------------------------------------------------------------------------------
# 3. SLEEP & WELLNESS LOG
# ------------------------------------------------------------------------------
def build_sleep_log(ws):
    paint_canvas(ws, 57, 34)
    configure_page(ws, landscape=True, fit_height=1)

    ws.column_dimensions["A"].width = 2.5
    ws.column_dimensions["B"].width = 8.5
    ws.column_dimensions["C"].width = 11.5
    ws.column_dimensions["D"].width = 11.5
    ws.column_dimensions["E"].width = 11.5
    for c in range(6, 30):
        ws.column_dimensions[get_column_letter(c)].width = 3.60
    ws.column_dimensions["AD"].width = 13.1
    ws.column_dimensions["AE"].width = 12.5
    ws.column_dimensions["AF"].width = 12.5
    ws.column_dimensions["AG"].width = 12.5
    ws.column_dimensions["AH"].width = 2.5

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  6),
        ("Task Tracker",         "[02] TASKS",     7, 11),
        ("Planner & Bills",      "[03] PLANNER",  12, 16),
        ("Sleep & Wellness Log", "[04] SLEEP LOG",17, 22),
        ("Monthly Dashboard",    "[05] MONTHLY",  23, 28),
        ("Annual Dashboard",     "[06] ANNUAL",   29, 33),
    ]
    add_nav_bar(ws, "Sleep & Wellness Log", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    ws.row_dimensions[5].height = 18
    ws.row_dimensions[6].height = 24
    ws.row_dimensions[7].height = 8

    make_card_box(ws, 4, 2, 4, 33, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:W4")
    ws["B4"] = "HORIZON  //  SLEEP & WELLNESS MATRIX  •  PICK BEDTIME & WAKE TIME"
    style_range(ws, "B4:W4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.merge_cells("X4:AG4")
    ws["X4"] = '="Month: "&\'Daily Habit Tracker\'!O4&" "&\'Daily Habit Tracker\'!R4'
    style_range(ws, "X4:AG4", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    kpis = [
        (2,  6,  "AVG SLEEP TIME",   "=IFERROR(AVERAGE(AD11:AD41),0)",                            '0.0" hrs"', PALETTE["exub"],    False),
        (7,  11, "SLEEP GOAL (EDIT)",8.0,                                                        '0.0" hrs"', PALETTE["dust"],    True),
        (12, 17, "GOAL HIT RATE",    '=IFERROR(COUNTIFS(AD11:AD41,">="&$G$6)/COUNT(AD11:AD41),0)', "0%",       PALETTE["orange"],  False),
        (18, 22, "AVG WATER INTAKE", "=IFERROR(AVERAGE(AE11:AE41),0)",                            '0.0" gls"', PALETTE["dust"],    False),
        (23, 27, "AVG MOOD SCORE",   "=IFERROR(AVERAGE(AF11:AF41),0)",                            '0.0" / 5"', PALETTE["spanish"], False),
        (28, 33, "AVG ENERGY SCORE", "=IFERROR(AVERAGE(AG11:AG41),0)",                            '0.0" / 5"', PALETTE["cloud"],   False),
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

    for col_idx, lbl in [(30,"TOTAL\nSLEEP"),(31,"WATER\n(FROM 01)"),(32,"MOOD\n(FROM 01)"),(33,"ENERGY\n(FROM 01)")]:
        c_l = get_column_letter(col_idx)
        ws.merge_cells(f"{c_l}8:{c_l}10"); ws[f"{c_l}8"] = lbl
        style_range(ws, f"{c_l}8:{c_l}10", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7, bold=True,
                    align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for d in range(1, 32):
        r = 10 + d
        ws.row_dimensions[r].height = 17.5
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
            # 6-hour visual rhythm guides (12a, 6a, 12p, 6p) + whisper hourly inner lines
            c_h.border = Border(
                left=side(PALETTE["hairline"] if h % 6 == 0 else PALETTE["grid_line"]),
                right=side(PALETTE["grid_line"]),
                top=side(PALETTE["grid_line"]),
                bottom=side(bot_c if d == 31 else PALETTE["grid_line"]),
            )

        c_tot = ws.cell(row=r, column=30, value=f'=IF(OR(D{r}="",E{r}=""),"—",ROUND(MOD(E{r}-D{r},1)*24,1))')
        c_tot.number_format = '0.0" h"'; c_tot.fill = fill(PALETTE["shoewax"]); c_tot.font = font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c_tot.alignment = Alignment(horizontal="center", vertical="center"); c_tot.border = row_border(left_c=PALETTE["thunder"], bot_c=bot_c)

        ht_col = get_column_letter(5 + d)
        c_wat = ws.cell(row=r, column=31, value=f'=IF(\'Daily Habit Tracker\'!{ht_col}38="","—",\'Daily Habit Tracker\'!{ht_col}38)')
        c_wat.fill = fill(PALETTE["shoewax"]); c_wat.font = font(8.5, PALETTE["dust"], bold=True, family=HUD_FONT)
        c_wat.alignment = Alignment(horizontal="center", vertical="center"); c_wat.border = row_border(left_c=PALETTE["hairline"], bot_c=bot_c)

        c_mood = ws.cell(row=r, column=32, value=f'=IF(\'Daily Habit Tracker\'!{ht_col}36="","—",\'Daily Habit Tracker\'!{ht_col}36)')
        c_mood.fill = fill(PALETTE["shoewax"]); c_mood.font = font(8.5, PALETTE["spanish"], bold=True, family=HUD_FONT)
        c_mood.alignment = Alignment(horizontal="center", vertical="center"); c_mood.border = row_border(left_c=PALETTE["hairline"], bot_c=bot_c)

        c_eng = ws.cell(row=r, column=33, value=f'=IF(\'Daily Habit Tracker\'!{ht_col}37="","—",\'Daily Habit Tracker\'!{ht_col}37)')
        c_eng.fill = fill(PALETTE["shoewax"]); c_eng.font = font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c_eng.alignment = Alignment(horizontal="center", vertical="center"); c_eng.border = row_border(left_c=PALETTE["hairline"], right_c=PALETTE["thunder"], bot_c=bot_c)

    dv_bed = DataValidation(type="list", formula1="=Telemetry_Engine!$AZ$5:$AZ$19", allow_blank=True, errorStyle="information")
    dv_bed.showErrorMessage = False; dv_bed.showInputMessage = True
    dv_bed.promptTitle = "Bedtime"; dv_bed.prompt = "Pick a preset or type any time (e.g. 10:45 PM)."
    dv_wake = DataValidation(type="list", formula1="=Telemetry_Engine!$BA$5:$BA$21", allow_blank=True, errorStyle="information")
    dv_wake.showErrorMessage = False; dv_wake.showInputMessage = True
    dv_wake.promptTitle = "Wake Time"; dv_wake.prompt = "Pick a preset or type any time (e.g. 6:45 AM)."
    dv_sgoal = DataValidation(type="decimal", operator="between", formula1=4, formula2=12, allow_blank=False)
    dv_sgoal.showInputMessage = True; dv_sgoal.promptTitle = "Sleep Goal"; dv_sgoal.prompt = "Target nightly sleep hours (4.0–12.0)."
    ws.add_data_validation(dv_bed); ws.add_data_validation(dv_wake); ws.add_data_validation(dv_sgoal)
    dv_bed.add("D11:D41"); dv_wake.add("E11:E41"); dv_sgoal.add("G6")
    add_tip(ws, "AD11:AD41", "Auto Sleep Hours", "Calculates automatically once you pick Bedtime & Wake Time.")
    add_tip(ws, "AE11:AG41", "Synced From Daily Habits", "Water, Mood & Energy sync automatically from [01] HABITS rows 36–38.")
    ws.conditional_formatting.add("AD11:AG41", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8.5, PALETTE["thunder"])))

    sleep_cf_formula = (
        'AND($D11<>"",$E11<>"",'
        'IF(HOUR($D11)<HOUR($E11),'
        'AND((COLUMN()-6)>=HOUR($D11),(COLUMN()-6)<HOUR($E11)),'
        'OR((COLUMN()-6)>=HOUR($D11),(COLUMN()-6)<HOUR($E11))))'
    )
    ws.conditional_formatting.add("F11:AC41", FormulaRule(formula=[sleep_cf_formula], stopIfTrue=True, fill=fill(PALETTE["orange"])))
    ws.conditional_formatting.add("C11:C41", FormulaRule(formula=["C11=Telemetry_Engine!$B$10"], stopIfTrue=True, fill=fill(PALETTE["orange"]), font=font(8.5, PALETTE["chaos"], bold=True)))
    ws.conditional_formatting.add("B11:AG41", FormulaRule(formula=["$C11=Telemetry_Engine!$B$10"], fill=fill("262626")))
    ws.conditional_formatting.add("AD11:AD41", CellIsRule(operator="greaterThanOrEqual", formula=["$G$6"], fill=fill(PALETTE["yellow"]), font=font(8.5, PALETTE["chaos"], bold=True)))
    ws.conditional_formatting.add("B39:AG41", FormulaRule(formula=["MONTH($C39)<>MONTH($C$11)"], stopIfTrue=True, fill=fill(PALETTE["dim_bg"]), font=font(8, PALETTE["thunder"])))

    ws.row_dimensions[42].height = 6
    ws.row_dimensions[43].height = 20
    ws.row_dimensions[44].height = 6
    ws.merge_cells("B43:E43"); ws["B43"] = "[ SLEEP INSIGHTS ]"
    ws.merge_cells("F43:AG43")
    ws["F43"] = (
        '="AVG VS GOAL: "&IF(COUNT(AD11:AD41)=0,"0.0h",TEXT(B6-G6,"+0.0;-0.0;0.0")&"h")'
        '&"   •   BEST NIGHT: "&TEXT(IFERROR(MAX(AD11:AD41),0),"0.0")&" hrs"'
        '&"   •   AVG MOOD ON ≥GOAL SLEEP: "&TEXT(IFERROR(AVERAGEIFS(AF11:AF41,AD11:AD41,">="&G6),0),"0.0")&" / 5"'
    )
    style_range(ws, "B43:E43", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=Border(left=side(PALETTE["exub"], "medium"), right=side(PALETTE["thunder"]), top=side(PALETTE["thunder"]), bottom=side(PALETTE["thunder"])), font_name=HUD_FONT)
    style_range(ws, "F43:AG43", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for r in range(45, 56):
        ws.row_dimensions[r].height = 17

    sleep_wave = AreaChart()
    sleep_wave.add_data(Reference(ws, min_col=30, min_row=10, max_row=41), titles_from_data=True)
    sleep_wave.set_categories(Reference(ws, min_col=3, min_row=11, max_row=41))
    sleep_wave.y_axis.scaling.min = 0; sleep_wave.y_axis.scaling.max = 12
    style_chart_mono(sleep_wave, "SLEEP CONSISTENCY WAVE  //  HOURS PER NIGHT", PALETTE["cloud"], show_legend=False)
    if sleep_wave.series:
        s = sleep_wave.series[0]
        s.graphicalProperties.solidFill = PALETTE["choc"]
        s.graphicalProperties.line.solidFill = PALETTE["orange"]
        s.graphicalProperties.line.width = 26000
        if hasattr(s, "smooth"):
            s.smooth = True
    anchor_chart(ws, sleep_wave, 2, 45, 33, 55)

    add_footer_guide(ws, 56, 2, 33)


# ------------------------------------------------------------------------------
# 4. TASK TRACKER (PRO EXECUTIVE WORKSPACE)
# ------------------------------------------------------------------------------
def build_task_tracker(ws):
    paint_canvas(ws, 50, 16)
    configure_page(ws, landscape=True, fit_height=1)

    col_widths = {
        1: 2.5,  2: 5.8,  3: 7.5,  4: 26.0, 5: 29.0, 6: 10.5, 7: 12.5, 8: 14.5,
        9: 10.5, 10: 11.0, 11: 11.0, 12: 8.5, 13: 8.5, 14: 13.7, 15: 11.0, 16: 2.5,
    }
    for c, w in col_widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  4),
        ("Task Tracker",         "[02] TASKS",     5,  6),
        ("Planner & Bills",      "[03] PLANNER",   7,  8),
        ("Sleep & Wellness Log", "[04] SLEEP LOG", 9, 11),
        ("Monthly Dashboard",    "[05] MONTHLY",  12, 13),
        ("Annual Dashboard",     "[06] ANNUAL",   14, 15),
    ]
    add_nav_bar(ws, "Task Tracker", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 15, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:I4")
    ws["B4"] = "HORIZON  //  TASK COMMAND MATRIX  •  CHECK [✓] OR PICK STATUS"
    style_range(ws, "B4:I4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.merge_cells("J4:K4"); ws["J4"] = "TOP URGENT:"
    ws.merge_cells("L4:O4"); ws["L4"] = '=IFERROR(INDEX(D13:D47,MATCH(1,Telemetry_Engine!AS13:AS47,0)),"All Urgent Clear")'
    style_range(ws, "J4:K4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "L4:O4", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]))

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
    ws["D11"] = "=Telemetry_Engine!$B$10"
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
        FormulaRule(formula=[f"{overdue_fml}>0"],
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

    # Top Far-Right: Workload by Category Bar (L6:O11)
    cat_bar = BarChart()
    cat_bar.type = "bar"; cat_bar.gapWidth = 44
    cat_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=31, max_row=37), titles_from_data=True)
    cat_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=32, max_row=37))
    cat_bar.x_axis.scaling.orientation = "maxMin"
    cat_bar.y_axis.scaling.min = 0; cat_bar.y_axis.majorUnit = 1; cat_bar.y_axis.number_format = "#,##0"
    style_chart_mono(cat_bar, "TASKS BY CATEGORY", PALETTE["cloud"], show_legend=False)
    if cat_bar.series:
        pts = []
        for idx, cc in enumerate([PALETTE["exub"], PALETTE["orange"], PALETTE["crimson"], PALETTE["yellow"], PALETTE["exub"], PALETTE["copper"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = cc; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        cat_bar.series[0].dPt = pts
    anchor_chart(ws, cat_bar, 12, 6, 15, 11)

    # Task Matrix Table Header (Row 12) with Native AutoFilter
    ws.row_dimensions[12].height = 22
    t_hdrs = [
        (2, "DONE"), (3, "ID"), (4, "TASK NAME"), (5, "DESCRIPTION / NOTES"),
        (6, "PRIORITY"), (7, "STATUS"), (8, "CATEGORY"), (9, "OWNER"),
        (10, "START"), (11, "DUE DATE"), (12, "LEFT"), (13, "PROG %"),
        (14, "PROGRESS BAR"), (15, "DONE DATE"),
    ]
    todo_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))
    for c_idx, ttl in t_hdrs:
        c = ws.cell(row=12, column=c_idx, value=ttl)
        c.fill = fill(PALETTE["elev_sub"]); c.font = font(7.5, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c.alignment = Alignment(horizontal="center", vertical="center"); c.border = todo_hdr_bdr
    ws.auto_filter.ref = "B12:O47"

    # 35 Task Rows (Rows 13..47)
    for i in range(35):
        r = 13 + i
        ws.row_dimensions[r].height = 18.5
        row_bg = PALETTE["shoewax"] if i % 2 == 0 else PALETTE["zebra_bg"]
        inp_bg = PALETTE["input_bg"] if i % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if i == 34 else PALETTE["hairline"]

        ws.cell(row=r, column=2, value=None)
        ws.cell(row=r, column=3, value=f"TSK-{i+1:02d}")
        ws.cell(
            row=r, column=12,
            value=f'=IF(K{r}="","—",IF(OR({is_checked(f"B{r}")},G{r}="Complete"),"DONE",K{r}-$D$11))',
        )
        ws.cell(
            row=r, column=14,
            value=f'=IF(D{r}="","—",REPT("■",ROUND(MIN(1,MAX(0,IF(OR({is_checked(f"B{r}")},G{r}="Complete"),1,N(M{r}))))*8,0))&REPT("□",8-ROUND(MIN(1,MAX(0,IF(OR({is_checked(f"B{r}")},G{r}="Complete"),1,N(M{r}))))*8,0)))',
        )

        for col_idx in range(2, 16):
            cell = ws.cell(row=r, column=col_idx)
            if col_idx == 2:
                c_bg = PALETTE["chaos"]
            elif col_idx in (3, 12, 14):
                c_bg = row_bg
            else:
                c_bg = inp_bg
            cell.fill = fill(c_bg)

            is_hud = col_idx in (2, 3, 10, 11, 12, 13, 14, 15)
            is_bold = col_idx in (2, 3, 6, 7, 12, 13, 14)
            fg_col = PALETTE["spanish"] if col_idx == 3 else (PALETTE["orange"] if col_idx == 14 else PALETTE["cloud"])
            sz_pt = 9 if col_idx in (4, 5) else 8.5
            cell.font = font(sz_pt, fg_col, bold=is_bold, family=HUD_FONT if is_hud else FONT_FAMILY)

            ah = "left" if col_idx in (4, 5) else "center"
            cell.alignment = Alignment(horizontal=ah, vertical="center", indent=1 if ah == "left" else 0, wrap_text=(col_idx in (4, 5)))
            cell.border = row_border(
                left_c=PALETTE["thunder"] if col_idx == 2 else (PALETTE["hairline"] if col_idx in (3, 12, 14) else None),
                right_c=PALETTE["thunder"] if col_idx == 15 else None,
                bot_c=bot_c,
            )

        ws.cell(row=r, column=10).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=11).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=12).number_format = '0"d";-0"d";"TODAY"'
        ws.cell(row=r, column=13).number_format = "0%"
        ws.cell(row=r, column=15).number_format = "yyyy-mm-dd"

    attach_check_ux(ws, "B13:B47", "B13", PALETTE["exub"], checked_fg=PALETTE["cloud"], font_sz=8.5)
    ws.conditional_formatting.add(
        "B13:B47",
        FormulaRule(formula=['$G13="Complete"'], stopIfTrue=False, fill=fill(PALETTE["exub"]), font=font(8.5, PALETTE["cloud"], bold=True)),
    )
    add_tip(ws, "D13:D47", "Task Name", "Type your task here — charts, calendar, focus queue & progress bar activate automatically.")
    add_tip(ws, "J13:K47", "Start / Due Date", "Type date (e.g. 2026-12-10) or press Ctrl+; for Today. Due tasks sync to [03] PLANNER calendar.")
    add_tip(ws, "L13:L47", "Auto Days Left", "Updates automatically vs Today (<0d Overdue red, 0–2d Urgent yellow, DONE finished).")
    add_tip(ws, "N13:N47", "Auto LED Progress Bar", "Updates automatically from PROG % or DONE [✓]. Do not type here.")
    add_tip(ws, "O13:O47", "Completion Date", "Optional: press Ctrl+; to stamp the date you finished this task.")

    dv_p = DataValidation(type="list", formula1="=Telemetry_Engine!$AU$5:$AU$8", allow_blank=True)
    dv_s = DataValidation(type="list", formula1="=Telemetry_Engine!$AV$5:$AV$9", allow_blank=True)
    dv_c = DataValidation(type="list", formula1="=Telemetry_Engine!$AW$5:$AW$10", allow_blank=True)
    dv_ow = DataValidation(type="list", formula1="=Telemetry_Engine!$BJ$5:$BJ$8", allow_blank=True, errorStyle="information")
    dv_ow.showErrorMessage = False; dv_ow.showInputMessage = True
    dv_ow.promptTitle = "Owner / Tag"; dv_ow.prompt = "Pick a preset (Me/Team/Work/Home) or type any name."
    dv_pg = DataValidation(type="list", formula1="=Telemetry_Engine!$BI$5:$BI$9", allow_blank=True, errorStyle="information")
    dv_pg.showErrorMessage = False; dv_pg.showInputMessage = True
    dv_pg.promptTitle = "Task Progress %"; dv_pg.prompt = "Pick 0%–100% or type any %. Checking DONE [✓] snaps bar to 100%."
    ws.add_data_validation(dv_p); ws.add_data_validation(dv_s); ws.add_data_validation(dv_c); ws.add_data_validation(dv_ow); ws.add_data_validation(dv_pg)
    dv_p.add("F13:F47"); dv_s.add("G13:G47"); dv_c.add("H13:H47"); dv_ow.add("I13:I47"); dv_pg.add("M13:M47")

    # Priority & Status Pills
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

    # Muted auto placeholders, Completion Strikethrough, Left Countdown & Progress Bar highlights
    ws.conditional_formatting.add("L13:L47", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
    ws.conditional_formatting.add("N13:N47", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
    ws.conditional_formatting.add("L13:L47", CellIsRule(operator="equal", formula=['"DONE"'], stopIfTrue=True, fill=fill(PALETTE["shoewax"]), font=font(8, PALETTE["yellow"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("L13:L47", CellIsRule(operator="lessThan", formula=["0"], stopIfTrue=True, fill=fill(PALETTE["crimson"]), font=font(8, PALETTE["cloud"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("L13:L47", CellIsRule(operator="between", formula=["0", "2"], stopIfTrue=True, fill=fill(PALETTE["yellow"]), font=font(8, PALETTE["chaos"], bold=True, family=HUD_FONT)))

    done_row_formula = f'AND($D13<>"",OR({is_checked("B13")},$G13="Complete"))'
    for rng in ["C13:E47", "H13:K47", "M13:M47", "O13:O47"]:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[done_row_formula], stopIfTrue=True, font=font(8.5, PALETTE["dull"], strike=True)))
    ws.conditional_formatting.add("N13:N47", FormulaRule(formula=[f'AND($D13<>"",OR({is_checked("B13")},$G13="Complete",$M13>=1))'], stopIfTrue=True, font=font(8.5, PALETTE["yellow"], bold=True, family=HUD_FONT)))

    # Task Table Footer (Row 48)
    ws.row_dimensions[48].height = 21
    ws.merge_cells("B48:K48")
    ws["B48"] = f'="OPEN: "&(COUNTA(D13:D47)-Telemetry_Engine!AR12)&"   •   IN PROGRESS: "&Telemetry_Engine!AR13&"   •   COMPLETED: "&Telemetry_Engine!AR12&"   •   OVERDUE: "&{overdue_fml}'
    ws["L48"] = "AVG:"
    ws["M48"] = "=IFERROR(AVERAGE(M13:M47),0)"
    ws.merge_cells("N48:O48"); ws["N48"] = '=REPT("■",ROUND(M48*8,0))&REPT("□",8-ROUND(M48*8,0))'
    style_range(ws, "B48:K48", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "L48:L48", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=row_border(top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "M48:M48", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), num_fmt="0%", font_name=HUD_FONT)
    style_range(ws, "N48:O48", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)

    add_footer_guide(ws, 49, 2, 15, "[GUIDE]  CLICK ROW 12 ARROWS TO FILTER/SORT   •   CHECK [✓] OR PICK COMPLETE TO FINISH   •   LEFT & BAR UPDATE LIVE   •   TODAY = Ctrl+;")


# ------------------------------------------------------------------------------
# 5. PLANNER & BILLS (AUTO CALENDAR + TIME-BLOCK SCHEDULE + EVENTS + BILLS)
# ------------------------------------------------------------------------------
def build_planner_bills(ws):
    paint_canvas(ws, 49, 18)
    configure_page(ws, landscape=True, fit_height=1)

    col_widths = {
        1: 2.5,  2: 8.0,
        3: 13.2, 4: 13.2, 5: 13.2, 6: 13.2, 7: 13.2, 8: 13.2, 9: 13.2,
        10: 2.0,
        11: 11.0, 12: 13.2, 13: 13.2, 14: 10.5, 15: 11.4, 16: 10.5, 17: 7.8,
        18: 2.5,
    }
    for c, w in col_widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    nav_spans = [
        ("Daily Habit Tracker",  "[01] HABITS",    2,  4),
        ("Task Tracker",         "[02] TASKS",     5,  6),
        ("Planner & Bills",      "[03] PLANNER",   7,  9),
        ("Sleep & Wellness Log", "[04] SLEEP LOG",10, 12),
        ("Monthly Dashboard",    "[05] MONTHLY",  13, 14),
        ("Annual Dashboard",     "[06] ANNUAL",   15, 17),
    ]
    add_nav_bar(ws, "Planner & Bills", custom_spans=nav_spans)

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 17, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:M4")
    ws["B4"] = "HORIZON  //  MONTHLY CALENDAR, TIME-BLOCK SCHEDULE & BILLS"
    style_range(ws, "B4:M4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.merge_cells("N4:Q4")
    ws["N4"] = '="ACTIVE: "&UPPER(\'Daily Habit Tracker\'!O4)&" "&\'Daily Habit Tracker\'!R4'
    style_range(ws, "N4:Q4", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    ws.row_dimensions[5].height = 8
    ws.row_dimensions[6].height = 21
    ws.row_dimensions[7].height = 18

    sec_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))

    # ZONE 1 LEFT (B6:I19): AUTO MONTHLY CALENDAR (SUN–SAT)
    ws.merge_cells("B6:I6"); ws["B6"] = '="[ MONTHLY CALENDAR ]  •  "&UPPER(\'Daily Habit Tracker\'!O4)&" "&\'Daily Habit Tracker\'!R4&"  (AUTO-SYNCED TO TASKS, EVENTS & BILLS)"'
    style_range(ws, "B6:I6", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)

    ws["B7"] = "WK"
    style_range(ws, "B7:B7", bg=PALETTE["chaos"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    for dow_idx, dow_lbl in enumerate(["SUN", "MON", "TUE", "WED", "THU", "FRI", "SAT"]):
        c_let = get_column_letter(3 + dow_idx)
        ws[f"{c_let}7"] = dow_lbl
        style_range(ws, f"{c_let}7:{c_let}7", bg=PALETTE["elev_sub"], fg=PALETTE["dust"] if dow_idx in (0, 6) else PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    cal_start_expr = "('Daily Habit Tracker'!$W$4-(WEEKDAY('Daily Habit Tracker'!$W$4,1)-1))"
    for wk in range(6):
        r_date = 8 + wk * 2
        r_body = r_date + 1
        ws.row_dimensions[r_date].height = 14.5
        ws.row_dimensions[r_body].height = 25.0

        ws.merge_cells(f"B{r_date}:B{r_body}")
        ws[f"B{r_date}"] = f"W{wk+1}"
        style_range(ws, f"B{r_date}:B{r_body}", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

        for dow in range(7):
            col_idx = 3 + dow
            c_let = get_column_letter(col_idx)
            offset = wk * 7 + dow
            d_ref = f"{c_let}{r_date}"

            ws[d_ref] = f"={cal_start_expr}+{offset}"
            # Auto-feed: count pending (uncompleted) tasks, events & bills on that exact date + pull clipped title
            t_cnt = f"COUNTIF(Telemetry_Engine!$BK$13:$BK$47,{d_ref})"
            e_cnt = f"COUNTIF(Telemetry_Engine!$BM$23:$BM$32,{d_ref})"
            b_cnt = f"COUNTIF(Telemetry_Engine!$BL$37:$BL$46,{d_ref})"
            first_lbl = (
                f"IFERROR(INDEX('Task Tracker'!$D$13:$D$47,MATCH({d_ref},Telemetry_Engine!$BK$13:$BK$47,0)),"
                f"IFERROR(INDEX('Planner & Bills'!$L$23:$L$32,MATCH({d_ref},Telemetry_Engine!$BM$23:$BM$32,0)),"
                f"IFERROR(INDEX('Planner & Bills'!$L$37:$L$46,MATCH({d_ref},Telemetry_Engine!$BL$37:$BL$46,0)),\"\")))"
            )
            ws[f"{c_let}{r_body}"] = (
                f"=IF(MONTH({d_ref})<>MONTH('Daily Habit Tracker'!$W$4),\"\","
                f"IF(({t_cnt}+{e_cnt}+{b_cnt})=0,\"\","
                f"\"[\" & TRIM(IF({t_cnt}>0,{t_cnt}&\"T \",\"\") & IF({e_cnt}>0,{e_cnt}&\"E \",\"\") & IF({b_cnt}>0,{b_cnt}&\"B\",\"\")) & \"] \" & LEFT({first_lbl},16)))"
            )

            cell_bg = PALETTE["shoewax"] if dow in (0, 6) else PALETTE["input_bg"]
            style_range(
                ws, f"{d_ref}:{d_ref}", bg=cell_bg, fg=PALETTE["cloud"], sz=8, bold=True,
                align=Alignment(horizontal="right", vertical="center"),
                border=Border(left=side(PALETTE["hairline"]), right=side(PALETTE["hairline"]), top=side(PALETTE["thunder"])),
                num_fmt="d", font_name=HUD_FONT,
            )
            style_range(
                ws, f"{c_let}{r_body}:{c_let}{r_body}", bg=PALETTE["chaos"], fg=PALETTE["orange"], sz=7, bold=False,
                align=Alignment(horizontal="left", vertical="center", wrap_text=True),
                border=Border(left=side(PALETTE["hairline"]), right=side(PALETTE["hairline"]), bottom=side(PALETTE["thunder"])),
            )

            # Out-of-month dim, Today glow, and Due-item subtle ember well
            ws.conditional_formatting.add(
                f"{d_ref}:{c_let}{r_body}",
                FormulaRule(formula=[f"MONTH({d_ref})<>MONTH('Daily Habit Tracker'!$W$4)"], stopIfTrue=True, fill=fill(PALETTE["dim_bg"]), font=font(7.5, PALETTE["thunder"], family=HUD_FONT)),
            )
            ws.conditional_formatting.add(
                f"{d_ref}:{d_ref}",
                FormulaRule(formula=[f"{d_ref}=Telemetry_Engine!$B$10"], stopIfTrue=True, fill=fill(PALETTE["orange"]), font=font(8, PALETTE["chaos"], bold=True, family=HUD_FONT)),
            )
            ws.conditional_formatting.add(
                f"{c_let}{r_body}:{c_let}{r_body}",
                FormulaRule(formula=[f'AND(MONTH({d_ref})=MONTH(\'Daily Habit Tracker\'!$W$4),{c_let}{r_body}<>"")'], fill=fill(PALETTE["choc"]), font=font(7, PALETTE["yellow"], bold=True)),
            )

    # ZONE 1 RIGHT (K6:Q19): PLANNER TELEMETRY RADAR (paired cleanly to calendar row heights!)
    ws.merge_cells("K6:Q6"); ws["K6"] = "[ PLANNER RADAR  //  LIVE TELEMETRY ]"
    style_range(ws, "K6:Q6", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)
    ws.merge_cells("K7:N7"); ws["K7"] = "METRIC / SIGNAL"
    ws.merge_cells("O7:Q7"); ws["O7"] = "LIVE STATUS"
    style_range(ws, "K7:N7", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "O7:Q7", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    t_next7 = 'COUNTIFS(Telemetry_Engine!$BK$13:$BK$47,">="&Telemetry_Engine!$B$10,Telemetry_Engine!$BK$13:$BK$47,"<="&(Telemetry_Engine!$B$10+7))'
    t_over = 'COUNTIFS(Telemetry_Engine!$BK$13:$BK$47,">0",Telemetry_Engine!$BK$13:$BK$47,"<"&Telemetry_Engine!$B$10)'
    b_over = 'COUNTIFS(Telemetry_Engine!$BL$37:$BL$46,">0",Telemetry_Engine!$BL$37:$BL$46,"<"&Telemetry_Engine!$B$10)'
    radar_cards = [
        (8,  "TASKS DUE NEXT 7 DAYS",  f'={t_next7}&" Open"', PALETTE["orange"]),
        (10, "OVERDUE TASKS & BILLS",  f'=({t_over}+{b_over})&" Overdue"', PALETTE["cloud"]),
        (12, "MONTHLY BILLS PROGRESS", '=REPT("■",ROUND(IFERROR(N47/L47,0)*10,0))&REPT("□",10-ROUND(IFERROR(N47/L47,0)*10,0))', PALETTE["orange"]),
        (14, "SCHEDULED TIME BLOCKS",  '=COUNTA(C23:I39)&" / 119 Slots"', PALETTE["dust"]),
        (16, "ACTIVE MONTH HABIT %",   "=Telemetry_Engine!B8", PALETTE["cloud"]),
        (18, "AVG NIGHTLY SLEEP",      "='Sleep & Wellness Log'!B6", PALETTE["yellow"]),
    ]
    for r_top, lbl, val_fml, fg_c in radar_cards:
        r_bot = r_top + 1
        r_bg = PALETTE["shoewax"] if (r_top // 2) % 2 == 0 else PALETTE["zebra_bg"]
        ws.merge_cells(f"K{r_top}:N{r_bot}"); ws[f"K{r_top}"] = lbl
        ws.merge_cells(f"O{r_top}:Q{r_bot}"); ws[f"O{r_top}"] = val_fml
        style_range(ws, f"K{r_top}:N{r_bot}", bg=r_bg, fg=PALETTE["spanish"], sz=8, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)
        nf = "0.0%" if r_top == 16 else ('0.0" hrs"' if r_top == 18 else None)
        style_range(ws, f"O{r_top}:Q{r_bot}", bg=PALETTE["input_bg"], fg=fg_c, sz=9.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), num_fmt=nf, font_name=HUD_FONT)

    ws.conditional_formatting.add(
        "O10:Q11",
        FormulaRule(formula=[f"({t_over}+{b_over})>0"], fill=fill(PALETTE["crimson"]), font=font(9.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )
    add_tip(ws, "C8:I19", "Auto Monthly Calendar", "Auto-synced! Displays open Tasks [T], Events [E] & Bills [B] per date. Completed items clear automatically.")
    add_tip(ws, "K8:Q19", "Planner Telemetry Radar", "Auto-calculated summary across Tasks, Bills, Time-Blocks, Habits & Sleep.")

    ws.row_dimensions[20].height = 10

    # ZONE 2 HEADER ROWS (Row 21 & 22)
    ws.row_dimensions[21].height = 21
    ws.row_dimensions[22].height = 19

    # Left Zone 2: WEEKLY TIME-BLOCK SCHEDULE (B21:I40)
    ws.merge_cells("B21:I21"); ws["B21"] = "[ WEEKLY TIME-BLOCK SCHEDULE ]  •  MON – SUN  (06:00 – 22:00)"
    style_range(ws, "B21:I21", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)
    ws["B22"] = "TIME"
    style_range(ws, "B22:B22", bg=PALETTE["chaos"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    for d_idx, d_name in enumerate(["MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN"]):
        c_let = get_column_letter(3 + d_idx)
        ws[f"{c_let}22"] = d_name
        style_range(ws, f"{c_let}22:{c_let}22", bg=PALETTE["elev_sub"], fg=PALETTE["dust"] if d_idx in (5, 6) else PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for hr_i in range(17):
        r = 23 + hr_i
        ws.row_dimensions[r].height = 18.0
        hr_24 = 6 + hr_i
        t_val = datetime.time(hr_24, 0)
        t_bg = PALETTE["shoewax"] if hr_i % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if hr_i == 16 else PALETTE["hairline"]

        c_tm = ws.cell(row=r, column=2, value=t_val)
        c_tm.number_format = "h:mm AM/PM"
        c_tm.fill = fill(t_bg); c_tm.font = font(7.5, PALETTE["dust"], bold=True, family=HUD_FONT)
        c_tm.alignment = Alignment(horizontal="center", vertical="center")
        c_tm.border = row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=bot_c)

        for d_idx in range(7):
            col_idx = 3 + d_idx
            blk_bg = PALETTE["grid_bg"] if d_idx in (5, 6) else (PALETTE["input_bg"] if hr_i % 2 == 0 else PALETTE["zebra_bg"])
            cell = ws.cell(row=r, column=col_idx, value=None)
            cell.fill = fill(blk_bg); cell.font = font(8, PALETTE["cloud"])
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = row_border(right_c=PALETTE["thunder"] if d_idx == 6 else PALETTE["hairline"], bot_c=bot_c)

    ws.conditional_formatting.add(
        "C23:I39",
        FormulaRule(formula=['C23<>""'], fill=fill(PALETTE["choc"]), font=font(8, PALETTE["yellow"], bold=True)),
    )
    add_tip(ws, "C23:I39", "Time Block", "Type routine or focus blocks (e.g. Deep Work, Gym, Study). Filled slots glow amber.")

    ws.row_dimensions[40].height = 20.5
    ws.merge_cells("B40:E40"); ws["B40"] = "WEEKLY SCHEDULED BLOCKS:"
    ws.merge_cells("F40:G40"); ws["F40"] = '=COUNTA(C23:I39)&" / 119 Blocks"'
    ws.merge_cells("H40:I40"); ws["H40"] = '=ROUND(COUNTA(C23:I39)/119*100,0)&"% Booked"'
    style_range(ws, "B40:E40", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=row_border(left_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "F40:G40", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)
    style_range(ws, "H40:I40", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)

    # Left Zone 2 Bottom (B42:I47): ACTIVE TASK FOCUS QUEUE (Auto Top 4 Next-Due / Urgent from 04)
    ws.row_dimensions[41].height = 18.0
    ws.row_dimensions[42].height = 20.5
    ws.row_dimensions[43].height = 18.0
    ws.merge_cells("B42:I42"); ws["B42"] = "[ ACTIVE TASK FOCUS QUEUE  //  AUTO-RANKED NEXT DUE & URGENT ]"
    style_range(ws, "B42:I42", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)

    ws["B43"] = "#"; ws["C43"] = "PRIORITY"
    ws.merge_cells("D43:F43"); ws["D43"] = "NEXT PRIORITY TASK (AUTO FROM 02)"
    ws["G43"] = "DUE DATE"; ws["H43"] = "LEFT"; ws["I43"] = "STATUS"
    style_range(ws, "B43:I43", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for rk in range(1, 5):
        r = 43 + rk
        eng_r = 12 + rk
        ws.row_dimensions[r].height = 20.0 if rk == 4 else 18.0
        r_bg = PALETTE["shoewax"] if rk % 2 == 1 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if rk == 4 else PALETTE["hairline"]

        ws[f"B{r}"] = rk
        ws[f"C{r}"] = f'=IF(D{r}="","—",Telemetry_Engine!BR{eng_r})'
        ws.merge_cells(f"D{r}:F{r}")
        ws[f"D{r}"] = f'=Telemetry_Engine!BQ{eng_r}'
        ws[f"G{r}"] = f'=IF(D{r}="","—",Telemetry_Engine!BS{eng_r})'
        ws[f"H{r}"] = f'=IF(D{r}="","—",Telemetry_Engine!BT{eng_r})'
        ws[f"I{r}"] = f'=IF(D{r}="","—",Telemetry_Engine!BU{eng_r})'

        style_range(ws, f"B{r}:B{r}", bg=r_bg, fg=PALETTE["spanish"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"C{r}:C{r}", bg=r_bg, fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["hairline"], bot_c=bot_c))
        style_range(ws, f"D{r}:F{r}", bg=r_bg, fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="left", vertical="center", indent=1), border=row_border(left_c=PALETTE["hairline"], bot_c=bot_c))
        style_range(ws, f"G{r}:G{r}", bg=r_bg, fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["hairline"], bot_c=bot_c), num_fmt="yyyy-mm-dd", font_name=HUD_FONT)
        style_range(ws, f"H{r}:H{r}", bg=r_bg, fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["hairline"], bot_c=bot_c), num_fmt='0"d";-0"d";"TODAY"', font_name=HUD_FONT)
        style_range(ws, f"I{r}:I{r}", bg=r_bg, fg=PALETTE["dust"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["hairline"], right_c=PALETTE["thunder"], bot_c=bot_c))

    ws.conditional_formatting.add("C44:C47", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
    ws.conditional_formatting.add("G44:I47", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
    for val, bg_c, fg_c in [
        ('"Urgent"', PALETTE["crimson"], PALETTE["cloud"]),
        ('"High"',   PALETTE["exub"],    PALETTE["cloud"]),
        ('"Medium"', PALETTE["orange"],  PALETTE["chaos"]),
        ('"Low"',    PALETTE["copper"],  PALETTE["cloud"]),
    ]:
        ws.conditional_formatting.add("C44:C47", CellIsRule(operator="equal", formula=[val], fill=fill(bg_c), font=font(8, fg_c, bold=True)))
    ws.conditional_formatting.add("H44:H47", CellIsRule(operator="lessThan", formula=["0"], stopIfTrue=True, fill=fill(PALETTE["crimson"]), font=font(8, PALETTE["cloud"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("H44:H47", CellIsRule(operator="between", formula=["0", "2"], stopIfTrue=True, fill=fill(PALETTE["yellow"]), font=font(8, PALETTE["chaos"], bold=True, family=HUD_FONT)))
    for val, bg_c, fg_c in [
        ('"In Progress"', PALETTE["exub"],    PALETTE["cloud"]),
        ('"Review"',      PALETTE["orange"],  PALETTE["chaos"]),
        ('"On Hold"',     PALETTE["copper"],  PALETTE["cloud"]),
        ('"New"',         PALETTE["thunder"], PALETTE["cloud"]),
    ]:
        ws.conditional_formatting.add("I44:I47", CellIsRule(operator="equal", formula=[val], fill=fill(bg_c), font=font(8, fg_c, bold=True)))
    add_tip(ws, "B44:I47", "Active Task Focus Queue", "Auto-pulled from [02] TASKS! Shows your top 4 urgent / earliest-due open tasks.")

    # Right Zone 2 Top (K21:Q33): EVENTS & APPOINTMENTS (10 Rows)
    ws.merge_cells("K21:Q21"); ws["K21"] = "[ EVENTS & APPOINTMENTS ]"
    style_range(ws, "K21:Q21", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)

    ws["K22"] = "DATE"; ws.merge_cells("L22:O22"); ws["L22"] = "EVENT / APPOINTMENT"; ws["P22"] = "TIME ▼"; ws["Q22"] = "DONE ✓"
    style_range(ws, "K22:Q22", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for idx in range(10):
        r = 23 + idx
        inp_bg = PALETTE["input_bg"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == 9 else PALETTE["hairline"]
        ws.merge_cells(f"L{r}:O{r}")
        style_range(ws, f"K{r}:K{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"L{r}:O{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=9, align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), border=row_border(bot_c=bot_c))
        style_range(ws, f"P{r}:P{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"Q{r}:Q{r}", bg=PALETTE["chaos"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]))
        ws[f"K{r}"].number_format = "yyyy-mm-dd"
        ws[f"P{r}"].number_format = "h:mm AM/PM"

    ws.merge_cells("K33:O33"); ws["K33"] = "EVENTS COMPLETED:"
    ws.merge_cells("P33:Q33"); ws["P33"] = f'={count_checked("Q23:Q32")}&" / "&COUNTA(L23:L32)'
    style_range(ws, "K33:O33", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=row_border(left_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "P33:Q33", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    # Right Zone 2 Bottom (K35:Q47): MONTHLY BILLS & SUBSCRIPTIONS (10 Rows)
    ws.merge_cells("K35:O35"); ws["K35"] = "[ MONTHLY BILLS & SUBSCRIPTIONS ]"
    style_range(ws, "K35:O35", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=sec_hdr_bdr, font_name=HUD_FONT)
    ws["P35"] = "CUR ▼"; ws["Q35"] = "$"
    style_range(ws, "P35:P35", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=row_border(top_c=PALETTE["exub"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "Q35:Q35", bg=PALETTE["thunder"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=Border(left=side(PALETTE["hairline"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["orange"], "medium")), font_name=HUD_FONT)

    dv_cur = DataValidation(type="list", formula1="=Telemetry_Engine!$BD$5:$BD$8", allow_blank=False)
    dv_cur.showInputMessage = True; dv_cur.promptTitle = "Currency"; dv_cur.prompt = "Switch bill amounts between $, ₹, €, £."
    ws.add_data_validation(dv_cur); dv_cur.add("Q35")

    ws["K36"] = "DUE DATE"; ws.merge_cells("L36:N36"); ws["L36"] = "BILL NAME"; ws["O36"] = "CATEGORY ▼"; ws["P36"] = "AMOUNT"; ws["Q36"] = "PAID ✓"
    style_range(ws, "K36:Q36", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    for idx in range(10):
        r = 37 + idx
        inp_bg = PALETTE["input_bg"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == 9 else PALETTE["hairline"]
        ws.merge_cells(f"L{r}:N{r}")
        style_range(ws, f"K{r}:K{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"L{r}:N{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=9, align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), border=row_border(bot_c=bot_c))
        style_range(ws, f"O{r}:P{r}", bg=inp_bg, fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c))
        style_range(ws, f"Q{r}:Q{r}", bg=PALETTE["chaos"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]))
        ws[f"K{r}"].number_format = "yyyy-mm-dd"
        ws[f"P{r}"].number_format = "$#,##0.00"

    add_tip(ws, "K23:K32", "Event Date", "Type date (e.g. 2026-12-10) — automatically appears on Monthly Calendar.")
    add_tip(ws, "K37:K46", "Bill Due Date", "Type due date — syncs to Calendar & highlights overdue / due within 3 days.")

    dv_bc = DataValidation(type="list", formula1="=Telemetry_Engine!$AX$5:$AX$11", allow_blank=True)
    ws.add_data_validation(dv_bc); dv_bc.add("O37:O46")
    dv_etm = DataValidation(type="list", formula1="=Telemetry_Engine!$BH$5:$BH$37", allow_blank=True, errorStyle="information")
    dv_etm.showErrorMessage = False; dv_etm.showInputMessage = True
    dv_etm.promptTitle = "Event Time"; dv_etm.prompt = "Pick a preset time or type any time."
    ws.add_data_validation(dv_etm); dv_etm.add("P23:P32")

    attach_check_ux(ws, "Q23:Q32", "Q23", PALETTE["exub"], checked_fg=PALETTE["cloud"], font_sz=8.5)
    attach_check_ux(ws, "Q37:Q46", "Q37", PALETTE["exub"], checked_fg=PALETTE["cloud"], font_sz=8.5)
    ws.conditional_formatting.add(
        "Q37:Q46",
        FormulaRule(formula=[f'AND($L37<>"",NOT({is_checked("Q37")}))'], fill=fill(PALETTE["thunder"]), font=font(8, PALETTE["dust"])),
    )

    ws.conditional_formatting.add("K23:P32", FormulaRule(formula=[f'AND($L23<>"",{is_checked("Q23")})'], stopIfTrue=True, font=font(8.5, PALETTE["dull"], strike=True)))
    ws.conditional_formatting.add("K37:P46", FormulaRule(formula=[f'AND($L37<>"",{is_checked("Q37")})'], stopIfTrue=True, font=font(8.5, PALETTE["dull"], strike=True)))
    ws.conditional_formatting.add("K23:K32", FormulaRule(formula=[f'AND($K23<>"",$K23<Telemetry_Engine!$B$10,NOT({is_checked("Q23")}))'], fill=fill(PALETTE["crimson"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("K37:K46", FormulaRule(formula=[f'AND($K37<>"",$K37<Telemetry_Engine!$B$10,NOT({is_checked("Q37")}))'], stopIfTrue=True, fill=fill(PALETTE["crimson"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add("K37:K46", FormulaRule(formula=[f'AND($K37<>"",$K37>=Telemetry_Engine!$B$10,$K37<=Telemetry_Engine!$B$10+3,NOT({is_checked("Q37")}))'], fill=fill(PALETTE["yellow"]), font=font(8.5, PALETTE["chaos"], bold=True, family=HUD_FONT)))

    for cur_idx, (cur_sym, fmt_dec, fmt_int) in enumerate([
        ("₹", '"₹"#,##0.00', '"₹"#,##0'),
        ("€", '"€"#,##0.00', '"€"#,##0'),
        ("£", '"£"#,##0.00', '"£"#,##0'),
    ]):
        ws.conditional_formatting.add(
            "P37:P46",
            Rule(type="expression", formula=[f'$Q$35="{cur_sym}"'], dxf=DifferentialStyle(numFmt=NumberFormat(numFmtId=165 + cur_idx * 2, formatCode=fmt_dec))),
        )
        for tot_rng in ["L47:L47", "N47:N47", "P47:Q47"]:
            ws.conditional_formatting.add(
                tot_rng,
                Rule(type="expression", formula=[f'$Q$35="{cur_sym}"'], dxf=DifferentialStyle(numFmt=NumberFormat(numFmtId=166 + cur_idx * 2, formatCode=fmt_int))),
            )

    ws["K47"] = "TOTAL:"; ws["L47"] = "=SUM(P37:P46)"
    ws["M47"] = "PAID:"
    ws["N47"] = '=SUMPRODUCT(--((Q37:Q46=TRUE)+(Q37:Q46=1)+(Q37:Q46="x")+(Q37:Q46="X")+(Q37:Q46="✓")>0),P37:P46)'
    ws["O47"] = "DUE:";   ws.merge_cells("P47:Q47"); ws["P47"] = "=L47-N47"
    for c_l in ["K", "M", "O"]:
        style_range(ws, f"{c_l}47:{c_l}47", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="right", vertical="center"), border=row_border(left_c=PALETTE["thunder"] if c_l == "K" else None, top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "L47:L47", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), num_fmt="$#,##0", font_name=HUD_FONT)
    style_range(ws, "N47:N47", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), num_fmt="$#,##0", font_name=HUD_FONT)
    style_range(ws, "P47:Q47", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), num_fmt="$#,##0", font_name=HUD_FONT)

    add_footer_guide(ws, 48, 2, 17, "[GUIDE]  CALENDAR & FOCUS QUEUE AUTO-SYNC TASKS/EVENTS/BILLS   •   CUR ▼ SWITCHES $, ₹, €, £   •   TODAY = Ctrl+;")


# ------------------------------------------------------------------------------
# 5. ANNUAL DASHBOARD
# ------------------------------------------------------------------------------
def build_annual_dashboard(ws):
    paint_canvas(ws, 44, 16)
    configure_page(ws, landscape=True, fit_height=1)

    col_widths = {
        1: 2.5, 2: 16.0, 3: 9.0, 4: 16.0, 5: 9.0, 6: 16.0, 7: 9.0,
        8: 17.0, 9: 8.0, 10: 17.0, 11: 8.0, 12: 17.0, 13: 8.0, 14: 15.0, 15: 15.0, 16: 2.5,
    }
    for c, w in col_widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    add_nav_bar(ws, "Annual Dashboard")

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 15, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("B4:O4")
    ws["B4"] = "HORIZON  //  ANNUAL COMMAND OVERVIEW  •  HABITS, TASKS, WELLNESS & PLANNER LIVE SYNC"
    style_range(ws, "B4:O4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)

    # Row 5-7: Cross-Feature Executive KPI Command Strip (B6:O7)
    ws.row_dimensions[5].height = 6
    ws.row_dimensions[6].height = 16
    ws.row_dimensions[7].height = 22
    ann_kpis = [
        (2,  3,  "ANNUAL HABIT AVG",      "=Telemetry_Engine!AR20", "0.0%", PALETTE["exub"]),
        (4,  6,  "TASKS EXECUTED [02]",   '=Telemetry_Engine!AR50&" / "&Telemetry_Engine!AR49&" Done ("&TEXT(\'Task Tracker\'!B7,"0%")&") • "&Telemetry_Engine!AR53&" Late"', None, PALETTE["orange"]),
        (7,  9,  "SLEEP & WELLNESS [04]", '=TEXT(\'Sleep & Wellness Log\'!B6,"0.0")&"h • "&TEXT(\'Sleep & Wellness Log\'!R6,"0.0")&" gls • Mood "&TEXT(\'Sleep & Wellness Log\'!W6,"0.0")&"/5"', None, PALETTE["yellow"]),
        (10, 12, "PLANNER & BILLS [03]",  '="Bills "&TEXT(Telemetry_Engine!AR56,"0%")&" • "&Telemetry_Engine!AR55&"/"&Telemetry_Engine!AR54&" Evts • "&Telemetry_Engine!AR57&" Slots"', None, PALETTE["copper"]),
        (13, 15, "LIFE BALANCE [06]",     "=AVERAGE(Telemetry_Engine!AR24:AR29)", "0.0%", PALETTE["exub"]),
    ]
    for c1, c2, lbl, fml, nf, acc_c in ann_kpis:
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        make_card_box(ws, 6, c1, 7, c2, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=acc_c)
        ws.merge_cells(f"{l1}6:{l2}6"); ws[f"{l1}6"] = lbl
        ws.merge_cells(f"{l1}7:{l2}7"); ws[f"{l1}7"] = fml
        style_range(ws, f"{l1}6:{l2}6", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=acc_c, bot_c=PALETTE["hairline"]), font_name=HUD_FONT)
        style_range(ws, f"{l1}7:{l2}7", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), num_fmt=nf, font_name=HUD_FONT)
    ws.conditional_formatting.add(
        "D7:F7",
        FormulaRule(formula=["Telemetry_Engine!$AR$53>0"], fill=fill(PALETTE["crimson"]), font=font(9, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )

    ws.row_dimensions[8].height = 7
    ws.row_dimensions[9].height = 24

    hdrs_ann = [
        ("B", "MONTH"),
        ("C", "HABIT %\n(LIVE)"),
        ("D", "SLEEP\n(LIVE)"),
        ("E", "TASKS %\n(LIVE)"),
        ("F", "ARCH HAB %\n(EDIT)"),
        ("G", "ARCH HRS\n(EDIT)"),
    ]
    for col_l, txt in hdrs_ann:
        ws[f"{col_l}9"] = txt
        style_range(ws, f"{col_l}9:{col_l}9", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=7, bold=True, align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"])), font_name=HUD_FONT)

    for idx, m_abbr in enumerate(MONTH_ABBRS):
        r = 10 + idx
        m_num = idx + 1
        ws.row_dimensions[r].height = 17.0
        r_bg = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == 11 else PALETTE["hairline"]
        ws[f"B{r}"] = m_abbr
        ws[f"C{r}"] = f'=IF(MONTH(\'Daily Habit Tracker\'!$W$4)={m_num},Telemetry_Engine!B8,IF(F{r}="",0,F{r}))'
        ws[f"D{r}"] = f'=IF(MONTH(\'Daily Habit Tracker\'!$W$4)={m_num},\'Sleep & Wellness Log\'!B6,IF(G{r}="",0,G{r}))'
        ws[f"E{r}"] = f'=IF(MONTH(\'Daily Habit Tracker\'!$W$4)={m_num},\'Task Tracker\'!B7,0)'
        ws[f"F{r}"] = None
        ws[f"G{r}"] = None
        style_range(ws, f"B{r}:B{r}", bg=r_bg, fg=PALETTE["cloud"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"C{r}:C{r}", bg=r_bg, fg=PALETTE["dust"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="0%", font_name=HUD_FONT)
        style_range(ws, f"D{r}:D{r}", bg=r_bg, fg=PALETTE["spanish"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt='0.0"h"', font_name=HUD_FONT)
        style_range(ws, f"E{r}:E{r}", bg=r_bg, fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="0%", font_name=HUD_FONT)
        style_range(ws, f"F{r}:F{r}", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(bot_c=bot_c), num_fmt="0%", font_name=HUD_FONT)
        style_range(ws, f"G{r}:G{r}", bg=PALETTE["input_bg"], fg=PALETTE["dust"], sz=8.5, align=Alignment(horizontal="center", vertical="center"), border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt="0.0", font_name=HUD_FONT)

    ws.conditional_formatting.add(
        "B10:G21",
        FormulaRule(formula=["MONTH('Daily Habit Tracker'!$W$4)=(ROW()-9)"], fill=fill(PALETTE["choc"]), font=font(8.5, PALETTE["yellow"], bold=True, family=HUD_FONT)),
    )
    add_tip(ws, "F10:F21", "Archive Habit %", "Log past months' final completion % (e.g. 82%) once a month ends.")
    add_tip(ws, "G10:G21", "Archive Sleep Hrs", "Log past months' average sleep hours (e.g. 7.6) once a month ends.")

    ann_bar = BarChart()
    ann_bar.type = "col"; ann_bar.gapWidth = 45
    ann_bar.add_data(Reference(ws, min_col=3, min_row=9, max_row=21), titles_from_data=True)
    ann_bar.set_categories(Reference(ws, min_col=2, min_row=10, max_row=21))
    ann_bar.y_axis.scaling.min = 0; ann_bar.y_axis.scaling.max = 1; ann_bar.y_axis.number_format = "0%"
    style_chart_mono(ann_bar, "ANNUAL DAILY HABITS COMPLETION (%)", PALETTE["cloud"], show_legend=False)
    if ann_bar.series:
        ann_bar.series[0].graphicalProperties.solidFill = PALETTE["exub"]
        ann_bar.series[0].graphicalProperties.line.noFill = True
    anchor_chart(ws, ann_bar, 8, 9, 12, 21)

    task_don = DoughnutChart()
    task_don.holeSize = 66
    task_don.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=39, max_row=41), titles_from_data=True)
    task_don.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=40, max_row=41))
    style_chart_mono(task_don, "TASK RATE  [02]", PALETTE["cloud"], show_legend=False)
    if task_don.series:
        dp0 = DataPoint(idx=0); dp0.graphicalProperties.solidFill = PALETTE["orange"]; dp0.graphicalProperties.line.solidFill = PALETTE["shoewax"]
        dp1 = DataPoint(idx=1); dp1.graphicalProperties.solidFill = PALETTE["thunder"]; dp1.graphicalProperties.line.solidFill = PALETTE["shoewax"]
        task_don.series[0].dPt = [dp0, dp1]
        hide_empty_donut_track_label(task_don.series[0])
        task_don.series[0].dLbls.txPr = rich_text_props(PALETTE["cloud"], size_pt=7.5, bold=True)
    anchor_chart(ws, task_don, 13, 9, 15, 14)

    ws.merge_cells("M16:O16"); ws["M16"] = "[ YEARLY PRIORITIES  (✓) ]"
    style_range(ws, "M16:O16", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"])), font_name=HUD_FONT)

    for r in range(17, 22):
        bot_c = PALETTE["thunder"] if r == 21 else PALETTE["hairline"]
        ws.row_dimensions[r].height = 17.5
        ws.merge_cells(f"M{r}:N{r}"); ws[f"M{r}"] = None; ws[f"O{r}"] = None
        style_range(ws, f"M{r}:N{r}", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=9, align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c))
        style_range(ws, f"O{r}:O{r}", bg=PALETTE["chaos"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]))
    attach_check_ux(ws, "O17:O21", "O17", PALETTE["exub"], checked_fg=PALETTE["cloud"], font_sz=8)
    ws.conditional_formatting.add("M17:N21", FormulaRule(formula=[f'AND($M17<>"",{is_checked("O17")})'], font=font(8.5, PALETTE["dull"], strike=True)))

    ws.row_dimensions[22].height = 7
    for r in range(23, 33):
        ws.row_dimensions[r].height = 16.5

    sleep_ann = AreaChart()
    sleep_ann.add_data(Reference(ws, min_col=4, min_row=9, max_row=21), titles_from_data=True)
    sleep_ann.set_categories(Reference(ws, min_col=2, min_row=10, max_row=21))
    sleep_ann.y_axis.scaling.min = 0; sleep_ann.y_axis.scaling.max = 10
    style_chart_mono(sleep_ann, "ANNUAL SLEEP TREND  //  AVG HRS", PALETTE["cloud"], show_legend=False)
    if sleep_ann.series:
        s = sleep_ann.series[0]
        s.graphicalProperties.solidFill = PALETTE["choc"]
        s.graphicalProperties.line.solidFill = PALETTE["orange"]
        s.graphicalProperties.line.width = 26000
        if hasattr(s, "smooth"):
            s.smooth = True
    anchor_chart(ws, sleep_ann, 2, 23, 6, 32)

    pr_ann_bar = BarChart()
    pr_ann_bar.type = "bar"; pr_ann_bar.gapWidth = 48
    pr_ann_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=4, max_row=8), titles_from_data=True)
    pr_ann_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=5, max_row=8))
    pr_ann_bar.x_axis.scaling.orientation = "maxMin"
    pr_ann_bar.y_axis.scaling.min = 0; pr_ann_bar.y_axis.majorUnit = 1; pr_ann_bar.y_axis.number_format = "#,##0"
    style_chart_mono(pr_ann_bar, "TASK WORKLOAD  //  BY PRIORITY [02]", PALETTE["cloud"], show_legend=False)
    if pr_ann_bar.series:
        pts = []
        for idx, pc in enumerate([PALETTE["crimson"], PALETTE["exub"], PALETTE["orange"], PALETTE["copper"]]):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = pc; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        pr_ann_bar.series[0].dPt = pts
    anchor_chart(ws, pr_ann_bar, 7, 23, 11, 32)

    goals_bar = BarChart()
    goals_bar.type = "bar"; goals_bar.gapWidth = 45
    goals_bar.add_data(Reference(ws.parent["Telemetry_Engine"], min_col=44, min_row=23, max_row=29), titles_from_data=True)
    goals_bar.set_categories(Reference(ws.parent["Telemetry_Engine"], min_col=43, min_row=24, max_row=29))
    goals_bar.x_axis.scaling.orientation = "maxMin"
    goals_bar.y_axis.scaling.min = 0; goals_bar.y_axis.scaling.max = 1; goals_bar.y_axis.number_format = "0%"
    style_chart_mono(goals_bar, "LIFE GOALS PROGRESS", PALETTE["cloud"], show_legend=False)
    if goals_bar.series:
        pts = []
        for idx, (_, _, _, chk_bg, _) in enumerate(LIFE_AREAS):
            dp = DataPoint(idx=idx); dp.graphicalProperties.solidFill = chk_bg; dp.graphicalProperties.line.noFill = True
            pts.append(dp)
        goals_bar.series[0].dPt = pts
    anchor_chart(ws, goals_bar, 12, 23, 15, 32)

    ws.row_dimensions[33].height = 7
    ws.row_dimensions[34].height = 22
    ws.merge_cells("B34:O34"); ws["B34"] = "[ 6 LIFE-AREA GOALS  //  ANNUAL PILLARS ]  (TYPE GOALS & CHECK ✓)"
    pillar_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))
    style_range(ws, "B34:O34", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="left", vertical="center", indent=1), border=pillar_hdr_bdr, font_name=HUD_FONT)
    ws.row_dimensions[35].height = 19
    for r in range(36, 43):
        ws.row_dimensions[r].height = 18.0

    for idx, (a_title, hdr_bg, hdr_fg, chk_bg, chk_fg) in enumerate(LIFE_AREAS):
        c1 = 2 + idx * 2; c2 = c1 + 1
        l1, l2 = get_column_letter(c1), get_column_letter(c2)
        ws.merge_cells(f"{l1}35:{l2}35"); ws[f"{l1}35"] = a_title
        pil_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(chk_bg, "medium"), bottom=side(PALETTE["thunder"]))
        style_range(ws, f"{l1}35:{l2}35", bg=hdr_bg, fg=hdr_fg, sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=pil_bdr, font_name=HUD_FONT)

        for r in range(36, 42):
            bot_c = PALETTE["thunder"] if r == 41 else PALETTE["hairline"]
            ws[f"{l1}{r}"] = None; ws[f"{l2}{r}"] = None
            style_range(ws, f"{l1}{r}:{l1}{r}", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=8.5, align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), border=row_border(left_c=PALETTE["thunder"], bot_c=bot_c))
            style_range(ws, f"{l2}{r}:{l2}{r}", bg=PALETTE["chaos"], fg=PALETTE["cloud"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]))

        attach_check_ux(ws, f"{l2}36:{l2}41", f"{l2}36", chk_bg, checked_fg=chk_fg, font_sz=8)
        ws.conditional_formatting.add(f"{l1}36:{l1}41", FormulaRule(formula=[f'AND({l1}36<>"",{is_checked(f"{l2}36")})'], font=font(7.5, PALETTE["dull"], strike=True)))

        ws.merge_cells(f"{l1}42:{l2}42")
        ws[f"{l1}42"] = f"=IF(COUNTA({l1}36:{l1}41)=0,0,{count_checked(f'{l2}36:{l2}41')}/COUNTA({l1}36:{l1}41))"
        style_range(ws, f"{l1}42:{l2}42", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), num_fmt="0%", font_name=HUD_FONT)

    make_card_box(ws, 35, 14, 42, 15, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"])
    ws.merge_cells("N35:O35"); ws["N35"] = "[ LIFE BALANCE ]"
    life_hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["exub"], "thick"), bottom=side(PALETTE["hairline"]))
    style_range(ws, "N35:O35", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8, bold=True, align=Alignment(horizontal="center", vertical="center"), border=life_hdr_bdr, font_name=HUD_FONT)
    ws.merge_cells("N36:O38"); ws["N36"] = "=AVERAGE(Telemetry_Engine!AR24:AR29)"
    style_range(ws, "N36:O38", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=18, bold=True, align=Alignment(horizontal="center", vertical="center"), num_fmt="0%", font_name=HUD_FONT)

    done_life = (
        f"({count_checked('C36:C41')}+{count_checked('E36:E41')}+{count_checked('G36:G41')}+"
        f"{count_checked('I36:I41')}+{count_checked('K36:K41')}+{count_checked('M36:M41')})"
    )
    added_life = "(COUNTA(B36:B41)+COUNTA(D36:D41)+COUNTA(F36:F41)+COUNTA(H36:H41)+COUNTA(J36:J41)+COUNTA(L36:L41))"
    ws.merge_cells("N39:O39"); ws["N39"] = f'={done_life}&" / "&{added_life}&" Goals"'
    style_range(ws, "N39:O39", bg=PALETTE["input_bg"], fg=PALETTE["dust"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)
    ws.merge_cells("N40:O40"); ws["N40"] = '=REPT("■",ROUND(N36*10,0))&REPT("□",10-ROUND(N36*10,0))'
    style_range(ws, "N40:O40", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True, align=Alignment(horizontal="center", vertical="center"), font_name=HUD_FONT)
    ws.merge_cells("N41:O42"); ws["N41"] = '=IF(N36=0,"SET GOALS",IF(N36>=0.75,"THRIVING",IF(N36>=0.5,"BALANCED","IN PROGRESS")))'
    style_range(ws, "N41:O42", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=9, bold=True, align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    add_footer_guide(ws, 43, 2, 15)


if __name__ == "__main__":
    out = build_workbook("Horizon.xlsx")
    print(f"Successfully generated: {out}")
