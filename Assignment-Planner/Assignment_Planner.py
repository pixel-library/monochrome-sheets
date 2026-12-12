"""
Horizon Academic — Unified Assignment, Calendar, Course/Subject & Archive Planner.

Easy-to-Use 4-Tab Architecture (Identical 144.0 Width, Horizon.xlsx Dark Theme):
  1. [01] ASSIGNMENTS       — Quick Queue (Priority / When / Subject selectors), Progress & High-Prio KPIs, Donut, 120-row Table
  2. [02] CALENDAR          — Automated Monthly Calendar (3 items/day + Done badges) & 11-item Synced Timeline
  3. [03] COURSES & SETUP   — 16-Row Course & Subject Name Tracker, Totals, Chart, Editable Lists & Shortcuts
  4. [04] ARCHIVE           — 150-row Semester Archive matching [01] B:K columns + dropdowns
"""

import datetime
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

DATA_START = 16
DATA_END = 135      # 120 assignment rows
COURSE_START = 8
COURSE_END = 23     # 16 course/subject slots
ARCHIVE_START = 10
ARCHIVE_END = 159   # 150 archive rows

TYPES_LIST = [
    "Assignment", "Exam", "Quiz", "Project", "Essay",
    "Presentation", "Lab Report", "Reading", "Research", "Other",
]
STATUSES_LIST = ["Not Started", "In Progress", "Pending", "Completed"]
PRIORITIES_LIST = ["High", "Medium", "Low"]
UPCOMING_WINDOWS = ["All Open", "Next 7 Days", "Next 14 Days", "Next 30 Days", "Overdue"]
MONTHS_LIST = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]
YEARS_LIST = [str(y) for y in range(2025, 2033)]


def inline_list(items):
    """Format a Python sequence as an Excel/Google Sheets inline DataValidation list."""
    return '"' + ",".join(str(x) for x in items) + '"'


# ==============================================================================
# UNIVERSAL CHECKBOX & STYLING HELPERS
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
def font(size=9.5, color=PALETTE["cloud"], bold=False, italic=False, strike=False, family=None):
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


def protect_sheet(ws, unlocked_ranges=(), allow_filter=False):
    """Lock all formula/layout cells and unlock only user-input ranges (no password)."""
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
    text="[GUIDE]  DARK WELLS = TYPE / PICK DROPDOWN   •   \"—\" = AUTO FORMULA   •   DONE = ✓ / 1 / x   •   TODAY = Ctrl+;",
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
    """Attach a hover-only Cell Comment/Note to the top-left cell (avoids empty type=None DataValidation)."""
    top_left = cell_range.split(":")[0]
    cmt = Comment(f"{title}\n{message}", "Horizon")
    cmt.width = 240
    cmt.height = 72
    ws[top_left].comment = cmt


def add_date_picker(ws, sqref, title=None, message=None):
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
    if title or message:
        dv.showInputMessage = True
        dv.promptTitle = title or ""
        dv.prompt = message or ""
    ws.add_data_validation(dv)
    dv.add(sqref)
    if title and message:
        add_tip(ws, sqref, title, message)
    return dv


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


def attach_check_ux(ws, cell_range, top_left_cell, checked_fill=PALETTE["exub"], checked_fg=PALETTE["cloud"], font_sz=8.5):
    dv = DataValidation(type="list", formula1='"✓"', allow_blank=True)
    dv.showDropDown = False
    dv.errorStyle = "information"
    dv.showErrorMessage = False
    dv.showInputMessage = True
    dv.promptTitle = "Quick Done"
    dv.prompt = "Pick ✓ from dropdown, or type 1 or x when finished (Del to clear)."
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


def add_percent_tier_cf(ws, cell_range, font_sz=8.5):
    tiers = [
        ("greaterThanOrEqual", ["1"],    PALETTE["yellow"], PALETTE["chaos"]),
        ("greaterThanOrEqual", ["0.75"], PALETTE["orange"], PALETTE["chaos"]),
        ("greaterThanOrEqual", ["0.5"],  PALETTE["exub"],   PALETTE["cloud"]),
        ("greaterThan",        ["0"],    PALETTE["choc"],   PALETTE["cloud"]),
    ]
    for op, fml, bg_c, fg_c in tiers:
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(operator=op, formula=fml, stopIfTrue=True,
                       fill=fill(bg_c), font=font(font_sz, fg_c, bold=True, family=HUD_FONT)),
        )


def apply_assignment_table_validations(ws, start_row, end_row):
    """Attach unified dropdowns, tooltips & status/priority badges to Assignment or Archive table."""
    attach_check_ux(ws, f"B{start_row}:B{end_row}", f"B{start_row}", PALETTE["exub"], PALETTE["cloud"], 8.5)
    ws.conditional_formatting.add(
        f"B{start_row}:B{end_row}",
        FormulaRule(formula=[f'$I{start_row}="Completed"'], stopIfTrue=False,
                    fill=fill(PALETTE["exub"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )

    add_dropdown(ws, f"C{start_row}:C{end_row}", f"='Courses & Setup'!$B${COURSE_START}:$B${COURSE_END}",
                 "Select Course", "Click ▼ to pick a Course from [03] COURSES & SETUP, or type your own.", allow_custom=True)
    add_dropdown(ws, f"D{start_row}:D{end_row}", f"='Courses & Setup'!$C${COURSE_START}:$C${COURSE_END}",
                 "Select Subject", "Click ▼ to pick a Subject Name, or type any Subject directly.", allow_custom=True)
    add_dropdown(ws, f"F{start_row}:F{end_row}", "='Courses & Setup'!$F$28:$F$37",
                 "Select Type", "Click ▼ to pick Assignment, Exam, Quiz, Project, etc., or type your own.", allow_custom=True)
    add_dropdown(ws, f"I{start_row}:I{end_row}", inline_list(STATUSES_LIST),
                 "Select Status", "Click ▼ to choose: Not Started, In Progress, Pending, or Completed.")
    add_dropdown(ws, f"J{start_row}:J{end_row}", inline_list(PRIORITIES_LIST),
                 "Select Priority", "Click ▼ to choose priority: High, Medium, or Low.")

    add_tip(ws, f"E{start_row}:E{end_row}", "Assignment Name", "Type the assignment title (e.g. Lab 2, Midterm Exam).")
    add_date_picker(ws, f"G{start_row}:G{end_row}", "Due Date", "Double-click for date picker or type YYYY-MM-DD (Ctrl+; for Today). Auto-syncs to [02] CALENDAR.")
    add_tip(ws, f"K{start_row}:K{end_row}", "Notes", "Optional: room number, submission link, or study notes.")

    for val, bg_c, fg_c in [
        ('"Completed"',   PALETTE["yellow"],  PALETTE["chaos"]),
        ('"In Progress"', PALETTE["exub"],    PALETTE["cloud"]),
        ('"Pending"',     PALETTE["orange"],  PALETTE["chaos"]),
        ('"Not Started"', PALETTE["crimson"], PALETTE["cloud"]),
    ]:
        ws.conditional_formatting.add(f"I{start_row}:I{end_row}", CellIsRule(operator="equal", formula=[val], fill=fill(bg_c), font=font(8, fg_c, bold=True)))

    for val, bg_c, fg_c in [
        ('"High"',   PALETTE["crimson"], PALETTE["cloud"]),
        ('"Medium"', PALETTE["orange"],  PALETTE["chaos"]),
        ('"Low"',    PALETTE["thunder"], PALETTE["cloud"]),
    ]:
        ws.conditional_formatting.add(f"J{start_row}:J{end_row}", CellIsRule(operator="equal", formula=[val], fill=fill(bg_c), font=font(8, fg_c, bold=True)))


# ==============================================================================
# HIDDEN _ENGINE SHEET
# ==============================================================================
def build_engine_sheet(wb):
    ws = wb.create_sheet("_Engine")
    ws.sheet_state = "hidden"

    headers = [
        "ValidRow", "IsDone", "DaysLeft", "IsOverdue",
        "QueueMatch", "QueueSortKey",
        "DueDateKey", "DateSeq", "DateSlotKey",
    ]
    for idx, h in enumerate(headers, start=1):
        ws.cell(row=1, column=idx, value=h)

    ref_date = "'Courses & Setup'!$K$8"
    due_soon_days = "'Courses & Setup'!$K$9"
    at = "'Assignment Tracker'!"

    # Queue selectors on Assignment Tracker: H8=Priority, I8=When, J8=Subject
    prio_sel = f"{at}$H$8"
    when_sel = f"{at}$I$8"
    subj_sel = f"{at}$J$8"

    for r in range(DATA_START, DATA_END + 1):
        ws.cell(row=r, column=1, value=f'=IF(AND({at}C{r}="",{at}D{r}="",{at}E{r}=""),0,1)')
        ws.cell(row=r, column=2, value=f'=IF(A{r}=0,0,IF(OR({is_checked(f"{at}B{r}")},{at}I{r}="Completed"),1,0))')
        ws.cell(row=r, column=3, value=f'=IF(A{r}=0,"",IF(B{r}=1,"DONE",IF({at}G{r}="","",{at}G{r}-{ref_date})))')
        ws.cell(row=r, column=4, value=f'=IF(A{r}=0,0,IF(AND(B{r}=0,ISNUMBER(C{r}),C{r}<0),1,0))')
        ws.cell(
            row=r, column=5,
            value=(
                f'=IF(OR(A{r}=0,B{r}=1),0,'
                f'IF(AND('
                f'OR({prio_sel}="",{prio_sel}="All",{at}J{r}={prio_sel}),'
                f'OR({subj_sel}="",{subj_sel}="All",{at}D{r}={subj_sel}),'
                f'IF(OR({when_sel}="",{when_sel}="All Open"),TRUE,'
                f'IF({when_sel}="Overdue",AND(ISNUMBER(C{r}),C{r}<0),'
                f'IF({when_sel}="Next 7 Days",AND(ISNUMBER(C{r}),C{r}>=0,C{r}<=7),'
                f'IF({when_sel}="Next 14 Days",AND(ISNUMBER(C{r}),C{r}>=0,C{r}<=14),'
                f'AND(ISNUMBER(C{r}),C{r}>=0,C{r}<=30)))))'
                f'),1,0))'
            ),
        )
        # Sort dated tasks earliest first, undated tasks after dated tasks
        ws.cell(row=r, column=6, value=f'=IF(E{r}=1,IF(ISNUMBER({at}G{r}),{at}G{r},99999)+ROW()/10000,"")')
        ws.cell(row=r, column=7, value=f'=IF(AND(A{r}=1,ISNUMBER({at}G{r})),{at}G{r},"")')
        ws.cell(row=r, column=8, value=f'=IF(G{r}="","",COUNTIF($G${DATA_START}:G{r},G{r}))')
        ws.cell(row=r, column=9, value=f'=IF(G{r}="","",G{r}&"_"&H{r})')

    ws["K1"], ws["L1"] = "KPI", "Value"
    ws["K2"], ws["L2"] = "Total",     f"=SUM(A{DATA_START}:A{DATA_END})"
    ws["K3"], ws["L3"] = "Completed", f"=SUM(B{DATA_START}:B{DATA_END})"
    ws["K4"], ws["L4"] = "Overdue",   f"=SUM(D{DATA_START}:D{DATA_END})"
    ws["K5"], ws["L5"] = "Open",      "=MAX(0,L2-L3)"
    ws["K6"], ws["L6"] = "DueSoon",   f'=SUMPRODUCT(--(A{DATA_START}:A{DATA_END}=1),--(B{DATA_START}:B{DATA_END}=0),--(ISNUMBER(C{DATA_START}:C{DATA_END})),--(C{DATA_START}:C{DATA_END}>=0),--(C{DATA_START}:C{DATA_END}<={due_soon_days}))'
    ws["K7"], ws["L7"] = "HighPrio",  f'=SUMPRODUCT(--(A{DATA_START}:A{DATA_END}=1),--(B{DATA_START}:B{DATA_END}=0),--({at}J{DATA_START}:J{DATA_END}="High"))'

    ws["M1"], ws["N1"] = "Status", "Count"
    ws["M2"], ws["N2"] = "Completed",   "=L3"
    ws["M3"], ws["N3"] = "In Progress", f'=SUMPRODUCT(--(A{DATA_START}:A{DATA_END}=1),--(B{DATA_START}:B{DATA_END}=0),--({at}I{DATA_START}:I{DATA_END}="In Progress"))'
    ws["M4"], ws["N4"] = "Pending",     f'=SUMPRODUCT(--(A{DATA_START}:A{DATA_END}=1),--(B{DATA_START}:B{DATA_END}=0),--({at}I{DATA_START}:I{DATA_END}="Pending"))'
    ws["M5"], ws["N5"] = "Not Started", "=MAX(0,L5-N3-N4)"
    ws["M6"], ws["N6"] = "No Tasks",    "=IF(L2=0,1,0)"

    ws["P1"], ws["Q1"] = "Rank", "SourceRow"
    for rank in range(1, 12):
        r = rank + 1
        ws.cell(row=r, column=16, value=rank)
        ws.cell(
            row=r, column=17,
            value=f'=IFERROR(MATCH(SMALL($F${DATA_START}:$F${DATA_END},P{r}),$F${DATA_START}:$F${DATA_END},0)+{DATA_START-1},"")',
        )

    # Dropdown option sources (Cols AA:AE)
    ws["AA1"], ws["AA2"] = "Check", "✓"
    ws["AB1"] = "UpcomingWindows"
    for i, w in enumerate(UPCOMING_WINDOWS, start=2):
        ws.cell(row=i, column=28, value=w)
    ws["AC1"] = "Months"
    months = ["January", "February", "March", "April", "May", "June",
              "July", "August", "September", "October", "November", "December"]
    for i, m in enumerate(months, start=2):
        ws.cell(row=i, column=29, value=m)
    ws["AD1"] = "All"
    for idx in range(COURSE_START, COURSE_END + 1):
        r = 2 + (idx - COURSE_START)
        ws.cell(row=r, column=30, value=f'=IF(\'Courses & Setup\'!C{idx}="","",\'Courses & Setup\'!C{idx})')
    ws["AE1"], ws["AE2"], ws["AE3"], ws["AE4"] = "All", "High", "Medium", "Low"
    protect_sheet(ws)


# ==============================================================================
# TAB 1: [01] ASSIGNMENTS — WITH PRIORITY / WHEN / SUBJECT OPTION SELECTORS
# ==============================================================================
def build_assignment_tracker(wb, nav_spans):
    ws = wb.create_sheet("Assignment Tracker", 0)
    configure_page(ws, landscape=True, fit_height=0)
    ws.print_title_rows = "15:15"
    paint_canvas(ws, DATA_END + 3, 12)

    col_widths = {
        "A": 2.0,
        "B": 7.5,    # DONE       |
        "C": 11.0,   # COURSE     | B:D = 35.0
        "D": 16.5,   # SUBJECT    |
        "E": 24.5,   # ASSIGNMENT | E:F = 35.0
        "F": 10.5,   # TYPE       |
        "G": 11.5,   # DUE DATE   |
        "H": 10.5,   # DAYS LEFT  | G:I = 35.0
        "I": 13.0,   # STATUS     |
        "J": 10.5,   # PRIORITY   | J:K = 35.0
        "K": 24.5,   # NOTES      |
        "L": 2.0,
    }
    for c_let, w in col_widths.items():
        ws.column_dimensions[c_let].width = w

    add_nav_bar(ws, "Assignment Tracker", nav_spans)
    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B4:G4")
    ws["B4"] = "HORIZON ACADEMIC  //  ASSIGNMENT PLANNER"
    style_range(ws, "B4:G4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws["H4"] = '=IF(_Engine!L4>0,"ALERT:","NEXT DUE:")'
    ws.merge_cells("I4:K4")
    ws["I4"] = (
        f'=IF(_Engine!L4>0,"! "&_Engine!L4&" OVERDUE — Set WHEN = Overdue",'
        f'IF(_Engine!Q2="","All Clear",INDEX(E{DATA_START}:E{DATA_END},_Engine!Q2-{DATA_START-1})'
        f'&IF(INDEX(G{DATA_START}:G{DATA_END},_Engine!Q2-{DATA_START-1})="",""," ("&TEXT(INDEX(G{DATA_START}:G{DATA_END},_Engine!Q2-{DATA_START-1}),"mmm dd")&")")))'
    )
    style_range(ws, "H4:H4", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True,
                align=Alignment(horizontal="right", vertical="center"), font_name=HUD_FONT)
    style_range(ws, "I4:K4", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)
    ws.conditional_formatting.add(
        "I4:K4",
        FormulaRule(formula=['INDIRECT("_Engine!L4")>0'], fill=fill(PALETTE["crimson"]),
                    font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )
    ws.row_dimensions[5].height = 7

    for r in range(6, 15):
        ws.row_dimensions[r].height = 19.5

    # Card 1: PROGRESS & SUMMARY (B6:D14)
    make_card_box(ws, 6, 2, 14, 4, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B6:D6")
    ws["B6"] = "[ PROGRESS ]"
    style_range(ws, "B6:D6", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    ws.merge_cells("B7:D7")
    ws["B7"] = "=IFERROR(_Engine!L3/_Engine!L2,0)"
    style_range(ws, "B7:D7", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=14, bold=True,
                align=Alignment(horizontal="center", vertical="center"), num_fmt="0.0%", font_name=HUD_FONT)

    ws.merge_cells("B8:D8")
    ws["B8"] = '=REPT("■",ROUND(B7*10,0))&REPT("□",10-ROUND(B7*10,0))'
    style_range(ws, "B8:D8", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=9, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    kpi_rows = [
        (9,  "TOTAL",     "=_Engine!L2", PALETTE["cloud"]),
        (10, "OPEN",      "=_Engine!L5", PALETTE["orange"]),
        (11, "DONE",      "=_Engine!L3", PALETTE["yellow"]),
        (12, "HIGH PRIO", "=_Engine!L7", PALETTE["orange"]),
        (13, "DUE ≤7d",   "=_Engine!L6", PALETTE["orange"]),
        (14, "OVERDUE",   "=_Engine!L4", PALETTE["dust"]),
    ]
    for r, lbl, val, fg_c in kpi_rows:
        ws.merge_cells(f"B{r}:C{r}")
        ws.cell(row=r, column=2, value=lbl)
        ws.cell(row=r, column=4, value=val)
        bot_c = PALETTE["thunder"] if r == 14 else PALETTE["hairline"]
        style_range(ws, f"B{r}:C{r}", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=8, bold=True,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=bot_c), font_name=HUD_FONT)
        style_range(ws, f"D{r}:D{r}", bg=PALETTE["shoewax"], fg=fg_c, sz=9.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=bot_c), num_fmt="#,##0", font_name=HUD_FONT)
    ws.conditional_formatting.add(
        "D12:D12",
        FormulaRule(formula=['INDIRECT("_Engine!L7")>0'], fill=fill(PALETTE["choc"]),
                    font=font(9.5, PALETTE["orange"], bold=True, family=HUD_FONT)),
    )
    ws.conditional_formatting.add(
        "D14:D14",
        FormulaRule(formula=['INDIRECT("_Engine!L4")>0'], fill=fill(PALETTE["crimson"]),
                    font=font(9.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
    )

    # Card 2: STATUS BREAKDOWN DOUGHNUT (E6:G14)
    make_card_box(ws, 6, 5, 14, 7, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells("E6:G6")
    ws["E6"] = "[ STATUS BREAKDOWN ]"
    style_range(ws, "E6:G6", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    st_don = DoughnutChart()
    st_don.holeSize = 56
    st_don.add_data(Reference(ws.parent["_Engine"], min_col=14, min_row=1, max_row=6), titles_from_data=True)
    st_don.set_categories(Reference(ws.parent["_Engine"], min_col=13, min_row=2, max_row=6))
    style_chart_mono(st_don, title_text=None, show_legend=True, legend_pos="b")
    for idx, sc in enumerate([PALETTE["yellow"], PALETTE["orange"], PALETTE["exub"], PALETTE["crimson"], PALETTE["hairline"]]):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = sc
        pt.graphicalProperties.line.solidFill = PALETTE["shoewax"]
        pt.graphicalProperties.line.width = 18000
        st_don.series[0].dPt.append(pt)
    st_don.series[0].dLbls = DataLabelList()
    st_don.series[0].dLbls.showPercent = True
    st_don.series[0].dLbls.showCatName = False
    st_don.series[0].dLbls.showSerName = False
    st_don.series[0].dLbls.showVal = False
    st_don.series[0].dLbls.showLegendKey = False
    st_don.series[0].dLbls.txPr = rich_text_props(PALETTE["cloud"], size_pt=7.5, bold=True)
    st_don.series[0].dLbls.dLbl = [
        DataLabel(idx=4, showPercent=False, showVal=False, showCatName=False, showSerName=False, showLegendKey=False),
    ]
    anchor_chart(ws, st_don, 5, 7, 7, 14)

    # Card 3: QUICK TASK QUEUE WITH PRIORITY / WHEN / SUBJECT SELECTORS (H6:K14)
    make_card_box(ws, 6, 8, 14, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["yellow"])
    ws.merge_cells("H6:K6")
    ws["H6"] = "[ QUICK QUEUE  //  SELECT PRIORITY, WHEN & SUBJECT ]"
    style_range(ws, "H6:K6", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["yellow"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    # Row 7 selector labels + Row 8 interactive dropdown pills
    ws["H7"], ws["I7"] = "PRIORITY ▼", "WHEN ▼"
    ws.merge_cells("J7:K7")
    ws["J7"] = "SUBJECT ▼"
    style_range(ws, "H7:K7", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    ws["H8"] = "All"
    ws["I8"] = "All Open"
    ws.merge_cells("J8:K8")
    ws["J8"] = "All"
    style_range(ws, "H8:K8", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["exub"]), font_name=HUD_FONT)

    add_dropdown(ws, "H8", inline_list(["All"] + PRIORITIES_LIST), "Filter Priority", "Pick All, High, Medium, or Low to filter the queue below.")
    add_dropdown(ws, "I8", inline_list(UPCOMING_WINDOWS), "Filter Time Window", "Pick All Open, Next 7/14/30 Days, or Overdue.")
    add_dropdown(ws, "J8", f"='Courses & Setup'!$C${COURSE_START}:$C${COURSE_END}", "Filter Subject", "Pick a Subject from [03] COURSES & SETUP, or type All / press Del for all.", allow_custom=True)

    # Row 9 queue headers + Rows 10..14 top 5 matching tasks
    for c_i, h_t in [(8, "DUE"), (9, "LEFT"), (10, "PRIORITY"), (11, "SUBJECT & ASSIGNMENT")]:
        ws.cell(row=9, column=c_i, value=h_t)
    style_range(ws, "H9:K9", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    for rank in range(1, 6):
        r = 9 + rank
        eng_ref = f"_Engine!$Q${rank+1}"
        bg_u = PALETTE["shoewax"] if rank % 2 == 1 else PALETTE["zebra_bg"]
        bot_u = PALETTE["thunder"] if rank == 5 else PALETTE["hairline"]

        ws.cell(
            row=r, column=8,
            value=f'=IF({eng_ref}="","—",IF(INDEX($G${DATA_START}:$G${DATA_END},{eng_ref}-{DATA_START-1})="","No Date",INDEX($G${DATA_START}:$G${DATA_END},{eng_ref}-{DATA_START-1})))',
        )
        ws.cell(
            row=r, column=9,
            value=f'=IF({eng_ref}="","—",INDEX($H${DATA_START}:$H${DATA_END},{eng_ref}-{DATA_START-1}))',
        )
        ws.cell(
            row=r, column=10,
            value=f'=IF({eng_ref}="","",IF(INDEX($J${DATA_START}:$J${DATA_END},{eng_ref}-{DATA_START-1})="","—",INDEX($J${DATA_START}:$J${DATA_END},{eng_ref}-{DATA_START-1})))',
        )
        ws.cell(
            row=r, column=11,
            value=(
                f'=IF({eng_ref}="","",IF(INDEX($D${DATA_START}:$D${DATA_END},{eng_ref}-{DATA_START-1})<>"",'
                f'INDEX($D${DATA_START}:$D${DATA_END},{eng_ref}-{DATA_START-1})&" · ",'
                f'IF(INDEX($C${DATA_START}:$C${DATA_END},{eng_ref}-{DATA_START-1})<>"",'
                f'INDEX($C${DATA_START}:$C${DATA_END},{eng_ref}-{DATA_START-1})&" · ",""))'
                f'&INDEX($E${DATA_START}:$E${DATA_END},{eng_ref}-{DATA_START-1}))'
            ),
        )

        style_range(ws, f"H{r}:H{r}", bg=bg_u, fg=PALETTE["dust"], sz=8,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=bot_u),
                    num_fmt="mmm dd", font_name=HUD_FONT)
        style_range(ws, f"I{r}:I{r}", bg=bg_u, fg=PALETTE["orange"], sz=8, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["hairline"], bot_c=bot_u),
                    num_fmt='0"d";-0"d";"TODAY";@', font_name=HUD_FONT)
        style_range(ws, f"J{r}:J{r}", bg=bg_u, fg=PALETTE["cloud"], sz=7.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["hairline"], bot_c=bot_u))
        style_range(ws, f"K{r}:K{r}", bg=bg_u, fg=PALETTE["cloud"], sz=8,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=bot_u))

        ws.conditional_formatting.add(f"H{r}", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
        ws.conditional_formatting.add(f"I{r}", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
        ws.conditional_formatting.add(f"J{r}", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(7.5, PALETTE["thunder"])))
        ws.conditional_formatting.add(f"I{r}", FormulaRule(formula=[f"AND(ISNUMBER(I{r}),I{r}<0)"], stopIfTrue=True, fill=fill(PALETTE["crimson"]), font=font(8, PALETTE["cloud"], bold=True, family=HUD_FONT)))
        ws.conditional_formatting.add(f"I{r}", FormulaRule(formula=[f'AND(ISNUMBER(I{r}),I{r}>=0,I{r}<=INDIRECT("\'Courses & Setup\'!$K$9"))'], stopIfTrue=True, fill=fill(PALETTE["orange"]), font=font(8, PALETTE["chaos"], bold=True, family=HUD_FONT)))
        for val, bg_c, fg_c in [
            ('"High"',   PALETTE["crimson"], PALETTE["cloud"]),
            ('"Medium"', PALETTE["orange"],  PALETTE["chaos"]),
            ('"Low"',    PALETTE["thunder"], PALETTE["cloud"]),
        ]:
            ws.conditional_formatting.add(f"J{r}", CellIsRule(operator="equal", formula=[val], fill=fill(bg_c), font=font(7.5, fg_c, bold=True)))

    # --------------------------------------------------------------------------
    # MAIN ASSIGNMENT TABLE (B15:K135 — 120 ROWS, 10 COLUMNS)
    # --------------------------------------------------------------------------
    ws.row_dimensions[15].height = 23
    table_headers = [
        (2, "DONE"), (3, "COURSE"), (4, "SUBJECT"), (5, "ASSIGNMENT"), (6, "TYPE"),
        (7, "DUE DATE"), (8, "DAYS LEFT"), (9, "STATUS"), (10, "PRIORITY"), (11, "NOTES"),
    ]
    hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]),
                     top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"]))
    for col_i, h_txt in table_headers:
        c = ws.cell(row=15, column=col_i, value=h_txt)
        c.fill = fill(PALETTE["elev_sub"])
        c.font = font(8, PALETTE["cloud"], bold=True, family=HUD_FONT)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = hdr_bdr

    ws.auto_filter.ref = f"B15:K{DATA_END}"

    for idx in range(DATA_START, DATA_END + 1):
        ws.row_dimensions[idx].height = 20
        is_even = (idx - DATA_START) % 2 == 0
        row_bg = PALETTE["shoewax"] if is_even else PALETTE["zebra_bg"]
        inp_bg = PALETTE["input_bg"] if is_even else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == DATA_END else PALETTE["hairline"]

        ws.cell(row=idx, column=2, value=None)
        ws.cell(
            row=idx, column=8,
            value=f'=IF(AND(C{idx}="",D{idx}="",E{idx}=""),"—",IF(OR({is_checked(f"B{idx}")},I{idx}="Completed"),"DONE",IF(G{idx}="","—",G{idx}-\'Courses & Setup\'!$K$8)))',
        )

        for col_i in range(2, 12):
            cell = ws.cell(row=idx, column=col_i)
            if col_i == 2:
                c_bg = PALETTE["chaos"]
            elif col_i == 8:
                c_bg = row_bg
            else:
                c_bg = inp_bg
            cell.fill = fill(c_bg)

            is_hud = col_i in (2, 3, 7, 8)
            is_bold = col_i in (2, 3, 4, 8, 9, 10)
            ah = "left" if col_i in (4, 5, 11) else "center"
            cell.font = font(8.5 if col_i not in (5, 11) else 9, PALETTE["cloud"], bold=is_bold,
                             family=HUD_FONT if is_hud else FONT_FAMILY)
            cell.alignment = Alignment(horizontal=ah, vertical="center", indent=1 if ah == "left" else 0)
            cell.border = row_border(
                left_c=PALETTE["thunder"] if col_i == 2 else (PALETTE["hairline"] if col_i == 8 else None),
                right_c=PALETTE["thunder"] if col_i == 11 else None,
                bot_c=bot_c,
            )

        ws.cell(row=idx, column=7).number_format = "yyyy-mm-dd"
        ws.cell(row=idx, column=8).number_format = '0"d";-0"d";"TODAY";@'

    apply_assignment_table_validations(ws, DATA_START, DATA_END)
    add_tip(ws, f"H{DATA_START}:H{DATA_END}", "Auto Days Left", "Updates automatically vs Today. Do not type here.")

    days_rng = f"H{DATA_START}:H{DATA_END}"
    ws.conditional_formatting.add(days_rng, CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8, PALETTE["thunder"], family=HUD_FONT)))
    ws.conditional_formatting.add(days_rng, CellIsRule(operator="equal", formula=['"DONE"'], stopIfTrue=True, fill=fill(PALETTE["shoewax"]), font=font(8, PALETTE["yellow"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add(days_rng, FormulaRule(formula=[f"AND(ISNUMBER(H{DATA_START}),H{DATA_START}<0)"], stopIfTrue=True, fill=fill(PALETTE["crimson"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add(days_rng, FormulaRule(formula=[f'AND(ISNUMBER(H{DATA_START}),H{DATA_START}>=0,H{DATA_START}<=INDIRECT("\'Courses & Setup\'!$K$9"))'], stopIfTrue=True, fill=fill(PALETTE["orange"]), font=font(8.5, PALETTE["chaos"], bold=True, family=HUD_FONT)))
    ws.conditional_formatting.add(days_rng, FormulaRule(formula=[f'AND(ISNUMBER(H{DATA_START}),H{DATA_START}>INDIRECT("\'Courses & Setup\'!$K$9"))'], stopIfTrue=True, fill=fill(PALETTE["elev_sub"]), font=font(8.5, PALETTE["dust"], bold=True, family=HUD_FONT)))

    done_fml = f'AND(OR($C{DATA_START}<>"",$D{DATA_START}<>"",$E{DATA_START}<>""),OR({is_checked(f"B{DATA_START}")},$I{DATA_START}="Completed"))'
    for rng in [f"C{DATA_START}:G{DATA_END}", f"J{DATA_START}:K{DATA_END}"]:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[done_fml], stopIfTrue=True, font=font(8.5, PALETTE["dull"], strike=True)))

    ftr_r = DATA_END + 1
    ws.row_dimensions[ftr_r].height = 20
    ws.merge_cells(f"B{ftr_r}:I{ftr_r}")
    ws[f"B{ftr_r}"] = '="TOTAL: "&_Engine!L2&"   •   OPEN: "&_Engine!L5&"   •   DONE: "&_Engine!L3&"   •   HIGH PRIO: "&_Engine!L7&"   •   OVERDUE: "&_Engine!L4'
    ws.merge_cells(f"J{ftr_r}:K{ftr_r}")
    ws[f"J{ftr_r}"] = '=REPT("■",ROUND(IFERROR(_Engine!L3/_Engine!L2,0)*10,0))&REPT("□",10-ROUND(IFERROR(_Engine!L3/_Engine!L2,0)*10,0))'
    style_range(ws, f"B{ftr_r}:I{ftr_r}", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1),
                border=row_border(left_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, f"J{ftr_r}:K{ftr_r}", bg=PALETTE["shoewax"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(right_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)

    add_footer_guide(ws, ftr_r + 1, 2, 11,
                     "[GUIDE]  CLICK ANY CELL FOR ▼ DROPDOWN   •   FORMULAS & CHARTS LOCKED SAFE   •   DONE = ✓ / 1 / x")
    protect_sheet(
        ws,
        unlocked_ranges=("H8:K8", f"B{DATA_START}:G{DATA_END}", f"I{DATA_START}:K{DATA_END}"),
        allow_filter=True,
    )


# ==============================================================================
# TAB 2: [02] CALENDAR — IDENTICAL 144.0 WIDTH (B:N)
# ==============================================================================
def build_calendar_tab(wb, nav_spans):
    ws = wb.create_sheet("Upcoming & Calendar")
    configure_page(ws, landscape=True, fit_height=1)
    paint_canvas(ws, 35, 15)

    col_widths = {
        "A": 2.0,
        "B": 12.0, "C": 12.0, "D": 12.0, "E": 12.0, "F": 12.0, "G": 12.0, "H": 12.0,
        "I": 2.0,
        "J": 8.5,   # DUE
        "K": 11.5,  # SUBJECT
        "L": 17.5,  # ASSIGNMENT
        "M": 10.5,  # STATUS / PRIO
        "N": 6.0,   # LEFT
        "O": 2.0,
    }
    for c_let, w in col_widths.items():
        ws.column_dimensions[c_let].width = w

    add_nav_bar(ws, "Upcoming & Calendar", nav_spans)
    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 14, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B4:N4")
    ws["B4"] = "HORIZON ACADEMIC  //  AUTOMATED ASSIGNMENT CALENDAR"
    style_range(ws, "B4:N4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)

    today_dt = datetime.date.today()
    ws.row_dimensions[5].height = 22
    ws["B5"] = "MONTH:"
    ws["C5"] = today_dt.strftime("%B")
    ws["D5"] = "YEAR:"
    ws["E5"] = today_dt.year
    ws["F5"] = "DUE MONTH:"
    cal_m_start = 'DATE(VALUE($E$5),MATCH($C$5,_Engine!$AC$2:$AC$13,0),1)'
    ws["G5"] = f'=COUNTIFS(\'Assignment Tracker\'!$G${DATA_START}:$G${DATA_END},">="&{cal_m_start},\'Assignment Tracker\'!$G${DATA_START}:$G${DATA_END},"<"&EDATE({cal_m_start},1))'
    ws["H5"] = f'=SUMPRODUCT(--(\'Assignment Tracker\'!$G${DATA_START}:$G${DATA_END}>={cal_m_start}),--(\'Assignment Tracker\'!$G${DATA_START}:$G${DATA_END}<EDATE({cal_m_start},1)),--(_Engine!$B${DATA_START}:$B${DATA_END}=1))&" Done"'

    style_range(ws, "B5:B5", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=8, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "C5:C5", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), font_name=HUD_FONT)
    style_range(ws, "D5:D5", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=8, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "E5:E5", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["exub"]), num_fmt="0", font_name=HUD_FONT)
    style_range(ws, "F5:F5", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, "G5:G5", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), num_fmt='0" Tasks"', font_name=HUD_FONT)
    style_range(ws, "H5:H5", bg=PALETTE["shoewax"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    add_dropdown(ws, "C5", inline_list(MONTHS_LIST), "Select Month", "Pick any month to view on the calendar.")
    add_dropdown(ws, "E5", inline_list(YEARS_LIST), "Select Year", "Pick any year to view on the calendar.", allow_custom=True)

    ws.row_dimensions[6].height = 8
    ws.row_dimensions[7].height = 22
    for idx, d_name in enumerate(["SUN", "MON", "TUE", "WED", "THU", "FRI", "SAT"], start=2):
        ws.cell(row=7, column=idx, value=d_name)
    style_range(ws, "B7:H7", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]),
                              top=side(PALETTE["exub"], "medium"), bottom=side(PALETTE["thunder"])),
                font_name=HUD_FONT)

    m_start = 'DATE(VALUE($E$5),MATCH($C$5,_Engine!$AC$2:$AC$13,0),1)'
    cal_origin = f'({m_start}-WEEKDAY({m_start})+1)'
    at_crs = f"'Assignment Tracker'!$C${DATA_START}:$C${DATA_END}"
    at_sub = f"'Assignment Tracker'!$D${DATA_START}:$D${DATA_END}"
    at_nam = f"'Assignment Tracker'!$E${DATA_START}:$E${DATA_END}"
    eng_done = f"_Engine!$B${DATA_START}:$B${DATA_END}"
    eng_g = f"_Engine!$G${DATA_START}:$G${DATA_END}"
    eng_i = f"_Engine!$I${DATA_START}:$I${DATA_END}"
    ref_today = "'Courses & Setup'!$K$8"

    def slot_formula(d_ref, slot_num):
        m = f'MATCH({d_ref}&"_{slot_num}",{eng_i},0)'
        prefix = f'IF(INDEX({eng_done},{m})=1,"✓ ","")'
        tag = f'IF(INDEX({at_sub},{m})<>"",INDEX({at_sub},{m}),INDEX({at_crs},{m}))'
        label = f'IF({tag}="",INDEX({at_nam},{m}),{tag}&": "&INDEX({at_nam},{m}))'
        return f'=IFERROR({prefix}&{label},"")'

    for wk in range(6):
        r_date = 8 + wk * 4
        r_ev1, r_ev2, r_ev3 = r_date + 1, r_date + 2, r_date + 3
        ws.row_dimensions[r_date].height = 16
        ws.row_dimensions[r_ev1].height = 20
        ws.row_dimensions[r_ev2].height = 20
        ws.row_dimensions[r_ev3].height = 20

        for dow in range(7):
            col_i = 2 + dow
            col_l = get_column_letter(col_i)
            offset = wk * 7 + dow
            d_ref = f"{col_l}${r_date}"

            c_dt = ws.cell(row=r_date, column=col_i, value=f"={cal_origin}+{offset}")
            c_dt.font = font(8.5, PALETTE["dust"], bold=True, family=HUD_FONT)
            c_dt.alignment = Alignment(horizontal="right", vertical="center")
            c_dt.number_format = "d"
            c_dt.fill = fill(PALETTE["elev_sub"])
            c_dt.border = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), top=side(PALETTE["thunder"]))

            for r_ev, slot_n in ((r_ev1, 1), (r_ev2, 2)):
                c_ev = ws.cell(row=r_ev, column=col_i, value=slot_formula(d_ref, slot_n))
                c_ev.font = font(7, PALETTE["cloud"])
                c_ev.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                c_ev.fill = fill(PALETTE["shoewax"])
                c_ev.border = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]))

            m3 = f'MATCH({d_ref}&"_3",{eng_i},0)'
            tag3 = f'IF(INDEX({at_sub},{m3})<>"",INDEX({at_sub},{m3}),INDEX({at_crs},{m3}))'
            ev3_fml = (
                f'=IFERROR(IF(COUNTIF({eng_g},{d_ref})>3,'
                f'"+"&(COUNTIF({eng_g},{d_ref})-2)&" more due",'
                f'IF(INDEX({eng_done},{m3})=1,"✓ ","")&'
                f'IF({tag3}="",INDEX({at_nam},{m3}),{tag3}&": "&INDEX({at_nam},{m3}))),"")'
            )
            c_e3 = ws.cell(row=r_ev3, column=col_i, value=ev3_fml)
            c_e3.font = font(7, PALETTE["orange"])
            c_e3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            c_e3.fill = fill(PALETTE["shoewax"])
            c_e3.border = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]), bottom=side(PALETTE["thunder"]))

            ws.conditional_formatting.add(
                f"{col_l}{r_date}",
                FormulaRule(formula=[f'{col_l}{r_date}=INDIRECT("\'Courses & Setup\'!$K$8")'],
                            fill=fill(PALETTE["exub"]), font=font(8.5, PALETTE["cloud"], bold=True, family=HUD_FONT)),
            )
            ws.conditional_formatting.add(
                f"{col_l}{r_date}",
                FormulaRule(formula=[f"MONTH({col_l}{r_date})<>MONTH($E$16)"],
                            fill=fill(PALETTE["grid_bg"]), font=font(8, PALETTE["dull"], family=HUD_FONT)),
            )
            for r_ev, open_bg, open_fg in (
                (r_ev1, PALETTE["choc"], PALETTE["yellow"]),
                (r_ev2, PALETTE["root"], PALETTE["orange"]),
                (r_ev3, PALETTE["root"], PALETTE["orange"]),
            ):
                ws.conditional_formatting.add(
                    f"{col_l}{r_ev}",
                    FormulaRule(formula=[f'LEFT({col_l}{r_ev},1)="✓"'], stopIfTrue=True,
                                fill=fill(PALETTE["elev_sub"]), font=font(7, PALETTE["spanish"], strike=True)),
                )
                ws.conditional_formatting.add(
                    f"{col_l}{r_ev}",
                    FormulaRule(formula=[f'{col_l}{r_ev}<>""'],
                                fill=fill(open_bg), font=font(7, open_fg, bold=True)),
                )

    # Right Panel: Filtered Deadlines Queue (J7:N31)
    make_card_box(ws, 7, 10, 31, 14, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells("J5:N5")
    ws["J5"] = "FILTERED DEADLINES (SYNCED WITH [01])"
    style_range(ws, "J5:N5", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["thunder"]),
                font_name=HUD_FONT)

    for c_i, h_t in [(10, "DUE"), (11, "SUBJECT"), (12, "ASSIGNMENT"), (13, "PRIO"), (14, "LEFT")]:
        ws.cell(row=7, column=c_i, value=h_t)
    style_range(ws, "J7:N7", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]),
                              top=side(PALETTE["orange"], "medium"), bottom=side(PALETTE["thunder"])),
                font_name=HUD_FONT)

    for rank in range(1, 12):
        r_top = 8 + (rank - 1) * 2
        r_bot = r_top + 1
        eng_ref = f"_Engine!$Q${rank+1}"
        bg_t = PALETTE["shoewax"] if rank % 2 == 1 else PALETTE["zebra_bg"]

        for col_i in range(10, 15):
            ws.merge_cells(start_row=r_top, start_column=col_i, end_row=r_bot, end_column=col_i)

        ws.cell(
            row=r_top, column=10,
            value=f'=IF({eng_ref}="","—",IF(INDEX(\'Assignment Tracker\'!$G${DATA_START}:$G${DATA_END},{eng_ref}-{DATA_START-1})="","No Date",INDEX(\'Assignment Tracker\'!$G${DATA_START}:$G${DATA_END},{eng_ref}-{DATA_START-1})))',
        )
        ws.cell(
            row=r_top, column=11,
            value=(
                f'=IF({eng_ref}="","",IF(INDEX(\'Assignment Tracker\'!$D${DATA_START}:$D${DATA_END},{eng_ref}-{DATA_START-1})<>"",'
                f'INDEX(\'Assignment Tracker\'!$D${DATA_START}:$D${DATA_END},{eng_ref}-{DATA_START-1}),'
                f'INDEX(\'Assignment Tracker\'!$C${DATA_START}:$C${DATA_END},{eng_ref}-{DATA_START-1})))'
            ),
        )
        ws.cell(row=r_top, column=12, value=f'=IF({eng_ref}="","",INDEX(\'Assignment Tracker\'!$E${DATA_START}:$E${DATA_END},{eng_ref}-{DATA_START-1}))')
        ws.cell(row=r_top, column=13, value=f'=IF({eng_ref}="","",IF(INDEX(\'Assignment Tracker\'!$J${DATA_START}:$J${DATA_END},{eng_ref}-{DATA_START-1})="","—",INDEX(\'Assignment Tracker\'!$J${DATA_START}:$J${DATA_END},{eng_ref}-{DATA_START-1})))')
        ws.cell(row=r_top, column=14, value=f'=IF({eng_ref}="","—",INDEX(\'Assignment Tracker\'!$H${DATA_START}:$H${DATA_END},{eng_ref}-{DATA_START-1}))')

        style_range(ws, f"J{r_top}:J{r_bot}", bg=bg_t, fg=PALETTE["dust"], sz=7.5,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"]), num_fmt="mmm dd", font_name=HUD_FONT)
        style_range(ws, f"K{r_top}:K{r_bot}", bg=bg_t, fg=PALETTE["cloud"], sz=7.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center", wrap_text=True),
                    border=row_border(right_c=PALETTE["hairline"]))
        style_range(ws, f"L{r_top}:L{r_bot}", bg=bg_t, fg=PALETTE["cloud"], sz=8,
                    align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True),
                    border=row_border(right_c=PALETTE["hairline"]))
        style_range(ws, f"M{r_top}:M{r_bot}", bg=bg_t, fg=PALETTE["spanish"], sz=7.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["hairline"]))
        style_range(ws, f"N{r_top}:N{r_bot}", bg=bg_t, fg=PALETTE["orange"], sz=8, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["thunder"]), num_fmt='0"d";-0"d";"TODAY";@', font_name=HUD_FONT)
        ws.conditional_formatting.add(f"J{r_top}", CellIsRule(operator="equal", formula=['"—"'], font=font(7.5, PALETTE["thunder"], family=HUD_FONT)))
        ws.conditional_formatting.add(f"M{r_top}", CellIsRule(operator="equal", formula=['"—"'], font=font(7.5, PALETTE["thunder"])))
        ws.conditional_formatting.add(f"N{r_top}", CellIsRule(operator="equal", formula=['"—"'], font=font(7.5, PALETTE["thunder"], family=HUD_FONT)))
        for val, bg_c, fg_c in [
            ('"High"',   PALETTE["crimson"], PALETTE["cloud"]),
            ('"Medium"', PALETTE["orange"],  PALETTE["chaos"]),
            ('"Low"',    PALETTE["thunder"], PALETTE["cloud"]),
        ]:
            ws.conditional_formatting.add(f"M{r_top}", CellIsRule(operator="equal", formula=[val], fill=fill(bg_c), font=font(7.5, fg_c, bold=True)))

    ws.merge_cells("J30:N31")
    ws["J30"] = "Follows your Priority, When & Subject selectors on [01] ASSIGNMENTS."
    style_range(ws, "J30:N31", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, italic=True,
                align=Alignment(horizontal="center", vertical="center", wrap_text=True),
                border=box_border(PALETTE["thunder"]))

    ws.row_dimensions[32].height = 18
    ws.merge_cells("B32:H32")
    ws["B32"] = "EMBER = TODAY   •   GOLD/ORANGE = OPEN   •   ✓ STRIKE = DONE   •   DIM = OTHER MONTH"
    style_range(ws, "B32:H32", bg=PALETTE["shoewax"], fg=PALETTE["spanish"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    add_footer_guide(ws, 34, 2, 14,
                     "[GUIDE]  PICK MONTH & YEAR IN C5/E5 (ALL OTHER CELLS LOCKED SAFE)   •   UP TO 3 ITEMS SHOW PER DAY")
    protect_sheet(ws, unlocked_ranges=("C5:C5", "E5:E5"), allow_filter=False)


# ==============================================================================
# TAB 3: [03] COURSES & SETUP — IDENTICAL 144.0 WIDTH (B:K)
# ==============================================================================
def build_courses_setup_tab(wb, nav_spans):
    ws = wb.create_sheet("Courses & Setup")
    configure_page(ws, landscape=True, fit_height=1)
    paint_canvas(ws, 42, 12)

    col_widths = {
        "A": 2.0,
        "B": 12.0,  # Course
        "C": 23.0,  # Subject Name
        "D": 16.0,  # Instructor / Room
        "E": 8.0,   # Tasks
        "F": 13.5,  # Done / Types
        "G": 13.0,  # Open / Statuses
        "H": 12.0,  # Done % / Priority
        "I": 2.0,   # Gutter
        "J": 21.5,  # Settings & Guide labels
        "K": 19.0,  # Settings & Guide values
        "L": 2.0,
    }
    for c_let, w in col_widths.items():
        ws.column_dimensions[c_let].width = w

    add_nav_bar(ws, "Courses & Setup", nav_spans)
    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("B4:K4")
    ws["B4"] = "HORIZON ACADEMIC  //  COURSES, SUBJECT NAMES, CUSTOM LISTS & GUIDE"
    style_range(ws, "B4:K4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10.5, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.row_dimensions[5].height = 7

    ws.row_dimensions[6].height = 22
    ws.merge_cells("B6:H6")
    ws["B6"] = "[01] MY COURSES & SUBJECTS  //  ENTER COURSE & SUBJECT NAME (POPULATES DROPDOWNS)"
    style_range(ws, "B6:H6", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    ws.row_dimensions[7].height = 21
    for c_i, h_t in [(2, "COURSE"), (3, "SUBJECT NAME"), (4, "INSTRUCTOR / ROOM"),
                     (5, "TASKS"), (6, "DONE"), (7, "OPEN"), (8, "DONE %")]:
        ws.cell(row=7, column=c_i, value=h_t)
    style_range(ws, "B7:H7", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["thunder"]), font_name=HUD_FONT)

    at_crs = f"'Assignment Tracker'!$C${DATA_START}:$C${DATA_END}"
    at_sub = f"'Assignment Tracker'!$D${DATA_START}:$D${DATA_END}"
    eng_done = f"_Engine!$B${DATA_START}:$B${DATA_END}"

    for r in range(COURSE_START, COURSE_END + 1):
        ws.row_dimensions[r].height = 19
        is_even = (r - COURSE_START) % 2 == 0
        row_bg = PALETTE["shoewax"] if is_even else PALETTE["zebra_bg"]
        inp_bg = PALETTE["input_bg"] if is_even else PALETTE["zebra_bg"]

        ws.cell(
            row=r, column=5,
            value=f'=IF(AND(B{r}="",C{r}=""),"—",IF(C{r}<>"",COUNTIF({at_sub},C{r}),COUNTIF({at_crs},B{r})))',
        )
        ws.cell(
            row=r, column=6,
            value=f'=IF(AND(B{r}="",C{r}=""),"—",IF(C{r}<>"",SUMPRODUCT(--({at_sub}=C{r}),--({eng_done}=1)),SUMPRODUCT(--({at_crs}=B{r}),--({eng_done}=1))))',
        )
        ws.cell(row=r, column=7, value=f'=IF(AND(B{r}="",C{r}=""),"—",E{r}-F{r})')
        ws.cell(row=r, column=8, value=f'=IF(AND(B{r}="",C{r}=""),"—",IF(E{r}=0,0,F{r}/E{r}))')

        for c in range(2, 9):
            cell = ws.cell(row=r, column=c)
            is_inp = c <= 4
            cell.fill = fill(inp_bg if is_inp else row_bg)
            is_hud = c in (2, 5, 6, 7, 8)
            ah = "left" if c in (3, 4) else "center"
            cell.font = font(8.5 if is_hud else 9, PALETTE["cloud"], bold=(c in (2, 6, 7, 8)),
                             family=HUD_FONT if is_hud else FONT_FAMILY)
            cell.alignment = Alignment(horizontal=ah, vertical="center", indent=1 if ah == "left" else 0)
            cell.border = row_border(
                left_c=PALETTE["thunder"] if c == 2 else (PALETTE["hairline"] if c == 5 else None),
                right_c=PALETTE["thunder"] if c == 8 else None,
                bot_c=PALETTE["hairline"],
            )

        for c_num in (5, 6, 7):
            ws.cell(row=r, column=c_num).number_format = "0"
        ws.cell(row=r, column=8).number_format = "0%"

    tot_r = COURSE_END + 1
    ws.row_dimensions[tot_r].height = 20
    ws.merge_cells(f"B{tot_r}:D{tot_r}")
    ws[f"B{tot_r}"] = f'="ALL SUBJECTS ("&SUMPRODUCT(--((B{COURSE_START}:B{COURSE_END}<>"")+(C{COURSE_START}:C{COURSE_END}<>"")>0))&" ACTIVE)"'
    ws[f"E{tot_r}"] = f"=SUM(E{COURSE_START}:E{COURSE_END})"
    ws[f"F{tot_r}"] = f"=SUM(F{COURSE_START}:F{COURSE_END})"
    ws[f"G{tot_r}"] = f"=SUM(G{COURSE_START}:G{COURSE_END})"
    ws[f"H{tot_r}"] = f"=IFERROR(F{tot_r}/E{tot_r},0)"
    style_range(ws, f"B{tot_r}:D{tot_r}", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=8, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1),
                border=row_border(left_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), font_name=HUD_FONT)
    style_range(ws, f"E{tot_r}:G{tot_r}", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), num_fmt="0", font_name=HUD_FONT)
    style_range(ws, f"H{tot_r}:H{tot_r}", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(right_c=PALETTE["thunder"], top_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]), num_fmt="0%", font_name=HUD_FONT)

    ws.conditional_formatting.add(f"E{COURSE_START}:H{COURSE_END}", CellIsRule(operator="equal", formula=['"—"'], stopIfTrue=True, font=font(8.5, PALETTE["thunder"], family=HUD_FONT)))
    add_percent_tier_cf(ws, f"H{COURSE_START}:H{COURSE_END}", 8.5)
    add_tip(ws, f"B{COURSE_START}:B{COURSE_END}", "Course", "Enter a Course code/program (e.g. BCA or CS 101). Populates the Course dropdown on [01] ASSIGNMENTS.")
    add_tip(ws, f"C{COURSE_START}:C{COURSE_END}", "Subject Name", "Enter the Subject Name (e.g. Data Structures). Populates the Subject dropdowns on [01] ASSIGNMENTS.")

    ws.row_dimensions[25].height = 8
    for r in range(26, 40):
        ws.row_dimensions[r].height = 18.5

    make_card_box(ws, 26, 2, 39, 5, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells("B26:E26")
    ws["B26"] = "COMPLETION % BY SUBJECT"
    style_range(ws, "B26:E26", bg=PALETTE["elev_sub"], fg=PALETTE["cloud"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)
    c_chart = BarChart()
    c_chart.type = "bar"
    c_chart.add_data(Reference(ws, min_col=8, min_row=7, max_row=COURSE_START + 11), titles_from_data=True)
    c_chart.set_categories(Reference(ws, min_col=3, min_row=COURSE_START, max_row=COURSE_START + 11))
    c_chart.y_axis.scaling.min = 0.0
    c_chart.y_axis.scaling.max = 1.0
    c_chart.y_axis.number_format = "0%"
    c_chart.series[0].graphicalProperties.solidFill = PALETTE["exub"]
    style_chart_mono(c_chart, title_text=None, show_legend=False)
    anchor_chart(ws, c_chart, 2, 27, 5, 39)

    make_card_box(ws, 26, 6, 39, 8, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["yellow"])
    ws.merge_cells("F26:H26")
    ws["F26"] = "[02] DROPDOWN LISTS (EDITABLE)"
    style_range(ws, "F26:H26", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["yellow"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    ws["F27"], ws["G27"], ws["H27"] = "TYPES", "STATUSES", "PRIORITY"
    style_range(ws, "F27:H27", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    for idx in range(10):
        r = 28 + idx
        bg_l = PALETTE["input_bg"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        ws.cell(row=r, column=6, value=TYPES_LIST[idx])
        if idx < len(STATUSES_LIST):
            ws.cell(row=r, column=7, value=STATUSES_LIST[idx])
        if idx < len(PRIORITIES_LIST):
            ws.cell(row=r, column=8, value=PRIORITIES_LIST[idx])
        style_range(ws, f"F{r}:F{r}", bg=bg_l, fg=PALETTE["cloud"], sz=8.5,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]))
        style_range(ws, f"G{r}:G{r}", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8.5,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["hairline"], bot_c=PALETTE["hairline"]))
        style_range(ws, f"H{r}:H{r}", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8.5,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]))

    ws.merge_cells("F38:H39")
    ws["F38"] = "Edit TYPES above anytime. Also type custom Courses/Subjects right in [01]."
    style_range(ws, "F38:H39", bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, italic=True,
                align=Alignment(horizontal="center", vertical="center", wrap_text=True),
                border=box_border(PALETTE["thunder"]))

    make_card_box(ws, 6, 10, 9, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["exub"])
    ws.merge_cells("J6:K6")
    ws["J6"] = "[03] DATE SETTINGS"
    style_range(ws, "J6:K6", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["exub"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    ws["J7"], ws["K7"] = "SETTING", "VALUE"
    style_range(ws, "J7:K7", bg=PALETTE["elev_sub"], fg=PALETTE["dust"], sz=7.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"), border=box_border(PALETTE["hairline"]), font_name=HUD_FONT)

    ws["J8"], ws["K8"] = "Today's Date", "=TODAY()"
    ws["J9"], ws["K9"] = "Due Soon Alert", 7
    add_date_picker(ws, "K8", "Today's Date", "Auto-defaults to TODAY(). Type a date (YYYY-MM-DD) to preview another day.")
    style_range(ws, "J8:J8", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8.5,
                align=Alignment(horizontal="left", vertical="center", indent=1),
                border=row_border(left_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]))
    style_range(ws, "K8:K8", bg=PALETTE["input_bg"], fg=PALETTE["orange"], sz=9, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["hairline"], right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]),
                num_fmt="yyyy-mm-dd", font_name=HUD_FONT)
    style_range(ws, "J9:J9", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8.5,
                align=Alignment(horizontal="left", vertical="center", indent=1),
                border=row_border(left_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]))
    style_range(ws, "K9:K9", bg=PALETTE["input_bg"], fg=PALETTE["cloud"], sz=9, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["hairline"], right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]),
                num_fmt='0" days"', font_name=HUD_FONT)

    make_card_box(ws, 11, 10, 26, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["orange"])
    ws.merge_cells("J11:K11")
    ws["J11"] = "[04] QUICK START GUIDE"
    style_range(ws, "J11:K11", bg=PALETTE["elev_sub"], fg=PALETTE["orange"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["orange"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    guide_steps = [
        ("1. LOG AN ASSIGNMENT", "On [01] ASSIGNMENTS, click any cell to pick Course, Subject, Type, Status, or Priority."),
        ("2. QUICK QUEUE",       "Use PRIORITY, WHEN & SUBJECT dropdowns at the top-right to focus on High-prio or urgent work."),
        ("3. MARK COMPLETE",     "In DONE, pick ✓ or type 1 or x. Days Left switches to DONE and updates all charts."),
        ("4. CHECK CALENDAR",    "Open [02] CALENDAR anytime to see up to 3 deadlines per day and finished checkmarks."),
        ("5. SEMESTER ROLLOVER", "Copy (Ctrl+C) finished B:K rows from [01], Paste Values into [04] ARCHIVE, then press Del in [01]."),
    ]
    r_g = 12
    for ttl, body in guide_steps:
        ws.merge_cells(start_row=r_g, start_column=10, end_row=r_g, end_column=11)
        ws.cell(row=r_g, column=10, value=ttl)
        style_range(ws, f"J{r_g}:K{r_g}", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8, bold=True,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["hairline"]),
                    font_name=HUD_FONT)
        r_g += 1
        ws.merge_cells(start_row=r_g, start_column=10, end_row=r_g + 1, end_column=11)
        ws.cell(row=r_g, column=10, value=body)
        is_last = (r_g + 1) >= 26
        style_range(ws, f"J{r_g}:K{r_g+1}", bg=PALETTE["shoewax"], fg=PALETTE["dust"], sz=8,
                    align=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"],
                                      bot_c=PALETTE["thunder"] if is_last else PALETTE["hairline"]))
        r_g += 2

    make_card_box(ws, 28, 10, 39, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["yellow"])
    ws.merge_cells("J28:K28")
    ws["J28"] = "[05] SHORTCUTS & TIPS"
    style_range(ws, "J28:K28", bg=PALETTE["elev_sub"], fg=PALETTE["yellow"], sz=8.5, bold=True,
                align=Alignment(horizontal="center", vertical="center"),
                border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=PALETTE["yellow"], bot_c=PALETTE["hairline"]),
                font_name=HUD_FONT)

    shortcuts = [
        ("Ctrl + ;",         "Insert Today's Date"),
        ("1  or  x  or  ✓",  "Mark Assignment Done"),
        ("Delete",           "Clear Done Checkbox"),
        ("Alt + Down",       "Open Cell Dropdown"),
        ("Row 15 ▼",         "Filter / Sort Any Column"),
        ("B:K Copy/Paste",   "Paste Values to [04], Del [01]"),
    ]
    for idx, (k_txt, v_txt) in enumerate(shortcuts):
        r1 = 29 + idx * 2
        if idx < 4:
            r2 = r1 + 1
            ws.merge_cells(f"J{r1}:J{r2}")
            ws.merge_cells(f"K{r1}:K{r2}")
        elif idx == 4:
            r1, r2 = 37, 37
        else:
            r1, r2 = 38, 39
            ws.merge_cells(f"J{r1}:J{r2}")
            ws.merge_cells(f"K{r1}:K{r2}")
        ws.cell(row=r1, column=10, value=k_txt)
        ws.cell(row=r1, column=11, value=v_txt)
        bot_s = PALETTE["thunder"] if r2 == 39 else PALETTE["hairline"]
        bg_s = PALETTE["shoewax"] if idx % 2 == 0 else PALETTE["zebra_bg"]
        style_range(ws, f"J{r1}:J{r2}", bg=bg_s, fg=PALETTE["orange"], sz=8, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["hairline"], bot_c=bot_s),
                    font_name=HUD_FONT)
        style_range(ws, f"K{r1}:K{r2}", bg=bg_s, fg=PALETTE["dust"], sz=8,
                    align=Alignment(horizontal="left", vertical="center", indent=1),
                    border=row_border(right_c=PALETTE["thunder"], bot_c=bot_s))

    add_footer_guide(ws, 41, 2, 11,
                     "[GUIDE]  FORMULAS & FIXED LISTS LOCKED SAFE   •   EDIT COURSES/SUBJECTS (B8:D23), TYPES (F28:F37) & SETTINGS (K8:K9)")
    protect_sheet(
        ws,
        unlocked_ranges=(f"B{COURSE_START}:D{COURSE_END}", "F28:F37", "K8:K9"),
        allow_filter=False,
    )


# ==============================================================================
# TAB 4: [04] ARCHIVE — IDENTICAL 144.0 WIDTH + FULL DROPDOWNS & BADGES
# ==============================================================================
def build_archive_tab(wb, nav_spans):
    ws = wb.create_sheet("Archive")
    configure_page(ws, landscape=True, fit_height=0)
    ws.print_title_rows = "9:9"
    paint_canvas(ws, ARCHIVE_END + 3, 12)

    col_widths = {
        "A": 2.0,
        "B": 7.5,    # DONE
        "C": 11.0,   # COURSE
        "D": 16.5,   # SUBJECT
        "E": 24.5,   # ASSIGNMENT
        "F": 10.5,   # TYPE
        "G": 11.5,   # DUE DATE
        "H": 10.5,   # TERM / NOTE
        "I": 13.0,   # STATUS
        "J": 10.5,   # PRIORITY
        "K": 24.5,   # NOTES
        "L": 2.0,
    }
    for c_let, w in col_widths.items():
        ws.column_dimensions[c_let].width = w

    add_nav_bar(ws, "Archive", nav_spans)
    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 24
    make_card_box(ws, 4, 2, 4, 11, bg=PALETTE["shoewax"], border_color=PALETTE["thunder"], top_accent=PALETTE["thunder"])
    ws.merge_cells("B4:K4")
    ws["B4"] = "HORIZON ACADEMIC  //  COMPLETED SEMESTER ARCHIVE (PASTE B:K ROWS FROM [01] ASSIGNMENTS)"
    style_range(ws, "B4:K4", bg=PALETTE["shoewax"], fg=PALETTE["cloud"], sz=10, bold=True,
                align=Alignment(horizontal="left", vertical="center", indent=1), font_name=HUD_FONT)
    ws.row_dimensions[5].height = 7

    ws.row_dimensions[6].height = 18
    ws.row_dimensions[7].height = 24
    ws.row_dimensions[8].height = 7

    arch_kpis = [
        (2, 4, "ARCHIVED TASKS",  f'=SUMPRODUCT(--((C{ARCHIVE_START}:C{ARCHIVE_END}<>"")+(D{ARCHIVE_START}:D{ARCHIVE_END}<>"")+(E{ARCHIVE_START}:E{ARCHIVE_END}<>"")>0))', "0", PALETTE["cloud"], PALETTE["exub"]),
        (5, 6, "COMPLETED",       f'=SUMPRODUCT(--((B{ARCHIVE_START}:B{ARCHIVE_END}="✓")+(I{ARCHIVE_START}:I{ARCHIVE_END}="Completed")>0))', "0", PALETTE["yellow"], PALETTE["yellow"]),
        (7, 8, "EARLIEST DATE",   f'=IFERROR(IF(COUNT(G{ARCHIVE_START}:G{ARCHIVE_END})=0,"—",MIN(G{ARCHIVE_START}:G{ARCHIVE_END})),"—")', "yyyy-mm-dd", PALETTE["dust"], PALETTE["thunder"]),
        (9, 11, "LATEST DATE",    f'=IFERROR(IF(COUNT(G{ARCHIVE_START}:G{ARCHIVE_END})=0,"—",MAX(G{ARCHIVE_START}:G{ARCHIVE_END})),"—")', "yyyy-mm-dd", PALETTE["orange"], PALETTE["orange"]),
    ]
    for c1, c2, lbl, val, fmt, val_fg, acc_c in arch_kpis:
        ws.merge_cells(start_row=6, start_column=c1, end_row=6, end_column=c2)
        ws.merge_cells(start_row=7, start_column=c1, end_row=7, end_column=c2)
        ws.cell(row=6, column=c1, value=lbl)
        ws.cell(row=7, column=c1, value=val)
        r_hdr = f"{get_column_letter(c1)}6:{get_column_letter(c2)}6"
        r_val = f"{get_column_letter(c1)}7:{get_column_letter(c2)}7"
        style_range(ws, r_hdr, bg=PALETTE["elev_sub"], fg=PALETTE["spanish"], sz=7.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], top_c=acc_c, bot_c=PALETTE["hairline"]),
                    font_name=HUD_FONT)
        style_range(ws, r_val, bg=PALETTE["shoewax"], fg=val_fg, sz=11.5, bold=True,
                    align=Alignment(horizontal="center", vertical="center"),
                    border=row_border(left_c=PALETTE["thunder"], right_c=PALETTE["thunder"], bot_c=PALETTE["thunder"]),
                    num_fmt=fmt, font_name=HUD_FONT)

    ws.row_dimensions[9].height = 23
    a_headers = [
        (2, "DONE"), (3, "COURSE"), (4, "SUBJECT"), (5, "ASSIGNMENT"), (6, "TYPE"),
        (7, "DUE DATE"), (8, "TERM / NOTE"), (9, "STATUS"), (10, "PRIORITY"), (11, "NOTES"),
    ]
    hdr_bdr = Border(left=side(PALETTE["thunder"]), right=side(PALETTE["thunder"]),
                     top=side(PALETTE["thunder"], "medium"), bottom=side(PALETTE["thunder"]))
    for col_i, h_txt in a_headers:
        c = ws.cell(row=9, column=col_i, value=h_txt)
        c.fill = fill(PALETTE["elev_sub"])
        c.font = font(8, PALETTE["dust"], bold=True, family=HUD_FONT)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = hdr_bdr

    ws.auto_filter.ref = f"B9:K{ARCHIVE_END}"

    for idx in range(ARCHIVE_START, ARCHIVE_END + 1):
        ws.row_dimensions[idx].height = 20
        is_even = (idx - ARCHIVE_START) % 2 == 0
        inp_bg = PALETTE["input_bg"] if is_even else PALETTE["zebra_bg"]
        bot_c = PALETTE["thunder"] if idx == ARCHIVE_END else PALETTE["hairline"]

        for col_i in range(2, 12):
            cell = ws.cell(row=idx, column=col_i)
            cell.fill = fill(PALETTE["chaos"] if col_i == 2 else inp_bg)
            is_hud = col_i in (2, 3, 7, 8)
            ah = "left" if col_i in (4, 5, 11) else "center"
            cell.font = font(8.5 if col_i not in (5, 11) else 9, PALETTE["dust"],
                             bold=(col_i in (2, 3, 4)), family=HUD_FONT if is_hud else FONT_FAMILY)
            cell.alignment = Alignment(horizontal=ah, vertical="center", indent=1 if ah == "left" else 0)
            cell.border = row_border(
                left_c=PALETTE["thunder"] if col_i == 2 else None,
                right_c=PALETTE["thunder"] if col_i == 11 else None,
                bot_c=bot_c,
            )
        ws.cell(row=idx, column=7).number_format = "yyyy-mm-dd"

    apply_assignment_table_validations(ws, ARCHIVE_START, ARCHIVE_END)
    add_tip(ws, f"H{ARCHIVE_START}:H{ARCHIVE_END}", "Term / Note", "Optional: tag the semester (e.g. Fall 2026) when archiving.")

    add_footer_guide(ws, ARCHIVE_END + 1, 2, 11,
                     "[GUIDE]  COPY B:K FROM [01] -> PASTE VALUES HERE -> PRESS DEL IN [01] (NEVER USE CTRL+X)")
    protect_sheet(ws, unlocked_ranges=(f"B{ARCHIVE_START}:K{ARCHIVE_END}",), allow_filter=True)


# ==============================================================================
# BUILD WORKBOOK
# ==============================================================================
def build_workbook(output_path="Assignment_Planner.xlsx"):
    wb = openpyxl.Workbook()
    default_ws = wb.active

    nav_140_bk = [
        ("Assignment Tracker",  "[01] ASSIGNMENTS",     2,  4),
        ("Upcoming & Calendar", "[02] CALENDAR",        5,  6),
        ("Courses & Setup",     "[03] COURSES & SETUP", 7,  9),
        ("Archive",             "[04] ARCHIVE",         10, 11),
    ]
    nav_140_cal = [
        ("Assignment Tracker",  "[01] ASSIGNMENTS",     2,  4),
        ("Upcoming & Calendar", "[02] CALENDAR",        5,  7),
        ("Courses & Setup",     "[03] COURSES & SETUP", 8,  11),
        ("Archive",             "[04] ARCHIVE",         12, 14),
    ]
    nav_140_crs = [
        ("Assignment Tracker",  "[01] ASSIGNMENTS",     2,  3),
        ("Upcoming & Calendar", "[02] CALENDAR",        4,  6),
        ("Courses & Setup",     "[03] COURSES & SETUP", 7,  9),
        ("Archive",             "[04] ARCHIVE",         10, 11),
    ]

    build_engine_sheet(wb)
    build_assignment_tracker(wb, nav_140_bk)
    build_calendar_tab(wb, nav_140_cal)
    build_courses_setup_tab(wb, nav_140_crs)
    build_archive_tab(wb, nav_140_bk)

    wb.remove(default_ws)
    wb.active = 0
    wb.save(output_path)
    print(f"Generated {output_path} successfully.")


if __name__ == "__main__":
    build_workbook()
