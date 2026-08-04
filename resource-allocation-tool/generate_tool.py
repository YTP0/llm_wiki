"""Generate Resource_Allocation_Tool.xlsx — a simple human resource allocation tool.

Sheets:
  Instructions  - how to use the tool + color legend
  Resources     - add/remove resource names + individual capacity (input)
  Allocations   - allocate resources to projects/tasks with dates, duration,
                  working days, allocation % and person-days (input + formulas)
  Monthly Load  - 12-month grid of each resource's true load per month,
                  overlap-weighted by days, with over-allocation highlighting
  Summary       - per-resource totals (peak month vs capacity), per-project
                  totals, and totals across all resources (formulas)

Capacity limits (extend ranges here if you need more):
  MAX_RESOURCES resources, MAX_ALLOCATIONS allocation rows,
  MAX_PROJECTS projects, MONTHS months on the load grid.
"""

from datetime import date

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

MAX_RESOURCES = 30      # Resources rows 2..31
MAX_ALLOCATIONS = 200   # Allocations rows 2..201
MAX_PROJECTS = 15       # Summary project block
MONTHS = 12             # Monthly Load grid width

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
TOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name=FONT, bold=True, size=14, color="1F4E78")
BASE_FONT = Font(name=FONT, size=11)
BOLD_FONT = Font(name=FONT, size=11, bold=True)
INPUT_FONT = Font(name=FONT, size=11, color="0000FF")   # blue = user input
LINK_FONT = Font(name=FONT, size=11, color="008000")    # green = link to another sheet
THIN = Side(style="thin", color="B0B0B0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
UNLOCKED = Protection(locked=False)

# Classic Excel status palette for conditional formatting
RED_FILL = PatternFill("solid", bgColor="FFC7CE")
RED_FONT = Font(name=FONT, color="9C0006")
AMBER_FILL = PatternFill("solid", bgColor="FFEB9C")
AMBER_FONT = Font(name=FONT, color="9C6500")
GREEN_FILL = PatternFill("solid", bgColor="C6EFCE")
GREEN_FONT = Font(name=FONT, color="006100")

AUTHOR = "Resource Allocation Tool"

wb = Workbook()


def style_header(ws, row, headers_widths, start_col=1):
    for col, (title, width) in enumerate(headers_widths, start=start_col):
        c = ws.cell(row=row, column=col, value=title)
        c.font, c.fill, c.border = HEADER_FONT, HEADER_FILL, BORDER
        if width:
            ws.column_dimensions[get_column_letter(col)].width = width


def input_cell(ws, row, col):
    c = ws.cell(row=row, column=col)
    c.font, c.fill, c.border, c.protection = INPUT_FONT, INPUT_FILL, BORDER, UNLOCKED
    return c


def protect(ws, allow_row_edits=False):
    ws.protection.sheet = True
    if allow_row_edits:
        ws.protection.insertRows = False   # False = operation allowed
        ws.protection.deleteRows = False


# ---------------------------------------------------------------- Instructions
ws = wb.active
ws.title = "Instructions"
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 3
ws.column_dimensions["B"].width = 105

ws["B2"] = "Human Resource Allocation Tool"
ws["B2"].font = TITLE_FONT

lines = [
    "",
    "HOW TO USE",
    "1. ADD A RESOURCE: type the person's name (and optionally a role) in the next empty row "
    "of the 'Resources' sheet. Set Capacity % if they are not full-time (blank = 100%).",
    "2. REMOVE A RESOURCE: delete the name from the 'Resources' sheet (right-click the row > "
    "Delete) and remove or reassign that person's rows on the 'Allocations' sheet.",
    "3. ALLOCATE TO A PROJECT/TASK: on the 'Allocations' sheet add a row - pick the resource "
    "from the drop-down, pick or type the project, describe the task, enter start and end "
    "dates and the allocation percentage (e.g. 50%). Duration, working days and person-days "
    "are calculated automatically.",
    "4. TRACK PROJECTS: type each project name once in the per-project block on the "
    "'Summary' sheet - those names also feed the project drop-down on 'Allocations'.",
    "5. READ THE RESULTS: 'Monthly Load' shows each resource's true load month by month "
    "(red = over-allocated that month). 'Summary' shows per-resource totals and peak load "
    "vs capacity, per-project totals, and the total allocation of all resources.",
    "",
    "NOTES",
    "- 100% = one person fully allocated (1 FTE). A resource whose peak monthly load exceeds "
    "their capacity is flagged red as Over-allocated.",
    "- Monthly load is overlap-weighted: an allocation counts toward a month in proportion "
    "to the days it covers in that month. Set the timeline start month on 'Monthly Load'.",
    "- Duration is inclusive of both start and end date (1 Jan to 5 Jan = 5 days). Working "
    "days exclude weekends. Person-days = working days x allocation %.",
    f"- Capacity: up to {MAX_RESOURCES} resources, {MAX_ALLOCATIONS} allocation rows and "
    f"{MAX_PROJECTS} projects. To extend, insert rows inside the existing ranges so the "
    "formulas keep covering them.",
    "- Sheets are protected (no password) so formulas are not overwritten by accident - "
    "only the yellow input cells are editable. Use Review > Unprotect Sheet to lift it.",
    "- The first rows on each sheet contain example data - overwrite or delete them.",
    "",
    "COLOR LEGEND",
    "Blue text on a light yellow fill = cells you edit (inputs).",
    "Black text = calculated formulas - do not overwrite.",
    "Green text = values linked from another sheet - do not overwrite.",
    "Status colors: red = over-allocated, amber = fully allocated, green = available capacity.",
]
for i, text in enumerate(lines, start=3):
    c = ws.cell(row=i, column=2, value=text)
    c.font = BOLD_FONT if text in ("HOW TO USE", "NOTES", "COLOR LEGEND") else BASE_FONT
    c.alignment = Alignment(wrap_text=True, vertical="top")
    if text.startswith(("1.", "2.", "3.", "4.", "5.", "-")):
        ws.row_dimensions[i].height = 30

# ---------------------------------------------------------------- Resources
res = wb.create_sheet("Resources")
res.freeze_panes = "A2"
style_header(res, 1, [("Resource Name", 28), ("Role / Title", 28), ("Capacity %", 12)])
res["A1"].comment = Comment(
    "Type one resource per row. Delete the row to remove a resource. "
    f"Names entered here feed the drop-down on the Allocations sheet "
    f"(rows 2-{MAX_RESOURCES + 1}).",
    AUTHOR,
)
res["C1"].comment = Comment(
    "How much of a full-time schedule this person works, e.g. 80% for a part-timer. "
    "Leave blank for 100%. Peak monthly load is compared against this.",
    AUTHOR,
)

r_first, r_last = 2, MAX_RESOURCES + 1
for r in range(r_first, r_last + 1):
    for col in (1, 2, 3):
        input_cell(res, r, col)
    res.cell(row=r, column=3).number_format = "0%"

for i, (name, role, cap) in enumerate(
    [
        ("Anna Larsen", "Frontend Developer", 1.0),
        ("Jonas Berg", "Backend Developer", 1.0),
        ("Maria Steen", "Project Manager", 0.8),
    ],
    start=r_first,
):
    res.cell(row=i, column=1, value=name)
    res.cell(row=i, column=2, value=role)
    res.cell(row=i, column=3, value=cap)

dv_cap = DataValidation(
    type="decimal", operator="between", formula1="0", formula2="1",
    allow_blank=True, showErrorMessage=True,
    errorTitle="Invalid capacity",
    error="Capacity must be between 0% and 100%.",
)
res.add_data_validation(dv_cap)
dv_cap.add(f"C{r_first}:C{r_last}")
protect(res, allow_row_edits=True)

# ---------------------------------------------------------------- Allocations
alloc = wb.create_sheet("Allocations")
alloc.freeze_panes = "A2"
style_header(alloc, 1, [
    ("Resource Name", 28),
    ("Project", 24),
    ("Task / Activity", 28),
    ("Start Date", 13),
    ("End Date", 13),
    ("Duration (days)", 15),
    ("Working Days", 14),
    ("Allocation %", 13),
    ("Person-Days", 13),
])
alloc["F1"].comment = Comment(
    "Calculated: End Date - Start Date + 1 (inclusive of both dates). Do not overwrite.",
    AUTHOR,
)
alloc["G1"].comment = Comment(
    "Calculated: working days between the dates (weekends excluded, no holiday "
    "calendar). Do not overwrite.",
    AUTHOR,
)
alloc["H1"].comment = Comment(
    "Share of the resource's time on this project/task, e.g. 50%. "
    "Enter as a percentage; values above 150% are rejected.",
    AUTHOR,
)
alloc["I1"].comment = Comment(
    "Calculated effort: Working Days x Allocation %. Do not overwrite.",
    AUTHOR,
)

a_first, a_last = 2, MAX_ALLOCATIONS + 1
for r in range(a_first, a_last + 1):
    for col in (1, 2, 3, 4, 5, 8):  # input columns
        input_cell(alloc, r, col)
    dur = alloc.cell(row=r, column=6, value=f'=IF(OR($D{r}="",$E{r}=""),"",$E{r}-$D{r}+1)')
    wd = alloc.cell(
        row=r, column=7, value=f'=IF(OR($D{r}="",$E{r}=""),"",NETWORKDAYS($D{r},$E{r}))'
    )
    pd = alloc.cell(row=r, column=9, value=f'=IF(OR($G{r}="",$H{r}=""),"",$G{r}*$H{r})')
    for c, fmt in ((dur, "0"), (wd, "0"), (pd, "0.0")):
        c.font, c.border, c.number_format = BASE_FONT, BORDER, fmt
    alloc.cell(row=r, column=4).number_format = "yyyy-mm-dd"
    alloc.cell(row=r, column=5).number_format = "yyyy-mm-dd"
    alloc.cell(row=r, column=8).number_format = "0%"

dv_res = DataValidation(
    type="list", formula1=f"=Resources!$A$2:$A${r_last}",
    allow_blank=True, showErrorMessage=True,
    errorTitle="Unknown resource",
    error="Pick a name from the Resources sheet (add it there first).",
)
dv_proj = DataValidation(  # warning only: new projects may be typed freely
    type="list", formula1="=Summary!$A$47:$A$61",
    allow_blank=True, showErrorMessage=False,
)
dv_end = DataValidation(
    type="date", operator="greaterThanOrEqual", formula1="D2",
    allow_blank=True, showErrorMessage=True,
    errorTitle="Invalid end date",
    error="End Date must be on or after Start Date.",
)
dv_pct = DataValidation(
    type="decimal", operator="between", formula1="0", formula2="1.5",
    allow_blank=True, showErrorMessage=True,
    errorTitle="Invalid allocation",
    error="Allocation must be between 0% and 150%.",
)
for dv, rng in (
    (dv_res, f"A{a_first}:A{a_last}"),
    (dv_proj, f"B{a_first}:B{a_last}"),
    (dv_end, f"E{a_first}:E{a_last}"),
    (dv_pct, f"H{a_first}:H{a_last}"),
):
    alloc.add_data_validation(dv)
    dv.add(rng)

examples_alloc = [
    ("Anna Larsen", "Project Alpha", "UI redesign", "2026-08-03", "2026-09-30", 0.60),
    ("Anna Larsen", "Project Beta", "Support", "2026-08-03", "2026-08-31", 0.20),
    ("Jonas Berg", "Project Alpha", "API work", "2026-08-10", "2026-10-30", 0.80),
    ("Jonas Berg", "Project Gamma", "Integration", "2026-09-01", "2026-10-15", 0.40),
    ("Maria Steen", "Project Alpha", "Management", "2026-08-03", "2026-12-18", 0.50),
    ("Maria Steen", "Project Gamma", "Planning", "2026-09-01", "2026-10-15", 0.30),
]
for i, (name, proj, task, start, end, pct) in enumerate(examples_alloc, start=a_first):
    alloc.cell(row=i, column=1, value=name)
    alloc.cell(row=i, column=2, value=proj)
    alloc.cell(row=i, column=3, value=task)
    alloc.cell(row=i, column=4, value=date.fromisoformat(start))
    alloc.cell(row=i, column=5, value=date.fromisoformat(end))
    alloc.cell(row=i, column=8, value=pct)
protect(alloc, allow_row_edits=True)

# Shared range strings for cross-sheet formulas
A_NAME = f"Allocations!$A${a_first}:$A${a_last}"
A_PROJ = f"Allocations!$B${a_first}:$B${a_last}"
A_START = f"Allocations!$D${a_first}:$D${a_last}"
A_END = f"Allocations!$E${a_first}:$E${a_last}"
A_PCT = f"Allocations!$H${a_first}:$H${a_last}"
A_PDAYS = f"Allocations!$I${a_first}:$I${a_last}"

# ---------------------------------------------------------------- Monthly Load
ml = wb.create_sheet("Monthly Load")
ml.sheet_view.showGridLines = False
ml.freeze_panes = "C5"
ml["A1"] = "Monthly Load per Resource"
ml["A1"].font = TITLE_FONT
ml["A2"] = "Timeline start (month):"
ml["A2"].font = BOLD_FONT
start_cell = input_cell(ml, 2, 2)
start_cell.value = date(2026, 8, 1)
start_cell.number_format = "yyyy-mm-dd"
start_cell.comment = Comment(
    f"The grid shows {MONTHS} months starting from this month. Change it to shift the "
    "timeline. Any day of the month works - it is normalized to the 1st.",
    AUTHOR,
)

month_cols = [get_column_letter(3 + i) for i in range(MONTHS)]  # C..N
peak_col = get_column_letter(3 + MONTHS)                        # O
style_header(ml, 4, [("Resource", 28), ("Capacity %", 12)])
for i, col in enumerate(month_cols):
    c = ml[f"{col}4"]
    c.value = "=DATE(YEAR($B$2),MONTH($B$2),1)" if i == 0 else f"=EDATE({month_cols[i-1]}4,1)"
    c.font, c.fill, c.border = HEADER_FONT, HEADER_FILL, BORDER
    c.number_format = "mmm yyyy"
    ml.column_dimensions[col].width = 11
c = ml[f"{peak_col}4"]
c.value, c.font, c.fill, c.border = "Peak Month", HEADER_FONT, HEADER_FILL, BORDER
ml.column_dimensions[peak_col].width = 12
ml["C4"].comment = Comment(
    "Load per month is overlap-weighted: each allocation contributes its % times "
    "(days it covers in the month / days in the month). Example: 50% for half of "
    "August shows as ~25% August load.",
    AUTHOR,
)

m_first = 5
m_last = m_first + MAX_RESOURCES - 1
for i, r in enumerate(range(m_first, m_last + 1)):
    src_name = f"Resources!$A${r_first + i}"
    src_cap = f"Resources!$C${r_first + i}"
    name = ml.cell(row=r, column=1, value=f'=IF({src_name}="","",{src_name})')
    name.font = LINK_FONT
    cap = ml.cell(row=r, column=2, value=f'=IF($A{r}="","",IF({src_cap}="",1,{src_cap}))')
    cap.font, cap.number_format = LINK_FONT, "0%"
    for col in month_cols:
        ms = f"{col}$4"
        me = f"EOMONTH({ms},0)"
        # Element-wise min/max via the (a+b±ABS(a-b))/2 identity, since MIN/MAX
        # do not operate element-wise inside SUMPRODUCT arrays.
        clip_end = f"(({A_END}+{me}-ABS({A_END}-{me}))/2)"
        clip_start = f"(({A_START}+{ms}+ABS({A_START}-{ms}))/2)"
        overlap = f"({clip_end}-{clip_start}+1)"
        overlap_pos = f"(({overlap}+ABS({overlap}))/2)"
        cell = ml[f"{col}{r}"]
        cell.value = (
            f'=IF($A{r}="","",SUMPRODUCT(({A_NAME}=$A{r})*({A_START}<>"")'
            f'*({A_END}<>"")*{A_PCT}*{overlap_pos})/({me}-{ms}+1))'
        )
        cell.font, cell.border, cell.number_format = BASE_FONT, BORDER, "0%"
    peak = ml.cell(
        row=r, column=3 + MONTHS,
        value=f'=IF($A{r}="","",MAX({month_cols[0]}{r}:{month_cols[-1]}{r}))',
    )
    peak.font, peak.border, peak.number_format = BOLD_FONT, BORDER, "0%"
    ml.cell(row=r, column=1).border = BORDER
    ml.cell(row=r, column=2).border = BORDER

t_demand = m_last + 2
t_cap = t_demand + 1
t_net = t_demand + 2
for row, label in (
    (t_demand, "Total demand (FTE)"),
    (t_cap, "Total capacity (FTE)"),
    (t_net, "Net available (FTE)"),
):
    c = ml.cell(row=row, column=1, value=label)
    c.font, c.fill, c.border = BOLD_FONT, TOTAL_FILL, BORDER
cap_total = ml.cell(row=t_cap, column=2, value=f"=SUM($B${m_first}:$B${m_last})")
cap_total.font, cap_total.fill, cap_total.border = BOLD_FONT, TOTAL_FILL, BORDER
cap_total.number_format = "0.0"
for col in month_cols:
    d = ml[f"{col}{t_demand}"]
    d.value = f"=SUM({col}{m_first}:{col}{m_last})"
    n = ml[f"{col}{t_net}"]
    n.value = f"=$B${t_cap}-{col}{t_demand}"
    for c in (d, n):
        c.font, c.fill, c.border, c.number_format = BOLD_FONT, TOTAL_FILL, BORDER, "0.0"

tol = "0.005"  # rounding tolerance for capacity comparisons
grid = f"{month_cols[0]}{m_first}:{month_cols[-1]}{m_last}"
ml.conditional_formatting.add(grid, FormulaRule(
    formula=[f"AND(ISNUMBER({month_cols[0]}{m_first}),"
             f"{month_cols[0]}{m_first}>$B{m_first}+{tol})"],
    fill=RED_FILL, font=RED_FONT, stopIfTrue=True,
))
ml.conditional_formatting.add(grid, FormulaRule(
    formula=[f"AND(ISNUMBER({month_cols[0]}{m_first}),"
             f"{month_cols[0]}{m_first}>=$B{m_first}-{tol})"],
    fill=AMBER_FILL, font=AMBER_FONT, stopIfTrue=True,
))
demand_rng = f"{month_cols[0]}{t_demand}:{month_cols[-1]}{t_demand}"
ml.conditional_formatting.add(demand_rng, FormulaRule(
    formula=[f"{month_cols[0]}{t_demand}>$B${t_cap}+{tol}"],
    fill=RED_FILL, font=RED_FONT, stopIfTrue=True,
))
protect(ml)

# ---------------------------------------------------------------- Summary
summ = wb.create_sheet("Summary")
summ.sheet_view.showGridLines = False
summ.column_dimensions["A"].width = 28
for col, w in zip("BCDEFG", (12, 16, 20, 13, 13, 20)):
    summ.column_dimensions[col].width = w

summ["A1"] = "Allocation Summary"
summ["A1"].font = TITLE_FONT

# --- per-resource block
summ["A3"] = "Per-resource allocation"
summ["A3"].font = BOLD_FONT
style_header(summ, 4, [
    ("Resource Name", None),
    ("Capacity %", None),
    ("Peak Month Load %", None),
    ("Sum of Assignments %", None),
    ("Assignments", None),
    ("Person-Days", None),
    ("Status", None),
])
summ["C4"].comment = Comment(
    "Highest single-month load from the Monthly Load sheet. This is what Status "
    "compares against capacity - it catches overlapping assignments that a plain "
    "sum would misread.",
    AUTHOR,
)
summ["D4"].comment = Comment(
    "Plain sum of Allocation % over every assignment, regardless of when each one "
    "runs. Sequential assignments can push this above 100% without any real "
    "over-allocation - use Peak Month Load for that.",
    AUTHOR,
)

s_first = 5
s_last = s_first + MAX_RESOURCES - 1
for i, r in enumerate(range(s_first, s_last + 1)):
    src_name = f"Resources!$A${r_first + i}"
    src_cap = f"Resources!$C${r_first + i}"
    name = summ.cell(row=r, column=1, value=f'=IF({src_name}="","",{src_name})')
    name.font = LINK_FONT
    cap = summ.cell(row=r, column=2, value=f'=IF($A{r}="","",IF({src_cap}="",1,{src_cap}))')
    cap.font, cap.number_format = LINK_FONT, "0%"
    peak = summ.cell(row=r, column=3, value=f"=IF($A{r}=\"\",\"\",'Monthly Load'!${peak_col}{m_first + i})")
    peak.number_format = "0%"
    tot = summ.cell(row=r, column=4, value=f'=IF($A{r}="","",SUMIFS({A_PCT},{A_NAME},$A{r}))')
    tot.number_format = "0%"
    cnt = summ.cell(row=r, column=5, value=f'=IF($A{r}="","",COUNTIFS({A_NAME},$A{r}))')
    cnt.number_format = "0"
    pdays = summ.cell(row=r, column=6, value=f'=IF($A{r}="","",SUMIFS({A_PDAYS},{A_NAME},$A{r}))')
    pdays.number_format = "0.0"
    status = summ.cell(
        row=r, column=7,
        value=(
            f'=IF($A{r}="","",IF($C{r}>$B{r}+{tol},"Over-allocated",'
            f'IF($C{r}>=$B{r}-{tol},"Fully allocated","Available capacity")))'
        ),
    )
    for c in (peak, tot, cnt, pdays, status):
        c.font = BASE_FONT
    for col in range(1, 8):
        summ.cell(row=r, column=col).border = BORDER

res_rng = f"A{s_first}:G{s_last}"
for text, fill, font in (
    ("Over-allocated", RED_FILL, RED_FONT),
    ("Fully allocated", AMBER_FILL, AMBER_FONT),
    ("Available capacity", GREEN_FILL, GREEN_FONT),
):
    summ.conditional_formatting.add(res_rng, FormulaRule(
        formula=[f'$G{s_first}="{text}"'], fill=fill, font=font, stopIfTrue=True,
    ))

# --- all-resources block
t_row = s_last + 3  # 37
summ.cell(row=t_row - 1, column=1, value="All resources combined").font = BOLD_FONT
totals = [
    ("Number of resources", f"=COUNTA(Resources!$A${r_first}:$A${r_last})", "0", None),
    ("Total allocation, all resources", f"=SUM($D${s_first}:$D${s_last})", "0%",
     "Sum of every resource's assignment percentages. 100% = 1 full-time person "
     "(FTE), so 280% = 2.8 FTE of committed effort."),
    ("Equivalent full-time people (FTE)", f"=SUM($D${s_first}:$D${s_last})", "0.0", None),
    ("Average allocation per resource", f'=IF($B{t_row}=0,"",$B{t_row + 1}/$B{t_row})',
     "0%", None),
    ("Peak monthly demand (FTE)", f"=MAX('Monthly Load'!$C${t_demand}:$N${t_demand})",
     "0.0", "Busiest single month across all resources, from the Monthly Load sheet."),
    ("Total person-days, all resources", f"=SUM($F${s_first}:$F${s_last})", "0.0", None),
]
for i, (label, formula, fmt, note) in enumerate(totals):
    r = t_row + i
    lab = summ.cell(row=r, column=1, value=label)
    lab.font, lab.fill, lab.border = BOLD_FONT, TOTAL_FILL, BORDER
    val = summ.cell(row=r, column=2, value=formula)
    val.font, val.fill, val.border, val.number_format = BOLD_FONT, TOTAL_FILL, BORDER, fmt
    if note:
        val.comment = Comment(note, AUTHOR)

# --- per-project block (title 44, note 45, header 46, data 47..61; the
#     Allocations project drop-down reads Summary!$A$47:$A$61 — keep in sync
#     with dv_proj)
p_head = t_row + len(totals) + 1      # 44
p_first, p_last = p_head + 3, p_head + 2 + MAX_PROJECTS  # 47..61
summ.cell(row=p_head, column=1, value="Per-project totals").font = BOLD_FONT
note = summ.cell(
    row=p_head + 1, column=1,
    value="Type each project name once in the yellow cells below.",
)
note.font = Font(name=FONT, size=9, italic=True, color="808080")
style_header(summ, p_first - 1, [
    ("Project", None), ("Assignments", None), ("Sum of Allocation %", None),
    ("Person-Days", None),
])
for i, r in enumerate(range(p_first, p_last + 1)):
    proj = input_cell(summ, r, 1)
    cnt = summ.cell(row=r, column=2, value=f'=IF($A{r}="","",COUNTIFS({A_PROJ},$A{r}))')
    cnt.number_format = "0"
    pct = summ.cell(row=r, column=3, value=f'=IF($A{r}="","",SUMIFS({A_PCT},{A_PROJ},$A{r}))')
    pct.number_format = "0%"
    pdays = summ.cell(row=r, column=4, value=f'=IF($A{r}="","",SUMIFS({A_PDAYS},{A_PROJ},$A{r}))')
    pdays.number_format = "0.0"
    for c in (cnt, pct, pdays):
        c.font, c.border = BASE_FONT, BORDER
for i, proj in enumerate(["Project Alpha", "Project Beta", "Project Gamma"]):
    summ.cell(row=p_first + i, column=1, value=proj)
protect(summ)

wb.save("Resource_Allocation_Tool.xlsx")
print("written Resource_Allocation_Tool.xlsx")
