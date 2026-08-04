"""Generate Resource_Allocation_Tool.xlsx — a simple human resource allocation tool.

Sheets:
  Instructions  - how to use the tool + color legend
  Resources     - add/remove resource names + individual capacity (input)
  Allocations   - one row per assignment (resource x project/task); allocation %
                  is entered month by month under 12 month columns; duration in
                  weeks and person-days are calculated (input + formulas)
  Monthly Load  - 12-month grid of each resource's load per month with
                  over-allocation highlighting and demand vs capacity totals
  Summary       - per-resource totals (peak month vs capacity), per-project
                  totals, and totals across all resources (formulas)

Capacity limits (extend ranges here if you need more):
  MAX_RESOURCES resources, MAX_ALLOCATIONS allocation rows,
  MAX_PROJECTS projects, MONTHS months on the grids.
"""

from datetime import date

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.comments import Comment
from openpyxl.formatting.rule import DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

MAX_RESOURCES = 30      # Resources rows 2..31
MAX_ALLOCATIONS = 200   # Allocations rows 4..203
MAX_PROJECTS = 15       # Summary project block
MONTHS = 12             # month columns on Allocations and Monthly Load

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
TOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name=FONT, bold=True, size=14, color="1F4E78")
BASE_FONT = Font(name=FONT, size=11)
BOLD_FONT = Font(name=FONT, size=11, bold=True)
SMALL_FONT = Font(name=FONT, size=9, italic=True, color="808080")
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
TOL = "0.005"  # rounding tolerance for capacity comparisons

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
    "from the drop-down, pick or type the project, describe the task, then type the "
    "allocation percentage under each month the assignment runs (e.g. 50% in Aug and Sep). "
    "Duration in weeks and person-days are calculated automatically.",
    "4. TRACK PROJECTS: type each project name once in the per-project block on the "
    "'Summary' sheet - those names also feed the project drop-down on 'Allocations'.",
    "5. READ THE RESULTS: 'Monthly Load' shows each resource's total load month by month "
    "(red = over-allocated that month). 'Summary' shows per-resource totals and peak load "
    "vs capacity, per-project totals, the total allocation of all resources, and three "
    "charts: the 12-month demand-vs-capacity trend, load per resource, and peak demand "
    "per project.",
    "",
    "NOTES",
    "- 100% = one person fully allocated (1 FTE). A resource whose load in any month exceeds "
    "their capacity is flagged red as Over-allocated.",
    "- The timeline start month is set in the yellow cell at the top of 'Allocations'; all "
    "month columns follow it. Changing it relabels the columns - the percentages stay in "
    "their columns, so shift them by hand if you move the timeline.",
    "- Duration (weeks) = calendar days of the months with an allocation above 0%, divided "
    "by 7. Person-days = each month's % x that month's working days (weekends excluded).",
    f"- Capacity: up to {MAX_RESOURCES} resources, {MAX_ALLOCATIONS} allocation rows, "
    f"{MAX_PROJECTS} projects and {MONTHS} months. To extend, insert rows inside the "
    "existing ranges so the formulas keep covering them.",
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
    "Leave blank for 100%. Monthly load is compared against this.",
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
# Layout: row 1 = timeline start input, row 2 = headers (month dates in D..O),
# row 3 = working-days-per-month helper, rows 4..203 = assignment rows.
alloc = wb.create_sheet("Allocations")
alloc.freeze_panes = "D4"

alloc["A1"] = "Timeline start (month):"
alloc["A1"].font = BOLD_FONT
tstart = input_cell(alloc, 1, 2)
tstart.value = date(2026, 8, 1)
tstart.number_format = "yyyy-mm-dd"
tstart.comment = Comment(
    f"The {MONTHS} month columns start from this month; the Monthly Load sheet follows "
    "it too. Any day of the month works - it is normalized to the 1st. Note: changing "
    "it relabels the columns, the percentages entered below do not move.",
    AUTHOR,
)

m_cols = [get_column_letter(4 + i) for i in range(MONTHS)]     # D..O
dur_col = get_column_letter(4 + MONTHS)                        # P
pd_col = get_column_letter(5 + MONTHS)                         # Q
style_header(alloc, 2, [("Resource Name", 28), ("Project", 22), ("Task / Activity", 26)])
for i, col in enumerate(m_cols):
    c = alloc[f"{col}2"]
    c.value = "=DATE(YEAR($B$1),MONTH($B$1),1)" if i == 0 else f"=EDATE({m_cols[i-1]}2,1)"
    c.font, c.fill, c.border = HEADER_FONT, HEADER_FILL, BORDER
    c.number_format = "mmm yyyy"
    alloc.column_dimensions[col].width = 10
style_header(alloc, 2, [("Duration (weeks)", 16), ("Person-Days", 13)], start_col=4 + MONTHS)
alloc[f"{m_cols[0]}2"].comment = Comment(
    "Type the allocation % under each month the assignment runs, e.g. 50% in August "
    "and 50% in September. Leave other months blank.",
    AUTHOR,
)
alloc[f"{dur_col}2"].comment = Comment(
    "Calculated: calendar days of the months with an allocation above 0% (row 1), "
    "divided by 7. Do not overwrite.",
    AUTHOR,
)
days_label = alloc["C1"]
days_label.value = "Days in month:"
days_label.font = SMALL_FONT
days_label.alignment = Alignment(horizontal="right")
for col in m_cols:
    c = alloc[f"{col}1"]
    c.value = f"=EOMONTH({col}$2,0)-{col}$2+1"
    c.font, c.number_format = SMALL_FONT, "0"
    c.alignment = Alignment(horizontal="center")
alloc[f"{pd_col}2"].comment = Comment(
    "Calculated effort: sum over the months of allocation % x that month's working days "
    "(row 3). Do not overwrite.",
    AUTHOR,
)

helper_label = alloc["C3"]
helper_label.value = "Working days per month:"
helper_label.font = SMALL_FONT
helper_label.alignment = Alignment(horizontal="right")
for col in m_cols:
    c = alloc[f"{col}3"]
    c.value = f"=NETWORKDAYS({col}$2,EOMONTH({col}$2,0))"
    c.font, c.number_format = SMALL_FONT, "0"
    c.alignment = Alignment(horizontal="center")

a_first, a_last = 4, MAX_ALLOCATIONS + 3
m_rng_first_last = f"{m_cols[0]}{{r}}:{m_cols[-1]}{{r}}"
for r in range(a_first, a_last + 1):
    for col in (1, 2, 3):
        input_cell(alloc, r, col)
    for col in m_cols:
        c = alloc[f"{col}{r}"]
        c.font, c.fill, c.border, c.protection = INPUT_FONT, INPUT_FILL, BORDER, UNLOCKED
        c.number_format = "0%"
    m_rng = m_rng_first_last.format(r=r)
    dur = alloc[f"{dur_col}{r}"]
    dur.value = (
        f'=IF(COUNT({m_rng})=0,"",'
        f"SUMPRODUCT(({m_rng}>0)*${m_cols[0]}$1:${m_cols[-1]}$1)/7)"
    )
    pd = alloc[f"{pd_col}{r}"]
    pd.value = (
        f'=IF(COUNT({m_rng})=0,"",'
        f"SUMPRODUCT({m_rng},${m_cols[0]}$3:${m_cols[-1]}$3))"
    )
    for c in (dur, pd):
        c.font, c.border, c.number_format = BASE_FONT, BORDER, "0.0"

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
dv_pct = DataValidation(
    type="decimal", operator="between", formula1="0", formula2="1.5",
    allow_blank=True, showErrorMessage=True,
    errorTitle="Invalid allocation",
    error="Allocation must be between 0% and 150%.",
)
for dv, rng in (
    (dv_res, f"A{a_first}:A{a_last}"),
    (dv_proj, f"B{a_first}:B{a_last}"),
    (dv_pct, f"{m_cols[0]}{a_first}:{m_cols[-1]}{a_last}"),
):
    alloc.add_data_validation(dv)
    dv.add(rng)

# example rows: month offsets are 0-based from the timeline start (Aug 2026)
examples_alloc = [
    ("Anna Larsen", "Project Alpha", "UI redesign", {0: 0.60, 1: 0.60}),
    ("Anna Larsen", "Project Beta", "Support", {0: 0.20}),
    ("Jonas Berg", "Project Alpha", "API work", {0: 0.80, 1: 0.80, 2: 0.80}),
    ("Jonas Berg", "Project Gamma", "Integration", {1: 0.40, 2: 0.20}),
    ("Maria Steen", "Project Alpha", "Management", {0: 0.50, 1: 0.50, 2: 0.50, 3: 0.50, 4: 0.50}),
    ("Maria Steen", "Project Gamma", "Planning", {1: 0.30, 2: 0.15}),
]
for i, (name, proj, task, months) in enumerate(examples_alloc, start=a_first):
    alloc.cell(row=i, column=1, value=name)
    alloc.cell(row=i, column=2, value=proj)
    alloc.cell(row=i, column=3, value=task)
    for offset, pct in months.items():
        alloc[f"{m_cols[offset]}{i}"] = pct
protect(alloc, allow_row_edits=True)

# Shared range strings for cross-sheet formulas
A_NAME = f"Allocations!$A${a_first}:$A${a_last}"
A_PROJ = f"Allocations!$B${a_first}:$B${a_last}"
A_PDAYS = f"Allocations!${pd_col}${a_first}:${pd_col}${a_last}"


def alloc_month_rng(i, absolute=False):
    col = m_cols[i]
    if absolute:
        return f"Allocations!${col}${a_first}:${col}${a_last}"
    return f"Allocations!{col}${a_first}:{col}${a_last}"


# ---------------------------------------------------------------- Monthly Load
ml = wb.create_sheet("Monthly Load")
ml.sheet_view.showGridLines = False
ml.freeze_panes = "C5"
ml["A1"] = "Monthly Load per Resource"
ml["A1"].font = TITLE_FONT
ml["A2"] = "Timeline start (month):"
ml["A2"].font = BOLD_FONT
ml["B2"] = "=Allocations!$B$1"
ml["B2"].font, ml["B2"].number_format = LINK_FONT, "yyyy-mm-dd"
ml["B2"].comment = Comment(
    "Linked from the Allocations sheet - change it there.", AUTHOR,
)

g_cols = [get_column_letter(3 + i) for i in range(MONTHS)]     # C..N
peak_col = get_column_letter(3 + MONTHS)                       # O
style_header(ml, 4, [("Resource", 28), ("Capacity %", 12)])
for i, col in enumerate(g_cols):
    c = ml[f"{col}4"]
    c.value = f"=Allocations!{m_cols[i]}$2"
    c.font, c.fill, c.border = HEADER_FONT, HEADER_FILL, BORDER
    c.number_format = "mmm yyyy"
    ml.column_dimensions[col].width = 11
c = ml[f"{peak_col}4"]
c.value, c.font, c.fill, c.border = "Peak Month", HEADER_FONT, HEADER_FILL, BORDER
ml.column_dimensions[peak_col].width = 12
ml["C4"].comment = Comment(
    "Sum of the resource's allocation percentages across every assignment row for "
    "this month. Red = above the resource's capacity, amber = at capacity.",
    AUTHOR,
)

g_first = 5
g_last = g_first + MAX_RESOURCES - 1
for i, r in enumerate(range(g_first, g_last + 1)):
    src_name = f"Resources!$A${r_first + i}"
    src_cap = f"Resources!$C${r_first + i}"
    name = ml.cell(row=r, column=1, value=f'=IF({src_name}="","",{src_name})')
    name.font = LINK_FONT
    cap = ml.cell(row=r, column=2, value=f'=IF($A{r}="","",IF({src_cap}="",1,{src_cap}))')
    cap.font, cap.number_format = LINK_FONT, "0%"
    for mi, col in enumerate(g_cols):
        cell = ml[f"{col}{r}"]
        cell.value = f'=IF($A{r}="","",SUMIFS({alloc_month_rng(mi)},{A_NAME},$A{r}))'
        cell.font, cell.border, cell.number_format = BASE_FONT, BORDER, "0%"
    peak = ml.cell(
        row=r, column=3 + MONTHS,
        value=f'=IF($A{r}="","",MAX({g_cols[0]}{r}:{g_cols[-1]}{r}))',
    )
    peak.font, peak.border, peak.number_format = BOLD_FONT, BORDER, "0%"
    ml.cell(row=r, column=1).border = BORDER
    ml.cell(row=r, column=2).border = BORDER

t_demand = g_last + 2
t_cap = t_demand + 1
t_net = t_demand + 2
for row, label in (
    (t_demand, "Total demand (FTE)"),
    (t_cap, "Total capacity (FTE)"),
    (t_net, "Net available (FTE)"),
):
    c = ml.cell(row=row, column=1, value=label)
    c.font, c.fill, c.border = BOLD_FONT, TOTAL_FILL, BORDER
cap_total = ml.cell(row=t_cap, column=2, value=f"=SUM($B${g_first}:$B${g_last})")
cap_total.font, cap_total.fill, cap_total.border = BOLD_FONT, TOTAL_FILL, BORDER
cap_total.number_format = "0.0"
for col in g_cols:
    d = ml[f"{col}{t_demand}"]
    d.value = f"=SUM({col}{g_first}:{col}{g_last})"
    k = ml[f"{col}{t_cap}"]
    k.value = f"=$B${t_cap}"
    n = ml[f"{col}{t_net}"]
    n.value = f"=$B${t_cap}-{col}{t_demand}"
    for c in (d, k, n):
        c.font, c.fill, c.border, c.number_format = BOLD_FONT, TOTAL_FILL, BORDER, "0.0"

grid = f"{g_cols[0]}{g_first}:{g_cols[-1]}{g_last}"
ml.conditional_formatting.add(grid, FormulaRule(
    formula=[f"AND(ISNUMBER({g_cols[0]}{g_first}),"
             f"{g_cols[0]}{g_first}>$B{g_first}+{TOL})"],
    fill=RED_FILL, font=RED_FONT, stopIfTrue=True,
))
ml.conditional_formatting.add(grid, FormulaRule(
    formula=[f"AND(ISNUMBER({g_cols[0]}{g_first}),"
             f"{g_cols[0]}{g_first}>=$B{g_first}-{TOL},{g_cols[0]}{g_first}>0)"],
    fill=AMBER_FILL, font=AMBER_FONT, stopIfTrue=True,
))
demand_rng = f"{g_cols[0]}{t_demand}:{g_cols[-1]}{t_demand}"
ml.conditional_formatting.add(demand_rng, FormulaRule(
    formula=[f"{g_cols[0]}{t_demand}>$B${t_cap}+{TOL}"],
    fill=RED_FILL, font=RED_FONT, stopIfTrue=True,
))
protect(ml)

# ---------------------------------------------------------------- Summary
summ = wb.create_sheet("Summary")
summ.sheet_view.showGridLines = False
summ.column_dimensions["A"].width = 30
for col, w in zip("BCDEFG", (12, 17, 17, 13, 13, 20)):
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
    ("Avg Month Load %", None),
    ("Assignments", None),
    ("Person-Days", None),
    ("Status", None),
])
summ["C4"].comment = Comment(
    "Highest single-month load from the Monthly Load sheet. Status compares this "
    "against capacity.",
    AUTHOR,
)
summ["D4"].comment = Comment(
    "Average load over the months where this resource has any allocation "
    "(months at 0% are ignored).",
    AUTHOR,
)

s_first = 5
s_last = s_first + MAX_RESOURCES - 1
ml_q = "'Monthly Load'"
for i, r in enumerate(range(s_first, s_last + 1)):
    src_name = f"Resources!$A${r_first + i}"
    src_cap = f"Resources!$C${r_first + i}"
    g_row = g_first + i
    name = summ.cell(row=r, column=1, value=f'=IF({src_name}="","",{src_name})')
    name.font = LINK_FONT
    cap = summ.cell(row=r, column=2, value=f'=IF($A{r}="","",IF({src_cap}="",1,{src_cap}))')
    cap.font, cap.number_format = LINK_FONT, "0%"
    peak = summ.cell(
        row=r, column=3, value=f'=IF($A{r}="","",{ml_q}!${peak_col}{g_row})'
    )
    peak.number_format = "0%"
    avg = summ.cell(
        row=r, column=4,
        value=(
            f'=IF($A{r}="","",IFERROR('
            f'AVERAGEIF({ml_q}!$C{g_row}:$N{g_row},">0"),0))'
        ),
    )
    avg.number_format = "0%"
    cnt = summ.cell(row=r, column=5, value=f'=IF($A{r}="","",COUNTIFS({A_NAME},$A{r}))')
    cnt.number_format = "0"
    pdays = summ.cell(row=r, column=6, value=f'=IF($A{r}="","",SUMIFS({A_PDAYS},{A_NAME},$A{r}))')
    pdays.number_format = "0.0"
    status = summ.cell(
        row=r, column=7,
        value=(
            f'=IF($A{r}="","",IF($C{r}>$B{r}+{TOL},"Over-allocated",'
            f'IF($C{r}>=$B{r}-{TOL},"Fully allocated","Available capacity")))'
        ),
    )
    for c in (peak, avg, cnt, pdays, status):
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
demand_abs = f"{ml_q}!$C${t_demand}:$N${t_demand}"
summ.cell(row=t_row - 1, column=1, value="All resources combined").font = BOLD_FONT
totals = [
    ("Number of resources", f"=COUNTA(Resources!$A${r_first}:$A${r_last})", "0", None),
    ("Peak monthly demand (FTE)", f"=MAX({demand_abs})", "0.0",
     "Total allocation of all resources in the busiest month. 1.0 = one "
     "full-time person (100%)."),
    ("Busiest month",
     f'=IF($B{t_row + 1}=0,"",INDEX({ml_q}!$C$4:$N$4,'
     f"MATCH($B{t_row + 1},{demand_abs},0)))",
     "mmm yyyy", None),
    ("Average monthly demand (FTE)",
     f'=IFERROR(AVERAGEIF({demand_abs},">0"),"")', "0.0",
     "Average over the months that have any allocation."),
    ("Total capacity (FTE)", f"={ml_q}!$B${t_cap}", "0.0", None),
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
assert f"=Summary!$A${p_first}:$A${p_last}" == dv_proj.formula1 + "", (
    p_first, p_last, dv_proj.formula1,
)
summ.cell(row=p_head, column=1, value="Per-project totals").font = BOLD_FONT
note = summ.cell(
    row=p_head + 1, column=1,
    value="Type each project name once in the yellow cells below.",
)
note.font = SMALL_FONT
style_header(summ, p_first - 1, [
    ("Project", None), ("Assignments", None), ("Peak Month Demand (FTE)", None),
    ("Person-Days", None),
])
summ.cell(row=p_first - 1, column=3).comment = Comment(
    "Total allocation across all resources on this project in its busiest month. "
    "1.0 = one full-time person.",
    AUTHOR,
)
proj_peak_terms = ",".join(
    f"SUMIFS({alloc_month_rng(i, absolute=True)},{A_PROJ},$A{{r}})"
    for i in range(MONTHS)
)
for r in range(p_first, p_last + 1):
    input_cell(summ, r, 1)
    cnt = summ.cell(row=r, column=2, value=f'=IF($A{r}="","",COUNTIFS({A_PROJ},$A{r}))')
    cnt.number_format = "0"
    peak = summ.cell(
        row=r, column=3,
        value=f'=IF($A{r}="","",MAX({proj_peak_terms.format(r=r)}))',
    )
    peak.number_format = "0.0"
    pdays = summ.cell(row=r, column=4, value=f'=IF($A{r}="","",SUMIFS({A_PDAYS},{A_PROJ},$A{r}))')
    pdays.number_format = "0.0"
    for c in (cnt, peak, pdays):
        c.font, c.border = BASE_FONT, BORDER
for i, proj in enumerate(["Project Alpha", "Project Beta", "Project Gamma"]):
    summ.cell(row=p_first + i, column=1, value=proj)

# --- visuals: data bars + charts
summ.conditional_formatting.add(
    f"F{s_first}:F{s_last}",
    DataBarRule(start_type="num", start_value="0", end_type="max",
                color="638EC6", showValue=True),
)
summ.conditional_formatting.add(
    f"C{p_first}:D{p_last}",
    DataBarRule(start_type="num", start_value="0", end_type="max",
                color="638EC6", showValue=True),
)

trend = LineChart()
trend.title = "Monthly demand vs capacity (FTE)"
trend.height, trend.width = 8.5, 19
trend.y_axis.title = "FTE"
for row, label in ((t_demand, "Total demand"), (t_cap, "Total capacity")):
    ser = Series(
        Reference(ml, min_col=3, max_col=2 + MONTHS, min_row=row, max_row=row),
        title=label,
    )
    ser.smooth = False
    trend.append(ser)
trend.series[1].graphicalProperties.line.dashStyle = "dash"
trend.set_categories(Reference(ml, min_col=3, max_col=2 + MONTHS, min_row=4, max_row=4))
summ.add_chart(trend, "I3")

res_chart = BarChart()
res_chart.type, res_chart.grouping = "col", "clustered"
res_chart.title = "Load per resource: capacity vs peak vs average month"
res_chart.height, res_chart.width = 8.5, 19
res_chart.y_axis.number_format = "0%"
res_chart.add_data(
    Reference(summ, min_col=2, max_col=4, min_row=4, max_row=s_last),
    titles_from_data=True,
)
res_chart.set_categories(Reference(summ, min_col=1, min_row=s_first, max_row=s_last))
summ.add_chart(res_chart, "I21")

proj_chart = BarChart()
proj_chart.type = "col"
proj_chart.title = "Peak month demand per project (FTE)"
proj_chart.height, proj_chart.width = 8.5, 19
proj_chart.y_axis.title = "FTE"
proj_chart.legend = None
proj_chart.add_data(
    Reference(summ, min_col=3, min_row=p_first - 1, max_row=p_last),
    titles_from_data=True,
)
proj_chart.set_categories(Reference(summ, min_col=1, min_row=p_first, max_row=p_last))
summ.add_chart(proj_chart, "I39")
protect(summ)

wb.save("Resource_Allocation_Tool.xlsx")
print("written Resource_Allocation_Tool.xlsx")
