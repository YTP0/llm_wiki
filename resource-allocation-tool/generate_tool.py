"""Generate Resource_Allocation_Tool.xlsx — a simple human resource allocation tool.

Sheets:
  Instructions  - how to use the tool + color legend
  Resources     - add/remove resource names (input)
  Allocations   - allocate resources to projects/tasks with duration and % (input)
  Summary       - per-resource total allocation and total across all resources (formulas)

Capacity limits (extend ranges here if you need more):
  MAX_RESOURCES resources, MAX_ALLOCATIONS allocation rows.
"""

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

MAX_RESOURCES = 30      # Resources rows 2..31
MAX_ALLOCATIONS = 200   # Allocations rows 2..201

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

wb = Workbook()

# ---------------------------------------------------------------- Instructions
ws = wb.active
ws.title = "Instructions"
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 3
ws.column_dimensions["B"].width = 100

ws["B2"] = "Human Resource Allocation Tool"
ws["B2"].font = TITLE_FONT

lines = [
    "",
    "HOW TO USE",
    "1. ADD A RESOURCE: type the person's name (and optionally a role) in the next empty row "
    "of the 'Resources' sheet.",
    "2. REMOVE A RESOURCE: delete the name from the 'Resources' sheet (right-click the row > "
    "Delete) and remove or reassign that person's rows on the 'Allocations' sheet.",
    "3. ALLOCATE TO A PROJECT/TASK: on the 'Allocations' sheet add a row - pick the resource "
    "from the drop-down, type the project/task name, the start and end dates, and the "
    "allocation percentage (e.g. 50%). Duration in days is calculated automatically.",
    "4. READ THE RESULTS: the 'Summary' sheet shows each resource's total allocation "
    "percentage across all assignments, plus the total allocation of all resources combined.",
    "",
    "NOTES",
    "- 100% = one person fully allocated (1 FTE). A resource above 100% is flagged as "
    "Over-allocated on the Summary sheet.",
    "- Duration is inclusive of both start and end date (1 Jan to 5 Jan = 5 days).",
    f"- Capacity: up to {MAX_RESOURCES} resources and {MAX_ALLOCATIONS} allocation rows. "
    "To extend, insert rows inside the existing ranges so the formulas keep covering them.",
    "- The first rows on each sheet contain example data - overwrite or delete them.",
    "",
    "COLOR LEGEND",
    "Blue text on a light yellow fill = cells you edit (inputs).",
    "Black text = calculated formulas - do not overwrite.",
    "Green text = values linked from another sheet - do not overwrite.",
]
for i, text in enumerate(lines, start=3):
    c = ws.cell(row=i, column=2, value=text)
    c.font = BOLD_FONT if text in ("HOW TO USE", "NOTES", "COLOR LEGEND") else BASE_FONT
    c.alignment = Alignment(wrap_text=True, vertical="top")
    if text.startswith(("1.", "2.", "3.", "4.", "-")):
        ws.row_dimensions[i].height = 30

# ---------------------------------------------------------------- Resources
res = wb.create_sheet("Resources")
res.freeze_panes = "A2"
for col, (title, width) in enumerate(
    [("Resource Name", 28), ("Role / Title", 28)], start=1
):
    c = res.cell(row=1, column=col, value=title)
    c.font, c.fill, c.border = HEADER_FONT, HEADER_FILL, BORDER
    res.column_dimensions[get_column_letter(col)].width = width
res["A1"].comment = Comment(
    "Type one resource per row. Delete the row to remove a resource. "
    f"Names entered here feed the drop-down on the Allocations sheet "
    f"(rows 2-{MAX_RESOURCES + 1}).",
    "Resource Allocation Tool",
)

examples_res = [
    ("Anna Larsen", "Frontend Developer"),
    ("Jonas Berg", "Backend Developer"),
    ("Maria Steen", "Project Manager"),
]
for r in range(2, MAX_RESOURCES + 2):
    for col in (1, 2):
        c = res.cell(row=r, column=col)
        c.font, c.fill, c.border = INPUT_FONT, INPUT_FILL, BORDER
for i, (name, role) in enumerate(examples_res, start=2):
    res.cell(row=i, column=1, value=name)
    res.cell(row=i, column=2, value=role)

# ---------------------------------------------------------------- Allocations
alloc = wb.create_sheet("Allocations")
alloc.freeze_panes = "A2"
headers = [
    ("Resource Name", 28),
    ("Project / Task", 32),
    ("Start Date", 14),
    ("End Date", 14),
    ("Duration (days)", 16),
    ("Allocation %", 14),
]
for col, (title, width) in enumerate(headers, start=1):
    c = alloc.cell(row=1, column=col, value=title)
    c.font, c.fill, c.border = HEADER_FONT, HEADER_FILL, BORDER
    alloc.column_dimensions[get_column_letter(col)].width = width
alloc["E1"].comment = Comment(
    "Calculated: End Date - Start Date + 1 (inclusive of both dates). Do not overwrite.",
    "Resource Allocation Tool",
)
alloc["F1"].comment = Comment(
    "Share of the resource's time on this project/task, e.g. 50%. "
    "Enter as a percentage; 100% = full time.",
    "Resource Allocation Tool",
)

first, last = 2, MAX_ALLOCATIONS + 1
for r in range(first, last + 1):
    for col in (1, 2, 3, 4, 6):  # input columns
        c = alloc.cell(row=r, column=col)
        c.font, c.fill, c.border = INPUT_FONT, INPUT_FILL, BORDER
    d = alloc.cell(
        row=r, column=5, value=f'=IF(OR($C{r}="",$D{r}=""),"",$D{r}-$C{r}+1)'
    )
    d.font, d.border, d.number_format = BASE_FONT, BORDER, "0"
    alloc.cell(row=r, column=3).number_format = "yyyy-mm-dd"
    alloc.cell(row=r, column=4).number_format = "yyyy-mm-dd"
    alloc.cell(row=r, column=6).number_format = "0%"

dv = DataValidation(
    type="list",
    formula1=f"=Resources!$A$2:$A${MAX_RESOURCES + 1}",
    allow_blank=True,
    showErrorMessage=True,
    errorTitle="Unknown resource",
    error="Pick a name from the Resources sheet (add it there first).",
)
alloc.add_data_validation(dv)
dv.add(f"A{first}:A{last}")

examples_alloc = [
    ("Anna Larsen", "Project Alpha - UI redesign", "2026-08-03", "2026-09-30", 0.60),
    ("Anna Larsen", "Project Beta - support", "2026-08-03", "2026-08-31", 0.20),
    ("Jonas Berg", "Project Alpha - API work", "2026-08-10", "2026-10-30", 0.80),
    ("Maria Steen", "Project Alpha - management", "2026-08-03", "2026-12-18", 0.50),
    ("Maria Steen", "Project Gamma - planning", "2026-09-01", "2026-10-15", 0.30),
]
from datetime import date

for i, (name, task, start, end, pct) in enumerate(examples_alloc, start=first):
    alloc.cell(row=i, column=1, value=name)
    alloc.cell(row=i, column=2, value=task)
    alloc.cell(row=i, column=3, value=date.fromisoformat(start))
    alloc.cell(row=i, column=4, value=date.fromisoformat(end))
    alloc.cell(row=i, column=6, value=pct)

# ---------------------------------------------------------------- Summary
summ = wb.create_sheet("Summary")
summ.sheet_view.showGridLines = False
summ.column_dimensions["A"].width = 28
for col, w in zip("BCDE", (18, 16, 18, 18)):
    summ.column_dimensions[col].width = w

summ["A1"] = "Allocation Summary"
summ["A1"].font = TITLE_FONT

summ["A3"] = "Per-resource total allocation"
summ["A3"].font = BOLD_FONT
sum_headers = [
    "Resource Name",
    "Total Allocation %",
    "Assignments",
    "Total Days Allocated",
    "Status",
]
for col, title in enumerate(sum_headers, start=1):
    c = summ.cell(row=4, column=col, value=title)
    c.font, c.fill, c.border = HEADER_FONT, HEADER_FILL, BORDER
summ["B4"].comment = Comment(
    "Sum of Allocation % over every row on the Allocations sheet for this resource. "
    "Above 100% means the resource is over-committed.",
    "Resource Allocation Tool",
)

s_first = 5
s_last = s_first + MAX_RESOURCES - 1
a_rng = f"Allocations!$A${first}:$A${last}"
e_rng = f"Allocations!$E${first}:$E${last}"
f_rng = f"Allocations!$F${first}:$F${last}"
for i, r in enumerate(range(s_first, s_last + 1)):
    src = f"Resources!$A${2 + i}"
    name = summ.cell(row=r, column=1, value=f'=IF({src}="","",{src})')
    name.font = LINK_FONT
    pct = summ.cell(
        row=r, column=2,
        value=f'=IF($A{r}="","",SUMIFS({f_rng},{a_rng},$A{r}))',
    )
    pct.number_format = "0%"
    cnt = summ.cell(
        row=r, column=3,
        value=f'=IF($A{r}="","",COUNTIFS({a_rng},$A{r}))',
    )
    cnt.number_format = "0"
    days = summ.cell(
        row=r, column=4,
        value=f'=IF($A{r}="","",SUMIFS({e_rng},{a_rng},$A{r}))',
    )
    days.number_format = "0"
    status = summ.cell(
        row=r, column=5,
        value=(
            f'=IF($A{r}="","",IF($B{r}>1,"Over-allocated",'
            f'IF($B{r}=1,"Fully allocated","Available capacity")))'
        ),
    )
    for c in (pct, cnt, days, status):
        c.font = BASE_FONT
    for col in range(1, 6):
        summ.cell(row=r, column=col).border = BORDER

t_row = s_last + 3
summ.cell(row=t_row - 1, column=1, value="All resources combined").font = BOLD_FONT
totals = [
    ("Number of resources", f"=COUNTA(Resources!$A$2:$A${MAX_RESOURCES + 1})", "0",
     None),
    ("Total allocation, all resources",
     f"=SUM($B${s_first}:$B${s_last})", "0%",
     "Sum of every resource's total allocation. 100% = 1 full-time person (FTE), "
     "so 260% = 2.6 FTE of committed effort."),
    ("Equivalent full-time people (FTE)",
     f"=SUM($B${s_first}:$B${s_last})", "0.0",
     None),
    ("Average allocation per resource",
     f'=IF($B{t_row}=0,"",$B{t_row + 1}/$B{t_row})', "0%",
     None),
    ("Total days allocated (all rows)",
     f"=SUM($D${s_first}:$D${s_last})", "0", None),
]
for i, (label, formula, fmt, note) in enumerate(totals):
    r = t_row + i
    lab = summ.cell(row=r, column=1, value=label)
    lab.font, lab.fill, lab.border = BOLD_FONT, TOTAL_FILL, BORDER
    val = summ.cell(row=r, column=2, value=formula)
    val.font, val.fill, val.border, val.number_format = (
        BOLD_FONT, TOTAL_FILL, BORDER, fmt,
    )
    if note:
        val.comment = Comment(note, "Resource Allocation Tool")

wb.save("Resource_Allocation_Tool.xlsx")
print("written Resource_Allocation_Tool.xlsx")
