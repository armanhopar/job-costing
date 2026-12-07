"""Project 2: job costing for a made-up home-services company. Synthetic data, fixed seed."""
import random, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

random.seed(11)
F = "Arial"
techs = {"Tech A": 28.0, "Tech B": 32.0, "Tech C": 25.0, "Tech D": 35.0}
types = {"HVAC repair": (2, 6, 80, 400, 450, 1400), "AC install": (8, 16, 2500, 4200, 6500, 9800),
         "Plumbing repair": (1, 4, 30, 250, 220, 900), "Water heater": (3, 6, 700, 1300, 1600, 2800),
         "Drain cleaning": (1, 3, 10, 60, 180, 520)}
rows = []
for i in range(60):
    jt = random.choice(list(types)); h0, h1, m0, m1, r0, r1 = types[jt]
    tech = random.choice(list(techs))
    hours = round(random.uniform(h0, h1) * 2) / 2
    mat = round(random.uniform(m0, m1), 2)
    rev = round(random.uniform(r0, r1), 2)
    if i in (9, 27, 44):        # a few underpriced jobs on purpose
        rev = round((hours * techs[tech] * 1.3 + mat) * 1.05, 2)
    d = dt.date(2026, 9, 1) + dt.timedelta(days=random.randint(0, 89))
    rows.append([f"JOB-{5201+i}", d, jt, tech, hours, mat, rev])

wb = Workbook()
hf = Font(name=F, bold=True, color="FFFFFF"); fill = PatternFill("solid", fgColor="1F3864")
body = Font(name=F, size=10); blue = Font(name=F, size=10, color="0000FF")
money = '$#,##0.00;($#,##0.00);"-"'; pct = '0.0%;(0.0%);"-"'

rd = wb.active; rd.title = "README"
for i, t in enumerate([
    "Job costing and margin check (practice project, synthetic data)", "",
    "Scenario: the owner wants to know which jobs and job types actually make money after labor and materials.",
    "Inputs (blue): job list, technician hourly cost, labor burden %, and the target margin.",
    "Each job gets labor cost, total cost, gross profit and margin; jobs under the target are flagged.",
    "Summary groups revenue, cost and margin by job type and by technician.",
    "Change any yellow cell on Assumptions and the whole workbook updates.",
    "All numbers are made up."], 1):
    rd.cell(row=i, column=1, value=t).font = Font(name=F, bold=(i == 1), size=12 if i == 1 else 10)
rd.column_dimensions["A"].width = 105

a = wb.create_sheet("Assumptions")
a.column_dimensions["A"].width = 30; a.column_dimensions["B"].width = 14
a["A1"], a["B1"] = "Technician", "Hourly cost ($)"
for c in "AB": a[f"{c}1"].font = hf; a[f"{c}1"].fill = fill
for i, (t, r) in enumerate(techs.items(), 2):
    a[f"A{i}"] = t; a[f"B{i}"] = r; a[f"B{i}"].font = blue; a[f"B{i}"].number_format = money
a["A7"] = "Labor burden (taxes, benefits) %"; a["B7"] = 0.30
a["A8"] = "Target gross margin %"; a["B8"] = 0.35
for c in ("B7", "B8"):
    a[c].font = blue; a[c].number_format = pct; a[c].fill = PatternFill("solid", fgColor="FFFF00")
a["A10"] = "Assumptions are illustrative, not from a real company."
a["A10"].font = Font(name=F, italic=True, size=9)

j = wb.create_sheet("Jobs")
heads = ["Job #", "Date", "Job type", "Technician", "Labor hours", "Materials ($)", "Revenue ($)",
         "Labor cost ($)", "Total cost ($)", "Gross profit ($)", "Margin %", "Below target?"]
widths = [11, 11, 16, 11, 10, 12, 12, 12, 12, 13, 9, 11]
for c, (h, w) in enumerate(zip(heads, widths), 1):
    cell = j.cell(row=1, column=c, value=h); cell.font = hf; cell.fill = fill
    cell.alignment = Alignment(wrap_text=True); j.column_dimensions[cell.column_letter].width = w
j.freeze_panes = "A2"
n = len(rows) + 1
for i, r in enumerate(rows, 2):
    for c, v in enumerate(r, 1):
        j.cell(row=i, column=c, value=v).font = blue
    j[f"B{i}"].number_format = "yyyy-mm-dd"
    j[f"H{i}"] = f"=E{i}*INDEX(Assumptions!$B$2:$B$5,MATCH(D{i},Assumptions!$A$2:$A$5,0))*(1+Assumptions!$B$7)"
    j[f"I{i}"] = f"=H{i}+F{i}"
    j[f"J{i}"] = f"=G{i}-I{i}"
    j[f"K{i}"] = f"=IF(G{i}=0,0,J{i}/G{i})"
    j[f"L{i}"] = f'=IF(K{i}<Assumptions!$B$8,"Yes","No")'
    for c in "HIJKL": j[f"{c}{i}"].font = body
    for c in "FGHIJ": j[f"{c}{i}"].number_format = money
    j[f"K{i}"].number_format = pct

s = wb.create_sheet("Summary")
for c, w in zip("ABCDEFG", [18, 8, 14, 14, 14, 10, 14]): s.column_dimensions[c].width = w
def block(start, title, keys, keycol):
    s[f"A{start}"] = title; s[f"A{start}"].font = Font(name=F, bold=True, size=12)
    hdr = ["Group", "Jobs", "Revenue ($)", "Total cost ($)", "Gross profit ($)", "Margin %", "Jobs below target"]
    for c, h in enumerate(hdr, 1):
        cell = s.cell(row=start + 1, column=c, value=h); cell.font = hf; cell.fill = fill
    for k, key in enumerate(keys, start + 2):
        s[f"A{k}"] = key
        rng = f"Jobs!${keycol}$2:${keycol}${n}"
        s[f"B{k}"] = f"=COUNTIF({rng},A{k})"
        s[f"C{k}"] = f"=SUMIFS(Jobs!$G$2:$G${n},{rng},A{k})"
        s[f"D{k}"] = f"=SUMIFS(Jobs!$I$2:$I${n},{rng},A{k})"
        s[f"E{k}"] = f"=C{k}-D{k}"
        s[f"F{k}"] = f"=IF(C{k}=0,0,E{k}/C{k})"
        s[f"G{k}"] = f'=COUNTIFS({rng},A{k},Jobs!$L$2:$L${n},"Yes")'
        for c in "CDE": s[f"{c}{k}"].number_format = money
        s[f"F{k}"].number_format = pct
    t = start + 2 + len(keys)
    s[f"A{t}"] = "Total"
    for c in "BCDEG": s[f"{c}{t}"] = f"=SUM({c}{start+2}:{c}{t-1})"
    s[f"F{t}"] = f"=IF(C{t}=0,0,E{t}/C{t})"
    for c in "CDE": s[f"{c}{t}"].number_format = money
    s[f"F{t}"].number_format = pct
    for row in s.iter_rows(min_row=start + 2, max_row=t):
        for cell in row: cell.font = Font(name=F, size=10, bold=cell.row == t)
    return t
t1 = block(1, "By job type", list(types), "C")
block(t1 + 2, "By technician", list(techs), "D")
wb.move_sheet("Summary", offset=-2)
wb.save("job-costing.xlsx")
print("saved", len(rows), "jobs")
