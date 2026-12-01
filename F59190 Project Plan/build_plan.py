"""Build the F59190 detailed project plan workbook (formula-driven dates).

Usage: py -3 -X utf8 build_plan.py "<output.xlsx>"
"""
import sys
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation

import schedule as S

OUT = sys.argv[1]
D = dt.date
FONT = "Aptos"
BLUE = "1565A0"      # Houston's standard header blue
NAVY = "0B3A66"
LIGHT = "DCE9F5"
GRID = "D9D9D9"

rows = S.build_model()
FIRST = 6
WIDTHS = [8, 80, 10, 30, 17, 8, 13, 13, 12, 8, 38, 11]
rowof = {r["key"]: FIRST + i for i, r in enumerate(rows)}
LAST = FIRST + len(rows) - 1

# ----------------------------------------------------------------- numbering
ids, pn, gn, tn = {}, -1, 0, 0
for r in rows:
    if r["kind"] == "P":
        pn += 1; gn = 0; tn = 0
        r["id"] = str(pn)
    elif r["kind"] == "G":
        gn += 1; tn = 0
        r["id"] = f"{pn}.{gn}"
    else:
        tn += 1
        r["id"] = f"{pn}.{gn}.{tn}" if gn else f"{pn}.{tn}"
    ids[r["key"]] = r["id"]
    r["level"] = {"P": 0, "G": 1}.get(r["kind"], 2 if gn else 1)

TYPE = {"P": "Phase", "G": "Group", "T": "Task", "M": "Milestone", "S": "Ongoing"}


def pred_text(preds):
    out = []
    for p in preds:
        if p[0] == "HARD":
            return "Fixed start"
        k, t, lag = p
        s = ids[k]
        if t == "SS":
            s += "SS"
        if lag:
            s += (("FS" if t == "FS" else "") + f"{lag:+d}")
        out.append(s)
    return ", ".join(out)


def start_formula(r):
    terms = []
    for p in r["preds"]:
        if p[0] == "HARD":
            d = p[1]
            return f"=DATE({d.year},{d.month},{d.day})"
        k, t, lag = p
        pr = rowof[k]
        if t == "SS":
            terms.append(f"WORKDAY(G{pr},{lag},Holidays)")
        else:
            off = 0 if r["kind"] == "M" else 1
            terms.append(f"WORKDAY(H{pr},{off + lag},Holidays)")
    return "=" + (terms[0] if len(terms) == 1 else "MAX(" + ",".join(terms) + ")")


# ----------------------------------------------------------------- workbook
wb = Workbook()
ws = wb.active
ws.title = "Project Plan"
cal = wb.create_sheet("Calendar")
wb.defined_names["Holidays"] = DefinedName("Holidays", attr_text="Calendar!$A$5:$A$60")

thin = Side(style="thin", color=GRID)
f_base = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_white = Font(name=FONT, size=10, bold=True, color="FFFFFF")

# ---- Calendar sheet
cal["A1"] = "Project Calendar - non-working days used by every date formula"
cal["A1"].font = Font(name=FONT, size=14, bold=True, color=NAVY)
cal["A2"] = ("Dates in A5:A60 are skipped by WORKDAY/NETWORKDAYS across the plan. Add a date inside that range to "
             "treat it as non-working; delete one to make it a working day. Weekends are always skipped.")
cal["A2"].font = Font(name=FONT, size=10, italic=True)
for c, h in enumerate(["Date", "Day", "Name", "Type"], 1):
    x = cal.cell(row=4, column=c, value=h)
    x.font = f_white; x.fill = PatternFill("solid", start_color=BLUE)
    x.alignment = Alignment(horizontal="center")
cal_rows = [(d, "Cisco shutdown", "Cisco Winter Shutdown (12/21/2026 - 1/3/2027)") for d in S.SHUTDOWN]
cal_rows += [(d, n, "Company / US holiday") for d, n in S.HOLIDAYS]
cal_rows.sort()
for i, (d, n, t) in enumerate(cal_rows):
    r = 5 + i
    cal.cell(row=r, column=1, value=d).number_format = "m/d/yyyy"
    cal.cell(row=r, column=2, value=d.strftime("%A"))
    cal.cell(row=r, column=3, value=n if t.startswith("Company") else "Cisco winter shutdown")
    cal.cell(row=r, column=4, value="Holiday" if t.startswith("Company") else "Shutdown")
    for c in range(1, 5):
        cal.cell(row=r, column=c).font = f_base
note_r = 5 + len(cal_rows) + 2
notes = [
    "Not applied (add above if CoH or Cisco observes them): Good Friday 3/26/2027; Veterans Day 11/11/2027 (after project end); "
    "Columbus / Indigenous Peoples' Day 10/11/2027.",
    "12/21/2026 - 1/3/2027 is the Cisco shutdown. The plan treats it as non-working for ALL parties (Cisco, Netsync and CoH), "
    "so nothing is scheduled to start, finish or be signed during it. 1/4/2027 is the first working day back.",
    "Confirm the CoH holiday list with Mark Sakowitz - the City may observe additional days (e.g., Houston-specific holidays).",
]
# notes live in column F so nothing but dates sits inside the Holidays named range (A5:A60)
cal.cell(row=4, column=6, value="Notes").font = f_white
cal.cell(row=4, column=6).fill = PatternFill("solid", start_color=BLUE)
for i, t in enumerate(notes):
    c = cal.cell(row=5 + i, column=6, value=t)
    c.font = Font(name=FONT, size=10, italic=True)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    cal.row_dimensions[5 + i].height = 44
for col, w in zip("ABCDEF", (14, 14, 52, 12, 3, 90)):
    cal.column_dimensions[col].width = w

# ---- Project Plan sheet
ws.sheet_view.showGridLines = False
ws.sheet_properties.outlinePr.summaryBelow = False
ws["A1"] = "City of Houston - Webex Contact Center Migration  |  Detailed Project Plan"
ws["A1"].font = Font(name=FONT, size=16, bold=True, color=NAVY)
ws["A2"] = (f'="PID F59190   |   Planned start: "&TEXT(G{rowof["m_start"]},"mmm d, yyyy")&"   |   Planned finish: "'
            f'&TEXT(H{rowof["m_end"]},"mmm d, yyyy")&"   |   Target: October 2027   |   Cisco shutdown 12/21/26 - 1/3/27 excluded"')
ws["A2"].font = Font(name=FONT, size=11, bold=True)
ws["A3"] = ("How it works: Start/Finish are formulas - change a Duration (col F) or a predecessor lag and every dependent date "
            "re-flows, skipping weekends, the Cisco shutdown and holidays (see Calendar sheet). Enter Status and % Complete on "
            "Task rows only; phase/group rows roll up. Use the +/- outline buttons at left to collapse to phases or groups.")
ws["A3"].font = Font(name=FONT, size=9, italic=True)

for rr, h in ((1, 24), (2, 18), (3, 30)):
    ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=12)
    ws.row_dimensions[rr].height = h
    ws.cell(row=rr, column=1).alignment = Alignment(wrap_text=True, vertical="center")

HEAD = ["ID", "Task / Milestone", "Type", "Owner", "Predecessors", "Dur (wd)", "Start", "Finish", "Status", "% Done",
        "Deliverable / Notes", "Source"]
NCOL = len(HEAD)
G0 = NCOL + 1                       # first gantt column
NWEEK = 50
WK0 = D(2026, 12, 14)
weeks = [WK0 + dt.timedelta(days=7 * i) for i in range(NWEEK)]

for c, h in enumerate(HEAD, 1):
    x = ws.cell(row=5, column=c, value=h)
    x.font = f_white; x.fill = PatternFill("solid", start_color=BLUE)
    x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[5].height = 42
# gantt headers
for i, w in enumerate(weeks):
    x = ws.cell(row=5, column=G0 + i, value=w)
    x.number_format = "m/d"
    x.font = Font(name=FONT, size=8, bold=True, color="FFFFFF")
    x.fill = PatternFill("solid", start_color=BLUE)
    x.alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
    ws.column_dimensions[L(G0 + i)].width = 2.9
# month band row 4
i = 0
shade = 0
while i < NWEEK:
    # month of the Thursday of this week (so weeks are labelled by where most of their days fall)
    m = (weeks[i] + dt.timedelta(days=3))
    j = i
    while j + 1 < NWEEK and (weeks[j + 1] + dt.timedelta(days=3)).month == m.month:
        j += 1
    ws.merge_cells(start_row=4, start_column=G0 + i, end_row=4, end_column=G0 + j)
    x = ws.cell(row=4, column=G0 + i, value=m.strftime("%b %Y") if (j - i) >= 2 else m.strftime("%b"))
    x.font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
    x.fill = PatternFill("solid", start_color=NAVY if shade % 2 == 0 else "3E6A97")
    x.alignment = Alignment(horizontal="center")
    for cc in range(G0 + i, G0 + j + 1):
        ws.cell(row=4, column=cc).fill = PatternFill("solid", start_color=NAVY if shade % 2 == 0 else "3E6A97")
    shade += 1
    i = j + 1

fill_phase = PatternFill("solid", start_color=NAVY)
fill_group = PatternFill("solid", start_color=LIGHT)
border = Border(bottom=thin)

for idx, r in enumerate(rows):
    x = FIRST + idx
    k = r["kind"]
    name = ("◆ " + r["name"]) if k == "M" else r["name"]
    vals = {1: r["id"], 2: name, 3: TYPE[k]}
    for c, v in vals.items():
        ws.cell(row=x, column=c, value=v)
    if k in ("T", "M", "S"):
        ws.cell(row=x, column=4, value=r["owner"])
        ws.cell(row=x, column=5, value=pred_text(r["preds"]) if k != "S" else pred_text(r["preds"]) + " > end")
        ws.cell(row=x, column=7, value=start_formula(r))
        if k == "T":
            ws.cell(row=x, column=6, value=r["dur"])
            ws.cell(row=x, column=8, value=f"=IF(F{x}=0,G{x},WORKDAY(G{x},F{x}-1,Holidays))")
        elif k == "M":
            ws.cell(row=x, column=6, value=0)
            ws.cell(row=x, column=8, value=f"=G{x}")
        else:
            ws.cell(row=x, column=8, value=f"=H{rowof[r['end']]}")
            ws.cell(row=x, column=6, value=f"=NETWORKDAYS(G{x},H{x},Holidays)")
        ws.cell(row=x, column=9, value="Not Started")
        ws.cell(row=x, column=10, value=0)
        ws.cell(row=x, column=11, value=r["note"])
        ws.cell(row=x, column=12, value=r["src"])
    else:
        a, b = FIRST + r["first"], FIRST + r["last"]
        ws.cell(row=x, column=7, value=f"=MIN(G{a}:G{b})")
        ws.cell(row=x, column=8, value=f"=MAX(H{a}:H{b})")
        ws.cell(row=x, column=6, value=f"=NETWORKDAYS(G{x},H{x},Holidays)")
        if k == "P" and r["id"] == "0":
            a, b = FIRST + rows.index(next(q for q in rows if q["key"] == "p1")), LAST   # overall project %
        ws.cell(row=x, column=10, value=(f'=IFERROR(SUMPRODUCT(($C${a}:$C${b}="Task")*$F${a}:$F${b}*$J${a}:$J${b})'
                                         f'/SUMPRODUCT(($C${a}:$C${b}="Task")*$F${a}:$F${b}),0)'))
        ws.cell(row=x, column=9, value=f'=IF(J{x}>=1,"Complete",IF(J{x}>0,"In Progress","Not Started"))')

    # styling
    for c in range(1, NCOL + 1):
        cell = ws.cell(row=x, column=c)
        cell.font = f_base
        cell.border = border
        cell.alignment = Alignment(vertical="center", wrap_text=(c in (2, 4, 11)))
        if k == "P":
            cell.fill = fill_phase; cell.font = f_white
        elif k == "G":
            cell.fill = fill_group; cell.font = f_bold
        elif k == "M":
            cell.font = Font(name=FONT, size=10, bold=True, color="9C5700")
    ws.cell(row=x, column=2).alignment = Alignment(vertical="center", wrap_text=True,
                                                   indent={"P": 0, "G": 1}.get(k, 3 if r["level"] == 2 else 2))
    for c in (1, 3, 5, 6, 9, 10, 12):
        ws.cell(row=x, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=(c == 5))
    for c in (7, 8):
        ws.cell(row=x, column=c).number_format = "ddd m/d/yy"
        ws.cell(row=x, column=c).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=x, column=10).number_format = "0%"
    if k != "P":
        ws.row_dimensions[x].outlineLevel = r["level"]
        # explicit height so wrapped task names / owners / notes are never clipped
        import math
        indent = {"G": 1}.get(k, 3 if r["level"] == 2 else 2)
        n_b = math.ceil(len(name) / (WIDTHS[1] * 1.0 - indent * 2.2))
        n_d = math.ceil(len(r.get("owner", "")) / (WIDTHS[3] * 1.0)) if k in ("T", "M", "S") else 1
        n_k = math.ceil(len(r.get("note", "")) / (WIDTHS[10] * 1.05)) if k in ("T", "M", "S") else 1
        ws.row_dimensions[x].height = 14 * max(1, n_b, n_d, n_k) + 2
    else:
        ws.row_dimensions[x].height = 20
    for c in range(G0, G0 + NWEEK):
        ws.cell(row=x, column=c).border = Border(bottom=Side(style="hair", color=GRID),
                                                 left=Side(style="hair", color="EEEEEE"))

# editable-cell input styling: blue font for hard-coded inputs on tasks
for idx, r in enumerate(rows):
    x = FIRST + idx
    if r["kind"] == "T":
        ws.cell(row=x, column=6).font = Font(name=FONT, size=10, color="0000FF")
    if r["kind"] in ("T", "M", "S"):
        ws.cell(row=x, column=9).font = Font(name=FONT, size=10, color="0000FF")
        ws.cell(row=x, column=10).font = Font(name=FONT, size=10, color="0000FF")

# data validation
dv = DataValidation(type="list", formula1='"Not Started,In Progress,Complete,At Risk,Blocked,On Hold"', allow_blank=True)
dv2 = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True,
                     error="Enter a value between 0% and 100%")
ws.add_data_validation(dv); ws.add_data_validation(dv2)
for idx, r in enumerate(rows):
    if r["kind"] in ("T", "M", "S"):
        dv.add(f"I{FIRST + idx}"); dv2.add(f"J{FIRST + idx}")

# status colouring
rng = f"I{FIRST}:I{LAST}"
ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Complete"'], fill=PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")))
ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"In Progress"'], fill=PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")))
ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"At Risk"'], fill=PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C")))
ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Blocked"'], fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")))

# gantt rules (relative to top-left gantt cell)
g1 = L(G0)
grid = f"{g1}{FIRST}:{L(G0 + NWEEK - 1)}{LAST}"


ws.conditional_formatting.add(grid, FormulaRule(
    formula=[f'AND($C{FIRST}="Milestone",$G{FIRST}<={g1}$5+6,$G{FIRST}>={g1}$5)'],
    fill=PatternFill("solid", start_color="F2A900", end_color="F2A900"), stopIfTrue=True))
for t, col in (("Phase", NAVY), ("Group", "5B8DB8"), ("Ongoing", "B7C9DB"), ("Task", "2E86C1")):
    ws.conditional_formatting.add(grid, FormulaRule(
        formula=[f'AND($C{FIRST}="{t}",$G{FIRST}<={g1}$5+6,$H{FIRST}>={g1}$5)'],
        fill=PatternFill("solid", start_color=col, end_color=col), stopIfTrue=True))
ws.conditional_formatting.add(grid, FormulaRule(
    formula=[f'OR({g1}$5=DATE(2026,12,21),{g1}$5=DATE(2026,12,28))'],
    fill=PatternFill("solid", start_color="E3E3E3", end_color="E3E3E3")))

# legend (row 3 right side is busy; place in gantt month row area under title)
leg = [("Phase", NAVY, "FFFFFF"), ("Group", "5B8DB8", "FFFFFF"), ("Task", "2E86C1", "FFFFFF"),
       ("Ongoing", "B7C9DB", "000000"), ("◆ Milestone", "F2A900", "000000"), ("Shutdown wk", "E3E3E3", "000000")]
for i, (t, bg, fg) in enumerate(leg):
    c = ws.cell(row=2, column=G0 + i * 5, value=t)
    ws.merge_cells(start_row=2, start_column=G0 + i * 5, end_row=2, end_column=G0 + i * 5 + 4)
    c.fill = PatternFill("solid", start_color=bg); c.font = Font(name=FONT, size=8, bold=True, color=fg)
    c.alignment = Alignment(horizontal="center")
    for cc in range(G0 + i * 5, G0 + i * 5 + 5):
        ws.cell(row=2, column=cc).fill = PatternFill("solid", start_color=bg)

for i, w in enumerate(WIDTHS, 1):
    ws.column_dimensions[L(i)].width = w
ws.freeze_panes = ws.cell(row=FIRST, column=3)
ws.auto_filter.ref = f"A5:{L(NCOL)}{LAST}"
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = "4:5"

# ----------------------------------------------------------------- Phase Summary
ps = wb.create_sheet("Phase Summary", 0)
ps.sheet_view.showGridLines = False
ps["A1"] = "City of Houston WxCC Migration - Phase Summary & Key Milestones"
ps["A1"].font = Font(name=FONT, size=16, bold=True, color=NAVY)
ps["A2"] = "PID F59190  |  Phases follow Kickoff Deck Slide 7; Plan dates are live links to the Project Plan sheet"
ps["A2"].font = Font(name=FONT, size=10, italic=True)

hdr = ["#", "Phase", "Slide 7 Start", "Slide 7 Finish", "Slide 7 Wks", "Plan Start", "Plan Finish", "Plan Wks",
       "Working Days", "What happens (Slide 7 content + added detail)"]
for c, h in enumerate(hdr, 1):
    x = ps.cell(row=4, column=c, value=h)
    x.font = f_white; x.fill = PatternFill("solid", start_color=BLUE)
    x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ps.row_dimensions[4].height = 32
s7 = {
    "p1": (D(2026, 11, 2), D(2027, 1, 15), "Kickoff & A2Q, customer prerequisites, design workshops, SDD draft & sign-off"),
    "p2": (D(2026, 12, 21), D(2027, 3, 12), "Tenant setup, 102 call flows (311, Courts/CRTS AI Agent, HPW, Enterprise), 500 agents, integrations, reporting, gateways"),
    "p3": (D(2027, 3, 15), D(2027, 4, 9), "Test readiness, system testing (Cisco), customer UAT per LOB, defect resolution, regression, sign-off"),
    "p4": (D(2027, 4, 12), D(2027, 4, 22), "Admin, Agent/Supervisor & Reporting training, 2 KT workshops (prep overlaps UAT)"),
    "p5": (D(2027, 3, 22), D(2027, 4, 23), "Runbook, wave matrix, DID/porting & gateway plans, comms, dry run, Go/No-Go"),
    "p6": (D(2027, 4, 26), D(2027, 5, 28), "4 LOB waves, each with go/no-go, cutover, 72-hr hypercare & stabilization; cutover sign-off"),
    "p7": (D(2027, 6, 1), D(2027, 6, 11), "3-day consultative support, issue resolution, Day 2 handoff, lessons learned, closure"),
}
names = {"p1": "Design & Discovery", "p2": "Build", "p3": "Validate / UAT", "p4": "Training & KT",
         "p5": "Migration Planning", "p6": "Cutover & Hypercare", "p7": "Close"}
r0 = 5
for i, key in enumerate(["p1", "p2", "p3", "p4", "p5", "p6", "p7"]):
    x = r0 + i
    pr = rowof[key]
    a, b, note = s7[key]
    vals = [i + 1, names[key], a, b, f"=(D{x}-C{x}+1)/7", f"='Project Plan'!G{pr}", f"='Project Plan'!H{pr}",
            f"=(G{x}-F{x}+1)/7", f"='Project Plan'!F{pr}", note]
    for c, v in enumerate(vals, 1):
        cell = ps.cell(row=x, column=c, value=v)
        cell.font = f_bold if c == 2 else f_base
        cell.border = Border(bottom=thin)
        cell.alignment = Alignment(vertical="center", wrap_text=(c == 10), horizontal="left" if c in (2, 10) else "center")
        if c in (3, 4, 6, 7):
            cell.number_format = "ddd m/d/yy"
        if c in (5, 8):
            cell.number_format = "0.0"
    ps.row_dimensions[x].height = 30
tot = r0 + 9
ps.cell(row=tot - 2, column=2, value="Slide 7 note: the deck prints Phase 1 as \"Nov 2 - Jan 15, 2026\"; read here as Jan 15, 2027.").font = Font(name=FONT, size=9, italic=True)
labels = [("Project start", f"='Project Plan'!G{rowof['m_start']}", "ddd m/d/yy"),
          ("Project finish", f"='Project Plan'!H{rowof['m_end']}", "ddd m/d/yy"),
          ("Total working days", f"=NETWORKDAYS(F{tot},F{tot+1},Holidays)", "0"),
          ("Total calendar weeks (incl. shutdown)", f"=(F{tot+1}-F{tot}+1)/7", "0.0"),
          ("Target: complete in October 2027", f'=IF(F{tot+1}<=DATE(2027,10,31),"MET - finish is "&(DATE(2027,10,29)-F{tot+1})&" calendar days before Oct 29","OVER TARGET - review plan")', "General")]
for i, (lab, f, nf) in enumerate(labels):
    x = tot + i
    ps.merge_cells(start_row=x, start_column=2, end_row=x, end_column=4)
    ps.cell(row=x, column=2, value=lab).font = f_bold
    v = ps.cell(row=x, column=6, value=f)
    v.font = f_bold; v.number_format = nf; v.alignment = Alignment(horizontal="left")

mr = tot + len(labels) + 2
ps.cell(row=mr, column=2, value="Key Milestones").font = Font(name=FONT, size=13, bold=True, color=NAVY)
for c, h in ((2, "Milestone"), (6, "Date"), (7, "Owner")):
    x = ps.cell(row=mr + 1, column=c, value=h)
for c in range(2, 11):
    x = ps.cell(row=mr + 1, column=c)
    x.font = f_white; x.fill = PatternFill("solid", start_color=BLUE)
i = 0
for r in rows:
    if r["kind"] == "M":
        x = mr + 2 + i
        ps.merge_cells(start_row=x, start_column=2, end_row=x, end_column=5)
        ps.cell(row=x, column=2, value=r["name"]).font = f_base
        d = ps.cell(row=x, column=6, value=f"='Project Plan'!G{rowof[r['key']]}")
        d.number_format = "ddd m/d/yy"; d.font = f_bold; d.alignment = Alignment(horizontal="center")
        ps.merge_cells(start_row=x, start_column=7, end_row=x, end_column=9)
        ps.cell(row=x, column=7, value=r["owner"]).font = f_base
        for c in range(2, 10):
            ps.cell(row=x, column=c).border = Border(bottom=thin)
        i += 1

for col, w in zip("ABCDEFGHIJ", (4, 24, 14, 14, 10, 14, 14, 9, 10, 82)):
    ps.column_dimensions[col].width = w

# ----------------------------------------------------------------- Assumptions & Notes
an = wb.create_sheet("Assumptions & Notes")
an.sheet_view.showGridLines = False
an["A1"] = "Assumptions, Open Decisions & Source Mapping"
an["A1"].font = Font(name=FONT, size=16, bold=True, color=NAVY)
r = 3


def section(title):
    global r
    c = an.cell(row=r, column=1, value=title)
    c.font = f_white; c.fill = PatternFill("solid", start_color=BLUE)
    an.cell(row=r, column=2).fill = PatternFill("solid", start_color=BLUE)
    r += 1


def line(a, b=None, bold=False):
    global r
    x = an.cell(row=r, column=1, value=a); x.font = f_bold if bold else f_base
    x.alignment = Alignment(wrap_text=True, vertical="top")
    if b is not None:
        y = an.cell(row=r, column=2, value=b); y.font = f_base; y.alignment = Alignment(wrap_text=True, vertical="top")
    r += 1


section("Scheduling assumptions")
for t in [
    "Project starts Tue 12/15/2026 and is targeted to complete in October 2027 (PMO Workbook baseline: 10/30/2027).",
    "Cisco shutdown 12/21/2026 - 1/3/2027 is non-working for all parties; first day back is Mon 1/4/2027. Other holidays are on the Calendar sheet.",
    "Durations are working days for a single remote Cisco team (two dedicated engineers + AI/Flow SME) working local business hours 9-5 (Slide 16). LOB build streams are sequenced so two engineers are not double-booked.",
    "Phase order and content follow Slide 7. Because the start moved to 12/15 and the finish to October 2027, phases are longer than Slide 7's high-level dates (~48 weeks vs ~32 weeks); the increase is spread across Build, Validate and Cutover rather than added at the end.",
    "Build tasks that depend on call-flow design start after SDD draft v1 (build-at-risk) so Build overlaps Design as in Slide 7; SATP, UAT and go-to-test remain gated on the signed SDD.",
    "Cutover waves are spaced two weeks apart (go/no-go, cutover, 72-hr hypercare, stabilization) to protect production call centers. Wave order shown (Enterprise pilot > Courts > HPW > 311) is a PROPOSAL - confirm with CoH during Migration Planning.",
    "Number porting and gateway configuration are customer/partner-owned (Slide 15); porting carrier lead times are assumed at 15 working days and should be validated with the carrier early.",
    "Statuses are all 'Not Started': work already done pre-plan (kickoff, early A2Q) is not credited. Enter % Complete on Task rows to roll progress up.",
]:
    line(t); an.merge_cells(start_row=r - 1, start_column=1, end_row=r - 1, end_column=2)
    an.row_dimensions[r - 1].height = 44
r += 1
section("Open decisions that affect dates (Slide 9)")
for a, b in [("WFM", "Teleopti vs Calabrio / custom connector - demo needed (Netsync). Drives task " + ids["wfm_conf"] + "."),
             ("Call recording / WFO", "Eleveo vs Calabrio vs native 30-day vs future WFO - decision needed (Cisco Acct / Netsync). Drives " + ids["rec_conf"] + "."),
             ("CRM", "Platform not yet confirmed (Dynamics 365 demo). Drives " + ids["crm_conf"] + "."),
             ("Payment API", "WU/ACI API - proxy or public? Access path needed. Drives " + ids["hpw_api"] + "."),
             ("Courts outbound campaigns", "Listed on Slide 5 but not in the Slide 6 scope list - confirm before building " + ids["ai_out"] + "."),
             ("Journey ID middleware", "Contact list says to be quoted separately - not in this plan; raise a Change Request if required."),
             ("City fiscal target", "PMO Workbook records a City leadership fiscal target of 07/01/2027; this plan does not meet it (cutover completes " + "in Q3/Q4). Align expectations with the Executive Sponsor.")]:
    line(a, b, bold=False); an.cell(row=r - 1, column=1).font = f_bold
r += 1
section("How Slides 17 & 18 (Webex Setup Assist deployment flow) were factored in")
for a, b in [
    ("Slide 18 - initial tenant validation", f"Task {ids['tenant_val']}"),
    ("Slide 18 - schedule intro call / discovery workshops", f"Tasks {ids['ws_prep']} - {ids['ws_notes']}"),
    ("Slide 18 - share / fill / review Solution Requirements Questionnaire & Data Gathering Doc", f"Tasks {ids['req_share']}, {ids['req_fill']}, {ids['req_review']}"),
    ("Slide 18 - establish connectivity; add Cisco/partner as Control Hub & IMI Connect admin", f"Task {ids['ctrl_hub']}"),
    ("Slide 18 - UC/PSTN, CPE, agent desktop, integration/add-on readiness", f"Tasks {ids['pstn_ready']}, {ids['gw_inv']}, {ids['agent_ready']}, {ids['integ_ready']}; milestone {ids['m_prereq']}"),
    ("Slide 18 - GCP readiness (TTS) and audio prompts / .wav files", f"Tasks {ids['gcp']}, {ids['prompts_req']}, {ids['prompts_deliver']}; build tasks {ids['b_tts']}, {ids['b_prompts']}"),
    ("Slide 18 - approve project plan & discovery documents", f"Task {ids['plan_approve']}"),
    ("Slide 18 - solution design incl. migration strategy & cutover plan", f"Group {ids['g15']}"),
    ("Slide 17 - WxCC tenant readiness / core configs", f"Groups {ids['g21']}, {ids['g23']}"),
    ("Slide 17 - agents onboard / activate", f"Group {ids['g22']}; activation per wave in tasks {ids['w1_pre']} etc."),
    ("Slide 17 - app call flows", f"Groups {ids['g24']} - {ids['g27']}"),
    ("Slide 17 - test plan, system tests (Cisco), UAT (customer)", f"Tasks {ids['satp']}, Group {ids['g32']}, Group {ids['g33']}"),
    ("Slide 17 - agent/sup training; cut-over plan; LOB/site phased migration", f"Group {ids['g42']}; Task {ids['mg_runbook']}; Phase 6 waves"),
    ("Slide 17 - Day 1 support / Day 2 operations", f"72-hr hypercare tasks per wave; Task {ids['day2']}"),
    ("Not carried over", "Slide 17's 5-month sample durations - the slide states it is NOT an actual project plan; only its structure was used."),
]:
    line(a, b)
r += 1
section("Source column key")
for a, b in [("Slide n", "COH_WxCC_Kickoff_F59190 deck"), ("PMO WB x.y", "Task x.y in PMO_Workbook_TX_COH_WxCC_F59190_Master (Condensed Project Plan) - dates re-flowed"),
             ("PM", "Added by PM for governance / closure")]:
    line(a, b)
an.column_dimensions["A"].width = 70
an.column_dimensions["B"].width = 90

wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT, "rows:", len(rows), "last row:", LAST)
