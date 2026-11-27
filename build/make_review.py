"""Write the CGIAR-role review workbook from data/stocktake.json."""
import json, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

d = json.load(open(sys.argv[1]))["innovations"]
rows = [r for r in d if r["cgiar"]]
order = {"Proposed (to verify)": 0, "Team classification": 1}
rows.sort(key=lambda r: (order.get(r["roleBasis"], 2), 0 if r["roleConflict"] else 1, r["group"], int(r["id"]) if r["id"].isdigit() else 0))

wb = Workbook(); ws = wb.active; ws.title = "Role review"
hdr = ["ID", "Innovation", "Sector", "CGIAR centre(s)", "Proposed role", "Basis", "Reason", "Conflict to check",
       "Germplasm origin", "Genetic line", "Parental line", "CGIAR institute (workbook)", "Workshop notes", "Team decision", "Team comment"]
ws.append(hdr)
for r in rows:
    ws.append([int(r["id"]) if r["id"].isdigit() else r["id"], r["name"], r["group"], "; ".join(r["centers"]), r["cgRole"],
               r["roleBasis"], r["roleWhy"], r["roleConflict"], r["origin"], r["line"], r["parents"], r["cgRaw"], " ".join(r["workshop"]["notes"]) if r.get("workshop") else "", "", ""])
GREEN, MINT = "06604B", "E2F3EE"
for c in ws[1]:
    c.font = Font(bold=True, color="FFFFFF", name="Calibri"); c.fill = PatternFill("solid", fgColor=GREEN)
    c.alignment = Alignment(wrap_text=True, vertical="center")
widths = [7, 30, 16, 16, 20, 18, 50, 40, 40, 20, 26, 40, 36, 22, 30]
for i, w in enumerate(widths): ws.column_dimensions[chr(65 + i)].width = w
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(wrap_text=True, vertical="top"); c.font = Font(name="Calibri", size=10)
    row[13].fill = PatternFill("solid", fgColor="FFF7D6"); row[14].fill = PatternFill("solid", fgColor="FFF7D6")
n = ws.max_row
dv = DataValidation(type="list", formula1='"Direct (development),Indirect (parent line),Dissemination,CGIAR-linked,None identified"', allow_blank=True)
dv.error = "Choose one of the five roles"; dv.prompt = "Leave blank to accept the proposed role"
ws.add_data_validation(dv); dv.add(f"N2:N{n}")
ws.conditional_formatting.add(f"H2:H{n}", FormulaRule(formula=['LEN($H2)>0'], fill=PatternFill("solid", fgColor="FDE2D6")))
ws.freeze_panes = "C2"; ws.auto_filter.ref = f"A1:O{n}"

g = wb.create_sheet("How to use")
for line in [
    ["CGIAR role review – MIXTAPE Bangladesh stocktake"],
    [""],
    ["One row per innovation that names a CGIAR centre. Rows to check first are at the top: proposed roles, with conflicts highlighted."],
    ["To accept the proposed role, leave 'Team decision' blank. To change it, pick a role from the dropdown and add a short comment."],
    ["Return this file and the site will use the team's decisions, marked as 'Team review'."],
    [""],
    ["Definitions (SPIA-aligned)"],
    ["Direct (development)", "The released variety/strain is a CGIAR cross, line or selection; or CGIAR developed the technology."],
    ["Indirect (parent line)", "A CGIAR line or variety was used as a parent, progenitor or mutation source."],
    ["Dissemination", "CGIAR distributed or facilitated the variety, or helped scale the technology."],
    ["CGIAR-linked", "A CGIAR centre was involved, but its role is unclear."],
    ["None identified", "No CGIAR role."],
    [""],
    ["Basis"],
    ["Team classification", "Taken from the workbook's release-classification column."],
    ["Proposed (to verify)", "Read from germplasm origin, line, pedigree and CGIAR text, or assigned by hand for technologies."],
    ["Conflict to check", "The workbook's release classification says no CGIAR role, but the entry names a CGIAR line or centre."],
]:
    g.append(line)
g["A1"].font = Font(bold=True, size=14, color=GREEN, name="Calibri")
for c in ("A7", "A14"): g[c].font = Font(bold=True, color=GREEN, name="Calibri")
g.column_dimensions["A"].width = 26; g.column_dimensions["B"].width = 110
wb.move_sheet("How to use", offset=-1)
wb.save(sys.argv[2])
print(len(rows), "rows")
