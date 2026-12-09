"""Build the offline Competency Studio (single HTML file) from the manpower workbook.

usage: python3 scripts/build_competency.py "data/2027 - Manpower Tracking.xlsx" "Competency Studio.html"
Staff come from SETTINGS (staff list: name, unit, type) and FREELANCE 2027 (column B).
"""
import json, os, sys
import openpyxl

SRC = sys.argv[1] if len(sys.argv) > 1 else "data/2027 - Manpower Tracking.xlsx"
OUT = sys.argv[2] if len(sys.argv) > 2 else "Competency Studio.html"
TPL = os.path.join(os.path.dirname(__file__), "..", "competency", "studio.template.html")

wb = openpyxl.load_workbook(SRC, data_only=True)
staff, seen = [], set()

def add(name, group):
    n = " ".join(str(name).upper().split())
    if n and n not in seen:
        seen.add(n)
        staff.append({"name": n, "group": group})

st = wb["SETTINGS"]
hdr = next(r for r in range(1, 30) if st.cell(r, 2).value == "STAFF NAME")
for r in range(hdr + 1, st.max_row + 1):
    no, name, unit, typ = (st.cell(r, c).value for c in range(1, 5))
    if isinstance(no, int) and isinstance(name, str) and name.strip():
        add(name, f"{unit or 'STAFF'} · {typ or ''}".strip(" ·"))

fl = wb["FREELANCE 2027"]
for r in range(1, fl.max_row + 1):
    no, name = fl.cell(r, 1).value, fl.cell(r, 2).value
    if isinstance(no, int) and isinstance(name, str) and name.strip():
        add(name, "FREELANCE")

html = open(TPL, encoding="utf-8").read()
html = html.replace("/*__STAFF__*/[]", json.dumps(staff, ensure_ascii=False))
html = html.replace('/*__SOURCE__*/""', json.dumps(os.path.basename(SRC)))
open(OUT, "w", encoding="utf-8").write(html)
groups = {}
for s in staff:
    groups[s["group"]] = groups.get(s["group"], 0) + 1
print(OUT, len(staff), "staff", groups)
