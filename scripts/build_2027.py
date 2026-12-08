"""Build the 2027 Manpower Tracking workbook (4 tabs, English).

Usage:  python3 scripts/build_2027.py "2027 - Manpower Tracking.xlsx"
Tabs: SCHEDULE 2027 | UTILIZATION | SUMMARY | SETTINGS
"""
import openpyxl, sys, datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import FormulaRule, ColorScaleRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList

OUT = sys.argv[1] if len(sys.argv) > 1 else "2027 - Manpower Tracking.xlsx"
YEAR = 2027

# Inspection Service Line + HSE from the 2026 FULLTIMER grid (resigned staff and SMD left out).
# type OFFICE = the yellow "office staff" in the 2026 utilisation summary; highlighted in SUMMARY.
STAFF = [
    # office based
    ("HAFIZUL ALI", "INSPECTION", "OFFICE"), ("MUHAMMAD SYAMEER", "INSPECTION", "OFFICE"),
    ("MOHAMAD NIZAM", "INSPECTION", "OFFICE"), ("MUHAMMAD EIZAZ FAHMY", "INSPECTION", "OFFICE"),
    ("SHAHRIN", "INSPECTION", "OFFICE"), ("RATHINES", "INSPECTION", "OFFICE"),
    ("HUDES", "INSPECTION", "OFFICE"), ("IZZUDIN", "INSPECTION", "OFFICE"),
    None,  # gap row
    # site based
    ("RADZI", "INSPECTION", "SITE"), ("BAIJURI BIN BAGAT", "INSPECTION", "SITE"),
    ("PATVINDERJIT", "INSPECTION", "SITE"), ("AMIR RUSYDI", "INSPECTION", "SITE"), ("AIMAN ALIAS", "INSPECTION", "SITE"),
    ("KHAIRUL FIKRI", "INSPECTION", "SITE"), ("NATHANIEL NGAU WAN", "INSPECTION", "SITE"),
    ("CARL RYAN KANYAN BALAN", "INSPECTION", "SITE"), ("ADAM ISMAIL PUTRA BIN MOHD NASIR", "INSPECTION", "SITE"),
    ("MOHAMMAD ASRASH NAZMI BIN SAZLI", "INSPECTION", "SITE"), ("MUHAMMAD BIN MOHD SHAH HILLMY", "INSPECTION", "SITE"),
    ("MOHD AZUAN BIN ABD AZIZ", "INSPECTION", "SITE"), ("MOHD AZHAR BIN MOHAMAD", "INSPECTION", "SITE"),
    ("AFIF FAKHRI BIN JAFFRI", "INSPECTION", "SITE"), ("MUHAMMAD SYABIL BIN SHUHAIMI", "INSPECTION", "SITE"),
    None,  # gap row
    # HSE
    ("JAWIN BAJING", "HSE", "OFFICE"), ("NURUL SYUHADA BINTI OMAR", "HSE", "OFFICE"),
]
CAP = 32
SEP = {i for i, x in enumerate(STAFF) if x is None}   # blank separator rows between groups
_S = sorted(SEP)
GROUPS = [("OFFICE BASED", "D8E4BC", "C4D79B"), ("SITE BASED", "FCE4D6", "F8CBAD"), ("HSE", "E4DFEC", "CCC0DA")]  # (label, name fill, no fill)
def GRP(i):
    """Colour group of staff row i (office / site / HSE), None for separators and empty rows."""
    if i in SEP or i >= len(STAFF): return None
    return GROUPS[sum(1 for k in _S if k < i)]

HOLIDAYS = [  # source: kalendar.ecentral.my/kalendar-2027 (Jadual Hari Kelepasan Am 2027, Bahagian Kabinet JPM) - national + Selangor
    ("2027-01-01", "New Year", "Selangor"), ("2027-01-22", "Thaipusam", "Selangor"),
    ("2027-02-06", "Chinese New Year", "National"), ("2027-02-07", "CNY Day 2", "National"),
    ("2027-02-08", "CNY (replace)", "Selangor"), ("2027-02-24", "Nuzul Al-Quran", "Selangor"),
    ("2027-03-10", "Hari Raya", "National"), ("2027-03-11", "Raya Day 2", "National"),
    ("2027-05-01", "Labour Day", "National"), ("2027-05-17", "Hari Raya Haji", "National"),
    ("2027-05-20", "Wesak Day", "National"), ("2027-06-06", "Awal Muharram", "National"),
    ("2027-06-07", "Agong's Bday", "National"), ("2027-06-08", "Awal Muharram (replace)", "Selangor"),
    ("2027-08-15", "Maulidur Rasul", "National"), ("2027-08-16", "Maulidur Rasul (replace)", "Selangor"),
    ("2027-08-31", "National Day", "National"), ("2027-09-16", "Malaysia Day", "National"),
    ("2027-10-28", "Deepavali", "Selangor"), ("2027-12-11", "Sultan Selangor Bday", "Selangor"),
    ("2027-12-25", "Christmas Day", "National"),
]
HDATES = {datetime.date.fromisoformat(d) for d, _, _ in HOLIDAYS}

CODES = [("MOB", "Mobilization to site", "MOB"), ("DEMOB", "Demobilization from site", "MOB"),
         ("OFFICE", "In office (not at site)", "OFF"), ("TRAINING/COURSE", "Training or course", "TRN"),
         ("A/L", "Annual leave", "LEAVE"), ("MC", "Medical leave (MC)", "MC")]
MONTHS = ["JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"]
SHORT = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
DAYN = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

# ------------------------------------------------------------------ style
AR = "Arial"
ORG, BLK, DARK = "E35205", "333333", "424242"   # Applus theme: black / orange / white
NAVY, SLATE, INK, MUTED, LINE, BG = BLK, DARK, "1F2937", "6B7280", "8C8C8C", "FFFFFF"
ACCENT = BLK
ORG_LT = "F58A4B"
OFFDAY = "EBEBEB"   # weekend / public holiday column shade
COL = {  # (fill, text)
    "JOB": ("C9EBD3", "14532D"), "MOB": ("E7E5E4", "44403C"), "REPORT": ("E5D9F5", "5B21B6"),
    "OFFICE": ("E5E7EB", "374151"), "TRAIN": ("FCEBB6", "78350F"), "LEAVE": ("F9D3C0", "9A3412"),
    "MC": ("F8C4C4", "991B1B"), "OFF": ("EFE3C8", "6B4F1D"), "TRN": ("E9D8F2", "6B2E8A")}

def F(sz=9, b=False, c=INK, i=False): return Font(name=AR, size=sz, bold=b, color=c, italic=i, underline=None)
def FL(c): return PatternFill("solid", fgColor="FF" + c, bgColor="FF" + c)   # bgColor needed for Excel CF fills
sd = Side(style="thin", color=LINE)
BOX = Border(left=sd, right=sd, top=sd, bottom=sd)
HB = Border(left=Side(style="thin", color="555555"), right=Side(style="thin", color="555555"))
C = Alignment(horizontal="center", vertical="center")
CW = Alignment(horizontal="center", vertical="center", wrap_text=True)
LT = Alignment(horizontal="left", vertical="center", indent=1)
NAME_AL = Alignment(horizontal="left", vertical="center", indent=1, shrink_to_fit=True)
INPUT = FL("FFF8E1")

def put(ws, ref, v=None, f=None, fl=None, al=None, nf=None, bd=None):
    c = ws[ref]
    if v is not None: c.value = v
    c.font = f or F()
    if fl: c.fill = fl
    if al: c.alignment = al
    if nf: c.number_format = nf
    if bd: c.border = bd
    return c
def band(ws, title, sub, last_col):
    """Navy title band on rows 1-2."""
    for c in range(1, last_col + 1):
        ws.cell(1, c).fill = FL(NAVY); ws.cell(2, c).fill = FL(NAVY)
    put(ws, "A1", title, F(16, True, "FFFFFF"), FL(NAVY), Alignment(horizontal="left", vertical="bottom", indent=1))
    put(ws, "A2", sub, F(9, False, ORG_LT), FL(NAVY), Alignment(horizontal="left", vertical="top", indent=1))
    for c in range(1, last_col + 1): ws.cell(2, c).border = Border(bottom=Side(style="thick", color=ORG))
    ws.row_dimensions[1].height = 28; ws.row_dimensions[2].height = 18
def jump(ws, ref, text, loc, bg=SLATE, fg="FFFFFF"):
    c = put(ws, ref, text, F(9, True, fg), FL(bg), C)
    c.hyperlink = Hyperlink(ref=ref, location=loc, display=text)
def section(ws, ref, text, span_to):
    put(ws, ref, text, F(10, True, ORG), al=Alignment(vertical="bottom"))
    r = ws[ref].row
    for c in range(ws[ref].column, span_to + 1):
        ws.cell(r, c).border = Border(bottom=Side(style="medium", color=BLK))

wb = openpyxl.Workbook()
js = wb.active; js.title = "SCHEDULE 2027"
ut = wb.create_sheet("UTILIZATION")
sm = wb.create_sheet("SUMMARY")
st = wb.create_sheet("SETTINGS")
fj = wb.create_sheet("FREELANCE 2027")
for ws in (js, ut, sm, st): ws.sheet_view.showGridLines = False

# ================================================================== SETTINGS
st.sheet_properties.tabColor = BLK
for k, w in {"A": 6, "B": 40, "C": 14, "D": 11, "E": 3, "F": 15, "G": 32, "H": 13, "I": 3, "J": 18, "K": 32}.items():
    st.column_dimensions[k].width = w
band(st, "SETTINGS", "Yellow cells can be edited. Names typed here appear in every month of the schedule.", 11)
put(st, "A4", "Year", F(9, True, MUTED), al=LT); put(st, "B4", YEAR, F(11, True, ORG), al=LT, nf="0")
put(st, "A5", "Utilization target", F(9, True, MUTED), al=LT)
put(st, "B5", 0.8, F(11, True, "1F2937"), INPUT, LT, "0%", BOX)
wb.defined_names["Tahun"] = DefinedName("Tahun", attr_text="SETTINGS!$B$4")
wb.defined_names["Target"] = DefinedName("Target", attr_text="SETTINGS!$B$5")

section(st, "A7", "STAFF LIST", 4)
for i, h in enumerate(["NO", "STAFF NAME", "UNIT", "TYPE"]):
    put(st, f"{'ABCD'[i]}8", h, F(9, True, "FFFFFF"), FL(NAVY), C)
S0 = 9
for i in range(CAP):
    r = S0 + i
    put(st, f"A{r}", f'=IF(B{r}="","",COUNTA($B${S0}:B{r}))', F(9, False, MUTED), al=C, bd=BOX)
    for c in "BCD": put(st, f"{c}{r}", None, F(9, False, "1F2937"), INPUT, LT if c == "B" else C, None, BOX)
    if i in SEP: st.row_dimensions[r].height = 8
    if i < len(STAFF) and STAFF[i]: st[f"B{r}"].value, st[f"C{r}"].value, st[f"D{r}"].value = STAFF[i]
S1 = S0 + CAP - 1
put(st, f"B{S1+1}", "New staff: type in an empty row. Staff who leave: delete the name.", F(8, False, MUTED, True))
put(st, f"B{S1+2}", "Name colours: green = office, orange = site, purple = HSE. All staff count in utilization.", F(8, False, MUTED, True))
dv = DataValidation(type="list", formula1='"INSPECTION,HSE"', allow_blank=True, showErrorMessage=False); st.add_data_validation(dv); dv.add(f"C{S0}:C{S1}")
dv = DataValidation(type="list", formula1='"SITE,OFFICE"', allow_blank=True); st.add_data_validation(dv); dv.add(f"D{S0}:D{S1}")

section(st, "F7", "PUBLIC HOLIDAYS " + str(YEAR), 8)
for i, h in enumerate(["DATE", "HOLIDAY", "NOTE"]):
    put(st, f"{'FGH'[i]}8", h, F(9, True, "FFFFFF"), FL(NAVY), C)
H0, H1 = 9, 38
for i in range(H1 - H0 + 1):
    r = H0 + i
    put(st, f"F{r}", None, F(9, False, "1F2937"), INPUT, C, "ddd, dd mmm yyyy", BOX)
    put(st, f"G{r}", None, F(9, False, "1F2937"), INPUT, LT, None, BOX)
    put(st, f"H{r}", None, F(8, False, MUTED, True), INPUT, C, None, BOX)
    if i < len(HOLIDAYS):
        d, n, note = HOLIDAYS[i]
        st[f"F{r}"].value = datetime.datetime.fromisoformat(d); st[f"G{r}"].value = n; st[f"H{r}"].value = note or None
put(st, f"F{H1+1}", "Source: Jadual Hari Kelepasan Am 2027 (Bahagian Kabinet, JPM) via kalendar.ecentral.my.", F(8, False, MUTED, True))
put(st, f"F{H1+2}", "National = whole Malaysia. Selangor = Selangor state holiday / replacement day.", F(8, False, MUTED, True))
wb.defined_names["Holidays"] = DefinedName("Holidays", attr_text=f"SETTINGS!$F${H0}:$F${H1}")
wb.defined_names["HolidayName"] = DefinedName("HolidayName", attr_text=f"SETTINGS!$G${H0}:$G${H1}")

section(st, "J7", "STATUS CODES", 11)
put(st, "J8", "CODE", F(9, True, "FFFFFF"), FL(NAVY), C); put(st, "K8", "MEANING", F(9, True, "FFFFFF"), FL(NAVY), C)
put(st, "J9", "Project No (type)", F(9, True, COL["JOB"][1]), FL(COL["JOB"][0]), C, None, BOX)
put(st, "K9", "Type the project no. yourself, e.g. AM-P-27-001", al=LT, bd=BOX)
for i, (k, m, g) in enumerate(CODES):
    r = 10 + i
    put(st, f"J{r}", k, F(9, True, COL[g][1]), FL(COL[g][0]), C, None, BOX)
    put(st, f"K{r}", m, al=LT, bd=BOX)
CODE_R1 = 9 + len(CODES)
wb.defined_names["CodeList"] = DefinedName("CodeList", attr_text=f"SETTINGS!$J$10:$J${CODE_R1}")
r = CODE_R1 + 2
for t in ["Utilization = (project + MOB/DEMOB days)", "   ÷ (days in month − A/L − MC).", "Office & Training are counted but not in utilization.", "HALF A/L also works (counts 0.5 day leave).",
          "Days in month = all calendar days (weekends included)."]:
    put(st, f"J{r}", t, F(8, False, MUTED, True)); r += 1

# ================================================================== SCHEDULE 2027  (Jan..Dec side by side)
js.sheet_view.zoomScale = 90
js.sheet_properties.tabColor = ORG
KEYS = ["PROJ", "MOB", "AL", "MC", "OFF", "TRN"]
R0 = 9; R1 = R0 + CAP - 1              # staff rows (row R0+i = SETTINGS row S0+i)
MSTART, MEND = [], []
col = 3
for m in range(12):
    nd = (datetime.date(YEAR + (m == 11), (m + 1) % 12 + 1, 1) - datetime.date(YEAR, m + 1, 1)).days
    MSTART.append(col); MEND.append(col + nd - 1); col += nd + 1        # +1 = gap column between months
TOT0 = col                              # visible year totals
TKEYS = ["WORK", "OFF", "TRN", "AL", "MC"]          # WORK = project + MOB/DEMOB
TOT = {k: L(TOT0 + i) for i, k in enumerate(TKEYS)}
HLP0 = TOT0 + len(TKEYS) + 1             # hidden per-month helper columns
def HCOL(key, m): return L(HLP0 + m * len(KEYS) + KEYS.index(key))
LASTC = TOT0 + len(TKEYS) - 1
js.column_dimensions["A"].width = 5
js.column_dimensions["B"].width = 34
for m in range(12):
    for c in range(MSTART[m], MEND[m] + 1): js.column_dimensions[L(c)].width = 11
    js.column_dimensions[L(MEND[m] + 1)].width = 2.5
for k in TOT.values(): js.column_dimensions[k].width = 11
js.column_dimensions[TOT["WORK"]].width = 20
for c in range(HLP0, HLP0 + 12 * len(KEYS)): js.column_dimensions[L(c)].hidden = True
band(js, f"MANPOWER SCHEDULE {YEAR}", "Pick a code from the drop-down or type the project no. Grey = weekend / public holiday (holiday name shown under the date, list in SETTINGS).", LASTC)
for r in (3, 4, 5):          # light toolbar strip under the title, full width
    for c in range(1, LASTC + 1): js.cell(r, c).fill = FL(BG)
js["A1"].font = F(13, True, "FFFFFF"); js["A2"].font = F(8, False, ORG_LT)
js.row_dimensions[1].height = 20; js.row_dimensions[2].height = 13
put(js, "B3", "Go to month  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
for m in range(12):
    jump(js, f"{L(3 + m)}3", SHORT[m], f"'SCHEDULE 2027'!{L(MSTART[m])}6")
jump(js, f"{L(16)}3", "TOTAL", f"'SCHEDULE 2027'!{TOT['WORK']}6", ORG)
js.row_dimensions[3].height = 16
put(js, "B4", "Legend  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
for j, (t, k) in enumerate([("PROJECT NO", "JOB"), ("MOB / DEMOB", "MOB"), ("OFFICE", "OFF"), ("TRAINING", "TRN"), ("A/L", "LEAVE"), ("MC", "MC")]):
    put(js, f"{L(3 + j)}4", t, F(8, True, COL[k][1]), FL(COL[k][0]), C)
put(js, f"{L(9)}4", "WEEKEND / PH", F(8, True, "404040"), FL(OFFDAY), C)
js.row_dimensions[4].height = 15
# left header
put(js, "A6", None, fl=FL(ORG)); put(js, "B6", None, fl=FL(ORG))
put(js, "A7", "NO", F(9, True, "FFFFFF"), FL(NAVY), C); put(js, "B7", "NAME", F(9, True, "FFFFFF"), FL(NAVY), LT)
put(js, "A8", None, fl=FL(SLATE)); put(js, "B8", None, fl=FL(SLATE))
js.row_dimensions[6].height = 20; js.row_dimensions[7].height = 18; js.row_dimensions[8].height = 26
js.freeze_panes = f"C{R0}"

dv = DataValidation(type="list", formula1="=CodeList", allow_blank=True, showErrorMessage=False)
js.add_data_validation(dv)
def cnt(rng, pats): return "+".join(f'COUNTIF({rng},"{p}")' for p in pats)
LEAVE = ["A/L*", "C/L*", "U/L*", "P/L*", "M/L*", "B/L*", "S/L*", "MC", "MC *", "H/L*"]
cf = js.conditional_formatting
for m in range(12):
    k = m + 1; c0, c1 = L(MSTART[m]), L(MEND[m])
    put(js, f"{c0}6", f'="{MONTHS[m]} "&Tahun', F(12, True, "FFFFFF"), FL(ORG), C)
    g = MEND[m] + 1          # gap column after the month: navy in header, light in body
    for r in (6, 7, 8): js.cell(r, g).fill = FL(BLK)
    for r in range(R0, R1 + 1): js.cell(r, g).fill = FL(BLK)
    for c in range(MSTART[m] + 1, MEND[m] + 1): js.cell(6, c).fill = FL(ORG)
    js.merge_cells(f"{c0}6:{c1}6")
    for d, cc in enumerate(range(MSTART[m], MEND[m] + 1), start=1):
        c = L(cc)
        put(js, f"{c}7", f"=DATE(Tahun,{k},{d})", F(11, True, "FFFFFF"), FL(NAVY), C, "d", HB)
        put(js, f"{c}8", f'=IFERROR(INDEX(HolidayName,MATCH({c}7,Holidays,0)),CHOOSE(WEEKDAY({c}7,2),"Mon","Tue","Wed","Thu","Fri","Sat","Sun"))', F(8, True, ORG_LT), FL(SLATE), CW, None, HB)
        for r in range(R0, R1 + 1):
            cell = js.cell(r, cc)
            cell.font = F(9); cell.border = BOX
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    grid = f"{c0}{R0}:{c1}{R1}"; tl = f"{c0}{R0}"
    dv.add(grid)
    for k_ in SEP:   # separator rows stay solid black, even on weekends / holidays
        cf.add(f"{c0}{R0+k_}:{c1}{R0+k_}", FormulaRule(formula=["TRUE"], fill=FL(BLK), stopIfTrue=True))
    cf.add(grid, FormulaRule(formula=[f'OR(UPPER({tl})="MC",LEFT({tl},3)="MC ",LEFT({tl},3)="S/L",LEFT({tl},3)="H/L")'], fill=FL(COL["MC"][0]), font=Font(color="FF" + COL["MC"][1], bold=True), stopIfTrue=True))
    for pats, key in [(["A/L", "HALF", "C/L", "U/L", "P/L", "M/L", "B/L"], "LEAVE"), (["MOB", "DEMOB"], "MOB"), (["OFFICE", "WFH"], "OFF"), (["TRAINING", "COURSE"], "TRN")]:
        cond = "OR(" + ",".join(f'LEFT({tl},{len(p)})="{p}"' for p in pats) + ")"
        cf.add(grid, FormulaRule(formula=[cond], fill=FL(COL[key][0]), font=Font(color="FF" + COL[key][1], bold=True), stopIfTrue=True))
    cf.add(grid, FormulaRule(formula=[f'{tl}<>""'], fill=FL(COL["JOB"][0]), font=Font(color="FF" + COL["JOB"][1], bold=True), stopIfTrue=True))
    cf.add(grid, FormulaRule(formula=[f"OR(WEEKDAY({c0}$7,2)>5,COUNTIF(Holidays,{c0}$7)>0)"], fill=FL(OFFDAY), stopIfTrue=True))
    cf.add(f"{c0}7:{c1}8", FormulaRule(formula=[f"{c0}$7=TODAY()"], fill=FL(ORG), font=Font(color="FFFFFFFF", bold=True)))
    # hidden per-month counts
    for i in range(CAP):
        r = R0 + i; rng = f"{c0}{r}:{c1}{r}"
        P_, M_, A_, MC_, O_, T_ = (HCOL(x, m) for x in KEYS)
        js[f"{O_}{r}"] = f"=IF($B{r}=\"\",0,{cnt(rng, ['OFFICE*', 'WFH*'])})"
        js[f"{T_}{r}"] = f"=IF($B{r}=\"\",0,{cnt(rng, ['TRAINING*', 'COURSE*'])})"
        js[f"{M_}{r}"] = f"=IF($B{r}=\"\",0,{cnt(rng, ['MOB*', 'DEMOB*'])})"
        js[f"{A_}{r}"] = f"=IF($B{r}=\"\",0,{cnt(rng, ['A/L*', 'C/L*', 'U/L*', 'P/L*', 'M/L*', 'B/L*'])}+0.5*COUNTIF({rng},\"HALF*\"))"
        js[f"{MC_}{r}"] = f"=IF($B{r}=\"\",0,{cnt(rng, ['MC', 'MC *', 'S/L*', 'H/L*'])})"
        js[f"{P_}{r}"] = f"=IF($B{r}=\"\",0,MAX(0,COUNTA({rng})-{M_}{r}-{O_}{r}-{T_}{r}-({cnt(rng, LEAVE + ['HALF*'])})))"
# year totals (visible) + staff names
for key, lab in zip(TKEYS, ["WORK DAYS\n(Project + MOB/DEMOB)", "OFFICE", "TRAINING", "A/L", "MC"]):
    c = TOT[key]
    put(js, f"{c}6", lab, F(9, True, "FFFFFF"), FL(NAVY), CW); put(js, f"{c}7", None, fl=FL(NAVY)); put(js, f"{c}8", None, fl=FL(NAVY))
    js.merge_cells(f"{c}6:{c}8")
put(js, f"{TOT['WORK']}5", "YEAR TOTAL", F(8, True, MUTED), FL(BG), C); js.merge_cells(f"{TOT['WORK']}5:{TOT['MC']}5")
js.row_dimensions[5].height = 11
for i in range(CAP):
    r = R0 + i; s = S0 + i
    js.row_dimensions[r].height = 10 if i in SEP else 30
    if i in SEP:
        for c in range(1, LASTC + 1):
            if js.cell(r, c).fill.fgColor.rgb in (None, "00000000"): js.cell(r, c).fill = FL("D9D9D9")
    zebra = FL("F7F7F7") if i % 2 else None
    g = GRP(i)
    put(js, f"A{r}", f"=SETTINGS!A{s}", F(8, False, MUTED), FL(g[2]) if g else zebra, C, None, BOX)
    put(js, f"B{r}", f'=IF(SETTINGS!B{s}="","",SETTINGS!B{s})', F(9, True), FL(g[1]) if g else zebra, NAME_AL, None, BOX)
    put(js, f"{TOT['WORK']}{r}", "=" + "+".join(f"{HCOL(k_, m)}{r}" for m in range(12) for k_ in ("PROJ", "MOB")), F(9, True, COL["JOB"][1]), zebra, C, "0;-0;", BOX)
    for key, colr, nf in (("OFF", COL["OFF"][1], "0;-0;"), ("TRN", COL["TRN"][1], "0;-0;"), ("AL", COL["LEAVE"][1], "General;-General;"), ("MC", COL["MC"][1], "0;-0;")):
        put(js, f"{TOT[key]}{r}", "=" + "+".join(f"{HCOL(key, m)}{r}" for m in range(12)), F(9, False, colr), zebra, C, nf, BOX)
js.page_setup.orientation = "landscape"
SCH = "'SCHEDULE 2027'!"
def SREF(key, m, i): return f"{SCH}{HCOL(key, m)}{R0 + i}"
def MLINK(m): return f"{SCH}{L(MSTART[m])}6"


# ================================================================== FREELANCE 2027 (same layout as SCHEDULE; names typed on the sheet)
import pathlib
FREE = [n for n in (pathlib.Path(__file__).with_name("freelance_2027.txt").read_text().splitlines()) if n.strip()]
FCAP = len(FREE) + 40                   # spare rows for new freelancers
FR0, FR1 = R0, R0 + FCAP - 1
FSH = "'FREELANCE 2027'!"
fj.sheet_view.zoomScale = 90
fj.sheet_properties.tabColor = ORG
fj.column_dimensions["A"].width = 5; fj.column_dimensions["B"].width = 34
for m in range(12):
    for c in range(MSTART[m], MEND[m] + 1): fj.column_dimensions[L(c)].width = 11
    fj.column_dimensions[L(MEND[m] + 1)].width = 2.5
for k in TOT.values(): fj.column_dimensions[k].width = 11
fj.column_dimensions[TOT["WORK"]].width = 20
band(fj, f"FREELANCE SCHEDULE {YEAR}", "Same codes as SCHEDULE 2027. New freelancer: type the name in an empty row at the bottom. Grey = weekend / public holiday.", LASTC)
for r in (3, 4, 5):
    for c in range(1, LASTC + 1): fj.cell(r, c).fill = FL(BG)
fj["A1"].font = F(13, True, "FFFFFF"); fj["A2"].font = F(8, False, ORG_LT)
fj.row_dimensions[1].height = 20; fj.row_dimensions[2].height = 13
put(fj, "B3", "Go to month  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
for m in range(12):
    jump(fj, f"{L(3 + m)}3", SHORT[m], f"{FSH}{L(MSTART[m])}6")
jump(fj, f"{L(16)}3", "TOTAL", f"{FSH}{TOT['WORK']}6", ORG)
fj.row_dimensions[3].height = 16
put(fj, "B4", "Legend  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
for j, (t, k) in enumerate([("PROJECT NO", "JOB"), ("MOB / DEMOB", "MOB"), ("OFFICE", "OFF"), ("TRAINING", "TRN"), ("A/L", "LEAVE"), ("MC", "MC")]):
    put(fj, f"{L(3 + j)}4", t, F(8, True, COL[k][1]), FL(COL[k][0]), C)
put(fj, f"{L(9)}4", "WEEKEND / PH", F(8, True, "404040"), FL(OFFDAY), C)
fj.row_dimensions[4].height = 15
put(fj, "A6", None, fl=FL(ORG)); put(fj, "B6", None, fl=FL(ORG))
put(fj, "A7", "NO", F(9, True, "FFFFFF"), FL(NAVY), C); put(fj, "B7", "FREELANCER", F(9, True, "FFFFFF"), FL(NAVY), LT)
put(fj, "A8", None, fl=FL(SLATE)); put(fj, "B8", f'=COUNTA(B{FR0}:B{FR1})&" freelancers"', F(8, True, ORG_LT), FL(SLATE), LT)
fj.row_dimensions[6].height = 20; fj.row_dimensions[7].height = 18; fj.row_dimensions[8].height = 26
fj.freeze_panes = f"C{FR0}"
fdv = DataValidation(type="list", formula1="=CodeList", allow_blank=True, showErrorMessage=False)
fj.add_data_validation(fdv)
fcf = fj.conditional_formatting
NONWORK = ['OFFICE*', 'WFH*', 'TRAINING*', 'COURSE*'] + LEAVE + ['HALF*']
for m in range(12):
    k = m + 1; c0, c1 = L(MSTART[m]), L(MEND[m])
    blk = f"{c0}{FR0}:{c1}{FR1}"
    # banner: month + total freelance man-days (project + MOB/DEMOB)
    put(fj, f"{c0}6", f'="{MONTHS[m]} "&Tahun&"   ·   FREELANCE MAN-DAYS "&(COUNTA({blk})-({cnt(blk, NONWORK)}))', F(12, True, "FFFFFF"), FL(ORG), C)
    g = MEND[m] + 1
    for r in range(6, FR1 + 1): fj.cell(r, g).fill = FL(BLK)
    for c in range(MSTART[m] + 1, MEND[m] + 1): fj.cell(6, c).fill = FL(ORG)
    fj.merge_cells(f"{c0}6:{c1}6")
    for d, cc in enumerate(range(MSTART[m], MEND[m] + 1), start=1):
        c = L(cc)
        put(fj, f"{c}7", f"=DATE(Tahun,{k},{d})", F(11, True, "FFFFFF"), FL(NAVY), C, "d", HB)
        put(fj, f"{c}8", f'=IFERROR(INDEX(HolidayName,MATCH({c}7,Holidays,0)),CHOOSE(WEEKDAY({c}7,2),"Mon","Tue","Wed","Thu","Fri","Sat","Sun"))', F(8, True, ORG_LT), FL(SLATE), CW, None, HB)
        for r in range(FR0, FR1 + 1):
            cell = fj.cell(r, cc)
            cell.font = F(9); cell.border = BOX
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    tl = f"{c0}{FR0}"
    fdv.add(blk)
    fcf.add(blk, FormulaRule(formula=[f'OR(UPPER({tl})="MC",LEFT({tl},3)="MC ",LEFT({tl},3)="S/L",LEFT({tl},3)="H/L")'], fill=FL(COL["MC"][0]), font=Font(color="FF" + COL["MC"][1], bold=True), stopIfTrue=True))
    for pats, key in [(["A/L", "HALF", "C/L", "U/L", "P/L", "M/L", "B/L"], "LEAVE"), (["MOB", "DEMOB"], "MOB"), (["OFFICE", "WFH"], "OFF"), (["TRAINING", "COURSE"], "TRN")]:
        cond = "OR(" + ",".join(f'LEFT({tl},{len(p)})="{p}"' for p in pats) + ")"
        fcf.add(blk, FormulaRule(formula=[cond], fill=FL(COL[key][0]), font=Font(color="FF" + COL[key][1], bold=True), stopIfTrue=True))
    fcf.add(blk, FormulaRule(formula=[f'{tl}<>""'], fill=FL(COL["JOB"][0]), font=Font(color="FF" + COL["JOB"][1], bold=True), stopIfTrue=True))
    fcf.add(blk, FormulaRule(formula=[f"OR(WEEKDAY({c0}$7,2)>5,COUNTIF(Holidays,{c0}$7)>0)"], fill=FL(OFFDAY), stopIfTrue=True))
    fcf.add(f"{c0}7:{c1}8", FormulaRule(formula=[f"{c0}$7=TODAY()"], fill=FL(ORG), font=Font(color="FFFFFFFF", bold=True)))
for key, lab in zip(TKEYS, ["WORK DAYS\n(Project + MOB/DEMOB)", "OFFICE", "TRAINING", "A/L", "MC"]):
    c = TOT[key]
    put(fj, f"{c}6", lab, F(9, True, "FFFFFF"), FL(NAVY), CW); put(fj, f"{c}7", None, fl=FL(NAVY)); put(fj, f"{c}8", None, fl=FL(NAVY))
    fj.merge_cells(f"{c}6:{c}8")
put(fj, f"{TOT['WORK']}5", "YEAR TOTAL", F(8, True, MUTED), FL(BG), C); fj.merge_cells(f"{TOT['WORK']}5:{TOT['MC']}5")
fj.row_dimensions[5].height = 11
YR = lambda r: f"{L(MSTART[0])}{r}:{L(MEND[11])}{r}"     # whole year on one row (gap columns are empty)
for i in range(FCAP):
    r = FR0 + i; rng = YR(r)
    fj.row_dimensions[r].height = 30
    zebra = FL("F7F7F7") if i % 2 else None
    put(fj, f"A{r}", f'=IF(B{r}="","",COUNTA(B${FR0}:B{r}))', F(8, False, MUTED), FL("F8CBAD") if i < len(FREE) else zebra, C, None, BOX)
    put(fj, f"B{r}", FREE[i] if i < len(FREE) else None, F(9, True), FL("FCE4D6") if i < len(FREE) else INPUT, NAME_AL, None, BOX)
    off, trn = cnt(rng, ['OFFICE*', 'WFH*']), cnt(rng, ['TRAINING*', 'COURSE*'])
    al = f"{cnt(rng, ['A/L*', 'C/L*', 'U/L*', 'P/L*', 'M/L*', 'B/L*'])}+0.5*COUNTIF({rng},\"HALF*\")"
    mc = cnt(rng, ['MC', 'MC *', 'S/L*', 'H/L*'])
    work = f"MAX(0,COUNTA({rng})-({cnt(rng, NONWORK)}))"
    for key, fm, colr, nf, bold in (("WORK", work, COL["JOB"][1], "0;-0;", True), ("OFF", off, COL["OFF"][1], "0;-0;", False), ("TRN", trn, COL["TRN"][1], "0;-0;", False),
                                    ("AL", al, COL["LEAVE"][1], "General;-General;", False), ("MC", mc, COL["MC"][1], "0;-0;", False)):
        put(fj, f"{TOT[key]}{r}", f'={fm}', F(9, bold, colr), zebra, C, nf, BOX)
fj.page_setup.orientation = "landscape"

# ================================================================== SUMMARY (per staff, per month)
sm.sheet_properties.tabColor = BLK
sm.column_dimensions["A"].width = 5; sm.column_dimensions["B"].width = 38
for j in range(12): sm.column_dimensions[L(3 + j)].width = 7
for c, w in zip("OPQRST", [14, 2, 9, 10, 8, 8]): sm.column_dimensions[c].width = w
band(sm, f"MANPOWER SUMMARY {YEAR}", "Work days per staff per month (project + MOB/DEMOB). Auto-calculated from SCHEDULE 2027.", 20)
heads = ["NO", "NAME"] + SHORT + ["TOTAL\nWORK DAYS\n(Project +\nMOB/DEMOB)", None, "OFFICE", "TRAINING /\nCOURSE", "A/L", "MC"]
for i, h in enumerate(heads):
    if h is None: continue
    c = L(i + 1)
    put(sm, f"{c}4", h, F(9, True, "FFFFFF"), FL(NAVY), CW)
    if 2 <= i < 14:
        sm[f"{c}4"].hyperlink = Hyperlink(ref=f"{c}4", location=MLINK(i-2))
sm.row_dimensions[4].height = 58
put(sm, "B5", "Days in month", F(8, False, MUTED, True), FL(BG), LT)
put(sm, "A5", None, fl=FL(BG))
for j in range(12):
    put(sm, f"{L(3+j)}5", f"=DAY(EOMONTH(DATE(Tahun,{j+1},1),0))", F(8, True, MUTED), FL(BG), C)
RR0 = 6
for i in range(CAP):
    r = RR0 + i; s = S0 + i
    if i in SEP: sm.row_dimensions[r].height = 8
    zebra = FL("F7F7F7") if i % 2 else None
    g = GRP(i)
    put(sm, f"A{r}", f"=SETTINGS!A{s}", F(8, False, MUTED), FL(g[2]) if g else zebra, C, None, BOX)
    put(sm, f"B{r}", f'=IF(SETTINGS!B{s}="","",SETTINGS!B{s}&IF(SETTINGS!C{s}="HSE"," (HSE)",""))', F(9), FL(g[1]) if g else zebra, NAME_AL, None, BOX)
    for j in range(12):
        put(sm, f"{L(3+j)}{r}", f"={SREF('PROJ', j, i)}+{SREF('MOB', j, i)}", F(9), zebra, C, "0;-0;", BOX)
    put(sm, f"O{r}", f"=SUM(C{r}:N{r})", F(9, True), FL("FFF1E6"), C, "0;-0;", BOX)
    for col, key in (("Q", "OFF"), ("R", "TRN"), ("S", "AL"), ("T", "MC")):
        f = "=" + "+".join(SREF(key, j, i) for j in range(12))
        put(sm, f"{col}{r}", f, F(9, False, COL["LEAVE" if key == "AL" else key][1]), zebra, C, "General;-General;" if key == "AL" else "0;-0;", BOX)
RT = RR0 + CAP
put(sm, f"A{RT}", None, fl=FL(ORG)); put(sm, f"B{RT}", "TOTAL", F(9, True, "FFFFFF"), FL(ORG), LT)
for c in [L(3 + j) for j in range(12)] + ["O", "Q", "R", "S", "T"]:
    put(sm, f"{c}{RT}", f"=SUM({c}{RR0}:{c}{RT-1})", F(9, True, "FFFFFF"), FL(ORG), C, "#,##0;-#,##0;-")
sm.freeze_panes = f"C{RR0}"
sm.conditional_formatting.add(f"C{RR0}:N{RT-1}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                               end_type="num", end_value=25, end_color="5FB87A"))
put(sm, f"B{RT+1}", "Name colours:  green = office based   ·   orange = site based   ·   purple = HSE", F(8, False, MUTED, True))

# ================================================================== UTILIZATION (overall)
ut.sheet_properties.tabColor = ORG
widths = {"A": 2, "B": 13, "C": 11, "D": 11, "E": 12, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 2,
          "L": 5, "M": 34, "N": 10, "O": 10, "P": 10, "Q": 10, "R": 12}
for k, w in widths.items(): ut.column_dimensions[k].width = w
band(ut, f"OVERALL MANPOWER UTILIZATION {YEAR}", "All staff. Utilization = (project + MOB/DEMOB days) ÷ (days in month − A/L − MC).", 18)
# report period
put(ut, "B4", "Select month", F(9, True, MUTED), al=Alignment(horizontal="left", vertical="center"))
put(ut, "D4", "JAN", F(11, True, "1F2937"), INPUT, C, None, BOX)
put(ut, "E4", '=D4&" "&Tahun&"  ·  "&DAY(EOMONTH(DATE(Tahun,RptMonth,1),0))&" days"', F(11, True, ORG), al=LT)
put(ut, "G4", "← pick a month from the drop-down", F(8, False, MUTED, True))
wb.defined_names["RptMonth"] = DefinedName("RptMonth", attr_text='MATCH(UTILIZATION!$D$4,{"JAN","FEB","MAR","APR","MAY","JUN","JUL","AUG","SEP","OCT","NOV","DEC"},0)')
dvm = DataValidation(type="list", formula1='"JAN,FEB,MAR,APR,MAY,JUN,JUL,AUG,SEP,OCT,NOV,DEC"', allow_blank=False, showErrorMessage=True, errorTitle="Month", error="Pick a month from the list (JAN-DEC)."); ut.add_data_validation(dvm); dvm.add("D4")
ut.row_dimensions[4].height = 22

# monthly table: only MONTH + UTILIZATION visible; workings in hidden helper columns T:Z
M0 = 13
section(ut, f"B{M0-1}", "MONTHLY UTILIZATION", 4)
put(ut, f"B{M0}", "MONTH", F(9, True, "FFFFFF"), FL(NAVY), CW)
put(ut, f"C{M0}", "UTILIZATION", F(9, True, "FFFFFF"), FL(NAVY), CW); put(ut, f"D{M0}", None, fl=FL(NAVY)); ut.merge_cells(f"C{M0}:D{M0}")
ut.row_dimensions[M0].height = 24
HLP = ["DAYS", "HEADCOUNT", "AVAILABLE", "PROJECT", "MOB/DEMOB", "A/L+MC", "UTIL"]
for i, h in enumerate(HLP): ut[f"{L(20+i)}{M0}"] = h
NAME_RNG = f"SETTINGS!$B${S0}:$B${S1}"
for j in range(12):
    r = M0 + 1 + j
    zebra = FL("F7F7F7") if j % 2 else None
    def blk(key): return f"{SCH}${HCOL(key, j)}${R0}:${HCOL(key, j)}${R1}"
    c = put(ut, f"B{r}", SHORT[j], F(10, True, ORG), zebra, C, None, BOX)
    c.hyperlink = Hyperlink(ref=f"B{r}", location=MLINK(j))
    ut[f"T{r}"] = f"=DAY(EOMONTH(DATE(Tahun,{j+1},1),0))"
    ut[f"U{r}"] = f'=COUNTIF({NAME_RNG},"?*")'
    ut[f"Y{r}"] = f'=SUM({blk("AL")})+SUM({blk("MC")})'
    ut[f"V{r}"] = f"=MAX(0,T{r}*U{r}-Y{r})"
    ut[f"W{r}"] = f'=SUM({blk("PROJ")})'
    ut[f"X{r}"] = f'=SUM({blk("MOB")})'
    ut[f"Z{r}"] = f"=IF(V{r}=0,0,(W{r}+X{r})/V{r})"
    put(ut, f"C{r}", f"=Z{r}", F(11, True), zebra, C, "0%", BOX); put(ut, f"D{r}", None, fl=zebra, bd=BOX)
    ut.merge_cells(f"C{r}:D{r}"); ut.row_dimensions[r].height = 20
MT = M0 + 13
put(ut, f"B{MT}", "YEAR", F(10, True, "FFFFFF"), FL(ORG), C)
for c in "TUVWXY": ut[f"{c}{MT}"] = f"=SUM({c}{M0+1}:{c}{M0+12})"
put(ut, f"C{MT}", f"=IF(V{MT}=0,0,(W{MT}+X{MT})/V{MT})", F(11, True, "FFFFFF"), FL(ORG), C, "0%")
put(ut, f"D{MT}", None, fl=FL(ORG)); ut.merge_cells(f"C{MT}:D{MT}"); ut.row_dimensions[MT].height = 22
for c in "TUVWXYZ": ut.column_dimensions[c].hidden = True
ucf = ut.conditional_formatting
ucf.add(f"C{M0+1}:C{M0+12}", FormulaRule(formula=[f"AND(C{M0+1}>0,C{M0+1}>=Target)"], font=Font(color="FF4ADE80", bold=True)))
ucf.add(f"C{M0+1}:C{M0+12}", FormulaRule(formula=[f"AND(C{M0+1}>0,C{M0+1}<Target)"], font=Font(color="FFB42318", bold=True)))

# KPI cards (row 6-9)
yrng = lambda c: f"SUMPRODUCT(({c}{M0+1}:{c}{M0+12})*(ROW({c}{M0+1}:{c}{M0+12})-{M0}<=RptMonth))"
mi = lambda c: f"INDEX({c}{M0+1}:{c}{M0+12},RptMonth)"
kpis = [("MONTH UTILIZATION", f"=IF({mi('V')}=0,0,({mi('W')}+{mi('X')})/{mi('V')})", "0%"),
        ("YTD UTILIZATION", f"=IF({yrng('V')}=0,0,({yrng('W')}+{yrng('X')})/{yrng('V')})", "0%"),
        ("WORK MAN-DAYS (MONTH)", f"={mi('W')}+{mi('X')}", "#,##0"),
        ("A/L + MC (MONTH)", f"={mi('Y')}", "General")]
for i, (lab, fm, nf) in enumerate(kpis):
    a, b = L(2 + i * 2), L(3 + i * 2)
    for rr in (6, 7, 8):
        for cc in (2 + i * 2, 3 + i * 2): ut.cell(rr, cc).fill = FL(BLK)
    ut.cell(6, 2 + i * 2).border = Border(top=Side(style="thick", color=ORG))
    ut.cell(6, 3 + i * 2).border = Border(top=Side(style="thick", color=ORG))
    put(ut, f"{a}6", lab, F(8, True, "FFFFFF"), FL(BLK), C); ut.merge_cells(f"{a}6:{b}6")
    put(ut, f"{a}7", fm, F(22, True, ORG), FL(BLK), C, nf); ut.merge_cells(f"{a}7:{b}8")
ut.row_dimensions[6].height = 20; ut.row_dimensions[7].height = 22; ut.row_dimensions[8].height = 18
put(ut, "B9", '="Month: "&D4&"   ·   YTD: JAN – "&D4&"   ·   Target "&TEXT(Target,"0%")', F(8, False, MUTED, True))
ucf.add("B7:E8", FormulaRule(formula=["B$7>=Target"], font=Font(color="FF4ADE80", bold=True)))
ucf.add("B7:E8", FormulaRule(formula=["AND(B$7>0,B$7<Target)"], font=Font(color="FFFF6B6B", bold=True)))

# per-staff table (selected month)
P0 = 6
section(ut, "L4", "UTILIZATION BY STAFF  (selected month)", 18)
for i, h in enumerate(["NO", "NAME", "TYPE", "WORK\nDAYS", "A/L +\nMC", "AVAILABLE\nDAYS", "UTILIZATION"]):
    put(ut, f"{L(12+i)}{P0}", h, F(8, True, "FFFFFF"), FL(NAVY), CW)
ut.row_dimensions[P0].height = 30
for i in range(CAP):
    r = P0 + 1 + i; s = S0 + i
    zebra = FL("F7F7F7") if i % 2 else None
    g = GRP(i)
    put(ut, f"L{r}", f"=SETTINGS!A{s}", F(8, False, MUTED), FL(g[2]) if g else zebra, C, None, BOX)
    put(ut, f"M{r}", f'=IF(SETTINGS!B{s}="","",SETTINGS!B{s})', F(9), FL(g[1]) if g else zebra, NAME_AL, None, BOX)
    put(ut, f"N{r}", f'=IF(SETTINGS!B{s}="","",SETTINGS!D{s})', F(8, False, MUTED), zebra, C, None, BOX)
    site = "CHOOSE(RptMonth," + ",".join(f"{SREF('PROJ', j, i)}+{SREF('MOB', j, i)}" for j in range(12)) + ")"
    leave = "CHOOSE(RptMonth," + ",".join(f"{SREF('AL', j, i)}+{SREF('MC', j, i)}" for j in range(12)) + ")"
    put(ut, f"O{r}", f'=IF(M{r}="","",{site})', F(9, True, COL["JOB"][1]), zebra, C, "0", BOX)
    put(ut, f"P{r}", f'=IF(M{r}="","",{leave})', F(9, False, COL["LEAVE"][1]), zebra, C, "General", BOX)
    put(ut, f"Q{r}", f'=IF(M{r}="","",MAX(0,INDEX($T${M0+1}:$T${M0+12},RptMonth)-P{r}))', F(9), zebra, C, "General", BOX)
    put(ut, f"R{r}", f'=IF(M{r}="","",IF(Q{r}=0,0,O{r}/Q{r}))', F(9, True), zebra, C, "0%", BOX)
PE = P0 + CAP
ucf.add(f"R{P0+1}:R{PE}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="F59E5B", showValue=True))

# chart: utilization by month
from openpyxl.chart.series import SeriesLabel
bar = BarChart(); bar.type = "col"
bar.add_data(Reference(ut, min_col=3, min_row=M0 + 1, max_row=M0 + 12), titles_from_data=False)
bar.set_categories(Reference(ut, min_col=2, min_row=M0 + 1, max_row=M0 + 12))
bar.series[0].tx = SeriesLabel(v="Utilization")
bar.series[0].graphicalProperties.solidFill = "E35205"; bar.series[0].graphicalProperties.line.noFill = True
bar.dataLabels = DataLabelList(); bar.dataLabels.showVal = True; bar.dataLabels.numFmt = "0%"
bar.dataLabels.showSerName = False; bar.dataLabels.showCatName = False; bar.dataLabels.showLegendKey = False; bar.dataLabels.showPercent = False
bar.gapWidth = 60
bar.y_axis.number_format = "0%"; bar.y_axis.scaling.min = 0; bar.y_axis.majorGridlines = None
bar.title = "Utilization by month"; bar.title.overlay = False
bar.legend = None
bar.roundedCorners = False
bar.x_axis.delete = False; bar.y_axis.delete = False
bar.height = 8.2; bar.width = 12.8
ut.add_chart(bar, f"E{M0-1}")
ut.freeze_panes = "A5"
for ws_ in (ut, sm, st):
    ws_.page_setup.orientation = "landscape"; ws_.page_setup.fitToWidth = 1; ws_.page_setup.fitToHeight = 0
    ws_.sheet_properties.pageSetUpPr.fitToPage = True

wb.active = 0
wb.calculation.fullCalcOnLoad = True
# month banner in SCHEDULE also shows that month's utilization (from UTILIZATION monthly table)
for m in range(12):
    js[f"{L(MSTART[m])}6"].value = f'="{MONTHS[m]} "&Tahun&"   ·   UTILIZATION "&TEXT(UTILIZATION!$Z${M0 + 1 + m},"0%")'
# separator rows between staff groups: one solid black line across each table
for k_ in SEP:
    for c in range(1, TOT0 + len(TKEYS)): js.cell(R0 + k_, c).fill = FL(BLK)
    for c in [*range(1, 16), *range(17, 21)]: sm.cell(RR0 + k_, c).fill = FL(BLK)
    for c in range(12, 19):   # UTILIZATION shares rows with the monthly table: keep row height, draw a thick black line instead
        ut.cell(P0 + 1 + k_, c).fill = PatternFill(fill_type=None); ut.cell(P0 + 1 + k_, c).border = Border(top=Side(style="thick", color="000000"))
    js.row_dimensions[R0 + k_].height = 6; sm.row_dimensions[RR0 + k_].height = 5
wb.save(OUT)
print("saved", OUT)
