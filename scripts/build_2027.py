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
    ("", "INSPECTION", "OFFICE"), ("", "INSPECTION", "OFFICE"),      # spare rows for new office staff
    None,  # gap row
    # site based
    ("RADZI", "INSPECTION", "SITE"), ("BAIJURI BIN BAGAT", "INSPECTION", "SITE"),
    ("PATVINDERJIT", "INSPECTION", "SITE"), ("AMIR RUSYDI", "INSPECTION", "SITE"), ("AIMAN ALIAS", "INSPECTION", "SITE"),
    ("KHAIRUL FIKRI", "INSPECTION", "SITE"), ("NATHANIEL NGAU WAN", "INSPECTION", "SITE"),
    ("CARL RYAN KANYAN BALAN", "INSPECTION", "SITE"), ("ADAM ISMAIL PUTRA BIN MOHD NASIR", "INSPECTION", "SITE"),
    ("MOHAMMAD ASRASH NAZMI BIN SAZLI", "INSPECTION", "SITE"), ("MUHAMMAD BIN MOHD SHAH HILLMY", "INSPECTION", "SITE"),
    ("MOHD AZUAN BIN ABD AZIZ", "INSPECTION", "SITE"), ("MOHD AZHAR BIN MOHAMAD", "INSPECTION", "SITE"),
    ("AFIF FAKHRI BIN JAFFRI", "INSPECTION", "SITE"), ("MUHAMMAD SYABIL BIN SHUHAIMI", "INSPECTION", "SITE"),
    ("", "INSPECTION", "SITE"), ("", "INSPECTION", "SITE"), ("", "INSPECTION", "SITE"),   # spare rows for new site staff
    None,  # gap row
    # HSE
    ("JAWIN BAJING", "HSE", "OFFICE"), ("NURUL SYUHADA BINTI OMAR", "HSE", "OFFICE"),
    ("", "HSE", "OFFICE"), ("", "HSE", "OFFICE"),                    # spare rows for new HSE staff
]
CAP = len(STAFF)   # every row belongs to a group; new staff go into a spare row of their group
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
AR = "Segoe UI"   # clean modern UI font (Windows Excel); falls back gracefully elsewhere
ORG, BLK, DARK = "E35205", "333333", "424242"   # Applus theme: black / orange / white
NAVY, SLATE, INK, MUTED, LINE, BG = BLK, DARK, "1F2937", "6B7280", "8C8C8C", "FFFFFF"
ACCENT = BLK
ORG_LT = "F58A4B"
OFFDAY = "EBEBEB"   # weekend / public holiday column shade
COL = {  # (fill, text)
    "JOB": ("C9EBD3", "14532D"), "MOB": ("E7E5E4", "44403C"), "REPORT": ("E5D9F5", "5B21B6"),
    "OFFICE": ("E5E7EB", "374151"), "TRAIN": ("FCEBB6", "78350F"), "LEAVE": ("F9D3C0", "9A3412"),
    "MC": ("F8C4C4", "991B1B"), "OFF": ("EFE3C8", "6B4F1D"), "TRN": ("E9D8F2", "6B2E8A")}

def DK(h, f=0.80): return "".join(f"{int(int(h[i:i+2], 16) * f):02X}" for i in (0, 2, 4))
def HATCH(c): return PatternFill("lightUp", fgColor="FF" + DK(c, 0.62), bgColor="FF" + c)   # diagonal stripes: code on a weekend / PH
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
    put(ws, "A1", title, F(18, True, "FFFFFF"), FL(NAVY), Alignment(horizontal="left", vertical="bottom", indent=1))
    put(ws, "A2", sub, F(10, False, ORG_LT), FL(NAVY), Alignment(horizontal="left", vertical="top", indent=1))
    for c in range(1, last_col + 1): ws.cell(2, c).border = Border(bottom=Side(style="thick", color=ORG))
    ws.row_dimensions[1].height = 34; ws.row_dimensions[2].height = 20
def jump(ws, ref, text, loc, bg=SLATE, fg="FFFFFF"):
    c = put(ws, ref, text, F(9, True, fg), FL(bg), C)
    c.hyperlink = Hyperlink(ref=ref, location=loc, display=text)
def section(ws, ref, text, span_to):
    put(ws, ref, text, F(10, True, ORG), al=Alignment(vertical="bottom"))
    r = ws[ref].row
    for c in range(ws[ref].column, span_to + 1):
        ws.cell(r, c).border = Border(bottom=Side(style="thin", color=ORG))

wb = openpyxl.Workbook()
js = wb.active; js.title = "SCHEDULE 2027"
db = wb.create_sheet("DASHBOARD", 0)
sm = wb.create_sheet("SUMMARY")
st = wb.create_sheet("SETTINGS")
fj = wb.create_sheet("FREELANCE 2027")
for ws in (js, sm, st, fj): ws.sheet_view.showGridLines = False

# ================================================================== SETTINGS
st.sheet_properties.tabColor = BLK
for k, w in {"A": 6, "B": 40, "C": 14, "D": 11, "E": 3, "F": 15, "G": 32, "H": 13, "I": 3, "J": 18, "K": 38}.items():
    st.column_dimensions[k].width = w
band(st, "SETTINGS", "Yellow cells can be edited: staff, public holidays, projects. Everything else is calculated.", 15)
put(st, "B4", "Year", F(9, True, MUTED), al=LT); put(st, "C4", YEAR, F(11, True, ORG), al=C, nf="0")
put(st, "B5", "Drop finished project from list after", F(9, True, MUTED), al=LT)
put(st, "D5", "days not used", F(9, False, MUTED), al=LT)
put(st, "C5", 30, F(11, True, "1F2937"), INPUT, C, "0", BOX)
hdv = DataValidation(type="whole", operator="between", formula1="1", formula2="3650", allow_blank=False, showErrorMessage=True,
                     errorTitle="Days", error="Type a number of days, e.g. 30."); st.add_data_validation(hdv); hdv.add("C5")
wb.defined_names["HideDays"] = DefinedName("HideDays", attr_text="SETTINGS!$C$5")
wb.defined_names["Tahun"] = DefinedName("Tahun", attr_text="SETTINGS!$C$4")

section(st, "A7", "STAFF LIST", 4)
for i, h in enumerate(["NO", "STAFF NAME", "UNIT", "TYPE"]):
    put(st, f"{'ABCD'[i]}8", h, F(9, True, "FFFFFF"), FL(NAVY), C)
S0 = 9
for i in range(CAP):
    r = S0 + i
    put(st, f"A{r}", f'=IF(B{r}="","",COUNTA($B${S0}:B{r}))', F(9, False, MUTED), al=C, bd=BOX)
    for c in "BCD": put(st, f"{c}{r}", None, F(9, False, "1F2937"), INPUT, LT if c == "B" else C, None, BOX)
    if i in SEP:   # group separator: dark, no typing (it is the black line in the schedule)
        for c in "ABCD": st[f"{c}{r}"].fill = FL(BLK)
    if i < len(STAFF) and STAFF[i]:
        n_, u_, t_ = STAFF[i]
        st[f"B{r}"].value = n_ or None; st[f"C{r}"].value = u_; st[f"D{r}"].value = t_
S1 = S0 + CAP - 1
put(st, f"B{S1+1}", "New staff: type the name in an empty row of the right group (unit + type already filled). Staff who leave: delete the name. Never insert or delete rows.", F(8, False, MUTED, True))
put(st, f"B{S1+2}", "Name colours: green = office, orange = site, purple = HSE. All staff count in utilization.", F(8, False, MUTED, True))
def blocks(r0, cols):   # row blocks between the separator rows, e.g. ["C9:C18", "C20:C38", ...]
    edges = [-1] + sorted(SEP) + [CAP]
    return [f"{cols[0]}{r0 + a + 1}:{cols[1]}{r0 + b - 1}" for a, b in zip(edges, edges[1:]) if b - a > 1]
dv = DataValidation(type="list", formula1='"INSPECTION,HSE"', allow_blank=True, showErrorMessage=False); st.add_data_validation(dv)
for b_ in blocks(S0, "CC"): dv.add(b_)
dv = DataValidation(type="list", formula1='"SITE,OFFICE"', allow_blank=True); st.add_data_validation(dv)
for b_ in blocks(S0, "DD"): dv.add(b_)
sepdv = DataValidation(type="textLength", operator="equal", formula1="0", allow_blank=True, showErrorMessage=True,
                       errorTitle="Separator row", error="This dark row separates the staff groups. Type the name in an empty row of the right group.")
st.add_data_validation(sepdv)
for k_ in SEP: sepdv.add(f"B{S0 + k_}:D{S0 + k_}")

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

st.column_dimensions["J"].hidden = True; st.column_dimensions["K"].hidden = True   # (old status-code table)

# project list: one row per project; the day drop-down = status codes + projects, most recently used first
# (projects not used yet sit at the top, so a new job is easy to find and old ones sink without closing them)
NPROJ = 200
PJ0, PJ1 = 9, 9 + NPROJ - 1
for k, w in {"L": 3, "M": 16, "N": 38, "O": 11}.items(): st.column_dimensions[k].width = w
section(st, "M7", "PROJECT LIST", 15)
for c, h in zip("MNO", ["PROJECT NO", "PROJECT / CLIENT", "LAST USED"]): put(st, f"{c}8", h, F(9, True, "FFFFFF"), FL(NAVY), C)
st["P8"] = "KEY"; st["Q8"] = "RANK"; st["R8"] = "PICK LIST"
for i in range(NPROJ):
    r = PJ0 + i
    put(st, f"M{r}", None, F(9, True, "1F2937"), INPUT, C, None, BOX)
    put(st, f"N{r}", None, F(9, False, "1F2937"), INPUT, LT, None, BOX)
    put(st, f"O{r}", None, F(8, False, MUTED, True), FL("F3F4F6"), C, "dd mmm", BOX)
    KV = f"($P${PJ0}:$P${PJ1}+($P${PJ0}:$P${PJ1}=0)*100000+ROW($P${PJ0}:$P${PJ1})/1000)"   # sort key: new first, then latest use
    OV = f"$O${PJ0}:$O${PJ1}"
    ACT = f'(TRIM($M${PJ0}:$M${PJ1})<>"")*(ISTEXT({OV})+ISNUMBER({OV})*({OV}>=TODAY()-HideDays))'   # in the drop-down?
    st[f"Q{r}"] = f'=IF(TRIM(M{r})="","",IF(IF(ISNUMBER(O{r}),O{r}<TODAY()-HideDays,FALSE),"",1+SUMPRODUCT({ACT}*({KV}>(P{r}+(P{r}=0)*100000+ROW()/1000)))))'
pdup = DataValidation(type="custom", formula1=f"COUNTIF($M${PJ0}:$M${PJ1},M{PJ0})=1", allow_blank=True, showErrorMessage=True,
                      errorTitle="Duplicate", error="This project no is already in the list.")
st.add_data_validation(pdup); pdup.add(f"M{PJ0}:M{PJ1}")
for i, (k_, _, _) in enumerate(CODES): st[f"R{9 + i}"] = k_
for k in range(NPROJ):
    st[f"R{9 + len(CODES) + k}"] = f'=IFERROR(INDEX($M${PJ0}:$M${PJ1},MATCH({k + 1},$Q${PJ0}:$Q${PJ1},0)),"")'
PL1 = 9 + len(CODES) + NPROJ - 1
st.column_dimensions["P"].hidden = True; st.column_dimensions["Q"].hidden = True; st.column_dimensions["R"].hidden = True
wb.defined_names["PickList"] = DefinedName("PickList", attr_text=f"OFFSET(SETTINGS!$R$9,0,0,SUMPRODUCT(--(LEN(SETTINGS!$R$9:$R${PL1})>0)),1)")
put(st, f"M{PJ1 + 1}", "Type each project once. Drop-down: new projects first, then most recently used. A project not used for the days in C5 (and nothing planned ahead) drops out by itself, greyed here; old entries still count.", F(8, False, MUTED, True))
put(st, f"M{PJ1 + 3}", "Need a dropped project again? Just type it in the schedule (Yes on the warning) and it comes back.", F(8, False, MUTED, True))
st.conditional_formatting.add(f"M{PJ0}:O{PJ1}", FormulaRule(formula=[f"AND(ISNUMBER($O{PJ0}),$O{PJ0}<TODAY()-HideDays)"], fill=FL("E5E7EB"), font=Font(color="FF9CA3AF", italic=True, strike=True)))
put(st, f"M{PJ1 + 2}", "MOB / DEMOB for a project: type e.g. MOB AM-P-27-001 (counts as MOB/DEMOB and as that project).", F(8, False, MUTED, True))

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
# project list helpers (need the schedule layout): last schedule column a project was used in -> LAST USED date + sort key
SGRID = f"'SCHEDULE 2027'!${L(MSTART[0])}${R0}:${L(MEND[11])}${R1}"
for i in range(NPROJ):
    r = PJ0 + i
    st[f"O{r}"] = f'=IF(TRIM(M{r})="","",IF(P{r}=0,"new",INDEX(\'SCHEDULE 2027\'!$7:$7,1,P{r})))'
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
put(js, "B3", "Go to month  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
for m in range(12):
    jump(js, f"{L(3 + m)}3", SHORT[m], f"'SCHEDULE 2027'!{L(MSTART[m])}6")
jump(js, f"{L(16)}3", "TOTAL", f"'SCHEDULE 2027'!{TOT['WORK']}6", ORG)
js.row_dimensions[3].height = 16
put(js, "B4", "Legend  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
for j, (t, k) in enumerate([("PROJECT NO", "JOB"), ("MOB / DEMOB", "MOB"), ("OFFICE", "OFF"), ("TRAINING", "TRN"), ("A/L", "LEAVE"), ("MC", "MC")]):
    put(js, f"{L(3 + j)}4", t, F(8, True, COL[k][1]), FL(COL[k][0]), C)
put(js, f"{L(9)}4", "WEEKEND / PH", F(8, True, "404040"), FL(OFFDAY), C); js[f"{L(10)}4"].fill = FL(OFFDAY); js.merge_cells(f"{L(9)}4:{L(10)}4")
put(js, f"{L(11)}4", "CODE ON WEEKEND / PH", F(8, True, COL["JOB"][1]), HATCH(COL["JOB"][0]), C)
for c_ in (12, 13): js.cell(4, c_).fill = HATCH(COL["JOB"][0])
js.merge_cells(f"{L(11)}4:{L(13)}4")
js.row_dimensions[4].height = 15
# left header
put(js, "A6", None, fl=FL(ORG)); put(js, "B6", None, fl=FL(ORG))
put(js, "A7", "NO", F(9, True, "FFFFFF"), FL(NAVY), C); put(js, "B7", "NAME", F(9, True, "FFFFFF"), FL(NAVY), LT)
put(js, "A8", None, fl=FL(SLATE)); put(js, "B8", None, fl=FL(SLATE))
js.row_dimensions[6].height = 20; js.row_dimensions[7].height = 18; js.row_dimensions[8].height = 26
js.freeze_panes = f"C{R0}"

dv = DataValidation(type="list", formula1="=PickList", allow_blank=True, showErrorMessage=True, errorStyle="warning",
                    errorTitle="Not in the list", error="Not a status code or a project in SETTINGS > PROJECT LIST. Yes = keep it, No = fix it.")
js.add_data_validation(dv)
sepdv_js = DataValidation(type="textLength", operator="equal", formula1="0", allow_blank=True, showErrorMessage=True,
                          errorTitle="Separator row", error="This dark row separates the staff groups. Nothing can be typed here.")
js.add_data_validation(sepdv_js)
def cnt(rng, pats): return "+".join(f'COUNTIF({rng},"{p}")' for p in pats)
LEAVE = ["A/L*", "C/L*", "U/L*", "P/L*", "M/L*", "B/L*", "S/L*", "MC", "MC *", "H/L*"]
cf = js.conditional_formatting
def status_cf(cfo, rng, tl, c0):
    off = f"OR(WEEKDAY({c0}$7,2)>5,COUNTIF(Holidays,{c0}$7)>0)"
    rules = [(f'OR(UPPER({tl})="MC",LEFT({tl},3)="MC ",LEFT({tl},3)="S/L",LEFT({tl},3)="H/L")', "MC")]
    for pats, key in [(["A/L", "HALF", "C/L", "U/L", "P/L", "M/L", "B/L"], "LEAVE"), (["MOB", "DEMOB"], "MOB"), (["OFFICE", "WFH"], "OFF"), (["TRAINING", "COURSE"], "TRN")]:
        rules.append(("OR(" + ",".join(f'LEFT({tl},{len(p)})="{p}"' for p in pats) + ")", key))
    rules.append((f'{tl}<>""', "JOB"))
    for cond, key in rules:   # weekend / PH first: status colour with diagonal stripes, so off-day work stands out
        cfo.add(rng, FormulaRule(formula=[f"AND({off},{cond})"], fill=HATCH(COL[key][0]), font=Font(color="FF" + COL[key][1], bold=True), stopIfTrue=True))
        cfo.add(rng, FormulaRule(formula=[cond], fill=FL(COL[key][0]), font=Font(color="FF" + COL[key][1], bold=True), stopIfTrue=True))
    cfo.add(rng, FormulaRule(formula=[off], fill=FL(OFFDAY), stopIfTrue=True))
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
    for b_ in blocks(R0, (c0, c1)): dv.add(b_)
    for k_ in SEP: sepdv_js.add(f"{c0}{R0 + k_}:{c1}{R0 + k_}")
    for k_ in SEP:   # separator rows stay solid black, even on weekends / holidays
        cf.add(f"{c0}{R0+k_}:{c1}{R0+k_}", FormulaRule(formula=["TRUE"], fill=FL(BLK), stopIfTrue=True))
    status_cf(cf, grid, tl, c0)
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
js.page_setup.orientation = "landscape"; js.page_setup.paperSize = js.PAPERSIZE_A4
js.print_title_cols = "A:B"; js.print_title_rows = "6:8"
js.page_setup.fitToWidth = 0; js.page_setup.fitToHeight = 1; js.sheet_properties.pageSetUpPr.fitToPage = True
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
put(fj, "B3", "Go to month  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
for m in range(12):
    jump(fj, f"{L(3 + m)}3", SHORT[m], f"{FSH}{L(MSTART[m])}6")
jump(fj, f"{L(16)}3", "TOTAL", f"{FSH}{TOT['WORK']}6", ORG)
fj.row_dimensions[3].height = 16
put(fj, "B4", "Legend  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
for j, (t, k) in enumerate([("PROJECT NO", "JOB"), ("MOB / DEMOB", "MOB"), ("OFFICE", "OFF"), ("TRAINING", "TRN"), ("A/L", "LEAVE"), ("MC", "MC")]):
    put(fj, f"{L(3 + j)}4", t, F(8, True, COL[k][1]), FL(COL[k][0]), C)
put(fj, f"{L(9)}4", "WEEKEND / PH", F(8, True, "404040"), FL(OFFDAY), C); fj[f"{L(10)}4"].fill = FL(OFFDAY); fj.merge_cells(f"{L(9)}4:{L(10)}4")
put(fj, f"{L(11)}4", "CODE ON WEEKEND / PH", F(8, True, COL["JOB"][1]), HATCH(COL["JOB"][0]), C)
for c_ in (12, 13): fj.cell(4, c_).fill = HATCH(COL["JOB"][0])
fj.merge_cells(f"{L(11)}4:{L(13)}4")
fj.row_dimensions[4].height = 15
put(fj, "A6", None, fl=FL(ORG)); put(fj, "B6", None, fl=FL(ORG))
put(fj, "A7", "NO", F(9, True, "FFFFFF"), FL(NAVY), C); put(fj, "B7", "FREELANCER", F(9, True, "FFFFFF"), FL(NAVY), LT)
put(fj, "A8", None, fl=FL(SLATE)); put(fj, "B8", f'=COUNTA(B{FR0}:B{FR1})&" freelancers"', F(8, True, ORG_LT), FL(SLATE), LT)
fj.row_dimensions[6].height = 20; fj.row_dimensions[7].height = 18; fj.row_dimensions[8].height = 26
fj.freeze_panes = f"C{FR0}"
fdv = DataValidation(type="list", formula1="=PickList", allow_blank=True, showErrorMessage=True, errorStyle="warning",
                    errorTitle="Not in the list", error="Not a status code or a project in SETTINGS > PROJECT LIST. Yes = keep it, No = fix it.")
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
    status_cf(fcf, blk, tl, c0)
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
fj.page_setup.orientation = "landscape"; fj.page_setup.paperSize = fj.PAPERSIZE_A4
fj.print_title_cols = "A:B"; fj.print_title_rows = "6:8"

# ================================================================== SUMMARY (per staff, per month)
sm.sheet_properties.tabColor = BLK
sm.column_dimensions["A"].width = 5; sm.column_dimensions["B"].width = 16; sm.column_dimensions["C"].width = 30   # B:C = staff name / project no + project
for j in range(12): sm.column_dimensions[L(4 + j)].width = 7
for c, w in zip("PQRSTU", [14, 2, 10, 10, 8, 8]): sm.column_dimensions[c].width = w
band(sm, f"MANPOWER SUMMARY {YEAR}", "Work days per staff per month (project + MOB/DEMOB). Auto-calculated from SCHEDULE 2027.", 21)
heads = ["NO", "NAME"] + SHORT + ["TOTAL\nWORK DAYS\n(Project +\nMOB/DEMOB)", None, "OFFICE", "TRAINING /\nCOURSE", "A/L", "MC"]
for i, h in enumerate(heads):
    if h is None: continue
    c = L(i + 1 + (i >= 2))
    put(sm, f"{c}4", h, F(9, True, "FFFFFF"), FL(NAVY), CW)
    if 2 <= i < 14:
        sm[f"{c}4"].hyperlink = Hyperlink(ref=f"{c}4", location=MLINK(i-2))
sm["C4"].fill = FL(NAVY); sm.merge_cells("B4:C4")
sm.row_dimensions[4].height = 58
put(sm, "B5", "Days in month", F(8, False, MUTED, True), FL(BG), LT); sm.merge_cells("B5:C5")
put(sm, "A5", None, fl=FL(BG))
for j in range(12):
    put(sm, f"{L(4+j)}5", f"=DAY(EOMONTH(DATE(Tahun,{j+1},1),0))", F(8, True, MUTED), FL(BG), C)
RR0 = 6
for i in range(CAP):
    r = RR0 + i; s = S0 + i
    if i in SEP: sm.row_dimensions[r].height = 8
    zebra = FL("F7F7F7") if i % 2 else None
    g = GRP(i)
    put(sm, f"A{r}", f"=SETTINGS!A{s}", F(8, False, MUTED), FL(g[2]) if g else zebra, C, None, BOX)
    put(sm, f"B{r}", f'=IF(SETTINGS!B{s}="","",SETTINGS!B{s}&IF(SETTINGS!C{s}="HSE"," (HSE)",""))', F(9), FL(g[1]) if g else zebra, NAME_AL, None, BOX)
    put(sm, f"C{r}", None, F(9), FL(g[1]) if g else zebra, NAME_AL, None, BOX); sm.merge_cells(f"B{r}:C{r}")
    for j in range(12):
        put(sm, f"{L(4+j)}{r}", f"={SREF('PROJ', j, i)}+{SREF('MOB', j, i)}", F(9), zebra, C, "0;-0;", BOX)
    put(sm, f"P{r}", f"=SUM(D{r}:O{r})", F(9, True), FL("FFF1E6"), C, "0;-0;", BOX)
    for col, key in (("R", "OFF"), ("S", "TRN"), ("T", "AL"), ("U", "MC")):
        f = "=" + "+".join(SREF(key, j, i) for j in range(12))
        put(sm, f"{col}{r}", f, F(9, False, COL["LEAVE" if key == "AL" else key][1]), zebra, C, "General;-General;" if key == "AL" else "0;-0;", BOX)
RT = RR0 + CAP
put(sm, f"A{RT}", None, fl=FL(ORG)); put(sm, f"B{RT}", "TOTAL", F(9, True, "FFFFFF"), FL(ORG), LT); put(sm, f"C{RT}", None, fl=FL(ORG))
for c in [L(4 + j) for j in range(12)] + ["P", "R", "S", "T", "U"]:
    put(sm, f"{c}{RT}", f"=SUM({c}{RR0}:{c}{RT-1})", F(9, True, "FFFFFF"), FL(ORG), C, "#,##0;-#,##0;-")
sm.freeze_panes = f"D{RR0}"
sm.conditional_formatting.add(f"D{RR0}:O{RT-1}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                               end_type="num", end_value=25, end_color="5FB87A"))
put(sm, f"B{RT+1}", "Name colours:  green = office based   ·   orange = site based   ·   purple = HSE", F(8, False, MUTED, True))

# man-days by project (full-timers + freelance), project list from SETTINGS
PRJ0 = RT + 4
section(sm, f"A{PRJ0 - 1}", "PROJECT DAYS BY MONTH  ·  a day counts once, however many people worked on it  ·  man-days on the right", 21)
for i, h in enumerate(["NO", "PROJECT NO", "PROJECT / CLIENT"] + SHORT + ["TOTAL\nDAYS", None, "MAN-DAYS\nSTAFF", "MAN-DAYS\nFREELANCE"]):
    if h is None: continue
    c = L(i + 1)
    put(sm, f"{c}{PRJ0}", h, F(9, True, "FFFFFF"), FL(NAVY), CW)
    if 3 <= i < 15: sm[f"{c}{PRJ0}"].hyperlink = Hyperlink(ref=f"{c}{PRJ0}", location=MLINK(i - 3))
sm.row_dimensions[PRJ0].height = 34
def pcount(sheet_rng, ref):   # exact project no, or "MOB <no>" / "DEMOB <no>"
    return f'COUNTIF({sheet_rng},{ref})+COUNTIF({sheet_rng},"MOB "&{ref})+COUNTIF({sheet_rng},"DEMOB "&{ref})'
def mcount(sh, m, ra, rb, ref):
    """Project days of month m in rows ra..rb of a schedule sheet, incl. plain MOB / DEMOB next to the project:
    MOB counts for the project on the next day, DEMOB for the project on the day before (also across a month end)."""
    c0, c1 = MSTART[m], MEND[m]
    rg = lambda a, b: f"{sh}${L(a)}${ra}:${L(b)}${rb}"
    t = [pcount(rg(c0, c1), ref),
         f'COUNTIFS({rg(c0, c1)},"MOB",{rg(c0 + 1, c1 + 1)},{ref})',
         f'COUNTIFS({rg(c0, c1)},"DEMOB",{rg(c0 - 1, c1 - 1)},{ref})']
    if m < 11: t.append(f'COUNTIFS({rg(c1, c1)},"MOB",{rg(c1 + 2, c1 + 2)},{ref})')      # MOB on the last day, project on the 1st
    if m > 0: t.append(f'COUNTIFS({rg(c0, c0)},"DEMOB",{rg(c0 - 2, c0 - 2)},{ref})')     # DEMOB on the 1st, project on the last day before
    return "+".join(t)
def ftcount(m, ref):   # full-timer rows only, skipping the separator rows
    edges = [-1] + sorted(SEP) + [CAP]
    return "+".join(mcount(SCH, m, R0 + a + 1, R0 + b - 1, ref) for a, b in zip(edges, edges[1:]) if b - a > 1)
FLH, FTH = 22, 34   # hidden columns V..AG / AH..AS: freelance / full-timer man-days per month
for m in range(24): sm.column_dimensions[L(FLH + m)].hidden = True
ONES_FT = "{" + ",".join("0" if i_ in SEP else "1" for i_ in range(CAP)) + "}"    # separator rows don't count
ONES_FL = "{" + ",".join("1" for _ in range(FCAP)) + "}"
def dayflags(sh, m, ra, rb, ref):
    """1 x days array: how many people worked on the project that day (project, MOB/DEMOB <no>, or plain MOB/DEMOB next to it)."""
    c0, c1 = MSTART[m], MEND[m]
    B = lambda k: f"{sh}${L(c0 + k)}${ra}:${L(c1 + k)}${rb}"
    cond = (f'(({B(0)}={ref})+({B(0)}="MOB "&{ref})+({B(0)}="DEMOB "&{ref})'
            f'+({B(0)}="MOB")*(({B(1)}={ref})+({B(2)}={ref})*(COLUMN({B(0)})={c1}))'      # skip the gap column only at a month end
            f'+({B(0)}="DEMOB")*(({B(-1)}={ref})+({B(-2)}={ref})*(COLUMN({B(0)})={c0}))>0)*1')
    return f"MMULT({ONES_FT if sh == SCH else ONES_FL},{cond})"
for k in range(NPROJ):
    r = PRJ0 + 1 + k; pr = f"SETTINGS!$M${PJ0 + k}"
    zebra = FL("F7F7F7") if k % 2 else None
    put(sm, f"A{r}", f'=IF({pr}="","",{k + 1})', F(8, False, MUTED), zebra, C, None, BOX)
    put(sm, f"B{r}", f'=IF({pr}="","",{pr})', F(9, True), zebra, Alignment(horizontal="left", vertical="center", indent=1), None, BOX)
    put(sm, f"C{r}", f'=IF(OR({pr}="",SETTINGS!$N${PJ0 + k}=""),"",SETTINGS!$N${PJ0 + k})', F(9), zebra, NAME_AL, None, BOX)
    for m in range(12):
        sm[f"{L(FLH + m)}{r}"] = f'=IF({pr}="",0,{mcount(FSH, m, FR0, FR1, pr)})'
        sm[f"{L(FTH + m)}{r}"] = f'=IF({pr}="",0,{ftcount(m, pr)})'
        # project days: a day counts once, however many people worked on the project that day
        days = f"SUMPRODUCT(--(({dayflags(SCH, m, R0, R1, pr)}+{dayflags(FSH, m, FR0, FR1, pr)})>0))"
        put(sm, f"{L(4 + m)}{r}", f'=IF({pr}="","",IF({L(FLH + m)}{r}+{L(FTH + m)}{r}=0,0,{days}))', F(9), zebra, C, "0;-0;", BOX)
    put(sm, f"P{r}", f'=IF({pr}="","",SUM(D{r}:O{r}))', F(9, True), FL("FFF1E6"), C, "0;-0;-", BOX)
    put(sm, f"R{r}", f'=IF({pr}="","",SUM({L(FTH)}{r}:{L(FTH + 11)}{r}))', F(9, False, COL["JOB"][1]), zebra, C, "0;-0;-", BOX)
    put(sm, f"S{r}", f'=IF({pr}="","",SUM({L(FLH)}{r}:{L(FLH + 11)}{r}))', F(9, False, MUTED), zebra, C, "0;-0;-", BOX)
# reconciling row (man-days only): work days typed that are not linked to a listed project
r = PRJ0 + 1 + NPROJ
for c in ["A", "C"] + [L(4 + m) for m in range(12)] + ["P"]: put(sm, f"{c}{r}", None, fl=FL("FFF7ED"), bd=BOX)
put(sm, f"B{r}", "NOT LINKED TO A LISTED PROJECT (man-days)", F(9, True, ORG), FL("FFF7ED"), NAME_AL, None, BOX); sm.merge_cells(f"B{r}:C{r}")
for m in range(12):
    blk = f"{FSH}${L(MSTART[m])}${FR0}:${L(MEND[m])}${FR1}"
    sm[f"{L(FLH + m)}{r}"] = f"=(COUNTA({blk})-({cnt(blk, NONWORK)}))-SUM({L(FLH + m)}{PRJ0 + 1}:{L(FLH + m)}{r - 1})"
    ftw = "+".join(f"(COUNTA({SCH}{x})-({cnt(SCH + x, NONWORK)}))" for x in blocks(R0, (f"${L(MSTART[m])}$", f"${L(MEND[m])}$")))   # all non-separator rows
    sm[f"{L(FTH + m)}{r}"] = f"={ftw}-SUM({L(FTH + m)}{PRJ0 + 1}:{L(FTH + m)}{r - 1})"
put(sm, f"R{r}", f"=SUM({L(FTH)}{r}:{L(FTH + 11)}{r})", F(9, True, ORG), FL("FFF7ED"), C, "0;-0;-", BOX)
put(sm, f"S{r}", f"=SUM({L(FLH)}{r}:{L(FLH + 11)}{r})", F(9, True, ORG), FL("FFF7ED"), C, "0;-0;-", BOX)
PRT = PRJ0 + 2 + NPROJ

# LAST USED (SETTINGS): the day the project was last worked by anyone, full-timer or freelancer (the last person to finish).
# Hidden S = last month with man-days (from the table above), T/U = that month's first/last column; P = last column used.
st["S8"] = "LAST MONTH"; st["T8"] = "FROM COL"; st["U8"] = "TO COL"
for c_ in "STU": st.column_dimensions[c_].hidden = True
LCOL = L(MEND[11] + 2)
for i in range(NPROJ):
    r = PJ0 + i; sr = PRJ0 + 1 + i
    row_ = f"SUMMARY!$D${sr}:$O${sr}"
    st[f"S{r}"] = f'=IF(TRIM(M{r})="",0,SUMPRODUCT(MAX(({row_}>0)*(COLUMN({row_})-3))))'
    st[f"T{r}"] = f'=IF(S{r}=0,0,CHOOSE(S{r},{",".join(str(x) for x in MSTART)}))'
    st[f"U{r}"] = f'=IF(S{r}=0,0,CHOOSE(S{r},{",".join(str(x) for x in MEND)}))'
    def lastcol(sh, r0, r1, sep):
        G = f"{sh}$A${r0}:${LCOL}${r1}"
        B = lambda k: f"INDEX({G},0,T{r}{k:+d}):INDEX({G},0,U{r}{k:+d})" if k else f"INDEX({G},0,T{r}):INDEX({G},0,U{r})"
        hit = f'(({B(0)}=M{r})+({B(0)}="MOB "&M{r})+({B(0)}="DEMOB "&M{r})+({B(0)}="DEMOB")*(({B(-1)}=M{r})+({B(-2)}=M{r})*(COLUMN({B(0)})=T{r})))>0'
        ns = "".join(f"*(ROW({B(0)})<>{r0 + k_})" for k_ in sep)
        return f"SUMPRODUCT(MAX(COLUMN({B(0)})*({hit}){ns}))"
    st[f"P{r}"] = f'=IF(S{r}=0,0,MAX({lastcol(SCH, R0, R1, SEP)},{lastcol(FSH, FR0, FR1, [])}))'
put(sm, f"A{PRT}", None, fl=FL(ORG)); put(sm, f"B{PRT}", "TOTAL", F(9, True, "FFFFFF"), FL(ORG), LT); put(sm, f"C{PRT}", None, fl=FL(ORG))
for c in [L(4 + j) for j in range(12)] + ["P", "R", "S"]:
    put(sm, f"{c}{PRT}", f"=SUM({c}{PRJ0 + 1}:{c}{PRT - 1})", F(9, True, "FFFFFF"), FL(ORG), C, "#,##0;-#,##0;-")
sm.conditional_formatting.add(f"D{PRJ0 + 1}:O{PRT - 2}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                                      end_type="max", end_color="F59E5B"))
put(sm, f"B{PRT + 1}", "Project days include MOB / DEMOB (plain MOB counts for the project on the next day, plain DEMOB for the day before). NOT LINKED = man-days typed differently from the PROJECT LIST, so the man-day TOTAL = every work day typed in SCHEDULE + FREELANCE.", F(8, False, MUTED, True))

for ws_ in (sm, st):
    ws_.page_setup.orientation = "landscape"; ws_.page_setup.fitToWidth = 1; ws_.page_setup.fitToHeight = 0
    ws_.sheet_properties.pageSetUpPr.fitToPage = True

# ================================================================== DASHBOARD (first tab: whole year, full-timers)
from openpyxl.chart.series import SeriesLabel
from openpyxl.worksheet.pagebreak import Break
NAME_RNG = f"SETTINGS!$B${S0}:$B${S1}"
HEADS = f'COUNTIF({NAME_RNG},"?*")'
db.sheet_properties.tabColor = ORG
db.sheet_view.showGridLines = False; db.sheet_view.zoomScale = 90
NCOL = 18                                   # visible grid B..S (cards 6 x 3 cols, heatmap name + 12 months + year)
LASTD = 1 + NCOL
db.column_dimensions["A"].width = 2
for c in range(2, LASTD + 1): db.column_dimensions[L(c)].width = 8.6
band(db, f"MANPOWER DASHBOARD {YEAR}", "Inspection Service Line + HSE  ·  full-timers  ·  whole year, updates automatically from the SCHEDULE tab", LASTD)
put(db, "B4", '="FULL YEAR "&Tahun&"  ·  JAN – DEC"', F(12, True, ORG), al=Alignment(horizontal="left", vertical="center"))
put(db, "H4", "Utilization = (project + MOB/DEMOB days) ÷ (calendar days − A/L − MC)", F(8, False, MUTED, True), al=Alignment(horizontal="left", vertical="center"))
db.row_dimensions[4].height = 22

# hidden monthly workings (T..Z): days, work, office+training, leave, available, utilization
HD = 6
for j, h in enumerate(["MONTH", "UTIL", "DAYS", "WORK", "OFFICE+TRAINING", "A/L+MC", "AVAILABLE"]): db[f"{L(20 + j)}{HD - 1}"] = h
for m in range(12):
    r = HD + m
    blk = lambda key: f"SUM({SCH}${HCOL(key, m)}${R0}:${HCOL(key, m)}${R1})"
    db[f"T{r}"] = SHORT[m]
    db[f"V{r}"] = f"=DAY(EOMONTH(DATE(Tahun,{m + 1},1),0))"
    db[f"W{r}"] = f"={blk('PROJ')}+{blk('MOB')}"
    db[f"X{r}"] = f"={blk('OFF')}+{blk('TRN')}"
    db[f"Y{r}"] = f"={blk('AL')}+{blk('MC')}"
    db[f"Z{r}"] = f"=MAX(0,V{r}*{HEADS}-Y{r})"
    db[f"U{r}"] = f"=IF(Z{r}=0,0,W{r}/Z{r})"; db[f"U{r}"].number_format = "0%"
UTIL_M = lambda m: f"DASHBOARD!$U${HD + m}"          # used by the SCHEDULE month banner
rngH = lambda c: f"{c}{HD}:{c}{HD + 11}"
db["Z3"] = "DATE USED"; db["Z4"] = "=IF(YEAR(TODAY())=Tahun,TODAY(),DATE(Tahun,1,1))"; db["Z4"].number_format = "dd mmm yyyy"
db["AA3"] = "COL IN SCHEDULE"; db["AA4"] = f"=MATCH(Z4,{SCH}$C$7:${L(MEND[11])}$7,0)"
for c in range(20, 40): db.column_dimensions[L(c)].hidden = True

# KPI cards (6 x 3 columns)
cards = [("YEAR UTILIZATION", f"=IFERROR(SUM({rngH('W')})/SUM({rngH('Z')}),0)", "0%", '="Full-timers · Jan – Dec"'),
         ("BEST MONTH", f'=IF(MAX({rngH("U")})<=0,"–",INDEX({rngH("T")},MATCH(MAX({rngH("U")}),{rngH("U")},0))&"  "&TEXT(MAX({rngH("U")}),"0%"))', "@", '="Highest monthly utilization"'),
         ("WORK MAN-DAYS", f"=SUM({rngH('W')})", "#,##0", '="Project + MOB/DEMOB"'),
         ("OFFICE + TRAINING", f"=SUM({rngH('X')})", "#,##0", '="Days not at site"'),
         ("A/L + MC DAYS", f"=SUM({rngH('Y')})", "#,##0.0;-#,##0.0;0", '="Leave taken"'),
         ("HEADCOUNT", f"={HEADS}", "0", '="Full-timers (Inspection + HSE)"')]
for i, (lab, fm, nf, sub) in enumerate(cards):
    c0, c1 = 2 + i * 3, 4 + i * 3
    a, b = L(c0), L(c1)
    for rr in (6, 7, 8, 9):
        for cc in range(c0, c1 + 1): db.cell(rr, cc).fill = FL(BLK)
    for cc in range(c0, c1 + 1):
        db.cell(6, cc).border = Border(top=Side(style="thick", color=ORG), left=Side(style="thin", color="5A5A5A") if cc == c0 and i else None)
        for rr in (7, 8, 9):
            if cc == c0 and i: db.cell(rr, cc).border = Border(left=Side(style="thin", color="5A5A5A"))
    put(db, f"{a}6", lab, F(8, True, "D9D9D9"), FL(BLK), C); db.merge_cells(f"{a}6:{b}6")
    put(db, f"{a}7", fm, F(18 if i == 1 else 22, True, ORG), FL(BLK), C, nf); db.merge_cells(f"{a}7:{b}8")
    put(db, f"{a}9", sub, F(7, False, "A6A6A6", True), FL(BLK), C); db.merge_cells(f"{a}9:{b}9")
db.row_dimensions[6].height = 22; db.row_dimensions[7].height = 22; db.row_dimensions[8].height = 20; db.row_dimensions[9].height = 16

# where is everyone (today during 2027, else 1 Jan)
section(db, "B11", "WHERE IS EVERYONE", 8)
put(db, "E11", '="·  "&TEXT(Z4,"ddd, dd mmm yyyy")&IF(YEAR(TODAY())=Tahun,"  (today)","  (shows today once "&Tahun&" starts)")', F(8, True, MUTED), al=Alignment(vertical="bottom"))
for rng_, h in (("B12:D12", "STATUS"), ("E12:F12", "FULL-TIMERS"), ("G12:H12", "SHARE")):
    a = rng_.split(":")[0]
    for cc in range(db[a].column, db[rng_.split(":")[1]].column + 1): db.cell(12, cc).fill = FL(NAVY)
    put(db, a, h, F(8, True, "FFFFFF"), FL(NAVY), C); db.merge_cells(rng_)
FTC = f"INDEX({SCH}$C${R0}:${L(MEND[11])}${R1},0,$AA$4)"
NMS = f"{SCH}$B${R0}:$B${R1}"
c2_ = lambda pats: "+".join(f'COUNTIFS({FTC},"{p_}",{NMS},"?*")' for p_ in pats)
mob, off, trn, lv = c2_(['MOB*', 'DEMOB*']), c2_(['OFFICE*', 'WFH*']), c2_(['TRAINING*', 'COURSE*']), c2_(LEAVE + ['HALF*'])
stat_ = {"PROJ": f'MAX(0,COUNTIFS({FTC},"<>",{NMS},"?*")-({mob})-({off})-({trn})-({lv}))', "MOB": mob, "OFF": off, "TRN": trn, "LV": lv}
rows_ = [("ON PROJECT", "PROJ", "JOB"), ("MOB / DEMOB", "MOB", "MOB"), ("OFFICE", "OFF", "OFF"), ("TRAINING / COURSE", "TRN", "TRN"), ("A/L / MC", "LV", "LEAVE"), ("NOT ASSIGNED", None, None)]
for j, (lab, key, ck) in enumerate(rows_):
    r = 13 + j
    fill_, fc = (FL(COL[ck][0]), COL[ck][1]) if ck else (FL(OFFDAY), "404040")
    put(db, f"B{r}", lab, F(9, True, fc), fill_, LT, None, BOX)
    for c in "CD": put(db, f"{c}{r}", None, fl=fill_, bd=BOX)
    db.merge_cells(f"B{r}:D{r}")
    fm = f"=IFERROR({stat_[key]},0)" if key else f"=MAX(0,{HEADS}-SUM(E13:E17))"
    put(db, f"E{r}", fm, F(11, True), None, C, "0;-0;-", BOX); put(db, f"F{r}", None, bd=BOX); db.merge_cells(f"E{r}:F{r}")
    put(db, f"G{r}", f"=IFERROR(E{r}/{HEADS},0)", F(9, False, MUTED), None, C, "0%", BOX); put(db, f"H{r}", None, bd=BOX); db.merge_cells(f"G{r}:H{r}")
    db.row_dimensions[r].height = 20
db.row_dimensions[12].height = 20
db.conditional_formatting.add("E13:E18", DataBarRule(start_type="num", start_value=0, end_type="max", color="F59E5B", showValue=True))

# top 5 by utilization (whole year)
section(db, "J11", "TOP 5 UTILIZATION  ·  FULL YEAR", LASTD)
for rng_, h in (("J12:J12", "#"), ("K12:P12", "NAME"), ("Q12:S12", "YEAR")):
    a, b = rng_.split(":")
    for cc in range(db[a].column, db[b].column + 1): db.cell(12, cc).fill = FL(NAVY)
    put(db, a, h, F(8, True, "FFFFFF"), FL(NAVY), C if h != "NAME" else LT)
    if a != b: db.merge_cells(rng_)
db["AC3"] = "NAME"; db["AD3"] = "WORK YEAR"; db["AE3"] = "LEAVE YEAR"; db["AF3"] = "SCORE"
DAYS_YR = "(DATE(Tahun+1,1,1)-DATE(Tahun,1,1))"
for i in range(CAP):
    r = 4 + i; sr = RR0 + i; s_ = S0 + i
    db[f"AC{r}"] = f'=IF(SETTINGS!B{s_}="","",SETTINGS!B{s_})'
    db[f"AD{r}"] = f"=SUM(SUMMARY!D{sr}:O{sr})"
    db[f"AE{r}"] = "=" + "+".join(f"{SREF('AL', m, i)}+{SREF('MC', m, i)}" for m in range(12))
    db[f"AF{r}"] = f'=IF(AC{r}="",-1,IFERROR(AD{r}/({DAYS_YR}-AE{r}),0)-ROW()/1E9)'
SC = f"$AF$4:$AF${3 + CAP}"
for k in range(5):
    r = 13 + k
    put(db, f"J{r}", k + 1, F(10, True, "FFFFFF"), FL(ORG if k == 0 else BLK), C, None, BOX)
    put(db, f"K{r}", f'=IF(LARGE({SC},{k + 1})<=0,"–",INDEX($AC$4:$AC${3 + CAP},MATCH(LARGE({SC},{k + 1}),{SC},0)))', F(9, True), None, NAME_AL, None, BOX)
    for c in "LMNOP": put(db, f"{c}{r}", None, bd=BOX)
    db.merge_cells(f"K{r}:P{r}")
    put(db, f"Q{r}", f'=IF(LARGE({SC},{k + 1})<=0,"",LARGE({SC},{k + 1}))', F(10, True, ORG), None, C, "0%", BOX)
    for c in "RS": put(db, f"{c}{r}", None, bd=BOX)
    db.merge_cells(f"Q{r}:S{r}")
db.conditional_formatting.add("Q13:Q17", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="F59E5B", showValue=True))
put(db, "J18", "Whole year Jan – Dec.", F(7, False, MUTED, True))

# trends
section(db, "B20", "TRENDS " + str(YEAR), LASTD)
c1 = BarChart(); c1.type = "col"
c1.add_data(Reference(db, min_col=21, min_row=HD, max_row=HD + 11), titles_from_data=False)
c1.set_categories(Reference(db, min_col=20, min_row=HD, max_row=HD + 11))
c1.series[0].tx = SeriesLabel(v="Utilization")
c1.series[0].graphicalProperties.solidFill = ORG; c1.series[0].graphicalProperties.line.noFill = True
c1.dataLabels = DataLabelList(); c1.dataLabels.showVal = True; c1.dataLabels.numFmt = "0%"
c1.dataLabels.showSerName = False; c1.dataLabels.showCatName = False; c1.dataLabels.showLegendKey = False; c1.dataLabels.showPercent = False
c1.gapWidth = 50; c1.y_axis.number_format = "0%"; c1.y_axis.scaling.min = 0; c1.y_axis.majorGridlines = None
c1.title = "Utilization by month"; c1.title.overlay = False
c1.legend = None; c1.x_axis.delete = False; c1.y_axis.delete = False
c1.height = 7.8; c1.width = 15.0; c1.visible_cells_only = False   # data lives in hidden columns
db.add_chart(c1, "B21")
c2 = BarChart(); c2.type = "col"; c2.grouping = "clustered"
c2.add_data(Reference(db, min_col=23, min_row=HD, max_row=HD + 11), titles_from_data=False)
c2.add_data(Reference(db, min_col=24, min_row=HD, max_row=HD + 11), titles_from_data=False)
c2.set_categories(Reference(db, min_col=20, min_row=HD, max_row=HD + 11))
c2.series[0].tx = SeriesLabel(v="Site (project + MOB/DEMOB)"); c2.series[1].tx = SeriesLabel(v="Office + training")
c2.series[0].graphicalProperties.solidFill = ORG; c2.series[1].graphicalProperties.solidFill = BLK
for s_ in c2.series: s_.graphicalProperties.line.noFill = True
c2.gapWidth = 50; c2.overlap = -10; c2.y_axis.majorGridlines = None; c2.y_axis.scaling.min = 0
c2.title = "Man-days by month"; c2.title.overlay = False
c2.legend.position = "t"; c2.legend.overlay = False; c2.x_axis.delete = False; c2.y_axis.delete = False
c2.height = 7.8; c2.width = 15.0; c2.visible_cells_only = False
db.add_chart(c2, "K21")

# by personnel: utilization per person per month (heatmap) + year
PR = 38
section(db, f"B{PR}", "BY PERSONNEL  ·  UTILIZATION BY MONTH", LASTD)
hr = PR + 1
for cc in range(2, LASTD + 1): db.cell(hr, cc).fill = FL(NAVY)
put(db, f"B{hr}", "NAME", F(8, True, "FFFFFF"), FL(NAVY), LT); db.merge_cells(f"B{hr}:E{hr}")
for m in range(12):
    c = put(db, f"{L(6 + m)}{hr}", SHORT[m], F(8, True, "FFFFFF"), FL(NAVY), C)
    c.hyperlink = Hyperlink(ref=c.coordinate, location=MLINK(m), display=SHORT[m])
put(db, f"R{hr}", "YEAR", F(8, True, "FFFFFF"), FL(ORG), C); db["S" + str(hr)].fill = FL(ORG); db.merge_cells(f"R{hr}:S{hr}")
db.row_dimensions[hr].height = 22
for i in range(CAP):
    r = hr + 1 + i; s_ = S0 + i; g = GRP(i)
    if i in SEP:
        db.row_dimensions[r].height = 5
        for c in range(2, LASTD + 1): db.cell(r, c).fill = FL(BLK)
        continue
    db.row_dimensions[r].height = 18
    put(db, f"B{r}", f'=IF(SETTINGS!B{s_}="","",SETTINGS!B{s_})', F(9, True), FL(g[1]) if g else None, NAME_AL, None, BOX)
    for c in "CDE": put(db, f"{c}{r}", None, fl=FL(g[1]) if g else None, bd=BOX)
    db.merge_cells(f"B{r}:E{r}")
    for m in range(12):
        w_ = f"{SREF('PROJ', m, i)}+{SREF('MOB', m, i)}"; l_ = f"{SREF('AL', m, i)}+{SREF('MC', m, i)}"
        put(db, f"{L(6 + m)}{r}", f'=IF($B{r}="","",IFERROR(({w_})/($V${HD + m}-({l_})),0))', F(9), None, C, '0%;-0%;"-"', BOX)
    wy = "+".join(f"{SREF('PROJ', m, i)}+{SREF('MOB', m, i)}" for m in range(12))
    ly = "+".join(f"{SREF('AL', m, i)}+{SREF('MC', m, i)}" for m in range(12))
    put(db, f"R{r}", f'=IF($B{r}="","",IFERROR(({wy})/({DAYS_YR}-({ly})),0))', F(10, True, ORG), FL("FFF1E6"), C, '0%;-0%;"-"', BOX)
    put(db, f"S{r}", None, fl=FL("FFF1E6"), bd=BOX); db.merge_cells(f"R{r}:S{r}")
PE_ = hr + CAP
db.conditional_formatting.add(f"F{hr + 1}:Q{PE_}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                                   mid_type="num", mid_value=0.5, mid_color="FBC9A8",
                                                                   end_type="num", end_value=1, end_color="E8742F"))
put(db, f"B{PE_ + 1}", "Each cell = that person's utilization in the month (darker orange = busier). Click a month to open it in the SCHEDULE. Name colours: green = office, orange = site, purple = HSE.", F(7, False, MUTED, True))
db.row_breaks.append(Break(id=PR - 1))   # print: page 1 = KPIs + charts, page 2 = by personnel
db.freeze_panes = "A5"
db.page_setup.orientation = "landscape"; db.page_setup.paperSize = db.PAPERSIZE_A4
db.page_setup.fitToWidth = 1; db.page_setup.fitToHeight = 2
db.sheet_properties.pageSetUpPr.fitToPage = True


wb.active = 0
wb.calculation.fullCalcOnLoad = True
# month banner in SCHEDULE also shows that month's utilization (from the DASHBOARD workings)
for m in range(12):
    js[f"{L(MSTART[m])}6"].value = f'="{MONTHS[m]} "&Tahun&"   ·   UTILIZATION "&TEXT({UTIL_M(m)},"0%")'
# separator rows between staff groups: one solid black line across each table
for k_ in SEP:
    for c in range(1, TOT0 + len(TKEYS)): js.cell(R0 + k_, c).fill = FL(BLK)
    for c in [*range(1, 17), *range(18, 22)]: sm.cell(RR0 + k_, c).fill = FL(BLK)   # A..P and R..U (Q is the gap)
    js.row_dimensions[R0 + k_].height = 6; sm.row_dimensions[RR0 + k_].height = 5
wb.save(OUT)
print("saved", OUT)
