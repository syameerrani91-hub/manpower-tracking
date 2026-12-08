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
    ("HAFIZUL ALI", "INSPECTION", "OFFICE"), ("MUHAMMAD SYAMEER", "INSPECTION", "OFFICE"),
    ("MOHAMAD NIZAM", "INSPECTION", "OFFICE"), ("MUHAMMAD EIZAZ FAHMY", "INSPECTION", "OFFICE"),
    ("RATHINES", "INSPECTION", "SITE"), ("RADZI", "INSPECTION", "SITE"), ("HUDES", "INSPECTION", "SITE"),
    ("IZZUDIN", "INSPECTION", "SITE"), ("BAIJURI BIN BAGAT", "INSPECTION", "SITE"),
    ("PATVINDERJIT", "INSPECTION", "SITE"), ("SHAHRIN", "INSPECTION", "OFFICE"),
    ("AMIR RUSYDI", "INSPECTION", "SITE"), ("AIMAN ALIAS", "INSPECTION", "SITE"),
    ("KHAIRUL FIKRI", "INSPECTION", "SITE"), ("NATHANIEL NGAU WAN", "INSPECTION", "SITE"),
    ("CARL RYAN KANYAN BALAN", "INSPECTION", "SITE"), ("ADAM ISMAIL PUTRA BIN MOHD NASIR", "INSPECTION", "SITE"),
    ("MOHAMMAD ASRASH NAZMI BIN SAZLI", "INSPECTION", "SITE"), ("MUHAMMAD BIN MOHD SHAH HILLMY", "INSPECTION", "SITE"),
    ("MOHD AZUAN BIN ABD AZIZ", "INSPECTION", "SITE"), ("MOHD AZHAR BIN MOHAMAD", "INSPECTION", "SITE"),
    ("AFIF FAKHRI BIN JAFFRI", "INSPECTION", "SITE"), ("MUHAMMAD SYABIL BIN SHUHAIMI", "INSPECTION", "SITE"),
    ("JAWIN BAJING", "HSE", "OFFICE"), ("NURUL SYUHADA BINTI OMAR", "HSE", "OFFICE"),
]
CAP = 30

HOLIDAYS = [  # source: kalendar.ecentral.my/kalendar-2027 (Jadual Hari Kelepasan Am 2027, Bahagian Kabinet JPM) - Sarawak
    ("2027-01-01", "New Year's Day", "National"), ("2027-02-06", "Chinese New Year", "National"),
    ("2027-02-07", "Chinese New Year (Day 2)", "National"), ("2027-02-08", "Chinese New Year (replacement)", "National"),
    ("2027-02-24", "Nuzul Al-Quran", "Not Sarawak*"), ("2027-03-10", "Hari Raya Aidilfitri", "National"),
    ("2027-03-11", "Hari Raya Aidilfitri (Day 2)", "National"), ("2027-03-26", "Good Friday", "Sarawak"),
    ("2027-05-01", "Labour Day", "National"), ("2027-05-17", "Hari Raya Haji", "National"),
    ("2027-05-20", "Wesak Day", "National"), ("2027-06-01", "Gawai Dayak", "Sarawak"),
    ("2027-06-02", "Gawai Dayak (Day 2)", "Sarawak"), ("2027-06-06", "Awal Muharram", "National"),
    ("2027-06-07", "Agong's Birthday", "National"), ("2027-06-08", "Awal Muharram (replacement)", "National"),
    ("2027-07-22", "Sarawak Independence Day", "Sarawak"), ("2027-08-15", "Prophet Muhammad's Birthday", "National"),
    ("2027-08-16", "Prophet's Birthday (replacement)", "National"), ("2027-08-31", "National Day", "National"),
    ("2027-09-16", "Malaysia Day", "National"), ("2027-10-09", "Sarawak Governor's Birthday", "Sarawak"),
    ("2027-10-28", "Deepavali", "Not Sarawak*"), ("2027-12-25", "Christmas Day", "National"),
]
HDATES = {datetime.date.fromisoformat(d) for d, _, _ in HOLIDAYS}

CODES = [("MOB", "Mobilization to site", "MOB"), ("DEMOB", "Demobilization from site", "MOB"),
         ("REPORT", "Reporting", "REPORT"), ("OFFICE", "Office work", "OFFICE"), ("WFH", "Work from home", "OFFICE"),
         ("TRAINING", "Course / training / work permit", "TRAIN"),
         ("A/L", "Annual leave", "LEAVE"), ("HALF A/L", "Half-day annual leave", "LEAVE"), ("S/L", "Sick leave", "LEAVE"),
         ("MC", "Medical certificate", "LEAVE"), ("H/L", "Hospitalization leave", "LEAVE"), ("C/L", "Compassionate leave", "LEAVE"),
         ("U/L", "Unpaid leave", "LEAVE"), ("P/L", "Paternity leave", "LEAVE"), ("M/L", "Maternity leave", "LEAVE"),
         ("B/L", "Bereavement leave", "LEAVE")]
MONTHS = ["JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"]
SHORT = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
DAYN = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

# ------------------------------------------------------------------ style
AR = "Arial"
NAVY, SLATE, INK, MUTED, LINE, BG = "1F2A44", "3B4A66", "1E293B", "6B7280", "D5DAE1", "F4F6F9"
ACCENT = "2F6FB2"
COL = {  # (fill, text)
    "JOB": ("C9EBD3", "14532D"), "MOB": ("CFE0F5", "1E3A8A"), "REPORT": ("E5D9F5", "5B21B6"),
    "OFFICE": ("E5E7EB", "374151"), "TRAIN": ("FCEBB6", "78350F"), "LEAVE": ("F9D3C0", "9A3412"),
    "PH": ("F6C9C9", "7F1D1D"), "WEEKEND": ("DCE1E8", "4B5563")}
WEEKEND_HDR, PH_HDR = "5B6B85", "B42318"

def F(sz=9, b=False, c=INK, i=False): return Font(name=AR, size=sz, bold=b, color=c, italic=i, underline=None)
def FL(c): return PatternFill("solid", fgColor="FF" + c, bgColor="FF" + c)   # bgColor needed for Excel CF fills
sd = Side(style="thin", color=LINE)
BOX = Border(left=sd, right=sd, top=sd, bottom=sd)
HB = Border(left=Side(style="thin", color="2B3958"), right=Side(style="thin", color="2B3958"))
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
    put(ws, "A2", sub, F(9, False, "B8C2D6"), FL(NAVY), Alignment(horizontal="left", vertical="top", indent=1))
    ws.row_dimensions[1].height = 28; ws.row_dimensions[2].height = 18
def jump(ws, ref, text, loc, bg=SLATE, fg="FFFFFF"):
    c = put(ws, ref, text, F(9, True, fg), FL(bg), C)
    c.hyperlink = Hyperlink(ref=ref, location=loc, display=text)
def section(ws, ref, text, span_to):
    put(ws, ref, text, F(10, True, NAVY), al=Alignment(vertical="bottom"))
    r = ws[ref].row
    for c in range(ws[ref].column, span_to + 1):
        ws.cell(r, c).border = Border(bottom=Side(style="medium", color=ACCENT))

wb = openpyxl.Workbook()
js = wb.active; js.title = "SCHEDULE 2027"
ut = wb.create_sheet("UTILIZATION")
sm = wb.create_sheet("SUMMARY")
st = wb.create_sheet("SETTINGS")
for ws in (js, ut, sm, st): ws.sheet_view.showGridLines = False

# ================================================================== SETTINGS
st.sheet_properties.tabColor = "8A94A6"
for k, w in {"A": 6, "B": 40, "C": 14, "D": 11, "E": 3, "F": 15, "G": 32, "H": 13, "I": 3, "J": 18, "K": 32}.items():
    st.column_dimensions[k].width = w
band(st, "SETTINGS", "Yellow cells can be edited. Names typed here appear in every month of the schedule.", 11)
put(st, "A4", "Year", F(9, True, MUTED), al=LT); put(st, "B4", YEAR, F(11, True, NAVY), al=LT, nf="0")
put(st, "A5", "Utilization target", F(9, True, MUTED), al=LT)
put(st, "B5", 0.8, F(11, True, "1D4ED8"), INPUT, LT, "0%", BOX)
wb.defined_names["Tahun"] = DefinedName("Tahun", attr_text="SETTINGS!$B$4")
wb.defined_names["Target"] = DefinedName("Target", attr_text="SETTINGS!$B$5")

section(st, "A7", "STAFF LIST", 4)
for i, h in enumerate(["NO", "STAFF NAME", "UNIT", "TYPE"]):
    put(st, f"{'ABCD'[i]}8", h, F(9, True, "FFFFFF"), FL(NAVY), C)
S0 = 9
for i in range(CAP):
    r = S0 + i
    put(st, f"A{r}", f'=IF(B{r}="","",{i+1})', F(9, False, MUTED), al=C, bd=BOX)
    for c in "BCD": put(st, f"{c}{r}", None, F(9, False, "1D4ED8"), INPUT, LT if c == "B" else C, None, BOX)
    if i < len(STAFF): st[f"B{r}"].value, st[f"C{r}"].value, st[f"D{r}"].value = STAFF[i]
S1 = S0 + CAP - 1
put(st, f"B{S1+1}", "New staff: type in an empty row. Staff who leave: delete the name.", F(8, False, MUTED, True))
put(st, f"B{S1+2}", "TYPE = OFFICE: name highlighted in SUMMARY. All staff count in utilization.", F(8, False, MUTED, True))
dv = DataValidation(type="list", formula1='"INSPECTION,HSE"', allow_blank=True, showErrorMessage=False); st.add_data_validation(dv); dv.add(f"C{S0}:C{S1}")
dv = DataValidation(type="list", formula1='"SITE,OFFICE"', allow_blank=True); st.add_data_validation(dv); dv.add(f"D{S0}:D{S1}")

section(st, "F7", "PUBLIC HOLIDAYS " + str(YEAR), 8)
for i, h in enumerate(["DATE", "HOLIDAY", "NOTE"]):
    put(st, f"{'FGH'[i]}8", h, F(9, True, "FFFFFF"), FL(NAVY), C)
H0, H1 = 9, 38
for i in range(H1 - H0 + 1):
    r = H0 + i
    put(st, f"F{r}", None, F(9, False, "1D4ED8"), INPUT, C, "ddd, dd mmm yyyy", BOX)
    put(st, f"G{r}", None, F(9, False, "1D4ED8"), INPUT, LT, None, BOX)
    put(st, f"H{r}", None, F(8, False, MUTED, True), INPUT, C, None, BOX)
    if i < len(HOLIDAYS):
        d, n, note = HOLIDAYS[i]
        st[f"F{r}"].value = datetime.datetime.fromisoformat(d); st[f"G{r}"].value = n; st[f"H{r}"].value = note or None
put(st, f"F{H1+1}", "Source: Jadual Hari Kelepasan Am 2027 (Bahagian Kabinet, JPM) via kalendar.ecentral.my.", F(8, False, MUTED, True))
put(st, f"F{H1+2}", "* Not a Sarawak holiday - kept because the 2026 schedule observed it. Delete the row if not applicable.", F(8, False, MUTED, True))
wb.defined_names["Holidays"] = DefinedName("Holidays", attr_text=f"SETTINGS!$F${H0}:$F${H1}")

section(st, "J7", "STATUS CODES", 11)
put(st, "J8", "CODE", F(9, True, "FFFFFF"), FL(NAVY), C); put(st, "K8", "MEANING", F(9, True, "FFFFFF"), FL(NAVY), C)
put(st, "J9", "026 / AM-P-27-xxx", F(9, True, COL["JOB"][1]), FL(COL["JOB"][0]), C, None, BOX)
put(st, "K9", "Job code / site (any other text = JOB)", al=LT, bd=BOX)
for i, (k, m, g) in enumerate(CODES):
    r = 10 + i
    put(st, f"J{r}", k, F(9, True, COL[g][1]), FL(COL[g][0]), C, None, BOX)
    put(st, f"K{r}", m, al=LT, bd=BOX)
CODE_R1 = 9 + len(CODES)
for i, (lab, key) in enumerate([("Public holiday", "PH"), ("Weekend (Sat / Sun)", "WEEKEND")]):
    r = CODE_R1 + 2 + i
    put(st, f"J{r}", None, fl=FL(COL[key][0]), bd=BOX); put(st, f"K{r}", lab, al=LT)
wb.defined_names["CodeList"] = DefinedName("CodeList", attr_text=f"SETTINGS!$J$10:$J${CODE_R1}")
r = CODE_R1 + 5
for t in ["Utilization = all work days (job, MOB/DEMOB, report,", "   office/WFH, training) ÷ (working days − leave).",
          "Working days = Mon-Fri minus public holidays."]:
    put(st, f"J{r}", t, F(8, False, MUTED, True)); r += 1

# ================================================================== SCHEDULE 2027
js.sheet_view.zoomScale = 90
js.sheet_properties.tabColor = ACCENT
DC0, DC1 = 3, 33
D0, D1 = L(DC0), L(DC1)
SUMC = {k: L(DC1 + 2 + i) for i, k in enumerate(["WORK", "SITE", "OFFICE", "LEAVE"])}   # AI..AL
LASTC = DC1 + 5
js.column_dimensions["A"].width = 5
js.column_dimensions["B"].width = 36
for c in range(DC0, DC1 + 1): js.column_dimensions[L(c)].width = 6.3
js.column_dimensions[L(DC1 + 1)].width = 1.5
for k in SUMC.values(): js.column_dimensions[k].width = 8.5
band(js, f"MANPOWER SCHEDULE {YEAR}", "Click a cell and pick a code from the drop-down, or type the job code (e.g. 026). Blank = available.", LASTC)
# month navigation (row 3) + legend (row 4)
put(js, "B3", "Go to month  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
BH = CAP + 3
B0 = 6
def brow(m): return B0 + m * BH
for m in range(12):
    a, b = L(DC0 + m * 2), L(DC0 + m * 2 + 1)
    jump(js, f"{a}3", SHORT[m], f"'SCHEDULE 2027'!A{brow(m)}")
    js[f"{b}3"].fill = FL(SLATE); js.merge_cells(f"{a}3:{b}3")
js.row_dimensions[3].height = 20
put(js, "B4", "Legend  ▸", F(8, True, MUTED), al=Alignment(horizontal="right", vertical="center", indent=1))
chips = [("JOB", "JOB"), ("MOB / DEMOB", "MOB"), ("REPORT", "REPORT"), ("OFFICE / WFH", "OFFICE"), ("TRAINING", "TRAIN"),
         ("LEAVE / MC", "LEAVE"), ("PUBLIC HOLIDAY", "PH"), ("WEEKEND", "WEEKEND")]
for j, (t, k) in enumerate(chips):
    a, b = L(DC0 + j * 3), L(DC0 + j * 3 + 2)
    put(js, f"{a}4", t, F(8, True, COL[k][1]), FL(COL[k][0]), C)
    for cc in range(DC0 + j * 3 + 1, DC0 + j * 3 + 3): js.cell(4, cc).fill = FL(COL[k][0])
    js.merge_cells(f"{a}4:{b}4")
js.row_dimensions[4].height = 18; js.row_dimensions[5].height = 8
js.freeze_panes = "C5"

dv = DataValidation(type="list", formula1="=CodeList", allow_blank=True, showErrorMessage=False)
js.add_data_validation(dv)
def cnt(rng, pats): return "+".join(f'COUNTIF({rng},"{p}")' for p in pats)
LEAVE = ["A/L*", "C/L*", "U/L*", "P/L*", "M/L*", "B/L*", "S/L*", "MC", "MC *", "H/L*"]
BLOCK = []
for m in range(12):
    T = brow(m); k = m + 1
    ndays = (datetime.date(YEAR + (k == 12), k % 12 + 1, 1) - datetime.date(YEAR, k, 1)).days
    put(js, f"A{T}", None, fl=FL(NAVY)); put(js, f"A{T+1}", "NO", F(8, True, "C9D2E3"), FL(SLATE), C)
    put(js, f"B{T}", f'="{MONTHS[m]} "&Tahun', F(13, True, "FFFFFF"), FL(NAVY), LT)
    put(js, f"B{T+1}", f'="Working days: "&NETWORKDAYS(DATE(Tahun,{k},1),EOMONTH(DATE(Tahun,{k},1),0),Holidays)', F(8, False, "C9D2E3"), FL(SLATE), LT)
    js.row_dimensions[T].height = 26; js.row_dimensions[T + 1].height = 15
    R0 = T + 2; R1 = R0 + CAP - 1
    BLOCK.append((m, R0))
    for d in range(1, 32):
        col = DC0 + d - 1; c = L(col)
        date = datetime.date(YEAR, k, d) if d <= ndays else None
        kind = None if date is None else "PH" if date in HDATES else "WE" if date.weekday() >= 5 else ""
        top = NAVY if kind in ("", None) else (PH_HDR if kind == "PH" else WEEKEND_HDR)
        sub = SLATE if kind in ("", None) else (PH_HDR if kind == "PH" else WEEKEND_HDR)
        if date is None: top = sub = "8A94A6"
        put(js, f"{c}{T}", f"=IF({d}<=DAY(EOMONTH(DATE(Tahun,{k},1),0)),DATE(Tahun,{k},{d}),0)", F(11, True, "FFFFFF"), FL(top), C, "d;;", HB)
        put(js, f"{c}{T+1}", f'=IF({c}{T}=0,"",CHOOSE(WEEKDAY({c}{T},2),"Mon","Tue","Wed","Thu","Fri","Sat","Sun"))',
            F(8, False, "E5E9F0"), FL(sub), C, None, HB)
        body = "8A94A6" if date is None else COL["PH"][0] if kind == "PH" else COL["WEEKEND"][0] if kind == "WE" else None
        for r in range(R0, R1 + 1):
            cell = js.cell(r, col)
            cell.font = F(7); cell.border = BOX
            cell.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
            if body: cell.fill = FL(body)
    for key, lab in zip(["WORK", "SITE", "OFFICE", "LEAVE"], ["Total\nWork", "Site +\nReport", "Office /\nTraining", "Leave /\nMC"]):
        col = SUMC[key]
        put(js, f"{col}{T}", lab, F(8, True, "FFFFFF"), FL(NAVY), CW); put(js, f"{col}{T+1}", None, fl=FL(NAVY))
        js.merge_cells(f"{col}{T}:{col}{T+1}")
    for i in range(CAP):
        r = R0 + i; s = S0 + i
        zebra = FL("F8FAFC") if i % 2 else None
        put(js, f"A{r}", f"=SETTINGS!A{s}", F(8, False, MUTED), zebra, C, None, BOX)
        put(js, f"B{r}", f'=IF(SETTINGS!B{s}="","",SETTINGS!B{s})', F(9, True), zebra, NAME_AL, None, BOX)
        rng = f"{D0}{r}:{D1}{r}"
        K_, S_, O_, C_ = (SUMC[x] for x in ["WORK", "SITE", "OFFICE", "LEAVE"])
        put(js, f"{O_}{r}", f"={cnt(rng, ['OFFICE*', 'WFH*', 'TRAINING*'])}", F(9), zebra, C, "0;-0;", BOX)
        put(js, f"{C_}{r}", f"={cnt(rng, LEAVE)}+0.5*COUNTIF({rng},\"HALF*\")", F(9, False, COL["LEAVE"][1]), zebra, C, "0.#;-0.#;", BOX)
        put(js, f"{S_}{r}", f"=MAX(0,COUNTA({rng})-{O_}{r}-({cnt(rng, LEAVE + ['HALF*'])}))", F(9, True, COL["JOB"][1]), zebra, C, "0;-0;", BOX)
        put(js, f"{K_}{r}", f"={S_}{r}+{O_}{r}", F(9, True), zebra, C, "0;-0;", BOX)
    # entries coloured by code (overrides the weekend / holiday column fill)
    grid = f"{D0}{R0}:{D1}{R1}"; tl = f"{D0}{R0}"
    dv.add(grid)
    cf = js.conditional_formatting
    rules = [(["A/L", "HALF", "C/L", "U/L", "P/L", "M/L", "B/L", "S/L", "MC", "H/L"], "LEAVE"), (["MOB", "DEMOB"], "MOB"),
             (["REPORT"], "REPORT"), (["OFFICE", "WFH"], "OFFICE"), (["TRAINING"], "TRAIN")]
    for pats, key in rules:
        cond = "OR(" + ",".join(f'LEFT({tl},{len(p)})="{p}"' for p in pats) + ")"
        cf.add(grid, FormulaRule(formula=[cond], fill=FL(COL[key][0]), font=Font(color="FF" + COL[key][1], bold=True), stopIfTrue=True))
    cf.add(grid, FormulaRule(formula=[f'{tl}<>""'], fill=FL(COL["JOB"][0]), font=Font(color="FF" + COL["JOB"][1], bold=True), stopIfTrue=True))
    # holidays added later in SETTINGS still get shaded
    cf.add(grid, FormulaRule(formula=[f"COUNTIF(Holidays,{D0}${T})>0"], fill=FL(COL["PH"][0])))
    hdr = f"{D0}{T}:{D1}{T+1}"
    cf.add(hdr, FormulaRule(formula=[f"{D0}${T}=TODAY()"], fill=FL("F59E0B"), font=Font(color="FF000000", bold=True)))
    cf.add(hdr, FormulaRule(formula=[f"COUNTIF(Holidays,{D0}${T})>0"], fill=FL(PH_HDR)))
js.page_setup.orientation = "landscape"; js.page_setup.fitToWidth = 1; js.page_setup.fitToHeight = 0
js.sheet_properties.pageSetUpPr.fitToPage = True
SCH = "'SCHEDULE 2027'!"

# ================================================================== SUMMARY (per staff, per month)
sm.sheet_properties.tabColor = "15803D"
sm.column_dimensions["A"].width = 5; sm.column_dimensions["B"].width = 38
for j in range(12): sm.column_dimensions[L(3 + j)].width = 7
for c, w in zip("OPQRS", [9, 2, 11, 12, 9]): sm.column_dimensions[c].width = w
band(sm, f"MANPOWER SUMMARY {YEAR}", "Total work days per staff per month (site + report + office + training). Auto-calculated from SCHEDULE 2027.", 19)
heads = ["NO", "NAME"] + SHORT + ["TOTAL", None, "SITE\nWORKDAY\n+ REPORT", "OFFICE /\nCOURSE /\nTRAINING", "LEAVE /\nMC"]
for i, h in enumerate(heads):
    if h is None: continue
    c = L(i + 1)
    put(sm, f"{c}4", h, F(9, True, "FFFFFF"), FL(NAVY), CW)
    if 2 <= i < 14:
        sm[f"{c}4"].hyperlink = Hyperlink(ref=f"{c}4", location=f"{SCH}A{brow(i-2)}")
sm.row_dimensions[4].height = 42
put(sm, "B5", "Working days (Mon-Fri less public holidays)", F(8, False, MUTED, True), FL(BG), LT)
put(sm, "A5", None, fl=FL(BG))
for j in range(12):
    put(sm, f"{L(3+j)}5", f"=NETWORKDAYS(DATE(Tahun,{j+1},1),EOMONTH(DATE(Tahun,{j+1},1),0),Holidays)", F(8, True, MUTED), FL(BG), C)
RR0 = 6
for i in range(CAP):
    r = RR0 + i; s = S0 + i
    zebra = FL("F8FAFC") if i % 2 else None
    put(sm, f"A{r}", f"=SETTINGS!A{s}", F(8, False, MUTED), zebra, C, None, BOX)
    put(sm, f"B{r}", f'=IF(SETTINGS!B{s}="","",SETTINGS!B{s}&IF(SETTINGS!C{s}="HSE"," (HSE)",""))', F(9), zebra, NAME_AL, None, BOX)
    for j in range(12):
        put(sm, f"{L(3+j)}{r}", f"={SCH}{SUMC['WORK']}{BLOCK[j][1] + i}", F(9), zebra, C, "0;-0;", BOX)
    put(sm, f"O{r}", f"=SUM(C{r}:N{r})", F(9, True), FL("EEF2F7"), C, "0;-0;", BOX)
    for col, key in (("Q", "SITE"), ("R", "OFFICE"), ("S", "LEAVE")):
        f = "=" + "+".join(f"{SCH}{SUMC[key]}{BLOCK[j][1] + i}" for j in range(12))
        put(sm, f"{col}{r}", f, F(9, col == "Q", COL["LEAVE"][1] if col == "S" else INK), zebra, C, "0.#;-0.#;" if col == "S" else "0;-0;", BOX)
RT = RR0 + CAP
put(sm, f"A{RT}", None, fl=FL(NAVY)); put(sm, f"B{RT}", "TOTAL", F(9, True, "FFFFFF"), FL(NAVY), LT)
for c in [L(3 + j) for j in range(12)] + ["O", "Q", "R", "S"]:
    put(sm, f"{c}{RT}", f"=SUM({c}{RR0}:{c}{RT-1})", F(9, True, "FFFFFF"), FL(NAVY), C, "#,##0;-#,##0;-")
sm.freeze_panes = f"C{RR0}"
sm.conditional_formatting.add(f"B{RR0}:B{RT-1}", FormulaRule(formula=[f'SETTINGS!$D{S0}="OFFICE"'], fill=FL("FFF1A8")))
sm.conditional_formatting.add(f"C{RR0}:N{RT-1}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                               end_type="num", end_value=25, end_color="5FB87A"))
put(sm, f"B{RT+1}", "Highlighted names = office staff (TYPE = OFFICE in SETTINGS).", F(8, False, MUTED, True))

# ================================================================== UTILIZATION (overall)
ut.sheet_properties.tabColor = "B45309"
widths = {"A": 2, "B": 13, "C": 11, "D": 11, "E": 12, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 2,
          "L": 5, "M": 34, "N": 10, "O": 10, "P": 10, "Q": 10, "R": 12}
for k, w in widths.items(): ut.column_dimensions[k].width = w
band(ut, f"OVERALL MANPOWER UTILIZATION {YEAR}", "All staff (site + office). Utilization = work days (site + report + office + training) ÷ (working days − leave).", 18)
# report period
put(ut, "B4", "Report up to", F(9, True, MUTED), al=Alignment(horizontal="left", vertical="center"))
put(ut, "D4", "=IF(YEAR(TODAY())=Tahun,MONTH(TODAY()),IF(YEAR(TODAY())>Tahun,12,1))", F(11, True, "1D4ED8"), INPUT, C, "0", BOX)
put(ut, "E4", '=INDEX({"JAN","FEB","MAR","APR","MAY","JUN","JUL","AUG","SEP","OCT","NOV","DEC"},D4)&" "&Tahun', F(11, True, NAVY), al=LT)
put(ut, "G4", "← month number 1-12 (auto = current month). Overwrite to change the YTD period.", F(8, False, MUTED, True))
wb.defined_names["RptMonth"] = DefinedName("RptMonth", attr_text="UTILIZATION!$D$4")
dvm = DataValidation(type="whole", operator="between", formula1="1", formula2="12"); ut.add_data_validation(dvm); dvm.add("D4")
ut.row_dimensions[4].height = 22

# monthly table
M0 = 13
section(ut, f"B{M0-1}", "MONTHLY UTILIZATION  (all staff)", 10)
mh = ["MONTH", "WORKING\nDAYS", "HEAD-\nCOUNT", "AVAILABLE\nMAN-DAYS", "SITE\nMAN-DAYS", "OFFICE /\nTRAINING", "LEAVE\nDAYS", "UTILIZATION", "vs TARGET"]
for i, h in enumerate(mh):
    put(ut, f"{L(2+i)}{M0}", h, F(8, True, "FFFFFF"), FL(NAVY), CW)
ut.row_dimensions[M0].height = 30
TYPE_RNG = f"SETTINGS!$D${S0}:$D${S1}"; NAME_RNG = f"SETTINGS!$B${S0}:$B${S1}"
for j in range(12):
    r = M0 + 1 + j; R0 = BLOCK[j][1]; R1 = R0 + CAP - 1
    zebra = FL("F8FAFC") if j % 2 else None
    def blk(key): return f"{SCH}${SUMC[key]}${R0}:${SUMC[key]}${R1}"
    c = put(ut, f"B{r}", SHORT[j], F(9, True, ACCENT), zebra, C, None, BOX)
    c.hyperlink = Hyperlink(ref=f"B{r}", location=f"{SCH}A{brow(j)}")
    put(ut, f"C{r}", f"=NETWORKDAYS(DATE(Tahun,{j+1},1),EOMONTH(DATE(Tahun,{j+1},1),0),Holidays)", F(9), zebra, C, "0", BOX)
    put(ut, f"D{r}", f'=COUNTIF({NAME_RNG},"?*")', F(9), zebra, C, "0", BOX)
    put(ut, f"H{r}", f'=SUM({blk("LEAVE")})', F(9, False, COL["LEAVE"][1]), zebra, C, "#,##0.#;-#,##0.#;-", BOX)
    put(ut, f"E{r}", f"=MAX(0,C{r}*D{r}-H{r})", F(9), zebra, C, "#,##0.#", BOX)
    put(ut, f"F{r}", f'=SUM({blk("SITE")})', F(9, True, COL["JOB"][1]), zebra, C, "#,##0;-#,##0;-", BOX)
    put(ut, f"G{r}", f'=SUM({blk("OFFICE")})', F(9), zebra, C, "#,##0;-#,##0;-", BOX)
    put(ut, f"I{r}", f"=IF(E{r}=0,0,(F{r}+G{r})/E{r})", F(10, True), zebra, C, "0%", BOX)
    put(ut, f"J{r}", f'=IF(F{r}+G{r}=0,"–",IF(I{r}>=Target,"▲ On target",IF(I{r}>=Target-0.15,"● Near","▼ Below")))', F(8, True), zebra, C, None, BOX)
MT = M0 + 13
put(ut, f"B{MT}", "YEAR", F(9, True, "FFFFFF"), FL(NAVY), C)
put(ut, f"C{MT}", f"=SUM(C{M0+1}:C{M0+12})", F(9, True, "FFFFFF"), FL(NAVY), C, "0")
put(ut, f"D{MT}", f"=D{M0+12}", F(9, True, "FFFFFF"), FL(NAVY), C, "0")
for c in "EFGH": put(ut, f"{c}{MT}", f"=SUM({c}{M0+1}:{c}{M0+12})", F(9, True, "FFFFFF"), FL(NAVY), C, "#,##0.#;-#,##0.#;-")
put(ut, f"I{MT}", f"=IF(E{MT}=0,0,(F{MT}+G{MT})/E{MT})", F(10, True, "FFFFFF"), FL(NAVY), C, "0%")
put(ut, f"J{MT}", None, fl=FL(NAVY))
ucf = ut.conditional_formatting
ucf.add(f"I{M0+1}:I{M0+12}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="5B8DEF", showValue=True))
for txt, col in (("▲", "15803D"), ("●", "B45309"), ("▼", "B42318")):
    ucf.add(f"J{M0+1}:J{M0+12}", FormulaRule(formula=[f'LEFT(J{M0+1},1)="{txt}"'], font=Font(color="FF" + col, bold=True)))

# KPI cards (row 6-9), YTD up to RptMonth
yrng = lambda c: f"SUMPRODUCT(({c}{M0+1}:{c}{M0+12})*(ROW({c}{M0+1}:{c}{M0+12})-{M0}<=RptMonth))"
kpis = [("YTD UTILIZATION", f"=IF({yrng('E')}=0,0,({yrng('F')}+{yrng('G')})/{yrng('E')})", "0%"),
        ("WORK MAN-DAYS (YTD)", f"={yrng('F')}+{yrng('G')}", "#,##0"),
        ("TOTAL STAFF", f"=D{M0+1}", "0"),
        ("LEAVE DAYS (YTD)", f"={yrng('H')}", "#,##0.#")]
for i, (lab, fm, nf) in enumerate(kpis):
    a, b = L(2 + i * 2), L(3 + i * 2)
    for rr in (6, 7, 8):
        for cc in (2 + i * 2, 3 + i * 2): ut.cell(rr, cc).fill = FL(BG)
    ut.cell(6, 2 + i * 2).border = Border(top=Side(style="thick", color=ACCENT if i else "15803D"))
    ut.cell(6, 3 + i * 2).border = Border(top=Side(style="thick", color=ACCENT if i else "15803D"))
    put(ut, f"{a}6", lab, F(8, True, MUTED), FL(BG), C); ut.merge_cells(f"{a}6:{b}6")
    put(ut, f"{a}7", fm, F(22, True, NAVY), FL(BG), C, nf); ut.merge_cells(f"{a}7:{b}8")
ut.row_dimensions[6].height = 20; ut.row_dimensions[7].height = 22; ut.row_dimensions[8].height = 18
put(ut, "B9", '="YTD period: JAN – "&E4&"   ·   Target "&TEXT(Target,"0%")', F(8, False, MUTED, True))
ucf.add("B7:C8", FormulaRule(formula=["$B$7>=Target"], font=Font(color="FF15803D", bold=True)))
ucf.add("B7:C8", FormulaRule(formula=["AND($B$7>0,$B$7<Target)"], font=Font(color="FFB42318", bold=True)))

# per-staff YTD table
P0 = 6
section(ut, "L4", "UTILIZATION BY STAFF  (Jan – report month)", 18)
for i, h in enumerate(["NO", "NAME", "TYPE", "WORK\nDAYS", "LEAVE\nDAYS", "AVAILABLE\nDAYS", "UTILIZATION"]):
    put(ut, f"{L(12+i)}{P0}", h, F(8, True, "FFFFFF"), FL(NAVY), CW)
ut.row_dimensions[P0].height = 30
for i in range(CAP):
    r = P0 + 1 + i; s = S0 + i
    zebra = FL("F8FAFC") if i % 2 else None
    put(ut, f"L{r}", f"=SETTINGS!A{s}", F(8, False, MUTED), zebra, C, None, BOX)
    put(ut, f"M{r}", f'=IF(SETTINGS!B{s}="","",SETTINGS!B{s})', F(9), zebra, NAME_AL, None, BOX)
    put(ut, f"N{r}", f'=IF(SETTINGS!B{s}="","",SETTINGS!D{s})', F(8, False, MUTED), zebra, C, None, BOX)
    site = "+".join(f"({j+1}<=RptMonth)*{SCH}{SUMC['WORK']}{BLOCK[j][1] + i}" for j in range(12))
    leave = "+".join(f"({j+1}<=RptMonth)*{SCH}{SUMC['LEAVE']}{BLOCK[j][1] + i}" for j in range(12))
    put(ut, f"O{r}", f'=IF(M{r}="","",{site})', F(9, True, COL["JOB"][1]), zebra, C, "0", BOX)
    put(ut, f"P{r}", f'=IF(M{r}="","",{leave})', F(9, False, COL["LEAVE"][1]), zebra, C, "0.#;-0.#;0", BOX)
    put(ut, f"Q{r}", f'=IF(M{r}="","",MAX(0,SUMPRODUCT(($C${M0+1}:$C${M0+12})*(ROW($C${M0+1}:$C${M0+12})-{M0}<=RptMonth))-P{r}))', F(9), zebra, C, "0.#", BOX)
    put(ut, f"R{r}", f'=IF(M{r}="","",IF(Q{r}=0,0,O{r}/Q{r}))', F(9, True), zebra, C, "0%", BOX)
PE = P0 + CAP
ucf.add(f"R{P0+1}:R{PE}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="5B8DEF", showValue=True))

# combo chart: site man-days (columns) + utilization (line)
bar = BarChart(); bar.type = "col"; bar.grouping = "stacked"; bar.overlap = 100
bar.add_data(Reference(ut, min_col=6, max_col=7, min_row=M0, max_row=M0 + 12), titles_from_data=True)
bar.set_categories(Reference(ut, min_col=2, min_row=M0 + 1, max_row=M0 + 12))
bar.series[0].graphicalProperties.solidFill = "1F2A44"; bar.series[0].graphicalProperties.line.noFill = True
bar.series[0].tx = None
from openpyxl.chart.series import SeriesLabel
bar.series[0].tx = SeriesLabel(v="Site man-days"); bar.series[1].tx = SeriesLabel(v="Office / training man-days")
bar.series[1].graphicalProperties.solidFill = "9DB4D9"; bar.series[1].graphicalProperties.line.noFill = True
bar.gapWidth = 70
bar.y_axis.title = "Man-days"; bar.y_axis.majorGridlines = None
line = LineChart()
line.add_data(Reference(ut, min_col=9, min_row=M0, max_row=M0 + 12), titles_from_data=True)
line.series[0].tx = SeriesLabel(v="Utilization %")
line.series[0].graphicalProperties.line.solidFill = "F59E0B"; line.series[0].graphicalProperties.line.width = 28000
line.series[0].marker.symbol = "circle"; line.series[0].marker.size = 6
line.series[0].marker.graphicalProperties.solidFill = "F59E0B"; line.series[0].marker.graphicalProperties.line.solidFill = "F59E0B"
line.y_axis.axId = 200; line.y_axis.title = "Utilization"; line.y_axis.number_format = "0%"
line.y_axis.crosses = "max"; line.y_axis.majorGridlines = None
line.y_axis.scaling.min = 0; line.y_axis.scaling.max = 1.2
bar += line
bar.title = "Monthly man-days & utilization"; bar.title.overlay = False
bar.legend.position = "b"; bar.legend.overlay = False
bar.roundedCorners = False
bar.x_axis.delete = False; bar.y_axis.delete = False; line.y_axis.delete = False
bar.height = 8.5; bar.width = 19.5
ut.add_chart(bar, f"B{MT+2}")
ut.freeze_panes = "A5"
for ws_ in (ut, sm, st):
    ws_.page_setup.orientation = "landscape"; ws_.page_setup.fitToWidth = 1; ws_.page_setup.fitToHeight = 0
    ws_.sheet_properties.pageSetUpPr.fitToPage = True

wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT)
