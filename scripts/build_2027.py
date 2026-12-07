"""Build the simple 2027 Manpower Tracking workbook (3 tabs).

Usage:  python3 scripts/build_2027.py "2027 - Manpower Tracking.xlsx"
Tabs: JADUAL 2027 (12 months stacked, one block per month) | RINGKASAN | TETAPAN (names, holidays, codes)
"""
import openpyxl, sys, datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import FormulaRule, ColorScaleRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.hyperlink import Hyperlink

OUT = sys.argv[1] if len(sys.argv) > 1 else "2027 - Manpower Tracking.xlsx"
YEAR = 2027

# Names as in the 2026 FULLTIMER grid (Inspection Service Line + HSE), resigned staff and SMD left out.
# (name, unit, type)  type OFFICE = yellow "office staff" in the 2026 utilisation summary
STAFF = [
    ("HAFIZUL ALI", "INSPECTION", "OFFICE"),
    ("MUHAMMAD SYAMEER", "INSPECTION", "OFFICE"),
    ("MOHAMAD NIZAM", "INSPECTION", "OFFICE"),
    ("MUHAMMAD EIZAZ FAHMY", "INSPECTION", "OFFICE"),
    ("RATHINES", "INSPECTION", "SITE"),
    ("RADZI", "INSPECTION", "SITE"),
    ("HUDES", "INSPECTION", "SITE"),
    ("IZZUDIN", "INSPECTION", "SITE"),
    ("BAIJURI BIN BAGAT", "INSPECTION", "SITE"),
    ("PATVINDERJIT", "INSPECTION", "SITE"),
    ("SHAHRIN", "INSPECTION", "OFFICE"),
    ("AMIR RUSYDI", "INSPECTION", "SITE"),
    ("AIMAN ALIAS", "INSPECTION", "SITE"),
    ("KHAIRUL FIKRI", "INSPECTION", "SITE"),
    ("NATHANIEL NGAU WAN", "INSPECTION", "SITE"),
    ("CARL RYAN KANYAN BALAN", "INSPECTION", "SITE"),
    ("ADAM ISMAIL PUTRA BIN MOHD NASIR", "INSPECTION", "SITE"),
    ("MOHAMMAD ASRASH NAZMI BIN SAZLI", "INSPECTION", "SITE"),
    ("MUHAMMAD BIN MOHD SHAH HILLMY", "INSPECTION", "SITE"),
    ("MOHD AZUAN BIN ABD AZIZ", "INSPECTION", "SITE"),
    ("MOHD AZHAR BIN MOHAMAD", "INSPECTION", "SITE"),
    ("AFIF FAKHRI BIN JAFFRI", "INSPECTION", "SITE"),
    ("MUHAMMAD SYABIL BIN SHUHAIMI", "INSPECTION", "SITE"),
    ("JAWIN BAJING", "HSE", "OFFICE"),
    ("NURUL SYUHADA BINTI OMAR", "HSE", "OFFICE"),
]
CAP = 30                      # rows per month block (spare rows for new staff)

HOLIDAYS = [
    ("2027-01-01", "Tahun Baru", ""), ("2027-02-06", "Tahun Baru Cina", ""),
    ("2027-02-07", "Tahun Baru Cina (hari 2)", ""), ("2027-02-08", "Cuti ganti TBC", "anggaran"),
    ("2027-02-24", "Nuzul Al-Quran", "anggaran"), ("2027-03-10", "Hari Raya Aidilfitri", "anggaran"),
    ("2027-03-11", "Hari Raya Aidilfitri (hari 2)", "anggaran"), ("2027-03-26", "Good Friday", ""),
    ("2027-05-01", "Hari Pekerja", ""), ("2027-05-17", "Hari Raya Aidiladha", "anggaran"),
    ("2027-05-20", "Hari Wesak", "anggaran"), ("2027-06-01", "Hari Gawai", ""),
    ("2027-06-02", "Hari Gawai (hari 2)", ""), ("2027-06-07", "Hari Keputeraan Agong", ""),
    ("2027-06-08", "Awal Muharram (cuti ganti)", "anggaran"), ("2027-07-22", "Hari Sarawak", ""),
    ("2027-08-16", "Maulidur Rasul (cuti ganti)", "anggaran"), ("2027-08-31", "Hari Kebangsaan", ""),
    ("2027-09-16", "Hari Malaysia", ""), ("2027-10-09", "Hari Jadi TYT Sarawak", "anggaran"),
    ("2027-10-29", "Deepavali", "anggaran"), ("2027-12-25", "Hari Krismas", ""),
]
# code, meaning, colour group
CODES = [("MOB", "Mobilisasi ke site"), ("DEMOB", "Balik dari site"), ("REPORT", "Siapkan report"),
         ("OFFICE", "Kerja di pejabat"), ("WFH", "Kerja dari rumah"), ("TRAINING", "Kursus / training / permit"),
         ("A/L", "Cuti tahunan"), ("HALF A/L", "Cuti separuh hari"), ("S/L", "Cuti sakit"), ("MC", "Sijil sakit"),
         ("H/L", "Cuti hospital"), ("C/L", "Cuti ehsan"), ("U/L", "Cuti tanpa gaji"), ("P/L", "Cuti paterniti"),
         ("M/L", "Cuti bersalin"), ("B/L", "Cuti kematian")]

MONTHS = ["JANUARI", "FEBRUARI", "MAC", "APRIL", "MEI", "JUN", "JULAI", "OGOS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DISEMBER"]
SHORT = ["JAN", "FEB", "MAC", "APR", "MEI", "JUN", "JUL", "OGO", "SEP", "OKT", "NOV", "DIS"]

# ------------------------------------------------------------------ style
AR = "Arial"
INK, MUTED, LINE, NAVY = "1E293B", "64748B", "CBD5E1", "1E3A5F"
def F(sz=10, b=False, c=INK, i=False): return Font(name=AR, size=sz, bold=b, color=c, italic=i)
def FL(c): return PatternFill("solid", fgColor=c)
sd = Side(style="thin", color=LINE)
BOX = Border(left=sd, right=sd, top=sd, bottom=sd)
C = Alignment(horizontal="center", vertical="center")
CW = Alignment(horizontal="center", vertical="center", wrap_text=True)
LT = Alignment(horizontal="left", vertical="center", indent=1)
NAME_AL = Alignment(horizontal="left", vertical="center", indent=1, shrink_to_fit=True)
INPUT = FL("FFFBEB")
def put(ws, ref, v=None, f=None, fl=None, al=None, nf=None, bd=None):
    c = ws[ref]
    if v is not None: c.value = v
    c.font = f or F()
    if fl: c.fill = fl
    if al: c.alignment = al
    if nf: c.number_format = nf
    if bd: c.border = bd
    return c
def jump(ws, ref, text, loc, bg):
    c = put(ws, ref, text, F(9, True, "FFFFFF"), FL(bg), C)
    c.hyperlink = Hyperlink(ref=ref, location=loc, display=text)

COL = {  # fill, text
    "JOB": ("C6EFCE", "006100"), "MOB": ("BDD7EE", "1F4E78"), "REPORT": ("E4C1F9", "6B21A8"),
    "OFFICE": ("E7E6E6", "3A3838"), "TRAIN": ("FFE699", "7F6000"), "CUTI": ("F8CBAD", "C00000"),
    "PH": ("F4B6B6", "7F1D1D"), "WEEKEND": ("D9D9D9", "595959")}

wb = openpyxl.Workbook()
js = wb.active; js.title = "JADUAL 2027"
rk = wb.create_sheet("RINGKASAN")
st = wb.create_sheet("TETAPAN")

# ================================================================== TETAPAN
st.sheet_view.showGridLines = False
st.sheet_properties.tabColor = "808080"
for k, w in {"A": 5, "B": 38, "C": 13, "D": 11, "E": 3, "F": 14, "G": 30, "H": 10, "I": 3, "J": 11, "K": 28}.items():
    st.column_dimensions[k].width = w
put(st, "A1", "TETAPAN", F(16, True, NAVY)); st.row_dimensions[1].height = 26
put(st, "A2", "Sel kuning = boleh ubah. Nama yang ditaip di sini akan keluar dalam semua bulan di JADUAL.", F(9, False, MUTED, True))
put(st, "F2", "Tahun:", F(10, True), al=Alignment(horizontal="right"))
put(st, "G2", YEAR, F(12, True, "0000FF"), INPUT, C, "0", BOX)
wb.defined_names["Tahun"] = DefinedName("Tahun", attr_text="TETAPAN!$G$2")

# staff list
for i, h in enumerate(["NO", "NAMA STAFF", "UNIT", "JENIS"]):
    put(st, f"{'ABCD'[i]}5", h, F(10, True, "FFFFFF"), FL(NAVY), C)
S0 = 6
for i in range(CAP):
    r = S0 + i
    put(st, f"A{r}", f'=IF(B{r}="","",{i+1})', F(9, False, MUTED), al=C, bd=BOX)
    for c in "BCD": put(st, f"{c}{r}", None, F(10, False, "0000FF"), INPUT, LT if c == "B" else C, None, BOX)
    if i < len(STAFF):
        st[f"B{r}"].value, st[f"C{r}"].value, st[f"D{r}"].value = STAFF[i]
S1 = S0 + CAP - 1
put(st, f"B{S1+1}", "Staff baru: taip di baris kosong. Staff berhenti: padam nama (atau tulis (RESIGNED) hujung nama).", F(8, False, MUTED, True))
put(st, f"B{S1+2}", "JENIS = OFFICE → nama berwarna kuning dalam RINGKASAN (macam 'office staff' tahun 2026).", F(8, False, MUTED, True))
dv = DataValidation(type="list", formula1='"INSPECTION,HSE"', allow_blank=True, showErrorMessage=False); st.add_data_validation(dv); dv.add(f"C{S0}:C{S1}")
dv = DataValidation(type="list", formula1='"SITE,OFFICE"', allow_blank=True); st.add_data_validation(dv); dv.add(f"D{S0}:D{S1}")

# holidays
for i, h in enumerate(["TARIKH", "CUTI UMUM", "NOTA"]):
    put(st, f"{'FGH'[i]}5", h, F(10, True, "FFFFFF"), FL(NAVY), C)
H0, H1 = 6, 35
for i in range(H1 - H0 + 1):
    r = H0 + i
    put(st, f"F{r}", None, F(10, False, "0000FF"), INPUT, C, "dd mmm yyyy", BOX)
    put(st, f"G{r}", None, F(10, False, "0000FF"), INPUT, LT, None, BOX)
    put(st, f"H{r}", None, F(8, False, MUTED, True), INPUT, C, None, BOX)
    if i < len(HOLIDAYS):
        d, n, note = HOLIDAYS[i]
        st[f"F{r}"].value = datetime.datetime.strptime(d, "%Y-%m-%d"); st[f"G{r}"].value = n; st[f"H{r}"].value = note or None
put(st, f"F{H1+1}", "'anggaran' = ikut anak bulan / kalendar, sila sahkan dengan kalendar rasmi.", F(8, False, MUTED, True))
wb.defined_names["Holidays"] = DefinedName("Holidays", attr_text=f"TETAPAN!$F${H0}:$F${H1}")

# codes
put(st, "J5", "KOD", F(10, True, "FFFFFF"), FL(NAVY), C); put(st, "K5", "MAKSUD", F(10, True, "FFFFFF"), FL(NAVY), C)
grp = {"MOB": "MOB", "DEMOB": "MOB", "REPORT": "REPORT", "OFFICE": "OFFICE", "WFH": "OFFICE", "TRAINING": "TRAIN"}
put(st, "J6", "026 / AM-P-27-xxx", F(9, True, COL["JOB"][1]), FL(COL["JOB"][0]), C, None, BOX)
put(st, "K6", "Kod job / nama site (teks lain = JOB)", al=LT, bd=BOX)
for i, (k, m) in enumerate(CODES):
    r = 7 + i; g = grp.get(k, "CUTI")
    put(st, f"J{r}", k, F(10, True, COL[g][1]), FL(COL[g][0]), C, None, BOX)
    put(st, f"K{r}", m, al=LT, bd=BOX)
CODE_R1 = 6 + len(CODES)
for i, (lab, key) in enumerate([("Cuti umum", "PH"), ("Sabtu / Ahad", "WEEKEND")]):
    r = CODE_R1 + 2 + i
    put(st, f"J{r}", None, fl=FL(COL[key][0]), bd=BOX); put(st, f"K{r}", lab, al=LT)
wb.defined_names["KodList"] = DefinedName("KodList", attr_text=f"TETAPAN!$J$7:$J${CODE_R1}")

# ================================================================== JADUAL 2027
js.sheet_view.showGridLines = False
js.sheet_view.zoomScale = 90
js.sheet_properties.tabColor = "2E75B6"
DC0, DC1 = 3, 33                   # day 1 = C ... day 31 = AG
D0, D1 = L(DC0), L(DC1)
SUMC = {k: L(DC1 + 2 + i) for i, k in enumerate(["KERJA", "SITE", "OFIS", "CUTI"])}   # AI..AL
js.column_dimensions["A"].width = 4.5
js.column_dimensions["B"].width = 34
for c in range(DC0, DC1 + 1): js.column_dimensions[L(c)].width = 6.5
js.column_dimensions[L(DC1 + 1)].width = 1.5
for k in SUMC.values(): js.column_dimensions[k].width = 8

put(js, "A1", '="MANPOWER TRACKING "&Tahun', F(18, True, NAVY), al=Alignment(vertical="center"))
js.row_dimensions[1].height = 30
put(js, "A2", "Klik kotak → pilih kod dari dropdown, atau taip kod job (cth 026). Kosong = free.", F(9, False, MUTED, True))
# legend chips row 2
chips = [("JOB", "JOB"), ("MOB/DEMOB", "MOB"), ("REPORT", "REPORT"), ("OFFICE", "OFFICE"), ("TRAINING", "TRAIN"),
         ("CUTI / MC", "CUTI"), ("CUTI UMUM", "PH"), ("SAB/AHAD", "WEEKEND")]
for j, (t, k) in enumerate(chips):
    a = L(DC0 + 8 + j * 3); b = L(DC0 + 10 + j * 3)
    put(js, f"{a}2", t, F(8, True, COL[k][1]), FL(COL[k][0]), C); js.merge_cells(f"{a}2:{b}2")
# month jump row 3
put(js, "B3", "Pergi ke bulan  ▸", F(9, True, MUTED), al=Alignment(horizontal="right", vertical="center"))
BH = CAP + 3          # block height: title/date row + weekday row + CAP staff + gap
B0 = 5
def brow(m): return B0 + m * BH
for m in range(12):
    a = L(DC0 + m * 2); b = L(DC0 + m * 2 + 1)
    jump(js, f"{a}3", SHORT[m], f"'JADUAL 2027'!A{brow(m)}", ["2E75B6", "2E75B6", "2E75B6", "548235", "548235", "548235",
                                                                "C55A11", "C55A11", "C55A11", "7030A0", "7030A0", "7030A0"][m])
    js.merge_cells(f"{a}3:{b}3")
js.row_dimensions[3].height = 20
js.freeze_panes = "C4"

dv = DataValidation(type="list", formula1="=KodList", allow_blank=True, showErrorMessage=False)
js.add_data_validation(dv)
def cnt(rng, pats): return "+".join(f'COUNTIF({rng},"{p}")' for p in pats)
LEAVE = ["A/L*", "C/L*", "U/L*", "P/L*", "M/L*", "B/L*", "S/L*", "MC", "MC *", "H/L*"]
BLOCK = []   # (month, first staff row)
for m in range(12):
    T = brow(m); k = m + 1
    # title + dates
    put(js, f"A{T}", None, fl=FL(NAVY))
    put(js, f"B{T}", f'="{MONTHS[m]} "&Tahun', F(13, True, "FFFFFF"), FL(NAVY), LT)
    put(js, f"A{T+1}", "NO", F(8, True, "FFFFFF"), FL("44546A"), C)
    put(js, f"B{T+1}", f'="Hari bekerja: "&NETWORKDAYS(DATE(Tahun,{k},1),EOMONTH(DATE(Tahun,{k},1),0),Holidays)', F(8, False, "D9E1F2"), FL("44546A"), LT)
    js.row_dimensions[T].height = 24; js.row_dimensions[T + 1].height = 14
    for d in range(1, 32):
        c = L(DC0 + d - 1)
        put(js, f"{c}{T}", f"=IF({d}<=DAY(EOMONTH(DATE(Tahun,{k},1),0)),DATE(Tahun,{k},{d}),0)", F(11, True, "FFFFFF"), FL(NAVY), C, "d;;")
        put(js, f"{c}{T+1}", f'=IF({c}{T}=0,"",CHOOSE(WEEKDAY({c}{T}),"Ahd","Isn","Sel","Rab","Kha","Jum","Sab"))', F(8, False, "D9E1F2"), FL("44546A"), C)
    for key, lab in zip(["KERJA", "SITE", "OFIS", "CUTI"], ["Hari\nKerja", "Site +\nReport", "Office /\nTraining", "Cuti /\nMC"]):
        col = SUMC[key]
        put(js, f"{col}{T}", lab, F(8, True, "FFFFFF"), FL(NAVY), CW); put(js, f"{col}{T+1}", None, fl=FL("44546A"))
        js.merge_cells(f"{col}{T}:{col}{T+1}")
    R0 = T + 2; R1 = R0 + CAP - 1
    BLOCK.append((m, R0))
    for i in range(CAP):
        r = R0 + i; s = S0 + i
        put(js, f"A{r}", f"=TETAPAN!A{s}", F(9, False, MUTED), al=C, bd=BOX)
        put(js, f"B{r}", f'=IF(TETAPAN!B{s}="","",TETAPAN!B{s})', F(9, True), al=NAME_AL, bd=BOX)
        for c in range(DC0, DC1 + 1):
            cell = js.cell(r, c); cell.font = F(7); cell.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True); cell.border = BOX
        rng = f"{D0}{r}:{D1}{r}"
        K_, S_, O_, C_ = (SUMC[x] for x in ["KERJA", "SITE", "OFIS", "CUTI"])
        put(js, f"{O_}{r}", f"={cnt(rng, ['OFFICE*', 'WFH*', 'TRAINING*'])}", F(9), al=C, nf="0;-0;", bd=BOX)
        put(js, f"{C_}{r}", f"={cnt(rng, LEAVE)}+0.5*COUNTIF({rng},\"HALF*\")", F(9, False, "C00000"), al=C, nf="0.#;-0.#;", bd=BOX)
        put(js, f"{S_}{r}", f"=MAX(0,COUNTA({rng})-{O_}{r}-({cnt(rng, LEAVE + ['HALF*'])}))", F(9, True, "006100"), al=C, nf="0;-0;", bd=BOX)
        put(js, f"{K_}{r}", f"={S_}{r}+{O_}{r}", F(9, True), al=C, nf="0;-0;", bd=BOX)
    grid = f"{D0}{R0}:{D1}{R1}"; tl = f"{D0}{R0}"
    dv.add(grid)
    cf = js.conditional_formatting
    cf.add(grid, FormulaRule(formula=[f"{D0}${T}=0"], fill=FL("595959"), stopIfTrue=True))
    rules = [(["A/L", "HALF", "C/L", "U/L", "P/L", "M/L", "B/L", "S/L", "MC", "H/L"], "CUTI"), (["MOB", "DEMOB"], "MOB"),
             (["REPORT"], "REPORT"), (["OFFICE", "WFH"], "OFFICE"), (["TRAINING"], "TRAIN")]
    for pats, key in rules:
        cond = "OR(" + ",".join(f'LEFT({tl},{len(p)})="{p}"' for p in pats) + ")"
        cf.add(grid, FormulaRule(formula=[cond], fill=FL(COL[key][0]), font=Font(color=COL[key][1], bold=True), stopIfTrue=True))
    cf.add(grid, FormulaRule(formula=[f'{tl}<>""'], fill=FL(COL["JOB"][0]), font=Font(color=COL["JOB"][1], bold=True), stopIfTrue=True))
    cf.add(grid, FormulaRule(formula=[f"COUNTIF(Holidays,{D0}${T})>0"], fill=FL(COL["PH"][0])))
    cf.add(grid, FormulaRule(formula=[f"WEEKDAY({D0}${T},2)>5"], fill=FL(COL["WEEKEND"][0])))
    hdr = f"{D0}{T}:{D1}{T+1}"
    cf.add(hdr, FormulaRule(formula=[f"{D0}${T}=TODAY()"], fill=FL("FFC000"), font=Font(color="000000", bold=True)))
    cf.add(hdr, FormulaRule(formula=[f"COUNTIF(Holidays,{D0}${T})>0"], fill=FL("C00000")))
    cf.add(f"A{R0}:B{R1}", FormulaRule(formula=[f'ISNUMBER(SEARCH("RESIGN",$B{R0}))'], font=Font(color="FF0000")))
js.page_setup.orientation = "landscape"; js.page_setup.fitToWidth = 1; js.page_setup.fitToHeight = 0
js.sheet_properties.pageSetUpPr.fitToPage = True

# ================================================================== RINGKASAN
rk.sheet_view.showGridLines = False
rk.sheet_properties.tabColor = "548235"
rk.column_dimensions["A"].width = 5; rk.column_dimensions["B"].width = 38
for j in range(12): rk.column_dimensions[L(3 + j)].width = 7
for c, w in zip("OPQRS", [9, 2, 11, 12, 9]): rk.column_dimensions[c].width = w
put(rk, "A1", '="MANPOWER UTILISATION SUMMARY - "&Tahun', F(16, True, NAVY)); rk.row_dimensions[1].height = 26
put(rk, "A2", "Semua angka auto dari JADUAL. Bulan = hari kerja (site + report + office + training). Nama kuning = office staff.", F(9, False, MUTED, True))
heads = ["NO", "NAMA"] + SHORT + ["TOTAL", None, "SITE\nWORKDAY\n+ REPORT", "OFFICE /\nCOURSE /\nTRAINING", "CUTI /\nMC"]
for i, h in enumerate(heads):
    if h is None: continue
    c = L(i + 1)
    put(rk, f"{c}4", h, F(9, True, "FFFFFF"), FL(NAVY), CW)
    if 2 <= i < 14:
        rk[f"{c}4"].hyperlink = Hyperlink(ref=f"{c}4", location=f"'JADUAL 2027'!A{brow(i-2)}")
rk.row_dimensions[4].height = 42
put(rk, "B5", "Hari bekerja (Isnin-Jumaat tolak cuti umum)", F(8, False, MUTED, True), al=LT)
for j in range(12):
    put(rk, f"{L(3+j)}5", f"=NETWORKDAYS(DATE(Tahun,{j+1},1),EOMONTH(DATE(Tahun,{j+1},1),0),Holidays)", F(8, False, MUTED, True), al=C)
RR0 = 6
for i in range(CAP):
    r = RR0 + i; s = S0 + i
    put(rk, f"A{r}", f"=TETAPAN!A{s}", F(9, False, MUTED), al=C, bd=BOX)
    put(rk, f"B{r}", f'=IF(TETAPAN!B{s}="","",TETAPAN!B{s}&IF(TETAPAN!C{s}="HSE"," (HSE)",""))', F(9), al=NAME_AL, bd=BOX)
    for j in range(12):
        jr = BLOCK[j][1] + i
        put(rk, f"{L(3+j)}{r}", f"='JADUAL 2027'!{SUMC['KERJA']}{jr}", F(9), al=C, nf="0;-0;", bd=BOX)
    put(rk, f"O{r}", f"=SUM(C{r}:N{r})", F(10, True), al=C, nf="0;-0;", bd=BOX)
    for col, key in (("Q", "SITE"), ("R", "OFIS"), ("S", "CUTI")):
        f = "=" + "+".join(f"'JADUAL 2027'!{SUMC[key]}{BLOCK[j][1] + i}" for j in range(12))
        put(rk, f"{col}{r}", f, F(9, col == "Q", "C00000" if col == "S" else INK), al=C, nf="0.#;-0.#;" if col == "S" else "0;-0;", bd=BOX)
RT = RR0 + CAP
put(rk, f"B{RT}", "JUMLAH", F(10, True, "FFFFFF"), FL(NAVY), LT); put(rk, f"A{RT}", None, fl=FL(NAVY))
for c in [L(3 + j) for j in range(12)] + ["O", "Q", "R", "S"]:
    put(rk, f"{c}{RT}", f"=SUM({c}{RR0}:{c}{RT-1})", F(10, True, "FFFFFF"), FL(NAVY), C, "#,##0;-#,##0;-")
rk.freeze_panes = f"C{RR0}"
rk.conditional_formatting.add(f"B{RR0}:B{RT-1}", FormulaRule(formula=[f'TETAPAN!$D{S0}="OFFICE"'], fill=FL("FFFF00")))
rk.conditional_formatting.add(f"B{RR0}:B{RT-1}", FormulaRule(formula=[f'ISNUMBER(SEARCH("RESIGN",$B{RR0}))'], font=Font(color="FF0000")))
rk.conditional_formatting.add(f"C{RR0}:N{RT-1}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                               end_type="num", end_value=25, end_color="63BE7B"))

wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT)
