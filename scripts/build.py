import openpyxl, re, collections, datetime, json, sys, os
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import BarChart, Reference

SRC = "data/2026 - Manpower Tracking Original.xlsx"
OUT = sys.argv[1]
FIND = json.load(open(sys.argv[2])) if len(sys.argv) > 2 and os.path.exists(sys.argv[2]) else None

wb = openpyxl.load_workbook(SRC)
ft = wb["FULLTIMER"]; fr = wb["FREELANCE"]

# ---------- source structure ----------
OFFICE_ROWS = {5, 6, 7, 8, 9, 22}   # tagged OFFICE STAFF in the legacy utilisation sheet
FT_ROWS = [(r, "Office" if r in OFFICE_ROWS else "Field") for r in list(range(5, 16)) + list(range(20, 35))] + \
          [(r, "HSE") for r in (17, 18)] + [(r, "SMD") for r in list(range(38, 44)) + list(range(45, 56))]
FT_ROWS.sort()
FL_ROWS = [(r, "SMD" if r > 308 else "Field") for r in range(5, 346)
           if isinstance(fr.cell(r, 1).value, int) and fr.cell(r, 2).value]
MSTART = {c.value.month: c.column for c in ft[1] if isinstance(c.value, datetime.datetime)}
MSTART[1] = 3  # Jan header sits in col A but day 1 is col C
MNAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MDAYS = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
def col_date(c):
    for m in range(12, 0, -1):
        if c >= MSTART[m]:
            d = c - MSTART[m]
            return datetime.date(2026, m, 1) + datetime.timedelta(days=d) if d < MDAYS[m-1] else None

# public holidays from grey-filled columns
ph = []
for c in range(3, 366):
    n = sum(1 for r in range(20, 35) if ft.cell(r, c).fill.fill_type == "mediumGray")
    d = col_date(c)
    if n >= 8 and d: ph.append(d)

# job codes
RX = re.compile(r"AM-P-\d\d-\d{3}")
info = collections.defaultdict(lambda: {"txt": collections.Counter(), "dates": []})
for sh in (ft, fr):
    for row in sh.iter_rows(min_row=5, max_row=345, min_col=3, max_col=366):
        for c in row:
            if isinstance(c.value, str):
                ms = set(RX.findall(c.value))
                for m in ms:
                    info[m]["txt"][c.value.strip()] += 1
                    d = col_date(c.column)
                    if d: info[m]["dates"].append(d)
CODES = sorted(info)
BAD = re.compile(r"send|pick|collect|retrieve|return|mob|review", re.I)
def desc(code):
    cands = info[code]["txt"].most_common()
    good = [t for t, n in cands if not BAD.search(t)] or [t for t, n in cands]
    s = good[0].replace(code, "")
    s = re.sub(r"^[\s\-–()@]+|[\s\-–()@]+$", "", s)
    s = re.sub(r"\s+", " ", s)
    return s or "-"
NSPARE = 20
NCODE = len(CODES) + NSPARE

# ---------- styles ----------
AR = "Arial"
f_norm = Font(name=AR, size=10); f_b = Font(name=AR, size=10, bold=True)
f_h = Font(name=AR, size=10, bold=True, color="FFFFFF")
f_title = Font(name=AR, size=16, bold=True, color="1F3864")
f_sub = Font(name=AR, size=9, italic=True, color="595959")
f_in = Font(name=AR, size=10, color="0000FF", bold=True)
f_grey = Font(name=AR, size=8, color="808080")
fill_h = PatternFill("solid", fgColor="1F3864")
fill_in = PatternFill("solid", fgColor="FFF2CC")
fill_tot = PatternFill("solid", fgColor="D9E1F2")
fill_kpi = PatternFill("solid", fgColor="EAF1FB")
thin = Side(style="thin", color="BFBFBF"); bd = Border(left=thin, right=thin, top=thin, bottom=thin)
ctr = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=False)
wrap = Alignment(horizontal="left", vertical="top", wrap_text=True)

def put(ws, ref, v, font=f_norm, fill=None, al=None, nf=None, border=False):
    c = ws[ref]; c.value = v; c.font = font
    if fill: c.fill = fill
    if al: c.alignment = al
    if nf: c.number_format = nf
    if border: c.border = bd
    return c
def hdr(ws, row, c1, labels):
    for i, t in enumerate(labels):
        put(ws, f"{L(c1+i)}{row}", t, f_h, fill_h, ctr, border=True)
    ws.row_dimensions[row].height = 32
def widths(ws, d):
    for k, v in d.items(): ws.column_dimensions[k].width = v

# ---------- formula builders ----------
def rowrng(sheet, r, s, e): return f"INDEX({sheet}!${r}:${r},{s}):INDEX({sheet}!${r}:${r},{e})"
def blockrng(s, e): return f"INDEX(FULLTIMER!$A$5:$QQ$55,0,{s}):INDEX(FULLTIMER!$A$5:$QQ$55,0,{e})"
def F(rng):
    cnt = lambda p: f'COUNTIF({rng},"{p}")'
    d = {}
    d["job"] = cnt("*AM-P-*")
    d["mob"] = f'{cnt("MOB*")}+{cnt("DEMOB*")}'
    d["rep"] = cnt("REPORT*")
    d["off"] = f'{cnt("OFFICE*")}+{cnt("WFH*")}'
    d["al"] = f'({cnt("A/L*")}+0.5*{cnt("HALF A/L*")}+0.5*{cnt("HALF DAY A/L*")}-0.5*({cnt("A/L*AM*")}+{cnt("A/L*PM*")}))'
    d["sl"] = f'{cnt("S/L*")}+{cnt("H/L*")}+{cnt("MC*")}'
    d["ol"] = f'{cnt("U/L*")}+{cnt("B/L*")}+{cnt("C/L*")}+{cnt("P/L*")}'
    tok = "+".join(cnt(p) for p in ["A/L*", "HALF A/L*", "HALF DAY A/L*", "S/L*", "H/L*", "MC*", "U/L*", "B/L*", "C/L*", "P/L*"])
    d["oth"] = f'MAX(0,COUNTA({rng})-{cnt("*AM-P-*")}-{cnt("MOB*")}-{cnt("DEMOB*")}-{cnt("REPORT*")}-{cnt("OFFICE*")}-{cnt("WFH*")}-({tok}))'
    return d

# =====================================================================
# TETAPAN (settings)
# =====================================================================
st = wb.create_sheet("TETAPAN")
put(st, "A1", "TETAPAN", f_title)
put(st, "A2", "Sel kuning = boleh ubah. Semua sheet baru guna nilai di sini.", f_sub)
put(st, "A4", "Utilisation RENDAH (LOW) jika bawah", f_b); put(st, "B4", 0.5, f_in, fill_in, ctr, "0%", True)
put(st, "A5", "Utilisation TINGGI (OVER) jika atas", f_b); put(st, "B5", 1.0, f_in, fill_in, ctr, "0%", True)
put(st, "A7", "Cuti umum 2026 (isi tarikh)", f_b)
put(st, "A8", "Pra-isi dari warna kelabu (public holiday) dalam grid FULLTIMER. Tambah/buang ikut keperluan.", f_sub)
st["A8"].alignment = wrap
for i in range(30):
    c = st.cell(8 + i, 2); c.fill = fill_in; c.font = f_in; c.number_format = "dd-mmm-yyyy"; c.border = bd; c.alignment = ctr
    if i < len(ph): c.value = ph[i]
put(st, "D7", "Senarai bulan", f_b)
for i, m in enumerate(MNAMES): put(st, f"D{8+i}", m)
widths(st, {"A": 44, "B": 16, "C": 3, "D": 14})
st.row_dimensions[8].height = 38
wb.defined_names["Holidays"] = DefinedName("Holidays", attr_text="TETAPAN!$B$8:$B$37")
wb.defined_names["LowUtil"] = DefinedName("LowUtil", attr_text="TETAPAN!$B$4")
wb.defined_names["HighUtil"] = DefinedName("HighUtil", attr_text="TETAPAN!$B$5")

# =====================================================================
# UTIL MONTHLY
# =====================================================================
um = wb.create_sheet("UTIL MONTHLY")
put(um, "A1", "UTILISATION BULANAN - FULLTIMER 2026", f_title)
put(um, "A2", "Hari produktif = hari job (kod AM-P) + MOB/DEMOB + REPORT + OFFICE/WFH. Dikira terus dari grid FULLTIMER - auto update bila kau isi grid.", f_sub)
put(um, "D3", "Col mula", f_grey); put(um, "D4", "Col tamat", f_grey)
for k in range(1, 13):
    c = 4 + k
    put(um, f"{L(c)}3", f"=MATCH(DATE(2026,{k},1),FULLTIMER!$1:$1,0)"+("+2" if k==1 else ""), f_grey)
    put(um, f"{L(c)}4", f"={L(c)}3+DAY(EOMONTH(DATE(2026,{k},1),0))-1", f_grey)
hdr(um, 6, 1, ["#", "Nama", "Kumpulan", "Status"] + MNAMES + ["Jumlah hari produktif", "Jumlah cuti (A/L+S/L+lain)", "Hari job (setahun)", "Rank key"])
UM0 = 7
for i, (r, g) in enumerate(FT_ROWS):
    rr_ = UM0 + i
    put(um, f"A{rr_}", i + 1, border=True, al=ctr)
    put(um, f"B{rr_}", f"=TRIM(FULLTIMER!B{r})", border=True)
    put(um, f"C{rr_}", f"=DASHBOARD!C{11+i}", border=True, al=ctr)
    put(um, f"D{rr_}", f'=IF(ISNUMBER(SEARCH("RESIGNED",B{rr_})),"Resigned","Active")', border=True, al=ctr)
    for k in range(1, 13):
        c = L(4 + k)
        fm = F(rowrng("FULLTIMER", r, f"{c}$3", f"{c}$4"))
        put(um, f"{c}{rr_}", f"={fm['job']}+{fm['mob']}+{fm['rep']}+{fm['off']}", border=True, al=ctr, nf="0;-0;-")
    put(um, f"Q{rr_}", f"=SUM(E{rr_}:P{rr_})", f_b, border=True, al=ctr)
    fy = F(f"FULLTIMER!$C{r}:$NN{r}")
    put(um, f"R{rr_}", f"={fy['al']}+{fy['sl']}+{fy['ol']}", border=True, al=ctr, nf="0.0;-0.0;-")
    put(um, f"S{rr_}", f"={fy['job']}", border=True, al=ctr, nf="0;-0;-")
    put(um, f"T{rr_}", f"=S{rr_}+ROW()/1000000", f_grey)
UM1 = UM0 + len(FT_ROWS) - 1          # last person row
um.conditional_formatting.add(f"E{UM0}:P{UM1}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                           end_type="max", end_color="63BE7B"))
um.conditional_formatting.add(f"A{UM0}:D{UM1}", FormulaRule(formula=[f'$D{UM0}="Resigned"'], font=Font(name=AR, size=10, color="A6A6A6", italic=True)))
# summary block
S0 = UM1 + 2
labels = ["FULLTIMER - hari job (kod AM-P)", "FULLTIMER - staff ada hari produktif", "FREELANCE - hari job (kod AM-P)",
          "FREELANCE - orang dideploy", "JUMLAH hari job (FT + FL)", "FULLTIMER - hari cuti (A/L+S/L+lain)",
          "FULLTIMER - hari MOB/DEMOB + REPORT", "Hari bekerja bulan itu (Isn-Jum, tolak cuti umum)"]
SR = {n: S0 + i for i, n in enumerate(["ftjob", "ftdep", "fljob", "fldep", "tot", "ftleave", "ftother", "wd"])}
for i, t in enumerate(labels):
    put(um, f"B{S0+i}", t, f_b, fill_tot, border=True)
    for cc in "ACD": put(um, f"{cc}{S0+i}", None, fill=fill_tot, border=True)
um[f"A{S0-1}"].value = None
# need CALC sheet bounds
CALC_FIRST = 4
CALC_LAST = 4 + len(FT_ROWS) + len(FL_ROWS) - 1
MCOL0 = 3 + NCODE + 1                 # first month col in _CALC
for k in range(1, 13):
    c = L(4 + k); mc = L(MCOL0 + k - 1)
    blk = F(blockrng(f"{c}$3", f"{c}$4"))
    put(um, f"{c}{SR['ftjob']}", f"={blk['job']}", border=True, al=ctr, nf="#,##0")
    put(um, f"{c}{SR['ftdep']}", f'=COUNTIF({c}{UM0}:{c}{UM1},">0")', border=True, al=ctr)
    put(um, f"{c}{SR['fljob']}", f"=SUM('_CALC'!{mc}${CALC_FIRST}:{mc}${CALC_LAST})", border=True, al=ctr, nf="#,##0")
    put(um, f"{c}{SR['fldep']}", f"=COUNTIF('_CALC'!{mc}${CALC_FIRST}:{mc}${CALC_LAST},\">0\")", border=True, al=ctr)
    put(um, f"{c}{SR['tot']}", f"={c}{SR['ftjob']}+{c}{SR['fljob']}", f_b, border=True, al=ctr, nf="#,##0")
    put(um, f"{c}{SR['ftleave']}", f"={blk['al']}+{blk['sl']}+{blk['ol']}", border=True, al=ctr, nf="#,##0.0")
    put(um, f"{c}{SR['ftother']}", f"={blk['mob']}+{blk['rep']}", border=True, al=ctr, nf="#,##0")
    put(um, f"{c}{SR['wd']}", f"=NETWORKDAYS(DATE(2026,{k},1),EOMONTH(DATE(2026,{k},1),0),Holidays)", border=True, al=ctr)
for key in ("ftjob", "fljob", "tot", "ftleave", "ftother", "wd"):
    put(um, f"Q{SR[key]}", f"=SUM(E{SR[key]}:P{SR[key]})", f_b, border=True, al=ctr, nf="#,##0")
put(um, f"B{S0+9}", "Nota: hari job dikira ikut sel yang ada teks 'AM-P-'. Hari kerja hujung minggu pun dikira (kerja site tak kira hari).", f_sub)
widths(um, {"A": 5, "B": 38, "C": 11, "D": 10, "Q": 14, "R": 16, "S": 12, "T": 8})
for k in range(1, 13): um.column_dimensions[L(4 + k)].width = 7.5
um.freeze_panes = "E7"
um.column_dimensions["T"].hidden = True

# =====================================================================
# DASHBOARD
# =====================================================================
db = wb.create_sheet("DASHBOARD")
put(db, "A1", "DASHBOARD - MANPOWER UTILISATION 2026", f_title)
put(db, "A2", "Pilih bulan kat sel kuning. Semua angka auto kira dari grid FULLTIMER.", f_sub)
put(db, "B3", "Pilih bulan  >", f_b, al=Alignment(horizontal="right"))
put(db, "C3", "Nov", f_in, fill_in, ctr, border=True)
dv = DataValidation(type="list", formula1="=TETAPAN!$D$8:$D$19", allow_blank=False); db.add_data_validation(dv); dv.add("C3")
put(db, "E3", "Hari bekerja:", f_b, al=Alignment(horizontal="right"))
put(db, "F3", "=NETWORKDAYS(DATE(2026,$L$3,1),EOMONTH(DATE(2026,$L$3,1),0),Holidays)", f_b, al=ctr)
put(db, "L2", "Bulan #", f_grey); put(db, "M2", "Col mula", f_grey); put(db, "N2", "Col tamat", f_grey)
put(db, "L3", "=MATCH($C$3,TETAPAN!$D$8:$D$19,0)", f_grey)
put(db, "M3", "=MATCH(DATE(2026,$L$3,1),FULLTIMER!$1:$1,0)+IF($L$3=1,2,0)", f_grey)
put(db, "N3", "=M3+DAY(EOMONTH(DATE(2026,$L$3,1),0))-1", f_grey)
D0, D1 = 11, 11 + len(FT_ROWS) - 1
DT = D1 + 1
hdr(db, 10, 1, ["#", "Nama", "Kumpulan", "Status", "Hari job", "MOB / DEMOB", "Reporting", "Office / WFH", "Kerja lain / training",
                "A/L", "S/L", "Cuti lain", "Hari produktif", "Hari available", "Utilisation %", "Flag"])
for i, (r, g) in enumerate(FT_ROWS):
    x = D0 + i
    rg = rowrng("FULLTIMER", r, "$M$3", "$N$3"); fm = F(rg)
    put(db, f"A{x}", i + 1, border=True, al=ctr)
    put(db, f"B{x}", f"=TRIM(FULLTIMER!B{r})", border=True)
    put(db, f"C{x}", g, f_in, fill_in, ctr, border=True)
    put(db, f"D{x}", f'=IF(ISNUMBER(SEARCH("RESIGNED",B{x})),"Resigned","Active")', border=True, al=ctr)
    for cl, key, nf_ in (("E", "job", "0;-0;-"), ("F", "mob", "0;-0;-"), ("G", "rep", "0;-0;-"), ("H", "off", "0;-0;-"), ("I", "oth", "0;-0;-"),
                         ("J", "al", "0.0;-0.0;-"), ("K", "sl", "0;-0;-"), ("L", "ol", "0;-0;-")):
        put(db, f"{cl}{x}", f"={fm[key]}", border=True, al=ctr, nf=nf_)
    put(db, f"M{x}", f"=E{x}+F{x}+G{x}+H{x}", f_b, border=True, al=ctr, nf="0;-0;-")
    put(db, f"N{x}", f"=MAX(1,$F$3-J{x}-K{x}-L{x})", border=True, al=ctr, nf="0.0")
    put(db, f"O{x}", f"=M{x}/N{x}", f_b, border=True, al=ctr, nf="0%")
    put(db, f"P{x}", f'=IF(OR(D{x}="Resigned",C{x}="Office",C{x}="HSE"),"-",IF(O{x}>HighUtil,"OVER",IF(O{x}<LowUtil,"LOW","OK")))', f_b, border=True, al=ctr)
put(db, f"B{DT}", "JUMLAH", f_b, fill_tot, border=True)
for cc in "ACD": put(db, f"{cc}{DT}", None, fill=fill_tot, border=True)
for cc in "EFGHIJKLMN":
    put(db, f"{cc}{DT}", f"=SUM({cc}{D0}:{cc}{D1})", f_b, fill_tot, ctr, "#,##0.0" if cc in "JN" else "#,##0", True)
put(db, f"O{DT}", f'=SUMIFS(M{D0}:M{D1},D{D0}:D{D1},"Active")/SUMIFS(N{D0}:N{D1},D{D0}:D{D1},"Active")', f_b, fill_tot, ctr, "0%", True)
put(db, f"P{DT}", None, fill=fill_tot, border=True)
dvg = DataValidation(type="list", formula1='"Field,Office,HSE,SMD"', allow_blank=False); db.add_data_validation(dvg); dvg.add(f"C{D0}:C{D1}")
put(db, f"B{DT+2}", "Kumpulan (kuning) boleh tukar: Field / Office / HSE / SMD. Office & HSE tak kena flag OVER/LOW. Pra-tag Office ikut tanda 'OFFICE STAFF' dalam sheet utilisation asal.", f_sub)
put(db, f"B{DT+1}", "Utilisation % = hari produktif / (hari bekerja - cuti). Lebih 100% = ada kerja hujung minggu/cuti umum. Resigned tak masuk purata.", f_sub)
# KPIs
kp = [("B", "B", "Staff active", f'=COUNTIF(D{D0}:D{D1},"Active")', "0"),
      ("E", "F", "Hari produktif (semua)", f"=M{DT}", "#,##0"),
      ("G", "H", "Purata utilisation", f"=O{DT}", "0%"),
      ("I", "J", "Hari cuti (semua)", f"=J{DT}+K{DT}+L{DT}", "#,##0.0"),
      ("K", "L", "Staff idle (0 hari produktif)", f'=COUNTIFS(D{D0}:D{D1},"Active",M{D0}:M{D1},0)', "0"),
      ("M", "P", "Staff OVER / LOW", f'=COUNTIF(P{D0}:P{D1},"OVER")&" / "&COUNTIF(P{D0}:P{D1},"LOW")', "@")]
for a, b, lab, fm, nf in kp:
    for r_, v, fnt, h in ((5, lab, Font(name=AR, size=9, bold=True, color="595959"), None), (6, fm, Font(name=AR, size=18, bold=True, color="1F3864"), None)):
        if a != b: db.merge_cells(f"{a}{r_}:{b}{r_}")
        put(db, f"{a}{r_}", v, fnt, fill_kpi, ctr, nf if r_ == 6 else None)
        for cc in range(openpyxl.utils.column_index_from_string(a), openpyxl.utils.column_index_from_string(b) + 1):
            db.cell(r_, cc).fill = fill_kpi
db.row_dimensions[6].height = 30
rngO = f"P{D0}:P{D1}"
db.conditional_formatting.add(rngO, CellIsRule(operator="equal", formula=['"OVER"'], fill=PatternFill("solid", bgColor="F8CBAD", fgColor="F8CBAD")))
db.conditional_formatting.add(rngO, CellIsRule(operator="equal", formula=['"LOW"'], fill=PatternFill("solid", bgColor="FFE699", fgColor="FFE699")))
db.conditional_formatting.add(rngO, CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", bgColor="C6E0B4", fgColor="C6E0B4")))
db.conditional_formatting.add(f"O{D0}:O{D1}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1.2, color="5B9BD5"))
db.conditional_formatting.add(f"A{D0}:D{D1}", FormulaRule(formula=[f'$D{D0}="Resigned"'], font=Font(name=AR, size=10, color="A6A6A6", italic=True)))
widths(db, {"A": 5, "B": 36, "C": 11, "D": 10, "E": 9, "F": 10, "G": 10, "H": 14, "I": 8, "J": 8, "K": 9, "L": 9, "M": 11, "N": 11, "O": 12, "P": 9})
db.freeze_panes = "C11"

# =====================================================================
# AVAILABILITY
# =====================================================================
av = wb.create_sheet("AVAILABILITY")
put(av, "A1", "AVAILABILITY CHECKER - SIAPA FREE?", f_title)
put(av, "A2", "Tukar tarikh kat sel kuning (2026 sahaja). Guna filter kat header untuk tapis AVAILABLE.", f_sub)
put(av, "B3", "Tarikh  >", f_b, al=Alignment(horizontal="right"))
put(av, "C3", "=TODAY()", f_in, fill_in, ctr, "dd-mmm-yyyy (ddd)", True)
dv2 = DataValidation(type="date", operator="between", formula1="DATE(2026,1,1)", formula2="DATE(2026,12,31)", showErrorMessage=True,
                     errorTitle="Tarikh", error="Masukkan tarikh dalam tahun 2026.")
av.add_data_validation(dv2); dv2.add("C3")
put(av, "E3", "Col grid", f_grey)
put(av, "F3", "=IFERROR(MATCH(DATE(YEAR($C$3),MONTH($C$3),1),FULLTIMER!$1:$1,0)+IF(MONTH($C$3)=1,2,0)+DAY($C$3)-1,0)", f_grey)
A0 = 9; ALL = [("FULLTIMER", "Fulltimer", r, g) for r, g in FT_ROWS] + [("FREELANCE", "Freelance", r, g) for r, g in FL_ROWS]
A1_ = A0 + len(ALL) - 1
cats = [("AVAILABLE", "C6E0B4"), ("ON JOB", "9DC3E6"), ("ON LEAVE", "FFE699"), ("OTHER", "D9D9D9"), ("WEEKEND", "EDEDED"), ("PUBLIC HOLIDAY", "F4B084")]
for i, (cname, colr) in enumerate(cats):
    cc = L(2 + i)
    put(av, f"{cc}5", cname, Font(name=AR, size=9, bold=True), PatternFill("solid", fgColor=colr), ctr, border=True)
    put(av, f"{cc}6", f'=COUNTIF($F${A0}:$F${A1_},{cc}5)', Font(name=AR, size=14, bold=True), None, ctr, "0", True)
put(av, "H5", "Fulltimer AVAILABLE", Font(name=AR, size=9, bold=True), fill_kpi, ctr, border=True)
put(av, "H6", f'=COUNTIFS($C${A0}:$C${A1_},"Fulltimer",$F${A0}:$F${A1_},"AVAILABLE")', Font(name=AR, size=14, bold=True), None, ctr, "0", True)
hdr(av, 8, 1, ["#", "Nama", "Jenis", "Kumpulan", "Entry dalam grid hari tu", "Status"])
for i, (sh, typ, r, g) in enumerate(ALL):
    x = A0 + i
    put(av, f"A{x}", i + 1, border=True, al=ctr)
    put(av, f"B{x}", f"=TRIM({sh}!B{r})", border=True)
    put(av, f"C{x}", typ, border=True, al=ctr)
    put(av, f"D{x}", (f"=DASHBOARD!C{11+i}" if typ == "Fulltimer" else g), border=True, al=ctr)
    put(av, f"E{x}", f'=IF($F$3=0,"",INDEX({sh}!${r}:${r},$F$3)&"")', border=True)
    st_f = (f'=IF($F$3=0,"Tarikh luar 2026",IF(ISNUMBER(SEARCH("RESIGNED",B{x})),"RESIGNED",'
            f'IF(E{x}="",IF(COUNTIF(Holidays,$C$3)>0,"PUBLIC HOLIDAY",IF(WEEKDAY($C$3,2)>5,"WEEKEND","AVAILABLE")),'
            f'IF(OR(LEFT(E{x},3)="A/L",LEFT(E{x},3)="S/L",LEFT(E{x},3)="U/L",LEFT(E{x},3)="B/L",LEFT(E{x},3)="C/L",LEFT(E{x},3)="H/L",LEFT(E{x},3)="P/L",LEFT(E{x},2)="MC",LEFT(E{x},8)="HALF A/L"),"ON LEAVE",'
            f'IF(OR(ISNUMBER(SEARCH("AM-P-",E{x})),LEFT(E{x},3)="MOB",LEFT(E{x},5)="DEMOB",LEFT(E{x},6)="REPORT"),"ON JOB","OTHER")))))')
    put(av, f"F{x}", st_f, f_b, border=True, al=ctr)
for cname, colr in cats:
    av.conditional_formatting.add(f"F{A0}:F{A1_}", CellIsRule(operator="equal", formula=[f'"{cname}"'], fill=PatternFill("solid", bgColor=colr, fgColor=colr)))
av.auto_filter.ref = f"A8:F{A1_}"
widths(av, {"A": 5, "B": 40, "C": 14, "D": 13, "E": 52, "F": 17, "G": 14, "H": 20})
av.freeze_panes = "A9"

# =====================================================================
# JOB SUMMARY
# =====================================================================
js = wb.create_sheet("JOB SUMMARY")
put(js, "A1", "RINGKASAN JOB / PROJECT 2026", f_title)
put(js, "A2", "Man-days = bilangan sel dalam grid (FULLTIMER + FREELANCE) yang mengandungi kod job. Kod baru: taip kat baris kosong bawah sekali (kolum B). Mula/Tamat = snapshot 7-Dec-2026.", f_sub)
J0 = 6; J1 = J0 + NCODE - 1
hdr(js, 5, 1, ["#", "Kod job", "Deskripsi", "Man-days FT", "Man-days FL", "Jumlah man-days", "Pax FT", "Pax FL", "Jumlah pax",
               "Purata hari / pax", "Mula (snapshot)", "Tamat (snapshot)", "Tempoh (hari)", "Rank key"])
C1 = 3; CN = 3 + NCODE - 1
hdr_rng = f"'_CALC'!${L(C1)}$3:${L(CN)}$3"
body = f"'_CALC'!${L(C1)}${CALC_FIRST}:${L(CN)}${CALC_LAST}"
typ_r = f"'_CALC'!$A${CALC_FIRST}:$A${CALC_LAST}"
for i in range(NCODE):
    x = J0 + i
    code = CODES[i] if i < len(CODES) else None
    put(js, f"A{x}", i + 1, border=True, al=ctr)
    put(js, f"B{x}", code, f_b if code else f_in, None if code else fill_in, border=True)
    put(js, f"C{x}", desc(code) if code else None, border=True, fill=None if code else fill_in)
    col = f"INDEX({body},0,MATCH($B{x},{hdr_rng},0))"
    put(js, f"D{x}", f'=IF($B{x}="","",IFERROR(SUMIF({typ_r},"FT",{col}),0))', border=True, al=ctr, nf="#,##0")
    put(js, f"E{x}", f'=IF($B{x}="","",IFERROR(SUMIF({typ_r},"FL",{col}),0))', border=True, al=ctr, nf="#,##0")
    put(js, f"F{x}", f'=IF($B{x}="","",D{x}+E{x})', f_b, border=True, al=ctr, nf="#,##0")
    put(js, f"G{x}", f'=IF($B{x}="","",IFERROR(COUNTIFS({typ_r},"FT",{col},">0"),0))', border=True, al=ctr)
    put(js, f"H{x}", f'=IF($B{x}="","",IFERROR(COUNTIFS({typ_r},"FL",{col},">0"),0))', border=True, al=ctr)
    put(js, f"I{x}", f'=IF($B{x}="","",G{x}+H{x})', f_b, border=True, al=ctr)
    put(js, f"J{x}", f'=IF($B{x}="","",IF(I{x}=0,0,F{x}/I{x}))', border=True, al=ctr, nf="0.0")
    if code and info[code]["dates"]:
        ds = info[code]["dates"]; a, b = min(ds), max(ds)
        put(js, f"K{x}", a, border=True, al=ctr, nf="dd-mmm-yy"); put(js, f"L{x}", b, border=True, al=ctr, nf="dd-mmm-yy")
        put(js, f"M{x}", f"=L{x}-K{x}+1", border=True, al=ctr)
    else:
        for cc in "KLM": put(js, f"{cc}{x}", None, border=True, fill=None if code else fill_in)
    put(js, f"N{x}", f'=IF($B{x}="","",F{x}+ROW()/1000000)', f_grey)
put(js, "B3", "JUMLAH", f_b, fill_tot, border=True)
for cc in "ACEFGHIJKLM": put(js, f"{cc}3", None, fill=fill_tot, border=True)
put(js, "C3", f'=COUNTIF(F{J0}:F{J1},">0")&" job ada man-days"', f_b, fill_tot, border=True)
put(js, "D3", f"=SUM(D{J0}:D{J1})", f_b, fill_tot, ctr, "#,##0", True)
put(js, "E3", f"=SUM(E{J0}:E{J1})", f_b, fill_tot, ctr, "#,##0", True)
put(js, "F3", f"=SUM(F{J0}:F{J1})", f_b, fill_tot, ctr, "#,##0", True)
js.auto_filter.ref = f"A5:M{J1}"
js.conditional_formatting.add(f"F{J0}:F{J1}", DataBarRule(start_type="num", start_value=0, end_type="max", color="63BE7B"))
widths(js, {"A": 5, "B": 14, "C": 50, "D": 11, "E": 11, "F": 12, "G": 8, "H": 8, "I": 10, "J": 11, "K": 13, "L": 13, "M": 11, "N": 9})
js.column_dimensions["N"].hidden = True
js.freeze_panes = "D6"

# =====================================================================
# _CALC
# =====================================================================
cc_ = wb.create_sheet("_CALC")
put(cc_, "A1", "SHEET PENGIRAAN - JANGAN EDIT. (Matriks orang x kod job, dan hari job freelance setiap bulan.)", f_b)
put(cc_, "A3", "Jenis", f_b); put(cc_, "B3", "Nama", f_b)
for i in range(NCODE):
    c = L(3 + i)
    if i < len(CODES): cc_[f"{c}3"].value = CODES[i]
    else: cc_[f"{c}3"].value = f"=IF('JOB SUMMARY'!B{J0+i}=\"\",\"\",'JOB SUMMARY'!B{J0+i})"
    cc_[f"{c}3"].font = f_b
for k in range(1, 13):
    cc_[f"{L(MCOL0+k-1)}3"].value = MNAMES[k-1]; cc_[f"{L(MCOL0+k-1)}3"].font = f_b
allrows = [("FT", "FULLTIMER", r) for r, g in FT_ROWS] + [("FL", "FREELANCE", r) for r, g in FL_ROWS]
for j, (t, sh, r) in enumerate(allrows):
    x = CALC_FIRST + j
    cc_[f"A{x}"].value = t
    cc_[f"B{x}"].value = f"=TRIM({sh}!B{r})"
    for i in range(NCODE):
        c = L(3 + i)
        cc_[f"{c}{x}"].value = f'=IF({c}$3="",0,COUNTIF({sh}!$C{r}:$NN{r},"*"&{c}$3&"*"))'
    if t == "FL":
        for k in range(1, 13):
            mc = L(4 + k)
            cc_[f"{L(MCOL0+k-1)}{x}"].value = f"=COUNTIF({rowrng(sh, r, chr(39)+'UTIL MONTHLY'+chr(39)+'!'+mc+'$3', chr(39)+'UTIL MONTHLY'+chr(39)+'!'+mc+'$4')},\"*AM-P-*\")"
cc_.sheet_properties.tabColor = "808080"; cc_.freeze_panes = "C4"

# =====================================================================
# REPORT
# =====================================================================
rp = wb.create_sheet("REPORT")
put(rp, "A1", "MANPOWER UTILISATION REPORT 2026", f_title)
put(rp, "A2", '="Sumber: tracker FULLTIMER + FREELANCE  |  Dikemaskini: "&TEXT(TODAY(),"dd mmm yyyy")&"  |  Semua jadual & graf auto update"', f_sub)
UMq = "'UTIL MONTHLY'!"
kp = [("A", "B", "Job dengan man-days", f"=COUNTIF('JOB SUMMARY'!F{J0}:F{J1},\">0\")", "0"),
      ("C", "D", "Total man-days (job)", f"={UMq}Q{SR['tot']}", "#,##0"),
      ("E", "F", "Fulltimer man-days", f"={UMq}Q{SR['ftjob']}", "#,##0"),
      ("G", "H", "Freelance man-days", f"={UMq}Q{SR['fljob']}", "#,##0"),
      ("I", "J", "Bulan paling sibuk", f"=INDEX(TETAPAN!$D$8:$D$19,MATCH(MAX({UMq}E{SR['tot']}:P{SR['tot']}),{UMq}E{SR['tot']}:P{SR['tot']},0))", "@"),
      ("K", "L", "Hari cuti FT (setahun)", f"={UMq}Q{SR['ftleave']}", "#,##0")]
for a, b, lab, fm, nf in kp:
    for r_, v, fnt in ((4, lab, Font(name=AR, size=9, bold=True, color="595959")), (5, fm, Font(name=AR, size=18, bold=True, color="1F3864"))):
        rp.merge_cells(f"{a}{r_}:{b}{r_}")
        put(rp, f"{a}{r_}", v, fnt, fill_kpi, ctr, nf if r_ == 5 else None)
        rp[f"{b}{r_}"].fill = fill_kpi
rp.row_dimensions[5].height = 30
# monthly
put(rp, "A7", "1. Trend bulanan", Font(name=AR, size=12, bold=True, color="1F3864"))
hdr(rp, 8, 1, ["Bulan", "FT man-days", "FL man-days", "Jumlah", "FT staff deployed", "FL orang deployed", "FT hari cuti"])
for k in range(1, 13):
    x = 8 + k; c = L(4 + k)
    put(rp, f"A{x}", MNAMES[k-1], f_b, border=True, al=ctr)
    put(rp, f"B{x}", f"={UMq}{c}{SR['ftjob']}", border=True, al=ctr, nf="#,##0")
    put(rp, f"C{x}", f"={UMq}{c}{SR['fljob']}", border=True, al=ctr, nf="#,##0")
    put(rp, f"D{x}", f"=B{x}+C{x}", f_b, border=True, al=ctr, nf="#,##0")
    put(rp, f"E{x}", f"={UMq}{c}{SR['ftdep']}", border=True, al=ctr)
    put(rp, f"F{x}", f"={UMq}{c}{SR['fldep']}", border=True, al=ctr)
    put(rp, f"G{x}", f"={UMq}{c}{SR['ftleave']}", border=True, al=ctr, nf="#,##0.0")
put(rp, "A21", "Jumlah", f_b, fill_tot, ctr, border=True)
for cc in "BCDG": put(rp, f"{cc}21", f"=SUM({cc}9:{cc}20)", f_b, fill_tot, ctr, "#,##0", True)
for cc in "EF": put(rp, f"{cc}21", None, fill=fill_tot, border=True)
put(rp, "A22", f'="Semak: jumlah man-days ikut job = "&TEXT(\'JOB SUMMARY\'!F3,"#,##0")&" vs trend bulanan = "&TEXT(D21,"#,##0")&IF(ABS(\'JOB SUMMARY\'!F3-D21)<=5,"  (OK)","  (BEZA - semak kod job tak lengkap / satu sel ada 2 kod)")', f_sub)
ch = BarChart(); ch.type = "col"; ch.grouping = "stacked"; ch.overlap = 100
ch.title = "Man-days bulanan (Fulltimer vs Freelance)"; ch.roundedCorners = False
ch.add_data(Reference(rp, min_col=2, max_col=3, min_row=8, max_row=20), titles_from_data=True)
ch.set_categories(Reference(rp, min_col=1, min_row=9, max_row=20))
ch.legend.position = "b"; ch.legend.overlay = False; ch.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False; ch.height = 7.5; ch.width = 17
ch.y_axis.title = "Man-days"; ch.y_axis.title.overlay = False
rp.add_chart(ch, "I7")
# top jobs
put(rp, "A25", "2. Top 10 job (ikut man-days)", Font(name=AR, size=12, bold=True, color="1F3864"))
hdr(rp, 26, 1, ["#", "Kod job", "Deskripsi", "", "Man-days", "Pax", "Purata hari/pax"])
rp.merge_cells("C26:D26")
JK = f"'JOB SUMMARY'!$N${J0}:$N${J1}"
for n in range(1, 11):
    x = 26 + n
    m = f"MATCH(LARGE({JK},{n}),{JK},0)"
    put(rp, f"A{x}", n, border=True, al=ctr)
    put(rp, f"B{x}", f"=INDEX('JOB SUMMARY'!$B${J0}:$B${J1},{m})", f_b, border=True, al=ctr)
    rp.merge_cells(f"C{x}:D{x}")
    put(rp, f"C{x}", f"=INDEX('JOB SUMMARY'!$C${J0}:$C${J1},{m})", border=True)
    rp[f"D{x}"].border = bd
    put(rp, f"E{x}", f"=INDEX('JOB SUMMARY'!$F${J0}:$F${J1},{m})", f_b, border=True, al=ctr, nf="#,##0")
    put(rp, f"F{x}", f"=INDEX('JOB SUMMARY'!$I${J0}:$I${J1},{m})", border=True, al=ctr)
    put(rp, f"G{x}", f"=INDEX('JOB SUMMARY'!$J${J0}:$J${J1},{m})", border=True, al=ctr, nf="0.0")
ch2 = BarChart(); ch2.type = "bar"; ch2.title = "Top 10 job - man-days"; ch2.roundedCorners = False
ch2.add_data(Reference(rp, min_col=5, min_row=26, max_row=36), titles_from_data=True)
ch2.set_categories(Reference(rp, min_col=2, min_row=27, max_row=36))
ch2.legend = None; ch2.title.overlay = False
ch2.x_axis.delete = False; ch2.y_axis.delete = False; ch2.x_axis.scaling.orientation = "maxMin"
ch2.height = 8; ch2.width = 17
rp.add_chart(ch2, "I24")
# top people
put(rp, "A39", "3. Top 10 fulltimer (hari job setahun)", Font(name=AR, size=12, bold=True, color="1F3864"))
hdr(rp, 40, 1, ["#", "Nama", "", "Kumpulan", "Hari job", "Hari cuti", "Status"])
rp.merge_cells("B40:C40")
PK = f"{UMq}$T${UM0}:$T${UM1}"
for n in range(1, 11):
    x = 40 + n
    m = f"MATCH(LARGE({PK},{n}),{PK},0)"
    put(rp, f"A{x}", n, border=True, al=ctr)
    rp.merge_cells(f"B{x}:C{x}")
    put(rp, f"B{x}", f"=INDEX({UMq}$B${UM0}:$B${UM1},{m})", f_b, border=True)
    rp[f"C{x}"].border = bd
    put(rp, f"D{x}", f"=INDEX({UMq}$C${UM0}:$C${UM1},{m})", border=True, al=ctr)
    put(rp, f"E{x}", f"=INDEX({UMq}$S${UM0}:$S${UM1},{m})", f_b, border=True, al=ctr, nf="#,##0")
    put(rp, f"F{x}", f"=INDEX({UMq}$R${UM0}:$R${UM1},{m})", border=True, al=ctr, nf="0.0")
    put(rp, f"G{x}", f"=INDEX({UMq}$D${UM0}:$D${UM1},{m})", border=True, al=ctr)
# findings
put(rp, "A53", "4. Penemuan utama (snapshot 7 Dec 2026)", Font(name=AR, size=12, bold=True, color="1F3864"))
put(rp, "A54", "Bahagian ini teks tetap (bukan formula) - tulis berdasarkan angka sheet pada tarikh snapshot.", f_sub)
r0 = 55
if FIND:
    for i, t in enumerate(FIND["findings"]):
        rp.merge_cells(f"A{r0+i}:L{r0+i}")
        put(rp, f"A{r0+i}", f"{i+1}. {t}", f_norm, None, wrap)
        rp.row_dimensions[r0 + i].height = 15 * max(1, -(-len(t) // 125))
    r0 += len(FIND["findings"]) + 1
    put(rp, f"A{r0}", "5. Nota kualiti data (perlu semak)", Font(name=AR, size=12, bold=True, color="1F3864"))
    for i, t in enumerate(FIND["quality"]):
        rp.merge_cells(f"A{r0+1+i}:L{r0+1+i}")
        put(rp, f"A{r0+1+i}", f"- {t}", f_norm, None, wrap)
        rp.row_dimensions[r0 + 1 + i].height = 15 * max(1, -(-len(t) // 125))
widths(rp, {"A": 9, "B": 16, "C": 14, "D": 22, "E": 13, "F": 13, "G": 13, "H": 3, "I": 10, "J": 10, "K": 10, "L": 10})
rp.page_setup.orientation = "landscape"; rp.page_setup.fitToWidth = 1; rp.page_setup.fitToHeight = 0
rp.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
db.page_setup.orientation = "landscape"; db.page_setup.fitToWidth = 1; db.page_setup.fitToHeight = 0
db.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)

# =====================================================================
# PANDUAN
# =====================================================================
pg = wb.create_sheet("PANDUAN")
put(pg, "A1", "MANPOWER TRACKING 2026 - PANDUAN RINGKAS", f_title)
lines = [
    ("H", "Peta sheet"),
    ("T", "REPORT  -  report siap: KPI, trend bulanan, top job, top staff, penemuan utama."),
    ("T", "DASHBOARD  -  pilih bulan, nampak utilisation setiap staff (flag OVER / LOW / OK; staff Office & HSE tak kena flag)."),
    ("T", "UTIL MONTHLY  -  heatmap hari produktif setiap staff, Jan-Dec."),
    ("T", "AVAILABILITY  -  pilih tarikh, nampak siapa AVAILABLE / ON JOB / ON LEAVE (fulltimer + freelance)."),
    ("T", "JOB SUMMARY  -  man-days, pax dan tempoh setiap kod job AM-P."),
    ("T", "TETAPAN  -  threshold utilisation + senarai cuti umum (sel kuning)."),
    ("T", "FULLTIMER / FULLTIMER UTILISATION / FREELANCE  -  sheet asal, tak diubah. Grid ni la sumber data."),
    ("T", "_CALC  -  sheet pengiraan, jangan edit."),
    ("H", "Cara isi grid (penting supaya formula betul)"),
    ("T", "Hari job: taip kod job di awal teks, contoh  'AM-P-26-062 - MLNG MOD 6 TA'.  Sel yang ada 'AM-P-' dikira hari job."),
    ("T", "Travel: taip  MOB  atau  DEMOB.   Report: taip  REPORT  atau  REPORTING.   Staff office: taip  OFFICE  atau  WFH."),
    ("T", "Cuti: A/L, S/L, U/L, B/L, C/L, H/L, P/L, MC.  Separuh hari: 'A/L - AM', 'A/L - PM' atau 'HALF A/L' (kira 0.5)."),
    ("T", "Training / meeting / office: taip bebas (dikira 'kerja lain'). Jangan letak kod AM-P kalau bukan job."),
    ("T", "Warna sel dalam grid tak dibaca formula - teks yang penting."),
    ("H", "Bila ada job baru"),
    ("T", "Taip kod dalam grid macam biasa. Kemudian tambah kod tu di JOB SUMMARY (baris kuning kosong bawah sekali, kolum B). Sheet lain terus update."),
    ("H", "Had / perhatian"),
    ("T", "Pengiraan utilisation guna hari bekerja Isnin-Jumaat tolak cuti umum (TETAPAN). Kerja hujung minggu boleh buat % lebih 100%."),
    ("T", "Angka di sheet baru dikira dari teks grid, jadi mungkin beza sikit dengan 'FULLTIMER UTILISATION' (sheet tu angka ditaip manual)."),
    ("T", "Mula/Tamat di JOB SUMMARY ialah snapshot 7-Dec-2026 (tak auto update)."),
    ("T", "Sheet baru fokus tahun 2026."),
]
x = 3
for k, t in lines:
    if k == "H":
        x += 1
        put(pg, f"A{x}", t, Font(name=AR, size=12, bold=True, color="1F3864"))
    else:
        put(pg, f"A{x}", t, f_norm, None, wrap)
        pg.row_dimensions[x].height = 15 * max(1, -(-len(t) // 115))
    x += 1
widths(pg, {"A": 130})

# ---------- order, tabs ----------
order = ["PANDUAN", "REPORT", "DASHBOARD", "UTIL MONTHLY", "AVAILABILITY", "JOB SUMMARY", "TETAPAN",
         "FULLTIMER", "FULLTIMER UTILISATION", "FREELANCE", "_CALC"]
wb._sheets = [wb[n] for n in order]
for n, c in {"PANDUAN": "1F3864", "REPORT": "C00000", "DASHBOARD": "2E75B6", "UTIL MONTHLY": "2E75B6", "AVAILABILITY": "2E75B6",
             "JOB SUMMARY": "2E75B6", "TETAPAN": "BF9000"}.items():
    wb[n].sheet_properties.tabColor = c
for ws in wb: ws.sheet_view.tabSelected = False
wb.active = 0; wb["PANDUAN"].sheet_view.tabSelected = True
for n in ("PANDUAN", "REPORT", "DASHBOARD", "UTIL MONTHLY", "AVAILABILITY", "JOB SUMMARY", "TETAPAN"):
    wb[n].sheet_view.showGridLines = False
wb.save(OUT)
print("saved", OUT, "FT", len(FT_ROWS), "FL", len(FL_ROWS), "codes", len(CODES), "PH", [d.isoformat() for d in ph])
