# Manpower Tracking 2026

Smart version of the 2026 manpower tracker (FULLTIMER + FREELANCE calendar grids).

## Files
- `2026 - Manpower Tracking Smart.xlsx` - final workbook (REPORT, DASHBOARD, UTIL MONTHLY, AVAILABILITY, JOB SUMMARY, TETAPAN + original sheets)
- `data/2026 - Manpower Tracking Original.xlsx` - original upload, untouched
- `scripts/build.py` - rebuilds the new sheets from the original (openpyxl)
- `scripts/findings.json` - snapshot text for REPORT sections 4 and 5

## Rebuild
```
python3 scripts/build.py "out.xlsx" scripts/findings.json
```
Edit `SRC` at the top of `build.py` to point at the original file, then recalculate in Excel/LibreOffice.

## Grid conventions (formulas read text, not colour)
Job: start the cell with `AM-P-26-xxx`. Travel: `MOB` / `DEMOB`. Report: `REPORT`. Office: `OFFICE` / `WFH`. Leave: `A/L`, `S/L`, `U/L`, `B/L`, `C/L`, `H/L`, `P/L`, `MC` (half day: `A/L - AM`, `A/L - PM`, `HALF A/L`).

## Known issue
`FREELANCE!BE10` has a circular formula (`=EC8=DL6+BE10`) inherited from the original file.

Contains staff names - keep the repository private.

---

# Manpower Tracking 2027 (versi ringkas)

- `2027 - Manpower Tracking.xlsx` - 3 tab sahaja:
  - **JADUAL 2027** - 12 bulan disusun atas-bawah (satu blok sebulan), butang JAN..DIS di atas untuk lompat. Dropdown kod, warna auto, hujung minggu / cuti umum berlorek.
  - **RINGKASAN** - macam "Manpower Utilisation Summary": hari kerja sebulan, total, site workday + report, office/training, cuti.
  - **TETAPAN** - nama staff (Inspection + HSE, tiada SMD), cuti umum 2027, senarai kod.
- `scripts/build_2027.py` - bina semula: `python3 scripts/build_2027.py "2027 - Manpower Tracking.xlsx"`
