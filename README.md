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

# Manpower Tracking 2027

- `2027 - Manpower Tracking.xlsx` - 6 tabs, English:
  - **DASHBOARD** (first tab, full-timers, whole year - no month picker) - KPI cards (year utilization, best month, man-days, office + training, A/L + MC, headcount); where everyone is today (1 Jan before 2027); top 5 utilization; monthly charts; BY PERSONNEL table with each full-timer's yearly utilization.
  - **SCHEDULE 2027** - Jan..Dec side by side (one row per staff, like 2026), JAN..DEC jump buttons, year totals at the end. Drop-down: MOB / DEMOB / A/L / MC; project no. typed in (wide day columns).
  - **UTILIZATION** - overall utilization of all staff (site + office): YTD KPI cards, monthly table vs target, combo chart, utilization per staff. Utilization = (project + MOB/DEMOB) / (days in month - A/L - MC); month picked from a drop-down.
  - **SUMMARY** - work days per staff per month + project days, MOB/DEMOB, A/L, MC totals.
  - **SETTINGS** - staff names (Inspection + HSE, no SMD), public holidays 2027 (national + Selangor), utilization target (SETTINGS!C5), codes. Dark separator rows cannot be typed in.
  - **FREELANCE 2027** - same layout as the schedule for freelancers (Inspection list from the 2026 file, no SMD); names in `scripts/freelance_2027.txt`. Not counted in utilization.
- `scripts/build_2027.py` - rebuild: `python3 scripts/build_2027.py "2027 - Manpower Tracking.xlsx"`
