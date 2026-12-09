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

## Competency Studio (offline)
`Competency Studio.html` is a single offline file that tracks certificate / competency validity for every staff in the 2027 workbook (25 full-timers + 274 freelancers). Open it in Chrome or Edge with a double-click; no internet or install needed.
- Tabs: Dashboard (expired / expiring / missing, expiries by month), Matrix (staff x competency, click a cell to add or renew), Records, Staff (profile + print), Competencies (catalogue, validity months, required per group), Data & Settings (backup, CSV import/export, warning days, "as at" date).
- Data is saved in the browser on that PC (localStorage). Use **Export backup** regularly and **Import backup** to move to another PC.
- Rebuild after the staff list changes: `python3 scripts/build_competency.py "data/2027 - Manpower Tracking.xlsx" "Competency Studio.html"`, then in the app use Data & Settings -> "Add names from the workbook".
