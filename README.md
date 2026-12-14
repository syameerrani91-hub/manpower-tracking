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

## Web app: Manpower Studio
`app/Manpower_Studio.html` is a single offline file. Open it in Chrome or Edge and drag in the 2026 workbook (needs the FULLTIMER and FREELANCE sheets). The file is read in the browser only and nothing is uploaded. The app keeps the last workbook in that browser until you press "Buang data".

Screens: Hari ini (who is where on a date), Cari orang free (who is free across a date range), Kalendar (monthly colour grid), Job (man-days and crew per job code), Staff (monthly summary per person), Utilisation (field days per month). Free, Job and Utilisation can export CSV.

It reads the same text conventions as the workbook formulas below. A code typed as `AMP-26-030` is read as `AM-P-26-030`.

## Grid conventions (formulas read text, not colour)
Job: start the cell with `AM-P-26-xxx`. Travel: `MOB` / `DEMOB`. Report: `REPORT`. Office: `OFFICE` / `WFH`. Leave: `A/L`, `S/L`, `U/L`, `B/L`, `C/L`, `H/L`, `P/L`, `MC` (half day: `A/L - AM`, `A/L - PM`, `HALF A/L`).

## Known issue
`FREELANCE!BE10` has a circular formula (`=EC8=DL6+BE10`) inherited from the original file.

Contains staff names - keep the repository private.
