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

- `2027 - Manpower Tracking.xlsx` - 5 tabs, English:
  - **DASHBOARD** (first tab, full-timers, whole year - no month picker) - KPI cards (year utilization, best month, work man-days, office + training, A/L + MC, headcount); where everyone is today (1 Jan before 2027); top 5 utilization for the year; monthly charts; BY PERSONNEL heatmap with each full-timer's utilization per month (JAN..DEC) and for the year. Monthly utilization is calculated here (hidden columns T..Z) and shown in the schedule month banners.
  - **SCHEDULE 2027** - Jan..Dec side by side, one row per staff, year totals at the end. Day drop-down = status codes + projects from SETTINGS (new / most recently used first). A code on a weekend or public holiday shows its status colour with diagonal stripes. A value not in the list only gives a warning (Yes keeps it). `MOB <project no>` / `DEMOB <project no>` count as MOB/DEMOB and also go to that project.
  - **SUMMARY** - work days per staff per month, office / training / A/L / MC totals, and PROJECT DAYS BY MONTH (a day counts once however many people worked on the project; man-days for staff and freelance on the right; plain MOB counts for the project on the next day, plain DEMOB for the project on the day before; a NOT LINKED row holds man-days typed differently from the list, so the man-day TOTAL = every work day typed).
  - **SETTINGS** - year, staff list (Inspection + HSE, no SMD, spare rows in each group), public holidays 2027 (national + Selangor), status codes, PROJECT LIST (project no, name, LAST USED = the day the last person (full-timer or freelancer) worked on it, incl. their DEMOB; drop-down order = new projects first, then most recently used; a project not used for SETTINGS!C5 days (default 30, nothing planned ahead) drops out of the drop-down by itself and is greyed; duplicates blocked). The old status-code table is gone (legend sits on top of the schedule). Dark separator rows cannot be typed in.
  - **FREELANCE 2027** - same layout as the schedule for freelancers (Inspection list from the 2026 file, no SMD); names in `scripts/freelance_2027.txt`. Not counted in utilization.
- Utilization = (project + MOB/DEMOB days) / (calendar days - A/L - MC). Office and training are counted but are not utilization.
- Do not insert or delete rows; use the spare rows in SETTINGS for new staff.
- `scripts/build_2027.py` - rebuild: `python3 scripts/build_2027.py "2027 - Manpower Tracking.xlsx"`
