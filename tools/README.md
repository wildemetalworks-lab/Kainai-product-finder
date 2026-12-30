# Building the pages

Attendance page: python3 tools/build_attendance.py --password '<password>' (same value as the ATTENDANCE_PIN script property).

Special bays (tools/template.html, SPECIAL): Shed 6 Bay 9 = Taiwan / yellow-tag bales only, stack 3 wide x 3 high (shed coordinator, Dec 15 2026). Lots there get a yellow tag in the Finder; a notice sits under the search box.

**Daily update (Finder + Dashboard in one go):**

    python3 tools/update.py --map "LIVE - KFLP Updated Shed Maps.xlsx" --date YYYY-MM-DD --press "<newest Pressing Report>.xlsx" --password '<dashboard password>'
    python3 tools/stamp.py && git commit -am "Daily update" && git push

The LIVE map is at Dropbox /John Wilde/Inventory/LIVE - KFLP Updated Shed Maps.xlsx and is updated by 4 pm each day.
Pressing Reports are in /John Wilde/7.0 KF Production CoOrdinator Share/Pressing reports/Pressing reports 2026/<Mon>/.
Daily: python3 tools/kpi_update.py "KPI Dashboard.xlsx" "<newest Pressing Report>.xlsx" out.xlsx  (Kainai colours + new equipment downtime from the Pressing Report; then upload out.xlsx over the Dropbox file, rev-guarded).
The maintenance report is at Dropbox /John Wilde/Kainai Reports/Maintenance/KPI Dashboard.xlsx (rebuild maintenance with build_maintenance.py --press <same Pressing Report> --kpi <it>).

**Product Finder** (`finder/index.html`): `parse_xlsx.py` reads the KFLP shed map workbook cell by cell (bay labels, the 1→N position ruler, each lot's merged block) and writes the lot list; that list is dropped into `template.html`.

    python3 parse_xlsx.py "<shed map>.xlsx" data.json "<map name>" <build date>
    # then replace __DATA__ in template.html with data.json -> finder/index.html

Header and index banner show only the map name. Do not add shed count dates.

**Production Dashboard** (`dashboard/index.html`). Production comes ONLY from the daily Pressing Report (`press_loader.py` → shifts.json); the shed maps give inventory and shed MT only. Shed MT: Dean's counts first (4x4x8 = 700 kg, 4x3x8 M-pivots = 525 kg), row estimate where no count (18 or 24 bales a row; Shed 11: 15 or 20).: `build_dashboard.js` reads the text of `2026 Plant Reports.xlsm` (one row per plant shift, via `loaders.js`) and the Finder's data.json (bales per shed), encrypts it with the dashboard password and drops it into `dashboard_template.html`.

    node build_dashboard.js plantreports.txt data.json '<password>'   # or --none for no lock

**Daily Equipment Check** (`checklist/index.html`): copy of the Daily-checklist-project-2 page with the hub header. Submits to the same Google Apps Script URL.

**Maintenance** (`maintenance/index.html`): `build_maintenance.py` takes downtime from the Pressing Report's "Downtime Report Steffeny" / "Downtime Report Sea Biscuit" tabs (equipment stops only: Main Cause "Mechanical Failures" or "Mechanical Issues Crew could Mitagate"). Where a maintenance report (KPI Dashboard workbook) covers a date range, its New/Old Plant Data logs replace the Pressing Report rows for those dates, and its monthly report tabs are shown. Scheduled time is 16 hours a scheduled day: Steffany every day, Sea Biscuit Monday to Friday. Availability on full months; MTBF on scheduled time through the last Pressing Report date; MTTR = downtime / events.

    python3 build_maintenance.py --press "<Pressing Report>.xlsx" [--kpi "KPI Dashboard.xlsx"] --password '<password>'   # or --none

**Event reports** (`events/index.html`): static page, no build step. Areas and choices per plant are in the PLANTS object at the top of the script, copied from the paper Downtime Event Report forms.

**Auto-refresh**: after any rebuild, run `python3 tools/stamp.py` before committing. It stamps every page and writes `version.json`; pages compare their stamp with `version.json` and reload themselves if a phone has an old copy cached.

## Event reports in the KPI (Dec 20)
`kpi_update.py` takes an optional 4th argument, `events.json`, built from the Kainai Reports sheet tabs
"Downtime - Steffany" and "Downtime - Sea Biscuit". Event reports are treated as more accurate than the Pressing Report:
any Pressing Report row on the same day that clashes with an event (within 60 min, or the same shift and area) is removed and never re-added.
Skip test rows (Dec 6 / supervisor Test), collapse duplicate submissions of the same stop, and leave out "Operational" events.

## Foreman leaderboards (Dec 22)
Only the six crew foremen are ranked: Mason, Isaiah, Stephen, Sabrina, Alvin, Quentin. Spelling variants in the reports
(ISAIAH, Stephan, Stevie, Sbrina, Avin, Big Al...) are mapped to these names in press_loader.py and build_maintenance.py (FOREMEN).
- Production dashboard, "tier goals": the foreman is the "Crew Forman" row of each shift block. Each shift that pressed > 0 MT
  is scored against that plant's 8-hour tier goals (Tier goals tab of Production Plant Shifts): Steffany 80 / 104 / 120 MT,
  Sea Biscuit 56 / 72 / 80 MT. Points 1 / 2 / 3; ranked by average points per shift, minimum 5 shifts in the period.
- Maintenance, "repairs completed" ranks the MECHANICS, not foremen (John, Dec 22): the "Who Repaired" column of the
  Pressing Report downtime tabs. "Rob/Justin" counts once for each. Rows with no name in Who Repaired are not counted.
  "Randy", "Randy G" and "Randy C" stay separate, as written (MECHANIC_ALIAS in build_maintenance.py is empty).

## Shift Numbers -> Plant Reports (Dec 29)
- Hub page `lots/` (Shift Numbers, same password as the dashboard; build: `python3 tools/build_lots.py --password <pw>`).
  Foremen enter, per lot: Ref #, Product ID, Format, and the four press-screen numbers (big bale count, finished bale
  count, wrap block count, lot total weight kg). Optional: total press cycles, crew, notes.
- The Apps Script (tools/apps-script/Code.gs, type 'lots') saves one row per lot in the "Shift Lots" tab of Kainai Reports.
- `tools/plant_reports_write.py <YYYY Plant Reports.xlsm> lots.json out.xlsm` copies the newest submission for each
  date + plant + shift into that shift's block on the day tab (E Ref, F Product, G Format, H blocks / I mags for Big Bale Mag,
  K Big Bales, P Gen counter, Q SAW Kg, R STW Kg; S MT is the sheet's formula). Blocks already typed by hand are left alone.
  The workbook lives in Dropbox /John Wilde/7.0 Kainai Forage Daily Production Report/ (id:4yTKdVbfsEAAAAAAAA5Tbw for 2026).
  Upload with put_file + expected_rev only.
- Runs after each shift: 5:05 pm (day) and 1:30 am (night), every day. John builds the Pressing Report from it in the morning.
