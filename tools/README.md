# Building the pages

**Product Finder** (`finder/index.html`): `parse_xlsx.py` reads the KFLP shed map workbook cell by cell (bay labels, the 1→N position ruler, each lot's merged block) and writes the lot list; that list is dropped into `template.html`.

    python3 parse_xlsx.py "<shed map>.xlsx" data.json "<map name>" <build date>
    # then replace __DATA__ in template.html with data.json -> finder/index.html

Header and index banner show only the map name. Do not add shed count dates.

**Production Dashboard** (`dashboard/index.html`): `build_dashboard.js` reads the text of `2026 Plant Reports.xlsm` (one row per plant shift, via `loaders.js`) and the Finder's data.json (bales per shed), encrypts it with the dashboard password and drops it into `dashboard_template.html`.

    node build_dashboard.js plantreports.txt data.json '<password>'   # or --none for no lock

**Daily Equipment Check** (`checklist/index.html`): copy of the Daily-checklist-project-2 page with the hub header. Submits to the same Google Apps Script URL.
