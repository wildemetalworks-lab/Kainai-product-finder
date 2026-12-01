How the page is built: `parse_xlsx.py` reads the KFLP shed map workbook cell by cell (bay labels, the 1→N position ruler, each lot's merged block) and writes the lot list; that list is dropped into `template.html` to make `index.html`.

    python3 parse_xlsx.py "<shed map>.xlsx" data.json "<map name>" <build date>
