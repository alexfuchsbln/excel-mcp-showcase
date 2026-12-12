# src/excel_mcp/ – the MCP server

One job per module, in the order a request passes through them. Shared logic lives in exactly one of them.

- `server.py` – MCP tools `list_sources`, `open_sources`, `describe_table`, `query`, `define_dataset`,
  `spec_reference`, `build_report`, `preview_report`, `check_report`, `export_pdf`, `beautify_workbook`; only calls
  into the modules, every call logged (checked files, on errors only the kind)
- `cli.py` – `excel-mcp serve` (MCP over stdio); `build <name>.yaml` (rebuild a report without AI, same
  rules as `build_report`); `approvals | approve <folder> | revoke <folder>` (changes only at the terminal with "yes")
- `access.py` – approvals (`~/.config/excel-mcp/config.json`), check source paths (excluding
  `Ausgabe/`, hidden files, lock files), list files, 50 MB limit, check the output path (only `Ausgabe/`, recognise own
  reports by their marker, in the PDF as a keyword), `report` (existing report with its description),
  `replaceable`/`replacing` (replace only own files, via a temporary file); `HOME` is redirected in tests
- `audit.py` – log `~/.config/excel-mcp/excel-mcp.log` (JSON lines, no contents, rotated at 1 MB);
  `kind()` turns an error into a loggable kind
- `reader.py` – file → raw rows per sheet (calamine: values only; CSV: encoding including UTF-16 with BOM,
  own delimiter detection, without empty lines); at most 2 million cells and 1,000 columns per sheet, cell text at most 32,767
  characters
- `formats.py` – currencies in the cell formats of xlsx/xlsm (calamine delivers values only), read as a
  stream; only cells with content count, xls/ods cannot tell
- `extent.py` – size of a sheet before calamine opens the file (xlsx/ods XML streamed), unpacked size at
  most 300 MB
- `table.py` – raw rows → clean table: header row (always reported), totals rows removed, `clean.py`
- `clean.py` – clean a DataFrame: headers, whitespace, empty rows/columns, numbers/dates from text
  (only if every text in the column fits; decimal mark and day/month order per column); what the values leave open
  (1,234, 01/02/2026) is decided by the source's `locale` (de, en-GB, en-US), without one read as German plus the note
  `AMBIGUOUS`; €/$/£ are removed, several currencies in one column stay text; leading zeros and more than 15 digits
  stay text, columns with mixed values become text, duplicates stay
- `catalog.py` – DuckDB in memory, locked via `SET`; `query` (for the AI: exactly one SELECT, cut to 50
  rows and 500 characters per cell, columns by position) and `fetch` (for the server itself, full results); column names without
  quotes (`Umsatz netto` → `umsatz_netto`), unique table names (`open_sources` never reuses someone else's); abort
  after 30 s
- `beautify.py` – existing file → report description without report sheets (one dataset per visible
  sheet with the source's headers and sheet names, totals row), plus notes (header row, lost content, hidden content);
  `locale` of the source also sets the language of the result
- `spec.py` – report description (YAML, `safe_load`) → validated structure (pydantic); dataset as SQL
  or long form (`sql`, `sheet`, `total`, `highlight`), `sheets` may be missing; `REFERENCE` with an example (a test
  builds it)
- `report.py` – flow: own catalog from the sources (each file read once) → workbook (`writer.py`) →
  check of formulas and data sheets → only then the new report replaces the old one. For existing reports: `check`
  (stored values and data sheets against a build from today's sources), `preview` (at most 50 rows per data sheet and
  table) and `export_pdf` (from a fresh build in a temporary folder)
- `writer.py` – write the workbook (XlsxWriter, text never as formula/link; `TEXTS`: labels and formats per
  `locale`, amounts with the symbol of `currency`, nothing is converted): fetch datasets (count
  first, infinity/NaN refused), tiles, tables, charts (at the same position in their row aligned one below the other,
  two empty rows between block rows); time and duration as numbers with a format
- `data_sheet.py` – data sheets: Excel table, optional totals row and highlights, widths from the
  formatted values, printed one page wide
- `kinds.py` – SQL type → kind (number, date, timestamp, text, boolean), number formats, currency symbols
  (EUR, USD, GBP), rules for categories (same type in all datasets, nothing Excel would read as a number, date or boolean)
- `formulas.py` – the single source of formulas and their SQL: SUMIFS & co. with fixed A1 ranges and an
  exact criterion (text escaped, number/date as a cell); computed columns through an own parser (no `eval`)
- `charts.py` – charts (column, bar, line, pie, combo with secondary axis) from the cells of a table
  (table with `id`); bars: values on the x axis, categories from top to bottom
- `themes/` – colours and font, one JSON file per theme (`available`, `load` in `__init__.py`)
- `validate.py` – check (`compare`): formula cells are exactly the expected ones (also without
  LibreOffice), each yields its expected value – recalculated by LibreOffice (`converted`: only freshly written
  workbooks, on copies, profile without macros and link updates, locale fixed to de-DE; PDF and preview of an
  English report: en-US) or with `stored=True` from the
  stored values; `data_differences` compares the data sheets (at build time and for existing reports) with the
  expected values as the workbook stores them (text without control characters, times to milliseconds, numbers to
  15 digits)
- `pdf.py` – PDF and preview image of a freshly written workbook: LibreOffice → PDF (one page per sheet,
  hidden rows left out), pypdfium2 → PNG without Pillow (at most 1568 px, notes "cut off", `###`)
- `util.py` – `ToolError`, find the header row (two thirds of the widest row) and make headers unique,
  `numbered` (the only place for "Name 2"), detect column kind, `to_excel` and `cell_text` (values as Excel stores
  them)
