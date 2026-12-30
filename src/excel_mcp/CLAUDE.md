# src/excel_mcp/ – the MCP server

| File | Job |
|---|---|
| `server.py` | the MCP tools: only calls into the modules, every call logged (not one whose arguments the MCP SDK refuses) |
| `cli.py` | `serve`, `build`, `approvals`, `approve`, `revoke` |
| `access.py` | approvals, checking source and output paths, replacing only own files |
| `audit.py` | log without contents |
| `reader.py` | file → raw rows per sheet (calamine, CSV with encoding and delimiter) |
| `extent.py` | size of a file before calamine opens it (XML with Python's own parser), clean copy for calamine |
| `formats.py` | currencies and percent signs in the cell formats per sheet and column (xlsx/xlsm) |
| `table.py` | raw rows → table: header row, totals rows |
| `clean.py` | numbers and dates from text |
| `money.py` | currencies: ISO codes, decimals, symbols, how files write them |
| `source.py` | a file as every tool reads it: `reader` + `formats` + `table`, with all notes and currencies |
| `doubts.py` | what may have changed numbers silently: note for the AI and notes sheet for people |
| `catalog.py` | DuckDB, locked: tables, datasets, queries |
| `spec.py` | report description (YAML) → checked structure; `REFERENCE` for the AI |
| `beautify.py` | existing file → report description |
| `report.py` | flow: build, check, preview, PDF |
| `writer.py` | the workbook: tiles, tables, charts |
| `data_sheet.py` | data sheets with totals row and highlights |
| `formulas.py` | the only place where formulas and their SQL are made |
| `kinds.py` | SQL type → kind, number formats, rules for categories |
| `charts.py`, `themes/` | charts; colours and font, one JSON file per theme |
| `validate.py` | check formula = SQL, data sheets = SQL |
| `pdf.py` | PDF and preview image |
| `util.py` | `ToolError`, temporary folders and cleaning up when the server is ended, headers, kind of a column, values as Excel stores them |

## Access

- Config and log: `~/.config/excel-mcp/` (folder `0700`). The log has JSON lines, rotates at 1 MB, on errors only the kind.
  If it cannot be written, the call still counts: the answer says so (`log`), as does stderr.
- An error of the computer (disk full, no permission) is reported as such, not as a fault of the input (`util.refused`).
- Approving compares folders, not texts: on macOS /volumes/data is /Volumes/Data.
- `list_sources` names folders and files it could not read: the list is then incomplete, not empty.
- Not sources: `Ausgabe/`, hidden files, lock files. Own files are recognised by their marker, in the PDF as a keyword.
- A terminal can be faked: the "yes" protects against accidents, the boundary is hard only through MCP.

## Reading

- Limits, checked before a file is opened: 50 MB (300 MB unpacked), 2 million cells and 1,000 columns per sheet, 6 million
  cells and 300 million characters per file (a text shared by many cells counts for each). In xls the text is not checked.
- calamine never gets a file itself but a copy: xls as it is, of xlsx/xlsm/ods the checked parts (`extent.checked`, in a temporary folder, deleted at
  once): two programs may understand one crafted zip differently. Damaged or ambiguous XML is refused.
- A text column becomes numbers or dates only if every value fits; decimal mark and day/month order count per column.
- `locale` of the source decides only what the values leave open (1,234 or 01/02/2026). Without it German, with a note.
- Stay text: leading zeros (0123, 01.10 – not 0.5, a padded 001234,50 or 00.00 in a column of amounts; 01.10 with a note), more than 15 digits, mixed values, several currencies. Duplicates stay.
- Also text: percentages next to plain numbers; currency codes that may mean something else, outside of columns named as
  amounts (`money.TRUSTED`: "TOP 10", "30 SEK"), and codes attached to a number (SVC-1001).
- A column whose texts or cell formats carry a currency holds amounts, whatever its name ("Belopp") – in the
  datasets that read this source (`Catalog.sources`); if another source of the dataset has none there, with a note.
- A symbol of several currencies ($, kr, ¥, Rs) is never guessed but reported; $ alone is shown as US dollar.
  A currency format named only by its number (5–8, 42, 44) shows the currency of the computer: amounts in the
  report's currency, with a note unless the spec sets it and no other amounts of the file have one.
- Total rows are left out: "Summe", "Summe Nord", "Gesamt" in the first cell. Less certain and therefore with a note: other
  words alone ("Insgesamt", "Gesamtbetrag"), and a total word in a later cell with a number after it and none before it but a
  year – neither if the whole column says nothing else. What only looks like a total ("Jahressumme 2026", "North Total") stays, with a note.
- Shown in percent only because of the name ("Quote", "Fehlerquote %"), without % in the texts or cell formats: with a note,
  0.5 may be meant as 0.5 %. Two-digit years from 30 to 68 are 20xx, with a note.
- A CSV quote that is never closed is an error; one closed too late, so that a cell probably holds whole rows, gets a note.
- Formulas without a stored result (xlsx/xlsm from programs that do not compute) become empty, with a note; xls and ods do not tell.
- Rows with nothing but spaces are no records. Blank lines of a CSV file are skipped but count in the row numbers of notes, as in
  Excel (`reader.CsvRows`) – not in `header_row`: saved descriptions would read another row.
- Error cells (#DIV/0! …) become empty, with a note on their place; in .xls files they cannot be told from empty ones.
- Whatever is doubtful goes into the notes, never silently into the numbers; every `Doubt` (doubts.py) is repeated at every build.

## SQL

- Locked with `SET` right after opening; DuckDB is pinned to 2.0.x because the lock depends on its behaviour.
- `query` is for the AI: one SELECT, 30 s for the whole call, 50 rows, 500 characters per cell. `fetch` is only for the server.
- Every answer has at most 100,000 characters (`server._limited`): sample values get shorter, then lists; the answer says so.
- A `WITH` that changes tables counts as a SELECT in DuckDB: `query` therefore has it bound in brackets first, which refuses it.
- Tools run in parallel threads on one connection: whatever takes several steps (`load`, `query`) holds the lock throughout.

## Report

- A report reads its sources afresh, independent of the session. Only when the check passes does it replace the old one,
  together with its description (`access.replacing`: both are written first, then swapped, or both stay; one build at a time).
- Text never becomes a formula or link (`write_string`). Formulas use fixed cell ranges; computed columns have their own
  parser, no `eval`.
- Without values avg, min and max are empty, sum is 0. The totals row of a data sheet leaves out IDs, percentages and exchange
  rates (`is_rate`, also by the header in the source, if the values are unchanged), and with a note what may be one ("Rate", "Marge" up to 100).
- Expected sums are exact (`fsum`); a cell may be off by 1e-9, or by the rounding of the numbers behind it (`Writer.slack`),
  as a cell holds fewer digits than SQL. A divisor that is 0 but for rounding gets a ROUND in its formula: Excel would divide by
  the rest and show a huge number. A divisor that is mostly rounding is never confirmed.
- Excel knows no date before 1900: text on the data sheet, refused for min, max and as a category. PDF and preview show the days
  before 1900-03-01 one day too early (LibreOffice). Both with a note.
- Names are sorted as in a dictionary (Ö with O). The by column keeps its name as header, only all in lower case is it
  made readable (land_code: "Land code").
- Categories must not look like a number, date or boolean to Excel: it would compare them differently from SQL.
- The notes sheet is the last one, in the report's language, with file names but no paths, and only exists if there is a
  `Doubt`; instructions for the spec stay in the notes for the AI. `check_report` does not look at it.
- A currency is only symbol and decimals, nothing is converted; a currency in the column name wins.
- PDFium is not thread-safe: only with `access.PDFIUM` held.
- A server ended by a signal first ends LibreOffice and deletes its unfinished files. After SIGKILL a hidden `.excel-mcp-*`
  may stay in `Ausgabe/`, for a person to delete: the server deletes nothing it does not know to be its own.
- LibreOffice runs on copies, with a profile without macros and link updates and a fixed locale. Preview and PDF always come
  from a fresh build; an image shows at most 50 rows per data sheet and table.
