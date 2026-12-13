# src/excel_mcp/ – the MCP server

| File | Job |
|---|---|
| `server.py` | the MCP tools: only calls into the modules, every call logged |
| `cli.py` | `serve`, `build`, `approvals`, `approve`, `revoke` |
| `access.py` | approvals, checking source and output paths, replacing only own files |
| `audit.py` | log without contents |
| `reader.py` | file → raw rows per sheet (calamine, CSV with encoding and delimiter) |
| `extent.py` | size of a sheet before the file is opened |
| `formats.py` | currencies in the cell formats per sheet and column (xlsx/xlsm) |
| `table.py` | raw rows → table: header row, totals rows |
| `clean.py` | numbers and dates from text |
| `money.py` | currencies: ISO codes, decimals, symbols, how files write them |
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
| `util.py` | `ToolError`, headers, kind of a column, values as Excel stores them |

## Access

- Config and log: `~/.config/excel-mcp/` (folder `0700`). The log has JSON lines, rotates at 1 MB, on errors only the kind.
- Not sources: `Ausgabe/`, hidden files, lock files. Own files are recognised by their marker, in the PDF as a keyword.
- A terminal can be faked: the "yes" protects against accidents, the boundary is hard only through MCP.

## Reading

- Limits, checked before a file is opened: 50 MB (300 MB unpacked), 2 million cells and 1,000 columns per sheet.
- A text column becomes numbers or dates only if every value fits; decimal mark and day/month order count per column.
- `locale` of the source decides only what the values leave open (1,234 or 01/02/2026). Without it German, with a note.
- Stay text: leading zeros, more than 15 digits, mixed values, several currencies. Duplicates stay.
- Also text: percentages next to plain numbers; currency codes that may mean something else, outside of columns named as
  amounts (`money.TRUSTED`: "TOP 10", "30 SEK"), and codes attached to a number (SVC-1001).
- A column whose texts or cell formats carry a currency holds amounts, whatever its name ("Belopp").
- A symbol of several currencies ($, kr, ¥, Rs) is never guessed but reported; $ alone is shown as US dollar.
- Error cells (#DIV/0! …) become empty, with a note on their place; in .xls files they cannot be told from empty ones.
- Whatever is doubtful goes into the notes, never silently into the numbers; every `Doubt` (doubts.py) is repeated at every build.

## SQL

- Locked with `SET` right after opening; DuckDB is pinned to 2.0.x because the lock depends on its behaviour.
- `query` is for the AI: one SELECT, 30 s, 50 rows, 500 characters per cell. `fetch` is only for the server.

## Report

- A report reads its sources afresh, independent of the session. Only when the check passes does it replace the old one.
- Text never becomes a formula or link (`write_string`). Formulas use fixed cell ranges; computed columns have their own
  parser, no `eval`.
- Categories must not look like a number, date or boolean to Excel: it would compare them differently from SQL.
- The notes sheet is the last one, in the report's language, with file names but no paths, and only exists if there is a
  `Doubt`; instructions for the spec stay in the notes for the AI. `check_report` does not look at it.
- A currency is only symbol and decimals, nothing is converted; a currency in the column name wins.
- LibreOffice runs on copies, with a profile without macros and link updates and a fixed locale. Preview and PDF always come
  from a fresh build; an image shows at most 50 rows of data.
