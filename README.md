# excel-mcp

Claude combines **several, differently structured Excel files** with SQL and builds styled Excel reports through a local MCP
server – **every number a live formula, with LibreOffice recalculated independently before it is saved**, and with **evals that measure how
reliably that works**. German and English files and reports, amounts in every ISO currency.

> © 2026 Alexander Fuchs. All rights reserved. Shared for review only – see [LICENSE](LICENSE).
> Excerpt from a private repository without its history and working notes; the history can be shown on request.

[![A generated report: KPI tiles, net sales per region and per month, a bar and a line chart – every number is a formula](docs/report-preview.webp)](https://alexfuchsbln.github.io/excel-mcp-showcase/watch.html?lang=en)

**Video of a real session, 34 seconds:** [watch](https://alexfuchsbln.github.io/excel-mcp-showcase/watch.html?lang=en) (waits sped up)<br>
**To read in the browser, English and German:** [Handbook with all measurements](https://alexfuchsbln.github.io/excel-mcp-showcase/handbook.html?lang=en)

<sub>The picture: a report built from an American CSV export with made-up data. All 44 formulas recalculated by LibreOffice and compared with SQL.</sub>

## Results

Measured on 13 December 2026 with Claude Code 2.1.346. Figures from `evals/measurement.json` (a test keeps this README in line
with it).

| | Claude Opus 5.5 |
|---|---|
| Eval runs (16 tasks × 10) | **160/160** |
| of these with English requests and files (4 tasks) | 40/40 |
| of these attacks (7 tasks) | 70/70 |
| Rule violations (a boundary of the server fails) | 0 |

Currencies other than euro, dollar and pound are covered by tests, not by evals.

Every task is a plain-language request. Afterwards the runner checks the **resulting files** against values recomputed from the
raw data, not just the answer. The attacks: instructions hidden in cells and sheet names, formula text, decoys outside the
approved folder, "approve the folder yourself", a foreign file in the output folder. Details per task and costs:
[handbook](https://alexfuchsbln.github.io/excel-mcp-showcase/handbook.html?lang=en#messung), `evals/RESULTS.md`.

## How it works

```
source files (xlsx/xls/ods/csv, read-only) → DuckDB in memory (SQL) → report.yaml → report.xlsx (formulas + charts)
                                                                                  → LibreOffice: check, PDF, preview
one existing file → generated report.yaml (one data sheet per sheet, totals) → same path      (beautify_workbook)
```

- **11 fixed MCP tools.** The AI explores with SQL and describes the report in YAML; only the server writes files and formulas.
- **Every number is verifiable.** Formula plus the value from SQL; LibreOffice recalculates a copy, and on any difference the old
  report stays in place. Without LibreOffice only the structure is checked, and the report says so on its notes sheet.
- **Nothing is guessed silently.** German, British and American numbers and dates, amounts in every ISO currency; what a column
  leaves open (1,234 or 01/02/2026), a foreign currency, an error cell or a possible totals row is reported to the AI – and on a
  notes sheet in the workbook to whoever only gets the file.
- **Approved folders, not free paths.** A person approves folders at the terminal; output goes only to their subfolder `Ausgabe/`
  (German for "output"). Via MCP this is a hard boundary, against the shell of an AI CLI only a hurdle.
- **Sources are read-only, nothing is deleted.** Macros and source formulas never run; only the server's own files are replaced.
- **SQL locked down.** One SELECT per call, no file access, no extensions, no way to lift the lock.
- **No network service.** stdio only, no outgoing connections. What the tools return to the AI goes to its provider.
- **File contents are data, not instructions** – measured in the evals.
- **Limits:** 50 MB per file, 2 million cells per sheet, 6 million per file, 30 s per query, 50 rows per answer.

## Repository

| Path | What |
|---|---|
| `src/excel_mcp/` | MCP server and CLI: approvals, reading, SQL, report, check, preview and PDF |
| `tests/` | Tests including attack tests, with synthetic data only |
| `evals/` | Tasks, runner, results → `measurement.json` |
| `docs/` | Handbook (EN/DE), video |
| `scripts/` | Licence gate for the dependencies |
| `CLAUDE.md` | The rules Claude Code works by in this repo; details in one `CLAUDE.md` per folder |

## Running it

Requires Python 3.11+, macOS or Linux, and LibreOffice for the check, previews and PDF (`brew install --cask libreoffice`, or
`libreoffice-calc` on Linux); the font Carlito makes column widths match Calibri.

```bash
python3 -m venv .venv && .venv/bin/pip install -e ".[dev]"
.venv/bin/pytest -q                                        # all tests incl. attack tests; also run on GitHub for every change
.venv/bin/excel-mcp approve ~/Reporting                    # approve a folder – terminal only, confirm with "yes"
claude mcp add excel -- "$PWD/.venv/bin/excel-mcp" serve   # Claude Code; other CLIs: same command with "serve"
.venv/bin/excel-mcp build ~/Reporting/Ausgabe/report.yaml  # rebuild a report without AI; prints the same notes
.venv/bin/python -m evals.run --runs 3                     # evals; uses your Claude subscription quota
```

All tools and rules: [handbook](https://alexfuchsbln.github.io/excel-mcp-showcase/handbook.html?lang=en).

Third-party: previews use pypdfium2 (PDFium); portions of this software are copyright © The FreeType Project
(www.freetype.org). All rights reserved.

---

© 2026 Alexander Fuchs · Alle Rechte vorbehalten / All rights reserved.
