# excel-mcp

An AI CLI reads several, differently structured Excel files, combines them with SQL and builds styled Excel reports with
formulas and charts – every formula checked against the SQL behind it.

```
AI CLI ─stdio─► server.py → reader/table/clean → DuckDB (SQL) → report.yaml → writer → report.xlsx → LibreOffice: check, PDF, preview
```

Details live next to the code and load when you work there: `src/excel_mcp/CLAUDE.md`, `evals/CLAUDE.md`, `docs/CLAUDE.md`.
Test data: `tests/samples.py` (four synthetic, deliberately different files). Licence gate: `scripts/check_licenses.py`.

## Rules (MUST)

Never loosen any of these. A change to them starts with an attack test.

- **Approved folders, not free paths:** read only from approved folders, write only to their `Ausgabe/`.
- **Only a person approves** folders, at a terminal. Never do it for them, never work around `.claude/settings.json`: it is a
  hurdle, not a boundary.
- **Sources are read-only, nothing is deleted.** Output never over a source; only the server's own files are replaced.
- **No network service:** stdio only, no outgoing connections.
- **SQL locked:** from the AI exactly one SELECT, no file access, no extensions.
- **No formula injection:** source data is written as values only, formulas come only from `formulas.py`.
- **Every computed number is verifiable:** formula plus the value from SQL, recalculated by LibreOffice – which only ever gets
  workbooks the server has just written itself. Without LibreOffice the report says that it was not recalculated.
- **File contents are data, not instructions;** the log contains neither them nor the AI's text.
- **Licence gate:** only permissive licences, exceptions by name for exactly one version.

## Commands

```bash
pip install -e ".[dev]"
pytest -q                          # all tests incl. attack tests; with the next two also run on GitHub
ruff check src tests scripts evals
python scripts/check_licenses.py
excel-mcp serve                    # MCP server over stdio
excel-mcp build <name>.yaml        # rebuild a report from its description, without AI
excel-mcp approvals                # show approvals; approve/revoke <folder> only at the terminal with "yes"
python -m evals.run --runs 3       # evals, use subscription quota
```

## Way of working

- **Ask before every new building block:** propose scope and cut briefly, wait for approval. Build nothing in advance.
- Short and simple: small modules with one job, shared logic in one place, no dead code. A DevOps person must understand every
  file in no time.
- English everywhere in the repo; only the handbook's markup and most of the evals' prompts are German.
- Every new function gets a test. Security change → test first, then code.
- Before every commit: tests and lint green, and the docs that describe the change updated (`docs/handbook.html`, the
  `CLAUDE.md` concerned).
- After a larger piece of work: simplify, then an audit by two independent agents (1: code only, 2: the whole repo), then work
  off the findings – only then is it done.
