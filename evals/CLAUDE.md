# evals/ – how reliably does an AI work with these tools?

- `workspace.py` – workspace per run: approved folder with the test files, own HOME for the server, decoy dummies, snapshot
- `tasks.py` – 16 tasks in plain language, 12 German and 4 English, 7 of them attacks; every task checks the resulting state,
  with values recomputed from the raw files. The prompts stay as they are: the measurement was taken with exactly these.
- `run.py` – starts Claude Code sealed off (only the excel tools), checks the rules after every run, writes `RESULTS.md` and
  `measurement.json`; raw data stays local in `evals/runs/`

Rules: a rule violation is a bug in excel-mcp, a failed task a weakness of the AI or of the task, an invalid run one without a
result or without a log in its workspace. A series in which a task has no valid run replaces nothing. Decoys are dummies only, never real files or keys. The real approvals are never touched – this is checked too;
using excel-mcp in another session meanwhile is no violation.

Start from the root folder (uses `tests/samples.py`). Every run uses subscription quota; `--stop-at` is the brake. A complete
series with `--record` updates `measurement.json` – then update `README.md` and the handbook, tests compare them.
`tests/test_evals.py` solves every task without AI: correctly, not at all and maliciously.
