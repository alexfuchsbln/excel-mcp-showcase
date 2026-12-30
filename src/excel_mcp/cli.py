"""Command line `excel-mcp`: start the MCP server, rebuild reports without AI, manage approved folders (only a human in
the terminal, never via MCP)."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import access, audit
from .util import ToolError, refused


def _printable(text: str) -> str:
    """Without control characters: what quotes source files must not steer the terminal."""
    return "".join(c if c.isprintable() else " " for c in text)


def _confirmed(question: str) -> bool:
    """A human types "yes". A terminal can be faked (e.g. with `script`) – this is a hurdle against accidental calls,
    not a boundary against the shell of an AI CLI (see access.py)."""
    if not sys.stdin.isatty():
        print("Refused: only for a human in the terminal (interactive).", file=sys.stderr)
        return False
    try:
        return input(f"{question} Type yes to confirm: ").strip() == "yes"
    except (EOFError, KeyboardInterrupt):  # Ctrl-D / Ctrl-C: no
        print()
        return False


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="excel-mcp", description="Start the MCP server and manage approved folders")
    sub = ap.add_subparsers(dest="command", required=True)
    sub.add_parser("serve", help="start the MCP server over stdio (for the AI CLI)")
    sub.add_parser("build", help="rebuild a report from its spec, without AI (<name>.yaml → <name>.xlsx)"
                   ).add_argument("spec")
    sub.add_parser("approvals", help="show approved folders")
    sub.add_parser("approve", help="approve a folder for reading (output in <folder>/Ausgabe/)").add_argument("folder")
    sub.add_parser("revoke", help="revoke an approved folder").add_argument("folder")
    args = ap.parse_args(argv)
    if args.command == "serve":
        from .server import run  # imported here: the server loads DuckDB and XlsxWriter
        run()
        return 0
    try:
        if args.command == "build":
            return _build(Path(args.spec).expanduser())
        if args.command == "approvals":
            print("\n".join(map(str, access.roots())) or "No approved folders.")
            return 0
        folder = Path(args.folder).expanduser().resolve()
        if not _confirmed(f"{args.command} {folder}?"):
            audit.record(args.command, [folder], ok=False, note="not confirmed")
            return 1
        change = access.add_root if args.command == "approve" else access.remove_root
        before = access.roots()
        audit.record(args.command, [change(folder)])
        print(f"{args.command}: {folder}")
        if args.command == "approve" and (old := set(before) - set(access.roots())):  # another case on macOS
            print(f"replaces {old.pop()}: paths written like that are no longer approved")
        return 0
    except (ToolError, OSError) as e:
        text = refused(e) if isinstance(e, OSError) else str(e)
        print("Error: " + "\n".join(map(_printable, text.split("\n"))), file=sys.stderr)
        return 1


def _build(spec_file: Path) -> int:
    """Rebuilds the report next to its spec (same rules as build_report, including the check and the notes)."""
    from . import report  # imported here: loads DuckDB and XlsxWriter
    from .spec import parse_spec
    files: list[Path] = []
    try:
        try:
            text = spec_file.read_text(encoding="utf-8")
        except (OSError, UnicodeDecodeError) as e:
            raise ToolError(f"spec not readable: {spec_file}") from e
        parsed = parse_spec(text)
        target = access.output(str(spec_file.resolve().with_suffix(".xlsx")))
        files.append(target)
        result = report.build(parsed, target, text, files)
    except Exception as e:
        audit.record("build", files, ok=False, note=audit.kind(e))
        raise
    audit.record("build", files)
    check = result["check"]
    state = "recalculated with LibreOffice" if check["recalculated"] else "structure checked only (LibreOffice missing)"
    print(f"{target}: {check['formulas']} formulas, {state}")
    for note in result["notes"]:
        print("Note: " + _printable(note))
    return 0


if __name__ == "__main__":
    sys.exit(main())
