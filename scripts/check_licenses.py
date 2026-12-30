"""Licence gate for CI: checks every runtime dependency of excel-report-mcp against an allow list.

Only known permissive licences are allowed; anything else (copyleft, non-commercial, proprietary, free text, unknown)
fails, as does a missing package. Read first: License-Expression (PEP 639), then the Trove classifiers, then the first
line of License. Packages that state their licence only as free text are listed in EXCEPTIONS with the reviewed
version, exactly that text and a reason – if any of these changes, the gate fails.
"""
from __future__ import annotations

import re
import sys
from importlib.metadata import PackageNotFoundError, distribution

from packaging.requirements import Requirement

ROOT = "excel-report-mcp"
ALLOWED = {  # SPDX identifiers and classifier names of permissive licences
    "MIT", "MIT License", "MIT-0", "BSD-2-Clause", "BSD-3-Clause", "BSD License", "0BSD", "Apache-2.0", "Apache Software License",
    "PSF-2.0", "Python Software Foundation License", "ISC", "ISC License (ISCL)", "Zlib", "CC0-1.0", "Unlicense",
}

EXCEPTIONS = {  # package → (version, licence text as in the metadata, reason); every exception reviewed by hand
    "pypdfium2": ("5.15.2", "BSD-3-Clause, Apache-2.0, dependency licenses",
                  "PDFium BSD-3-Clause, bindings Apache-2.0/BSD-3-Clause, docs CC-BY-4.0; bundled: FreeType (FTL, "
                  "attribution in the README), ICU (Unicode-3.0), HarfBuzz (Old MIT), libjpeg-turbo (IJG/BSD-3), lcms2, "
                  "libtiff, libpng, zlib, OpenJPEG (BSD-2), AGG, abseil, highway, simdutf, fast_float, Boost, Apache-2.0 "
                  "with LLVM exception; only in musl builds (Alpine) libgcc with GCC runtime exception – no copyleft "
                  "that binds excel-mcp; reviewed 2026-12-07"),
}


def norm(name: str) -> str:
    return re.sub(r"[-_.]+", "-", name).lower()


def license_of(dist) -> str:
    md = dist.metadata
    if md.get("License-Expression"):
        return md["License-Expression"]
    classifiers = [c.split(" :: ")[-1] for c in md.get_all("Classifier") or [] if c.startswith("License ::")]
    if classifiers:
        return "; ".join(classifiers)
    lines = (md.get("License") or "").strip().splitlines()
    return lines[0][:80] if lines else "UNKNOWN"


def is_allowed(lic: str) -> bool:
    """Classifier list (;) – every entry allowed. SPDX: with OR one alternative is enough, with AND all must match
    (AND binds tighter, as in SPDX); one pair of brackets around the whole expression is fine, nested groups are
    refused rather than guessed."""
    def expression(text: str) -> bool:
        text = text.strip()
        if text in ALLOWED:
            return True
        if text.startswith("(") and text.endswith(")") and text.count("(") == 1:
            text = text[1:-1]
        if "(" in text or ")" in text:
            return False
        return any(all(t.strip() in ALLOWED for t in alt.split(" AND ")) for alt in text.split(" OR "))
    return all(expression(part) for part in lic.split(";"))


def allowed(name: str, version: str, lic: str) -> bool:
    return is_allowed(lic) or EXCEPTIONS.get(norm(name), (None, None))[:2] == (version, lic)


def walk(root: str) -> tuple[dict[str, tuple[str, str]], list[str]]:
    """All dependencies: name → (version, licence), plus missing packages. Of the extras those that a package asks for,
    like pyjwt[crypto]."""
    found: dict[str, tuple[str, str]] = {}
    missing, todo, seen = [], [(root, "")], set()
    while todo:
        name, extra = todo.pop()
        if (norm(name), extra) in seen:
            continue
        seen.add((norm(name), extra))
        try:
            dist = distribution(name)
        except PackageNotFoundError:
            missing += [name] if name not in missing else []
            continue
        found[norm(name)] = (dist.version, license_of(dist))
        for req in map(Requirement, dist.requires or []):
            if not req.marker or req.marker.evaluate({"extra": extra}):  # without other platforms
                todo += [(req.name, wanted) for wanted in ("", *req.extras)]
    found.pop(norm(root), None)
    return found, missing


def main() -> int:
    deps, missing = walk(ROOT)
    if ROOT in missing:
        print(f"{ROOT} is not installed (pip install -e .)")
        return 2
    bad = [name for name, (ver, lic) in deps.items() if not allowed(name, ver, lic)]
    for name, (ver, lic) in sorted(deps.items()):
        print(f"{name:<28}{ver:<14}{lic}{'  ✗' if name in bad else ''}")
    if missing:
        print(f"ERROR – not installed: {', '.join(missing)}")
    if bad:
        print(f"ERROR – licence not on the allow list: {', '.join(bad)}")
    if missing or bad:
        return 1
    print(f"OK – {len(deps)} runtime dependencies, all allowed (allow list or reviewed exception).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
