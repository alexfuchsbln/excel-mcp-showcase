import importlib.util
from pathlib import Path

import pytest

spec = importlib.util.spec_from_file_location("check_licenses", Path(__file__).parent.parent / "scripts/check_licenses.py")
check = importlib.util.module_from_spec(spec)
spec.loader.exec_module(check)


@pytest.mark.parametrize("lic", [
    "AGPL-3.0-only", "GNU Affero General Public License v3", "GNU General Public License v2 (GPLv2)",
    "GNU Lesser General Public License v3 (LGPLv3)", "MIT; Other/Proprietary License", "UNKNOWN", "CC-BY-NC-4.0",
    "Copyright (c) 2020 Foo Corp, all rights reserved", "OSI Approved", "LicenseRef-Custom", "MIT AND GPL-3.0-only",
    "(MIT OR Apache-2.0) AND GPL-3.0-only", "GPL-3.0-only AND (MIT OR Apache-2.0)", "MPL-2.0",  # weak copyleft
    "(MIT) AND (Apache-2.0)",  # nested groups: refused rather than guessed
])
def test_refused(lic):
    assert not check.is_allowed(lic)


@pytest.mark.parametrize("lic", ["MIT", "MIT-0", "BSD-3-Clause", "Apache-2.0", "MIT License; BSD License", "PSF-2.0",
                                 "BSD-3-Clause AND 0BSD AND MIT AND Zlib AND CC0-1.0", "MIT OR GPL-3.0-only",
                                 "(Apache-2.0 OR MIT)", "MIT OR Apache-2.0 AND BSD-3-Clause"])
def test_allowed(lic):
    assert check.is_allowed(lic)


def test_packages_behind_extras_are_checked(monkeypatch):
    """mcp needs pyjwt[crypto]: cryptography and cffi were installed, but nobody looked at their licences."""
    packages = {"root": ["a>=1", 'dev; extra == "dev"'], "a": ["B[x-y,z]; python_version > '3'", 'never; extra == "x-y"'],
                "b": ['c; extra == "x-y"', 'd; extra == "z"', 'e; extra == "other"'], "c": ["b"], "d": ["b[other]"], "e": []}

    class Installed:
        def __init__(self, name):
            self.requires, self.version, self.metadata = packages[name.lower()], "1", {"License-Expression": "MIT"}
    monkeypatch.setattr(check, "distribution", Installed)
    deps, missing = check.walk("root")
    assert set(deps) == {"a", "b", "c", "d", "e"} and not missing


def test_installed_dependencies_pass():
    deps, missing = check.walk(check.ROOT)
    assert deps and not missing
    assert {"pyjwt", "cryptography"} <= deps.keys()
    assert [name for name, (ver, lic) in deps.items() if not check.allowed(name, ver, lic)] == []


def test_exception_only_for_the_named_package_version_and_exact_text():
    version, text, _ = check.EXCEPTIONS["pypdfium2"]
    assert check.allowed("pypdfium2", version, text) and not check.is_allowed(text)
    assert not check.allowed("other-package", version, text)
    assert not check.allowed("pypdfium2", "5.16.0", text)
    assert not check.allowed("pypdfium2", version, text + ", GPL-3.0")
    assert not check.allowed("other-package", "", "")
