import pytest
from openpyxl import Workbook

from excel_mcp import access
from excel_mcp.validate import soffice

from .samples import build_samples

needs_lo = pytest.mark.skipif(not soffice(), reason="LibreOffice not installed")


@pytest.fixture(autouse=True)
def _own_home(tmp_path_factory, monkeypatch):
    """No test may read the real approvals or write to the real log."""
    monkeypatch.setattr(access, "HOME", tmp_path_factory.mktemp("home"))


@pytest.fixture
def samples(tmp_path):
    """Fresh sample files per test (tests may change them)."""
    return build_samples(tmp_path)


def workbook(*rows) -> Workbook:
    """Small workbook from rows, for specific cases."""
    wb = Workbook()
    for row in rows:
        wb.active.append(row)
    return wb


def example_spec(samples) -> str:
    """The example from spec_reference, with the paths of the sample files."""
    from excel_mcp.spec import REFERENCE
    text = REFERENCE[REFERENCE.index("```yaml") + 7:REFERENCE.rindex("```")]
    text = text.replace("/Pfad/zur/Freigabe/crm_export.xlsx", str(samples["crm"]))
    return text.replace("/Pfad/zur/Freigabe/planung_2026.xlsx", str(samples["plan"]))
