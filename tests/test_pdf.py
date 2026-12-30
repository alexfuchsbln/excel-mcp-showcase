"""Seeing and checking – preview with a note on too narrow columns, freshness, PDF.

LibreOffice only ever gets freshly built workbooks, never the existing report."""
import struct

import pytest
import xlsxwriter
from openpyxl import load_workbook

from excel_mcp import access, pdf, report, spec, validate
from excel_mcp.util import ToolError

from .conftest import example_spec, needs_lo

pytestmark = needs_lo


@pytest.fixture
def built(samples, tmp_path):
    """Example report in Ausgabe/; returns (report, description)."""
    access.add_root(tmp_path)
    text = example_spec(samples)
    target = access.output(str(tmp_path / "Ausgabe" / "plan_ist.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    return target, spec.parse_spec(text)


def png_size(data: bytes) -> tuple[int, int]:
    assert data[:8] == b"\x89PNG\r\n\x1a\n" and data[12:16] == b"IHDR"
    return struct.unpack(">II", data[16:24])


def change_sources(samples) -> None:
    """One revenue changes, a region is added."""
    wb = load_workbook(samples["crm"])
    ws = wb["Export"]
    ws.cell(5, 6).value = "999.999,00"
    ws.append(["01.12.2026", "Mitte", "Neukunde", "Pro", 1, "100,00"])
    wb.save(samples["crm"])


def test_libreoffice_never_gets_the_existing_report(built, monkeypatch):
    target, parsed = built
    seen = []
    real = validate.converted
    monkeypatch.setattr(validate, "converted", lambda path, *args: seen.append(path) or real(path, *args))
    report.preview(parsed, target, None, [])
    report.export_pdf(parsed, target, [])
    assert len(seen) == 2 and target not in seen and all(p.name == "report.xlsx" for p in seen)


def test_preview_shows_every_sheet_but_at_most_50_data_rows(built):
    target, parsed = built
    image, sheet, sheets, notes = report.preview(parsed, target, None, [])
    width, height = png_size(image)
    assert sheet == "Übersicht" and sheets == ["Übersicht", "Daten ist", "Daten plan"]
    assert 400 < width <= pdf.MAX_PX and 200 < height <= pdf.MAX_PX
    assert notes == []  # up to date, no too narrow columns
    image, _, _, notes = report.preview(parsed, target, "Daten ist", [])
    assert notes == ["only the first 50 of 155 rows – more via query"]
    rows_shown = png_size(image)[1]
    image, _, _, notes = report.preview(parsed, target, "Daten plan", [])  # 48 rows: all
    assert notes == [] and abs(png_size(image)[1] - rows_shown) < rows_shown * 0.1
    with pytest.raises(ToolError, match="missing"):
        report.preview(parsed, target, "Gibtsnicht", [])


def test_preview_says_when_the_report_is_outdated(built, samples):
    target, parsed = built
    change_sources(samples)
    _, _, _, notes = report.preview(parsed, target, None, [])
    assert notes and "no longer matches" in notes[0]


def test_preview_finds_too_narrow_columns_and_cuts_large_sheets(tmp_path):
    narrow = tmp_path / "schmal.xlsx"
    wb = xlsxwriter.Workbook(narrow)
    ws = wb.add_worksheet("Schmal")
    ws.set_column(0, 0, 3)
    ws.write_number(0, 0, 123456789.5)
    ws.write_number(400, 60, 1)  # far down and to the right: larger than the preview image
    wb.add_worksheet("Zwei")
    wb.close()
    image, notes = pdf.preview(narrow, 2, 0)
    assert png_size(image) == (pdf.MAX_PX, pdf.MAX_PX)
    assert notes == ["cut off on the right", "cut off at the bottom",
                     "cells show ### – a column is too narrow for its value"]
    with pytest.raises(ToolError, match="2 pages for 3 sheets"):
        pdf.preview(narrow, 3, 0)


def test_check_finds_changed_sources(built, samples):
    target, parsed = built
    assert report.check(parsed, target, [])["ok"]
    change_sources(samples)
    result = report.check(parsed, target, [])
    assert not result["ok"] and not result["recalculated"]
    assert any("formula" in m and "expected" in m for m in result["mismatches"])
    assert any("expected formula missing" in e for e in result["errors"])  # row for the new region


def test_export_pdf_is_marked_and_replaces_only_own(built, samples):
    target, parsed = built
    out = report.export_pdf(parsed, target, [])
    assert out == target.with_suffix(".pdf") and access.is_own(out)
    assert report.export_pdf(parsed, target, []) == out  # own PDF is replaced
    out.write_bytes(b"%PDF-1.7 fremd")
    with pytest.raises(ToolError, match="not created by excel-mcp"):
        report.export_pdf(parsed, target, [])
    assert out.read_bytes() == b"%PDF-1.7 fremd"
    out.unlink()
    out.mkdir()  # a folder at the target: rejected before LibreOffice runs
    with pytest.raises(ToolError, match="not created by excel-mcp"):
        report.export_pdf(parsed, target, [])
    out.rmdir()
    out.symlink_to(samples["crm"])
    with pytest.raises(ToolError, match="not created by excel-mcp"):
        report.export_pdf(parsed, target, [])
    assert not list(target.parent.glob(".excel-mcp-*"))  # no leftovers


def test_export_pdf_refuses_an_outdated_report(built, samples):
    target, parsed = built
    change_sources(samples)
    with pytest.raises(ToolError, match="rebuild with build_report first"):
        report.export_pdf(parsed, target, [])
    assert not target.with_suffix(".pdf").exists()


def test_check_without_libreoffice(built, monkeypatch):
    """The check reads stored values – LibreOffice is not needed for it."""
    target, parsed = built
    monkeypatch.setattr(validate, "soffice", lambda: None)
    assert report.check(parsed, target, [])["ok"]


def test_pdf_library_is_used_by_one_thread_at_a_time(tmp_path, monkeypatch):
    """PDFium is not thread-safe: two previews at once could crash the server. LibreOffice may still run in parallel."""
    import threading
    import time
    from concurrent.futures import ThreadPoolExecutor
    from contextlib import nullcontext

    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument.new()
    doc.new_page(200, 100)
    doc.save(tmp_path / "a.pdf")
    doc.close()
    real, users, most, converting = pdfium.PdfDocument, set(), [], threading.Barrier(2, timeout=10)

    class Watched(real):
        def __init__(self, *args):
            users.add(threading.get_ident())
            most.append(len(users))
            time.sleep(0.02)
            super().__init__(*args)

        def close(self, *args, **kwargs):
            super().close(*args, **kwargs)
            users.discard(threading.get_ident())

    def converted(*_):
        converting.wait()  # both previews are here at the same time
        return nullcontext(tmp_path / "a.pdf")
    monkeypatch.setattr(pdfium, "PdfDocument", Watched)
    monkeypatch.setattr(validate, "converted", converted)
    with ThreadPoolExecutor(3) as pool:
        own = pool.submit(access.is_own, tmp_path / "a.pdf")
        images = list(pool.map(lambda _: pdf.preview(tmp_path / "a.xlsx", 1, 0)[0], range(2)))
    assert images[0] == images[1] and images[0].startswith(b"\x89PNG") and own.result() is False
    assert most == [1, 1, 1]
