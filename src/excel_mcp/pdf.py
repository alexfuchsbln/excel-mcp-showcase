"""PDF and preview image of a workbook that excel-mcp has just written itself: LibreOffice → PDF,
pypdfium2 → PNG (without Pillow)."""
from __future__ import annotations

import math
import shutil
import struct
import zlib
from contextlib import closing
from pathlib import Path

import pypdfium2 as pdfium

from . import access, validate
from .util import ToolError

PDF = "pdf:calc_pdf_Export"
ONE_PAGE_PER_SHEET = PDF + ':{"SinglePageSheets":{"type":"boolean","value":"true"}}'
MAX_PX = 1568  # longest edge of the preview image; AI clients scale larger images down anyway
SCALES = (1, 2)  # 72 to 144 dpi: smaller makes text unreadable, larger gains nothing


def export(workbook: Path, target: Path, locale: str = "de-DE") -> None:
    """Writes the workbook's PDF to target (A4, each sheet one page wide); replaces only its own PDF.
    The marker goes from the workbook's document properties (keyword) into the PDF."""
    with validate.converted(workbook, PDF, locale) as out, access.replacing(target) as (tmp,):
        shutil.copyfile(out, tmp)


def preview(workbook: Path, sheets: int, index: int, locale: str = "de-DE") -> tuple[bytes, list[str]]:
    """PNG of the sheet at position index (whole sheet on one page without hidden rows, scaled down to 72 dpi,
    beyond that cut to MAX_PX × MAX_PX) and notes.
    sheets: number of sheets in the workbook – LibreOffice must deliver exactly that many pages."""
    with validate.converted(workbook, ONE_PAGE_PER_SHEET, locale) as out, access.PDFIUM:
        doc = pdfium.PdfDocument(out)
        try:
            if len(doc) != sheets:
                raise ToolError(f"LibreOffice delivered {len(doc)} pages for {sheets} sheets")
            page = doc[index]
            width, height = page.get_size()  # in points (1/72 inch)
            scale = min(max(MAX_PX / max(width, height), SCALES[0]), SCALES[1])  # scale down first, then cut
            full_w, full_h = math.ceil(width * scale), math.ceil(height * scale)  # compute in whole pixels
            cut_w, cut_h = max(0, full_w - MAX_PX), max(0, full_h - MAX_PX)
            notes = [text for cut, text in [(cut_w, "cut off on the right"), (cut_h, "cut off at the bottom")] if cut]
            if "###" in page.get_textpage().get_text_range():
                notes.append("cells show ### – a column is too narrow for its value")
            with closing(page.render(scale=scale, crop=(0, cut_h / scale, cut_w / scale, 0), rev_byteorder=True)) as bitmap:
                image = _png(bitmap)
        finally:
            doc.close()
    return image, notes


def _png(bitmap) -> bytes:
    """RGB bitmap → PNG (8 bit, no filter, zlib) – the standard library is enough."""
    if bitmap.n_channels != 3:
        raise ToolError(f"unexpected image format ({bitmap.n_channels} channels)")
    w, h, stride, raw = bitmap.width, bitmap.height, bitmap.stride, bytes(bitmap.buffer)
    rows = b"".join(b"\0" + raw[y * stride:y * stride + w * 3] for y in range(h))

    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(rows, 6)) + chunk(b"IEND", b""))
