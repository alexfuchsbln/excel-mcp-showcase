"""Charts in theme colours. The series reference the cells of a table (without the totals row) – so Excel always
draws what the formulas currently yield."""
from __future__ import annotations

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from .util import ToolError

if TYPE_CHECKING:
    from .spec import Chart

SIZE = {"width": 480, "height": 288}  # pixels
SPAN = (5, 15)  # columns taken up (width ≥ WIDTH in writer.py) and rows (default height 20 px)


@dataclass
class TableCells:
    """Where a written table is (0-based rows and columns)."""
    sheet: str
    header: int
    first: int  # first category
    last: int  # last category (without totals row)
    category: int  # column of the categories
    columns: dict[str, int]  # column name → column
    formats: dict[str, str]  # column name → number format
    data_labels: list[str]  # columns from data (not computed)
    by: str  # label of the categories
    ranges: dict[str, tuple[float, float]]  # column name → smallest and largest number, if it has any
    category_format: str | None = None  # date format if the categories are dates


def make(wb, chart: Chart, cells: TableCells, theme: dict, by_word: str):
    """XlsxWriter chart for the description; combo: columns plus a line on the secondary axis."""
    colors = theme["accents"]
    others = [label for label in cells.data_labels if chart.type != "combo" or label != chart.line]
    values = chart.values or (cells.data_labels[:1] if chart.type == "pie" else others or cells.data_labels)
    kind = "column" if chart.type == "combo" else chart.type
    main = wb.add_chart({"type": kind})
    for i, label in enumerate(values):
        main.add_series(_series(cells, label, kind, colors[i % len(colors)], colors))
    if chart.type == "combo":
        line = wb.add_chart({"type": "line"})
        line.add_series({**_series(cells, chart.line, "line", colors[len(values) % len(colors)], colors), "y2_axis": True})
        line.set_y2_axis({"num_format": _axis(cells, [chart.line])})  # with combine, the secondary chart's axis applies
        main.combine(line)
    shown = values + ([chart.line] if chart.type == "combo" else [])
    title = chart.title or f"{', '.join(shown)} {by_word} {cells.by}"
    if "!" in title:  # XlsxWriter would read "Name!A1" as a cell reference
        raise ToolError(f"Chart title '{title}' contains ! – give the chart a title without !")
    main.set_title({"name": title, "name_font": {"size": 12, "bold": True, "color": theme["title_fg"]}})
    if chart.type != "pie":
        categories = {"label_position": "low"}  # below negative values, not on top of them
        if cells.category_format:
            categories["num_format"] = cells.category_format
        numbers = {"num_format": _axis(cells, values),
                   "major_gridlines": {"visible": True, "line": {"color": "D9D9D9"}}}
        if kind == "bar":  # lies on its side: values on x; categories from top to bottom as in the table
            main.set_x_axis({**numbers, "label_position": "high"})  # at the bottom, since reversed
            main.set_y_axis({**categories, "reverse": True, "major_gridlines": {"visible": False}})
        else:
            main.set_x_axis(categories)
            main.set_y_axis(numbers)
    main.set_legend({"position": "bottom"} if len(shown) > 1 or chart.type == "pie" else {"none": True})
    main.set_size(SIZE)
    return main


def _axis(cells: TableCells, labels: list[str]) -> str:
    """Number format of the axis for these columns, calmer than in the cells: no red for negatives, and no decimals if the
    values are at least 10 apart, or all the same and at least 10 – below, there are lines between the whole numbers, and 0.5
    would be called 1."""
    number_format = cells.formats[labels[0]].replace("[Red]", "")
    ranges = [cells.ranges[label] for label in labels if label in cells.ranges]
    low, high = min((r[0] for r in ranges), default=0), max((r[1] for r in ranges), default=0)
    far = high - low >= 10 or low == high and abs(low) >= 10
    return re.sub(r"\.00+", "", number_format) if far else number_format


def _series(cells: TableCells, label: str, kind: str, color: str, colors: list[str]) -> dict:
    col = cells.columns[label]
    series = {"name": [cells.sheet, cells.header, col],
              "categories": [cells.sheet, cells.first, cells.category, cells.last, cells.category],
              "values": [cells.sheet, cells.first, col, cells.last, col]}
    if kind == "pie":
        points = cells.last - cells.first + 1
        return {**series, "points": [{"fill": {"color": colors[i % len(colors)]}} for i in range(points)],
                "data_labels": {"percentage": True}}
    if kind == "line":
        return {**series, "line": {"color": color, "width": 2.25}, "marker": {"type": "circle", "size": 6,
                                                                           "fill": {"color": color}, "border": {"none": True}}}
    return {**series, "fill": {"color": color}, "border": {"none": True}, "gap": 60}
