"""Turn sheets into text, CSV, TSV or JSON."""

from __future__ import annotations

import csv
import io
import json
from typing import Dict, List, Optional, Sequence

from . import __version__
from .workbook import Sheet, Workbook


def _padded(rows: Sequence[Sequence[str]]) -> List[List[str]]:
    width = max((len(row) for row in rows), default=0)
    return [list(row) + [""] * (width - len(row)) for row in rows]


def render_sheet_list(workbook: Workbook) -> str:
    """One line per sheet: name, size and whether it is hidden."""

    lines = [f"xlsxpeek {__version__}", f"file: {workbook.path}"]
    lines.append(f"sheets: {len(workbook.sheets)}")
    for sheet in workbook.sheets:
        flags = " hidden" if sheet.hidden else ""
        lines.append(f"  {sheet.name}  {sheet.height} rows x {sheet.width} cols{flags}")
    return "\n".join(lines)


def to_delimited(rows: Sequence[Sequence[str]], delimiter: str = ",", header: bool = True) -> str:
    """CSV or TSV text for the rows."""

    buffer = io.StringIO()
    writer = csv.writer(buffer, delimiter=delimiter, lineterminator="\n")
    for row in _padded(rows):
        writer.writerow(row)
    text = buffer.getvalue()
    if not header and rows:
        # drop the first physical line only, so quoted newlines inside cells survive
        first_break = text.find("\n")
        if first_break != -1:
            text = text[first_break + 1:]
    return text


def to_json(rows: Sequence[Sequence[str]], header: bool = True) -> str:
    """A JSON array: objects keyed by the header row, or plain arrays."""

    padded = _padded(rows)
    if not padded:
        return "[]"
    if header:
        keys = padded[0]
        records: List[Dict[str, str]] = []
        for row in padded[1:]:
            records.append({keys[index] or f"column_{index + 1}": value for index, value in enumerate(row)})
        return json.dumps(records, indent=2, ensure_ascii=False)
    return json.dumps(padded, indent=2, ensure_ascii=False)


def render_preview(sheet: Sheet, limit: int = 10) -> str:
    """A fixed-width table for reading in a terminal."""

    rows = _padded(sheet.rows)
    shown = rows if limit <= 0 else rows[:limit]
    if not shown:
        return f"sheet: {sheet.name}\n(no rows)"
    widths = [max(len(row[index]) for row in shown) for index in range(len(shown[0]))]
    lines = [f"sheet: {sheet.name}  ({sheet.height} rows x {sheet.width} cols)"]
    for position, row in enumerate(shown):
        cells = "  ".join(value.ljust(widths[index]) for index, value in enumerate(row))
        lines.append("  " + cells.rstrip())
        if position == 0:
            lines.append("  " + "  ".join("-" * width for width in widths))
    if limit > 0 and len(rows) > limit:
        lines.append(f"  ... {len(rows) - limit} more rows")
    return "\n".join(lines)
