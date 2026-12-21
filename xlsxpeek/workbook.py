"""Read an .xlsx workbook: sheet list, shared strings and cell values."""

from __future__ import annotations

import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Sequence
from xml.etree import ElementTree

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"

CELL_REF = re.compile(r"^([A-Z]+)(\d+)$")


class WorkbookError(ValueError):
    """The file is not a readable .xlsx workbook."""


@dataclass
class Sheet:
    """One worksheet: its name and where it lives inside the package."""

    name: str
    part: str
    hidden: bool = False
    rows: List[List[str]] = field(default_factory=list)

    @property
    def width(self) -> int:
        return max((len(row) for row in self.rows), default=0)

    @property
    def height(self) -> int:
        return len(self.rows)


@dataclass
class Workbook:
    """A whole workbook."""

    path: str
    sheets: List[Sheet] = field(default_factory=list)
    shared_strings: List[str] = field(default_factory=list)

    def sheet(self, name: str) -> Sheet:
        """Look a sheet up by name, case-insensitively."""

        for candidate in self.sheets:
            if candidate.name == name:
                return candidate
        for candidate in self.sheets:
            if candidate.name.lower() == name.strip().lower():
                return candidate
        known = ", ".join(sheet.name for sheet in self.sheets)
        raise WorkbookError(f"no sheet named {name!r}; the workbook has: {known}")

    def first(self) -> Sheet:
        if not self.sheets:
            raise WorkbookError("the workbook has no worksheets")
        return self.sheets[0]


def column_index(reference: str) -> int:
    """'A1' -> 0, 'B7' -> 1, 'AA3' -> 26."""

    match = CELL_REF.match(reference.strip().upper())
    if not match:
        raise WorkbookError(f"cannot read the cell reference {reference!r}")
    letters = match.group(1)
    index = 0
    for letter in letters:
        index = index * 26 + (ord(letter) - ord("A") + 1)
    return index - 1


def _text_of(element: Optional[ElementTree.Element]) -> str:
    if element is None:
        return ""
    return "".join(node.text or "" for node in element.iter(f"{MAIN}t"))


def _parse_shared_strings(archive: zipfile.ZipFile) -> List[str]:
    try:
        data = archive.read("xl/sharedStrings.xml")
    except KeyError:
        return []
    root = ElementTree.fromstring(data)
    return [_text_of(item) for item in root.findall(f"{MAIN}si")]


def _relationships(archive: zipfile.ZipFile) -> Dict[str, str]:
    try:
        data = archive.read("xl/_rels/workbook.xml.rels")
    except KeyError:
        return {}
    root = ElementTree.fromstring(data)
    mapping: Dict[str, str] = {}
    for relationship in root.findall(f"{PKG_REL}Relationship"):
        identifier = relationship.get("Id")
        target = relationship.get("Target")
        if identifier and target:
            mapping[identifier] = target
    return mapping


def _part_path(target: str) -> str:
    """Turn a relationship target into a path inside the zip."""

    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("xl", target))


def _parse_sheets(archive: zipfile.ZipFile, relations: Dict[str, str]) -> List[Sheet]:
    try:
        data = archive.read("xl/workbook.xml")
    except KeyError:
        raise WorkbookError("the file is not an .xlsx workbook: xl/workbook.xml is missing") from None
    root = ElementTree.fromstring(data)
    sheets: List[Sheet] = []
    for index, element in enumerate(root.iter(f"{MAIN}sheet"), start=1):
        name = element.get("name") or f"Sheet{index}"
        relation = element.get(f"{REL}id")
        state = (element.get("state") or "visible").lower()
        target = relations.get(relation or "")
        part = _part_path(target) if target else f"xl/worksheets/sheet{index}.xml"
        sheets.append(Sheet(name=name, part=part, hidden=state != "visible"))
    return sheets


def _cell_value(cell: ElementTree.Element, shared: Sequence[str]) -> str:
    kind = cell.get("t") or "n"
    if kind == "inlineStr":
        return _text_of(cell.find(f"{MAIN}is"))
    value = cell.find(f"{MAIN}v")
    raw = (value.text if value is not None else "") or ""
    if kind == "s":
        try:
            return shared[int(raw)]
        except (ValueError, IndexError):
            return ""
    if kind == "b":
        return "TRUE" if raw.strip() == "1" else "FALSE"
    if kind == "e":
        return raw  # an Excel error such as #N/A, kept as text
    return raw


def read_rows(archive: zipfile.ZipFile, sheet: Sheet, shared: Sequence[str], limit: int = 0) -> List[List[str]]:
    """Read a worksheet into rows of strings, padding the gaps left by empty cells."""

    try:
        data = archive.read(sheet.part)
    except KeyError:
        raise WorkbookError(f"sheet {sheet.name!r} points at a missing part: {sheet.part}") from None
    root = ElementTree.fromstring(data)
    rows: List[List[str]] = []
    for row in root.iter(f"{MAIN}row"):
        if limit and len(rows) >= limit:
            break
        values: Dict[int, str] = {}
        for cell in row.findall(f"{MAIN}c"):
            reference = cell.get("r")
            if not reference:
                continue
            index = column_index(reference)
            values[index] = _cell_value(cell, shared)
        if not values:
            rows.append([])
            continue
        width = max(values) + 1
        rows.append([values.get(index, "") for index in range(width)])
    return rows


def open_workbook(path: str, limit: int = 0) -> Workbook:
    """Open an .xlsx file and read every sheet's rows."""

    try:
        archive = zipfile.ZipFile(path)
    except FileNotFoundError:
        raise WorkbookError(f"{path}: file not found") from None
    except IsADirectoryError:
        raise WorkbookError(f"{path}: is a directory") from None
    except zipfile.BadZipFile:
        raise WorkbookError(f"{path}: not a zip container, so not an .xlsx file") from None
    with archive:
        shared = _parse_shared_strings(archive)
        relations = _relationships(archive)
        sheets = _parse_sheets(archive, relations)
        for sheet in sheets:
            sheet.rows = read_rows(archive, sheet, shared, limit=limit)
    return Workbook(path=path, sheets=sheets, shared_strings=shared)
