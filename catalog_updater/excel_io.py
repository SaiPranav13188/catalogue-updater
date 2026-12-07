"""Reading spreadsheets robustly and writing updates without disturbing anything else.

Reading
  * The real format is sniffed from the file bytes, not the extension (the
    supplied files are .xlsx workbooks saved with a .xls extension).
  * Supports .xlsx/.xlsm (any extension), legacy binary .xls and .csv.
  * The header row is found automatically (it need not be row 1) by matching
    the configured column-name aliases, and the best-matching sheet is used.

Writing (Product workbook)
  * Primary engine "xml-patch": only the <c> elements of the cells that change
    are rewritten inside the worksheet XML; every other byte of the workbook
    (styles, hidden rows, filters, column widths, Google-Sheets metadata, other
    sheets) is copied unchanged.  This is the strongest possible guarantee that
    "all other fields are preserved".
  * Fallback engine "openpyxl" for legacy .xls / CSV inputs or for target cells
    that contain formulas.
"""
from __future__ import annotations

import csv
import posixpath
import re
import shutil
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Tuple
from xml.etree import ElementTree as ET

from openpyxl.utils import get_column_letter, column_index_from_string

from .normalize import clean_number, normalise_header

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


class InputError(Exception):
    """A problem with an input file that the user must fix."""


def sniff_format(path: Path) -> str:
    if not path.exists():
        raise InputError(f"File not found: {path}")
    with open(path, "rb") as fh:
        head = fh.read(8)
    if head[:2] == b"PK":
        return "xlsx"
    if head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "xls"
    if path.suffix.lower() in {".csv", ".txt"}:
        return "csv"
    raise InputError(f"Unrecognised spreadsheet format: {path.name}")


@dataclass
class Table:
    path: Path
    fmt: str
    sheet_name: str
    header_row: int                      # 1-based Excel row number of the header
    columns: Dict[str, int]              # logical field -> 1-based column index
    headers: List[str]                   # raw header texts
    rows: List[Tuple[int, List[object]]] # (excel_row_number, values)
    missing_fields: List[str] = field(default_factory=list)

    def get(self, values: List[object], fld: str):
        idx = self.columns.get(fld)
        if idx is None or idx - 1 >= len(values):
            return None
        return values[idx - 1]


# --------------------------------------------------------------------------- #
# Reading
# --------------------------------------------------------------------------- #
def _load_grids(path: Path, fmt: str) -> List[Tuple[str, List[List[object]]]]:
    if fmt == "xlsx":
        import openpyxl
        import warnings

        with warnings.catch_warnings():
            warnings.simplefilter("ignore")  # 'Unknown extension' noise from Google Sheets files
            with open(path, "rb") as fh:
                wb = openpyxl.load_workbook(fh, data_only=True)  # cached formula results
        return [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    if fmt == "xls":
        import xlrd

        book = xlrd.open_workbook(str(path))
        return [
            (sh.name, [sh.row_values(r) for r in range(sh.nrows)]) for sh in book.sheets()
        ]
    with open(path, newline="", encoding="utf-8-sig") as fh:
        sample = fh.read(4096)
        fh.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        return [(path.stem, [list(r) for r in csv.reader(fh, dialect)])]


def _match_header(cells: List[object], aliases: Dict[str, List[str]]) -> Dict[str, int]:
    norm = [normalise_header(c) for c in cells]
    found: Dict[str, int] = {}
    used = set()
    # Exact alias matches first (in alias priority order), then 'starts with'.
    for mode in ("exact", "prefix"):
        for fld, names in aliases.items():
            if fld in found:
                continue
            for name in names:
                target = normalise_header(name)
                for i, h in enumerate(norm):
                    if i in used or not h:
                        continue
                    if (mode == "exact" and h == target) or (
                        mode == "prefix" and len(target) >= 4 and h.startswith(target)
                    ):
                        found[fld] = i + 1
                        used.add(i)
                        break
                if fld in found:
                    break
    return found


def read_table(path: Path, aliases: Dict[str, List[str]], required: List[str], label: str) -> Table:
    fmt = sniff_format(path)
    best = None
    for sheet_name, grid in _load_grids(path, fmt):
        for r_idx, cells in enumerate(grid[:25]):
            cols = _match_header(cells, aliases)
            score = (sum(f in cols for f in required), len(cols))
            if best is None or score > best[0]:
                best = (score, sheet_name, r_idx, cols, grid)
    if best is None or best[0][0] == 0:
        raise InputError(f"{label}: could not find a header row with the expected columns in {path.name}")
    _, sheet_name, r_idx, cols, grid = best
    missing = [f for f in required if f not in cols]
    if missing:
        raise InputError(
            f"{label}: required column(s) {missing} not found in sheet '{sheet_name}' of {path.name}. "
            f"Add the header name to the column aliases in the config file."
        )
    headers = ["" if c is None else str(c) for c in grid[r_idx]]
    rows = []
    for offset, values in enumerate(grid[r_idx + 1 :], start=r_idx + 2):
        if all(v is None or str(v).strip() == "" for v in values):
            continue
        rows.append((offset, list(values)))
    return Table(path, fmt, sheet_name, r_idx + 1, cols, headers, rows,
                 [f for f in aliases if f not in cols])


# --------------------------------------------------------------------------- #
# Writing
# --------------------------------------------------------------------------- #
CellUpdates = Dict[Tuple[int, int], float]  # (excel_row, col_index) -> new value


def write_updates(table: Table, updates: CellUpdates, out_path: Path) -> str:
    """Write `updates` into a copy of the table's workbook. Returns the engine used."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if table.fmt == "xlsx":
        try:
            _xml_patch(table.path, table.sheet_name, updates, out_path)
            return "xml-patch"
        except _PatchUnsupported:
            _openpyxl_patch(table.path, table.sheet_name, updates, out_path)
            return "openpyxl"
    if table.fmt == "csv":
        _csv_patch(table, updates, out_path)
        return "csv"
    _legacy_xls_to_xlsx(table, updates, out_path)
    return "xls->xlsx"


class _PatchUnsupported(Exception):
    pass


def _sheet_xml_path(zf: zipfile.ZipFile, sheet_name: str) -> str:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rid = None
    for sh in wb.iter(f"{{{NS_MAIN}}}sheet"):
        if sh.get("name") == sheet_name:
            rid = sh.get(f"{{{NS_REL}}}id")
    if rid is None:
        raise _PatchUnsupported("sheet not found")
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    for rel in rels.iter(f"{{{NS_PKG_REL}}}Relationship"):
        if rel.get("Id") == rid:
            target = rel.get("Target")
            if target.startswith("/"):
                return target.lstrip("/")
            return posixpath.normpath(posixpath.join("xl", target))
    raise _PatchUnsupported("sheet relationship not found")


def _fmt_number(value: float) -> str:
    v = clean_number(value)
    return repr(v) if isinstance(v, float) else str(v)


def _patch_sheet_xml(xml: str, updates: CellUpdates) -> str:
    for (row, col), value in sorted(updates.items()):
        ref = f"{get_column_letter(col)}{row}"
        cell_re = re.compile(r'<c\b(?=[^>]*\br="%s")([^>]*?)(/>|>(.*?)</c>)' % ref, re.S)
        m = cell_re.search(xml)
        if m:
            attrs, inner = m.group(1), m.group(3) or ""
            if "<f" in inner:
                raise _PatchUnsupported(f"{ref} contains a formula")
            attrs = re.sub(r'\s+t="[^"]*"', "", attrs)  # value becomes a plain number
            new_cell = f"<c{attrs}><v>{_fmt_number(value)}</v></c>"
            xml = xml[: m.start()] + new_cell + xml[m.end():]
            continue
        # Cell absent (empty in the source): insert it in column order.
        row_re = re.compile(r'(<row\b[^>]*\br="%d"[^>]*?)(/>|>(.*?)</row>)' % row, re.S)
        rm = row_re.search(xml)
        if not rm:
            raise _PatchUnsupported(f"row {row} not present")
        new_cell = f'<c r="{ref}"><v>{_fmt_number(value)}</v></c>'
        if rm.group(2) == "/>":
            replacement = f"{rm.group(1)}>{new_cell}</row>"
        else:
            body = rm.group(3)
            pos = len(body)
            for cm in re.finditer(r'<c\b[^>]*\br="([A-Z]+)\d+"', body):
                if column_index_from_string(cm.group(1)) > col:
                    pos = cm.start()
                    break
            replacement = f"{rm.group(1)}>{body[:pos]}{new_cell}{body[pos:]}</row>"
        xml = xml[: rm.start()] + replacement + xml[rm.end():]
    return xml


def _xml_patch(src: Path, sheet_name: str, updates: CellUpdates, out_path: Path) -> None:
    with zipfile.ZipFile(src) as zin:
        sheet_path = _sheet_xml_path(zin, sheet_name)
        xml = zin.read(sheet_path).decode("utf-8")
        patched = _patch_sheet_xml(xml, updates).encode("utf-8")
        tmp = out_path.with_suffix(out_path.suffix + ".tmp")
        with zipfile.ZipFile(tmp, "w") as zout:
            for info in zin.infolist():
                data = patched if info.filename == sheet_path else zin.read(info.filename)
                zout.writestr(info, data)
    shutil.move(str(tmp), str(out_path))


def _openpyxl_patch(src: Path, sheet_name: str, updates: CellUpdates, out_path: Path) -> None:
    import openpyxl
    import warnings

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        with open(src, "rb") as fh:
            wb = openpyxl.load_workbook(fh)
    ws = wb[sheet_name]
    for (row, col), value in updates.items():
        ws.cell(row=row, column=col).value = clean_number(value)
    wb.save(out_path)


def _csv_patch(table: Table, updates: CellUpdates, out_path: Path) -> None:
    with open(table.path, newline="", encoding="utf-8-sig") as fh:
        grid = [list(r) for r in csv.reader(fh)]
    for (row, col), value in updates.items():
        while len(grid[row - 1]) < col:
            grid[row - 1].append("")
        grid[row - 1][col - 1] = _fmt_number(value)
    with open(out_path, "w", newline="", encoding="utf-8") as fh:
        csv.writer(fh).writerows(grid)


def _legacy_xls_to_xlsx(table: Table, updates: CellUpdates, out_path: Path) -> None:
    import openpyxl
    import xlrd

    book = xlrd.open_workbook(str(table.path))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sh in book.sheets():
        ws = wb.create_sheet(sh.name)
        for r in range(sh.nrows):
            for c, v in enumerate(sh.row_values(r), start=1):
                if v != "":
                    ws.cell(row=r + 1, column=c, value=v)
    ws = wb[table.sheet_name]
    for (row, col), value in updates.items():
        ws.cell(row=row, column=col).value = clean_number(value)
    wb.save(out_path)
