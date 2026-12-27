"""Serialize in-memory grids and preserve untouched parts of loaded workbooks."""

import os
import posixpath
import stat
from copy import copy
from io import BytesIO
from os import PathLike
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import BinaryIO
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from .charts import write_charts
from .coordinates import absolute_reference, column_name, position
from .layout import export_layout
from .model import ExcelError, Grid, Workbook
from .package import PACKAGE, REL, edit_part, editable_xml, link_part, relationship_path
from .styles import MAIN, _child

_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def _write_content(cell: ET.Element, grid: Grid, address: str, prefix: str) -> None:
    for child in list(cell):
        if child.tag in (prefix + "f", prefix + "v", prefix + "is"):
            cell.remove(child)
    cell.attrib.pop("t", None)
    if address in grid.formulas:
        content = ET.Element(prefix + "f")
        content.text = grid.formulas[address].removeprefix("=")
        if grid._cells and address not in grid._content_changes:
            # A standalone sheet export must retain shared formula references.
            original = grid._cells[address].find("{*}f")
            if original is not None:
                content.attrib.update(original.attrib)
    else:
        value = grid.values[address]
        if isinstance(value, ExcelError):
            cell.set("t", "e")
            content = ET.Element(prefix + "v")
            content.text = value
        elif isinstance(value, str):
            cell.set("t", "inlineStr")
            content = ET.Element(prefix + "is")
            style = grid.styles.get(address)
            if style is not None and style.rich_text is not None:
                content.extend(style.rich_text)
            else:
                text = ET.SubElement(content, prefix + "t")
                text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                text.text = value
        else:
            content = ET.Element(prefix + "v")
            if isinstance(value, bool):
                cell.set("t", "b")
                content.text = "1" if value else "0"
            else:
                content.text = str(value)
    cell.insert(0, content)


def _insert_cells(
    root: ET.Element, cells: dict[str, ET.Element], missing: set[str], prefix: str
) -> None:
    data = root.find(prefix + "sheetData")
    if data is None:
        data = ET.SubElement(root, prefix + "sheetData")
    rows = {int(row.attrib["r"]): row for row in data}
    changed_rows = set()
    for address in missing:
        _, number = position(address)
        if number not in rows:
            rows[number] = ET.Element(prefix + "row", r=str(number))
        cells[address] = ET.SubElement(rows[number], prefix + "c", r=address)
        changed_rows.add(number)
    data[:] = [rows[number] for number in sorted(rows)]
    for number in changed_rows:
        row = rows[number]
        row.attrib.pop("spans", None)
        # Keep row extensions after the cells.
        row[:] = sorted(
            row, key=lambda c: position(c.attrib["r"])[0] if c.tag == prefix + "c" else 16385
        )

    dimension = root.find(prefix + "dimension")
    if dimension is not None:
        left, top = right, bottom = position(next(iter(cells)))
        for address in cells:
            col, row_num = position(address)
            left, top = min(left, col), min(top, row_num)
            right, bottom = max(right, col), max(bottom, row_num)
        first = f"{column_name(left)}{top}"
        last = f"{column_name(right)}{bottom}"
        dimension.set("ref", f"{first}:{last}")


def _write_cache(
    grid: Grid, cells: dict[str, ET.Element], prefix: str,
) -> None:
    for address in grid.formulas:
        cell = cells[address]
        if cell.find(prefix + "f") is None:
            # A loaded text cell beginning with "=" has no formula record yet.
            if address not in grid.cached_values:
                continue
            _write_content(cell, grid, address, prefix)
        previous = cell.find(prefix + "v")
        if previous is not None:
            cell.remove(previous)
        cell.attrib.pop("t", None)
        if address in grid.cached_values:
            value = grid.cached_values[address]
            result = ET.Element(prefix + "v")
            if isinstance(value, ExcelError):
                cell.set("t", "e")
            elif isinstance(value, str):
                cell.set("t", "str")
            elif isinstance(value, bool):
                cell.set("t", "b")
                value = int(value)
            result.text = str(value)
            cell.insert(1, result)


def _write_sheet(grid: Grid, root: ET.Element | None = None) -> ET.Element:
    export = root is None
    if root is None:
        root = export_layout(grid._root)
        cells: dict[str, ET.Element] = {}
        content = grid.values.keys() | grid.formulas.keys()
        styles = {address for address, style in grid.styles.items() if style.xf is not None}
    else:
        assert grid._cells is not None
        cells = grid._cells
        content = grid._content_changes
        styles = grid._style_changes

    prefix = root.tag.removesuffix("worksheet")
    missing = (content | styles) - cells.keys()
    if missing:
        _insert_cells(root, cells, missing, prefix)
    for address in content:
        _write_content(cells[address], grid, address, prefix)
    if grid._cache_changed or (export and grid.cached_values):
        _write_cache(grid, cells, prefix)
    for address in styles:
        cells[address].set("s", str(grid.styles[address].index))
    return root


_BOOK_ORDER = (
    "fileVersion fileSharing workbookPr workbookProtection bookViews sheets functionGroups "
    "externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches "
    "smartTagPr smartTagTypes webPublishing fileRecoveryPr webPublishObjects extLst"
)


def _workbook_settings(book: Workbook, root: ET.Element) -> None:
    prefix = root.tag.removesuffix("workbook")
    for index, sheet in enumerate(root.findall("{*}sheets/{*}sheet")):
        name = sheet.attrib["name"]
        grid = book.sheets.get(name)
        if grid is None or not (grid._area_changed or (not book._source and grid._print_area)):
            continue
        names = _child(root, "definedNames", _BOOK_ORDER)
        for area in names.findall("{*}definedName"):
            if area.get("name") == "_xlnm.Print_Area" and area.get("localSheetId") == str(index):
                names.remove(area)
        if grid._print_area:
            area = ET.SubElement(names, prefix + "definedName", name="_xlnm.Print_Area",
                                 localSheetId=str(index))
            area.text = absolute_reference(name, grid._print_area)
        if not len(names):
            root.remove(names)
    if any(grid._content_changes for grid in book.sheets.values()):
        _child(root, "calcPr", _BOOK_ORDER).set("fullCalcOnLoad", "1")


def _new_parts(book: Workbook) -> dict[str, ET.Element]:
    types = ET.Element("Types", xmlns=PACKAGE + "/content-types")
    ET.SubElement(
        types, "Default", Extension="rels",
        ContentType="application/vnd.openxmlformats-package.relationships+xml",
    )
    ET.SubElement(types, "Default", Extension="xml", ContentType="application/xml")
    ET.SubElement(
        types, "Override", PartName="/xl/workbook.xml", ContentType=_MIME + "sheet.main+xml"
    )
    package = ET.Element("Relationships", xmlns=PACKAGE + "/relationships")
    ET.SubElement(
        package, "Relationship", Id="rId1", Type=REL + "/officeDocument", Target="xl/workbook.xml"
    )
    workbook = ET.Element("workbook", xmlns=MAIN, attrib={"xmlns:r": REL})
    sheets = ET.SubElement(workbook, "sheets")
    rels = ET.Element("Relationships", xmlns=PACKAGE + "/relationships")
    parts = {
        "[Content_Types].xml": types,
        "_rels/.rels": package,
        "xl/workbook.xml": workbook,
        "xl/_rels/workbook.xml.rels": rels,
    }

    if not book.sheets:
        raise ValueError("A workbook requires at least one worksheet")
    table = None
    for index, (name, grid) in enumerate(book.sheets.items(), 1):
        path = f"xl/worksheets/sheet{index}.xml"
        rel_id = link_part(parts, None, "xl/workbook.xml", path, "worksheet",
                           _MIME + "worksheet+xml", _write_sheet(grid))
        write_charts(parts, None, path, name, grid.charts)
        ET.SubElement(sheets, "sheet", name=name, sheetId=str(index), attrib={"r:id": rel_id})
        has_column_styles = grid._root.find("{*}cols/{*}col[@style]") is not None
        if (grid.styles or grid.conditional_formats or has_column_styles) and len(grid._table.root):
            if table is not None and table is not grid._table:
                raise ValueError("Styled sheets must share a workbook style table")
            table = grid._table
    if table is not None:
        link_part(parts, None, "xl/workbook.xml", "xl/styles.xml", "styles",
                  _MIME + "styles+xml", table.root)
    _workbook_settings(book, workbook)
    return parts


def _remove_chain(
    book: Workbook, archive: ZipFile, changes: dict[str, ET.Element],
) -> str | None:
    if not book._chain_path or not any(grid._content_changes for grid in book.sheets.values()):
        return None
    rels = edit_part(changes, archive, relationship_path(book._workbook_path))
    for rel in list(rels):
        if rel.attrib["Type"].endswith("/calcChain"):
            rels.remove(rel)
    types = edit_part(changes, archive, "[Content_Types].xml")
    for item in types.findall("{*}Override"):
        if item.get("PartName") == "/" + book._chain_path:
            types.remove(item)
    return book._chain_path


def _updated_parts(book: Workbook, archive: ZipFile) -> dict[str, ET.Element]:
    changes = {}
    if any(grid._area_changed or grid._content_changes for grid in book.sheets.values()):
        workbook = editable_xml(archive.read(book._workbook_path))
        _workbook_settings(book, workbook)
        changes[book._workbook_path] = workbook
    styles = None
    for name, grid in book.sheets.items():
        if grid._changed:
            path = book._worksheets[name]
            changes[path] = copy(_write_sheet(grid, grid._root))
            write_charts(changes, archive, path, name, grid.charts[grid._loaded_charts:])
        if grid._style_changes or grid._dxf_changed:
            styles = grid._table.root
    if styles is not None:
        if book._styles_path:
            changes[book._styles_path] = styles
        else:
            path = posixpath.join(posixpath.dirname(book._workbook_path), "styles.xml")
            link_part(changes, archive, book._workbook_path, path, "styles",
                      _MIME + "styles+xml", styles)
    return changes


def _xml(root: ET.Element) -> bytes:
    # XML parsers normalize literal carriage returns to newlines.
    return ET.tostring(root, encoding="utf-8").replace(b"\r", b"&#13;")


def _serialize(book: Workbook) -> bytes:
    if book._source and not any(grid._changed for grid in book.sheets.values()):
        return book._source

    buffer = BytesIO()
    with ZipFile(buffer, "w", ZIP_DEFLATED) as output:
        if book._source:
            with ZipFile(BytesIO(book._source)) as archive:
                changes = _updated_parts(book, archive)
                removed = _remove_chain(book, archive, changes)
                output.comment = archive.comment
                for part in archive.infolist():
                    if part.filename == removed:
                        continue
                    root = changes.pop(part.filename, None)
                    data = archive.read(part) if root is None else _xml(root)
                    output.writestr(part, data)
        else:
            changes = _new_parts(book)
        for path, root in changes.items():
            output.writestr(path, _xml(root))
    return buffer.getvalue()


def _save_file(path: Path, data: bytes) -> None:
    # Follow the same target as a direct write, keeping any symlink in place.
    if path.is_symlink():
        path = path.resolve()
    try:
        mode = path.stat().st_mode
    except FileNotFoundError:
        mode = None
    else:
        if stat.S_ISDIR(mode):
            raise IsADirectoryError(path)
        if not stat.S_ISREG(mode):
            raise ValueError(f"Expected a regular file: {path}")
        if not os.access(path, os.W_OK):
            raise PermissionError(path)

    # A sibling temporary directory keeps the replacement on the same filesystem.
    with TemporaryDirectory(dir=path.parent) as folder:
        temp = Path(folder) / "workbook.xlsx"
        temp.write_bytes(data)
        if mode is not None:
            temp.chmod(mode & 0o777)
        os.replace(temp, path)


def save_xlsx(source: Workbook | Grid, destination: str | PathLike[str] | BinaryIO) -> None:
    """Save a workbook or export a grid as Sheet1. File paths are replaced atomically."""
    book = Workbook({"Sheet1": source}) if isinstance(source, Grid) else source
    data = _serialize(book)
    if isinstance(destination, (str, PathLike)):
        _save_file(Path(destination), data)
    else:
        destination.seek(0)
        destination.write(data)
        destination.truncate()
