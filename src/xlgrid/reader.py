from dataclasses import replace
from io import BytesIO
from os import PathLike
from pathlib import Path
from typing import BinaryIO, TypeVar
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from .charts import read_charts
from .coordinates import column_name, position
from .model import ExcelError, Grid, Value, Workbook
from .package import editable_xml, relationships_for
from .styles import Style, StyleTable

T = TypeVar("T")


def _lookup(table: list[T], index: int, kind: str) -> T:
    if not 0 <= index < len(table):
        raise ValueError(f"Invalid {kind} index: {index}")
    return table[index]


def _styles(root: ET.Element) -> list[Style]:
    formats = {
        item.attrib["numFmtId"]: item.attrib["formatCode"]
        for item in root.findall("{*}numFmts/{*}numFmt")
    }
    fonts = root.findall("{*}fonts/{*}font")
    fills = root.findall("{*}fills/{*}fill")
    borders = root.findall("{*}borders/{*}border")
    bases = root.findall("{*}cellStyleXfs/{*}xf")

    def record(xf: ET.Element, key: str, table: list[ET.Element]) -> ET.Element | None:
        if key not in xf.attrib:
            return None
        return _lookup(table, int(xf.attrib[key]), key)

    return [
        Style(
            index=index,
            xf=xf,
            base_xf=record(xf, "xfId", bases),
            number_format=formats.get(xf.get("numFmtId", "0")),
            font=record(xf, "fontId", fonts),
            fill=record(xf, "fillId", fills),
            border=record(xf, "borderId", borders),
        )
        for index, xf in enumerate(root.findall("{*}cellXfs/{*}xf"))
    ]


def _text(item: ET.Element) -> tuple[str, ET.Element | None]:
    runs = item.findall("{*}r/{*}t")
    if runs:
        return "".join(run.text or "" for run in runs), item
    return item.findtext("{*}t", default=""), None


def _value(
    cell: ET.Element, strings: list[tuple[str, ET.Element | None]]
) -> tuple[Value | None, ET.Element | None]:
    kind = cell.get("t", "n")
    if kind == "inlineStr":
        inline = cell.find("{*}is")
        return _text(inline) if inline is not None else (None, None)

    raw = cell.findtext("{*}v")
    if raw is None or (not raw and kind != "str"):
        return None, None
    if kind == "s":
        return _lookup(strings, int(raw), "shared string")
    if kind == "b":
        if raw not in ("0", "1", "false", "true"):
            raise ValueError(f"Invalid boolean: {raw}")
        return raw in ("1", "true"), None
    if kind == "n":
        return (int(raw) if raw.lstrip("+-").isdigit() else float(raw)), None
    if kind == "e":
        return ExcelError(raw), None
    if kind in ("str", "d"):
        return raw, None
    raise ValueError(f"Unknown cell type: {kind}")


def _sheet(
    root: ET.Element,
    strings: list[tuple[str, ET.Element | None]],
    styles: list[Style],
    table: StyleTable,
) -> Grid:
    cells: dict[str, ET.Element] = {}
    grid = Grid(_table=table, _cells=cells, _root=root)
    row_number = 0
    for row in root.findall("{*}sheetData/{*}row"):
        row_number = int(row.get("r", row_number + 1))
        row.set("r", str(row_number))
        column = 0
        for cell in row.findall("{*}c"):
            address = cell.get("r")
            if address is None:
                column += 1
                address = f"{column_name(column)}{row_number}"
                cell.set("r", address)
            else:
                column, _ = position(address)

            cells[address] = cell
            style = _lookup(styles, int(cell.get("s", "0")), "style")
            rich_text = None
            formula = cell.findtext("{*}f")
            if formula is not None:
                # XLSX normally omits the leading "=" and stores a separate cached value.
                if formula and not formula.startswith("="):
                    formula = "=" + formula
                grid._formulas[address] = formula
                try:
                    cached, _ = _value(cell, strings)
                except ValueError:
                    # An invalid cache does not invalidate the actual formula.
                    cached = None
                if cached is not None:
                    grid._cached_values[address] = cached
            else:
                value, rich_text = _value(cell, strings)
                quoted = style.xf is not None and style.xf.get("quotePrefix") in ("1", "true")
                if isinstance(value, str) and value.startswith("=") and not quoted:
                    grid._formulas[address] = value
                elif value is not None:
                    grid._values[address] = value

            if "s" in cell.attrib or rich_text is not None:
                grid._styles[address] = (
                    replace(style, rich_text=rich_text) if rich_text is not None else style
                )
    return grid


def read_xlsx(source: str | PathLike[str] | BinaryIO) -> Workbook:
    """Read an XLSX file or seekable binary stream into sparse worksheet grids."""
    if isinstance(source, (str, PathLike)):
        data = Path(source).read_bytes()
    else:
        source.seek(0)
        data = source.read()
    with ZipFile(BytesIO(data)) as archive:
        workbook_path = "xl/workbook.xml"
        if "_rels/.rels" in archive.namelist():
            for kind, path in relationships_for(archive, "").values():
                if kind == "officeDocument":
                    workbook_path = path
                    break
        workbook = ET.fromstring(archive.read(workbook_path))
        relationships = relationships_for(archive, workbook_path)
        sheets = {}
        worksheets = {}
        styles_path = chain_path = None
        style_root = ET.Element(workbook.tag.removesuffix("workbook") + "styleSheet")
        strings = []
        for kind, path in relationships.values():
            if kind == "sharedStrings":
                root = ET.fromstring(archive.read(path))
                strings = [_text(item) for item in root.findall("{*}si")]
            elif kind == "calcChain":
                chain_path = path
            elif kind == "styles":
                styles_path = path
                style_root = editable_xml(archive.read(path))

        styles = _styles(style_root) or [Style()]
        table = StyleTable(style_root, styles[0])
        areas = {
            int(node.attrib["localSheetId"]): node.text
            for node in workbook.findall("{*}definedNames/{*}definedName[@localSheetId]")
            if node.get("name") == "_xlnm.Print_Area" and node.text
        }
        for index, sheet in enumerate(workbook.findall("{*}sheets/{*}sheet")):
            rel_id = next(key for name, key in sheet.items() if name.endswith("}id"))
            kind, path = relationships[rel_id]
            if kind == "worksheet":
                name = sheet.attrib["name"]
                root = editable_xml(archive.read(path))
                worksheets[name] = path
                grid = _sheet(root, strings, styles, table)
                grid.charts = read_charts(archive, path, root, name)
                grid._loaded_charts = len(grid.charts)
                if index in areas:
                    grid._print_area = areas[index].rsplit("!", 1)[-1].replace("$", "")
                sheets[name] = grid
        return Workbook(
            sheets, _source=data, _workbook_path=workbook_path, _styles_path=styles_path,
            _worksheets=worksheets, _chain_path=chain_path,
        )
