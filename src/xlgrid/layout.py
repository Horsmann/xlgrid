"""Worksheet layout and conditional formatting records."""

from copy import deepcopy
from dataclasses import dataclass, field
from math import isfinite
from xml.etree import ElementTree as ET

from .coordinates import position
from .styles import MAIN, _attributes, _child

SHEET_ORDER = (
    "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection "
    "protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells "
    "phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins "
    "pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors "
    "smartTags drawing legacyDrawing legacyDrawingHF picture oleObjects controls "
    "webPublishItems tableParts extLst"
)
_DEFAULT_MARGINS = dict(left=0.7, right=0.7, top=0.75, bottom=0.75, header=0.3, footer=0.3)


def empty_sheet() -> ET.Element:
    root = ET.Element(f"{{{MAIN}}}worksheet")
    ET.SubElement(root, f"{{{MAIN}}}sheetData")
    return root


def sheet_child(root: ET.Element, tag: str) -> ET.Element:
    return _child(root, tag, SHEET_ORDER)


@dataclass(frozen=True)
class ConditionalFormat:
    range: str
    type: str
    priority: int
    formulas: tuple[str, ...]
    operator: str | None
    stop_if_true: bool
    dxf: ET.Element | None
    rule: ET.Element


@dataclass(frozen=True)
class PrintLayout:
    orientation: str | None = None
    paper_size: int | None = None
    fit_to_width: int | None = None
    fit_to_height: int | None = None
    margins: dict[str, float] = field(default_factory=dict)
    print_area: str | None = None
    scale: int | None = None
    fit_to_page: bool = False


def read_print_layout(root: ET.Element, area: str | None) -> PrintLayout:
    page = root.find("{*}pageSetup")
    attrs = page.attrib if page is not None else {}
    margins = root.find("{*}pageMargins")
    fit = root.find("{*}sheetPr/{*}pageSetUpPr")

    def integer(key: str) -> int | None:
        return int(attrs[key]) if key in attrs else None

    return PrintLayout(
        orientation=attrs.get("orientation"), paper_size=integer("paperSize"),
        fit_to_width=integer("fitToWidth"), fit_to_height=integer("fitToHeight"),
        margins={k: float(v) for k, v in margins.items()} if margins is not None else {},
        print_area=area, scale=integer("scale"),
        fit_to_page=fit is not None and fit.get("fitToPage") in ("1", "true"),
    )


def update_page(
    root: ET.Element, orientation: str | None, paper_size: int | None,
    fit_to_width: int | None, fit_to_height: int | None, scale: int | None,
    margins: dict[str, float] | None,
) -> None:
    if orientation not in (None, "portrait", "landscape", "default"):
        raise ValueError("Invalid page orientation")
    fit = fit_to_width is not None or fit_to_height is not None
    if fit and scale is not None:
        raise ValueError("Choose either scale or fit-to-page dimensions")
    for value, minimum, maximum in (
        (paper_size, 1, 65535), (fit_to_width, 0, 32767),
        (fit_to_height, 0, 32767), (scale, 10, 400),
    ):
        if value is not None and (type(value) is not int or not minimum <= value <= maximum):
            raise ValueError(f"Expected an integer between {minimum} and {maximum}")
    if margins:
        for key, size in margins.items():
            if key not in _DEFAULT_MARGINS or not isfinite(size) or size < 0:
                raise ValueError(f"Invalid page margin: {key}={size}")
        node = sheet_child(root, "pageMargins")
        for key, size in _DEFAULT_MARGINS.items():
            node.attrib.setdefault(key, str(size))
        _attributes(node, **margins)
    if fit or scale is not None:
        props = sheet_child(root, "sheetPr")
        _attributes(_child(props, "pageSetUpPr", "tabColor outlinePr pageSetUpPr"), fitToPage=fit)
    if fit or scale is not None or orientation or paper_size:
        setup = sheet_child(root, "pageSetup")
        _attributes(setup, orientation=orientation, paperSize=paper_size, scale=scale,
                    fitToWidth=fit_to_width, fitToHeight=fit_to_height)


def set_width(root: ET.Element, column: str, width: float) -> None:
    if not column.isascii() or not column.isalpha():
        raise ValueError(f"Invalid column: {column}")
    index, _ = position(column.upper() + "1")
    if isinstance(width, bool) or not 0 <= width <= 255:
        raise ValueError("Column width must be between 0 and 255")
    cols = sheet_child(root, "cols")
    tag = cols.tag.removesuffix("cols") + "col"
    target = ET.Element(tag)
    for i, col in enumerate(cols):
        start, end = int(col.attrib["min"]), int(col.attrib["max"])
        if index < start:
            cols.insert(i, target)
            break
        if index <= end:
            # Split the span without losing styles, outline levels or hidden state.
            target.attrib.update(col.attrib)
            span = [target]
            if start < index:
                span.insert(0, ET.Element(tag, col.attrib, max=str(index - 1)))
            if end > index:
                span.append(ET.Element(tag, col.attrib, min=str(index + 1)))
            cols[i:i + 1] = span
            break
    else:
        cols.append(target)
    _attributes(target, min=index, max=index, width=width, customWidth=True)


def set_height(root: ET.Element, row: int, height: float) -> None:
    if type(row) is not int or not 1 <= row <= 1048576:
        raise ValueError(f"Invalid row: {row}")
    if isinstance(height, bool) or not 0 <= height <= 409:
        raise ValueError("Row height must be between 0 and 409")
    data = sheet_child(root, "sheetData")
    tag = data.tag.removesuffix("sheetData") + "row"
    for i, target in enumerate(data):
        number = int(target.attrib["r"])
        if number >= row:
            if number > row:
                target = ET.Element(tag, r=str(row))
                data.insert(i, target)
            break
    else:
        target = ET.SubElement(data, tag, r=str(row))
    _attributes(target, ht=height, customHeight=True)


def export_layout(root: ET.Element) -> ET.Element:
    """Copy layout into a standalone sheet without importing source cell or drawing links."""
    result = ET.Element(root.tag)
    for node in root:
        tag = node.tag.split("}")[-1]
        if tag == "sheetData":
            rows = ET.SubElement(result, node.tag)
            for row in node.findall("{*}row[@ht]"):
                ET.SubElement(rows, row.tag, r=row.attrib["r"], ht=row.attrib["ht"],
                              customHeight=row.get("customHeight", "1"))
        elif tag in ("sheetPr", "sheetFormatPr", "cols", "mergeCells", "conditionalFormatting",
                     "printOptions", "pageMargins", "pageSetup", "headerFooter"):
            copy = deepcopy(node)
            if tag == "pageSetup":
                for key in list(copy.attrib):
                    if key.endswith("}id"):
                        del copy.attrib[key]
            result.append(copy)
    return result
