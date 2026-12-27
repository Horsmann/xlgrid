"""Cell formatting options and shared SpreadsheetML style records."""

import re
from copy import deepcopy
from dataclasses import dataclass, replace
from xml.etree import ElementTree as ET

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


@dataclass
class Style:
    """Direct cell formatting and the XML records it references."""

    index: int = 0
    xf: ET.Element | None = None
    base_xf: ET.Element | None = None
    number_format: str | None = None
    font: ET.Element | None = None
    fill: ET.Element | None = None
    border: ET.Element | None = None
    rich_text: ET.Element | None = None


@dataclass(frozen=True)
class Font:
    name: str | None = None
    size: float | None = None
    color: str | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: str | None = None
    strike: bool | None = None
    script: str | None = None
    outline: bool | None = None
    shadow: bool | None = None


@dataclass(frozen=True)
class Fill:
    color: str | None = None
    pattern: str = "solid"
    background: str | None = None


@dataclass(frozen=True)
class Border:
    style: str = "thin"
    color: str | None = None

    def validate(self) -> None:
        _choice(
            self.style,
            "none thin medium dashed dotted thick double hair mediumDashed "
            "dashDot mediumDashDot dashDotDot mediumDashDotDot slantDashDot",
        )
        if self.color is not None:
            _rgb(self.color)


@dataclass(frozen=True)
class Alignment:
    horizontal: str | None = None
    vertical: str | None = None
    wrap_text: bool | None = None
    shrink_to_fit: bool | None = None
    rotation: int | None = None
    indent: int | None = None
    reading_order: int | None = None
    justify_last_line: bool | None = None


def _rgb(value: str) -> str:
    digits = value.removeprefix("#").upper()
    if not re.fullmatch("[0-9A-F]{6}([0-9A-F]{2})?", digits):
        raise ValueError(f"Invalid RGB or ARGB color: {value}")
    return "FF" + digits if len(digits) == 6 else digits


def _choice(value: str | None, allowed: str) -> None:
    if value is not None and value not in allowed.split():
        raise ValueError(f"Expected one of {allowed}, got {value!r}")


def _attributes(element: ET.Element, **options: str | float | None) -> None:
    for key, value in options.items():
        if value is not None:
            element.set(key, str(int(value)) if isinstance(value, bool) else str(value))


def _child(parent: ET.Element, name: str, order: str = "") -> ET.Element:
    child = parent.find("{*}" + name)
    if child is not None:
        return child
    prefix, separator, _ = parent.tag.rpartition("}")
    child = ET.Element(prefix + separator + name)
    if order:
        tags = order.split()
        later = tags[tags.index(name) + 1:]
        for i, sibling in enumerate(parent):
            if sibling.tag.split("}")[-1] in later:
                parent.insert(i, child)
                return child
    parent.append(child)
    return child


def _font(element: ET.Element, options: Font) -> None:
    _choice(options.underline, "none single double singleAccounting doubleAccounting")
    _choice(options.script, "baseline superscript subscript")
    if options.size is not None and not 1 <= options.size <= 409:
        raise ValueError("Font size must be between 1 and 409")
    if options.name is not None:
        scheme = element.find("{*}scheme")
        if scheme is not None:
            element.remove(scheme)
    for name, value in (
        ("name", options.name), ("sz", options.size), ("b", options.bold),
        ("i", options.italic), ("u", options.underline), ("strike", options.strike),
        ("vertAlign", options.script), ("outline", options.outline), ("shadow", options.shadow),
    ):
        if value is not None:
            _attributes(_child(element, name), val=value)
    if options.color is not None:
        _child(element, "color").attrib = {"rgb": _rgb(options.color)}


def _fill(element: ET.Element, options: Fill) -> None:
    _choice(
        options.pattern,
        "none solid mediumGray darkGray lightGray darkHorizontal "
        "darkVertical darkDown darkUp darkGrid darkTrellis lightHorizontal lightVertical "
        "lightDown lightUp lightGrid lightTrellis gray125 gray0625",
    )
    pattern = _child(element, "patternFill")
    pattern.set("patternType", options.pattern)
    if options.color is not None:
        _child(pattern, "fgColor").set("rgb", _rgb(options.color))
    if options.background is not None:
        _child(pattern, "bgColor").set("rgb", _rgb(options.background))


def _border(element: ET.Element, sides: dict[str, Border | None]) -> None:
    # XLSX stores both diagonal directions on a single line record.
    for direction in ("diagonalUp", "diagonalDown"):
        diagonal = sides.pop(direction)
        if diagonal is not None:
            element.set(direction, "0" if diagonal.style == "none" else "1")
            if diagonal.style != "none":
                if "diagonal" in sides and sides["diagonal"] != diagonal:
                    raise ValueError("Both diagonals must use the same border")
                sides["diagonal"] = diagonal
    for name, edge in sides.items():
        if edge is None:
            continue
        line = _child(element, name, "left right top bottom diagonal vertical horizontal")
        line.clear()
        line.set("style", edge.style)
        if edge.color is not None:
            _child(line, "color").set("rgb", _rgb(edge.color))


def _alignment(element: ET.Element, options: Alignment) -> None:
    _choice(
        options.horizontal, "general left center right fill justify centerContinuous distributed"
    )
    _choice(options.vertical, "top center bottom justify distributed")
    rotation = options.rotation
    if rotation is not None:
        if rotation != 255 and not -90 <= rotation <= 90:
            raise ValueError("Rotation must be between -90 and 90 or 255 for stacked text")
        if rotation < 0:
            rotation = 90 - rotation
    if options.indent is not None and not 0 <= options.indent <= 250:
        raise ValueError("Indent must be between 0 and 250")
    if options.reading_order not in (None, 0, 1, 2):
        raise ValueError("Reading order must be 0, 1 or 2")
    if options.wrap_text and options.shrink_to_fit:
        raise ValueError("Wrapping and shrinking text are mutually exclusive")
    if options.shrink_to_fit:
        element.set("wrapText", "0")
    if options.wrap_text:
        element.attrib.pop("shrinkToFit", None)
    _attributes(
        element, horizontal=options.horizontal, vertical=options.vertical,
        wrapText=options.wrap_text, shrinkToFit=options.shrink_to_fit,
        textRotation=rotation, indent=options.indent, readingOrder=options.reading_order,
        justifyLastLine=options.justify_last_line,
    )


_TABLE_ORDER = (
    "numFmts fonts fills borders cellStyleXfs cellXfs cellStyles dxfs tableStyles colors extLst"
)
_XF_ORDER = "alignment protection extLst"


class StyleTable:
    @classmethod
    def empty(cls) -> "StyleTable":
        root = ET.Element(f"{{{MAIN}}}styleSheet")
        return cls(root, Style())

    def __init__(self, root: ET.Element, default: Style) -> None:
        self.root = root
        self.default = default
        self.prefix = root.tag.removesuffix("styleSheet")
        self._added: dict[bytes, int] = {}

    def _ensure_defaults(self) -> None:
        if not len(self.root):
            bases = ET.SubElement(self.root, self.prefix + "cellStyleXfs", count="1")
            ET.SubElement(
                bases, self.prefix + "xf", fontId="0", fillId="0", borderId="0", numFmtId="0"
            )
            names = ET.SubElement(self.root, self.prefix + "cellStyles", count="1")
            ET.SubElement(names, self.prefix + "cellStyle", name="Normal", xfId="0", builtinId="0")

        # Without a record at index zero an edit could also change unstyled cells.
        for table_name, name in (
            ("fonts", "font"), ("fills", "fill"), ("borders", "border"), ("cellXfs", "xf")
        ):
            table = _child(self.root, table_name, _TABLE_ORDER)
            if len(table):
                continue
            default = ET.SubElement(table, self.prefix + name)
            if name == "fill":
                _fill(default, Fill(pattern="none"))
                _fill(ET.SubElement(table, self.prefix + name), Fill(pattern="gray125"))
            table.set("count", str(len(table)))

    def _record(self, table_name: str, record: ET.Element) -> int:
        key = ET.tostring(record)
        if key not in self._added:
            table = _child(self.root, table_name, _TABLE_ORDER)
            self._added[key] = len(table)
            table.append(record)
            table.set("count", str(len(table)))
        return self._added[key]

    def differential(self, font: Font | None, fill: Fill | None) -> int:
        if font is None and fill is None:
            raise ValueError("Conditional formatting requires a font or fill")
        record = ET.Element(self.prefix + "dxf")
        if font is not None:
            _font(_child(record, "font"), font)
        if fill is not None:
            # Excel uses the background color for solid differential fills.
            if fill.pattern == "solid" and fill.background is None:
                fill = replace(fill, background=fill.color)
            _fill(_child(record, "fill"), fill)
        self._ensure_defaults()
        return self._record("dxfs", record)

    def _number_format(self, code: str) -> str:
        table = _child(self.root, "numFmts", _TABLE_ORDER)
        next_id = 164
        for item in table:
            if item.get("formatCode") == code:
                return item.attrib["numFmtId"]
            next_id = max(next_id, int(item.attrib["numFmtId"]) + 1)
        ET.SubElement(table, self.prefix + "numFmt", numFmtId=str(next_id), formatCode=code)
        table.set("count", str(len(table)))
        return str(next_id)

    def _copy(self, element: ET.Element | None, name: str) -> ET.Element:
        return deepcopy(element) if element is not None else ET.Element(self.prefix + name)

    def edit(
        self,
        original: Style,
        *,
        font: Font | None = None,
        fill: Fill | None = None,
        sides: dict[str, Border | None] | None = None,
        alignment: Alignment | None = None,
        number_format: str | None = None,
        locked: bool | None = None,
        hidden: bool | None = None,
        quote_prefix: bool | None = None,
    ) -> Style:
        xf = self._copy(original.xf, "xf")
        style = replace(original, xf=xf)
        _attributes(xf, quotePrefix=quote_prefix)
        if alignment is not None:
            _alignment(_child(xf, "alignment", _XF_ORDER), alignment)
            xf.set("applyAlignment", "1")
        if locked is not None or hidden is not None:
            _attributes(_child(xf, "protection", _XF_ORDER), locked=locked, hidden=hidden)
            xf.set("applyProtection", "1")

        if font is not None:
            source = original.font
            if source is None:
                source = self.root.find("{*}fonts/{*}font")
            style.font = self._copy(source, "font")
            _font(style.font, font)
        if fill is not None:
            style.fill = ET.Element(self.prefix + "fill")
            _fill(style.fill, fill)
        if sides and any(sides.values()):
            style.border = self._copy(original.border, "border")
            _border(style.border, sides)

        if not self._added:
            self._ensure_defaults()
        for name, record, previous in (
            ("font", style.font, original.font),
            ("fill", style.fill, original.fill),
            ("border", style.border, original.border),
        ):
            if record is not None and record is not previous:
                xf.set(name + "Id", str(self._record(name + "s", record)))
                xf.set("apply" + name.title(), "1")
        if number_format is not None:
            style.number_format = number_format
            xf.set("numFmtId", self._number_format(number_format))
            xf.set("applyNumberFormat", "1")
        style.index = self._record("cellXfs", xf)
        return style
