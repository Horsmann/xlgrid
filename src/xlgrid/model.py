import math
import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field, replace
from os import PathLike
from types import MappingProxyType
from typing import BinaryIO
from xml.etree import ElementTree as ET

import xlast

from . import layout
from .charts import Chart
from .coordinates import CellRange, column_name, position
from .styles import Alignment, Border, Fill, Font, Style, StyleTable

Value = int | float | str | bool
Rows = Sequence[Sequence[Value | None]]
_INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


class ExcelError(str):
    """An Excel error token, distinct from a text cell with the same contents."""


def _validate_value(value: Value) -> None:
    if not isinstance(value, (int, float, str)):
        raise TypeError("Expected a number, string or boolean")
    if isinstance(value, float) and not math.isfinite(value):
        raise ValueError("Cell numbers must be finite")
    if isinstance(value, str) and _INVALID_XML.search(value):
        raise ValueError("Invalid XML character in cell text")


def _validated_formula(address: str, formula: str) -> str:
    if not isinstance(formula, str):
        raise TypeError("Expected a formula string")
    expression = formula.removeprefix("=")
    if not expression.strip():
        raise ValueError("Formula cannot be empty")
    if _INVALID_XML.search(expression):
        raise ValueError("Invalid XML character in formula")
    formula = "=" + expression
    result = xlast.check(formula)
    if not result.valid:
        location = f" at position {result.position}" if result.position is not None else ""
        raise ValueError(f"Invalid formula for {address}{location}. {result.message}")
    return formula


@dataclass(init=False)
class Grid:
    """A worksheet with live, read-only cell layers and tracked edits."""

    _values: dict[str, Value]
    _formulas: dict[str, str]
    _styles: dict[str, Style]
    _cached_values: dict[str, Value]
    charts: list[Chart]
    _print_area: str | None = field(default=None, repr=False)

    def __init__(
        self, values: Mapping[str, Value] | None = None, formulas: Mapping[str, str] | None = None,
        styles: Mapping[str, Style] | None = None, cached_values: Mapping[str, Value] | None = None,
        charts: list[Chart] | None = None, *, _table: StyleTable | None = None,
        _cells: dict[str, ET.Element] | None = None, _root: ET.Element | None = None,
    ) -> None:
        self._values = dict(values or {})
        self._formulas = dict(formulas or {})
        self._styles = dict(styles or {})
        self._cached_values = dict(cached_values or {})
        self.charts = charts if charts is not None else []
        self._loaded_charts = 0
        self._peers: dict[str, Grid] = {}
        self._table = _table if _table is not None else StyleTable.empty()
        self._cells = _cells
        self._root = _root if _root is not None else layout.empty_sheet()
        self._content_changes: set[str] = set()
        self._style_changes: set[str] = set()
        self._cache_changed = False
        self._layout_changed = False
        self._area_changed = False
        self._dxf_changed = False

    @property
    def values(self) -> Mapping[str, Value]:
        return MappingProxyType(self._values)

    @property
    def formulas(self) -> Mapping[str, str]:
        return MappingProxyType(self._formulas)

    @property
    def styles(self) -> Mapping[str, Style]:
        return MappingProxyType(self._styles)

    @property
    def cached_values(self) -> Mapping[str, Value]:
        return MappingProxyType(self._cached_values)

    def add_chart(
        self, kind: str, values: str, *, anchor: str, categories: str | None = None,
        title: str | None = None,
    ) -> None:
        """Plot one series per column of the selected rectangle."""
        if title is not None and _INVALID_XML.search(title):
            raise ValueError("Invalid XML character in chart title")
        self.charts.append(Chart.create(kind, values, anchor, categories, title))
        self._layout_changed = True

    @property
    def merged_cells(self) -> list[str]:
        return [r.attrib["ref"] for r in self._root.findall("{*}mergeCells/{*}mergeCell")]

    def merge_cells(self, address: str) -> None:
        """Merge a rectangle without discarding existing cell contents."""
        area = CellRange.parse(address)
        if area.left == area.right and area.top == area.bottom:
            raise ValueError("A merge requires at least two cells")
        if any(area.intersects(CellRange.parse(ref)) for ref in self.merged_cells):
            raise ValueError(f"Overlapping merge: {address}")
        for cell in self._values.keys() | self._formulas.keys():
            col, row = position(cell)
            if (area.left <= col <= area.right and area.top <= row <= area.bottom
                    and (col, row) != (area.left, area.top)):
                raise ValueError(f"Merge would hide content at {cell}")
        merges = layout.sheet_child(self._root, "mergeCells")
        ET.SubElement(merges, merges.tag.removesuffix("s"), ref=address.upper())
        merges.set("count", str(len(merges)))
        self._layout_changed = True

    def unmerge_cells(self, address: str) -> None:
        CellRange.parse(address)
        merges = self._root.find("{*}mergeCells")
        if merges is not None:
            for merge in merges:
                if merge.get("ref") == address.upper():
                    merges.remove(merge)
                    if len(merges):
                        merges.set("count", str(len(merges)))
                    else:
                        self._root.remove(merges)
                    self._layout_changed = True
                    return
        raise ValueError(f"No merged range: {address}")

    def _check_writable(self, area: CellRange, rows: Rows | None = None) -> None:
        for ref in self.merged_cells:
            merged = CellRange.parse(ref)
            if not area.intersects(merged):
                continue
            overlap = CellRange(
                max(area.left, merged.left), max(area.top, merged.top),
                min(area.right, merged.right), min(area.bottom, merged.bottom),
            )
            if overlap.right == merged.left and overlap.bottom == merged.top:
                continue
            if rows is None or any(
                rows[row - area.top][col - area.left] is not None
                for _, col, row in overlap.cells()
                if col != merged.left or row != merged.top
            ):
                raise ValueError(f"Only the top-left cell of {ref} can store content")

    @property
    def column_widths(self) -> dict[str, float]:
        return {
            column_name(i): float(col.attrib["width"])
            for col in self._root.findall("{*}cols/{*}col[@width]")
            for i in range(int(col.attrib["min"]), min(int(col.attrib["max"]), 16384) + 1)
        }

    def set_column_width(self, column: str, width: float) -> None:
        layout.set_width(self._root, column, width)
        self._layout_changed = True

    @property
    def row_heights(self) -> dict[int, float]:
        return {int(row.attrib["r"]): float(row.attrib["ht"])
                for row in self._root.findall("{*}sheetData/{*}row[@ht]")}

    def set_row_height(self, row: int, height: float) -> None:
        layout.set_height(self._root, row, height)
        self._layout_changed = True

    @property
    def print_layout(self) -> layout.PrintLayout:
        return layout.read_print_layout(self._root, self._print_area)

    def set_print_layout(
        self, *, orientation: str | None = None, paper_size: int | None = None,
        fit_to_width: int | None = None, fit_to_height: int | None = None,
        scale: int | None = None, margins: dict[str, float] | None = None,
        print_area: str | None = None,
    ) -> None:
        if print_area:
            CellRange.parse(print_area)
        layout.update_page(self._root, orientation, paper_size, fit_to_width, fit_to_height,
                           scale, margins)
        if print_area is not None:
            self._print_area = print_area.upper() or None
            self._area_changed = True
        self._layout_changed = True

    @property
    def conditional_formats(self) -> list[layout.ConditionalFormat]:
        dxfs = self._table.root.findall("{*}dxfs/{*}dxf")
        return [
            layout.ConditionalFormat(
                group.attrib["sqref"], rule.attrib["type"], int(rule.get("priority", "0")),
                tuple(f.text or "" for f in rule.findall("{*}formula")), rule.get("operator"),
                rule.get("stopIfTrue") in ("1", "true"),
                dxfs[int(rule.attrib["dxfId"])] if "dxfId" in rule.attrib else None, rule,
            )
            for group in self._root.findall("{*}conditionalFormatting")
            for rule in group.findall("{*}cfRule")
        ]

    def add_conditional_format(
        self, address: str, formula: str, *, operator: str | None = None,
        font: Font | None = None, fill: Fill | None = None, stop_if_true: bool = False,
    ) -> None:
        CellRange.parse(address)
        if operator not in (None, "equal", "notEqual", "lessThan", "lessThanOrEqual",
                            "greaterThan", "greaterThanOrEqual"):
            raise ValueError(f"Invalid conditional operator: {operator}")
        expression = _validated_formula(address, formula)[1:]
        priority = max((rule.priority for rule in self.conditional_formats), default=0) + 1
        index = self._table.differential(font, fill)
        prefix = self._root.tag.removesuffix("worksheet")
        groups = self._root.findall(prefix + "conditionalFormatting")
        if groups:
            group = ET.Element(prefix + "conditionalFormatting")
            self._root.insert(list(self._root).index(groups[-1]) + 1, group)
        else:
            group = layout.sheet_child(self._root, "conditionalFormatting")
        group.set("sqref", address.upper())
        rule = ET.SubElement(group, prefix + "cfRule", dxfId=str(index), priority=str(priority),
                             type="cellIs" if operator else "expression")
        if operator:
            rule.set("operator", operator)
        if stop_if_true:
            rule.set("stopIfTrue", "1")
        ET.SubElement(rule, prefix + "formula").text = expression
        self._layout_changed = self._dxf_changed = True

    def clear_conditional_formats(self) -> None:
        for group in self._root.findall("{*}conditionalFormatting"):
            self._root.remove(group)
            self._layout_changed = True

    def _invalidate_cache(self) -> None:
        for grid in self._peers.values() if self._peers else (self,):
            if grid._cached_values:
                grid._cached_values.clear()
                grid._cache_changed = True

    @property
    def _changed(self) -> bool:
        return bool(self._content_changes or self._style_changes
                    or self._layout_changed or self._cache_changed)

    def _replace_content(self, address: str, *, quoted: bool = False) -> None:
        self._content_changes.add(address)
        style = self._styles.get(address, self._table.default)
        if style.rich_text is not None:
            cell = self._cells.get(address) if self._cells else None
            if address in self._style_changes or (cell is not None and "s" in cell.attrib):
                style = replace(style, rich_text=None)
                self._styles[address] = style
            else:
                del self._styles[address]
                style = self._table.default

        # Excel's quotePrefix keeps literal text out of the formula layer.
        was_quoted = style.xf is not None and style.xf.get("quotePrefix") in ("1", "true")
        if quoted != was_quoted:
            self._styles[address] = self._table.edit(style, quote_prefix=quoted)
            self._style_changes.add(address)

    def read_range(
        self, address: str, *, include_styles: bool = False, include_cached_values: bool = False,
    ) -> dict[str, dict[str, object]]:
        """Return cells in row order, including blanks and optional saved formula results."""
        cells = {}
        for cell, _, _ in CellRange.parse(address).cells():
            data: dict[str, object]
            if cell in self._formulas:
                data = {"formula": self._formulas[cell]}
                if include_cached_values:
                    data["cached_value"] = self._cached_values.get(cell)
            else:
                data = {"value": self._values.get(cell)}
            if any(isinstance(value, ExcelError) for value in data.values()):
                data["is_error"] = True
            if include_styles and cell in self._styles:
                style = self._styles[cell]
                data["style"] = {
                    "number_format": style.number_format,
                    **{name: ET.tostring(element, encoding="unicode")
                       for name in ("font", "fill", "border", "xf")
                       if (element := getattr(style, name)) is not None},
                }
            cells[cell] = data
        return cells

    def _store_value(self, cell: str, value: Value) -> None:
        self._replace_content(cell, quoted=isinstance(value, str) and value.startswith("="))
        self._formulas.pop(cell, None)
        self._values[cell] = value

    def set_value(self, address: str, value: Value) -> None:
        """Store a constant in every selected cell, replacing any formulas."""
        area = CellRange.parse(address)
        _validate_value(value)
        self._check_writable(area)
        self._invalidate_cache()
        for cell, _, _ in area.cells():
            self._store_value(cell, value)

    def set_values(self, address: str, values: Value | Rows) -> None:
        """Fill a range with a scalar or write rectangular rows from one cell, skipping None."""
        if isinstance(values, (int, float, str)):
            self.set_value(address, values)
            return
        start = CellRange.parse(address)
        if (
            ":" in address or not isinstance(values, Sequence) or not values
            or any(not isinstance(row, Sequence) or isinstance(row, (str, bytes))
                   or not row or len(row) != len(values[0]) for row in values)
        ):
            raise ValueError("Supply one starting cell and a nonempty rectangular array")
        last_column = column_name(start.left + len(values[0]) - 1)
        area = CellRange.parse(f"{address}:{last_column}{start.top + len(values) - 1}")

        # Validate the whole block before invalidating caches or replacing any cells.
        self._check_writable(area, values)
        changes = {}
        for cell, col, row in area.cells():
            value = values[row - area.top][col - area.left]
            if value is not None:
                _validate_value(value)
                changes[cell] = value
        if changes:
            self._invalidate_cache()
            for cell, value in changes.items():
                self._store_value(cell, value)

    def set_formula(self, address: str, formula: str) -> None:
        """Validate syntax, then store the same expression in each selected cell."""
        area = CellRange.parse(address)
        formula = _validated_formula(address, formula)
        self._check_writable(area)
        self._invalidate_cache()
        for cell, _, _ in area.cells():
            self._replace_content(cell)
            self._values.pop(cell, None)
            self._formulas[cell] = formula

    def set_style(
        self,
        address: str,
        *,
        font: Font | None = None,
        fill: Fill | None = None,
        border: Border | None = None,
        inside: Border | None = None,
        inside_horizontal: Border | None = None,
        inside_vertical: Border | None = None,
        left: Border | None = None,
        right: Border | None = None,
        top: Border | None = None,
        bottom: Border | None = None,
        diagonal_up: Border | None = None,
        diagonal_down: Border | None = None,
        alignment: Alignment | None = None,
        number_format: str | None = None,
        locked: bool | None = None,
        hidden: bool | None = None,
    ) -> None:
        """Format a cell or rectangle. The border follows the outside of the selection."""
        area = CellRange.parse(address)
        left, right = left or border, right or border
        top, bottom = top or border, bottom or border
        horizontal = inside_horizontal or inside
        vertical = inside_vertical or inside
        # A bad edge on the last row must fail before we modify the first row.
        for edge in (left, right, top, bottom, horizontal, vertical, diagonal_up, diagonal_down):
            if edge is not None:
                edge.validate()

        options = (font, fill, alignment, number_format, locked, hidden, diagonal_up, diagonal_down)
        format_all = any(option is not None for option in options)
        perimeter_only = not (format_all or horizontal or vertical)
        cache = {}
        for cell, column, row in area.cells(perimeter_only=perimeter_only):
            sides = {
                "left": left if column == area.left else vertical,
                "right": right if column == area.right else vertical,
                "top": top if row == area.top else horizontal,
                "bottom": bottom if row == area.bottom else horizontal,
                "diagonalUp": diagonal_up,
                "diagonalDown": diagonal_down,
            }
            if not format_all and not any(sides.values()):
                continue
            original = self._styles.get(cell, self._table.default)
            # Reuse edits across matching cells without sharing different rich text runs.
            key = (original.index, original.rich_text, tuple(sides.values()))
            if key not in cache:
                cache[key] = self._table.edit(
                    original, font=font, fill=fill, alignment=alignment,
                    number_format=number_format, locked=locked, hidden=hidden, sides=sides,
                )
            self._styles[cell] = cache[key]
            self._style_changes.add(cell)


@dataclass
class Workbook:
    sheets: dict[str, Grid]
    _source: bytes = field(default=b"", repr=False)
    _workbook_path: str = field(default="", repr=False)
    _styles_path: str | None = field(default=None, repr=False)
    _worksheets: dict[str, str] = field(default_factory=dict, repr=False)
    _chain_path: str | None = field(default=None, repr=False)

    def __post_init__(self) -> None:
        if len(self.sheets) > 1:
            for grid in self.sheets.values():
                grid._peers = self.sheets

    def recalculate(self) -> None:
        """Evaluate scalar formulas and refresh all cached results atomically."""
        from .calculation import calculate

        calculate(self.sheets)

    def save(self, destination: str | PathLike[str] | BinaryIO) -> None:
        """Replace a file atomically or write directly to a seekable binary stream."""
        from .writer import save_xlsx

        save_xlsx(self, destination)


def create_workbook(sheet_name: str = "Sheet1", *additional_sheets: str) -> Workbook:
    """Create an empty workbook with one or more named sheets in memory."""
    table = StyleTable.empty()
    sheets = {}
    seen = set()
    for name in (sheet_name, *additional_sheets):
        if (
            not 1 <= len(name) <= 31
            or re.search(r"[\\/:?*\[\]]", name)
            or name.startswith("'")
            or name.endswith("'")
            or _INVALID_XML.search(name)
        ):
            raise ValueError(f"Invalid worksheet name: {name!r}")
        if name.casefold() in seen:
            raise ValueError(f"Duplicate worksheet name: {name}")
        seen.add(name.casefold())
        sheets[name] = Grid(_table=table)
    return Workbook(sheets)
