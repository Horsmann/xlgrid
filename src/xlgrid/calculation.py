"""Adapt xlgrid's sparse cell layers to xlast's workbook reference mapping."""

import math
from collections.abc import Iterator, Mapping

from xlast.compute import compute
from xlast.compute.values import Error

from .coordinates import absolute_reference
from .model import ExcelError, Grid, Value, _INVALID_XML


class _Cells(Mapping[str, object]):
    def __init__(self, sheets: dict[str, Grid]) -> None:
        self.sheets = {name.casefold(): grid for name, grid in sheets.items()}

    def __getitem__(self, key: str) -> object:
        name, _, address = key.rpartition("!")
        sheet = self.sheets.get(name.casefold())
        if sheet is None:
            return Error("#REF!")
        if address in sheet.formulas:
            formula = sheet.formulas[address]
            if not formula:
                raise ValueError(f"Unexpanded shared formula at {key}")
            return formula
        value = sheet.values.get(address)
        if isinstance(value, ExcelError):
            return Error(value)
        if isinstance(value, str) and value.startswith("="):
            # xlast treats any leading equals sign as a formula.
            return '="' + value.replace('"', '""') + '"'
        return value

    def __iter__(self) -> Iterator[str]:
        for name, sheet in self.sheets.items():
            for address in sheet.values.keys() | sheet.formulas.keys():
                yield f"{name}!{address}"

    def __len__(self) -> int:
        return sum(len(grid.values) + len(grid.formulas) for grid in self.sheets.values())


def calculate(sheets: dict[str, Grid]) -> None:
    cells = _Cells(sheets)
    names = list(sheets)
    results: dict[str, dict[str, Value]] = {}
    for name, sheet in sheets.items():
        results[name] = {}
        for address, formula in sheet.formulas.items():
            origin = absolute_reference(name, address)
            if not formula:
                raise ValueError(f"Unexpanded shared formula at {origin}")
            try:
                value = compute(formula, cells, origin=origin, sheet_names=names)
                # The public evaluator returns both errors and text as strings.
                if isinstance(value, str) and value.startswith("#") and compute(
                    f"=ISERROR({formula[1:]})", cells, origin=origin, sheet_names=names
                ):
                    value = ExcelError(value)
            except ZeroDivisionError:
                value = ExcelError("#DIV/0!")
            except (ValueError, NotImplementedError, TypeError, IndexError) as error:
                raise ValueError(f"Cannot calculate {origin}: {error}") from error
            if value is None:
                value = 0
            if not isinstance(value, (str, int, float)):
                raise ValueError(f"Expected a scalar result at {origin}")
            if isinstance(value, float) and not math.isfinite(value):
                value = ExcelError("#NUM!")
            if isinstance(value, str) and _INVALID_XML.search(value):
                raise ValueError(f"Invalid XML character in result at {origin}")
            results[name][address] = value

    # Only replace caches once every formula has succeeded.
    for name, values in results.items():
        if values:
            sheet = sheets[name]
            sheet._cached_values.clear()
            sheet._cached_values.update(values)
            sheet._cache_changed = True
