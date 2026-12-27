import re
from collections.abc import Iterator
from dataclasses import dataclass


def position(address: str) -> tuple[int, int]:
    match = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]{0,6})", address)
    if match:
        column = 0
        for char in match[1]:
            column = column * 26 + ord(char) - ord("A") + 1
        row = int(match[2])
        if column <= 16_384 and row <= 1_048_576:
            return column, row
    raise ValueError(f"Invalid cell reference: {address}")


def column_name(index: int) -> str:
    if not 1 <= index <= 16_384:
        raise ValueError(f"Invalid column index: {index}")
    name = ""
    while index:
        index, letter = divmod(index - 1, 26)
        name = chr(ord("A") + letter) + name
    return name


@dataclass(frozen=True)
class CellRange:
    left: int
    top: int
    right: int
    bottom: int

    @classmethod
    def parse(cls, address: str) -> "CellRange":
        first, separator, last = address.upper().partition(":")
        if not separator:
            column, row = position(first)
            return cls(column, row, column, row)
        try:
            left, top = position(first)
            right, bottom = position(last)
        except ValueError as error:
            raise ValueError(f"Invalid cell range: {address}") from error
        if left > right or top > bottom:
            raise ValueError(f"Invalid cell range: {address}")
        return cls(left, top, right, bottom)

    def cells(self, *, perimeter_only: bool = False) -> Iterator[tuple[str, int, int]]:
        columns = range(self.left, self.right + 1)
        row_columns: range | tuple[int, int]
        for row in range(self.top, self.bottom + 1):
            if perimeter_only and self.top < row < self.bottom and self.left < self.right:
                row_columns = (self.left, self.right)
            else:
                row_columns = columns
            for column in row_columns:
                yield f"{column_name(column)}{row}", column, row

    def intersects(self, other: "CellRange") -> bool:
        return (self.left <= other.right and self.right >= other.left
                and self.top <= other.bottom and self.bottom >= other.top)


def absolute_reference(sheet: str, address: str) -> str:
    quoted = sheet.replace("'", "''")
    cells = re.sub(r"([A-Z]+)([0-9]+)", r"$\1$\2", address)
    return f"'{quoted}'!{cells}"
