# xlgrid

xlgrid is a small, pure Python library for writing Excel `.xlsx` workbooks
from scripts and AI agents. Use it to turn rows of data into a formatted
report, fill in a template or check a formula result without installing Excel.

The goal is to keep workbook automation easy to maintain. xlgrid uses the
Python standard library to read and write `.xlsx` files. Its only runtime
dependency is `xlast`, which checks formula syntax and evaluates supported
formulas. You need Python 3.11 or later.

Each worksheet keeps values, formulas and styles separate. For example,
`set_value("A1", "=B1*C1")` stores literal text and `set_formula("A1", "=B1*C1")`
writes a formula. Both preserve the cell's formatting.

The [example MCP server](#use-xlgrid-as-an-mcp-server) exposes these operations
as tools an agent can call to write rows, calculate a total and read it back
for verification. Only the example needs MCP and Pydantic.

## Create and verify a workbook

From the repository root, start Python with `uv run python`. This example
writes a sales report and checks the total saved in the file.

```python
from xlgrid import Font, create_workbook, read_xlsx

book = create_workbook("Sales")
sales = book.sheets["Sales"]
sales.set_values("A1", [["Price", "Qty", "Total"], [12.50, 4, None]])
sales.set_style("A1:C1", font=Font(bold=True))
sales.set_formula("C2", "=A2*B2")
sales.set_style("C2", number_format="0.00")

book.recalculate()
book.save("sales.xlsx")

saved = read_xlsx("sales.xlsx").sheets["Sales"]
total = saved.read_range("C2", include_cached_values=True)
assert total == {"C2": {"formula": "=A2*B2", "cached_value": 50}}
```

The workbook stays in memory until you call `save()`. For file paths, xlgrid
writes a temporary file in the destination directory and replaces the target
atomically. This requires write access to the directory. Saves to binary
streams write directly to the stream.

Call `recalculate()` first when you need both the formula and its result.
Use `create_workbook()` for a single sheet named `Sheet1` or pass multiple
names, such as `create_workbook("Sales", "Rates")`.

## Reading a workbook

`read_xlsx()` accepts a file path or a seekable binary stream. It loads the
workbook into memory and returns a `Workbook`. Its `sheets` dictionary maps
worksheet names to `Grid` objects in workbook order. The examples below use
the [sample workbook](tests/resources/mwe_sample.xlsx).

```python
from xlgrid import read_xlsx

book = read_xlsx("tests/resources/mwe_sample.xlsx")
print(list(book.sheets))  # ['Blatt 1', 'Blatt 2']
sales = book.sheets["Blatt 1"]
```

Each grid exposes three sparse, read-only mappings keyed by uppercase A1 addresses.
A cell can have a value or a formula, and either can have a style. Even a
blank cell can have a style. Use `.get()` when an address might be missing
from a layer.

### 1. Values

`sales.values` contains constants. Numbers are `int` or `float`, booleans are
`bool`, and text and ISO dates are strings. Excel dates stored as serial
numbers stay numeric. Use `isinstance(value, ExcelError)` with `ExcelError`
from `xlgrid` to distinguish an error from plain text such as `"#N/A"`.

```python
print(sales.values["B3"])      # Umsatz EUR
print(sales.values["B4"])      # 100
print(sales.values["A4"])      # 46023 (Excel date serial)
print(sales.values.get("C4"))  # None (formula cell)
```

### 2. Formulas

`sales.formulas` contains formula strings with the leading `=`. The separate
`sales.cached_values` dictionary holds saved results when available. They
may be stale in files from other programs.

```python
print(sales.formulas["C4"])  # =B4*'Blatt 2'!$B$4
print(book.sheets["Blatt 2"].values["B4"])  # 1.07
book.recalculate()
print(sales.cached_values["C4"])  # 107.0
```

Text starting with `=` also goes into this layer unless Excel marks it as
quoted (`quotePrefix`). A literal leading apostrophe stays in the text.
An empty shared formula element yields `""`. xlgrid does not expand it
from the parent formula.

Call `book.recalculate()` explicitly to refresh scalar results across all
sheets before saving. Changing a value or formula invalidates cached results
throughout the workbook and requests a full calculation when Excel opens
the file. Style and layout changes leave results intact. Saving alone does
not run the evaluator.

Recalculation uses the functions and syntax supported by `xlast`. Excel
errors such as division by zero are stored as `ExcelError`. Circular references,
unexpanded shared formulas, unsupported functions and array results can
raise `ValueError` without partially updating the caches.

### 3. Styles

`sales.styles` contains a `Style` for each cell with an explicit style or
rich text. The style exposes its workbook index and the number format code
when the workbook defines one. For built-in formats, `number_format` can
be `None` even when the cell has a format ID.

```python
print(sales.styles["A4"].number_format)  # mmmm (display the month name)
print(sales.styles["C4"].index)          # 9 (formula cell)
print(sales.styles["A2"].index)          # 3 (styled blank)

title = sales.styles["A1"]
print(title.font.find("{*}name").get("val"))  # Helvetica Neue
print(title.xf.find("{*}alignment").get("horizontal"))  # center
```

The optional fields `xf` (cell format), `base_xf` (base format), `font`,
`fill`, `border` and `rich_text` expose XML elements. For example, when
`style.xf` is present, `style.xf.get("numFmtId")` gives the number format
ID. Treat these elements as read-only because cells can share them.

### Inspect the layers from the command line

```sh
uv run xlgrid tests/resources/mwe_sample.xlsx
```

The CLI prints the cell layers, cached results, charts and worksheet layout
as JSON with XML elements serialized as strings. The installed command is `xlgrid tests/resources/mwe_sample.xlsx`.

## Writing and updating cells

Use the same methods on a new sheet or one loaded with `read_xlsx()`.
The `values`, `formulas`, `styles` and `cached_values` mappings reflect changes
as you edit. Direct assignments such as `sheet.values["B4"] = 125.50` raise
`TypeError`. Use the methods below so xlgrid can track edits and refresh
formula caches when you recalculate.

| Method | Effect |
| --- | --- |
| `sheet.set_value("B4", 125.50)` | Store a number, string, boolean or `ExcelError`. A string beginning with `=` stays literal text. |
| `sheet.set_formula("C4", "=B4*1.07")` | Store a formula with or without the leading `=`. Excel calculates the result when it recalculates the workbook. |
| `sheet.set_style("C4", number_format="0.00")` | Change the display format while keeping the value or formula. |

Setting a value replaces any formula in that cell and vice versa. Both
operations preserve cell formatting and create the cell if needed.

`set_formula()` checks syntax with `xlast` before changing any cells. For
example, `sheet.set_formula("C4", "=A1+")` raises `ValueError` with the
message `Invalid formula for C4 at position 5. Expected an expression after '+'`.
Positions start at 1 and count the leading `=` even if you omit it.

The check uses the Excel syntax supported by `xlast`, including commas
between function arguments. It skips reference resolution, function
signature checks and calculation, so `=1/0` passes. Reading a workbook
preserves existing formulas without validating them.

### Write and read rows

Pass a single starting cell and a nonempty rectangle of rows to
`set_values()`. A `None` entry leaves the cell untouched. The whole block
is validated before any edits apply. A scalar fills an address or range
just like `set_value()`.

`read_range("A1:C2")` returns a dictionary keyed by uppercase addresses
in row order, including blanks as `{"value": None}`. Formula cells have
a `formula` field. Pass `include_cached_values=True` to include their
`cached_value` (possibly missing or stale, with `None` for missing results).
Excel errors carry `is_error=True`. Pass `include_styles=True` to include
number formats and style XML for styled cells.

### Format a range and draw borders

Ranges include both the top-left and bottom-right cells. This example
outlines a table, adds light grid lines and draws a double line under the
header across three columns.

```python
from xlgrid import Border, Fill, Font, create_workbook

report = create_workbook("Budget")
budget = report.sheets["Budget"]
budget.set_value("B2", "Jan")
budget.set_value("C2", "Feb")
budget.set_value("D2", "Mar")
budget.set_value("B3:D6", 0)
budget.set_style(
    "B2:D6",
    border=Border("thick", "#14395B"),
    inside=Border("thin", "#CBD5E1"),
)
budget.set_style(
    "B2:D2", font=Font(bold=True), fill=Fill("#E0F2FE"),
    bottom=Border("double", "#14395B"),
)
report.save("budget.xlsx")
```

- `border` outlines the rectangle. Use `left`, `right`, `top` or `bottom`
  to override one outer edge. An outline alone leaves interior cells untouched.
- `inside` draws lines between cells. Override `inside_horizontal` between
  rows or `inside_vertical` between columns. Use `Border("none")` to clear a line.
- Other settings, including diagonal borders, apply to each cell individually.
  You can style blank cells on new and loaded sheets. `"B2"` and `"B2:B2"`
  apply the same formatting without adding a value.
- `set_value()` repeats the same value throughout the range. `set_formula()`
  repeats the same expression, keeping relative references exactly as written.

### Update styles in an existing workbook

```python
from xlgrid import Alignment, Border, Fill, Font, read_xlsx

book = read_xlsx("tests/resources/mwe_sample.xlsx")
sales = book.sheets["Blatt 1"]

sales.set_style("A4", number_format="yyyy-mm-dd")
sales.set_style(
    "B4",
    font=Font(name="Arial", size=12, bold=True, color="#14395B"),
    fill=Fill("#E0F2FE"),
    bottom=Border("double", "#14395B"),
    alignment=Alignment(horizontal="right", vertical="center"),
    number_format='#,##0.00 "EUR"',
)

# Turn off bold and keep the other formatting from the previous call.
sales.set_style("B4", font=Font(bold=False))
sales.set_style("C4", locked=True, hidden=True)

book.save("styled.xlsx")
```

Each call to `set_style()` starts from the cell's current style. A new
`Fill` replaces the whole fill, and a `Border` replaces each specified edge.

### Style options

Colors accept six-digit RGB or eight-digit ARGB hex strings with an optional
`#`. For example, `"#14395B"` and `"FF14395B"` specify the same color.

| Keyword | Settings |
| --- | --- |
| `font=Font(...)` | `name`, `size` in points, `color`, `bold`, `italic`, `strike`, `outline`, `shadow`, `underline` (`single`, `double`, `singleAccounting`, `doubleAccounting`, `none`) and `script` (`superscript`, `subscript`, `baseline`). |
| `fill=Fill(color, pattern, background)` | Solid by default. Use Excel patterns such as `darkGrid` or `lightHorizontal`. Clear with `Fill(pattern="none")`. |
| `border=Border(style, color)` | Outline a cell or range. Set `inside` for grid lines. The two diagonals, `diagonal_up` and `diagonal_down`, share one line style and color. |
| `alignment=Alignment(...)` | `horizontal`, `vertical`, `indent`, `justify_last_line`, `rotation` (−90 to 90 degrees or 255 for stacked text) and `reading_order` (0 context, 1 LTR, 2 RTL). Enable either `wrap_text` or `shrink_to_fit`. |
| `number_format` | Excel format code such as `"0.00%"` or `"yyyy-mm-dd"`. |
| `locked`, `hidden` | Lock a cell or hide its formula. Excel enforces these flags when the worksheet is protected. |

The editor supports direct cell formatting. Editing inherited row and column
styles or individual rich text runs is outside its scope.

## Worksheet layout, conditional formatting and charts

Use the same methods on a loaded workbook or a new one. The example uses
a merged title and a chart whose data stays linked to the worksheet.

```python
from xlgrid import Fill, Font, create_workbook

report = create_workbook("Sales")
sheet = report.sheets["Sales"]
sheet.set_value("A1", "Quarterly sales")
sheet.merge_cells("A1:C1")
sheet.set_row_height(1, 28)
sheet.set_column_width("A", 22)
sheet.set_column_width("B", 14)
for row, amount in enumerate([120, 85, 140, 110], 2):
    sheet.set_value(f"A{row}", f"Q{row - 1}")
    sheet.set_value(f"B{row}", amount)

sheet.add_conditional_format("B2:B5", "=B2<100", fill=Fill("#FEE2E2"))
sheet.add_conditional_format("B2:B5", "130", operator="greaterThan", font=Font(bold=True))
sheet.add_chart("column", "B2:B5", categories="A2:A5", title="Sales", anchor="D2")
sheet.set_print_layout(
    orientation="landscape", paper_size=9, print_area="A1:N22",
    fit_to_width=1, fit_to_height=1, margins={"left": 0.4, "right": 0.4},
)
report.save("quarterly.xlsx")
```

- **Merges** keep the top-left value or formula. Overlaps, merging over other
  content and writing into a covered cell raise `ValueError`. Style changes
  can include covered cells. Inspect `sheet.merged_cells` or call
  `sheet.unmerge_cells("A1:C1")`.
- **Dimensions** use Excel column width units (0–255) and row heights in
  points (0–409). Read explicit sizes from `sheet.column_widths["A"]` and
  `sheet.row_heights[1]`. Editing one column preserves its neighbours.
- **Conditional formatting** accepts a formula relative to the first cell or
  a comparison with `equal`, `notEqual`, `lessThan`, `lessThanOrEqual`,
  `greaterThan` or `greaterThanOrEqual`. Supply a font, fill or both.
  New rules follow existing priorities and accept `stop_if_true=True`.
  Inspect `sheet.conditional_formats` or call `sheet.clear_conditional_formats()`
  to remove standard rules from that sheet. Excel applies the rules on display.
- **Charts** support `column`, `bar`, `line`, `area` and `pie`. Each column of
  the values range is a series, excluding headers. Pie charts accept one
  series. Optional category labels must be one column with the same row
  count. Use local A1 references and a single anchor cell. Inspect
  `sheet.charts` for chart types, titles, anchors and source ranges.
  Save the whole workbook to preserve existing drawings and custom charts.
- **Print settings** are available through `sheet.print_layout`. Use Excel
  paper codes (9 for A4), margins in inches (`left`, `right`, `top`, `bottom`,
  `header`, `footer`) and a rectangular print area. Set `print_area=""` to
  clear it. Choose fit dimensions in pages (0 for unlimited) or a percentage
  such as `scale=80`. Omitted settings are preserved.

Treat the inspection properties as read-only. Use the methods above to
record changes for the next save.

## Save and reopen in memory

`save()` also accepts a seekable binary stream. To verify the edits above
without writing another file, save the same workbook to a `BytesIO` buffer.

```python
from io import BytesIO

output = BytesIO()
book.save(output)
restored = read_xlsx(output).sheets["Blatt 1"]

assert restored.styles["A4"].number_format == "yyyy-mm-dd"
assert restored.values["A4"] == 46023
assert restored.formulas["C4"] == "=B4*'Blatt 2'!$B$4"
```

You can also pass a `Workbook` or a standalone `Grid` to `save_xlsx()`.
Exporting a grid writes only that sheet as `Sheet1`. Save the whole workbook
to keep references to other sheets intact.

```python
from xlgrid import Grid, save_xlsx

sheet = Grid()
sheet.set_value("A1", 42)
save_xlsx(sheet, "answer.xlsx")
```

## Use xlgrid as an MCP server

This example Model Context Protocol (MCP) server gives an agent 19 tools to
create and edit local Excel workbooks. It can read ranges, write formulas,
refresh cached results, format cells, add charts and adjust worksheet and
print layouts. The [sales example](#create-a-workbook-and-calculate-a-total)
walks through the same calculation as the Python example above.

The server uses `Grid.set_values()` and `Grid.read_range()` for whole blocks
of cells. It makes edits through the grid methods because the cell mappings
are read-only. The server limits reads to 1,000 cells and writes with
`set_values` to 100,000 cells per call.

**Each edit saves immediately.** `Workbook.save(path)` replaces the file
atomically. If a tool rejects a block of rows, the file keeps its previous
contents. Earlier successful calls stay saved. Use copies of trusted
workbooks, close them in Excel and use one writer at a time.

### Set up the server

Create an `mcp-example/` directory in the root of your xlgrid checkout.
Save the two files below in that directory. The example uses its own
environment and installs xlgrid from the parent directory.

<details>
<summary>Show the full example with pyproject.toml and server.py</summary>

**`mcp-example/pyproject.toml`**

```toml
[project]
name = "xlgrid-mcp-example"
version = "0.1.0"
requires-python = ">=3.11"
dependencies = [
    "mcp>=1.12,<2",
    "pydantic>=2.11,<3",
    "xlgrid",
]

[tool.uv.sources]
xlgrid = { path = "..", editable = true }
```

**`mcp-example/server.py`**

```python
"""File-backed MCP tools for local Excel workbooks."""

import os
from collections.abc import Callable
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Concatenate, Literal, ParamSpec
from xml.etree import ElementTree

import xlgrid
from mcp.server.fastmcp import FastMCP
from pydantic import BaseModel, StrictFloat, StrictInt
from xlgrid import Alignment, Border, Chart, Fill, Font, Grid, PrintLayout
from xlgrid.coordinates import CellRange, position

ROOT = Path(os.getenv("XLGRID_DIR", Path(__file__).with_name("workbooks"))).expanduser().resolve()
mcp = FastMCP(
    "xlgrid",
    instructions="Use plain .xlsx filenames. Edits save immediately. Use a copy for important workbooks.",
)


def workbook_path(filename: str) -> Path:
    path = ROOT / filename
    if path.name != filename or path.suffix.lower() != ".xlsx" or path.is_symlink():
        raise ValueError("Use a plain .xlsx filename in the workbook directory")
    return path


P = ParamSpec("P")


def edit_sheet(
    filename: str, sheet: str, edit: Callable[Concatenate[Grid, P], None], /,
    *args: P.args, **kwargs: P.kwargs,
) -> str:
    """Apply one Grid method and save the workbook atomically."""
    path = workbook_path(filename)
    book = xlgrid.read_xlsx(path)
    edit(book.sheets[sheet], *args, **kwargs)
    book.save(path)
    return path.name


def check_range_size(address: str, limit: int = 100_000) -> None:
    area = CellRange.parse(address)
    if (area.right - area.left + 1) * (area.bottom - area.top + 1) > limit:
        raise ValueError(f"Split the range into blocks of at most {limit} cells")


@mcp.tool()
def list_workbooks() -> list[str]:
    """List available Excel filenames in the configured local directory."""
    return sorted(p.name for p in ROOT.iterdir() if p.suffix.lower() == ".xlsx"
                  and not p.is_symlink() and p.is_file())


@mcp.tool()
def create_workbook(filename: str, sheets: list[str] | None = None) -> str:
    """Create a new .xlsx file with named sheets (default Sheet1). Never overwrite."""
    path = workbook_path(filename)
    book = xlgrid.create_workbook(*(sheets or ["Sheet1"]))
    # Link the completed file only if the destination is still free.
    with TemporaryDirectory(dir=ROOT) as folder:
        temp = Path(folder) / "output.xlsx"
        with temp.open("wb") as stream:
            book.save(stream)
        os.link(temp, path)
    return path.name


@mcp.tool()
def list_sheets(filename: str) -> list[str]:
    """Return worksheet names in workbook order."""
    return list(xlgrid.read_xlsx(workbook_path(filename)).sheets)


@mcp.tool()
def read_range(
    filename: str, sheet: str, address: str, include_styles: bool = False,
    include_cached_values: bool = False,
) -> dict[str, dict[str, object]]:
    """Read up to 1000 cells by A1 address or rectangle. Blank values are null.
    Set include_cached_values for saved formula results (null if absent, possibly stale
    until recalculate). Excel errors have is_error=true. Optional styles include Excel XML.
    """
    check_range_size(address, 1000)
    grid = xlgrid.read_xlsx(workbook_path(filename)).sheets[sheet]
    return grid.read_range(address, include_styles=include_styles,
                           include_cached_values=include_cached_values)


Value = str | int | float | bool


@mcp.tool()
def set_values(filename: str, sheet: str, address: str, values: Value | list[list[Value | None]]) -> str:
    """Write up to 100,000 cells. Fill a range with one value or supply one starting
    cell and rectangular rows. Null entries skip cells. Text starting with = stays literal.
    If any row is invalid, the entire block is rejected.
    """
    check_range_size(address)
    if isinstance(values, list) and sum(map(len, values)) > 100_000:
        raise ValueError("Split the range into blocks of at most 100000 cells")
    return edit_sheet(filename, sheet, Grid.set_values, address, values)


@mcp.tool()
def set_formula(filename: str, sheet: str, address: str, formula: str) -> str:
    """Set a syntax-checked Excel formula in A1 or a range. References repeat unchanged.
    Call recalculate for saved results or let Excel calculate when opened.
    """
    check_range_size(address)
    return edit_sheet(filename, sheet, Grid.set_formula, address, formula)


@mcp.tool()
def recalculate(filename: str) -> str:
    """Refresh and save scalar formula results across all sheets using xlast.
    Read results with read_range(include_cached_values=true). Circular references
    and unsupported formulas can fail the entire operation.
    """
    path = workbook_path(filename)
    book = xlgrid.read_xlsx(path)
    book.recalculate()
    book.save(path)
    return path.name


class CellStyle(BaseModel, extra="forbid"):
    font: Font | None = None
    fill: Fill | None = None
    alignment: Alignment | None = None
    number_format: str | None = None
    border: Border | None = None
    inside: Border | None = None
    inside_horizontal: Border | None = None
    inside_vertical: Border | None = None
    left: Border | None = None
    right: Border | None = None
    top: Border | None = None
    bottom: Border | None = None
    diagonal_up: Border | None = None
    diagonal_down: Border | None = None
    locked: bool | None = None
    hidden: bool | None = None


@mcp.tool()
def set_style(filename: str, sheet: str, address: str, style: CellStyle) -> str:
    """Format a cell or range, including blank cells, without changing its contents.
    Use #RRGGBB colors, border for the outline, inside for grid lines and
    number_format for Excel display codes.
    """
    check_range_size(address)
    options = {key: value for key, value in style if value is not None}
    if not options:
        raise ValueError("Specify at least one style option")
    return edit_sheet(filename, sheet, Grid.set_style, address, **options)


@mcp.tool()
def add_chart(
    filename: str, sheet: str, kind: Literal["column", "bar", "line", "area", "pie"],
    values: str, anchor: str, categories: str | None = None, title: str | None = None,
) -> str:
    """Append a linked Excel chart. Plot one series per column of values (e.g. B2:C5,
    excluding headers). Pie takes one series. Optional categories must be one column
    with one label per row. Use local A1 ranges and a single top-left anchor cell.
    """
    return edit_sheet(filename, sheet, Grid.add_chart, kind, values, anchor=anchor,
                      categories=categories, title=title)


@mcp.tool()
def list_charts(filename: str, sheet: str) -> list[Chart]:
    """List embedded charts with their kind, series ranges, anchor, categories and title."""
    return xlgrid.read_xlsx(workbook_path(filename)).sheets[sheet].charts


class SheetLayout(BaseModel):
    merged_cells: list[str]
    column_widths: dict[str, float]
    row_heights: dict[int, float]
    print_layout: PrintLayout


@mcp.tool()
def read_sheet_layout(filename: str, sheet: str, address: str | None = None) -> SheetLayout:
    """Read merged ranges, explicit dimensions and print settings. An optional A1
    rectangle limits merges and dimensions to those intersecting it.
    """
    grid = xlgrid.read_xlsx(workbook_path(filename)).sheets[sheet]
    merges, widths, heights = grid.merged_cells, grid.column_widths, grid.row_heights
    if address is not None:
        area = CellRange.parse(address)
        merges = [ref for ref in merges if area.intersects(CellRange.parse(ref))]
        widths = {col: w for col, w in widths.items()
                  if area.left <= position(col + "1")[0] <= area.right}
        heights = {row: h for row, h in heights.items() if area.top <= row <= area.bottom}
    return SheetLayout(merged_cells=merges, column_widths=widths, row_heights=heights,
                       print_layout=grid.print_layout)


@mcp.tool()
def merge_cells(filename: str, sheet: str, address: str) -> str:
    """Merge a rectangle, keeping the top-left cell. Overlap or hidden content fails."""
    check_range_size(address)
    return edit_sheet(filename, sheet, Grid.merge_cells, address)


@mcp.tool()
def unmerge_cells(filename: str, sheet: str, address: str) -> str:
    """Unmerge an exact merged range, keeping its top-left content."""
    return edit_sheet(filename, sheet, Grid.unmerge_cells, address)


@mcp.tool()
def set_column_width(filename: str, sheet: str, column: str, width: StrictFloat) -> str:
    """Set one column (A to XFD) to a width of 0–255 Excel units."""
    return edit_sheet(filename, sheet, Grid.set_column_width, column, width)


@mcp.tool()
def set_row_height(filename: str, sheet: str, row: StrictInt, height: StrictFloat) -> str:
    """Set one row (1-based) to a height of 0–409 points."""
    return edit_sheet(filename, sheet, Grid.set_row_height, row, height)


@mcp.tool()
def set_print_layout(
    filename: str, sheet: str, orientation: Literal["portrait", "landscape", "default"] | None = None,
    paper_size: StrictInt | None = None, fit_to_width: StrictInt | None = None,
    fit_to_height: StrictInt | None = None, scale: StrictInt | None = None,
    margins: dict[Literal["left", "right", "top", "bottom", "header", "footer"], StrictFloat] | None = None,
    print_area: str | None = None,
) -> str:
    """Update page settings, preserving omitted fields. Use Excel paper codes (9 for A4),
    margins in inches and a local A1 print_area (empty string clears it). Choose either
    fit dimensions in pages (0 for unlimited) or scale in percent (10–400).
    """
    if not margins and all(v is None for v in (
        orientation, paper_size, fit_to_width, fit_to_height, scale, print_area,
    )):
        raise ValueError("Specify at least one print setting")
    return edit_sheet(filename, sheet, Grid.set_print_layout, orientation=orientation,
                      paper_size=paper_size, fit_to_width=fit_to_width, fit_to_height=fit_to_height,
                      scale=scale, margins=margins, print_area=print_area)


@mcp.tool()
def add_conditional_format(
    filename: str, sheet: str, address: str, formula: str,
    operator: Literal["equal", "notEqual", "lessThan", "lessThanOrEqual",
                      "greaterThan", "greaterThanOrEqual"] | None = None,
    font: Font | None = None, fill: Fill | None = None, stop_if_true: bool = False,
) -> str:
    """Append a rule with a font, fill or both. Supply a formula relative to the first
    cell (e.g. =B2<0) or an operator and comparison formula (e.g. greaterThan and "100").
    Set stop_if_true to skip later rules when this matches.
    """
    check_range_size(address)
    return edit_sheet(filename, sheet, Grid.add_conditional_format, address, formula,
                      operator=operator, font=font, fill=fill, stop_if_true=stop_if_true)


@mcp.tool()
def list_conditional_formats(filename: str, sheet: str) -> list[dict]:
    """List standard conditional formatting rules with their formulas and style XML."""
    grid = xlgrid.read_xlsx(workbook_path(filename)).sheets[sheet]
    return [
        {
            "range": rule.range, "type": rule.type, "priority": rule.priority,
            "formulas": rule.formulas, "operator": rule.operator, "stop_if_true": rule.stop_if_true,
            "dxf": ElementTree.tostring(rule.dxf, encoding="unicode") if rule.dxf is not None else None,
            "rule": ElementTree.tostring(rule.rule, encoding="unicode"),
        }
        for rule in grid.conditional_formats
    ]


@mcp.tool()
def clear_conditional_formats(filename: str, sheet: str) -> str:
    """Remove all standard conditional formatting rules from this sheet."""
    return edit_sheet(filename, sheet, Grid.clear_conditional_formats)


def main() -> None:
    ROOT.mkdir(parents=True, exist_ok=True)
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
```

</details>

From the repository root, install the dependencies and copy the
[sample workbook](tests/resources/mwe_sample.xlsx) for the first example.

```sh
uv sync --directory mcp-example
mkdir -p mcp-example/workbooks
cp -n tests/resources/mwe_sample.xlsx mcp-example/workbooks/
```

For clients that use `mcpServers`, replace `/path/to/xlgrid/mcp-example`
with the absolute path to the directory containing both files. The client
starts the server over standard input and output.

```json
{
  "mcpServers": {
    "xlgrid": {
      "command": "uv",
      "args": ["--directory", "/path/to/xlgrid/mcp-example", "run", "python", "server.py"]
    }
  }
}
```

### Read a workbook from an MCP client

The server uses `workbooks/` beside `server.py` and creates it on startup
if needed. To use another directory, set `XLGRID_DIR` in the server's
environment. Pass plain `.xlsx` filenames to the tools.

Ask the client to list the sheets in `mwe_sample.xlsx` and read `B4:C4` on
`Blatt 1` with `include_cached_values` set to `true`. The `list_sheets` tool
returns `["Blatt 1", "Blatt 2"]`. The `read_range` tool returns the saved
result for `C4` without recalculating the workbook.

```json
{
  "B4": {"value": 100},
  "C4": {"formula": "=B4*'Blatt 2'!$B$4", "cached_value": 107}
}
```

### Create a workbook and calculate a total

Ask the agent to run these calls in order. The first creates `sales.xlsx`
and fails if the file already exists. The `null` in the second row leaves
`C2` blank. The agent can format that cell directly before writing the formula.

```json
[
  {
    "name": "create_workbook",
    "arguments": {"filename": "sales.xlsx", "sheets": ["Sales"]}
  },
  {
    "name": "set_values",
    "arguments": {
      "filename": "sales.xlsx", "sheet": "Sales", "address": "A1",
      "values": [["Price", "Qty", "Total"], [12.5, 4, null]]
    }
  },
  {
    "name": "set_style",
    "arguments": {
      "filename": "sales.xlsx", "sheet": "Sales", "address": "A1:C1",
      "style": {"font": {"bold": true}}
    }
  },
  {
    "name": "set_style",
    "arguments": {
      "filename": "sales.xlsx", "sheet": "Sales", "address": "C2",
      "style": {"number_format": "0.00"}
    }
  },
  {
    "name": "set_formula",
    "arguments": {
      "filename": "sales.xlsx", "sheet": "Sales", "address": "C2",
      "formula": "=A2*B2"
    }
  },
  {
    "name": "recalculate",
    "arguments": {"filename": "sales.xlsx"}
  },
  {
    "name": "read_range",
    "arguments": {
      "filename": "sales.xlsx", "sheet": "Sales", "address": "A2:C2",
      "include_cached_values": true
    }
  }
]
```

The final call reads back the inputs, formula and saved total together.

```json
{
  "A2": {"value": 12.5},
  "B2": {"value": 4},
  "C2": {"formula": "=A2*B2", "cached_value": 50.0}
}
```

In `set_values`, `null` skips an existing cell too. Strings starting with
`=` stay literal. Use `set_formula` for formulas and call `recalculate` after
the last change to values or formulas. To verify the formatting, call
`read_range` on `C2` with `include_styles` set to `true` and check that
`style.number_format` is `"0.00"`.

## Run the tests

From the repository root, run `uv run pytest`. uv installs pytest as a
development dependency in the project environment.
