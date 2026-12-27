# Changelog

## 0.1.0 — First core release [2026-12-27]

xlgrid 0.1.0 gives Python scripts and AI agents a way to create, edit and
verify Excel `.xlsx` workbooks without installing Excel. A script can fill
in a template, format a report, calculate totals across sheets and reopen
the saved file to check the results.

The library runs on Python 3.11 or later. It uses the standard library for
workbook I/O and has one runtime dependency, `xlast`, for formula validation
and evaluation.

### Workbooks and file handling

- Create one or more named worksheets with `create_workbook()` or open an
  existing file with `read_xlsx()`. Access each worksheet as a `Grid` through
  `Workbook.sheets`, which preserves sheet order.
- Edit in memory and save to a file path or a seekable binary stream such
  as `BytesIO`. Saving a loaded workbook preserves untouched parts of the
  original file. Export a standalone grid with `save_xlsx()` to produce a
  single sheet named `Sheet1`.
- File saves write a complete temporary workbook before atomically replacing
  the destination. A failed write leaves the original file intact. This
  requires write access to the destination directory. Stream saves write
  directly to the supplied stream.

### Cells and ranges

- Inspect values, formulas, styles and cached results through separate,
  read-only mappings keyed by uppercase A1 addresses. These views reflect
  edits and recalculation. Use the grid methods to make tracked changes.
- Write numbers, booleans, text and Excel errors with `set_value()`. Text
  beginning with `=` stays literal. Use `set_formula()` to store a formula.
  Switching between a value and a formula preserves cell formatting.
- Fill a range with one value or write rectangular rows from a starting
  cell with `set_values()`. A `None` entry leaves the existing cell untouched.
  xlgrid validates the entire block before applying changes, so an invalid
  row or a write into a covered merged cell leaves the block unchanged.
- Read a rectangle with `read_range()` to get an entry for every address in
  row order, including blank cells. Optionally include cached formula results,
  number formats and style XML. The `is_error` flag distinguishes Excel errors
  from ordinary text such as `"#N/A"`.

### Formulas and recalculation

- `set_formula()` checks syntax before editing and reports the cell address
  and error position. Applying a formula to a range repeats the expression
  exactly, including relative references.
- `Workbook.recalculate()` evaluates supported scalar formulas across sheets.
  Excel errors such as division by zero are stored as `ExcelError` values.
  Circular references, unsupported functions, unexpanded shared formulas
  and array results can stop recalculation without partially updating caches.
- Changing a value or formula clears cached results across the workbook
  and requests recalculation when Excel opens the file. Formatting and layout
  edits preserve cached results. Call `recalculate()` before `save()` when
  another program needs to read fresh results directly from the file.

### Formatting, layout and charts

- Apply fonts, fills, alignment, number formats and protection settings to
  individual cells or ranges, including blank cells in existing workbooks.
  Draw outlines, internal grid lines, individual edges and diagonal borders.
- Add conditional formatting with formulas or comparisons, inspect rule
  priorities and clear standard rules on a sheet.
- Merge and unmerge cells, adjust row heights and column widths, and set
  print areas, margins, paper size, orientation and page scaling. Merge
  operations reject overlaps and edits that would hide existing content.
- Create column, bar, line, area and pie charts linked to worksheet ranges.
  Inspect chart titles, anchors, series and category references. Save the
  whole workbook to retain existing drawings and custom charts.

### Command line and agent integration

- Run `xlgrid report.xlsx` to inspect cell data, cached results, styles,
  charts and worksheet layout as JSON.
- The [Model Context Protocol (MCP) example](README.md#use-xlgrid-as-an-mcp-server)
  includes a local server with 19 tools, a copyable `pyproject.toml` and
  client configuration. Only the example requires MCP and Pydantic.
- The [sales walkthrough](README.md#create-a-workbook-and-calculate-a-total)
  shows an agent writing rows, styling a blank total cell, setting a formula
  and reading back the inputs and calculated result. The example server saves
  each successful edit immediately and refuses to overwrite an existing
  workbook on creation.
