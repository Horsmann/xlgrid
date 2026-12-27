# Changelog

## 0.1.0 — First core release [2026-12-27]

xlgrid can create, read and edit Excel `.xlsx` workbooks in memory on Python
3.11 or later. Each worksheet stores values, formulas and styles separately,
so you can change a cell's contents while keeping its formatting.

### Added

- Open and save workbooks with multiple sheets using file paths or binary
  streams. Inspect cells by A1 address and edit single cells or ranges.
- Validate formula syntax with `xlast`, inspect cached results and recalculate
  supported scalar formulas across sheets with `Workbook.recalculate()`.
- Apply fonts, fills, alignment, number formats and protection settings.
  Draw borders around a range or between its cells.
- Merge and unmerge cells, resize rows and columns, configure print layouts
  and highlight cells with conditional formatting rules.
- Create column, bar, line, area and pie charts linked to worksheet ranges.
- Inspect workbook contents as JSON with the `xlgrid` command.
- Use the [MCP server example](README.md#read-a-workbook-from-an-mcp-client)
  to list sheets and read cell ranges from a local workbook.

### Formula behavior

Editing a value or formula clears cached results across the workbook.
To save fresh results, call `recalculate()` before `save()`. Otherwise,
xlgrid requests recalculation when Excel opens the file.
