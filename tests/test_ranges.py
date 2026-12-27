import unittest
from io import BytesIO

from xlgrid import Border, ExcelError, Fill, Font, Grid, create_workbook, read_xlsx, save_xlsx


class RangeTests(unittest.TestCase):
    def test_write_rows_and_read_back_layers(self) -> None:
        book = create_workbook()
        sheet = book.sheets["Sheet1"]
        sheet.set_formula("AA2", "=Z2*2")
        sheet.set_style("Z2", number_format="0.00")
        output = BytesIO()
        book.save(output)
        loaded = read_xlsx(output)
        sheet = loaded.sheets["Sheet1"]
        sheet.set_values("z2", [[12.5, None], ["=text", False]])
        loaded.recalculate()
        loaded.save(output)

        restored = read_xlsx(output).sheets["Sheet1"]
        cells = restored.read_range("z2:ab3", include_cached_values=True)
        self.assertEqual(["Z2", "AA2", "AB2", "Z3", "AA3", "AB3"], list(cells))
        self.assertEqual({
            "Z2": {"value": 12.5}, "AA2": {"formula": "=Z2*2", "cached_value": 25},
            "AB2": {"value": None}, "Z3": {"value": "=text"},
            "AA3": {"value": False}, "AB3": {"value": None},
        }, cells)
        self.assertEqual({"AA2": {"formula": "=Z2*2"}}, restored.read_range("AA2"))
        styled = restored.read_range("Z2", include_styles=True)
        self.assertEqual("0.00", styled["Z2"]["style"]["number_format"])

    def test_range_errors_and_cache_invalidation(self) -> None:
        book = create_workbook("Data", "Totals")
        data, totals = book.sheets.values()
        data.set_values("A1:B1", 0)
        totals.set_formula("A1", "=1/Data!A1")
        book.recalculate()
        data.set_values("A1", [[None]])
        self.assertEqual({"A1": {"formula": "=1/Data!A1", "cached_value": "#DIV/0!",
                                 "is_error": True}},
                         totals.read_range("A1", include_cached_values=True))
        data.set_values("A1", [(ExcelError("#N/A"), "#N/A")])
        self.assertEqual({"A1": {"value": "#N/A", "is_error": True}, "B1": {"value": "#N/A"}},
                         data.read_range("A1:B1"))
        self.assertEqual({"A1": {"formula": "=1/Data!A1", "cached_value": None}},
                         totals.read_range("A1", include_cached_values=True))

    def test_invalid_block_preserves_values_formulas_and_caches(self) -> None:
        book = create_workbook()
        grid = book.sheets["Sheet1"]
        grid.set_value("A1", 4)
        grid.set_formula("B1", "=A1+1")
        grid.merge_cells("B2:C2")
        book.recalculate()
        shape = "Supply one starting cell and a nonempty rectangular array"
        for address, rows, error, message in (
            ("A1", None, ValueError, shape),
            ("A1", [], ValueError, shape),
            ("A1", [[]], ValueError, shape),
            ("A1", ["abc"], ValueError, shape),
            ("A1", [[1, 2], [3]], ValueError, shape),
            ("A1:B1", [[1, 2]], ValueError, shape),
            ("XFD1", [[1, 2]], ValueError, "Invalid column index: 16385"),
            ("A1048576", [[1], [2]], ValueError, "Invalid cell range: A1048576:A1048577"),
            ("A1", [[1, 2, float("nan")]], ValueError, "Cell numbers must be finite"),
            ("A1", [[1, 2, {}]], TypeError, "Expected a number, string or boolean"),
            ("A1", [[1, 2, "\x00"]], ValueError, "Invalid XML character in cell text"),
            ("A1", [[1, 2, 3], [4, 5, 6]], ValueError,
             "Only the top-left cell of B2:C2 can store content"),
        ):
            with self.subTest(address=address, rows=rows):
                with self.assertRaises(error) as caught:
                    grid.set_values(address, rows)
                self.assertEqual(message, str(caught.exception))
                self.assertEqual({"A1": 4}, grid.values)
                self.assertEqual({"B1": "=A1+1"}, grid.formulas)
                self.assertEqual({"B1": 5}, grid.cached_values)
        grid.set_values("B2", [[0, None]])
        self.assertEqual({"B2": {"value": 0}, "C2": {"value": None}}, grid.read_range("B2:C2"))
        grid.set_values("XFD1048576", [[""]])
        self.assertEqual({"XFD1048576": {"value": ""}}, grid.read_range("XFD1048576"))

    def test_read_range_rejects_reversed_coordinates(self) -> None:
        with self.assertRaises(ValueError) as caught:
            Grid().read_range("C2:A1")
        self.assertEqual("Invalid cell range: C2:A1", str(caught.exception))

    def test_outline_spans_rows_and_columns_without_styling_the_interior(self) -> None:
        book = create_workbook()
        sheet = book.sheets["Sheet1"]
        sheet.set_value("AA2", 7)
        sheet.set_formula("AB3", "=AA2*2")
        sheet.set_style("z1:ab3", border=Border("thick", "#123456"), bottom=Border("double"))
        self.assertIsNone(sheet.styles.get("AA2"))
        output = BytesIO()
        book.save(output)
        result = read_xlsx(output).sheets["Sheet1"]

        self.assertEqual({"AA2": 7}, result.values)
        self.assertEqual({"AB3": "=AA2*2"}, result.formulas)
        self.assertEqual(
            {
                "Z1": {"left": "thick", "top": "thick"},
                "AA1": {"top": "thick"},
                "AB1": {"right": "thick", "top": "thick"},
                "Z2": {"left": "thick"},
                "AB2": {"right": "thick"},
                "Z3": {"left": "thick", "bottom": "double"},
                "AA3": {"bottom": "double"},
                "AB3": {"right": "thick", "bottom": "double"},
            },
            {
                address: {edge.tag.split("}")[-1]: edge.get("style") for edge in style.border}
                for address, style in result.styles.items()
            },
        )
        self.assertEqual(
            "FF123456", result.styles["AA1"].border.find("{*}top/{*}color").get("rgb")
        )

    def test_inside_borders_and_cell_formatting(self) -> None:
        sheet = Grid()
        sheet.set_style("B2", number_format="0.00")
        sheet.set_style(
            "A1:C3", border=Border("thick"), inside=Border("thin"),
            inside_horizontal=Border("dashed"), font=Font(bold=True), fill=Fill("ABCDEF"),
        )
        output = BytesIO()
        save_xlsx(sheet, output)
        result = read_xlsx(output).sheets["Sheet1"]
        self.assertEqual(
            {"A1", "B1", "C1", "A2", "B2", "C2", "A3", "B3", "C3"}, set(result.styles)
        )
        self.assertEqual({}, result.values)
        self.assertEqual({}, result.formulas)
        center = result.styles["B2"]
        self.assertEqual("0.00", center.number_format)
        self.assertEqual("1", center.font.find("{*}b").get("val"))
        self.assertEqual("FFABCDEF", center.fill.find(".//{*}fgColor").get("rgb"))
        self.assertEqual("thin", center.border.find("{*}left").get("style"))
        self.assertEqual("thin", center.border.find("{*}right").get("style"))
        self.assertEqual("dashed", center.border.find("{*}top").get("style"))
        self.assertEqual("dashed", center.border.find("{*}bottom").get("style"))
        corner = result.styles["A1"].border
        self.assertEqual("thick", corner.find("{*}left").get("style"))
        self.assertEqual("thick", corner.find("{*}top").get("style"))
        self.assertEqual("thin", corner.find("{*}right").get("style"))
        self.assertEqual("dashed", corner.find("{*}bottom").get("style"))

    def test_overlapping_single_row_and_column_ranges_on_loaded_sheet(self) -> None:
        output = BytesIO()
        book = create_workbook()
        book.sheets["Sheet1"].set_value("B2", "Label")
        book.save(output)
        loaded = read_xlsx(output)
        sheet = loaded.sheets["Sheet1"]
        sheet.set_style("A2:D2", bottom=Border("double"))
        sheet.set_style("B1:B4", right=Border("dotted"))
        sheet.set_style("B4", font=Font(italic=True))
        sheet.set_style("C2:D2", inside_vertical=Border("thin"))
        loaded.save(output)
        result = read_xlsx(output).sheets["Sheet1"]
        self.assertEqual({"B2": "Label"}, result.values)
        self.assertEqual({"A2", "B2", "C2", "D2", "B1", "B3", "B4"}, set(result.styles))
        self.assertEqual("double", result.styles["B2"].border.find("{*}bottom").get("style"))
        self.assertEqual("dotted", result.styles["B2"].border.find("{*}right").get("style"))
        self.assertEqual("1", result.styles["B4"].font.find("{*}i").get("val"))
        self.assertEqual("thin", result.styles["C2"].border.find("{*}right").get("style"))
        self.assertEqual("thin", result.styles["D2"].border.find("{*}left").get("style"))
        self.assertIsNone(result.styles["C2"].border.find("{*}left"))
        self.assertIsNone(result.styles["D2"].border.find("{*}right"))

    def test_range_contents_and_style_reuse(self) -> None:
        grid = Grid()
        grid.set_value("a1:b2", 0)
        grid.set_formula("B1:C2", "=A1+1")
        grid.set_value("C2:C2", False)
        grid.set_style("A1:C2", number_format="0.0")
        grid.set_style("C2", number_format="0%")
        self.assertEqual({"A1": 0, "A2": 0, "C2": False}, grid.values)
        self.assertEqual(
            {"B1": "=A1+1", "C1": "=A1+1", "B2": "=A1+1"}, grid.formulas
        )
        self.assertEqual("0.0", grid.styles["A1"].number_format)
        self.assertEqual("0%", grid.styles["C2"].number_format)
        self.assertEqual(grid.styles["A1"].index, grid.styles["B2"].index)

    def test_clear_internal_lines_and_preserve_the_outline(self) -> None:
        grid = Grid()
        grid.set_style("A1:C3", border=Border("thick"), inside=Border("thin"))
        grid.set_style("A1:C3", inside=Border("none"))
        grid.set_style("A1:C3", locked=False)
        center = grid.styles["B2"]
        self.assertEqual("0", center.xf.find("{*}protection").get("locked"))
        self.assertEqual(["none", "none", "none", "none"], [
            line.get("style") for line in center.border
        ])
        self.assertEqual("thick", grid.styles["C3"].border.find("{*}bottom").get("style"))
        self.assertEqual("thick", grid.styles["C3"].border.find("{*}right").get("style"))
        self.assertEqual("none", grid.styles["C3"].border.find("{*}top").get("style"))
        self.assertEqual("none", grid.styles["C3"].border.find("{*}left").get("style"))

    def test_invalid_ranges_and_edges_leave_layers_unchanged(self) -> None:
        grid = Grid()
        grid.set_value("A1", 1)
        for address in ("B2:A3", "B2:C1", "A1:", ":B2", "A1:B2:C3", "A1:XFE2"):
            with self.subTest(address=address), self.assertRaises(ValueError) as error:
                grid.set_value(address, 2)
            self.assertEqual(f"Invalid cell range: {address}", str(error.exception))
        with self.assertRaises(ValueError) as error:
            grid.set_style("A1:C3", border=Border("thin"), bottom=Border("thick", "bad"))
        self.assertEqual("Invalid RGB or ARGB color: bad", str(error.exception))
        self.assertEqual({"A1": 1}, grid.values)
        self.assertEqual({}, grid.formulas)
        self.assertEqual({}, grid.styles)
