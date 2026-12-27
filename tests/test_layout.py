import unittest
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from xlgrid import Fill, Font, Grid, create_workbook, read_xlsx, save_xlsx

SAMPLE = Path(__file__).parent / "resources" / "mwe_sample.xlsx"


class LayoutTests(unittest.TestCase):
    def test_merge_and_unmerge_keep_anchor_and_styles(self) -> None:
        grid = Grid()
        grid.set_value("A1", "Report")
        grid.set_style("B1", font=Font(bold=True))
        grid.merge_cells("a1:c1")
        output = BytesIO()
        save_xlsx(grid, output)
        book = read_xlsx(output)
        sheet = book.sheets["Sheet1"]
        self.assertEqual(["A1:C1"], sheet.merged_cells)
        self.assertEqual({"A1": "Report"}, sheet.values)
        self.assertEqual(["B1"], list(sheet.styles))
        sheet.unmerge_cells("A1:C1")
        sheet.set_value("B1", 2)
        book.save(output)
        restored = read_xlsx(output).sheets["Sheet1"]
        self.assertEqual([], restored.merged_cells)
        self.assertEqual({"A1": "Report", "B1": 2}, restored.values)

    def test_merge_conflicts_are_atomic(self) -> None:
        grid = Grid()
        grid.set_formula("B2", "=1")
        with self.assertRaises(ValueError):
            grid.merge_cells("A1:B2")
        grid.merge_cells("B2:D4")
        grid.set_value("B2", 3)
        for ref in ("A1:B2", "C3:D4", "A1:E5", "B2:D4", "A1"):
            with self.subTest(ref=ref), self.assertRaises(ValueError):
                grid.merge_cells(ref)
        with self.assertRaises(ValueError):
            grid.set_value("A1:C2", 4)
        with self.assertRaises(ValueError):
            grid.set_formula("D4", "1")
        self.assertEqual(["B2:D4"], grid.merged_cells)
        self.assertEqual({"B2": 3}, grid.values)
        self.assertEqual({}, grid.formulas)

    def test_edit_grouped_columns_preserves_neighbours_and_row_data(self) -> None:
        book = read_xlsx(SAMPLE)
        sheet = book.sheets["Blatt 1"]
        self.assertEqual(["A1:C1"], sheet.merged_cells)
        self.assertEqual(16.3516, sheet.column_widths["B"])
        self.assertEqual(20.05, sheet.row_heights[4])
        sheet.set_column_width("b", 21.5)
        sheet.set_row_height(4, 25)
        sheet.set_row_height(29, 33)
        sheet.set_value("B4", 9)
        output = BytesIO()
        book.save(output)
        book.save(output)
        restored = read_xlsx(output).sheets["Blatt 1"]
        self.assertEqual(16.3516, restored.column_widths["A"])
        self.assertEqual(21.5, restored.column_widths["B"])
        self.assertEqual(16.3516, restored.column_widths["C"])
        self.assertEqual(16.3516, restored.column_widths["XFD"])
        self.assertEqual(25, restored.row_heights[4])
        self.assertEqual(33, restored.row_heights[29])
        self.assertEqual(9, restored.values["B4"])
        with ZipFile(output) as archive:
            root = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            self.assertEqual([("1","1","1"), ("2","2","1"), ("3","3","1"), ("4","16384","1")],
                             [(c.get("min"), c.get("max"), c.get("style"))
                              for c in root.findall("{*}cols/{*}col")])

    def test_dimensions_on_empty_sheet_and_bounds(self) -> None:
        sheet = Grid()
        for column, width in (("XFE", 1), ("A1", 2), ("A", -1), ("B", 256), ("C", float("nan"))):
            with self.subTest(column=column), self.assertRaises(ValueError):
                sheet.set_column_width(column, width)
        for row, height in ((0, 3), (1048577, 1), (2, 410), (1, float("inf"))):
            with self.subTest(row=row), self.assertRaises(ValueError):
                sheet.set_row_height(row, height)
        sheet.set_column_width("XFD", 255)
        sheet.set_row_height(1048576, 409)
        output = BytesIO()
        save_xlsx(sheet, output)
        restored = read_xlsx(output).sheets["Sheet1"]
        self.assertEqual({"XFD": 255}, restored.column_widths)
        self.assertEqual({1048576: 409}, restored.row_heights)
        self.assertEqual({}, restored.values)

    def test_print_area_is_scoped_and_layout_updates_preserve_other_settings(self) -> None:
        book = create_workbook("First", "Bob's report")
        sheet = book.sheets["Bob's report"]
        sheet.set_print_layout(orientation="landscape", paper_size=9, fit_to_width=1,
                               fit_to_height=0, margins={"left": 0.3}, print_area="a1:g40")
        output = BytesIO()
        book.save(output)
        with ZipFile(output) as archive:
            root = ET.fromstring(archive.read("xl/workbook.xml"))
            area = root.find("{*}definedNames/{*}definedName")
            self.assertEqual({"name": "_xlnm.Print_Area", "localSheetId": "1"}, area.attrib)
            self.assertEqual("'Bob''s report'!$A$1:$G$40", area.text)
        loaded = read_xlsx(output)
        self.assertIsNone(loaded.sheets["First"].print_layout.print_area)
        loaded.sheets["Bob's report"].set_print_layout(orientation="portrait")
        loaded.save(output)
        layout = read_xlsx(output).sheets["Bob's report"].print_layout
        self.assertEqual("portrait", layout.orientation)
        self.assertEqual(9, layout.paper_size)
        self.assertEqual(1, layout.fit_to_width)
        self.assertEqual(0, layout.fit_to_height)
        self.assertEqual(0.3, layout.margins["left"])
        self.assertEqual("A1:G40", layout.print_area)

    def test_conditional_rules_on_loaded_unstyled_sheet(self) -> None:
        output = BytesIO()
        create_workbook().save(output)
        book = read_xlsx(output)
        sheet = book.sheets["Sheet1"]
        sheet.add_conditional_format("b2:b5", "=B2<0", fill=Fill("ff0000"), stop_if_true=True)
        sheet.add_conditional_format("B2:B5", "10", operator="greaterThan", font=Font(bold=True))
        book.save(output)
        book.save(output)
        loaded = read_xlsx(output)
        result = loaded.sheets["Sheet1"]
        self.assertEqual({}, result.styles)
        self.assertEqual(2, len(result.conditional_formats))
        first, second = result.conditional_formats
        self.assertEqual("B2:B5", first.range)
        self.assertEqual("expression", first.type)
        self.assertEqual(("B2<0",), first.formulas)
        self.assertTrue(first.stop_if_true)
        self.assertEqual(1, first.priority)
        self.assertEqual("FFFF0000", first.dxf.find(".//{*}bgColor").get("rgb"))
        self.assertEqual("cellIs", second.type)
        self.assertEqual("greaterThan", second.operator)
        self.assertEqual(("10",), second.formulas)
        self.assertEqual(2, second.priority)
        self.assertEqual("1", second.dxf.find(".//{*}b").get("val"))
        result.clear_conditional_formats()
        loaded.save(output)
        self.assertEqual([], read_xlsx(output).sheets["Sheet1"].conditional_formats)

    def test_invalid_layout_edits_preserve_original_bytes(self) -> None:
        book = read_xlsx(SAMPLE)
        sheet = book.sheets["Blatt 1"]
        with self.assertRaises(ValueError):
            sheet.set_print_layout(orientation="diagonal")
        with self.assertRaises(ValueError):
            sheet.set_print_layout(fit_to_width=1, scale=80)
        with self.assertRaises(ValueError):
            sheet.set_print_layout(margins={"top": -1}, print_area="A1:B5")
        with self.assertRaises(ValueError):
            sheet.add_conditional_format("A1", "=2+", fill=Fill("112233"))
        with self.assertRaises(ValueError):
            sheet.add_conditional_format("A1", "=TRUE")
        with self.assertRaises(ValueError):
            sheet.add_conditional_format("A1", "2", operator="invalid", font=Font(bold=True))
        output = BytesIO()
        book.save(output)
        self.assertEqual(SAMPLE.read_bytes(), output.getvalue())

    def test_clear_print_area_and_change_to_scale(self) -> None:
        book = create_workbook("Sales", "Costs")
        book.sheets["Sales"].set_print_layout(print_area="A1:A4", fit_to_width=1)
        book.sheets["Costs"].set_print_layout(print_area="B2:B4")
        output = BytesIO()
        book.save(output)
        loaded = read_xlsx(output)
        self.assertTrue(loaded.sheets["Sales"].print_layout.fit_to_page)
        loaded.sheets["Sales"].set_print_layout(print_area="", scale=90)
        loaded.save(output)
        restored = read_xlsx(output)
        layout = restored.sheets["Sales"].print_layout
        self.assertIsNone(layout.print_area)
        self.assertFalse(layout.fit_to_page)
        self.assertEqual(90, layout.scale)
        self.assertEqual("B2:B4", restored.sheets["Costs"].print_layout.print_area)

    def test_column_numbers_from_layout_records_must_be_in_sheet_bounds(self) -> None:
        from xlgrid.coordinates import column_name

        for index in (-1, 0, 16385):
            with self.subTest(index=index):
                with self.assertRaises(ValueError) as error:
                    column_name(index)
                self.assertEqual(f"Invalid column index: {index}", str(error.exception))
