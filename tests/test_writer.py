import json
import os
import unittest
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from xlgrid import ExcelError, Fill, Font, Grid, create_workbook, read_xlsx, save_xlsx
from xlgrid.__main__ import _serialize


SAMPLE = Path(__file__).parent / "resources" / "mwe_sample.xlsx"


class WriterTests(unittest.TestCase):
    def test_partial_write_keeps_existing_workbook_and_cleans_up(self) -> None:
        def partial_write(path: Path, data: bytes) -> int:
            with path.open("wb") as stream:
                stream.write(data[:10])
            raise OSError("Disk full")

        with TemporaryDirectory() as folder:
            path = Path(folder) / "sales.xlsx"
            original = SAMPLE.read_bytes()
            path.write_bytes(original)
            with patch.object(Path, "write_bytes", partial_write), self.assertRaises(OSError) as error:
                create_workbook().save(path)
            self.assertEqual("Disk full", str(error.exception))
            self.assertEqual(original, path.read_bytes())
            self.assertEqual([path], list(path.parent.iterdir()))

    def test_failed_replace_leaves_existing_or_missing_destination_unchanged(self) -> None:
        with TemporaryDirectory() as folder:
            path = Path(folder) / "sales.xlsx"
            for existing in (False, True):
                with self.subTest(existing=existing):
                    if existing:
                        path.write_bytes(b"original")
                    with patch("os.replace", side_effect=PermissionError("Locked")):
                        with self.assertRaises(PermissionError) as error:
                            save_xlsx(Grid(), str(path))
                    self.assertEqual("Locked", str(error.exception))
                    self.assertEqual([path] if existing else [], list(path.parent.iterdir()))
                    if existing:
                        self.assertEqual(b"original", path.read_bytes())

    def test_save_rejects_directory_and_unwritable_file(self) -> None:
        with TemporaryDirectory() as folder:
            book = create_workbook()
            with self.assertRaises(IsADirectoryError):
                book.save(folder)
            path = Path(folder) / "sales.xlsx"
            path.write_bytes(b"original")
            with patch("os.access", return_value=False), self.assertRaises(PermissionError):
                book.save(path)
            self.assertEqual(b"original", path.read_bytes())
            self.assertEqual([path], list(path.parent.iterdir()))

    @unittest.skipUnless(hasattr(os, "mkfifo"), "Requires named pipes")
    def test_save_does_not_replace_a_named_pipe(self) -> None:
        with TemporaryDirectory() as folder:
            path = Path(folder) / "sales.xlsx"
            os.mkfifo(path)
            with self.assertRaises(ValueError) as error:
                create_workbook().save(path)
            self.assertEqual(f"Expected a regular file: {path}", str(error.exception))
            self.assertTrue(path.is_fifo())

    @unittest.skipUnless(os.name == "posix", "POSIX permissions and symbolic links")
    def test_replace_preserves_permissions_and_follows_symlinks(self) -> None:
        with TemporaryDirectory() as folder:
            path = Path(folder) / "sales.xlsx"
            link = path.with_name("link.xlsx")
            link.symlink_to(path.name)
            create_workbook().save(path)
            path.chmod(0o640)
            book = read_xlsx(link)
            book.sheets["Sheet1"].set_value("A1", 42)
            with path.open("rb") as old:
                book.save(link)
                self.assertEqual({}, read_xlsx(old).sheets["Sheet1"].values)
            self.assertTrue(link.is_symlink())
            self.assertEqual(0o640, path.stat().st_mode & 0o777)
            self.assertEqual({"A1": 42}, read_xlsx(path).sheets["Sheet1"].values)

    def test_loaded_cell_layers_reject_untracked_changes(self) -> None:
        book = read_xlsx(SAMPLE)
        grid = book.sheets["Blatt 1"]
        for name, address in (("values", "B4"), ("formulas", "C4"),
                              ("styles", "C4"), ("cached_values", "C4")):
            with self.subTest(layer=name):
                layer = getattr(grid, name)
                with self.assertRaises(TypeError):
                    layer[address] = None
                with self.assertRaises(TypeError):
                    del layer[address]
                with self.assertRaises(AttributeError):
                    setattr(grid, name, {})
        output = BytesIO()
        book.save(output)
        self.assertEqual(SAMPLE.read_bytes(), output.getvalue())

    def test_cell_views_follow_edits_and_recalculation(self) -> None:
        book = create_workbook()
        grid = book.sheets["Sheet1"]
        values, formulas = grid.values, grid.formulas
        styles, results = grid.styles, grid.cached_values
        grid.set_value("A1", 2)
        grid.set_formula("B1", "=A1*2")
        grid.set_style("A1", number_format="0.00")
        book.recalculate()
        self.assertEqual({"A1": 2}, values)
        self.assertEqual({"B1": "=A1*2"}, formulas)
        self.assertEqual("0.00", styles["A1"].number_format)
        self.assertEqual({"B1": 4}, results)
        grid.set_value("A1", 3)
        self.assertEqual({}, results)
        book.recalculate()
        self.assertEqual({"B1": 6}, results)

    def test_grid_copies_initial_mappings_and_exports_all_layers(self) -> None:
        initial = {"A1": 2}
        grid = Grid(values=initial, formulas={"A2": "=A1*2"}, cached_values={"A2": 4})
        initial["A1"] = 42
        data = json.loads(json.dumps(grid, default=_serialize))
        self.assertEqual({"A1": 2}, data["values"])
        self.assertEqual({"A2": "=A1*2"}, data["formulas"])
        self.assertEqual({"A2": 4}, data["cached_values"])
        self.assertEqual({}, data["styles"])

    def test_create_populate_and_save(self) -> None:
        book = create_workbook("Sales & tax", "Rates")
        sheet = book.sheets["Sales & tax"]
        sheet.set_style("c2", font=Font(bold=True), number_format="0.00")
        sheet.set_formula("C2", "B2*Rates!A1")
        sheet.set_value("b2", 12.5)
        sheet.set_value("A1", " Sales & tax ")
        sheet.set_style("D4", fill=Fill("#112233"))
        rates = book.sheets["Rates"]
        rates.set_value("A1", 2)
        rates.set_style("A1", font=Font(italic=True))

        self.assertEqual({"B2": 12.5, "A1": " Sales & tax "}, sheet.values)
        self.assertEqual({"C2": "=B2*Rates!A1"}, sheet.formulas)
        self.assertEqual({"C2", "D4"}, set(sheet.styles))
        self.assertEqual("0.00", sheet.styles["C2"].number_format)
        with TemporaryDirectory() as directory:
            path = Path(directory) / "sales.xlsx"
            book.save(path)
            restored = read_xlsx(path)
            with ZipFile(path) as archive:
                root = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
                self.assertEqual(
                    ["A1", "B2", "C2", "D4"],
                    [cell.get("r") for cell in root.findall(".//{*}c")],
                )
                self.assertEqual("B2*Rates!A1", root.findtext(".//{*}f"))

        self.assertEqual(["Sales & tax", "Rates"], list(restored.sheets))
        result = restored.sheets["Sales & tax"]
        self.assertEqual({"A1": " Sales & tax ", "B2": 12.5}, result.values)
        self.assertEqual({"C2": "=B2*Rates!A1"}, result.formulas)
        self.assertEqual({"C2", "D4"}, set(result.styles))
        self.assertEqual("0.00", result.styles["C2"].number_format)
        self.assertEqual("1", result.styles["C2"].font.find("{*}b").get("val"))
        self.assertEqual("FF112233", result.styles["D4"].fill.find(".//{*}fgColor").get("rgb"))
        other = restored.sheets["Rates"]
        self.assertEqual({"A1": 2}, other.values)
        self.assertEqual("1", other.styles["A1"].font.find("{*}i").get("val"))

    def test_empty_workbook_and_repeated_stream_saves(self) -> None:
        book = create_workbook()
        output = BytesIO()
        save_xlsx(book, output)
        self.assertEqual({"Sheet1": Grid()}, read_xlsx(output).sheets)
        sheet = book.sheets["Sheet1"]
        sheet.set_value("A1", 0)
        sheet.set_formula("A1", "=2+3")
        self.assertEqual({}, sheet.values)
        self.assertEqual({"A1": "=2+3"}, sheet.formulas)
        book.save(output)
        self.assertEqual({"A1": "=2+3"}, read_xlsx(output).sheets["Sheet1"].formulas)
        sheet.set_value("A1", False)
        self.assertEqual({}, sheet.formulas)
        self.assertIs(False, sheet.values["A1"])
        book.save(output)
        result = read_xlsx(output).sheets["Sheet1"]
        self.assertEqual({}, result.formulas)
        self.assertIs(False, result.values["A1"])

    def test_standalone_grid_values(self) -> None:
        grid = Grid()
        grid.set_value("A1", "")
        grid.set_value("B1", "=literal")
        grid.set_style("B1", font=Font(italic=True))
        grid.set_value("C1", ExcelError("#N/A"))
        grid.set_value("D1", True)
        grid.set_value("E1", "one\rtwo\r\nthree")
        grid.set_value("XFD1048576", 0)
        output = BytesIO()
        save_xlsx(grid, output)
        result = read_xlsx(output).sheets["Sheet1"]
        self.assertEqual(
            {
                "A1": "", "B1": "=literal", "C1": "#N/A", "D1": True,
                "E1": "one\rtwo\r\nthree", "XFD1048576": 0,
            },
            result.values,
        )
        self.assertIsInstance(result.values["C1"], ExcelError)
        self.assertIs(True, result.values["D1"])
        self.assertEqual({}, result.formulas)
        self.assertEqual("1", result.styles["B1"].font.find("{*}i").get("val"))

    def test_literal_formula_text_can_be_replaced_with_a_formula(self) -> None:
        grid = Grid()
        grid.set_value("A1", "=2+3")
        grid.set_style("A1", font=Font(bold=True))
        grid.set_formula("A1", "=2+3")
        output = BytesIO()
        save_xlsx(grid, output)
        restored = read_xlsx(output).sheets["Sheet1"]
        self.assertEqual({}, restored.values)
        self.assertEqual({"A1": "=2+3"}, restored.formulas)
        self.assertEqual("0", restored.styles["A1"].xf.get("quotePrefix"))
        self.assertEqual("1", restored.styles["A1"].font.find("{*}b").get("val"))

    def test_update_loaded_workbook_and_insert_cells(self) -> None:
        book = read_xlsx(SAMPLE)
        sales = book.sheets["Blatt 1"]
        sales.set_value("C4", -100)
        sales.set_formula("A4", "=B4+1")
        sales.set_value("A1", "Revenue")
        sales.set_formula("Z25", "SUM(B4:B15)")
        sales.set_value("D4", 0)
        sales.set_style("D4", font=Font(bold=True))
        self.assertIsNone(sales.values.get("A4"))
        self.assertIsNone(sales.formulas.get("C4"))
        output = BytesIO()
        book.save(output)
        sales.set_value("Y25", 7)
        book.save(output)
        restored = read_xlsx(output).sheets["Blatt 1"]
        self.assertEqual(sales.values, restored.values)
        self.assertEqual(sales.formulas, restored.formulas)
        self.assertEqual(-100, restored.values["C4"])
        self.assertEqual("Revenue", restored.values["A1"])
        self.assertEqual("=B4+1", restored.formulas["A4"])
        self.assertEqual("=SUM(B4:B15)", restored.formulas["Z25"])
        self.assertEqual("mmmm", restored.styles["A4"].number_format)
        self.assertEqual("1", restored.styles["D4"].font.find("{*}b").get("val"))
        with ZipFile(output) as saved, ZipFile(SAMPLE) as original:
            path = "xl/worksheets/sheet2.xml"
            self.assertEqual(original.read(path), saved.read(path))
            root = ET.fromstring(saved.read("xl/worksheets/sheet1.xml"))
            self.assertEqual("A1:Z25", root.find("{*}dimension").get("ref"))
            self.assertEqual(["Y25", "Z25"], [
                cell.get("r") for cell in root.findall(".//{*}row[@r='25']/{*}c")
            ])
            self.assertIsNone(root.find(".//{*}c[@r='C4']/{*}f"))
            self.assertIsNone(root.find(".//{*}c[@r='A4']/{*}v"))

    def test_rejects_formula_syntax_errors_with_location(self) -> None:
        grid = Grid()
        for formula, detail in (
            ("=A1+", "at position 5. Expected an expression after '+'"),
            ("SUM(A1:A5", "at position 11. Expected ')'"),
            ("=SUM(A1;B1)", "at position 8. Use ',' between function arguments"),
            ("==A1", "at position 2. Expected an expression before '='"),
        ):
            with self.subTest(formula=formula):
                with self.assertRaises(ValueError) as error:
                    grid.set_formula("C1", formula)
                self.assertEqual(f"Invalid formula for C1 {detail}", str(error.exception))
        self.assertEqual({}, grid.formulas)

    def test_invalid_range_formula_preserves_loaded_workbook(self) -> None:
        book = read_xlsx(SAMPLE)
        sales = book.sheets["Blatt 1"]
        with self.assertRaises(ValueError) as error:
            sales.set_formula("B4:C4", "=1+*2")
        self.assertEqual(
            "Invalid formula for B4:C4 at position 4. Expected an expression before '*'",
            str(error.exception),
        )
        self.assertEqual(100, sales.values["B4"])
        self.assertEqual("=B4*'Blatt 2'!$B$4", sales.formulas["C4"])
        output = BytesIO()
        book.save(output)
        self.assertEqual(SAMPLE.read_bytes(), output.getvalue())

    def test_formula_validation_preserves_text_without_evaluating_it(self) -> None:
        grid = Grid()
        grid.set_formula("A1", "SUM('Other Sheet'!$B$2, 1)  ")
        grid.set_formula("A2", "=1/0")
        grid.set_value("A3", "=SUM(")
        output = BytesIO()
        save_xlsx(grid, output)
        restored = read_xlsx(output).sheets["Sheet1"]
        self.assertEqual(
            {"A1": "=SUM('Other Sheet'!$B$2, 1)  ", "A2": "=1/0"}, restored.formulas
        )
        self.assertEqual({"A3": "=SUM("}, restored.values)

    def test_rejects_invalid_edits_before_changing_layers(self) -> None:
        grid = Grid()
        grid.set_value("A1", 123)
        for address in ("", "A0", "XFE1", "A1048577"):
            with self.subTest(address=address), self.assertRaises(ValueError) as error:
                grid.set_value(address, 0)
            self.assertEqual(f"Invalid cell reference: {address}", str(error.exception))
        for formula in ("", "=", "  "):
            with self.subTest(formula=formula), self.assertRaises(ValueError) as error:
                grid.set_formula("A1", formula)
            self.assertEqual("Formula cannot be empty", str(error.exception))
        for value in (float("inf"), float("-inf"), float("nan")):
            with self.subTest(value=value), self.assertRaises(ValueError) as error:
                grid.set_value("A1", value)
            self.assertEqual("Cell numbers must be finite", str(error.exception))
        with self.assertRaises(TypeError) as error:
            grid.set_value("A1", None)
        self.assertEqual("Expected a number, string or boolean", str(error.exception))
        self.assertEqual({"A1": 123}, grid.values)
        self.assertEqual({}, grid.formulas)
        self.assertEqual({}, grid.styles)

    def test_sheet_names(self) -> None:
        for name in ("", "x" * 32, "A/B", "'A", "A'", "A:B"):
            with self.subTest(name=name), self.assertRaises(ValueError) as error:
                create_workbook(name)
            self.assertEqual(f"Invalid worksheet name: {name!r}", str(error.exception))
        with self.assertRaises(ValueError) as error:
            create_workbook("Sales", "sales")
        self.assertEqual("Duplicate worksheet name: sales", str(error.exception))

    def test_edit_values_without_adding_a_styles_part(self) -> None:
        original = create_workbook()
        sheet = original.sheets["Sheet1"]
        sheet.set_value("AA1", 1)
        sheet.set_formula("B3", "=AA1+1")
        output = BytesIO()
        original.save(output)

        book = read_xlsx(output)
        sheet = book.sheets["Sheet1"]
        sheet.set_value("Z1", 2)
        sheet.set_formula("A2", "Z1+AA1")
        sheet.set_value("B3", "Done")
        book.save(output)

        with ZipFile(output) as archive:
            self.assertEqual(
                ["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml",
                 "xl/_rels/workbook.xml.rels", "xl/worksheets/sheet1.xml"],
                archive.namelist(),
            )
            root = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            self.assertEqual(
                ["Z1", "AA1", "A2", "B3"],
                [cell.get("r") for cell in root.findall(".//{*}c")],
            )
        result = read_xlsx(output).sheets["Sheet1"]
        self.assertEqual({"Z1": 2, "AA1": 1, "B3": "Done"}, result.values)
        self.assertEqual({"A2": "=Z1+AA1"}, result.formulas)
        self.assertEqual({}, result.styles)

    def test_rejects_invalid_text_before_saving(self) -> None:
        grid = Grid()
        with self.assertRaises(ValueError) as error:
            grid.set_value("A1", "a\x00b")
        self.assertEqual("Invalid XML character in cell text", str(error.exception))
        with self.assertRaises(ValueError) as error:
            grid.set_formula("A1", "=\x00")
        self.assertEqual("Invalid XML character in formula", str(error.exception))
        with self.assertRaises(TypeError) as error:
            grid.set_formula("A1", None)
        self.assertEqual("Expected a formula string", str(error.exception))
        self.assertEqual({}, grid.values)
        self.assertEqual({}, grid.formulas)
        self.assertEqual({}, grid.styles)
