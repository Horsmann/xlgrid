import unittest
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from xlgrid import Alignment, Border, Fill, Font, read_xlsx


SAMPLE = Path(__file__).parent / "resources" / "mwe_sample.xlsx"


class StyleTests(unittest.TestCase):
    def test_round_trip_cell_styles(self) -> None:
        book = read_xlsx(SAMPLE)
        sales = book.sheets["Blatt 1"]
        rates = book.sheets["Blatt 2"]

        sales.set_style(
            "A1",
            font=Font(name="Arial", size=16, bold=True, color="#123456", underline="double"),
            alignment=Alignment(horizontal="left", vertical="center", indent=2),
        )
        sales.set_style("A4", number_format="yyyy-mm-dd")
        sales.set_style(
            "B4",
            font=Font(bold=False, italic=True, strike=True, script="superscript"),
            fill=Fill("FFCC00"),
            border=Border("thin", "333333"),
            bottom=Border("double", "0000FF"),
            number_format='#,##0.00 "EUR"',
        )
        sales.set_style("B4", alignment=Alignment(wrap_text=True, rotation=-30))
        sales.set_style(
            "C4", fill=Fill("00FF00", "darkGrid", "FFFFFF"), locked=True, hidden=True
        )
        rates.set_style(
            "B4", number_format="0.00%", locked=False,
            alignment=Alignment(horizontal="right", shrink_to_fit=True),
        )
        self.assertEqual("yyyy-mm-dd", sales.styles["A4"].number_format)
        self.assertEqual("mmmm", sales.styles["A5"].number_format)

        output = BytesIO()
        book.save(output)
        output.seek(0)
        restored = read_xlsx(output)

        self.assertEqual(["Blatt 1", "Blatt 2"], list(restored.sheets))
        result = restored.sheets["Blatt 1"]
        self.assertEqual(sales.values, result.values)
        self.assertEqual(sales.formulas, result.formulas)
        self.assertEqual("=B4*'Blatt 2'!$B$4", result.formulas["C4"])

        title = result.styles["A1"]
        self.assertEqual("Arial", title.font.find("{*}name").get("val"))
        self.assertEqual("16", title.font.find("{*}sz").get("val"))
        self.assertEqual("1", title.font.find("{*}b").get("val"))
        self.assertEqual("FF123456", title.font.find("{*}color").get("rgb"))
        self.assertEqual("double", title.font.find("{*}u").get("val"))
        self.assertEqual(
            {"horizontal": "left", "vertical": "center", "indent": "2"},
            title.xf.find("{*}alignment").attrib,
        )
        self.assertEqual("Helvetica Neue", result.styles["B1"].font.find("{*}name").get("val"))
        self.assertEqual("yyyy-mm-dd", result.styles["A4"].number_format)
        self.assertEqual("mmmm", result.styles["A5"].number_format)

        amount = result.styles["B4"]
        self.assertEqual('#,##0.00 "EUR"', amount.number_format)
        self.assertEqual("0", amount.font.find("{*}b").get("val"))
        self.assertEqual("1", amount.font.find("{*}i").get("val"))
        self.assertEqual("1", amount.font.find("{*}strike").get("val"))
        self.assertEqual("superscript", amount.font.find("{*}vertAlign").get("val"))
        self.assertEqual("Helvetica Neue", amount.font.find("{*}name").get("val"))
        self.assertEqual("solid", amount.fill.find("{*}patternFill").get("patternType"))
        self.assertEqual("FFFFCC00", amount.fill.find(".//{*}fgColor").get("rgb"))
        self.assertEqual("thin", amount.border.find("{*}left").get("style"))
        self.assertEqual("FF333333", amount.border.find("{*}left/{*}color").get("rgb"))
        self.assertEqual("double", amount.border.find("{*}bottom").get("style"))
        self.assertEqual("FF0000FF", amount.border.find("{*}bottom/{*}color").get("rgb"))
        self.assertEqual(
            {"vertical": "top", "wrapText": "1", "textRotation": "120"},
            amount.xf.find("{*}alignment").attrib,
        )
        self.assertEqual("1", amount.xf.get("applyNumberFormat"))
        self.assertEqual("1", amount.xf.get("applyBorder"))
        self.assertEqual("1", amount.xf.get("applyFill"))
        self.assertEqual("1", result.styles["B5"].font.find("{*}b").get("val"))
        self.assertIsNone(result.styles["B5"].fill)

        computed = result.styles["C4"]
        self.assertEqual("darkGrid", computed.fill.find("{*}patternFill").get("patternType"))
        self.assertEqual("FF00FF00", computed.fill.find(".//{*}fgColor").get("rgb"))
        self.assertEqual("FFFFFFFF", computed.fill.find(".//{*}bgColor").get("rgb"))
        self.assertEqual("1", computed.xf.get("applyProtection"))
        self.assertEqual({"locked": "1", "hidden": "1"}, computed.xf.find("{*}protection").attrib)
        self.assertEqual("13", result.styles["C5"].fill.find(".//{*}fgColor").get("indexed"))

        second = restored.sheets["Blatt 2"]
        self.assertEqual(rates.values, second.values)
        self.assertEqual(rates.formulas, second.formulas)
        rate = second.styles["B4"]
        self.assertEqual("0.00%", rate.number_format)
        self.assertEqual("0", rate.xf.find("{*}protection").get("locked"))
        self.assertEqual("right", rate.xf.find("{*}alignment").get("horizontal"))
        self.assertEqual("1", rate.xf.find("{*}alignment").get("shrinkToFit"))

        with ZipFile(SAMPLE) as original, ZipFile(output) as saved:
            self.assertEqual(original.namelist(), saved.namelist())
            self.assertEqual(original.read("xl/theme/theme1.xml"), saved.read("xl/theme/theme1.xml"))

    def test_repeated_edits_preserve_unmodified_parts_and_reuse_styles(self) -> None:
        book = read_xlsx(SAMPLE)
        sheet = book.sheets["Blatt 1"]
        sheet.set_style("C4", diagonal_up=Border("dashed", "0055AA"))
        sheet.set_style("C5", diagonal_up=Border("dashed", "0055AA"))
        output = BytesIO()
        book.save(output)
        restored = read_xlsx(output)
        grid = restored.sheets["Blatt 1"]
        self.assertEqual(grid.styles["C4"].index, grid.styles["C5"].index)
        self.assertEqual("1", grid.styles["C4"].border.get("diagonalUp"))
        self.assertEqual("dashed", grid.styles["C4"].border.find("{*}diagonal").get("style"))

        grid.set_style("C4", font=Font(bold=True))
        restored.save(output)
        updated = read_xlsx(output).sheets["Blatt 1"]
        self.assertEqual("1", updated.styles["C4"].font.find("{*}b").get("val"))
        self.assertIsNone(updated.styles["C5"].font.find("{*}b"))
        self.assertEqual("1", updated.styles["C4"].border.get("diagonalUp"))
        with ZipFile(SAMPLE) as original, ZipFile(output) as saved:
            path = "xl/worksheets/sheet2.xml"
            self.assertEqual(original.read(path), saved.read(path))

    def test_style_missing_cells_by_address_or_single_cell_range(self) -> None:
        book = read_xlsx(SAMPLE)
        grid = book.sheets["Blatt 1"]
        grid.set_style("z999", fill=Fill("FFFFFF"))
        grid.set_style("Z1000:Z1000", fill=Fill("FFFFFF"))
        output = BytesIO()
        book.save(output)
        restored = read_xlsx(output).sheets["Blatt 1"]
        self.assertEqual({"Z999": {"value": None}, "Z1000": {"value": None}},
                         restored.read_range("Z999:Z1000"))
        self.assertEqual(restored.styles["Z999"].index, restored.styles["Z1000"].index)
        self.assertEqual("FFFFFFFF", restored.styles["Z999"].fill.find(".//{*}fgColor").get("rgb"))

    def test_rejects_bad_styles_without_changing_the_workbook(self) -> None:
        book = read_xlsx(SAMPLE)
        grid = book.sheets["Blatt 1"]
        with self.assertRaises(ValueError) as error:
            grid.set_style("B4", font=Font(bold=True), fill=Fill("invalid"))
        self.assertEqual("Invalid RGB or ARGB color: invalid", str(error.exception))
        with self.assertRaises(ValueError):
            grid.set_style("B4", alignment=Alignment(rotation=91))
        with self.assertRaises(ValueError):
            grid.set_style("B4", top=Border("invalid"))
        with self.assertRaises(ValueError) as error:
            grid.set_style("Z999", fill=Fill("invalid"))
        self.assertEqual("Invalid RGB or ARGB color: invalid", str(error.exception))
        output = BytesIO()
        book.save(output)
        self.assertEqual(SAMPLE.read_bytes(), output.getvalue())
