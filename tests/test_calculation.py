import unittest
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from xlgrid import ExcelError, create_workbook, read_xlsx


class CalculationTests(unittest.TestCase):
    def test_typed_results_and_cross_sheet_dependencies(self) -> None:
        book = create_workbook("Bob's sales", "Rates")
        sheet = book.sheets["Bob's sales"]
        sheet.set_formula("B1", "=SUM(A1:A3)*rates!$B$1")
        sheet.set_value("A1", 2)
        sheet.set_formula("A2", "=A1+3")
        sheet.set_formula("B2", '=IF(B1>10,"High","Low")')
        sheet.set_formula("B3", "=B1>5")
        sheet.set_formula("B4", "=1/0")
        sheet.set_formula("B5", "=Z9+1")
        sheet.set_value("C1", "=1+2")
        sheet.set_formula("C2", "=C1")
        rates = book.sheets["Rates"]
        rates.set_formula("B1", "='Bob''s sales'!A1")
        book.recalculate()
        expected = {"A2": 5, "B1": 14, "B2": "High", "B3": True, "B4": "#DIV/0!",
                    "B5": 1, "C2": "=1+2"}
        self.assertEqual(expected, sheet.cached_values)
        self.assertEqual({"B1": 2}, rates.cached_values)
        output = BytesIO()
        book.save(output)
        restored = read_xlsx(output)
        result = restored.sheets["Bob's sales"]
        self.assertEqual(expected, result.cached_values)
        self.assertIs(True, result.cached_values["B3"])
        self.assertIsInstance(result.cached_values["B4"], ExcelError)
        self.assertEqual(sheet.formulas, result.formulas)
        self.assertEqual({"A1": 2, "C1": "=1+2"}, result.values)
        restored.sheets["Rates"].set_value("B1", 1)
        self.assertEqual({}, result.cached_values)
        restored.save(output)
        self.assertEqual({}, read_xlsx(output).sheets["Bob's sales"].cached_values)
        with ZipFile(output) as archive:
            root = ET.fromstring(archive.read("xl/workbook.xml"))
            self.assertEqual("1", root.find("{*}calcPr").get("fullCalcOnLoad"))

    def test_existing_cache_is_replaced_on_recalculation(self) -> None:
        book = read_xlsx(Path(__file__).parent / "resources" / "mwe_sample.xlsx")
        sheet = book.sheets["Blatt 1"]
        self.assertEqual(107, sheet.cached_values["C4"])
        book.sheets["Blatt 2"].set_value("B4", 2)
        book.recalculate()
        output = BytesIO()
        book.save(output)
        loaded = read_xlsx(output).sheets["Blatt 1"]
        self.assertEqual(200, loaded.cached_values["C4"])
        self.assertEqual(2400, loaded.cached_values["C15"])
        self.assertEqual("=B4*'Blatt 2'!$B$4", loaded.formulas["C4"])

    def test_cycle_leaves_no_partial_results(self) -> None:
        book = create_workbook()
        grid = book.sheets["Sheet1"]
        grid.set_formula("A1", "1")
        grid.set_formula("B1", "C1")
        grid.set_formula("C1", "B1")
        with self.assertRaises(ValueError):
            book.recalculate()
        self.assertEqual({}, grid.cached_values)

    def test_errors_are_distinct_from_literal_text_and_can_be_caught(self) -> None:
        book = create_workbook()
        grid = book.sheets["Sheet1"]
        grid.set_value("A1", ExcelError("#N/A"))
        grid.set_formula("B1", "=A1")
        grid.set_formula("B2", '="#N/A"')
        grid.set_formula("B3", "=IFERROR(B1,42)")
        grid.set_formula("B4", '=""')
        book.recalculate()
        output = BytesIO()
        book.save(output)
        values = read_xlsx(output).sheets["Sheet1"].cached_values
        self.assertEqual({"B1": "#N/A", "B2": "#N/A", "B3": 42, "B4": ""}, values)
        self.assertIsInstance(values["B1"], ExcelError)
        self.assertIs(type(values["B2"]), str)

    def test_replacing_formula_discards_obsolete_calculation_chain(self) -> None:
        source = BytesIO()
        with ZipFile(source, "w") as archive:
            archive.writestr("[Content_Types].xml",
                             '<Types><Override PartName="/xl/calcChain.xml"/></Types>')
            archive.writestr("xl/workbook.xml",
                             '<workbook xmlns:r="urn:r"><sheets><sheet name="One" r:id="a"/>'
                             '</sheets></workbook>')
            archive.writestr("xl/_rels/workbook.xml.rels",
                             '<Relationships><Relationship Id="a" Type="r/worksheet" Target="sheet.xml"/>'
                             '<Relationship Id="b" Type="r/calcChain" Target="calcChain.xml"/>'
                             '</Relationships>')
            archive.writestr("xl/sheet.xml",
                             '<worksheet><sheetData><row><c><f>1</f><v>1</v></c></row></sheetData></worksheet>')
            archive.writestr("xl/calcChain.xml", '<calcChain><c r="A1" i="1"/></calcChain>')
        book = read_xlsx(source)
        book.sheets["One"].set_value("A1", 2)
        book.save(source)
        with ZipFile(source) as archive:
            self.assertEqual(["[Content_Types].xml", "xl/workbook.xml",
                              "xl/_rels/workbook.xml.rels", "xl/sheet.xml"], archive.namelist())
            rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
            self.assertEqual(["a"], [rel.get("Id") for rel in rels])
            types = ET.fromstring(archive.read("[Content_Types].xml"))
            self.assertEqual([], list(types))
