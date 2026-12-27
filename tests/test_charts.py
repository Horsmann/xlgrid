import unittest
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from xlgrid import Grid, create_workbook, read_xlsx, save_xlsx


class ChartTests(unittest.TestCase):
    def test_add_to_new_and_existing_drawings_without_duplication(self) -> None:
        book = create_workbook("Bob's sales", "Totals")
        sheet = book.sheets["Bob's sales"]
        sheet.set_value("B2:C5", 3)
        sheet.add_chart("column", "b2:c5", categories="a2:a5", anchor="e2", title="A & B")
        output = BytesIO()
        book.save(output)
        with ZipFile(output) as archive:
            original = archive.read("xl/charts/chart1.xml")
            root = ET.fromstring(original)
            self.assertEqual(["'Bob''s sales'!$B$2:$B$5", "'Bob''s sales'!$C$2:$C$5"],
                             [f.text for f in root.findall(".//{*}val/{*}numRef/{*}f")])
        loaded = read_xlsx(output)
        loaded.sheets["Bob's sales"].add_chart("pie", "C2:C5", anchor="E20")
        loaded.sheets["Totals"].add_chart("line", "A1:A4", anchor="D4")
        loaded.save(output)
        loaded.save(output)
        with ZipFile(output) as archive:
            self.assertEqual(original, archive.read("xl/charts/chart1.xml"))
            self.assertEqual(len(archive.namelist()), len(set(archive.namelist())))
        restored = read_xlsx(output)
        charts = restored.sheets["Bob's sales"].charts
        self.assertEqual(2, len(charts))
        self.assertEqual("column", charts[0].kind)
        self.assertEqual("A & B", charts[0].title)
        self.assertEqual("E2", charts[0].anchor)
        self.assertEqual(("B2:B5", "C2:C5"), charts[0].series)
        self.assertEqual("A2:A5", charts[0].categories)
        self.assertEqual("pie", charts[1].kind)
        self.assertEqual("E20", charts[1].anchor)
        self.assertEqual("line", restored.sheets["Totals"].charts[0].kind)

    def test_standalone_chart_and_invalid_ranges(self) -> None:
        grid = Grid()
        with self.assertRaises(ValueError):
            grid.add_chart("invalid", "A1:A2", anchor="D1")
        with self.assertRaises(ValueError):
            grid.add_chart("bar", "A1:A2", categories="B1:B3", anchor="D1")
        with self.assertRaises(ValueError):
            grid.add_chart("line", "A1:A2", anchor="XFE1")
        grid.add_chart("bar", "A1:A2", anchor="AA3")
        output = BytesIO()
        save_xlsx(grid, output)
        charts = read_xlsx(output).sheets["Sheet1"].charts
        self.assertEqual(1, len(charts))
        self.assertEqual("bar", charts[0].kind)
        self.assertEqual("AA3", charts[0].anchor)

    def test_registered_relationship_prefix_survives_chart_edit(self) -> None:
        from unittest.mock import patch

        output = BytesIO()
        with patch.dict(ET._namespace_map):
            ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            book = create_workbook()
            book.sheets["Sheet1"].add_chart("area", "A1:A5", anchor="B2")
            book.save(output)
            loaded = read_xlsx(output)
            loaded.sheets["Sheet1"].add_chart("pie", "C1:C5", anchor="B20")
            loaded.save(output)
            charts = read_xlsx(output).sheets["Sheet1"].charts
            self.assertEqual(["area", "pie"], [chart.kind for chart in charts])
