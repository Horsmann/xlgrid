import unittest
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from xlgrid import Fill, read_xlsx


MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"


def workbook(rows: str, *, strings: str = "", styles: str = "") -> BytesIO:
    stream = BytesIO()
    with ZipFile(stream, "w", ZIP_DEFLATED) as archive:
        archive.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{PACKAGE}"><Relationship Id="book" '
            f'Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        archive.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>'
            '<sheet name="Costs" sheetId="2" r:id="data"/>'
            '<sheet name="Empty" sheetId="1" r:id="other"/>'
            "</sheets></workbook>",
        )
        parts = [
            ("other", "worksheet", "/xl/worksheets/other.xml"),
            ("data", "worksheet", "worksheets/costs.xml"),
        ]
        if strings:
            parts.append(("text", "sharedStrings", "text.xml"))
            archive.writestr("xl/text.xml", f'<sst xmlns="{MAIN}">{strings}</sst>')
        if styles:
            parts.append(("style", "styles", "styles.xml"))
            archive.writestr(
                "xl/styles.xml", f'<styleSheet xmlns="{MAIN}">{styles}</styleSheet>'
            )
        relationships = "".join(
            f'<Relationship Id="{key}" Type="{REL}/{kind}" Target="{path}"/>'
            for key, kind, path in parts
        )
        archive.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="{PACKAGE}">{relationships}</Relationships>',
        )
        for name, cells in (("costs", rows), ("other", "")):
            archive.writestr(
                f"xl/worksheets/{name}.xml",
                f'<worksheet xmlns="{MAIN}"><sheetData>{cells}</sheetData></worksheet>',
            )
    stream.seek(0)
    return stream


class ReaderTests(unittest.TestCase):
    def test_adds_a_styles_part_to_an_unstyled_workbook(self) -> None:
        source = workbook("<row><c><v>42</v></c><c><v>43</v></c></row>")
        with ZipFile(source, "a") as archive:
            archive.writestr(
                "[Content_Types].xml",
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
            )
        book = read_xlsx(source)
        book.sheets["Costs"].set_style("A1", fill=Fill("112233"), number_format="0.00")
        output = BytesIO()
        book.save(output)

        result = read_xlsx(output).sheets["Costs"]
        self.assertEqual({"A1": 42, "B1": 43}, result.values)
        self.assertEqual(["A1"], list(result.styles))
        style = result.styles["A1"]
        self.assertEqual("0.00", style.number_format)
        self.assertEqual("FF112233", style.fill.find(".//{*}fgColor").get("rgb"))
        with ZipFile(output) as archive:
            types = ET.fromstring(archive.read("[Content_Types].xml"))
            self.assertEqual("/xl/styles.xml", types.find("{*}Override").get("PartName"))
            root = ET.fromstring(archive.read("xl/styles.xml"))
            self.assertEqual("3", root.find("{*}fills").get("count"))
            self.assertEqual("2", root.find("{*}cellXfs").get("count"))

    def test_extracts_mwe_sample(self) -> None:
        book = read_xlsx(Path(__file__).parent / "resources" / "mwe_sample.xlsx")

        self.assertEqual(["Blatt 1", "Blatt 2"], list(book.sheets))
        sales = book.sheets["Blatt 1"]
        self.assertEqual(
            {
                "A1": "Tabelle 1",
                "B3": "Umsatz EUR", "C3": "Umsatz USD",
                "A4": 46023, "B4": 100,
                "A5": 46054, "B5": 200,
                "A6": 46082, "B6": 300,
                "A7": 46113, "B7": 400,
                "A8": 46143, "B8": 500,
                "A9": 46174, "B9": 600,
                "A10": 46204, "B10": 700,
                "A11": 46235, "B11": 800,
                "A12": 46266, "B12": 900,
                "A13": 46296, "B13": 1000,
                "A14": 46327, "B14": 1100,
                "A15": 46357, "B15": 1200,
            },
            sales.values,
        )
        self.assertEqual(
            {
                "C4": "=B4*'Blatt 2'!$B$4",
                "C5": "=B5*'Blatt 2'!$B$4",
                "C6": "=B6*'Blatt 2'!$B$4",
                "C7": "=B7*'Blatt 2'!$B$4",
                "C8": "=B8*'Blatt 2'!$B$4",
                "C9": "=B9*'Blatt 2'!$B$4",
                "C10": "=B10*'Blatt 2'!$B$4",
                "C11": "=B11*'Blatt 2'!$B$4",
                "C12": "=B12*'Blatt 2'!$B$4",
                "C13": "=B13*'Blatt 2'!$B$4",
                "C14": "=B14*'Blatt 2'!$B$4",
                "C15": "=B15*'Blatt 2'!$B$4",
            },
            sales.formulas,
        )
        self.assertEqual(
            {
                "A1": 2, "B1": 2, "C1": 2,
                "A2": 3, "B2": 3, "C2": 3,
                "A3": 4, "B3": 5, "C3": 6,
                "A4": 7, "B4": 8, "C4": 9,
                "A5": 7, "B5": 8, "C5": 9,
                "A6": 7, "B6": 8, "C6": 9,
                "A7": 7, "B7": 8, "C7": 10,
                "A8": 7, "B8": 8, "C8": 9,
                "A9": 7, "B9": 8, "C9": 9,
                "A10": 7, "B10": 8, "C10": 9,
                "A11": 7, "B11": 8, "C11": 10,
                "A12": 7, "B12": 8, "C12": 9,
                "A13": 7, "B13": 8, "C13": 9,
                "A14": 7, "B14": 8, "C14": 9,
                "A15": 7, "B15": 8, "C15": 9,
                "A16": 11, "B16": 12, "C16": 13,
                "A17": 11, "B17": 12, "C17": 13,
                "A18": 11, "B18": 12, "C18": 13,
                "A19": 11, "B19": 12, "C19": 13,
                "A20": 11, "B20": 12, "C20": 13,
                "A21": 11, "B21": 12, "C21": 13,
                "A22": 11, "B22": 12, "C22": 13,
                "A23": 11, "B23": 12, "C23": 13,
            },
            {address: style.index for address, style in sales.styles.items()},
        )

        title = sales.styles["A1"]
        self.assertEqual("Helvetica Neue", title.font.find("{*}name").get("val"))
        self.assertEqual("12", title.font.find("{*}sz").get("val"))
        self.assertEqual("8", title.font.find("{*}color").get("indexed"))
        self.assertEqual(
            {"horizontal": "center", "vertical": "center"},
            title.xf.find("{*}alignment").attrib,
        )
        self.assertIsNone(title.fill)
        self.assertIsNone(title.border)
        self.assertIsNone(title.base_xf)
        self.assertIsNone(title.rich_text)

        blank_header = sales.styles["A2"]
        self.assertEqual("9", blank_header.fill.find(".//{*}fgColor").get("indexed"))
        self.assertEqual("thin", blank_header.border.find("{*}bottom").get("style"))
        self.assertEqual("11", blank_header.border.find("{*}bottom/{*}color").get("indexed"))

        corner = sales.styles["A3"]
        self.assertEqual("12", corner.fill.find(".//{*}fgColor").get("indexed"))
        self.assertEqual("11", corner.border.find("{*}right/{*}color").get("indexed"))

        eur_header = sales.styles["B3"]
        self.assertEqual("49", eur_header.xf.get("numFmtId"))
        self.assertIsNone(eur_header.number_format)
        self.assertEqual("11", eur_header.border.find("{*}left/{*}color").get("indexed"))
        usd_header = sales.styles["C3"]
        self.assertEqual("49", usd_header.xf.get("numFmtId"))
        self.assertEqual("10", usd_header.border.find("{*}left/{*}color").get("indexed"))

        month = sales.styles["A4"]
        self.assertEqual("59", month.xf.get("numFmtId"))
        self.assertEqual("mmmm", month.number_format)
        self.assertEqual("1", month.font.find("{*}b").get("val"))
        self.assertEqual("10", month.font.find("{*}sz").get("val"))
        self.assertEqual("12", month.fill.find(".//{*}fgColor").get("indexed"))
        self.assertEqual(
            {"vertical": "top", "wrapText": "1"}, month.xf.find("{*}alignment").attrib
        )

        eur = sales.styles["B4"]
        self.assertEqual("General", eur.number_format)
        self.assertEqual("1", eur.font.find("{*}b").get("val"))
        self.assertIsNone(eur.fill)
        self.assertEqual("11", eur.border.find("{*}left/{*}color").get("indexed"))

        usd = sales.styles["C4"]
        self.assertEqual("General", usd.number_format)
        self.assertIsNone(usd.font.find("{*}i"))
        pattern = usd.fill.find("{*}patternFill")
        self.assertEqual("solid", pattern.get("patternType"))
        self.assertEqual("13", pattern.find("{*}fgColor").get("indexed"))
        self.assertEqual("1", pattern.find("{*}bgColor").get("auto"))
        self.assertEqual("thin", usd.border.find("{*}top").get("style"))
        self.assertEqual("1", sales.styles["C7"].font.find("{*}i").get("val"))
        self.assertEqual("1", sales.styles["C11"].font.find("{*}i").get("val"))

        self.assertEqual("0", sales.styles["A16"].xf.get("applyNumberFormat"))
        self.assertEqual("General", sales.styles["A16"].number_format)
        self.assertIsNone(sales.styles["B16"].font.find("{*}b"))
        self.assertIsNone(sales.styles["C16"].fill)
        self.assertEqual("thin", sales.styles["C16"].border.find("{*}right").get("style"))

        rates = book.sheets["Blatt 2"]
        self.assertEqual(
            {"A1": "Tabelle 1", "B3": "USD", "A4": "Wechselkurs", "B4": 1.07},
            rates.values,
        )
        self.assertEqual({}, rates.formulas)
        self.assertEqual(
            {
                "A1": 2, "B1": 2, "C1": 2, "D1": 2, "E1": 2,
                "A2": 3, "B2": 3, "C2": 3, "D2": 3, "E2": 3,
                "A3": 4, "B3": 5, "C3": 15, "D3": 15, "E3": 15,
                "A4": 16, "B4": 17, "C4": 13, "D4": 13, "E4": 13,
                "A5": 11, "B5": 12, "C5": 13, "D5": 13, "E5": 13,
                "A6": 11, "B6": 12, "C6": 13, "D6": 13, "E6": 13,
                "A7": 11, "B7": 12, "C7": 13, "D7": 13, "E7": 13,
                "A8": 11, "B8": 12, "C8": 13, "D8": 13, "E8": 13,
                "A9": 11, "B9": 12, "C9": 13, "D9": 13, "E9": 13,
                "A10": 11, "B10": 12, "C10": 13, "D10": 13, "E10": 13,
                "A11": 11, "B11": 12, "C11": 13, "D11": 13, "E11": 13,
            },
            {address: style.index for address, style in rates.styles.items()},
        )

        blank_column = rates.styles["C3"]
        self.assertEqual("General", blank_column.number_format)
        self.assertEqual("11", blank_column.border.find("{*}top/{*}color").get("indexed"))

        label = rates.styles["A4"]
        self.assertEqual("49", label.xf.get("numFmtId"))
        self.assertIsNone(label.number_format)
        self.assertEqual("1", label.font.find("{*}b").get("val"))
        self.assertEqual("12", label.fill.find(".//{*}fgColor").get("indexed"))
        self.assertEqual("11", label.border.find("{*}right/{*}color").get("indexed"))

        exchange_rate = rates.styles["B4"]
        self.assertEqual("General", exchange_rate.number_format)
        self.assertEqual("1", exchange_rate.xf.get("applyNumberFormat"))
        self.assertIsNone(exchange_rate.font.find("{*}b"))
        self.assertIsNone(exchange_rate.fill)
        self.assertEqual("thin", exchange_rate.border.find("{*}left").get("style"))

    def test_reads_sheets_in_workbook_order_and_separates_layers(self) -> None:
        book = read_xlsx(workbook("""
            <row r="2">
                <c r="A2"><v>12</v></c>
                <c r="B2"><v>1.5</v></c>
                <c r="C2" s="1"><f>A2*B2</f><v>17</v></c>
                <c r="D2"><f>SUM(A2:C2)</f><v/></c>
                <c r="E2" s="1"/>
                <c r="F2"/>
            </row>""", styles="""
            <numFmts><numFmt numFmtId="164" formatCode="0.000"/></numFmts>
            <fonts><font/><font><b/></font></fonts>
            <fills><fill><patternFill patternType="solid"/></fill></fills>
            <borders><border><left style="thin"/></border></borders>
            <cellStyleXfs><xf numFmtId="0"/></cellStyleXfs>
            <cellXfs><xf/><xf xfId="0" fontId="1" fillId="0" borderId="0" numFmtId="164">
                <alignment horizontal="right"/><protection locked="0"/>
            </xf></cellXfs>"""))

        self.assertEqual(["Costs", "Empty"], list(book.sheets))
        grid = book.sheets["Costs"]
        self.assertEqual({"A2": 12, "B2": 1.5}, grid.values)
        self.assertEqual({"C2": "=A2*B2", "D2": "=SUM(A2:C2)"}, grid.formulas)

        self.assertEqual(["C2", "E2"], list(grid.styles))
        style = grid.styles["C2"]
        self.assertEqual(style, grid.styles["E2"])
        self.assertEqual(1, style.index)
        self.assertEqual("164", style.xf.get("numFmtId"))
        self.assertEqual("right", style.xf.find("{*}alignment").get("horizontal"))
        self.assertEqual("0", style.xf.find("{*}protection").get("locked"))
        self.assertEqual("0.000", style.number_format)
        self.assertEqual("0", style.base_xf.get("numFmtId"))
        self.assertIsNotNone(style.font.find("{*}b"))
        self.assertEqual("solid", style.fill.find("{*}patternFill").get("patternType"))
        self.assertEqual("thin", style.border.find("{*}left").get("style"))

        empty = book.sheets["Empty"]
        self.assertEqual({}, empty.values)
        self.assertEqual({}, empty.formulas)
        self.assertEqual({}, empty.styles)

    def test_cell_types_rich_text_and_implicit_coordinates(self) -> None:
        grid = read_xlsx(workbook("""
            <row>
                <c t="s"><v>1</v></c>
                <c t="inlineStr"><is><t xml:space="preserve">  </t></is></c>
                <c t="b"><v>0</v></c><c t="b"><v>1</v></c>
                <c t="e"><v>#N/A</v></c><c t="d"><v>2026-01-02</v></c>
                <c t="str"><v/></c><c><v>0</v></c>
                <c r="Z1"><v>-2.5e2</v></c><c t="s"><v>0</v></c>
            </row>
            <row><c t="inlineStr"><is><r><rPr><i/></rPr><t>Hi</t></r></is></c></row>
            """, strings="""
            <si><t>plain</t></si>
            <si><r><rPr><b/></rPr><t>Net </t></r><r><t>cost</t></r>
            <rPh sb="0" eb="1"><t>phonetic</t></rPh></si>""")).sheets["Costs"]

        self.assertEqual(
            {"A1": "Net cost", "B1": "  ", "C1": False, "D1": True,
             "E1": "#N/A", "F1": "2026-01-02", "G1": "", "H1": 0,
             "Z1": -250.0, "AA1": "plain", "A2": "Hi"},
            grid.values,
        )
        self.assertIs(False, grid.values["C1"])
        self.assertIs(True, grid.values["D1"])
        self.assertIs(int, type(grid.values["H1"]))
        self.assertEqual(["A1", "A2"], list(grid.styles))
        self.assertIsNotNone(grid.styles["A1"].rich_text.find(".//{*}b"))
        self.assertIsNotNone(grid.styles["A2"].rich_text.find(".//{*}i"))

    def test_extracts_shared_formula_text_without_expanding_it(self) -> None:
        grid = read_xlsx(workbook("""
            <row><c t="str"><f t="shared" si="0" ref="A1:A2">LOWER(B1)</f>
            <v>hi</v></c></row>
            <row><c t="str"><f t="shared" si="0"/><v>bye</v></c></row>
            """)).sheets["Costs"]
        self.assertEqual({}, grid.values)
        self.assertEqual({"A1": "=LOWER(B1)", "A2": ""}, grid.formulas)

    def test_rejects_invalid_table_indexes(self) -> None:
        for cell in ('<c t="s"><v>-1</v></c>', '<c t="s"><v>1</v></c>', '<c s="3"/>'):
            with self.subTest(cell=cell), self.assertRaises(ValueError):
                read_xlsx(workbook(f"<row>{cell}</row>", strings="<si><t>x</t></si>"))

    def test_rejects_non_zip_input(self) -> None:
        with self.assertRaises(BadZipFile):
            read_xlsx(BytesIO(b"not an xlsx"))

    def test_only_unescaped_leading_equals_marks_a_text_formula(self) -> None:
        grid = read_xlsx(workbook("""
            <row>
                <c t="s"><v>0</v></c>
                <c t="s" s="1"><v>0</v></c>
                <c t="inlineStr"><is><t>'=1+2</t></is></c>
                <c t="str"><v> =1+2</v></c>
                <c t="inlineStr"><is><t>=unfinished(</t></is></c>
                <c><f>=A1 + B1</f><v>unused</v></c>
            </row>""", strings="<si><t>=1+2</t></si>",
            styles='<cellXfs><xf/><xf quotePrefix="1"/></cellXfs>',
        )).sheets["Costs"]
        self.assertEqual({"B1": "=1+2", "C1": "'=1+2", "D1": " =1+2"}, grid.values)
        self.assertEqual(
            {"A1": "=1+2", "E1": "=unfinished(", "F1": "=A1 + B1"}, grid.formulas
        )
