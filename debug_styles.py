"""Run 'uv run debug_styles.py [output.xlsx] [--seed 42]' to inspect cell styles."""

import argparse
from io import BytesIO
from pathlib import Path
from random import Random
from secrets import randbits
from typing import Any, NamedTuple
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from xlgrid import Alignment, Border, Fill, Font, Workbook, read_xlsx


MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006"
NAVY = "16324B"
TEAL = "00766C"
CORAL = "C34338"


class Example(NamedTuple):
    group: str
    label: str
    value: float
    options: dict[str, Any]


def new_sheet(rows: list[Example]) -> Workbook:
    """Supply the populated cells that xlgrid needs before it can apply styles."""
    sheet = ET.Element("worksheet", xmlns=MAIN)
    views = ET.SubElement(sheet, "sheetViews")
    view = ET.SubElement(views, "sheetView", workbookViewId="0", showGridLines="0")
    ET.SubElement(view, "pane", ySplit="1", topLeftCell="A2", activePane="bottomLeft", state="frozen")
    columns = ET.SubElement(sheet, "cols")
    for i, width in enumerate(("19", "32", "18", "28"), 1):
        ET.SubElement(columns, "col", min=str(i), max=str(i), width=width, customWidth="1")

    data = ET.SubElement(sheet, "sheetData")
    def add_row(i: int, values: tuple[str, str, str | float, str | float]) -> None:
        height = "88" if values[1] == "Stacked" else "40"
        row = ET.SubElement(data, "row", r=str(i), ht=height, customHeight="1")
        for column, value in zip("ABCD", values, strict=True):
            cell = ET.SubElement(row, "c", r=f"{column}{i}")
            if isinstance(value, str):
                cell.set("t", "inlineStr")
                ET.SubElement(ET.SubElement(cell, "is"), "t").text = value
            else:
                ET.SubElement(cell, "v").text = str(value)

    add_row(1, ("Group", "Style", "Raw value", "Styled value"))
    for i, example in enumerate(rows, 2):
        add_row(i, (example.group, example.label, example.value, example.value))

    stream = BytesIO()
    with ZipFile(stream, "w", ZIP_DEFLATED) as archive:
        archive.writestr(
            "[Content_Types].xml",
            f'<Types xmlns="{PACKAGE}/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '</Types>',
        )
        archive.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{PACKAGE}/relationships">'
            f'<Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>',
        )
        archive.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>'
            '<sheet name="Styles" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        archive.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="{PACKAGE}/relationships">'
            f'<Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/>'
            '</Relationships>',
        )
        archive.writestr("xl/worksheets/sheet1.xml", ET.tostring(sheet, encoding="utf-8"))
    return read_xlsx(stream)


def build_workbook(seed: int) -> Workbook:
    rng = Random(seed)
    rows: list[Example] = []

    def sample(group: str, label: str, value: float | None = None, **style: object) -> None:
        if value is None:
            value = rng.randint(100, 999999) / 100
        rows.append(Example(group, label, value, style))

    diagonal = Border("dashed", "BB8C55")
    sample(
        "Combined", "All categories",
        font=Font(name="Georgia", size=15, color=NAVY, bold=True, italic=True,
                  underline="double", strike=True, script="superscript", outline=True, shadow=True),
        fill=Fill("A7DDD1", "lightGrid", "EEFAF6"),
        left=Border("thick", TEAL), right=Border("dotted", CORAL),
        top=Border("medium", NAVY), bottom=Border("double", NAVY),
        diagonal_up=diagonal, diagonal_down=diagonal,
        alignment=Alignment(horizontal="distributed", vertical="center", rotation=10,
                            indent=1, wrap_text=True, reading_order=1, justify_last_line=True),
        number_format='"USD "#,##0.00', locked=True, hidden=True,
    )
    for label, font in (
        ("Typeface, size and color", Font(name="Georgia", size=18, color=TEAL)),
        ("Bold", Font(bold=True)), ("Italic", Font(italic=True)),
        ("Strikethrough", Font(strike=True)), ("Outline", Font(outline=True)),
        ("Shadow", Font(shadow=True)), ("Superscript", Font(script="superscript")),
        ("Subscript", Font(script="subscript")),
    ):
        sample("Font", label, font=font)
    for line in ("none", "single", "double", "singleAccounting", "doubleAccounting"):
        sample("Underline", line, font=Font(underline=line))

    for pattern in (
        "none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal",
        "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal",
        "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625",
    ):
        sample("Fill", pattern, fill=Fill("8DC9C1", pattern, "F1FAF9"))

    for line in (
        "none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair",
        "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot",
    ):
        sample("Border", line, border=Border(line, TEAL))
    for edge in ("left", "right", "top", "bottom", "diagonal_up", "diagonal_down"):
        sample("Edge", edge, **{edge: Border("medium", CORAL)})

    for horizontal in ("general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"):
        sample("Horizontal", horizontal, alignment=Alignment(horizontal=horizontal))
    for vertical in ("top", "center", "bottom", "justify", "distributed"):
        sample("Vertical", vertical, alignment=Alignment(vertical=vertical))
    sample("Alignment", "Indent", alignment=Alignment(horizontal="left", indent=3))
    sample("Alignment", "Rotated +30", alignment=Alignment(rotation=30))
    sample("Alignment", "Rotated -30", alignment=Alignment(rotation=-30))
    sample("Alignment", "Stacked", rng.randint(100, 999), alignment=Alignment(rotation=255))
    sample("Alignment", "Right to left", alignment=Alignment(reading_order=2))
    sample("Alignment", "Justify last line",
           alignment=Alignment(horizontal="distributed", justify_last_line=True))
    sample("Alignment", "Wrap text", alignment=Alignment(wrap_text=True),
           number_format='"Total amount for this example is "0.00" units"')
    sample("Alignment", "Shrink to fit", font=Font(size=26),
           alignment=Alignment(shrink_to_fit=True), number_format='"Total amount "0.00" units"')

    for code in ('#,##0.00', '"$"#,##0.00', '0.00E+00', '# ?/?'):
        sample("Number format", code, number_format=code)
    sample("Number format", "Percentage", round(rng.random(), 4), number_format="0.00%")
    sample("Number format", "Date", rng.randint(44000, 47000), number_format="yyyy-mm-dd")
    sample("Number format", "Time", round(rng.random(), 5), number_format="hh:mm:ss")
    sample("Protection", "Unlocked", locked=False, hidden=False)
    sample("Protection", "Locked and hidden", locked=True, hidden=True)

    for i in range(rng.randint(4, 12)):
        sample("Random mix", f"Variant {i + 1}",
               font=Font(color="FFFFFF", size=rng.randint(10, 16), bold=rng.choice([True, False])),
               fill=Fill(rng.choice([TEAL, NAVY, CORAL, "643F86"])),
               alignment=Alignment(horizontal="center", vertical="center", rotation=rng.randint(-25, 25)),
               border=Border(rng.choice(["thin", "double", "dotted"]), NAVY))

    book = new_sheet(rows)
    sheet = book.sheets["Styles"]
    for column in "ABCD":
        sheet.set_style(f"{column}1", font=Font(bold=True, size=13, color="FFFFFF"),
                        fill=Fill(NAVY), alignment=Alignment(horizontal="center", vertical="center"))
    for i, example in enumerate(rows, 2):
        band = Fill("F0F6F8" if i % 2 == 0 else "FFFFFF")
        for column in "ABC":
            sheet.set_style(f"{column}{i}", font=Font(bold=column == "A", color=NAVY),
                            fill=band, alignment=Alignment(vertical="center"))
        sheet.set_style(f"D{i}", **example.options)
    return book


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", nargs="?", type=Path, default=Path("debug_styles.xlsx"))
    parser.add_argument("--seed", type=int, default=randbits(32), help="Repeat a previous run")
    args = parser.parse_args()
    book = build_workbook(args.seed)
    book.save(args.output)
    sheet = book.sheets["Styles"]
    restored = read_xlsx(args.output).sheets["Styles"]
    if restored.values != sheet.values or restored.styles.keys() != sheet.styles.keys():
        raise RuntimeError("Values or styled cell addresses changed during the round trip")
    for address, style in sheet.styles.items():
        saved = restored.styles[address]
        if saved.index != style.index or saved.number_format != style.number_format:
            raise RuntimeError(f"Style changed during the round trip at {address}")
    print(f"Wrote {args.output} with {len(sheet.values) // 4 - 1} examples (seed {args.seed})")


if __name__ == "__main__":
    main()
