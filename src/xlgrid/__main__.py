import argparse
import json
import sys
from xml.etree import ElementTree as ET

from .model import Grid
from .reader import read_xlsx


def _serialize(value: object) -> str | dict[str, object]:
    if isinstance(value, ET.Element):
        return ET.tostring(value, encoding="unicode")
    fields = {key: item for key, item in vars(value).items() if not key.startswith("_")}
    if isinstance(value, Grid):
        fields.update(
            values=value._values,
            formulas=value._formulas,
            styles=value._styles,
            cached_values=value._cached_values,
            merged_cells=value.merged_cells,
            column_widths=value.column_widths,
            row_heights=value.row_heights,
            conditional_formats=value.conditional_formats,
            print_layout=value.print_layout,
        )
    return fields


def main() -> None:
    parser = argparse.ArgumentParser(description="Read XLSX worksheet layers as JSON.")
    parser.add_argument("workbook", help="Path to an .xlsx file")
    args = parser.parse_args()
    json.dump(read_xlsx(args.workbook), sys.stdout, default=_serialize, indent=2)
    print()


if __name__ == "__main__":
    main()
