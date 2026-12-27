"""Embedded worksheet charts and their DrawingML anchors."""

from dataclasses import dataclass
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from .coordinates import CellRange, absolute_reference, column_name, position
from .layout import sheet_child
from .package import REL, editable_xml, link_part, relationships_for

_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/"
_C = "{" + _DRAWING + "chart}"
_A = "{" + _DRAWING + "main}"
_X = "{" + _DRAWING + "spreadsheetDrawing}"
_KINDS = ("column", "bar", "line", "pie", "area")


@dataclass(frozen=True)
class Chart:
    kind: str
    series: tuple[str, ...]
    anchor: str | None
    categories: str | None
    title: str | None

    @classmethod
    def create(
        cls, kind: str, values: str, anchor: str, categories: str | None, title: str | None,
    ) -> "Chart":
        if kind not in _KINDS:
            raise ValueError(f"Unsupported chart type: {kind}")
        position(anchor.upper())
        area = CellRange.parse(values)
        if kind == "pie" and area.left != area.right:
            raise ValueError("A pie chart requires one series")
        if categories is not None:
            labels = CellRange.parse(categories)
            if labels.left != labels.right or labels.bottom - labels.top != area.bottom - area.top:
                raise ValueError("Expected one category per data row")
            categories = categories.upper()
        series = tuple(
            f"{column_name(i)}{area.top}:{column_name(i)}{area.bottom}"
            for i in range(area.left, area.right + 1)
        )
        return cls(kind, series, anchor.upper(), categories, title or None)


def _relationship_id(node: ET.Element) -> str:
    return next(key for name, key in node.items() if name.endswith("}id"))


def read_charts(archive: ZipFile, path: str, root: ET.Element, sheet: str) -> list[Chart]:
    link = root.find("{*}drawing")
    if link is None:
        return []
    _, drawing_path = relationships_for(archive, path)[_relationship_id(link)]
    drawing = ET.fromstring(archive.read(drawing_path))
    if drawing.find(".//{*}chart") is None:
        return []
    targets = relationships_for(archive, drawing_path)

    def reference(text: str) -> str:
        name, _, address = text.rpartition("!")
        if name.strip("'").replace("''", "'") == sheet:
            return address.replace("$", "")
        return text

    charts = []
    for frame in drawing:
        link = frame.find(".//{*}chart")
        if link is None:
            continue
        _, target = targets[_relationship_id(link)]
        chart = ET.fromstring(archive.read(target))
        plot = chart.find("{*}chart/{*}plotArea")
        if plot is None:
            continue
        anchor = None
        start = frame.find("{*}from")
        if start is not None:
            col = int(start.findtext("{*}col", "0")) + 1
            row = int(start.findtext("{*}row", "0")) + 1
            anchor = f"{column_name(col)}{row}"
        title = "".join(t.text or "" for t in chart.findall("{*}chart/{*}title//{*}t"))
        kind = next((node.tag.split("}")[-1][:-5] for node in plot
                     if node.tag.endswith("Chart")), "unknown")
        direction = plot.find(".//{*}barDir")
        if kind == "bar" and direction is not None and direction.get("val") == "col":
            kind = "column"
        series = tuple(reference(f.text) for f in plot.findall(".//{*}ser/{*}val//{*}f") if f.text)
        labels = plot.findtext(".//{*}ser/{*}cat//{*}f")
        charts.append(Chart(kind, series, anchor, reference(labels) if labels else None, title or None))
    return charts


def _chart_xml(chart: Chart, sheet: str) -> ET.Element:
    root = ET.Element(_C + "chartSpace")
    body = ET.SubElement(root, _C + "chart")
    if chart.title:
        title = ET.SubElement(body, _C + "title")
        rich = ET.SubElement(ET.SubElement(title, _C + "tx"), _C + "rich")
        ET.SubElement(rich, _A + "bodyPr")
        ET.SubElement(rich, _A + "lstStyle")
        run = ET.SubElement(ET.SubElement(rich, _A + "p"), _A + "r")
        ET.SubElement(run, _A + "t").text = chart.title
    plot = ET.SubElement(body, _C + "plotArea")
    kind = "bar" if chart.kind == "column" else chart.kind
    graph = ET.SubElement(plot, _C + kind + "Chart")
    if kind == "bar":
        ET.SubElement(graph, _C + "barDir", val="col" if chart.kind == "column" else "bar")
        ET.SubElement(graph, _C + "grouping", val="clustered")
    elif kind == "pie":
        ET.SubElement(graph, _C + "varyColors", val="1")
    else:
        ET.SubElement(graph, _C + "grouping", val="standard")
    for i, address in enumerate(chart.series):
        series = ET.SubElement(graph, _C + "ser")
        ET.SubElement(series, _C + "idx", val=str(i))
        ET.SubElement(series, _C + "order", val=str(i))
        if chart.categories:
            cat = ET.SubElement(ET.SubElement(series, _C + "cat"), _C + "strRef")
            ET.SubElement(cat, _C + "f").text = absolute_reference(sheet, chart.categories)
        val = ET.SubElement(ET.SubElement(series, _C + "val"), _C + "numRef")
        ET.SubElement(val, _C + "f").text = absolute_reference(sheet, address)
    if kind != "pie":
        horizontal = chart.kind == "bar"
        for axis_type, key, other, side in (
            ("catAx", "1", "2", "l" if horizontal else "b"),
            ("valAx", "2", "1", "b" if horizontal else "l"),
        ):
            ET.SubElement(graph, _C + "axId", val=key)
            axis = ET.SubElement(plot, _C + axis_type)
            ET.SubElement(axis, _C + "axId", val=key)
            ET.SubElement(ET.SubElement(axis, _C + "scaling"), _C + "orientation", val="minMax")
            ET.SubElement(axis, _C + "axPos", val=side)
            ET.SubElement(axis, _C + "crossAx", val=other)
    if len(chart.series) > 1 or kind == "pie":
        ET.SubElement(ET.SubElement(body, _C + "legend"), _C + "legendPos", val="r")
    return root


def _anchor(drawing: ET.Element, address: str, rel_id: str) -> None:
    col, row = position(address)
    index = 1 + max((int(n.attrib["id"]) for n in drawing.findall(".//{*}cNvPr")), default=0)
    anchor = ET.SubElement(drawing, _X + "oneCellAnchor")
    start = ET.SubElement(anchor, _X + "from")
    for key, value in (("col", col - 1), ("colOff", 0), ("row", row - 1), ("rowOff", 0)):
        ET.SubElement(start, _X + key).text = str(value)
    # DrawingML uses 914400 English Metric Units per inch.
    ET.SubElement(anchor, _X + "ext", cx="5486400", cy="3200400")
    frame = ET.SubElement(anchor, _X + "graphicFrame", macro="")
    props = ET.SubElement(frame, _X + "nvGraphicFramePr")
    ET.SubElement(props, _X + "cNvPr", id=str(index), name=f"Chart {index}")
    ET.SubElement(props, _X + "cNvGraphicFramePr")
    transform = ET.SubElement(frame, _X + "xfrm")
    ET.SubElement(transform, _A + "off", x="0", y="0")
    ET.SubElement(transform, _A + "ext", cx="0", cy="0")
    data = ET.SubElement(ET.SubElement(frame, _A + "graphic"), _A + "graphicData",
                         uri=_DRAWING + "chart")
    ET.SubElement(data, _C + "chart", {f"{{{REL}}}id": rel_id})
    ET.SubElement(anchor, _X + "clientData")


def write_charts(
    parts: dict[str, ET.Element], archive: ZipFile | None, path: str, sheet: str,
    charts: list[Chart],
) -> None:
    """Append charts, reusing any existing drawing and preserving unrelated relationships."""
    if not charts:
        return

    def add_part(source: str, kind: str, node: ET.Element) -> tuple[str, str]:
        index = 1
        target = f"xl/{kind}s/{kind}{index}.xml"
        while target in parts or (archive is not None and target in archive.NameToInfo):
            index += 1
            target = f"xl/{kind}s/{kind}{index}.xml"
        suffix = "drawingml.chart" if kind == "chart" else "drawing"
        mime = f"application/vnd.openxmlformats-officedocument.{suffix}+xml"
        return target, link_part(parts, archive, source, target, kind, mime, node)

    root = parts[path]
    link = root.find("{*}drawing")
    if link is None:
        drawing = ET.Element(_X + "wsDr")
        drawing_path, key = add_part(path, "drawing", drawing)
        sheet_child(root, "drawing").set(f"{{{REL}}}id", key)
    else:
        assert archive is not None
        _, drawing_path = relationships_for(archive, path)[_relationship_id(link)]
        drawing = editable_xml(archive.read(drawing_path))
        parts[drawing_path] = drawing
    for chart in charts:
        if chart.kind not in _KINDS or not chart.series or not chart.anchor:
            raise ValueError("Cannot export this chart separately from its workbook")
        _, key = add_part(drawing_path, "chart", _chart_xml(chart, sheet))
        _anchor(drawing, chart.anchor, key)
