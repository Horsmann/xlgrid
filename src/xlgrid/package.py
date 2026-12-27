"""Shared XLSX package and relationship handling."""

import posixpath
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import ZipFile

REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006"


def relationship_path(source: str) -> str:
    folder, name = posixpath.split(source)
    return posixpath.join(folder, "_rels", name + ".rels")


def relationships_for(archive: ZipFile, source: str) -> dict[str, tuple[str, str]]:
    folder = posixpath.dirname(source)
    path = relationship_path(source)
    root = ET.fromstring(archive.read(path))
    targets = {}
    for rel in root.findall("{*}Relationship"):
        if rel.get("TargetMode") == "External":
            continue
        kind = rel.attrib["Type"].rsplit("/", 1)[-1]
        target = posixpath.normpath(posixpath.join(folder, rel.attrib["Target"]))
        targets[rel.attrib["Id"]] = (kind, target.lstrip("/"))
    return targets


def editable_xml(data: bytes) -> ET.Element:
    # ElementTree declares namespaces for tags and attributes, but drops those
    # referenced only in markup-compatibility values such as mc:Ignorable.
    prefixes: dict[str, str] = {}
    required: set[str] = set()
    compatibility = "{http://schemas.openxmlformats.org/markup-compatibility/"
    root: ET.Element
    for event, item in ET.iterparse(BytesIO(data), events=("start-ns", "end")):
        if event == "start-ns":
            prefix, uri = item
            prefixes[prefix] = uri
        else:
            root = item  # The root is the last element to close.
            for key, value in root.items():
                if key == "Requires" or key.startswith(compatibility):
                    required.update(token.split(":")[0] for token in value.split())
    for prefix in sorted(required):
        if prefix in prefixes and not prefix.startswith("ns"):
            root.set("xmlns:" + prefix, prefixes[prefix])
    return root


def edit_part(parts: dict[str, ET.Element], archive: ZipFile, path: str) -> ET.Element:
    if path not in parts:
        parts[path] = ET.fromstring(archive.read(path))
    return parts[path]


def link_part(
    parts: dict[str, ET.Element], archive: ZipFile | None, source: str, target: str,
    kind: str, mime: str, node: ET.Element,
) -> str:
    """Register a new package part and return its relationship ID in the source."""
    if target in parts or (archive is not None and target in archive.NameToInfo):
        raise ValueError(f"Part already exists at {target}")
    parts[target] = node
    if archive is None:
        types = parts["[Content_Types].xml"]
    else:
        types = edit_part(parts, archive, "[Content_Types].xml")
    ET.SubElement(types, types.tag.removesuffix("Types") + "Override",
                  PartName="/" + target, ContentType=mime)

    path = relationship_path(source)
    if path not in parts:
        if archive is not None and path in archive.NameToInfo:
            edit_part(parts, archive, path)
        else:
            parts[path] = ET.Element("Relationships", xmlns=PACKAGE + "/relationships")
    rels = parts[path]
    ids = {rel.attrib["Id"] for rel in rels}
    index = 1
    while f"rId{index}" in ids:
        index += 1
    rel_id = f"rId{index}"
    base = REL
    if kind == "styles":
        sheet = next(rel for rel in rels if rel.attrib["Type"].endswith("/worksheet"))
        base = sheet.attrib["Type"].rsplit("/", 1)[0]
    ET.SubElement(rels, rels.tag.removesuffix("s"), Id=rel_id, Type=f"{base}/{kind}",
                  Target=posixpath.relpath(target, posixpath.dirname(source)))
    return rel_id
