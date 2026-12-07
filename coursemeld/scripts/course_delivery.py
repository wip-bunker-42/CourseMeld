"""Check editable course files and assemble a verified delivery ZIP."""

import argparse
from pathlib import Path, PurePosixPath
import posixpath
import sys
from tempfile import TemporaryDirectory
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile


MAIN_TYPES = {
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
}
PACKAGE_RELATIONS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CONTENT_TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"
OFFICE_RELATION_NAMESPACES = {
    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "{http://purl.oclc.org/ooxml/officeDocument/relationships",
}
DIAGRAM_SHAPE = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}shape"


def local_name(tag):
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def relationship_target(part, target):
    path = unquote(urlsplit(target).path)
    if not path:
        return part
    if path.startswith("/"):
        return posixpath.normpath(path[1:])
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), path))


def inspect_office(stream, suffix):
    expected = MAIN_TYPES.get(suffix)
    if expected is None:
        raise ValueError("expected an editable Office file (.docx or .pptx)")

    try:
        with ZipFile(stream) as archive:
            names = archive.namelist()
            members = set(names)
            if len(names) != len(members):
                raise ValueError("duplicate parts in Office package")
            broken = archive.testzip()
            if broken:
                raise ValueError(f"invalid checksum for Office part: {broken}")

            xml = {}
            links = {}
            for name in names:
                if name.endswith((".xml", ".rels")):
                    try:
                        xml[name] = ET.fromstring(archive.read(name))
                    except ET.ParseError as error:
                        raise ValueError(f"invalid XML in {name}: {error}") from error
                if not name.endswith(".rels"):
                    continue

                relation_path = PurePosixPath(name)
                source = "" if name == "_rels/.rels" else str(
                    relation_path.parent.parent / relation_path.name.removesuffix(".rels")
                )
                linked = links.setdefault(source, {})
                for relation in xml[name].findall(f"{PACKAGE_RELATIONS}Relationship"):
                    relation_id = relation.get("Id")
                    if not relation_id or relation_id in linked:
                        raise ValueError(f"missing or duplicate Office relationship ID in {name}: {relation_id}")
                    raw_target = relation.get("Target", "")
                    external = relation.get("TargetMode") == "External"
                    target = raw_target if external else relationship_target(source, raw_target)
                    if not raw_target or (not external and target not in members):
                        raise ValueError(f"missing Office part {target} (from {name})")
                    linked[relation_id] = (target, relation.get("Type", ""), external)

            for name, root in xml.items():
                if not name.endswith(".xml"):
                    continue
                linked = links.get(name, {})
                for element in root.iter():
                    for attribute, relation_id in element.attrib.items():
                        namespace, _, kind = attribute.partition("}")
                        if namespace not in OFFICE_RELATION_NAMESPACES:
                            continue
                        if not relation_id and kind == "blip" and element.tag == DIAGRAM_SHAPE:
                            continue  # A SmartArt layout shape can omit its optional image.
                        if relation_id not in linked:
                            raise ValueError(f"missing Office relationship {relation_id!r} in {name} ({kind})")
                        if kind == "embed" and linked[relation_id][2]:
                            raise ValueError(f"external Office relationship {relation_id!r} used for an embed in {name}")

            main_parts = [
                path for path, kind, external in links.get("", {}).values()
                if kind.endswith("/officeDocument") and not external
            ]
            if len(main_parts) != 1:
                raise ValueError("expected one main Office document relationship")
            main_path = main_parts[0]
            types = xml.get("[Content_Types].xml")
            content_type = None if types is None else next(
                (
                    node.get("ContentType")
                    for node in types.findall(f"{CONTENT_TYPES}Override")
                    if unquote(node.get("PartName", "")).lstrip("/") == main_path
                ),
                None,
            )
            main = xml.get(main_path)
            if content_type != expected or main is None:
                raise ValueError("Office main document type does not match the file extension")

            if suffix == ".docx":
                if local_name(main.tag) != "document" or main.find("./{*}body") is None:
                    raise ValueError("Word document body is missing")
            else:
                slides = main.findall("./{*}sldIdLst/{*}sldId")
                if local_name(main.tag) != "presentation" or not slides:
                    raise ValueError("PowerPoint presentation has no slides")
                for slide in slides:
                    slide_id = next((value for key, value in slide.attrib.items() if key.endswith("}id")), None)
                    target, kind, external = links.get(main_path, {}).get(slide_id, ("", "", False))
                    slide_xml = xml.get(target)
                    if external or not kind.endswith("/slide") or slide_xml is None or local_name(slide_xml.tag) != "sld":
                        raise ValueError(f"invalid PowerPoint slide relationship: {slide_id}")
    except BadZipFile as error:
        raise ValueError("Office file is not a readable ZIP package") from error


def check_file(path):
    try:
        inspect_office(path, path.suffix.lower())
    except (OSError, ValueError, RuntimeError) as error:
        raise ValueError(f"{path.name}: {error}") from error


def pack_files(output, files):
    if output.suffix.lower() != ".zip":
        raise ValueError("delivery archive must have a .zip extension")
    if len({path.name.casefold() for path in files}) != len(files):
        raise ValueError("delivery files must have unique names")
    if any(path.resolve() == output.resolve() for path in files):
        raise ValueError("delivery archive cannot also be an input")

    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as temporary:
        candidate = Path(temporary) / output.name
        with ZipFile(candidate, "w", compression=ZIP_DEFLATED) as archive:
            for path in files:
                if not path.is_file():
                    raise ValueError(f"missing delivery file: {path.name}")
                archive.write(path, arcname=path.name)
        with ZipFile(candidate) as archive:
            broken = archive.testzip()
            if broken:
                raise ValueError(f"invalid checksum for delivery member: {broken}")
            for path in files:
                try:
                    with archive.open(path.name) as member:
                        inspect_office(member, path.suffix.lower())
                except (ValueError, RuntimeError) as error:
                    raise ValueError(f"{path.name}: {error}") from error
        candidate.replace(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    check = commands.add_parser("check", help="inspect DOCX/PPTX files before opening or rendering")
    check.add_argument("files", type=Path, nargs="+")
    pack = commands.add_parser("pack", help="create one ZIP from the approved DOCX/PPTX files")
    pack.add_argument("output", type=Path)
    pack.add_argument("files", type=Path, nargs="+")
    args = parser.parse_args()

    try:
        if args.command == "check":
            for path in args.files:
                check_file(path)
                print(f"PASS: {path.name}")
        else:
            pack_files(args.output, args.files)
            print(f"PASS: {args.output.name} ({len(args.files)} Office files)")
    except (ValueError, OSError, BadZipFile) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
