"""Prepare CourseMeld layouts and embed complete local Arial fonts."""

import argparse
from pathlib import Path, PurePosixPath
import posixpath
import sys
from tempfile import TemporaryDirectory
from unicodedata import bidirectional
from uuid import UUID, NAMESPACE_URL, uuid5
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

from lxml import etree as ET

from arial_fonts import FAMILY, arial_faces
from course_delivery import CONTENT_TYPES, MAIN_TYPES, PACKAGE_RELATIONS, inspect_office, local_name, relationship_target


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RID = f"{{{REL}}}id"
WORD_INK = "000000"
WORD_SHADING = "F2F2F2"
ADDITION = "F79646"
WORD_CONTENT = "application/vnd.openxmlformats-officedocument.wordprocessingml"
WORD_FONT = "application/vnd.openxmlformats-officedocument.obfuscatedFont"
SLIDE_FONT = "application/x-fontdata"
WORD_STORY = {W + name for name in ("document", "styles", "hdr", "ftr", "comments", "footnotes", "endnotes")}
DRAWING_STYLES = {A + name for name in ("rPr", "defRPr", "endParaRPr")}
DRAWING_SHAPE_FILLS = {A + name for name in ("solidFill", "gradFill", "blipFill", "pattFill", "grpFill")}


class OfficePackage:
    def __init__(self, path):
        with ZipFile(path) as source:
            self.parts = {part.filename: source.read(part) for part in source.infolist() if not part.is_dir()}
        self.changed_xml = {}
        self.main = self.related("", "officeDocument")

    def xml(self, path):
        root = self.changed_xml.get(path)
        if root is None:
            root = ET.fromstring(self.parts[path], parser=ET.XMLParser(resolve_entities=False, no_network=True))
            self.changed_xml[path] = root
        return root

    @staticmethod
    def relation_path(source):
        if not source:
            return "_rels/.rels"
        path = PurePosixPath(source)
        return str(path.parent / "_rels" / (path.name + ".rels"))

    def relationships(self, source, create=False):
        name = self.relation_path(source)
        if name in self.parts or name in self.changed_xml:
            return self.xml(name)
        if create:
            root = ET.Element(PACKAGE_RELATIONS + "Relationships", nsmap={None: PACKAGE_RELATIONS[1:-1]})
            self.changed_xml[name] = root
            return root
        return ()

    def related(self, source, kind):
        for rel in self.relationships(source):
            if rel.get("Type", "").endswith("/" + kind) and rel.get("TargetMode") != "External":
                return relationship_target(source, rel.get("Target"))
        return None

    def target_for(self, source, relation_id):
        for rel in self.relationships(source):
            if rel.get("Id") == relation_id and rel.get("Type", "").endswith("/font"):
                if rel.get("TargetMode") != "External":
                    return relationship_target(source, rel.get("Target"))
        raise ValueError(f"missing embedded font relationship {relation_id!r} in {source}")

    def link(self, source, kind, target):
        relationships = self.relationships(source, create=True)
        kind_uri = f"{REL}/{kind}"
        used = set()
        for rel in relationships:
            used.add(rel.get("Id"))
            if rel.get("Type") == kind_uri and rel.get("TargetMode") != "External":
                if relationship_target(source, rel.get("Target")) == target:
                    return rel.get("Id")
        index = 1
        while f"rIdCourseMeld{index}" in used:
            index += 1
        relation_id = f"rIdCourseMeld{index}"
        ET.SubElement(
            relationships, PACKAGE_RELATIONS + "Relationship", Id=relation_id, Type=kind_uri,
            Target=posixpath.relpath(target, posixpath.dirname(source) or "."),
        )
        return relation_id

    def content_type(self, part, content_type):
        root = self.xml("[Content_Types].xml")
        name = "/" + part
        for override in root.findall(CONTENT_TYPES + "Override"):
            if override.get("PartName") == name:
                override.set("ContentType", content_type)
                return
        ET.SubElement(root, CONTENT_TYPES + "Override", PartName=name, ContentType=content_type)

    def save(self, output):
        with ZipFile(output, "w", compression=ZIP_DEFLATED) as archive:
            for name, data in self.parts.items():
                if name not in self.changed_xml:
                    archive.writestr(name, data)
            for name, root in self.changed_xml.items():
                archive.writestr(name, ET.tostring(root, encoding="UTF-8", xml_declaration=True))


def ordered(parent, child, after):
    index = 0
    for i, current in enumerate(parent):
        if current.tag in after:
            index = i + 1
    parent.insert(index, child)
    return child


def office_switch(node, key):
    return node is not None and node.get(key, "1").lower() not in {"false", "off", "0"}


def is_rtl_table(table, namespace):
    rtl = ltr = 0
    for text in table.iter(namespace + "t"):
        for character in text.text or "":
            direction = bidirectional(character)
            rtl += direction in {"R", "AL"}
            ltr += direction == "L"
    return rtl > ltr


def align_word_stories(package):
    stories = list(word_stories(package))
    styles = next((root for root in stories if root.tag == W + "styles"), None)
    style_index = {} if styles is None else {
        style.get(W + "styleId"): style for style in styles.findall(W + "style")
    }
    default_props = None if styles is None else styles.find(f"{W}docDefaults/{W}pPrDefault/{W}pPr")
    default_bidi = default_props is not None and office_switch(default_props.find(W + "bidi"), W + "val")

    def style_bidi(style_id):
        visited = set()
        while style_id in style_index and style_id not in visited:
            visited.add(style_id)
            style = style_index[style_id]
            flag = style.find(f"{W}pPr/{W}bidi")
            if flag is not None:
                return office_switch(flag, W + "val")
            based_on = style.find(W + "basedOn")
            style_id = None if based_on is None else based_on.get(W + "val")
        return default_bidi

    default_style = next((
        name for name, style in style_index.items()
        if style.get(W + "type") == "paragraph" and style.get(W + "default") in {"1", "true", "on"}
    ), None)
    for root in stories:
        for props in root.iter(W + "pPr"):
            alignment = props.find(W + "jc")
            if alignment is None or alignment.get(W + "val") != "right":
                continue
            bidi = props.find(W + "bidi")
            if bidi is not None:
                rtl = office_switch(bidi, W + "val")
            else:
                parent = props.getparent()
                style = props.find(W + "pStyle")
                style_id = parent.get(W + "styleId") or default_style
                rtl = style_bidi(style.get(W + "val") if style is not None else style_id)
            if rtl:
                alignment.set(W + "val", "start")

        for table in root.iter(W + "tbl"):
            if not is_rtl_table(table, W):
                continue
            props = table.find(W + "tblPr")
            if props is None:
                props = ET.Element(W + "tblPr")
                table.insert(0, props)
            direction = props.find(W + "bidiVisual")
            if direction is None:
                direction = ordered(props, ET.Element(W + "bidiVisual"), {
                    W + name for name in ("tblStyle", "tblpPr", "tblOverlap")
                })
            direction.set(W + "val", "1")


def color_brightness(color):
    value = color.get("val", "000000")
    r, g, b = bytes.fromhex(value)
    return (299 * r + 587 * g + 114 * b) / 1000


def prepare_slide_layout(package):
    for path in package.parts:
        if not path.startswith("ppt/slides/") or not path.endswith(".xml"):
            continue
        root = package.xml(path)
        data = root.find(P + "cSld")
        if data is None:
            continue
        previous = data.find(P + "bg")
        if previous is not None:
            if previous.find(f".//{A}blip") is not None:
                raise ValueError(f"{path}: move background image into the slide as content before setting a white canvas")
            previous_color = previous.find(f"{P}bgPr/{A}solidFill/{A}srgbClr")
            if previous_color is not None and color_brightness(previous_color) < 128:
                for shape in data.findall(f"{P}spTree/{P}sp"):
                    props = shape.find(P + "spPr")
                    if props is not None and any(tag.tag in DRAWING_SHAPE_FILLS for tag in props):
                        continue
                    body = shape.find(P + "txBody")
                    if body is None:
                        continue
                    for style in body.iter(*DRAWING_STYLES):
                        color = style.find(f"{A}solidFill/{A}srgbClr")
                        if color is not None and color_brightness(color) >= 190:
                            color.set("val", "0F172A")
            data.remove(previous)
        background = ET.Element(P + "bg")
        fill = ET.SubElement(ET.SubElement(background, P + "bgPr"), A + "solidFill")
        ET.SubElement(fill, A + "srgbClr", val="FFFFFF")
        data.insert(0, background)

        for table in data.iter(A + "tbl"):
            if not is_rtl_table(table, A):
                continue
            props = table.find(A + "tblPr")
            if props is None:
                props = ET.Element(A + "tblPr")
                table.insert(0, props)
            props.set("rtl", "1")

def word_stories(package):
    for path in package.parts:
        if path.startswith("word/") and path.endswith(".xml"):
            root = package.xml(path)
            if root.tag in WORD_STORY:
                yield root


def word_part(package, kind, tag):
    part = package.related(package.main, kind)
    if part:
        return part, package.xml(part)
    part = posixpath.join(posixpath.dirname(package.main), f"{kind}.xml")
    root = ET.Element(W + tag, nsmap={"w": W[1:-1], "r": REL})
    package.changed_xml[part] = root
    package.link(package.main, kind, part)
    package.content_type(part, f"{WORD_CONTENT}.{kind}+xml")
    return part, root


def apply_word_design(package):
    _, styles = word_part(package, "styles", "styles")
    defaults = styles.find(W + "docDefaults")
    if defaults is None:
        defaults = ET.Element(W + "docDefaults")
        styles.insert(0, defaults)
    props = defaults.find(W + "rPrDefault")
    if props is None:
        props = ET.Element(W + "rPrDefault")
        defaults.insert(0, props)
    run = props.find(W + "rPr")
    if run is None:
        run = ET.SubElement(props, W + "rPr")
    if run.find(W + "rFonts") is None:
        run.insert(0, ET.Element(W + "rFonts"))
    if run.find(W + "color") is None:
        after = {W + name for name in (
            "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
            "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
        )}
        ordered(run, ET.Element(W + "color"), after)

    stories = list(word_stories(package))
    if styles not in stories:
        stories.append(styles)
    for root in stories:
        for fonts in root.iter(W + "rFonts"):
            if fonts.get(W + "ascii", "").lower() in {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings"}:
                continue
            for attribute in tuple(fonts.attrib):
                if local_name(attribute).lower() in {"asciitheme", "hansitheme", "cstheme"}:
                    del fonts.attrib[attribute]
            for key in ("ascii", "hAnsi", "cs"):
                fonts.set(W + key, FAMILY)
        for color in root.iter(W + "color"):
            for key in ("themeColor", "themeTint", "themeShade"):
                color.attrib.pop(W + key, None)
            output = ADDITION if color.get(W + "val", "").upper() == ADDITION else WORD_INK
            color.set(W + "val", output)
        for shade in root.iter(W + "shd"):
            if shade.get(W + "val") == "nil":
                continue
            fill = shade.get(W + "fill", "auto").upper()
            if fill not in {"AUTO", "FFFFFF"} or shade.get(W + "themeFill"):
                for key in ("themeFill", "themeFillTint", "themeFillShade", "themeColor", "themeTint", "themeShade"):
                    shade.attrib.pop(W + key, None)
                shade.set(W + "val", "clear")
                shade.set(W + "fill", WORD_SHADING)
        for group in root.iter(*(W + tag for tag in ("pBdr", "tblBorders", "tcBorders", "pgBorders"))):
            for border in group:
                if border.get(W + "val") not in {"nil", "none"}:
                    for key in ("themeColor", "themeTint", "themeShade"):
                        border.attrib.pop(W + key, None)
                    border.set(W + "color", WORD_INK)


def obfuscate(data, key):
    mask = key.bytes[::-1]
    return bytes(value ^ mask[index % 16] for index, value in enumerate(data[:32])) + data[32:]


def remove_legacy_course_fonts(package, source, container, slide=False):
    retired = {}
    relationships = package.relationships(source)
    for rel in tuple(relationships):
        if rel.get("Type") == f"{REL}/font" and rel.get("TargetMode") != "External":
            target = relationship_target(source, rel.get("Target"))
            if PurePosixPath(target).name.startswith("CourseMeld-IBMPlex"):
                retired[rel.get("Id")] = target
                relationships.remove(rel)
    if not retired:
        return
    for item in tuple(container):
        faces = [face for face in item if face.get(RID) in retired]
        for face in faces:
            item.remove(face)
        if slide and faces and len(item) == 1:
            container.remove(item)
    types = package.xml("[Content_Types].xml")
    for target in retired.values():
        package.parts.pop(target, None)
        for override in types.findall(CONTENT_TYPES + "Override"):
            if override.get("PartName") == "/" + target:
                types.remove(override)


def embed_word_fonts(package, faces):
    table_path, table = word_part(package, "fontTable", "fonts")
    _, settings = word_part(package, "settings", "settings")
    prior = {W + name for name in (
        "writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime",
        "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText",
        "printFractionalCharacterWidth", "printFormsData",
    )}
    for flag, value in (("embedTrueTypeFonts", "1"), ("embedSystemFonts", "1"), ("saveSubsetFonts", "0")):
        node = settings.find(W + flag)
        if node is None:
            node = ordered(settings, ET.Element(W + flag), prior)
        node.set(W + "val", value)
        prior.add(W + flag)

    remove_legacy_course_fonts(package, table_path, table)
    font = next((item for item in table.findall(W + "font") if item.get(W + "name") == FAMILY), None)
    if font is None:
        font = ET.SubElement(table, W + "font", {W + "name": FAMILY})
    for child in tuple(font):
        if local_name(child.tag).startswith("embed"):
            font.remove(child)
    for face, (ttf, _) in faces.items():
        basename = f"{FAMILY}-{face}"
        part = posixpath.join(posixpath.dirname(table_path), "fonts", f"CourseMeld-{basename}.odttf")
        key = uuid5(NAMESPACE_URL, "https://github.com/wip-bunker-42/CourseMeld/" + basename)
        package.parts[part] = obfuscate(ttf, key)
        package.content_type(part, WORD_FONT)
        ET.SubElement(font, W + f"embed{face}", {
            W + "fontKey": "{" + str(key).upper() + "}",
            W + "subsetted": "0",
            RID: package.link(table_path, "font", part),
        })


def select_slide_fonts(package):
    for path in package.parts:
        if not path.startswith("ppt/") or not path.endswith(".xml"):
            continue
        root = package.xml(path)
        for run in root.iter(A + "r", A + "fld"):
            if run.find(A + "rPr") is None:
                run.insert(0, ET.Element(A + "rPr"))
        for properties in root.iter(*DRAWING_STYLES):
            for name, following in (
                ("latin", {"ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "extLst"}),
                ("cs", {"sym", "hlinkClick", "hlinkMouseOver", "extLst"}),
            ):
                font = properties.find(A + name)
                if font is None:
                    index = next((i for i, item in enumerate(properties) if local_name(item.tag) in following),
                                 len(properties))
                    font = ET.Element(A + name)
                    properties.insert(index, font)
                font.set("typeface", FAMILY)
        for scheme in root.iter(A + "fontScheme"):
            for font in scheme.iter(A + "latin", A + "cs", A + "font"):
                if font.tag in {A + "latin", A + "cs"} or font.get("script") == "Arab":
                    font.set("typeface", FAMILY)


def embed_slide_fonts(package, faces):
    root = package.xml(package.main)
    root.set("embedTrueTypeFonts", "1")
    root.set("saveSubsetFonts", "0")
    fonts = root.find(P + "embeddedFontLst")
    if fonts is None:
        fonts = ordered(root, ET.Element(P + "embeddedFontLst"), {
            P + name for name in ("sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst",
                                  "sldSz", "notesSz", "smartTags")
        })
    remove_legacy_course_fonts(package, package.main, fonts, slide=True)
    for item in tuple(fonts):
        font = item.find(P + "font")
        if font is not None and font.get("typeface") == FAMILY:
            fonts.remove(item)
    item = ET.SubElement(fonts, P + "embeddedFont")
    ET.SubElement(item, P + "font", typeface=FAMILY)
    for face, (_, eot) in faces.items():
        part = posixpath.join(posixpath.dirname(package.main), "fonts", f"CourseMeld-{FAMILY}-{face}.fntdata")
        package.parts[part] = eot
        package.content_type(part, SLIDE_FONT)
        tag = face[0].lower() + face[1:]
        ET.SubElement(item, P + tag, {RID: package.link(package.main, "font", part)})


def verify_full_fonts(package, suffix, faces):
    word = suffix == ".docx"
    if word:
        source = package.related(package.main, "fontTable")
        settings = package.related(package.main, "settings")
        if not source or not settings:
            raise ValueError("missing Word font table or embedding settings")
        settings = package.xml(settings)
        if not office_switch(settings.find(W + "embedTrueTypeFonts"), W + "val") or office_switch(
            settings.find(W + "saveSubsetFonts"), W + "val"
        ):
            raise ValueError("Word full-font embedding flags are missing")
        entries = {item.get(W + "name"): item for item in package.xml(source).findall(W + "font")}
    else:
        source = package.main
        root = package.xml(source)
        if root.get("embedTrueTypeFonts") not in {"1", "true"} or root.get("saveSubsetFonts") not in {"0", "false"}:
            raise ValueError("PowerPoint full-font embedding flags are missing")
        entries = {item.find(P + "font").get("typeface"): item
                   for item in root.findall(f"{P}embeddedFontLst/{P}embeddedFont") if item.find(P + "font") is not None}

    entry = entries.get(FAMILY)
    for face, (ttf, eot) in faces.items():
        tag = W + f"embed{face}" if word else P + face[0].lower() + face[1:]
        node = None if entry is None else entry.find(tag)
        if node is None:
            raise ValueError(f"missing full embedded font: {FAMILY} {face}")
        data = package.parts[package.target_for(source, node.get(RID))]
        if word:
            if office_switch(node, W + "subsetted") and node.get(W + "subsetted") is not None:
                raise ValueError(f"subsetted embedded font: {FAMILY} {face}")
            data = obfuscate(data, UUID(node.get(W + "fontKey", "")))
        if data != (ttf if word else eot):
            raise ValueError(f"embedded font differs from the complete local font: {FAMILY} {face}")


def prepare(source, output, final_design, font_dir):
    suffix = source.suffix.lower()
    if suffix != output.suffix.lower() or source.resolve() == output.resolve():
        raise ValueError("use a separate output file with the same Office extension")
    if suffix not in MAIN_TYPES:
        raise ValueError("use an editable Word or PowerPoint document")
    inspect_office(source, suffix)
    package = OfficePackage(source)
    root = package.xml(package.main)
    if root.tag != (W + "document" if suffix == ".docx" else P + "presentation"):
        raise ValueError("preparation expects the Word or PowerPoint Transitional Office format")
    if suffix == ".docx":
        align_word_stories(package)
        apply_word_design(package)
    else:
        prepare_slide_layout(package)
        select_slide_fonts(package)
    if final_design:
        faces = arial_faces(font_dir)
        (embed_word_fonts if suffix == ".docx" else embed_slide_fonts)(package, faces)
        verify_full_fonts(package, suffix, faces)
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as folder:
        candidate = Path(folder) / output.name
        package.save(candidate)
        inspect_office(candidate, suffix)
        candidate.replace(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    create = commands.add_parser("prepare", help="create a checked copy, preserving the input")
    create.add_argument("source", type=Path)
    create.add_argument("output", type=Path)
    create.add_argument("--final-design", action="store_true", help="fully embed local Arial TrueType faces")
    create.add_argument("--font-dir", type=Path, help="directory of licensed Arial TrueType files")
    verify = commands.add_parser("verify", help="verify complete Arial font parts created with prepare")
    verify.add_argument("files", type=Path, nargs="+")
    verify.add_argument("--font-dir", type=Path, help="directory of the original licensed Arial files")
    args = parser.parse_args()

    try:
        if args.command == "prepare":
            prepare(args.source, args.output, args.final_design, args.font_dir)
            print(f"PASS: {args.output.name}")
        else:
            faces = arial_faces(args.font_dir)
            for path in args.files:
                suffix = path.suffix.lower()
                inspect_office(path, suffix)
                verify_full_fonts(OfficePackage(path), suffix, faces)
                print(f"PASS: all four full Arial font faces in {path.name}")
    except (BadZipFile, ET.XMLSyntaxError, KeyError, OSError, ValueError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
