from pathlib import Path
import struct
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from uuid import UUID
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen

from test_course_delivery import write_document, write_presentation


SKILL = Path(__file__).resolve().parents[1] / "coursemeld"
SCRIPT = SKILL / "scripts" / "office_finish.py"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def write_test_fonts(directory, fs_type=8):
    for filename, style, flags in (
        ("arial.ttf", "Regular", 0x40), ("arialbd.ttf", "Bold", 0x20),
        ("ariali.ttf", "Italic", 1), ("arialbi.ttf", "Bold Italic", 0x21),
    ):
        builder = FontBuilder(1000, isTTF=True)
        glyphs = [".notdef", "A", "alef"]
        builder.setupGlyphOrder(glyphs)
        builder.setupCharacterMap({65: "A", 0x0627: "alef"})
        builder.setupGlyf({glyph: TTGlyphPen(None).glyph() for glyph in glyphs})
        builder.setupHorizontalMetrics({glyph: (500, 0) for glyph in glyphs})
        builder.setupHorizontalHeader(ascent=800, descent=-200)
        builder.setupNameTable({
            "familyName": "Arial", "styleName": style, "fullName": "Arial " + style,
            "psName": "Arial-Test-" + style.replace(" ", ""), "version": "Version 1.0",
        })
        builder.font["head"].macStyle = (flags >> 5 & 1) | ((flags & 1) << 1)
        builder.setupOS2(fsType=fs_type, fsSelection=flags, usWeightClass=700 if flags & 0x20 else 400,
                         sTypoAscender=800, sTypoDescender=-200, usWinAscent=800, usWinDescent=200)
        builder.setupPost()
        builder.save(directory / filename)


def edit_part(source, destination, part_name, edit):
    with ZipFile(source) as original, ZipFile(destination, "w") as updated:
        for name in original.namelist():
            data = original.read(name)
            if name == part_name:
                root = ET.fromstring(data)
                edit(root)
                data = ET.tostring(root)
            updated.writestr(name, data)


class OfficeFinishTests(unittest.TestCase):
    def run_tool(self, *arguments):
        return subprocess.run(
            [sys.executable, "-X", "utf8", str(SCRIPT), *map(str, arguments)],
            capture_output=True,
            text=True,
        )

    def test_rtl_uses_logical_start_but_ltr_and_center_stay_unchanged(self):
        with TemporaryDirectory() as folder:
            seed, source, output = (Path(folder, name) for name in ("seed.docx", "in.docx", "out.docx"))
            write_document(seed)
            with ZipFile(seed) as original, ZipFile(source, "w") as edited:
                for name in original.namelist():
                    data = original.read(name)
                    if name == "word/document.xml":
                        root = ET.fromstring(data)
                        body = root.find(f"{W}body")
                        body.remove(body[0])
                        for value, bidi in (("right", "1"), ("right", "0"), ("center", "1")):
                            para = ET.SubElement(body, f"{W}p")
                            ppr = ET.SubElement(para, f"{W}pPr")
                            ET.SubElement(ppr, f"{W}bidi", {f"{W}val": bidi})
                            ET.SubElement(ppr, f"{W}jc", {f"{W}val": value})
                            ET.SubElement(ET.SubElement(para, f"{W}r"), f"{W}t").text = "نص"
                        data = ET.tostring(root)
                    edited.writestr(name, data)
            result = self.run_tool("prepare", source, output)
            self.assertEqual(result.returncode, 0, result.stderr)
            with ZipFile(output) as prepared:
                root = ET.fromstring(prepared.read("word/document.xml"))
                self.assertEqual([node.get(f"{W}val") for node in root.iter(f"{W}jc")], ["start", "right", "center"])
                self.assertEqual([node.text for node in root.iter(f"{W}t")], ["نص", "نص", "نص"])

    def test_final_design_embeds_full_fonts_and_rejects_unprepared_files(self):
        with TemporaryDirectory() as folder:
            fonts = Path(folder, "fonts")
            fonts.mkdir()
            write_test_fonts(fonts)
            files = []
            for suffix, writer in (("docx", write_document), ("pptx", write_presentation)):
                source = Path(folder, f"in.{suffix}")
                output = Path(folder, f"out.{suffix}")
                writer(source)
                self.assertNotEqual(self.run_tool("verify", source, "--font-dir", fonts).returncode, 0)
                result = self.run_tool("prepare", source, output, "--final-design", "--font-dir", fonts)
                self.assertEqual(result.returncode, 0, result.stderr)
                files.append(output)

            result = self.run_tool("verify", *files, "--font-dir", fonts)
            self.assertEqual(result.returncode, 0, result.stderr)
            with ZipFile(files[0]) as word:
                table = ET.fromstring(word.read("word/fontTable.xml"))
                arial = next(font for font in table if font.get(f"{W}name") == "Arial")
                face = arial.find(f"{W}embedRegular")
                key = UUID(face.get(f"{W}fontKey")).bytes[::-1]
                font = word.read("word/fonts/CourseMeld-Arial-Regular.odttf")
                decoded = bytes(value ^ key[i % 16] for i, value in enumerate(font[:32])) + font[32:]
                self.assertEqual(decoded, (fonts / "arial.ttf").read_bytes())
            with ZipFile(files[1]) as slides:
                main = ET.fromstring(slides.read("ppt/presentation.xml"))
                self.assertEqual(main.get("saveSubsetFonts"), "0")
                binary = slides.read("ppt/fonts/CourseMeld-Arial-Regular.fntdata")
                total, face_size, _, flags = struct.unpack_from("<4I", binary)
                self.assertEqual(total, len(binary))
                self.assertEqual(binary[-face_size:], (fonts / "arial.ttf").read_bytes())
                self.assertFalse(flags & 1)
                self.assertEqual(len(main.find(f"{P}embeddedFontLst")), 1)

    def test_final_design_can_be_reapplied_without_duplicate_font_parts(self):
        with TemporaryDirectory() as folder:
            fonts = Path(folder, "fonts")
            fonts.mkdir()
            write_test_fonts(fonts)
            source, first, second = (Path(folder, name) for name in ("in.docx", "a.docx", "b.docx"))
            write_document(source)
            for before, after in ((source, first), (first, second)):
                result = self.run_tool("prepare", before, after, "--final-design", "--font-dir", fonts)
                self.assertEqual(result.returncode, 0, result.stderr)
            with ZipFile(first) as original, ZipFile(second) as updated:
                self.assertEqual(set(original.namelist()), set(updated.namelist()))
                self.assertEqual(original.read("word/_rels/fontTable.xml.rels"), updated.read("word/_rels/fontTable.xml.rels"))

    def test_preview_only_font_cannot_be_embedded_in_an_editable_delivery(self):
        with TemporaryDirectory() as folder:
            fonts = Path(folder, "fonts")
            fonts.mkdir()
            write_test_fonts(fonts, fs_type=4)
            source, output = Path(folder, "in.docx"), Path(folder, "out.docx")
            write_document(source)
            result = self.run_tool("prepare", source, output, "--final-design", "--font-dir", fonts)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("editable embedding", result.stderr)
            self.assertFalse(output.exists())

    def test_word_draft_uses_academic_palette_without_recoloring_additions(self):
        def add_styled_runs(root):
            paragraph = root.find(f".//{W}p")
            for text, color in (("Academic text", "0F172A"), ("Addition", "f79646")):
                run = ET.SubElement(paragraph, f"{W}r")
                props = ET.SubElement(run, f"{W}rPr")
                ET.SubElement(props, f"{W}rFonts", {f"{W}asciiTheme": "minorHAnsi"})
                ET.SubElement(props, f"{W}color", {f"{W}val": color})
                ET.SubElement(props, f"{W}shd", {f"{W}val": "clear", f"{W}fill": "DDEBF7"})
                ET.SubElement(run, f"{W}t").text = text
        with TemporaryDirectory() as folder:
            seed, source, output = (Path(folder, name) for name in ("seed.docx", "in.docx", "out.docx"))
            write_document(seed)
            edit_part(seed, source, "word/document.xml", add_styled_runs)
            result = self.run_tool("prepare", source, output)
            self.assertEqual(result.returncode, 0, result.stderr)
            with ZipFile(output) as prepared:
                root = ET.fromstring(prepared.read("word/document.xml"))
                self.assertEqual([n.get(f"{W}val") for n in root.iter(f"{W}color")], ["000000", "F79646"])
                self.assertEqual([n.get(f"{W}fill") for n in root.iter(f"{W}shd")], ["F2F2F2", "F2F2F2"])
                self.assertEqual([n.get(f"{W}cs") for n in root.iter(f"{W}rFonts")], ["Arial", "Arial"])

    def test_word_arabic_tables_keep_logical_cell_order(self):
        def add_tables(root):
            body = root.find(f"{W}body")
            for cells, direction in ((("الطلب", "زمن التجهيز", "8"), "0"),
                                     (("Order", "Preparation time", "8"), "0"),
                                     (("First", "Second"), "1")):
                table = ET.SubElement(body, f"{W}tbl")
                properties = ET.SubElement(table, f"{W}tblPr")
                ET.SubElement(properties, f"{W}bidiVisual", {f"{W}val": direction})
                row = ET.SubElement(table, f"{W}tr")
                for text in cells:
                    cell = ET.SubElement(row, f"{W}tc")
                    para = ET.SubElement(cell, f"{W}p")
                    ET.SubElement(ET.SubElement(para, f"{W}r"), f"{W}t").text = text

        with TemporaryDirectory() as folder:
            seed, source, output = (Path(folder, name) for name in ("seed.docx", "in.docx", "out.docx"))
            write_document(seed)
            edit_part(seed, source, "word/document.xml", add_tables)
            result = self.run_tool("prepare", source, output)
            self.assertEqual(result.returncode, 0, result.stderr)
            with ZipFile(output) as prepared:
                root = ET.fromstring(prepared.read("word/document.xml"))
                self.assertEqual([node.get(f"{W}val") for node in root.iter(f"{W}bidiVisual")], ["1", "0", "1"])
                self.assertEqual([n.text for n in root.findall(f".//{W}tc/{W}p/{W}r/{W}t")],
                                 ["الطلب", "زمن التجهيز", "8", "Order", "Preparation time", "8", "First", "Second"])

    def test_early_powerpoint_preparation_whitens_background_and_sets_arabic_table_direction(self):
        def add_layout(root):
            slide = root.find(f"{P}cSld")
            bg = ET.Element(f"{P}bg")
            fill = ET.SubElement(ET.SubElement(bg, f"{P}bgPr"), f"{A}solidFill")
            ET.SubElement(fill, f"{A}srgbClr", val="0F172A")
            slide.insert(0, bg)
            run = slide.find(f".//{A}r")
            props = run.find(f"{A}rPr")
            fill = ET.Element(f"{A}solidFill")
            ET.SubElement(fill, f"{A}srgbClr", val="FFFFFF")
            props.insert(0, fill)
            table = ET.SubElement(slide, f"{A}tbl")
            ET.SubElement(table, f"{A}tblPr", rtl="0")
            row = ET.SubElement(table, f"{A}tr")
            for text in ("الطلب", "زمن التجهيز", "12"):
                body = ET.SubElement(ET.SubElement(row, f"{A}tc"), f"{A}txBody")
                para = ET.SubElement(body, f"{A}p")
                ET.SubElement(ET.SubElement(para, f"{A}r"), f"{A}t").text = text

        with TemporaryDirectory() as folder:
            seed, source, output = (Path(folder, name) for name in ("seed.pptx", "in.pptx", "out.pptx"))
            write_presentation(seed)
            edit_part(seed, source, "ppt/slides/slide1.xml", add_layout)
            result = self.run_tool("prepare", source, output)
            self.assertEqual(result.returncode, 0, result.stderr)
            with ZipFile(output) as prepared:
                root = ET.fromstring(prepared.read("ppt/slides/slide1.xml"))
                self.assertEqual(root.find(f".//{P}bgPr/{A}solidFill/{A}srgbClr").get("val"), "FFFFFF")
                self.assertEqual(root.find(f".//{A}rPr/{A}solidFill/{A}srgbClr").get("val"), "0F172A")
                self.assertEqual(root.find(f".//{A}tblPr").get("rtl"), "1")
                self.assertEqual([n.text for n in root.findall(f".//{A}tc/{A}txBody/{A}p/{A}r/{A}t")],
                                 ["الطلب", "زمن التجهيز", "12"])
                faces = [n for n in root.iter() if n.tag in {f"{A}cs", f"{A}latin"}]
                self.assertTrue(all(n.get("typeface") == "Arial" for n in faces))
                self.assertIsNotNone(root.find(f".//{A}rPr/{A}cs"))
                self.assertNotIn("ppt/fonts/CourseMeld-Arial-Regular.fntdata", prepared.namelist())


if __name__ == "__main__":
    unittest.main()
