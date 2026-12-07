from pathlib import Path
import struct
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from uuid import UUID
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from test_course_delivery import write_document, write_presentation


SKILL = Path(__file__).resolve().parents[1] / "coursemeld"
SCRIPT = SKILL / "scripts" / "office_finish.py"
FONTS = SKILL / "assets" / "fonts"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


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
            files = []
            for suffix, writer in (("docx", write_document), ("pptx", write_presentation)):
                source = Path(folder, f"in.{suffix}")
                output = Path(folder, f"out.{suffix}")
                writer(source)
                self.assertNotEqual(self.run_tool("verify", source).returncode, 0)
                result = self.run_tool("prepare", source, output, "--final-design")
                self.assertEqual(result.returncode, 0, result.stderr)
                files.append(output)

            result = self.run_tool("verify", *files)
            self.assertEqual(result.returncode, 0, result.stderr)
            with ZipFile(files[0]) as word:
                table = ET.fromstring(word.read("word/fontTable.xml"))
                arabic = next(font for font in table if font.get(f"{W}name") == "IBM Plex Sans Arabic")
                face = arabic.find(f"{W}embedRegular")
                key = UUID(face.get(f"{W}fontKey")).bytes[::-1]
                font = word.read("word/fonts/CourseMeld-IBMPlexSansArabic-Regular.odttf")
                decoded = bytes(value ^ key[i % 16] for i, value in enumerate(font[:32])) + font[32:]
                self.assertEqual(decoded, (FONTS / "IBMPlexSansArabic-Regular.ttf").read_bytes())
            with ZipFile(files[1]) as slides:
                main = ET.fromstring(slides.read("ppt/presentation.xml"))
                self.assertEqual(main.get("saveSubsetFonts"), "0")
                binary = slides.read("ppt/fonts/CourseMeld-IBMPlexSansArabic-Regular.fntdata")
                self.assertEqual(binary, (FONTS / "IBMPlexSansArabic-Regular.eot").read_bytes())
                self.assertFalse(struct.unpack_from("<I", binary, 12)[0] & 1)
                self.assertEqual(len(main.find(f"{P}embeddedFontLst")), 2)

    def test_final_design_can_be_reapplied_without_duplicate_font_parts(self):
        with TemporaryDirectory() as folder:
            source, first, second = (Path(folder, name) for name in ("in.docx", "a.docx", "b.docx"))
            write_document(source)
            for before, after in ((source, first), (first, second)):
                result = self.run_tool("prepare", before, after, "--final-design")
                self.assertEqual(result.returncode, 0, result.stderr)
            with ZipFile(first) as original, ZipFile(second) as updated:
                self.assertEqual(set(original.namelist()), set(updated.namelist()))
                self.assertEqual(original.read("word/_rels/fontTable.xml.rels"), updated.read("word/_rels/fontTable.xml.rels"))


if __name__ == "__main__":
    unittest.main()
