from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile


SCRIPT = Path(__file__).resolve().parents[1] / "coursemeld" / "scripts" / "course_delivery.py"
RELATIONS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def write_presentation(path, *, slide=True, images=True, picture_reference="rId1"):
    p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    with ZipFile(path, "w") as archive:
        archive.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Override PartName="/ppt/presentation.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
            "</Types>",
        )
        archive.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{RELATIONS}"><Relationship Id="rId1" '
            f'Type="{OFFICE}/officeDocument" Target="ppt/presentation.xml"/></Relationships>',
        )
        archive.writestr(
            "ppt/presentation.xml",
            f'<p:presentation xmlns:p="{p}" xmlns:r="{OFFICE}">'
            '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>',
        )
        archive.writestr(
            "ppt/_rels/presentation.xml.rels",
            f'<Relationships xmlns="{RELATIONS}"><Relationship Id="rId1" '
            f'Type="{OFFICE}/slide" Target="slides/slide1.xml"/></Relationships>',
        )
        if slide:
            archive.writestr(
                "ppt/slides/slide1.xml",
                f'<p:sld xmlns:p="{p}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                f'xmlns:r="{OFFICE}"><p:cSld><p:spTree><p:pic><p:blipFill>'
                f'<a:blip r:embed="{picture_reference}"/></p:blipFill></p:pic>'
                '<p:sp><p:txBody><a:p><a:r><a:rPr><a:hlinkClick r:id="rId2"/></a:rPr>'
                '<a:t>Link</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>',
            )
            archive.writestr(
                "ppt/slides/_rels/slide1.xml.rels",
                f'<Relationships xmlns="{RELATIONS}"><Relationship Id="rId1" '
                f'Type="{OFFICE}/image" Target="../media/Figure%20one.png"/>'
                f'<Relationship Id="rId2" Type="{OFFICE}/hyperlink" '
                'Target="https://example.com/" TargetMode="External"/></Relationships>',
            )
        if images:
            archive.writestr("ppt/media/Figure one.png", b"image data")
        archive.writestr(
            "ppt/diagrams/layout1.xml",
            '<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" '
            f'xmlns:r="{OFFICE}"><dgm:layoutNode><dgm:shape r:blip=""/></dgm:layoutNode></dgm:layoutDef>',
        )


def write_document(path):
    w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    with ZipFile(path, "w") as archive:
        archive.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Override PartName="/word/document.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>",
        )
        archive.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{RELATIONS}"><Relationship Id="rId1" '
            f'Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>',
        )
        archive.writestr(
            "word/document.xml",
            f'<w:document xmlns:w="{w}"><w:body><w:p><w:r><w:t>Answer</w:t>'
            '</w:r></w:p></w:body></w:document>',
        )


class CourseDeliveryTests(unittest.TestCase):
    def run_tool(self, *arguments):
        return subprocess.run(
            [sys.executable, str(SCRIPT), *(str(argument) for argument in arguments)],
            capture_output=True,
            text=True,
        )

    def test_packs_only_named_office_files_with_intact_bytes(self):
        with TemporaryDirectory() as folder:
            folder = Path(folder)
            word, slides, output = (folder / name for name in ("Book.docx", "Slides.pptx", "Review.zip"))
            write_document(word)
            write_presentation(slides)
            (folder / "internal.txt").touch()
            result = self.run_tool("pack", output, word, slides)
            self.assertEqual(result.returncode, 0, result.stderr)
            with ZipFile(output) as archive:
                self.assertEqual(archive.namelist(), ["Book.docx", "Slides.pptx"])
                self.assertIsNone(archive.testzip())
                self.assertEqual(archive.read("Book.docx"), word.read_bytes())
                self.assertEqual(archive.read("Slides.pptx"), slides.read_bytes())

    def test_rejects_missing_slide_or_visual_before_replacing_archive(self):
        with TemporaryDirectory() as folder:
            slides = Path(folder, "Slides.pptx")
            output = Path(folder, "Review.zip")
            output.write_bytes(b"existing archive")
            for slide, images, missing in (
                (False, True, "slide1.xml"), (True, False, "Figure one.png")
            ):
                with self.subTest(missing=missing):
                    write_presentation(slides, slide=slide, images=images)
                    result = self.run_tool("pack", output, slides)
                    self.assertNotEqual(result.returncode, 0)
                    self.assertIn(missing, result.stderr)
                    self.assertEqual(output.read_bytes(), b"existing archive")

    def test_check_rejects_a_non_office_file_with_pptx_extension(self):
        with TemporaryDirectory() as folder:
            slides = Path(folder, "Slides.pptx")
            slides.write_bytes(b"invalid file")
            result = self.run_tool("check", slides)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("Office", result.stderr)

    def test_rejects_an_image_reference_with_no_matching_relationship(self):
        with TemporaryDirectory() as folder:
            slides = Path(folder, "Slides.pptx")
            output = Path(folder, "Review.zip")
            write_presentation(slides, picture_reference="rIdMissingPicture")
            for args in (("check", slides), ("pack", output, slides)):
                with self.subTest(command=args[0]):
                    result = self.run_tool(*args)
                    self.assertNotEqual(result.returncode, 0)
                    self.assertIn("rIdMissingPicture", result.stderr)
            self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
