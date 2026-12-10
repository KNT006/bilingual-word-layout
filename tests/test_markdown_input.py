"""Exercise the public Markdown CLI and its preservation of Word template data."""
import base64
import errno
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn


SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))
import build_docx
from markdown_input import markdown_spec


def build(root, text, *flags):
    source, output = root / "input.md", root / "result.docx"
    source.write_text(text, encoding="utf-8")
    return subprocess.run([sys.executable, str(SCRIPTS / "build_docx.py"), "--input", str(source),
                           "--output", str(output), "--project-dir", str(root), *map(str, flags)],
                          capture_output=True, encoding="utf-8")


class MarkdownInput(unittest.TestCase):
    def test_template_rich_text_math_lists_and_image(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            template = root / "blank.docx"
            seed = Document()
            body = seed.styles.add_style("Experiment", WD_STYLE_TYPE.PARAGRAPH)
            seed.styles.add_style("Project headings", WD_STYLE_TYPE.PARAGRAPH)
            step = seed.styles.add_style("Project steps", WD_STYLE_TYPE.PARAGRAPH)
            step.base_style = seed.styles["List Number"]
            seed.add_paragraph(style=body).add_run().font.name = "Georgia"
            seed.sections[0].header.paragraphs[0].text = "实验室记录"
            seed.save(template)
            mapping = root / "styles.json"
            mapping.write_text(json.dumps({"heading1": "Project headings", "list_number": "Project steps"}),
                               encoding="utf-8")
            (root / "curve 1.png").write_bytes(base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAwAAAAICAIAAABChommAAAAFUlEQVR4nGP8//8/AyHARFDFsFcE"
                "AHkjAw3jrppVAAAAAElFTkSuQmCC"))
            source = (
                "# 校准\n\n## Results\n\n**• 加粗** and *italic* at $x_1$.\n\n"
                "$$\\frac{1}{2}$$\n\n3. Three\n4. Four\n\nA paragraph.\n\n"
                "1. Restart\n\n- Unordered\n\n![图 1](curve%201.png)\n"
            )
            result = build(root, source, "--style-map", mapping)
            self.assertEqual(result.returncode, 0, result.stderr)
            output = root / "result.docx"
            doc = Document(output)
            self.assertEqual([p.style.name for p in doc.paragraphs[:3]], ["Title", "Project headings", "Experiment"])
            self.assertEqual(doc.paragraphs[2].runs[0].text, "加粗")
            self.assertTrue(doc.paragraphs[2].runs[0].bold)
            self.assertTrue(any(r.italic and r.text == "italic" for r in doc.paragraphs[2].runs))
            self.assertEqual(doc.paragraphs[2].runs[0].font.name, "Georgia")
            self.assertEqual(len(doc.element.body.xpath(".//m:oMath")), 2)
            self.assertTrue(doc.element.body.xpath(".//m:f"))
            self.assertEqual(len(doc.inline_shapes), 1)
            self.assertEqual(doc.paragraphs[-1].text, "图 1")
            self.assertTrue(doc.paragraphs[-2].paragraph_format.keep_with_next)
            numbered = [p for p in doc.paragraphs if p.style.name == "Project steps"]
            ids = [p._p.pPr.numPr.numId.val for p in numbered]
            self.assertEqual(ids[0], ids[1])
            self.assertNotEqual(ids[1], ids[2])
            numbering = doc.part.numbering_part.element
            for num_id, start in ((ids[0], "3"), (ids[2], "1")):
                num = numbering.num_having_numId(num_id)
                self.assertEqual(num.xpath("./w:lvlOverride/w:startOverride")[0].get(qn("w:val")), start)
            with ZipFile(template) as old, ZipFile(output) as new:
                for path in ("word/header1.xml", "word/styles.xml"):
                    self.assertEqual(old.read(path), new.read(path))

    def test_unsupported_syntax_and_remote_image_are_reported(self):
        cases = [
            ("> Quoted block", "BlockQuote"),
            ("A [link](https://example.com/)", "Link"),
            ("- Outer\n    - Nested", "nested"),
            ("![plot](https://example.com/img.png)", "local image"),
            ("---\nauthor: Research team\n---\n\nStudy", "front matter"),
        ]
        for source, message in cases:
            with self.subTest(source=source):
                with self.assertRaisesRegex(ValueError, message):
                    markdown_spec(source, build_docx.pandoc_program())

    def test_no_clobber_without_hardlinks(self):
        with tempfile.TemporaryDirectory() as temporary, patch.object(
                build_docx.os, "link", side_effect=OSError(errno.EOPNOTSUPP, "unsupported")):
            root = Path(temporary)
            source, target = root / "staged", root / "output"
            source.write_bytes(b"one")
            build_docx.publish_new(source, target)
            source.write_bytes(b"two")
            with self.assertRaises(FileExistsError):
                build_docx.publish_new(source, target)
            self.assertEqual(target.read_bytes(), b"one")


if __name__ == "__main__":
    unittest.main()
