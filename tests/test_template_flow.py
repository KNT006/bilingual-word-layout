"""Exercise the template, OMML and targeted pagination paths using local fixtures."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree


SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"


def run(name, *args):
    result = subprocess.run([sys.executable, str(SCRIPTS / name), *map(str, args)],
                            capture_output=True, env=None)
    if result.returncode:
        raise AssertionError(result.stderr.decode("utf-8", "replace"))
    return result.stdout


class TemplateFlow(unittest.TestCase):
    def test_plain_document_and_meaningful_points(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            source, output = root / "content.json", root / "plain.docx"
            source.write_text(json.dumps({"blocks": [
                {"type": "title", "text": "• Measurement"},
                {"type": "paragraph", "text": "· · ·"},
                {"type": "paragraph", "text": "• 力矩为 1 N·m。"},
                {"type": "paragraph", "text": "作者举例：玛丽·居里。"},
            ]}), encoding="utf-8")
            run("build_docx.py", "--input", source, "--project-dir", root, "--output", output)
            doc = Document(output)
            self.assertEqual([p.text for p in doc.paragraphs],
                             ["Measurement", "力矩为 1 N·m。", "作者举例：玛丽·居里。"])
            self.assertEqual(str(doc.styles["Title"].font.color.rgb), "000000")
            report = json.loads(run("check_decorations.py", output, "--json"))
            self.assertEqual(report, {"headers_footers": [], "typed_markers": []})

    def test_blank_seed_math_and_local_repair(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            template = root / "blank.docx"
            output = root / "result.docx"
            source = root / "content.json"
            doc = Document()
            style = doc.styles.add_style("Lab body", WD_STYLE_TYPE.PARAGRAPH)
            style.paragraph_format.space_after = Pt(9)
            doc.sections[0].header.paragraphs[0].text = "Laboratory copy"
            seed = doc.add_paragraph(style=style)
            seed.paragraph_format.keep_with_next = True
            seed.add_run().font.name = "Georgia"
            doc.save(template)
            original = template.read_bytes()
            source.write_text(json.dumps({"blocks": [
                {"type": "paragraph", "text": "重复测量 / Repeated measurements"},
                {"type": "paragraph", "text": "Mean response"},
                {"type": "equation", "latex": r"\frac{x_1+x_2}{2}"}
            ]}), encoding="utf-8")
            run("build_docx.py", "--input", source, "--project-dir", root, "--output", output)
            built = Document(output)
            self.assertEqual(built.paragraphs[0].style.name, "Lab body")
            self.assertEqual(built.paragraphs[0].runs[0].font.name, "Georgia")
            with ZipFile(template) as old, ZipFile(output) as new:
                for part in ("word/styles.xml", "word/header1.xml"):
                    self.assertEqual(old.read(part), new.read(part))
                self.assertIsNotNone(etree.fromstring(new.read("word/document.xml")).find(".//" + qn("m:f")))
            report = json.loads(run("audit_layout.py", output, "--json"))
            self.assertTrue(any(f["code"] == "keep-next-chain" for f in report["findings"]))
            repaired = root / "repaired.docx"
            run("audit_layout.py", output, "--release-keep-next", "P1", "--output", repaired)
            fixed = Document(repaired)
            self.assertFalse(fixed.paragraphs[0].paragraph_format.keep_with_next)
            self.assertTrue(fixed.paragraphs[1].paragraph_format.keep_with_next)
            self.assertEqual(template.read_bytes(), original)


if __name__ == "__main__":
    unittest.main()
