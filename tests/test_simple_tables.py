"""Public CLI coverage for simple editable data tables in JSON and Markdown."""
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


BUILD = Path(__file__).resolve().parents[1] / "scripts/build_docx.py"


def build(root, source, output, *args):
    return subprocess.run([sys.executable, str(BUILD), "--project-dir", str(root),
                           "--input", str(source), "--output", str(output), *map(str, args)],
                          capture_output=True)


class SimpleTables(unittest.TestCase):
    def test_native_table_preserves_template_structure_style_and_order(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, source, output = root / "template.docx", root / "content.json", root / "out.docx"
            original = Document()
            original.sections[0].header.paragraphs[0].text = "Lab A"
            original.styles.add_style("Lab Data", WD_STYLE_TYPE.TABLE)
            original.add_paragraph("Front")
            original.add_paragraph("{{CONTENT}}")
            original.add_paragraph("Back")
            original.save(template)
            before = template.read_bytes()
            data = {"type": "table", "headers": ["实验", "Estimate"], "rows": [["A", "0.42 mV"], ["B", ""]],
                    "style": "Lab Data"}
            source.write_text(json.dumps({"blocks": [{"type": "paragraph", "text": "Before"},
                                                       data, {"type": "paragraph", "text": "After"}]}), encoding="utf-8")
            result = build(root, source, output, "--template", template)
            self.assertEqual(result.returncode, 0, result.stderr)
            doc = Document(output)
            self.assertEqual([p.text for p in doc.paragraphs], ["Front", "Before", "After", "Back"])
            self.assertEqual([e.tag for e in doc.element.body], [qn("w:" + t) for t in
                             ("p", "p", "tbl", "p", "p", "sectPr")])
            table = doc.tables[0]
            self.assertEqual(table.style.name, "Lab Data")
            self.assertEqual([[c.text for c in row.cells] for row in table.rows],
                             [data["headers"], *data["rows"]])
            self.assertEqual(len(table._tbl.xpath("./w:tr[1]/w:trPr/w:tblHeader")), 1)
            self.assertFalse(table._tbl.xpath(".//w:cantSplit"))
            with ZipFile(template) as left, ZipFile(output) as right:
                for part in ("word/header1.xml", "word/styles.xml", "word/settings.xml"):
                    self.assertEqual(left.read(part), right.read(part))
            self.assertEqual(template.read_bytes(), before)

    def test_markdown_table_preserves_alignment_and_rejects_unsupported_rich_cells(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src, out = root / "note.md", root / "note.docx"
            src.write_text("| 中文 | Error |\n|:----|----:|\n| 偏差 | 0.42 mV |\n", encoding="utf-8")
            result = build(root, src, out)
            self.assertEqual(result.returncode, 0, result.stderr)
            table = Document(out).tables[0]
            self.assertEqual(table.cell(1, 0).text, "偏差")
            self.assertEqual(table.cell(1, 1).paragraphs[0]._p.xpath("./w:pPr/w:jc/@w:val"), ["right"])
            src.write_text("| 中文 | Error |\n|----|----|\n| **加粗** | 0.42 mV |\n", encoding="utf-8")
            failed = root / "unsupported.docx"
            result = build(root, src, failed)
            self.assertEqual(result.returncode, 2)
            self.assertIn(b"plain text", result.stderr)
            self.assertFalse(failed.exists())

    def test_nonrectangular_data_errors_without_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source, out = root / "content.json", root / "invalid.docx"
            source.write_text(json.dumps({"blocks": [{"type":"table", "headers":["x", "y"],
                                                      "rows":[["x"]]}]}), encoding="utf-8")
            result = build(root, source, out)
            self.assertEqual(result.returncode, 2)
            self.assertIn(b"2 plain-text cells", result.stderr)
            self.assertFalse(out.exists())
