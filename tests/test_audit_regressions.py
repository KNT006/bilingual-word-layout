"""Check differences in linked header content and respect document editing restrictions."""
from io import BytesIO
import json
from pathlib import Path
import struct
import subprocess
import sys
import tempfile
import unittest
import zlib
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches


SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"


def cli(script, *args):
    return subprocess.run([sys.executable, str(SCRIPTS / script), *map(str, args)],
                          capture_output=True)


def solid_png(pixel):
    def chunk(tag, data):
        return (struct.pack(">I", len(data)) + tag + data
                + struct.pack(">I", zlib.crc32(tag + data)))
    return (b"\x89PNG\r\n\x1a\n"
            + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(b"\x00" + pixel))
            + chunk(b"IEND", b""))


class AuditRegressions(unittest.TestCase):
    def test_changed_logo_with_unchanged_header_xml(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, edited = root / "template.docx", root / "edited.docx"
            doc = Document()
            header = doc.sections[0].header.paragraphs[0]
            header.add_run().add_picture(BytesIO(solid_png(b"\x11\x22\x33")), width=Inches(1))
            doc.save(template)
            with ZipFile(template) as src, ZipFile(edited, "w") as dst:
                for part in src.infolist():
                    data = src.read(part)
                    if part.filename.startswith("word/media/"):
                        data = solid_png(b"\x55\x66\x77")
                    dst.writestr(part.filename, data)
            for path, status in [(template, "与母版同节相同"), (edited, "与母版同节有差异")]:
                result = cli("check_decorations.py", path, "--template", template, "--json")
                self.assertEqual(result.returncode, 0, result.stderr)
                report = json.loads(result.stdout)["headers_footers"]
                self.assertEqual([row["status"] for row in report], [status])

    def test_respects_editing_protection_but_allows_read_only_audit(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            original, out = root / "protected.docx", root / "copy.docx"
            doc = Document()
            doc.add_paragraph("Keep this paragraph.").paragraph_format.keep_with_next = True
            protected = OxmlElement("w:documentProtection")
            protected.set(qn("w:enforcement"), "1")
            protected.set(qn("w:edit"), "readOnly")
            doc.settings.element.append(protected)
            doc.save(original)
            for script, flags in (("audit_layout.py", ["--release-keep-next", "P1"]),
                                  ("word_styles.py", ["--style-id", "Normal", "--color", "000000"])):
                self.assertEqual(cli(script, original, "--json").returncode, 0)
                result = cli(script, original, *flags, "--output", out)
                self.assertEqual(result.returncode, 2)
                self.assertFalse(out.exists())


if __name__ == "__main__":
    unittest.main()
