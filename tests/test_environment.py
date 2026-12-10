"""Exercise dependency checks, preview publication and the real LibreOffice CLI when installed."""

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))
import check_environment
import render_libreoffice
sys.path.pop(0)


def command(script, *args, no_site=False, env=None):
    python = [sys.executable, "-B", "-I"]
    if no_site:
        python.append("-S")
    return subprocess.run([*python, str(SCRIPTS / script), *map(str, args)], env=env,
                          capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=90)


class EnvironmentTests(unittest.TestCase):
    def test_doctor_missing_core_and_optional(self):
        env = dict(os.environ, PANDOC="intentionally-missing-executable")
        # -I -S suppresses all package directories; the doctor itself needs only stdlib.
        proc = command("check_environment.py", "--json", no_site=True, env=env)
        self.assertEqual(proc.returncode, 1, proc.stderr)
        report = json.loads(proc.stdout)
        self.assertFalse(report["ready"])
        self.assertFalse(report["required"]["python-docx"]["available"])
        self.assertIn("pip install", report["required"]["python-docx"]["next_step"])
        self.assertFalse(report["optional"]["pandoc"]["available"])

    def test_optional_missing_does_not_fail_core(self):
        # Use the same interpreter and site-packages as the test runner.
        with patch.dict(os.environ, {"PANDOC": "intentionally-missing-executable"}):
            report = check_environment.environment()
        self.assertTrue(report["ready"], report)
        self.assertFalse(report["optional"]["pandoc"]["available"])

    def test_render_isolated_and_failed_exports(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            source = root / "source 文稿.docx"
            Document().save(source)
            original = source.read_bytes()
            profiles = set()

            def export(args, **kwargs):
                profile = next(s for s in args if s.startswith("-env:UserInstallation="))
                self.assertTrue(profile.split("=", 1)[1].startswith("file:///"))
                self.assertNotIn(profile, profiles)
                profiles.add(profile)
                copy = Path(args[-1])
                self.assertNotEqual(copy, source)
                self.assertEqual(copy.read_bytes(), original)
                (Path(args[args.index("--outdir") + 1]) / "render.pdf").write_bytes(b"%PDF-1.7\n")
                return subprocess.CompletedProcess(args, 0, "converted")

            out = root / "preview with spaces"
            with patch.object(render_libreoffice.subprocess, "run", side_effect=export):
                one, two = [render_libreoffice.render(source, out, "test-soffice", 72, 30, True) for _ in range(2)]
            self.assertNotEqual(one["directory"], two["directory"])
            self.assertTrue(Path(one["pdf"]).is_file())
            self.assertEqual(source.read_bytes(), original)
            with patch.object(render_libreoffice.subprocess, "run", return_value=subprocess.CompletedProcess([], 0, "")):
                with self.assertRaisesRegex(ValueError, "did not export"):
                    render_libreoffice.render(source, out, "test-soffice", 72, 30, True)
            self.assertEqual(len(list(out.iterdir())), 2)

    @unittest.skipUnless(check_environment.libreoffice_path(), "LibreOffice Writer not installed")
    def test_real_libreoffice_export(self):
        try:
            import pymupdf
        except ImportError:
            self.skipTest("PyMuPDF not installed for page image verification")
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            source = root / "example 文稿.docx"
            doc = Document()
            doc.add_paragraph("Portable preview page one.")
            doc.add_page_break()
            doc.add_paragraph("Second page.")
            doc.save(source)
            original = source.read_bytes()
            # Regular script entry point preserves user site (optional PyMuPDF may live there).
            proc = subprocess.run([sys.executable, "-B", str(SCRIPTS / "render_libreoffice.py"),
                                   str(source), "--out-dir", str(root / "qa"), "--dpi", "72"],
                                  stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=150)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            report = json.loads(proc.stdout)
            self.assertEqual(report["pages"], 2)
            self.assertEqual(len(list(Path(report["directory"]).glob("page-*.png"))), 2)
            with pymupdf.open(report["pdf"]) as pdf:
                self.assertIn("Second page.", pdf[1].get_text())
            self.assertEqual(source.read_bytes(), original)


if __name__ == "__main__":
    unittest.main()
