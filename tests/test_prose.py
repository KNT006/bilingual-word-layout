"""Bilingual editorial prompts on original drafts, including scientific caveats."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from docx import Document


CLI = Path(__file__).resolve().parents[1] / "scripts/check_prose.py"


def invoke(*args):
    return subprocess.run([sys.executable, str(CLI), *map(str, args)], capture_output=True)


def findings(path):
    result = invoke(path, "--json")
    if result.returncode:
        raise AssertionError(result.stderr.decode("utf-8"))
    return json.loads(result.stdout)["findings"]


class ProseReview(unittest.TestCase):
    def test_all_patterns_in_both_languages(self):
        pairs = [
            ("empty-disclaimer", "任何研究都存在一定的局限性。", "No study is without limitations."),
            ("vague-attribution", "有研究表明该方案成本更低。", "Some experts say the method is cheaper."),
            ("grandiose-impact", "该方法具有划时代的意义。", "The method will transform the entire field."),
            ("stacked-hedges", "读数或许可能偏高。", "The readings could potentially be high."),
            ("hollow-transition", "值得注意的是，峰值在 1.5 s 出现。", "It is worth noting that the peak occurred at 1.5 s."),
        ]
        text = "\n\n".join(item for _, zh, en in pairs for item in (zh, en))
        with tempfile.TemporaryDirectory() as tmp:
            doc = Path(tmp) / "draft.txt"
            doc.write_text(text, encoding="utf-8-sig")
            original = doc.read_bytes()
            result = findings(doc)
            self.assertEqual([r["category"] for r in result], [c for c, _, _ in pairs for _ in range(2)])
            for i, row in enumerate(result):
                self.assertEqual(row["paragraph"], f"P{i + 1}")
                self.assertEqual(row["line"], 2 * i + 1)
                self.assertIn(row["phrase"], text.split("\n\n")[i])
                self.assertTrue(row["reason"] and row["prompt"])
            self.assertEqual(doc.read_bytes(), original)

    def test_preserve_scientific_limitations_quotations_and_measurements(self):
        text = """本研究仅纳入 3 台传感器，不能据此推断批间一致性。偏差为 0.42 °C（95% CI 0.11–0.73）。
结果提示温漂可能来自基准源。因未测量环境湿度，无法区分该因素与预热时间的作用。

Prior research suggests a calibration offset [12–14]. The estimate was 0.42 °C (95% CI 0.11–0.73).
We cannot infer causality. This does not mean that the calibration is stable outside 18–25 °C.

有研究表明两法的重复性接近（王等，2021）。本研究表明两法在 25 °C 时的偏差相当。

受访者的原话是“该方法具有划时代的意义”。The source says, “No study is without limitations.”
"""
        with tempfile.TemporaryDirectory() as tmp:
            doc = Path(tmp) / "review.txt"
            doc.write_text(text, encoding="utf-8")
            self.assertEqual(findings(doc), [])
            shown = invoke(doc)
            self.assertEqual(shown.returncode, 0)
            self.assertIn("未发现规则覆盖的措辞", shown.stdout.decode("utf-8"))

    def test_markdown_skips_examples_and_locates_wrapped_phrase(self):
        text = """> 有研究表明，示例如下。

~~~~text
Some experts say the code is ready.
~~~
值得注意的是，这里仍在代码块内。
~~~~

Use `No study is without limitations` for the quoted example.

Plain text.
It is worth noting
that the error changed.

Some experts say replacement is cheaper. The rated lifetime was 4 years [2].
"""
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "review.md"
            path.write_text(text, encoding="utf8")
            result = findings(path)
            self.assertEqual([r["category"] for r in result], ["hollow-transition", "vague-attribution"])
            self.assertEqual(result[0]["line"], 12)
            self.assertEqual(result[0]["phrase"], "It is worth noting\nthat")

    def test_docx_uses_body_paragraphs_and_tables_and_preserves_input(self):
        with tempfile.TemporaryDirectory() as tmp:
            doc = Document()
            doc.sections[0].header.paragraphs[0].text = "It is worth noting that this header is excluded."
            doc.sections[0].footer.paragraphs[0].text = "任何研究都有一些局限性。"
            doc.add_paragraph("The confidence interval includes zero.")
            p = doc.add_paragraph()
            p.add_run("业内人士")
            p.add_run("认为该装置省电。")
            table = doc.add_table(rows=1, cols=1)
            table.cell(0, 0).text = "It is worth noting that the reading changed."
            path = Path(tmp) / "review.docx"
            doc.save(path)
            before = path.read_bytes()
            result = findings(path)
            self.assertEqual([(r["paragraph"], r["category"]) for r in result],
                             [("P2", "vague-attribution"), ("P3", "hollow-transition")])
            self.assertEqual(result[0]["phrase"], "业内人士认为")
            self.assertEqual(before, path.read_bytes())

    def test_invalid_input_returns_a_readable_error(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "corrupt.docx"
            path.write_bytes(b"plain text")
            result = invoke(path)
            self.assertEqual(result.returncode, 2)
            self.assertIn("无法检查文稿", result.stderr.decode("utf-8"))


if __name__ == "__main__":
    unittest.main()
