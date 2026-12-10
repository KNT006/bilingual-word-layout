"""Exercise the installed console command in an unrelated working directory."""
import argparse
import json
from pathlib import Path
import subprocess
import tempfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile


def run(directory, *args):
    result = subprocess.run(["word-layout", *map(str, args)], cwd=directory, check=True,
                            capture_output=True, encoding="utf-8")
    return result.stdout


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--core-only", action="store_true")
    args = parser.parse_args()
    examples = Path(__file__).resolve().parents[1] / "examples"
    with tempfile.TemporaryDirectory() as tmp:
        project = Path(tmp)
        output = project / "普通校准 note.docx"
        print("Installed version", run(tmp, "--version").strip())
        run(tmp, "doctor", "--json")
        run(tmp, "build", "--input", examples / "plain.json", "--output", output)
        assert json.loads(run(tmp, "decorations", output, "--json"))["headers_footers"] == []
        run(tmp, "styles", output, "--style-id", "Normal", "--json")
        run(tmp, "layout", output, "--json")
        run(tmp, "review", output, "--json")
        if not args.core_only:
            output = project / "双语说明.docx"
            run(tmp, "build", "--input", examples / "quickstart.md", "--output", output)
            with ZipFile(output) as archive:
                doc = ET.fromstring(archive.read("word/document.xml"))
                math_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
                assert len(doc.findall(f".//{math_ns}oMath")) == 2, "Expected native inline and display math"
        print("Installed command checks passed")


if __name__ == "__main__":
    main()
