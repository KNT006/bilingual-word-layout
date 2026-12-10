"""Preview a generated DOCX using a private LibreOffice profile and working copy."""

import argparse
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import uuid

if __package__:
    from .check_environment import libreoffice_path
else:
    from check_environment import libreoffice_path


def render(source, output, executable, dpi, timeout, pdf_only):
    source = source.resolve(strict=True)
    if not source.is_file() or source.suffix.lower() != ".docx":
        raise ValueError("Choose an existing .docx file.")
    if not pdf_only:
        try:
            import pymupdf
        except (ImportError, OSError) as exc:
            raise ValueError('PNG rendering requires python -m pip install "PyMuPDF>=1.24.3" '
                             "or pass --pdf-only.") from exc
    output = output.resolve()
    output.mkdir(parents=True, exist_ok=True)
    destination = output / ("libreoffice-" + uuid.uuid4().hex)
    with tempfile.TemporaryDirectory(dir=output, prefix=".render-") as tmp:
        scratch = Path(tmp)
        result_dir = scratch / "result"
        result_dir.mkdir()
        copy = scratch / "render.docx"
        shutil.copyfile(source, copy)
        command = [executable, f"-env:UserInstallation={(scratch / 'profile').as_uri()}",
                   "--headless", "--nologo", "--norestore", "--convert-to", "pdf:writer_pdf_Export",
                   "--outdir", str(result_dir), str(copy)]
        process = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                                 errors="replace", timeout=timeout)
        pdf = result_dir / "render.pdf"
        if process.returncode or not pdf.is_file() or pdf.stat().st_size == 0:
            raise ValueError(f"LibreOffice did not export a PDF (exit {process.returncode}). "
                             + process.stdout.strip()[-1500:])
        with pdf.open("rb") as stream:
            if stream.read(5) != b"%PDF-":
                raise ValueError("LibreOffice returned an invalid PDF.")
        pages = None
        if not pdf_only:
            with pymupdf.open(pdf) as document:
                if not len(document):
                    raise ValueError("LibreOffice exported an empty PDF.")
                pages = len(document)
                for index, page in enumerate(document, 1):
                    page.get_pixmap(dpi=dpi, alpha=False).save(result_dir / f"page-{index}.png")
        # Publish only the complete export; earlier runs and the source remain independent.
        result_dir.rename(destination)
    return {"directory": str(destination), "pdf": str(destination / "render.pdf"),
            "pages": pages, "dpi": None if pdf_only else dpi}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--out-dir", type=Path, required=True, help="Parent directory for an isolated preview run")
    parser.add_argument("--dpi", type=int, default=144, help="PNG resolution, 72 to 300 (default 144)")
    parser.add_argument("--pdf-only", action="store_true", help="Export PDF only, without requiring PyMuPDF")
    parser.add_argument("--timeout", type=int, default=120, help="LibreOffice time limit in seconds")
    parser.add_argument("--soffice", help="Explicit LibreOffice executable path or command")
    args = parser.parse_args(argv)
    if not 72 <= args.dpi <= 300 or args.timeout < 1:
        parser.error("Use 72–300 DPI and a positive timeout.")
    executable = libreoffice_path(args.soffice)
    if not executable:
        print("LibreOffice Writer executable not found. Install LibreOffice or supply --soffice PATH.",
              file=sys.stderr)
        return 1
    try:
        report = render(args.input, args.out_dir, executable, args.dpi, args.timeout, args.pdf_only)
    except subprocess.TimeoutExpired:
        print(f"LibreOffice exceeded the {args.timeout}-second time limit.", file=sys.stderr)
        return 1
    except (OSError, ValueError, RuntimeError) as exc:
        print(f"Preview failed: {exc}", file=sys.stderr)
        return 1
    print(json.dumps(report, ensure_ascii=True, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
