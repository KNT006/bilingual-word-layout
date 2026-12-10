"""Report local dependencies and optional Word preview capabilities."""

import argparse
from importlib import import_module, metadata
import json
import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys


def libreoffice_path(override=None):
    """Find a local LibreOffice command, including common non-PATH installs."""
    if override:
        return shutil.which(os.fspath(override))
    for command in ("soffice.com", "soffice", "libreoffice") if os.name == "nt" else ("soffice", "libreoffice"):
        if path := shutil.which(command):
            return path
    if sys.platform == "darwin":
        candidates = [root / "LibreOffice.app/Contents/MacOS/soffice"
                      for root in (Path("/Applications"), Path.home() / "Applications")]
    elif os.name == "nt":
        candidates = [Path(root) / "LibreOffice/program" / name
                      for key in ("ProgramFiles", "ProgramFiles(x86)") if (root := os.environ.get(key))
                      for name in ("soffice.com", "soffice.exe")]
    else:
        candidates = []
    return next((str(p) for p in candidates if p.is_file() and os.access(p, os.X_OK)), None)


def word_com_path():
    """Check registration and the local Word executable, without starting Office."""
    if os.name != "nt":
        return None
    import winreg
    for view in (0, winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        try:
            def default_value(key):
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, key, 0, winreg.KEY_READ | view) as handle:
                    return winreg.QueryValueEx(handle, "")[0]

            clsid = default_value(r"Word.Application\CLSID")
            command = os.path.expandvars(default_value(f"CLSID\\{clsid}\\LocalServer32"))
            # LocalServer32 can contain a quoted path or an unquoted path with spaces.
            match = re.match(r'^\s*"?(.+?\.exe)(?:"|\s|$)', command, re.I)
            if match and Path(match.group(1)).is_file():
                return match.group(1)
        except (OSError, TypeError):
            continue
    return None


def package_info(distribution, module, minimum, maximum=None):
    """Check importability as well as the project's supported release range."""
    try:
        version = metadata.version(distribution)
        import_module(module)
        release = re.match(r"(\d+)\.(\d+)(?:\.(\d+))?", version)
        number = tuple(int(item or 0) for item in release.groups()) if release else ()
        if not number or number < minimum or maximum and number >= maximum:
            return None, f"Installed {version} is outside the supported range."
        return version, ""
    except (metadata.PackageNotFoundError, ImportError, OSError) as error:
        return None, str(error)


def find_pandoc():
    if override := os.environ.get("PANDOC"):
        executable = shutil.which(override)
    else:
        executable = shutil.which("pandoc")
        if not executable:
            try:
                import pypandoc
                executable = pypandoc.get_pandoc_path()
            except (ImportError, OSError, RuntimeError):
                return None
    if executable:
        try:
            result = subprocess.run([executable, "--version"], capture_output=True, text=True,
                                    errors="replace", timeout=5)
            if result.returncode == 0 and result.stdout.startswith("pandoc "):
                return f"{result.stdout.splitlines()[0]} ({executable})"
        except (OSError, subprocess.TimeoutExpired):
            pass
    return None


def font_inventory():
    if os.name == "nt":
        import winreg
        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                    if winreg.QueryInfoKey(key)[1]:
                        return "Windows font registry"
            except OSError:
                pass
    return shutil.which("fc-list")


def environment():
    required, optional = {}, {}

    def entry(value, advice):
        return {"available": bool(value), **({"detail": str(value)} if value else {"next_step": advice})}

    required["python"] = entry(platform.python_version() if sys.version_info >= (3, 10) else None,
                               "Use Python 3.10 or newer.")
    for distribution, module, minimum, maximum, spec in [
            ("python-docx", "docx", (1, 1), (2,), "python-docx>=1.1,<2"),
            ("lxml", "lxml.etree", (4, 9), None, "lxml>=4.9")]:
        version, error = package_info(distribution, module, minimum, maximum)
        required[distribution] = entry(version, f'{error} Install with python -m pip install "{spec}".')
    optional["pandoc"] = entry(find_pandoc(), "For Markdown or equations, install pypandoc-binary "
                                "in this environment or set PANDOC to the Pandoc executable.")
    optional["libreoffice"] = entry(libreoffice_path(), "For LibreOffice previews, install LibreOffice Writer "
                                     "and put soffice on PATH, or pass --soffice to the renderer.")
    if os.name == "nt":
        optional["word_com"] = entry(word_com_path(), "For Word desktop previews, install/register Word for Windows.")
    pdf_version, error = package_info("PyMuPDF", "pymupdf", (1, 24, 3))
    optional["pymupdf"] = entry(pdf_version, f'{error} For PNG previews, run python -m pip install "PyMuPDF>=1.24.3".')
    optional["font_inventory"] = entry(font_inventory(), "Install fontconfig for fc-list or verify the requested "
                                       "font families directly on the target system.")
    return {"ready": all(item["available"] for item in required.values()), "required": required,
            "optional": optional, "python_executable": sys.executable}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args(argv)
    # Dependency inspection should not create Python caches in a fresh checkout.
    previous = sys.dont_write_bytecode
    try:
        sys.dont_write_bytecode = True
        report = environment()
    finally:
        sys.dont_write_bytecode = previous
    if args.json:
        print(json.dumps(report, ensure_ascii=True, indent=2))
    else:
        print(f"Python interpreter: {report['python_executable']}")
        for group in ("required", "optional"):
            print(group.title())
            for name, info in report[group].items():
                print(f"  {name}: {info.get('detail') or info['next_step']}")
        print("Core dependencies ready." if report["ready"] else "Core dependencies need attention.")
    return 0 if report["ready"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
