"""Installed entry point. The scripts also run directly from a skill checkout."""
import argparse
from importlib import import_module
from importlib.metadata import version
import sys


COMMANDS = {
    "build": ("build_docx", "Generate a DOCX from Markdown or content JSON"),
    "doctor": ("check_environment", "Check dependencies, fonts and available renderers"),
    "layout": ("audit_layout", "Find pagination constraints or repair a selected paragraph"),
    "styles": ("word_styles", "Inspect and edit one named Word style"),
    "decorations": ("check_decorations", "Inspect headers, footers and decorative markers"),
    "review": ("check_prose", "Locate wording to review in a DOCX, Markdown or text file"),
    "render": ("render_libreoffice", "Render a DOCX to PDF and page images with LibreOffice"),
}


def main():
    args = sys.argv[1:]
    if args and args[0] in COMMANDS:
        name = args[0]
        sys.argv = [f"word-layout {name}", *args[1:]]
        for stream in (sys.stdout, sys.stderr):
            if hasattr(stream, "reconfigure"):
                stream.reconfigure(encoding="utf-8")
        module = import_module(f".{COMMANDS[name][0]}", __package__)
        return module.main()
    parser = argparse.ArgumentParser(prog="word-layout", description=__doc__)
    parser.add_argument("--version", action="version", version=version("bilingual-word-layout"))
    commands = parser.add_subparsers(title="commands", dest="command")
    for name, (_, description) in COMMANDS.items():
        commands.add_parser(name, help=description)
    parser.parse_args(args)
    parser.print_help()
    return 0
