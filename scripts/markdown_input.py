"""Translate Pandoc Markdown AST into the template-aware builder's block model."""
import json
from pathlib import PurePosixPath, PureWindowsPath
import subprocess
from urllib.parse import unquote, urlsplit

if __package__:
    from .simple_tables import table_from_pandoc
else:
    from simple_tables import table_from_pandoc


def unsupported(feature):
    raise ValueError(f"Unsupported Markdown {feature}. Simplify this element or edit it in Word.")


def inline_runs(nodes, bold=False, italic=False):
    runs = []
    for node in nodes:
        kind, value = node["t"], node.get("c")
        if kind in {"Strong", "Emph"}:
            runs.extend(inline_runs(value, bold or kind == "Strong", italic or kind == "Emph"))
        elif kind == "Math" and value[0]["t"] == "InlineMath":
            if bold or italic:
                unsupported("emphasis around math (specify formatting in LaTeX)")
            runs.append({"math": value[1]})
        elif kind in {"Str", "Space", "SoftBreak", "LineBreak"}:
            text = value if kind == "Str" else "\n" if kind == "LineBreak" else " "
            runs.append({"text": text, "bold": bold, "italic": italic})
        else:
            unsupported(kind)
    return runs


def figure(node):
    attributes, alt, (target, title) = node["c"]
    if attributes != ["", [], []] or title:
        unsupported("image attributes or title; use plain alt text for the caption")
    path = unquote(target)
    if (urlsplit(target).scheme or PureWindowsPath(path).drive or path.startswith(("/", "\\")) or
            "?" in target or "#" in target or not PurePosixPath(path).name):
        raise ValueError("Use a local image path relative to the Markdown file.")
    caption = inline_runs(alt)
    if any("math" in run or run["bold"] or run["italic"] for run in caption):
        unsupported("formatted image caption")
    return {"type": "figure", "path": path, "caption": "".join(run["text"] for run in caption)}


def markdown_spec(text, executable):
    # Disable typography substitutions and automatic identifiers so characters
    # stay faithful and explicitly requested attributes can be detected.
    reader = "markdown-smart-implicit_figures-auto_identifiers+east_asian_line_breaks"
    result = subprocess.run([executable, "--fail-if-warnings", "-f", reader, "-t", "json"],
                            input=text.encode("utf-8"), capture_output=True, timeout=120)
    if result.returncode:
        raise ValueError("Cannot parse Markdown: " + result.stderr.decode("utf-8", "replace").strip())
    ast = json.loads(result.stdout)
    if ast["meta"]:
        unsupported("front matter; place the title in a heading")
    blocks = []
    for index, node in enumerate(ast["blocks"]):
        kind, value = node["t"], node.get("c")
        if kind == "Header":
            level, attrs, contents = value
            if attrs != ["", [], []]:
                unsupported("heading attributes")
            blocks.append({"type": "heading", "level": level, "runs": inline_runs(contents)})
        elif kind in {"Plain", "Para"}:
            if len(value) == 1 and value[0]["t"] == "Image":
                blocks.append(figure(value[0]))
            elif len(value) == 1 and value[0]["t"] == "Math" and value[0]["c"][0]["t"] == "DisplayMath":
                blocks.append({"type": "equation", "latex": value[0]["c"][1]})
            else:
                blocks.append({"type": "paragraph", "runs": inline_runs(value)})
        elif kind in {"BulletList", "OrderedList"}:
            start, items, style = 1, value, "List Bullet"
            if kind == "OrderedList":
                (start, num_style, delim), items = value
                if num_style["t"] not in {"DefaultStyle", "Decimal"} or delim["t"] not in {"DefaultDelim", "Period"}:
                    unsupported("ordered-list marker (use 1.)")
                style = "List Number"
            for item in items:
                if len(item) != 1 or item[0]["t"] not in {"Plain", "Para"}:
                    unsupported("nested or multi-paragraph list item")
                blocks.append({"type": "paragraph", "style": style, "runs": inline_runs(item[0]["c"]),
                               "list_group": index, "list_start": start})
        elif kind == "Table":
            blocks.append(table_from_pandoc(node))
        else:
            unsupported(kind)
    # One leading H1 conventionally titles the document. With multiple H1s,
    # retain every heading at its source level.
    headings = [block for block in blocks if block["type"] == "heading"]
    if blocks and blocks[0] in headings and blocks[0]["level"] == 1 and sum(h["level"] == 1 for h in headings) == 1:
        blocks[0]["type"] = "title"
        for heading in headings[1:]:
            heading["level"] -= 1
    return {"blocks": blocks}
