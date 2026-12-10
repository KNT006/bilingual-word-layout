#!/usr/bin/env python3
"""Build a bilingual Word document from JSON or Markdown, preserving a project template."""

import argparse
import errno
from copy import deepcopy
from functools import lru_cache
from io import BytesIO
from itertools import groupby
import json
import math
import os
from pathlib import Path
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
from zipfile import BadZipFile, ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.image.exceptions import UnrecognizedImageError, UnexpectedEndOfFileError
from docx.image.image import Image
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.section import Section
from docx.shared import Cm, Inches, Pt, RGBColor
from lxml import etree

if __package__:
    from .markdown_input import markdown_spec
    from .simple_tables import available_column_width, insert_table, validate_table
else:
    from markdown_input import markdown_spec
    from simple_tables import available_column_width, insert_table, validate_table


ROLE_STYLES = {
    "body": "Normal", "title": "Title", "caption": "Caption",
    "figure": "Figure", "equation": "Equation",
    **{f"heading{i}": f"Heading {i}" for i in range(1, 10)},
}
FONT_CHOICES = {
    "body_cjk": ["Noto Serif SC", "Noto Serif CJK SC", "Source Han Serif SC", "Songti SC", "SimSun"],
    "heading_cjk": ["Noto Sans SC", "Noto Sans CJK SC", "Source Han Sans SC", "PingFang SC", "Microsoft YaHei", "SimHei"],
    "latin": ["Times New Roman", "Liberation Serif", "Noto Serif", "Cambria"],
    "math": ["Cambria Math", "STIX Two Math", "Latin Modern Math"],
}
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
DOCUMENT_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
TEMPLATE_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"

# Middle dots have scientific and linguistic meanings. In prose they are a
# prefix candidate only when separated from the next word by whitespace.
BULLETS = "•●○◦▪▫‣⁃"
DOTS = "·・∙.…⋯。"
SEPARATOR = re.compile(rf"[ \t\u3000]*[{re.escape(BULLETS + DOTS)}][{re.escape(BULLETS + DOTS)} \t\u3000]*")
PREFIX = re.compile(rf"^[ \t\u3000]*(?:(?:[{BULLETS}][ \t\u3000]*)|(?:[·・][ \t\u3000]+))+")


def clean_text_prefixes(text):
    """Remove ornamental prefixes/separator lines from prose; return LF line breaks."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    return "\n".join(PREFIX.sub("", line, count=1) for line in lines if not SEPARATOR.fullmatch(line))


def markdown_runs(runs, keys):
    """Keep emphasis spans aligned while cleaning only decorative line prefixes."""
    # The Markdown parser emits LF line endings and separate nodes for math.
    chars, owners = [], []
    for run in runs:
        if "math" in run:
            keys["InlineMath", text_value(run["math"], "math")] = None
            value = "\x00"
        else:
            value = run["text"]
        chars.append(value)
        owners.extend([run] * len(value))
    text = "".join(chars)
    kept = []
    offset = 0
    for line in text.split("\n"):
        if not SEPARATOR.fullmatch(line):
            prefix = PREFIX.match(line)
            if kept:
                kept.append(("\n", False, False))
            start = prefix.end() if prefix else 0
            for i in range(start, len(line)):
                owner = owners[offset + i]
                if "math" in owner:
                    kept.append((owner, False, False))
                else:
                    kept.append((line[i], owner["bold"], owner["italic"]))
        offset += len(line) + 1
    result = []
    for (bold, italic, is_math), group in groupby(kept, key=lambda part: (part[1], part[2], isinstance(part[0], dict))):
        if is_math:
            result.extend(part[0] for part in group)
        else:
            value = "".join(part[0] for part in group)
            result.append({"text": value, "bold": bold, "italic": italic} if bold or italic else value)
    return result


def content_runs(runs, literal, keys):
    # XML text cannot contain NUL or SOH. Use them as internal tokens so a
    # prefix may span text runs but cannot cross an inline equation.
    parts, equations = [], []
    for run in runs:
        if isinstance(run, str):
            if "\x00" in run or "\x01" in run:
                raise ValueError("Unsupported control character in prose.")
            parts.append(run)
        elif isinstance(run, dict) and set(run) == {"math"}:
            tex = text_value(run["math"], "math")
            keys["InlineMath", tex] = None
            equations.append(run)
            parts.append("\x00")
        elif isinstance(run, dict) and set(run) == {"decoration"}:
            marker = text_value(run["decoration"], "decoration")
            if not SEPARATOR.fullmatch(marker):
                raise ValueError("A decoration run may contain only ornamental dots or bullets.")
            parts.append(marker if literal else "\x01")
        else:
            raise ValueError("A run must be text, a math object or a decoration object.")
    text = "".join(parts).replace("\r\n", "\n").replace("\r", "\n")
    if not literal:
        text = re.sub(r"(?m)^[ \t\u3000\x01]*\x01[ \t\u3000\x01]*$", "•", text)
        # Keep a word boundary when an explicit interior ornament was the
        # only separator between two words (or between a word and an equation).
        text = re.sub(r"(?<=[^\s\x01])\x01+(?=[^\s\x01])", " ", text).replace("\x01", "")
        text = clean_text_prefixes(text)
    result = []
    for index, part in enumerate(text.split("\x00")):
        if index:
            result.append(equations[index - 1])
        if part:
            result.append(part)
    return result if equations or text.strip() else []


def text_value(value, label):
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{label} must be a non-empty string.")
    return value


def discover_template(root):
    if not root.is_dir():
        raise ValueError(f"Project directory does not exist: {root}")
    template_dirs = {"template", "templates", "模板"}
    paths = []
    for entry in root.iterdir():
        if entry.is_dir() and entry.name.casefold() in template_dirs:
            paths.extend(p for p in entry.rglob("*") if p.is_file() and not
                         any(part.startswith((".", "~$")) for part in p.relative_to(entry).parts))
        elif entry.is_file() and not entry.name.startswith(("~$", ".")):
            if (entry.suffix.casefold() == ".dotx" or
                    re.search(r"模板|空白|template|(?:^|[ _.-])blank(?:$|[ _.-])", entry.stem, re.I)):
                paths.append(entry)
    choices = sorted({p.resolve() for p in paths if p.suffix.casefold() in {".docx", ".dotx"}})
    if len(choices) > 1:
        raise ValueError("Multiple project templates. Select one with --template:\n  " +
                         "\n  ".join(map(str, choices)))
    return choices[0] if choices else None


def xml_bytes(node):
    return etree.tostring(node, encoding="UTF-8", xml_declaration=True, standalone=True)


def load_template(path):
    if path.suffix.casefold() not in {".docx", ".dotx"}:
        raise ValueError("Use a .docx or .dotx template.")
    # python-docx expects DOCX. Change only the in-memory content type for DOTX.
    stream = BytesIO()
    with ZipFile(path) as src, ZipFile(stream, "w") as dst:
        if any(n.startswith("_xmlsignatures/") or n.endswith("/vbaProject.bin") for n in src.namelist()):
            raise ValueError("Signed or macro-enabled templates require a dedicated editing workflow.")
        if "word/settings.xml" in src.namelist():
            settings = etree.fromstring(src.read("word/settings.xml"))
            protection = settings.find(qn("w:documentProtection"))
            if protection is not None and protection.get(qn("w:enforcement"), "").lower() in {"1", "true", "on"}:
                raise ValueError("This template enforces editing protection. Use an editable copy.")
        for item in src.infolist():
            data = src.read(item)
            if item.filename == "[Content_Types].xml":
                types = etree.fromstring(data)
                main = types.find(f"{CT}Override[@PartName='/word/document.xml']")
                if main is None or main.get("ContentType") not in {DOCUMENT_CT, TEMPLATE_CT}:
                    raise ValueError("Unsupported Word main part.")
                main.set("ContentType", DOCUMENT_CT)
                data = xml_bytes(types)
            dst.writestr(item, data)
    stream.seek(0)
    return Document(stream)


def installed_fonts():
    names = set()
    if os.name == "nt":
        import winreg
        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                    for i in range(winreg.QueryInfoKey(key)[1]):
                        name = winreg.EnumValue(key, i)[0].split(" (")[0]
                        names.update(s.casefold() for s in name.split(" & "))
            except OSError:
                continue
    elif shutil.which("fc-list"):
        result = subprocess.run(["fc-list", "--format", "%{family}\n"], capture_output=True, check=True)
        for line in result.stdout.decode("utf-8", "replace").splitlines():
            names.update(n.strip().casefold() for n in line.split(","))
    return names


def choose_fonts(overrides, warnings):
    if not isinstance(overrides, dict) or set(overrides) - set(FONT_CHOICES):
        raise ValueError("Unknown fonts key. Use body_cjk, heading_cjk, latin, or math.")
    installed = installed_fonts()
    selected = {}
    for role, candidates in FONT_CHOICES.items():
        if role in overrides:
            selected[role] = text_value(overrides[role], f"fonts.{role}")
        else:
            selected[role] = next((f for f in candidates if f.casefold() in installed), candidates[0])
        if installed and selected[role].casefold() not in installed:
            warnings.append(f"Font not found locally: {selected[role]} ({role}). Check the rendered glyphs.")
    if not installed:
        warnings.append("Font inventory unavailable. Verify font availability on the rendering host.")
    return selected


def fallback_styles(doc, profile, fonts):
    section = doc.sections[0]
    section.page_width, section.page_height = ((Cm(21), Cm(29.7)) if profile == "zh"
                                                else (Inches(8.5), Inches(11)))
    section.left_margin = section.right_margin = section.top_margin = section.bottom_margin = Inches(1)
    for role, name in ROLE_STYLES.items():
        style = doc.styles[name] if name in doc.styles else doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        heading = role == "title" or role.startswith("heading")
        style.font.name = fonts["latin"]
        style.font.bold = heading
        style.font.italic = False
        size = {"title": 18, "heading1": 16, "heading2": 14, "caption": 10.5}.get(role, 12)
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor(0, 0, 0)
        rpr = style.element.get_or_add_rPr()
        rf = rpr.get_or_add_rFonts()
        for key in list(rf.attrib):
            if "theme" in key.lower():
                del rf.attrib[key]
        for slot in ("ascii", "hAnsi", "cs"):
            rf.set(qn(f"w:{slot}"), fonts["latin"])
        rf.set(qn("w:eastAsia"), fonts["heading_cjk" if heading else "body_cjk"])
        lang = rpr.find(qn("w:lang"))
        if lang is None:
            lang = OxmlElement("w:lang")
            rpr.append(lang)
        lang.set(qn("w:val"), "en-US")
        lang.set(qn("w:eastAsia"), "zh-CN")
        color = rpr.find(qn("w:color"))
        for key in list(color.attrib):
            if "theme" in key.lower():
                del color.attrib[key]
        ppr = style.element.get_or_add_pPr()
        border = ppr.find(qn("w:pBdr"))
        if border is not None:
            ppr.remove(border)
        pf = style.paragraph_format
        pf.space_before = Pt(12 if heading and role != "title" else 0)
        pf.space_after = Pt(3 if role == "figure" else 6)
        pf.line_spacing = 1.5 if profile == "zh" and role == "body" else 1.25
        pf.first_line_indent = Pt(24 if profile == "zh" and role == "body" else 0)
        pf.keep_with_next = heading
        pf.keep_together = heading or role == "caption"
        pf.widow_control = True
        if role in {"title", "figure", "equation", "caption"}:
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif role == "body" and profile == "en":
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.line_spacing = 2.0
            pf.first_line_indent = Inches(0.5)
            pf.space_after = Pt(0)
    mathpr = doc.settings.element.find(qn("m:mathPr"))
    if mathpr is None:
        mathpr = OxmlElement("m:mathPr")
        doc.settings.element.append(mathpr)
    mathfont = mathpr.find(qn("m:mathFont"))
    if mathfont is None:
        mathfont = OxmlElement("m:mathFont")
        mathpr.insert(0, mathfont)
    mathfont.set(qn("m:val"), fonts["math"])


def simple_paragraph(p):
    # Only replace plain text or empty formatting exemplars. Keep fields,
    # bookmarks, tracked changes, drawings, and section breaks intact.
    for child in p:
        if child.tag == qn("w:pPr"):
            continue
        if child.tag != qn("w:r") or any(c.tag not in {qn("w:t"), qn("w:rPr")} for c in child):
            return False
    return True


def insertion_point(doc):
    body = doc.element.body
    paragraphs = list(body.findall(qn("w:p")))
    markers = [p for p in paragraphs if "".join(p.xpath(".//w:t/text()")).strip() == "{{CONTENT}}"]
    if len(markers) > 1:
        raise ValueError("Multiple {{CONTENT}} markers. Keep one standalone marker in the main body.")
    if markers:
        p = markers[0]
        if not simple_paragraph(p):
            raise ValueError("Use {{CONTENT}} in a standalone paragraph without fields, bookmarks, or revisions.")
        return p
    if any(child.tag not in {qn("w:p"), qn("w:sectPr")} for child in body) or any(
            not simple_paragraph(p) or any(t.strip() for t in p.xpath(".//w:t/text()")) for p in paragraphs):
        raise ValueError("Prefilled/structured template: insert a standalone {{CONTENT}} paragraph at the intended location.")
    if paragraphs and paragraphs[-1].find("w:pPr/w:sectPr", namespaces=paragraphs[-1].nsmap) is None:
        return paragraphs[-1]
    return body.sectPr


def exemplar(anchor):
    if anchor.tag != qn("w:p"):
        return None, None
    ppr = deepcopy(anchor.find(qn("w:pPr")))
    if ppr is not None:
        for key in ("sectPr", "pageBreakBefore"):
            node = ppr.find(qn(f"w:{key}"))
            if node is not None:
                ppr.remove(node)
    marker_pr = ppr.find(qn("w:rPr")) if ppr is not None else None
    runpr = deepcopy(anchor.find("w:r/w:rPr", namespaces=anchor.nsmap))
    if marker_pr is not None:
        if runpr is None:
            runpr = deepcopy(marker_pr)
        else:
            for child in marker_pr:
                target = runpr.find(child.tag)
                if target is None:
                    runpr.append(deepcopy(child))
                elif child.tag == qn("w:rFonts"):
                    for attr, family in child.attrib.items():
                        slot = etree.QName(attr).localname
                        counterpart = slot[:-5] if slot.endswith("Theme") else slot + "Theme"
                        if attr not in target.attrib and qn("w:" + counterpart) not in target.attrib:
                            target.set(attr, family)
    return ppr, runpr


def containing_section(doc, anchor):
    for el in [anchor, *anchor.itersiblings()]:
        section = el if el.tag == qn("w:sectPr") else el.find("w:pPr/w:sectPr", namespaces=el.nsmap)
        if section is not None:
            return Section(section, doc.part)
    raise ValueError("Missing section properties at the insertion point.")


def find_style(doc, label):
    name = text_value(label, "style").casefold()
    for style in doc.styles:
        if style.type == WD_STYLE_TYPE.PARAGRAPH and name in {(style.name or "").casefold(), style.style_id.casefold()}:
            return style
    return None


def allow_tall_math(p, doc):
    """Relax exactly-spaced lines locally for native math, retaining the minimum."""
    props = [p._p.pPr]
    style = p.style
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        props.append(style.element.find(qn("w:pPr")))
        style = style.base_style
    defaults = doc.styles.element.xpath("./w:docDefaults/w:pPrDefault/w:pPr")
    props.extend(defaults)
    spacing = [pr.find(qn("w:spacing")) for pr in props if pr is not None]
    rule = next((s.get(qn("w:lineRule")) for s in spacing if s is not None and s.get(qn("w:lineRule"))), None)
    if rule == "exact":
        twips = next((int(s.get(qn("w:line"))) for s in spacing if s is not None and s.get(qn("w:line"))), None)
        if twips and twips > 0:
            p.paragraph_format.line_spacing = Pt(twips / 20)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        else:
            p.paragraph_format.line_spacing = 1.0
        ppr = p._p.get_or_add_pPr()
        snap = ppr.find(qn("w:snapToGrid"))
        if snap is None:
            snap = OxmlElement("w:snapToGrid")
            ppr.insert_element_before(snap, "w:spacing", "w:ind", "w:jc", "w:rPr", "w:sectPr")
        snap.set(qn("w:val"), "0")


def role_style(doc, role, explicit, seed, warnings):
    if explicit is not None:
        style = find_style(doc, explicit)
        if style is None:
            raise ValueError(f"Unknown paragraph style '{explicit}' for {role}.")
        return style
    if role == "body" and seed is not None:
        seed_style = seed.find(qn("w:pStyle"))
        if seed_style is not None:
            style = find_style(doc, seed_style.get(qn("w:val")))
            if style is not None:
                return style
    style = find_style(doc, ROLE_STYLES[role])
    if style is None and role.startswith("heading"):
        level = int(role.removeprefix("heading")) - 1
        for item in doc.styles:
            if item.type == WD_STYLE_TYPE.PARAGRAPH and item.element.xpath(f"./w:pPr/w:outlineLvl[@w:val='{level}']"):
                return item
    if style is None:
        if role not in {"body", "figure", "equation"}:
            warnings.append(f"Template lacks {ROLE_STYLES[role]}; using its default paragraph style. Map styles.{role} to override.")
        style = doc.styles.default(WD_STYLE_TYPE.PARAGRAPH)
    return style


def pandoc_program():
    if os.environ.get("PANDOC"):
        exe = shutil.which(os.environ["PANDOC"])
        if not exe:
            raise ValueError("PANDOC does not point to an executable.")
        return exe
    if shutil.which("pandoc"):
        return shutil.which("pandoc")
    try:
        import pypandoc
        return pypandoc.get_pandoc_path()
    except (ImportError, OSError):
        raise ValueError("Markdown and equations require Pandoc on PATH, PANDOC=/path/to/pandoc, or pip install pypandoc-binary.") from None


def convert_math(keys):
    if not keys:
        return {}
    exe = pandoc_program()
    probe = subprocess.run([exe, "-f", "markdown", "-t", "json"], input=b"", capture_output=True, check=True)
    ast = json.loads(probe.stdout)
    ast["blocks"] = [{"t": "Para", "c": [{"t": "Math", "c": [{"t": kind}, tex]}]} for kind, tex in keys]
    # JSON AST passes TeX as a literal math node, without Markdown escaping,
    # scripts, file includes, or delimiter heuristics.
    result = subprocess.run([exe, "--fail-if-warnings", "-f", "json", "-t", "docx", "-o", "-"],
                            input=json.dumps(ast).encode("utf-8"), capture_output=True, timeout=120)
    if result.returncode:
        raise ValueError("LaTeX conversion failed: " + result.stderr.decode("utf-8", "replace").strip())
    with ZipFile(BytesIO(result.stdout)) as z:
        document = etree.fromstring(z.read("word/document.xml"))
    paragraphs = document.findall("w:body/w:p", namespaces=document.nsmap)
    if len(paragraphs) != len(keys):
        raise ValueError("Pandoc returned an unexpected number of formula paragraphs.")
    converted = {}
    for key, p in zip(keys, paragraphs):
        node = p.find(qn("m:oMathPara")) if key[0] == "DisplayMath" else p.find(qn("m:oMath"))
        if node is None or not any((t.text or "").strip() for t in node.iter(qn("m:t"))):
            raise ValueError(f"Cannot verify editable Word math for: {key[1]}")
        converted[key] = node
    return converted


def parse_blocks(spec, markdown=False):
    blocks = spec.get("blocks")
    if not isinstance(blocks, list) or not blocks:
        raise ValueError("Provide a non-empty blocks array.")
    keys, prepared = {}, []
    for index, b in enumerate(blocks, 1):
        if not isinstance(b, dict):
            raise ValueError(f"Block {index} must be an object.")
        kind = b.get("type")
        literal = b.get("preserve_text", False)
        if type(literal) is not bool:
            raise ValueError(f"Block {index}: preserve_text must be true or false.")
        if "style" in b:
            text_value(b["style"], f"Block {index} style")
        if kind in {"heading", "paragraph", "title"}:
            if kind == "heading" and (type(b.get("level", 1)) != int or not 1 <= b.get("level", 1) <= 9):
                raise ValueError(f"Block {index}: heading level must be 1..9.")
            if ("text" in b) == ("runs" in b):
                raise ValueError(f"Block {index}: provide exactly one of text or runs.")
            if "text" in b:
                if not isinstance(b["text"], str):
                    raise ValueError(f"Block {index}: text must be a string.")
            elif not isinstance(b["runs"], list) or not b["runs"]:
                raise ValueError(f"Block {index}: runs must be a non-empty array.")
            runs = markdown_runs(b["runs"], keys) if markdown else content_runs(b.get("runs", [b.get("text")]), literal, keys)
            if not runs:
                continue
            b = {**b, "runs": runs}
        elif kind == "equation":
            keys["DisplayMath", text_value(b.get("latex"), "latex")] = None
        elif kind == "table":
            b = validate_table(b)
        elif kind == "figure":
            text_value(b.get("path"), "figure.path")
            if "caption" in b:
                caption = b["caption"]
                if not isinstance(caption, str):
                    raise ValueError(f"Block {index}: caption must be a string.")
                caption = caption if literal else clean_text_prefixes(caption)
                b = {**b, "caption": caption if caption.strip() else ""}
        else:
            raise ValueError(f"Block {index}: unsupported type {kind!r}.")
        prepared.append(b)
    if not prepared:
        raise ValueError("No usable content remains after removing decorative markers.")
    return prepared, convert_math(keys)


def black_math(formulas):
    for node in formulas.values():
        for run in node.iter(qn("m:r")):
            rpr = run.find(qn("w:rPr"))
            if rpr is None:
                rpr = OxmlElement("w:rPr")
                run.insert(int(run.find(qn("m:rPr")) is not None), rpr)
            color = rpr.find(qn("w:color"))
            if color is None:
                color = OxmlElement("w:color")
                rpr.append(color)
            color.attrib.clear()
            color.set(qn("w:val"), "000000")


def dimension(value, label):
    if type(value) not in {float, int} or not math.isfinite(value) or value <= 0:
        raise ValueError(f"{label} must be a positive number in cm.")
    return Cm(value)


def figure_size(image, section, block):
    s = section
    width = available_column_width(section, default_width=Cm(21))
    height = (s.page_height or Cm(29.7)) - (s.top_margin or 0) - (s.bottom_margin or 0)
    if width <= 0 or height <= Cm(1.5):
        raise ValueError("Invalid printable area. Check section margins and columns.")
    caption_reserve = Cm(1.5) if block.get("caption") else 0
    height_cap = dimension(block["max_height_cm"], "max_height_cm") if "max_height_cm" in block else height * 0.48
    height_cap = min(height - caption_reserve, height_cap)
    target = dimension(block["width_cm"], "width_cm") if "width_cm" in block else image.width
    return int(min(width, target, height_cap * image.width / image.height))


def start_word_list(doc, style, start):
    """Restart this list with the template's own numbering and marker format."""
    try:
        part = doc.part.numbering_part
    except NotImplementedError:
        raise ValueError("This template has no Word numbering definitions. Add a numbered or bulleted list style in Word.") from None
    root = part.element
    num_ids = []
    seen = set()
    current = style
    while current is not None and current.style_id not in seen:
        seen.add(current.style_id)
        num_ids = current.element.xpath("./w:pPr/w:numPr/w:numId/@w:val")
        if num_ids:
            break
        current = current.base_style
    if not num_ids:
        raise ValueError(f"Template style '{style.name}' has no native list definition. Assign numbering to that style in Word.")
    try:
        base = root.num_having_numId(int(num_ids[0]))
    except (KeyError, ValueError):
        raise ValueError(f"Missing list definition for template style '{style.name}'.") from None
    # Copy overrides as well as the abstract definition ID so a template's
    # custom marker, indentation and character font survive.
    new = root.add_num(base.abstractNumId.val)
    for override in base.findall(qn("w:lvlOverride")):
        new.append(deepcopy(override))
    level = new.find("w:lvlOverride[@w:ilvl='0']", namespaces=new.nsmap)
    if level is None:
        level = new.add_lvlOverride(0)
    existing = level.find(qn("w:startOverride"))
    if existing is None:
        level.add_startOverride(start)
    else:
        existing.set(qn("w:val"), str(start))
    return new.numId


def publish_new(result, out):
    """Never replace an existing path, even on volumes without hard links."""
    try:
        os.link(result, out)
        return
    except FileExistsError:
        raise
    except OSError as exc:
        unsupported = {errno.EPERM, errno.EACCES, errno.EOPNOTSUPP, errno.ENOSYS, errno.EXDEV}
        if exc.errno not in unsupported and getattr(exc, "winerror", None) not in {1, 50}:
            raise
    if os.name == "nt":
        # Windows rename fails if the target already exists, including on FAT.
        os.rename(result, out)
        return
    # Claim the name exclusively before writing on POSIX filesystems without
    # link support. If the copy fails, remove only the file we created.
    with result.open("rb") as source:
        dest = out.open("xb")
        try:
            with dest:
                shutil.copyfileobj(source, dest)
        except BaseException:
            out.unlink(missing_ok=True)
            raise


def write_template_output(source, generated, out, numbering_path=None):
    # Merge only the edited body, added media/parts and new relationships.
    # Preserve package parts that a general-purpose library may round-trip
    # differently (e.g. theme, settings, custom XML, headers and style data).
    with ZipFile(source) as old, ZipFile(generated) as new, ZipFile(out, "w") as dst:
        original = set(old.namelist())
        used_names = original.union(new.namelist())
        renamed_media = {}
        for item in old.infolist():
            path = item.filename
            data = old.read(item)
            if path == "word/document.xml":
                data = new.read(path)
            elif path == numbering_path:
                data = new.read(path)
            elif path == "[Content_Types].xml":
                types = etree.fromstring(data)
                main = types.find(f"{CT}Override[@PartName='/word/document.xml']")
                changed = main.get("ContentType") != DOCUMENT_CT
                main.set("ContentType", DOCUMENT_CT)
                known = {(n.tag, n.get("Extension") or n.get("PartName")) for n in types}
                for node in etree.fromstring(new.read(path)):
                    if (node.tag, node.get("Extension") or node.get("PartName")) not in known:
                        types.append(deepcopy(node))
                        changed = True
                if changed:
                    data = xml_bytes(types)
            elif path == "word/_rels/document.xml.rels":
                rels = etree.fromstring(data)
                ids = {n.get("Id") for n in rels}
                changed = False
                for rel in etree.fromstring(new.read(path)):
                    if rel.get("Id") not in ids:
                        # An unreferenced media part in the user's ZIP can
                        # occupy a name python-docx considered free.
                        part_path = posixpath.normpath(posixpath.join("word", rel.get("Target"))).lstrip("/")
                        if (rel.get("Type", "").endswith("/image") and part_path in original and
                                new.read(part_path) != old.read(part_path)):
                            if part_path not in renamed_media:
                                stem, ext = posixpath.splitext(part_path)
                                counter = 1
                                while (candidate := f"{stem}-inserted-{counter}{ext}") in used_names:
                                    counter += 1
                                renamed_media[part_path] = candidate
                                used_names.add(candidate)
                            rel.set("Target", posixpath.relpath(renamed_media[part_path], "word"))
                        rels.append(deepcopy(rel))
                        changed = True
                if changed:
                    data = xml_bytes(rels)
            dst.writestr(item, data)
        for item in new.infolist():
            if item.filename in renamed_media:
                dst.writestr(renamed_media[item.filename], new.read(item), compress_type=item.compress_type)
            elif item.filename not in original:
                dst.writestr(item, new.read(item))


def build(args):
    source = args.input.resolve()
    out = args.output.resolve()
    template = args.template.resolve() if args.template else discover_template(args.project_dir.resolve())
    if out.suffix.casefold() != ".docx" or out in {template, source}:
        raise ValueError("Choose a distinct output .docx file.")
    if out.exists() and not args.force:
        raise ValueError(f"Output exists. Choose a new name or pass --force: {out}")
    text = source.read_text(encoding="utf-8-sig")
    markdown = source.suffix.casefold() in {".md", ".markdown"}
    spec = markdown_spec(text, pandoc_program()) if markdown else json.loads(text)
    if not isinstance(spec, dict):
        raise ValueError("Input JSON must be an object.")
    profile = args.profile or spec.get("profile", "zh")
    if profile not in {"zh", "en"}:
        raise ValueError("profile must be zh or en.")
    stylemap = spec.get("styles", {})
    if getattr(args, "style_map", None):
        mapping = json.loads(args.style_map.read_text(encoding="utf-8-sig"))
        if not isinstance(mapping, dict) or not isinstance(stylemap, dict):
            raise ValueError("Style maps must be JSON objects mapping content roles to Word paragraph styles.")
        stylemap = {**stylemap, **mapping}
    if not isinstance(stylemap, dict) or set(stylemap) - (set(ROLE_STYLES) | {"list_bullet", "list_number"}):
        raise ValueError("Unknown styles key. Use a role named in the content schema.")
    for role, label in stylemap.items():
        text_value(label, f"styles.{role}")
    warnings = []
    fonts = None
    doc = load_template(template) if template else Document()
    if template:
        if spec.get("fonts"):
            warnings.append("Using template fonts. The fonts setting applies to fallback profiles only.")
    else:
        fonts = choose_fonts(spec.get("fonts", {}), warnings)
        fallback_styles(doc, profile, fonts)
    anchor = insertion_point(doc)
    seed, mark = exemplar(anchor)
    section = containing_section(doc, anchor)
    seed_break = anchor.find("w:pPr/w:pageBreakBefore", namespaces=anchor.nsmap) if anchor.tag == qn("w:p") else None
    blocks, formulas = parse_blocks(spec, markdown=markdown)
    if not template:
        black_math(formulas)
    resolved = {}

    @lru_cache(maxsize=None)
    def get_style(role, override):
        style = role_style(doc, role, override, seed, warnings)
        resolved.setdefault(role, set()).add(style.name if style else "(document default)")
        return style

    def paragraph(role, override=None):
        override = override or stylemap.get(role)
        p = doc.add_paragraph()
        anchor.addprevious(p._p)
        if role == "body" and override is None and seed is not None:
            p._p.insert(0, deepcopy(seed))
        style = get_style(role, override)
        if style is not None:
            p.style = style
        return p

    list_groups = {}
    for index, b in enumerate(blocks):
        kind = b["type"]
        if kind == "table":
            table = insert_table(doc, anchor, b, template=bool(template), section=section)
            if index == 0 and seed_break is not None:
                first = table.cell(0, 0).paragraphs[0]
                first.paragraph_format.page_break_before = seed_break.get(qn("w:val"), "1") not in {"0", "off", "false"}
            continue
        role = {"paragraph": "body", "heading": f"heading{b.get('level', 1)}"}.get(kind, kind)
        block_style = b.get("style")
        if markdown and "list_group" in b:
            list_role = "list_number" if block_style == "List Number" else "list_bullet"
            block_style = stylemap.get(list_role, block_style)
        p = paragraph(role, block_style)
        if markdown and "list_group" in b:
            group = b["list_group"]
            if group not in list_groups:
                list_groups[group] = start_word_list(doc, p.style, b["list_start"])
            num_pr = p._p.get_or_add_pPr().get_or_add_numPr()
            num_pr.get_or_add_ilvl().val = 0
            num_pr.get_or_add_numId().val = list_groups[group]
        if index == 0 and seed_break is not None:
            p.paragraph_format.page_break_before = seed_break.get(qn("w:val"), "1") not in {"0", "off", "false"}
        if kind in {"heading", "paragraph", "title"}:
            for run in b.get("runs", [b.get("text")]):
                if isinstance(run, str) or "text" in run:
                    r = p.add_run(run if isinstance(run, str) else run["text"])
                    if role == "body" and not (b.get("style") or stylemap.get("body")) and mark is not None:
                        r._r.insert(0, deepcopy(mark))
                    if isinstance(run, dict):
                        if run["bold"]:
                            r.bold = True
                        if run["italic"]:
                            r.italic = True
                else:
                    p._p.append(deepcopy(formulas["InlineMath", run["math"]]))
            if p._p.find(qn("m:oMath")) is not None:
                allow_tall_math(p, doc)
        elif kind == "equation":
            p._p.append(deepcopy(formulas["DisplayMath", b["latex"]]))
            allow_tall_math(p, doc)
        elif kind == "figure":
            path = source.parent / b["path"]
            try:
                img = Image.from_file(str(path))
            except (UnrecognizedImageError, UnexpectedEndOfFileError) as exc:
                raise ValueError(f"Unsupported or damaged figure: {path}. Use a PNG or JPEG image.") from exc
            p.add_run().add_picture(str(path), width=figure_size(img, section, b))
            # Inline images in an exact text-line box would be clipped.
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.keep_with_next = bool(b.get("caption"))
            if b.get("caption"):
                cap = paragraph("caption")
                cap.add_run(b["caption"])
                cap.paragraph_format.keep_with_next = False
    if anchor.tag == qn("w:p"):
        if anchor.find("w:pPr/w:sectPr", namespaces=anchor.nsmap) is None:
            anchor.getparent().remove(anchor)
        else:
            if seed_break is not None:
                seed_break.getparent().remove(seed_break)
            for run in anchor.findall(qn("w:r")):
                anchor.remove(run)
    out.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out.parent) as tmp:
        result = Path(tmp) / "result.docx"
        if template:
            memory = BytesIO()
            doc.save(memory)
            number_part = str(doc.part.numbering_part.partname).lstrip("/") if list_groups else None
            write_template_output(template, memory, result, number_part)
        else:
            doc.save(result)
        Document(result)  # Validate before exposing the file.
        if args.force:
            os.replace(result, out)
        else:
            publish_new(result, out)
    return {"output": str(out), "template": str(template) if template else None,
            "profile": "template" if template else profile, "fonts": fonts,
            "styles": {k: sorted(v) for k, v in resolved.items()},
            "equation_occurrences": len(doc.element.body.xpath(".//m:oMath")), "warnings": list(dict.fromkeys(warnings))}


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--input", required=True, type=Path, help="UTF-8 content JSON or Markdown (.md, .markdown)")
    ap.add_argument("--output", required=True, type=Path)
    ap.add_argument("--template", type=Path, help="An explicit blank DOCX/DOTX or a template with {{CONTENT}}")
    ap.add_argument("--style-map", type=Path, help="UTF-8 JSON mapping roles such as title or heading1 to Word styles")
    ap.add_argument("--project-dir", type=Path, default=Path.cwd(), help="Search root (default: current directory)")
    ap.add_argument("--profile", choices=("zh", "en"), help="Fallback profile (default: input profile or zh)")
    ap.add_argument("--force", action="store_true", help="Allow replacement of an existing output, never the template")
    args = ap.parse_args()
    try:
        print(json.dumps(build(args), ensure_ascii=False, indent=2))
    except (ValueError, OSError, BadZipFile, subprocess.SubprocessError, etree.XMLSyntaxError) as exc:
        ap.exit(2, f"Error: {exc}\n")


if __name__ == "__main__":
    # Windows pipelines otherwise emit locale-encoded JSON paths and style names.
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    main()
