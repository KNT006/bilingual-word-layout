"""Native Word data tables with one header row and rectangular plain-text cells."""

import math

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt


ALIGN = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}
PANDOC_ALIGN = {"AlignDefault": "default", "AlignLeft": "left",
                "AlignCenter": "center", "AlignRight": "right"}
EMPTY_ATTR = ["", [], []]


def validate_table(block):
    headers = block.get("headers")
    if not isinstance(headers, list) or not headers or not all(isinstance(s, str) for s in headers):
        raise ValueError("A table needs a nonempty headers array of plain-text strings.")
    rows = block.get("rows")
    if not isinstance(rows, list):
        raise ValueError("Provide table rows as an array of arrays.")
    for i, row in enumerate(rows, 1):
        if not isinstance(row, list) or len(row) != len(headers) or not all(isinstance(s, str) for s in row):
            raise ValueError(f"Table row {i} needs {len(headers)} plain-text cells.")
    if "style" in block and (not isinstance(block["style"], str) or not block["style"].strip()):
        raise ValueError("The table style must be a nonempty Word table style name or ID.")
    if "alignments" in block:
        values = block["alignments"]
        if (not isinstance(values, list) or len(values) != len(headers)
                or any(not isinstance(s, str) or s not in (*ALIGN, "default") for s in values)):
            raise ValueError("Provide one alignment per column: default, left, center, or right.")
    if "column_weights" in block:
        values = block["column_weights"]
        if (not isinstance(values, list) or len(values) != len(headers)
                or any(type(v) not in {int, float} or not math.isfinite(v) or v <= 0 for v in values)
                or not math.isfinite(sum(values))):
            raise ValueError("Provide one positive, finite column weight per column.")
    return block


def _plain_row(row):
    attr, cells = row
    if attr != EMPTY_ATTR:
        raise ValueError("Table row attributes require a custom table workflow.")
    values = []
    for attr, align, rowspan, colspan, blocks in cells:
        if attr != EMPTY_ATTR or align["t"] != "AlignDefault" or rowspan != 1 or colspan != 1:
            raise ValueError("Table cell attributes, local alignment and merged cells are unsupported.")
        if len(blocks) > 1 or any(b["t"] not in {"Plain", "Para"} for b in blocks):
            raise ValueError("Use one plain-text paragraph per Markdown table cell.")
        fragments = []
        for inline in blocks[0]["c"] if blocks else ():
            kind = inline["t"]
            if kind == "Str":
                fragments.append(inline["c"])
            elif kind in {"Space", "SoftBreak"}:
                fragments.append(" ")
            elif kind == "LineBreak":
                fragments.append("\n")
            else:
                raise ValueError(f"Markdown table cells must be plain text; found {kind}.")
        values.append("".join(fragments))
    return values


def table_from_pandoc(node):
    """Interpret the modern Pandoc Table AST; preserve alignment and column ratios."""
    if len(node["c"]) != 6:
        raise ValueError("Use a recent Pandoc version with the six-field Table AST.")
    attr, caption, specs, head, bodies, foot = node["c"]
    if attr != EMPTY_ATTR or caption != [None, []]:
        raise ValueError("Place the table caption in a separate paragraph and remove table attributes.")
    if head[0] != EMPTY_ATTR or len(head[1]) != 1 or foot != [EMPTY_ATTR, []]:
        raise ValueError("Use a simple Markdown pipe table with one header row and no footer.")
    if len(bodies) != 1 or bodies[0][:3] != [EMPTY_ATTR, 0, []]:
        raise ValueError("Only a single plain table body without subheadings is supported.")
    headers = _plain_row(head[1][0])
    block = {"type": "table", "headers": headers, "rows": [_plain_row(row) for row in bodies[0][3]]}
    if len(specs) != len(headers):
        raise ValueError("Table column definitions and header dimensions differ.")
    alignments = [PANDOC_ALIGN[s[0]["t"]] for s in specs]
    if any(a != "default" for a in alignments):
        block["alignments"] = alignments
    widths = [s[1].get("c") for s in specs]
    if any(width is not None for width in widths):
        spare = 1 - sum(width for width in widths if width is not None)
        default = spare / widths.count(None) if widths.count(None) and spare > 0 else 1 / len(widths)
        block["column_weights"] = [default if width is None else width for width in widths]
    return validate_table(block)


def available_column_width(section, *, default_width=None):
    """Width in EMUs of the narrowest text column at the actual insertion point."""
    page_width = section.page_width or default_width or Inches(8.5)
    width = page_width - (section.left_margin or 0) - (section.right_margin or 0) - (section.gutter or 0)
    cols = section._sectPr.find(qn("w:cols"))
    if cols is not None:
        explicit = [int(col.get(qn("w:w"))) * 635 for col in cols.findall(qn("w:col"))
                    if col.get(qn("w:w")) is not None]
        count = max(1, int(cols.get(qn("w:num"), "1")))
        if explicit:
            width = min(width, min(explicit))
        elif count > 1:
            width = (width - (count - 1) * int(cols.get(qn("w:space"), "720")) * 635) // count
    if width <= 0:
        raise ValueError("The section has no usable column width. Check margins, gutter and columns.")
    return width


def insert_table(doc, anchor, block, *, template=False, section=None):
    """Insert immediately before an XML anchor, retaining section and package structure."""
    validate_table(block)
    requested = block.get("style")
    table_styles = [s for s in doc.styles if s.type == WD_STYLE_TYPE.TABLE]
    if requested:
        style = next((s for s in table_styles if requested in (s.name, s.style_id)), None)
        if style is None:
            raise ValueError(f"Unknown Word table style: {requested}")
    elif template:
        configured = doc.settings.element.find(qn("w:defaultTableStyle"))
        style = next((s for s in table_styles if configured is not None and
                      s.style_id == configured.get(qn("w:val"))), None)
    else:
        style = doc.styles["Table Grid"]
    headers = block["headers"]
    table = doc.add_table(rows=1 + len(block["rows"]), cols=len(headers), style=style)
    anchor.addprevious(table._tbl)
    width = available_column_width(section if section is not None else doc.sections[-1])
    weights = block.get("column_weights", [1] * len(headers))
    total = sum(weights)
    widths = [Emu(round(width * (weight / total))) for weight in weights]
    for col, length in zip(table.columns, widths):
        col.width = length
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    alignments = block.get("alignments", ["default"] * len(headers))
    for i, (row, values) in enumerate(zip(table.rows, [headers, *block["rows"]])):
        for cell, value, length, align in zip(row.cells, values, widths, alignments):
            cell.width = length
            p = cell.paragraphs[0]
            run = p.add_run(value)
            if align != "default":
                p.alignment = ALIGN[align]
            if not template and not requested:
                p.paragraph_format.first_line_indent = Pt(0)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.line_spacing = 1.15
                if i == 0:
                    run.bold = True
    return table
