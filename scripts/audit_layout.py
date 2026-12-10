"""Locate Word main-story settings that can cause pagination gaps (requires lxml)."""

import argparse
import json
import sys
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from lxml import etree as ET


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
NS = {"w": W, "wp": WP}
DOCUMENT = "word/document.xml"
STYLES = "word/styles.xml"
OFF = {"0", "false", "off", "no"}


def w(name):
    return f"{{{W}}}{name}"


def attr(node, name, default=None):
    return node.get(w(name), default) if node is not None else default


def number(value):
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def read_xml(archive, member):
    parser = ET.XMLParser(resolve_entities=False, no_network=True)
    return ET.fromstring(archive.read(member), parser)


class ParagraphStyles:
    def __init__(self, root):
        styles = root.findall("w:style[@w:type='paragraph']", NS)
        self.styles = {attr(s, "styleId"): s for s in styles}
        self.default = next((key for key, s in self.styles.items()
                             if attr(s, "default", "0").lower() not in OFF), None)
        self.defaults = root.find("w:docDefaults/w:pPrDefault/w:pPr", NS)

    def layers(self, paragraph):
        direct = paragraph.find(w("pPr"))
        yield direct
        style = attr(paragraph.find("w:pPr/w:pStyle", NS), "val", self.default)
        seen = set()
        while style in self.styles and style not in seen:
            seen.add(style)
            definition = self.styles[style]
            yield definition.find(w("pPr"))
            style = attr(definition.find(w("basedOn")), "val")
        yield self.defaults


def setting(layers, name, key="val", present=None):
    for layer in layers:
        node = layer.find(w(name)) if layer is not None else None
        if node is None:
            continue
        value = attr(node, key, present)
        if value is not None:
            return value
    return None


def on(layers, name):
    value = setting(layers, name, present="1")
    return value is not None and value.lower() not in OFF


def body_size(section):
    """Approximate the main body in twips; leave unknown dimensions unestimated."""
    if section is None:
        return None, None
    size, margin = section.find(w("pgSz")), section.find(w("pgMar"))
    width, height = (number(attr(size, k)) for k in ("w", "h"))
    left, right, top, bottom = (number(attr(margin, k)) for k in ("left", "right", "top", "bottom"))
    body_w = width - left - right if None not in (width, left, right) else None
    body_h = height - abs(top) - abs(bottom) if None not in (height, top, bottom) else None
    return body_w, body_h


def page_sizes(body, paragraphs):
    section = body.find(w("sectPr"))
    sizes = {}
    dimensions = body_size(section)
    for p in reversed(paragraphs):
        boundary = p.find("w:pPr/w:sectPr", NS)
        if boundary is not None:
            dimensions = body_size(boundary)
        sizes[p] = dimensions
    return sizes


def spacing_issues(layers):
    for key, label in (("before", "段前"), ("after", "段后")):
        auto = setting(layers, "spacing", key + "Autospacing")
        if auto is not None and auto.lower() not in OFF:
            continue
        lines = number(setting(layers, "spacing", key + "Lines"))
        points = number(setting(layers, "spacing", key))
        if lines not in (None, 0):
            if lines >= 200:
                yield f"{label}间距 {lines / 100:g} 行。"
        elif points is not None and points >= 480:
            yield f"{label}间距 {points / 20:g} 磅。"
    line = number(setting(layers, "spacing", "line"))
    rule = setting(layers, "spacing", "lineRule") or "auto"
    if line is not None and rule in {"exact", "atLeast"} and line >= 720:
        yield f"行距设为{'固定值' if rule == 'exact' else '最小值'} {line / 20:g} 磅。"
    if line is not None and rule == "auto" and line >= 720:
        yield f"行距为 {line / 240:g} 倍。"


def inspect(archive):
    root = read_xml(archive, DOCUMENT)
    if root.tag != w("document"):
        raise ValueError("需要 Word 过渡型 OOXML 主文档。请将文件另存为常规 DOCX 后再检查。")
    body = root.find(w("body"))
    if body is None:
        raise ValueError("文档缺少 w:body。")
    styles = ParagraphStyles(read_xml(archive, STYLES) if STYLES in archive.namelist() else ET.Element(w("styles")))
    # Ignore text boxes, deleted text and non-selected alternative representations.
    exclusion = "[not(ancestor::w:txbxContent or ancestor::w:del or ancestor::w:moveFrom or ancestor::*[local-name()='Fallback'])]"
    paragraphs = body.xpath(".//w:p" + exclusion, namespaces=NS)
    tables = body.xpath(".//w:tbl" + exclusion, namespaces=NS)
    sizes = page_sizes(body, paragraphs)
    findings = []
    locations = {}

    def add(code, location, detail):
        findings.append({"code": code, "location": location, "detail": detail})

    keep_chain, empty_chain = [], []

    def flush(chain, threshold, code, detail):
        if len(chain) >= threshold:
            add(code, f"{chain[0]}–{chain[-1]}", detail)
        chain.clear()

    def flush_keep():
        flush(keep_chain, 2, "keep-next-chain", "连续段落启用了“与下段同页”。与下一段合并后，整组可能被移至下一页。")

    def flush_empty():
        flush(empty_chain, 2, "empty-paragraphs", "连续空段占据正文空间。检查模板是否需要预留这些空段。")

    prev = None
    for i, p in enumerate(paragraphs, 1):
        ident = f"P{i}"
        locations[ident] = p
        layers = list(styles.layers(p))
        if prev is not p.getprevious():
            flush_keep()
            flush_empty()
        prev = p
        if on(layers, "keepNext"):
            keep_chain.append(ident)
        else:
            flush_keep()
        if all(child.tag == w("pPr") for child in p) and p.find("w:pPr/w:sectPr", NS) is None:
            empty_chain.append(ident)
        else:
            flush_empty()
        if on(layers, "pageBreakBefore"):
            add("page-break-before", ident, "段落启用了“段前分页”，可能由样式继承。")
        if p.xpath(".//w:br[@w:type='page'][not(ancestor::w:txbxContent or ancestor::w:del)]", namespaces=NS):
            add("manual-page-break", ident, "段内含手动分页符，删除普通回车可能无法消除空白。")
        if on(layers, "keepLines") and next(p.iterancestors(w("tc")), None) is None:
            add("keep-lines", ident, "启用了“段中不分页”，长段可能被整体移至下一页。")
        for detail in spacing_issues(layers):
            add("large-spacing", ident, detail + " 对照模板和渲染页检查。")
        width, height = sizes[p]
        drawings = p.xpath(".//wp:inline | .//wp:anchor", namespaces=NS)
        for drawing in drawings:
            if next(drawing.iterancestors(w("p")), None) is not p:
                continue
            if drawing.tag == f"{{{WP}}}anchor":
                wrapping = next((ET.QName(n).localname for n in drawing
                                 if isinstance(n.tag, str) and ET.QName(n).localname.startswith("wrap")), "未知")
                add("floating-object", ident, f"浮动对象环绕方式 {wrapping}。检查锚点与对象位置，确认绕排是否挤开文字。")
            extent = drawing.find(f"{{{WP}}}extent")
            if extent is None:
                continue
            for tag, allowed, label in (("cy", height, "高"), ("cx", width, "宽")):
                actual = number(extent.get(tag))
                if actual is None or not allowed or allowed <= 0:
                    continue
                ratio = actual / (allowed * 635)  # 635 EMU per twip
                if ratio > 1.002 or (tag == "cy" and ratio >= 0.70):
                    add("large-object", ident, f"对象{label}约为整页正文区{label}的 {ratio:.0%}。核查当前栏、表格单元格、题注及剩余页面空间。")
    flush_keep()
    flush_empty()

    for i, table in enumerate(tables, 1):
        rows = [r for r in table.xpath(".//w:tr" + exclusion, namespaces=NS)
                if next(r.iterancestors(w("tbl")), None) is table]
        for j, row in enumerate(rows, 1):
            props = row.find(w("trPr"))
            location = f"T{i}/R{j}"
            if on([props], "cantSplit"):
                add("unsplittable-row", location, "行设置了“禁止跨页断行”，较高的行可能被整体推到下一页。")
            if props is not None:
                for h in props.findall(w("trHeight")):
                    amount = number(attr(h, "val"))
                    if amount is not None and (attr(h, "hRule") == "exact" or amount >= 1440):
                        add("row-height", location, f"指定行高 {amount / 20:g} 磅（{attr(h, 'hRule', 'auto')}）。核查行内是否留白或文本被裁切。")
    sections = [p.find("w:pPr/w:sectPr", NS) for p in paragraphs]
    sections.append(body.find(w("sectPr")))
    for i, section in enumerate((s for s in sections if s is not None), 1):
        kind = attr(section.find(w("type")), "val", "nextPage")
        if kind in ("oddPage", "evenPage"):
            add("parity-section", f"S{i}", f"本节按{'奇数' if kind == 'oddPage' else '偶数'}页起始，双面排版可能自动补空白页。")
        elif i > 1 and kind == "nextPage":
            add("next-page-section", f"S{i}", "本节从新页起始。若上节末尾同时存在手动分页，检查是否重复。")
    return root, styles, locations, findings


def check_edit_target(archive, source, output):
    if output.suffix.lower() != source.suffix.lower():
        raise ValueError("请保留输入文件的扩展名，以匹配 Word 文件包类型。")
    if output.resolve() == source.resolve() or output.exists():
        raise ValueError("输出必须是尚不存在的新文件，以保留原件。")
    if any(name.lower().startswith("_xmlsignatures/") for name in archive.namelist()):
        raise ValueError("此文档包含数字签名。修改会使签名失效，请先准备可编辑副本。")
    if len(set(archive.namelist())) != len(archive.namelist()):
        raise ValueError("文件包存在同名成员，请先用 Word 另存可编辑副本。")
    if "word/settings.xml" in archive.namelist():
        settings = read_xml(archive, "word/settings.xml")
        protection = settings.find(w("documentProtection"))
        if attr(protection, "enforcement", "0").lower() not in OFF:
            raise ValueError("文稿已启用编辑保护。请提供可编辑的副本。")


def repair(source, output, archive, root, styles, locations, selected):
    check_edit_target(archive, source, output)
    for ident in selected:
        if ident not in locations or not on(styles.layers(locations[ident]), "keepNext"):
            raise ValueError(f"{ident} 不存在或未启用“与下段同页”，未输出修改件。")
    for ident in selected:
        p = locations[ident]
        props = p.find(w("pPr"))
        if props is None:
            props = ET.Element(w("pPr"))
            p.insert(0, props)
        flag = props.find(w("keepNext"))
        if flag is None:
            flag = ET.Element(w("keepNext"))
            style = props.find(w("pStyle"))
            props.insert(props.index(style) + 1 if style is not None else 0, flag)
        flag.set(w("val"), "0")
    xml = ET.tostring(root.getroottree(), encoding="UTF-8", xml_declaration=True, standalone=True)
    # Exclusive creation also protects an existing destination if another job races us.
    with output.open("xb") as destination:
        try:
            with ZipFile(destination, "w") as result:
                result.comment = archive.comment
                for item in archive.infolist():
                    payload = xml if item.filename == DOCUMENT else archive.read(item)
                    result.writestr(item, payload)
        except BaseException:
            destination.close()
            output.unlink(missing_ok=True)
            raise


def main():
    parser = argparse.ArgumentParser(description="定位正文分页与留白的可能成因。默认仅读取，需结合 Word 或 PDF 的实际页核查。")
    parser.add_argument("document", type=Path)
    parser.add_argument("--json", action="store_true", help="输出 JSON")
    parser.add_argument("--release-keep-next", metavar="Pn", action="append", default=[],
                        help="仅在指定段落关闭“与下段同页”，可重复")
    parser.add_argument("--output", type=Path, help="修改件的新路径")
    args = parser.parse_args()
    if bool(args.release_keep_next) != bool(args.output):
        parser.error("--release-keep-next 和 --output 需同时使用。")
    selected = list(dict.fromkeys(args.release_keep_next))
    try:
        with ZipFile(args.document) as archive:
            root, styles, locations, findings = inspect(archive)
            if args.output:
                repair(args.document, args.output, archive, root, styles, locations, selected)
        if args.output:
            with ZipFile(args.output) as archive:
                _, _, _, findings = inspect(archive)
    except (BadZipFile, ValueError, OSError, KeyError, ET.XMLSyntaxError) as error:
        parser.exit(2, f"检查失败：{error}\n")
    report = {"document": str(args.output or args.document), "paragraphs": len(locations),
              "released_keep_next": selected, "findings": findings}
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"{report['document']}　正文段落 {len(locations)}　待核查设置 {len(findings)}")
        if selected:
            print("已在新文件中关闭“与下段同页”：" + ", ".join(selected))
        for f in findings:
            print(f"{f['location']}  [{f['code']}]  {f['detail']}")
        print("位置 P 是正文 XML 段落序号（含表格），T/R 是表和行，S 是节。请结合渲染页面判断是否修改。")


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    main()
