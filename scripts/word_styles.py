"""List Word paragraph styles or edit one style in a separate copy (requires lxml)."""

import argparse
import json
import math
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from lxml import etree as ET

from audit_layout import DOCUMENT, NS, OFF, STYLES, attr, read_xml, w


FONT_KEYS = {"eastAsia": "eastAsiaTheme", "ascii": "asciiTheme",
             "hAnsi": "hAnsiTheme", "cs": "cstheme"}
SPACING_KEYS = ("before", "beforeLines", "beforeAutospacing", "after", "afterLines",
                "afterAutospacing", "line", "lineRule")
AFTER_SPACING = ("ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
                 "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId",
                 "cnfStyle", "rPr", "sectPr", "pPrChange")
BEFORE_COLOR = ("rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
                "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden")
COLOR_KEYS = ("val", "themeColor", "themeTint", "themeShade")
NOTES = [
    "字体按段落样式、basedOn 和 docDefaults 逐层列出。theme 为主题槽，在 Word 中由主题和语言映射至字体。",
    "间距属性保留 Word 原始单位。before/after 为 1/20 磅，beforeLines/afterLines 为 1/100 行；line 在 auto 下为 1/240 行，在 exact/atLeast 下为 1/20 磅。",
    "直接格式计数来自正文（含表格单元格）。字符样式、表格样式、编号、段落与字符的直接设置可能覆盖段落样式。实际结果以渲染为准。",
    "颜色列记录 w:color。存在 themeColor 时，val 中的 RGB 可作为回退值。直接颜色单列统计，即使它与样式颜色相同。",
]


def style_index(root):
    return {attr(s, "styleId"): s for s in root.findall(w("style"))
            if attr(s, "type", "paragraph") == "paragraph"}


def style_chain(styles, ident):
    visited = []
    while ident in styles and ident not in visited:
        visited.append(ident)
        ident = attr(styles[ident].find(w("basedOn")), "val")
    return visited


def run_counts(document, styles):
    default = next((ident for ident, s in styles.items()
                    if attr(s, "default", "0").lower() not in OFF), None)
    counts = defaultdict(Counter)
    direct_colors = defaultdict(Counter)
    runs = document.xpath("w:body//w:r[not(ancestor::w:del or ancestor::w:moveFrom "
                          "or ancestor::w:txbxContent or ancestor::*[local-name()='Fallback'])]", namespaces=NS)
    for run in runs:
        p = next(run.iterancestors(w("p")), None)
        if p is None:
            continue
        ident = attr(p.find("w:pPr/w:pStyle", NS), "val", default)
        props = run.find(w("rPr"))
        if props is None:
            continue
        if any(isinstance(c.tag, str) and c.tag not in (w("rStyle"), w("rPrChange")) for c in props):
            counts[ident]["direct_format_runs"] += 1
        fonts = props.find(w("rFonts"))
        if fonts is not None and any(attr(fonts, k) is not None for k in (*FONT_KEYS, *FONT_KEYS.values())):
            counts[ident]["direct_font_runs"] += 1
        if props.find(w("rStyle")) is not None:
            counts[ident]["character_style_runs"] += 1
        color = color_attributes(props.find(w("color")))
        if color:
            direct_colors[ident][tuple(color.items())] += 1
    return counts, direct_colors


def color_attributes(node):
    return {key: attr(node, key) for key in COLOR_KEYS if attr(node, key) is not None}


def describe(root, styles, ident, counts, direct_colors):
    chain = style_chain(styles, ident)
    font_layers = [(key, styles[key].find("w:rPr/w:rFonts", NS)) for key in chain]
    space_layers = [(key, styles[key].find("w:pPr/w:spacing", NS)) for key in chain]
    font_layers.append(("docDefaults", root.find("w:docDefaults/w:rPrDefault/w:rPr/w:rFonts", NS)))
    space_layers.append(("docDefaults", root.find("w:docDefaults/w:pPrDefault/w:pPr/w:spacing", NS)))
    color_layers = [(key, styles[key].find("w:rPr/w:color", NS)) for key in chain]
    color_layers.append(("docDefaults", root.find("w:docDefaults/w:rPrDefault/w:rPr/w:color", NS)))
    color = None
    for source, layer in color_layers:
        values = color_attributes(layer)
        if values:
            color = {"source": source, **values}
            break
    fonts, spacing = {}, {}
    for slot, theme in FONT_KEYS.items():
        for source, layer in font_layers:
            literal, role = attr(layer, slot), attr(layer, theme)
            if role or literal:
                fonts[slot] = {"kind": "theme" if role else "font", "value": role or literal, "source": source}
                break
    for key in SPACING_KEYS:
        for source, layer in space_layers:
            value = attr(layer, key)
            if value is not None:
                spacing[key] = {"value": value, "source": source}
                break
    count = counts[ident]
    run_colors = [{"runs": n, **dict(spec)} for spec, n in direct_colors[ident].items()]
    return {"id": ident, "name": attr(styles[ident].find(w("name")), "val"), "inheritance": chain,
            "fonts": fonts, "color": color, "spacing": spacing, "direct_format_runs": count["direct_format_runs"],
            "direct_color_runs": sum(direct_colors[ident].values()), "direct_colors": run_colors,
            "direct_font_runs": count["direct_font_runs"], "character_style_runs": count["character_style_runs"]}


def child_before(parent, name, successors):
    node = parent.find(w(name))
    if node is None:
        node = ET.Element(w(name))
        tags = {w(tag) for tag in successors}
        i = next((i for i, child in enumerate(parent) if child.tag in tags), len(parent))
        parent.insert(i, node)
    return node


def change_style(root, styles, args):
    style = styles[args.style_id]
    tail = ("tblPr", "trPr", "tcPr", "tblStylePr")
    if args.cjk is not None or args.latin is not None:
        run = child_before(style, "rPr", tail)
        fonts = run.find(w("rFonts"))
        if fonts is None:
            fonts = ET.Element(w("rFonts"))
            run_style = run.find(w("rStyle"))
            run.insert(run.index(run_style) + 1 if run_style is not None else 0, fonts)
        for slot, face in (("eastAsia", args.cjk), ("ascii", args.latin), ("hAnsi", args.latin)):
            if face is not None:
                fonts.set(w(slot), face)
                fonts.attrib.pop(w(FONT_KEYS[slot]), None)
    if args.color is not None:
        run = child_before(style, "rPr", tail)
        color = run.find(w("color"))
        if color is None:
            color = ET.Element(w("color"))
            earlier_tags = {w(key) for key in BEFORE_COLOR}
            i = next((i for i, child in enumerate(run) if child.tag not in earlier_tags), len(run))
            run.insert(i, color)
        color.set(w("val"), args.color)
        for key in ("themeColor", "themeTint", "themeShade"):
            color.attrib.pop(w(key), None)
    if any(x is not None for x in (args.before_pt, args.after_pt, args.line_multiple)):
        paragraph = child_before(style, "pPr", ("rPr", *tail))
        spacing = child_before(paragraph, "spacing", AFTER_SPACING)
        inherited = [styles[key].find("w:pPr/w:spacing", NS) for key in style_chain(styles, args.style_id)[1:]]
        inherited.append(root.find("w:docDefaults/w:pPrDefault/w:pPr/w:spacing", NS))
        for key, value in (("before", args.before_pt), ("after", args.after_pt)):
            if value is not None:
                line_key = key + "Lines"
                base_lines = next((attr(layer, line_key) for layer in inherited
                                   if attr(layer, line_key) is not None), "0")
                if int(base_lines) != 0:
                    # In Word an inherited nonzero line-unit value beats a local twip value.
                    spacing.set(w(line_key), "0")
                else:
                    spacing.attrib.pop(w(line_key), None)
                automatic = key + "Autospacing"
                if any(attr(layer, automatic) is not None for layer in [spacing, *inherited]):
                    spacing.set(w(automatic), "0")
                spacing.set(w(key), str(round(value * 20)))
        if args.line_multiple is not None:
            spacing.set(w("lineRule"), "auto")
            spacing.set(w("line"), str(round(args.line_multiple * 240)))


def write_new(archive, source, output, styles):
    if output.suffix.lower() != source.suffix.lower():
        raise ValueError("请保留输入文件的扩展名，以匹配 Word 文件包类型。")
    if output.resolve() == source.resolve() or output.exists():
        raise ValueError("请指定尚不存在的新输出路径，以保留原件。")
    if any(name.lower().startswith("_xmlsignatures/") for name in archive.namelist()):
        raise ValueError("此文档包含数字签名。修改会使签名失效，请先准备可编辑副本。")
    if len(set(archive.namelist())) != len(archive.namelist()):
        raise ValueError("文件包存在同名成员，请先用 Word 另存可编辑副本。")
    xml = ET.tostring(styles.getroottree(), encoding="UTF-8", xml_declaration=True, standalone=True)
    destination = output.open("xb")
    try:
        with destination, ZipFile(destination, "w") as result:
            result.comment = archive.comment
            for item in archive.infolist():
                result.writestr(item, xml if item.filename == STYLES else archive.read(item))
    except BaseException:
        output.unlink(missing_ok=True)
        raise


def show(report):
    print(report["document"])
    for s in report["styles"]:
        print(f"{s['id']}　{s['name'] or ''}　继承顺序 {' → '.join(s['inheritance'])}")
        fonts = [f"{slot}={f['value']} ({f['kind']}@{f['source']})" for slot, f in s["fonts"].items()]
        gaps = [f"{key}={v['value']}@{v['source']}" for key, v in s["spacing"].items()]
        print("  字体　" + ("　".join(fonts) or "未指定"))
        if s["color"]:
            color = s["color"]
            src = "本样式" if color["source"] == s["id"] else "继承自 " + color["source"]
            spec = " ".join(f"{k}={color[k]}" for k in COLOR_KEYS if k in color)
            print(f"  样式文字色　{spec}（{src}）")
        else:
            print("  样式文字色　未指定")
        print("  间距　" + ("　".join(gaps) or "未指定"))
        print(f"  直接格式字符段 {s['direct_format_runs']}，含指定字体 {s['direct_font_runs']}，"
              f"含直接颜色 {s['direct_color_runs']}，使用字符样式 {s['character_style_runs']}")
        for color in s["direct_colors"]:
            spec = " ".join(f"{k}={color[k]}" for k in COLOR_KEYS if k in color)
            print(f"    直接文字色　{spec}（{color['runs']} 个字符段）")
    print("\n".join(NOTES))


def main():
    parser = argparse.ArgumentParser(description="查看 Word 模板的段落样式，或在新文件中精确修改一个样式。")
    parser.add_argument("document", type=Path)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--style-id", help="段落样式的 XML ID，可用于筛选或编辑")
    parser.add_argument("--cjk", help="东亚文字字体")
    parser.add_argument("--latin", help="ASCII 和高 ANSI 字体")
    parser.add_argument("--color", help="文字颜色的六位十六进制 RGB，如 000000")
    parser.add_argument("--before-pt", type=float, help="段前间距（磅）")
    parser.add_argument("--after-pt", type=float, help="段后间距（磅）")
    parser.add_argument("--line-multiple", type=float, help="倍数行距，如 1.5")
    parser.add_argument("--output", type=Path, help="修改件的新文件名")
    args = parser.parse_args()
    has_edits = any(v is not None for v in (args.cjk, args.latin, args.color, args.before_pt, args.after_pt, args.line_multiple))
    if bool(args.output) != has_edits or (has_edits and not args.style_id):
        parser.error("修改时需同时指定 --style-id、至少一个修改选项和 --output 新文件。")
    if any(v is not None and (not math.isfinite(v) or not 0 <= v <= (2**31 - 1) / 20)
           for v in (args.before_pt, args.after_pt)):
        parser.error("段落间距须为非负且可用 Word 长度单位表示的有限数值。")
    if args.line_multiple is not None and (not math.isfinite(args.line_multiple)
                                            or not 1 / 240 <= args.line_multiple <= (2**31 - 1) / 240):
        parser.error("倍数行距须为可用 Word 行距单位表示的正数（最小 1/240）。")
    if any(v is not None and not v.strip() for v in (args.cjk, args.latin)):
        parser.error("字体名不能为空。")
    if args.color is not None:
        match = re.fullmatch(r"#?([0-9a-fA-F]{6})", args.color.strip())
        if not match:
            parser.error("颜色须为六位十六进制 RGB，如 000000 或 #1A2B3C。")
        args.color = match.group(1).upper()
    try:
        with ZipFile(args.document) as archive:
            root = read_xml(archive, STYLES)
            if root.tag != w("styles"):
                raise ValueError("请使用常规过渡型 OOXML 文件。")
            styles = style_index(root)
            if args.style_id is not None and args.style_id not in styles:
                raise ValueError(f"段落样式 ID 不存在：{args.style_id}")
            counts, direct_colors = run_counts(read_xml(archive, DOCUMENT), styles)
            if has_edits:
                change_style(root, styles, args)
                write_new(archive, args.document, args.output, root)
            ids = [args.style_id] if args.style_id else styles.keys()
            report = {"document": str(args.output or args.document), "notes": NOTES,
                      "styles": [describe(root, styles, ident, counts, direct_colors) for ident in ids]}
    except (BadZipFile, OSError, ValueError, KeyError, ET.XMLSyntaxError) as error:
        parser.exit(2, f"样式处理失败：{error}\n")
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        show(report)


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    main()
