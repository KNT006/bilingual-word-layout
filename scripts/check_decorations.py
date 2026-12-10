"""Compare section headers/footers and find manually typed decorative points."""
import argparse
import hashlib
import json
import posixpath
import sys
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from lxml import etree as ET

if __package__:
    from .audit_layout import DOCUMENT, NS, attr, read_xml, w
    from .build_docx import clean_text_prefixes
else:
    from audit_layout import DOCUMENT, NS, attr, read_xml, w
    from build_docx import clean_text_prefixes


REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
BODY = "w:body//w:p[not(ancestor::w:del or ancestor::w:moveFrom or ancestor::w:txbxContent or ancestor::*[local-name()='Fallback'])]"


def section_parts(pkg, doc):
    relfile = "word/_rels/document.xml.rels"
    links = {}
    if relfile in pkg.namelist():
        for rel in read_xml(pkg, relfile):
            if rel.get("TargetMode") != "External":
                links[rel.get("Id")] = posixpath.normpath(posixpath.join("word", rel.get("Target"))).lstrip("/")
    current = {}
    sections = []
    for sec in doc.xpath("w:body/w:sectPr | w:body//w:p/w:pPr/w:sectPr[not(ancestor::w:del or ancestor::w:moveFrom)]", namespaces=NS):
        for ref in sec:
            if ref.tag in (w("headerReference"), w("footerReference")):
                key = ("header" if ref.tag == w("headerReference") else "footer", attr(ref, "type", "default"))
                part = links.get(ref.get(REL))
                if not part or part not in pkg.namelist():
                    raise ValueError(f"页眉/页脚的关系缺失：{ref.get(REL)}")
                current[key] = part
        sections.append(current.copy())
    return sections


def linked_content(pkg, part):
    """Compare the relationship graph too, since a logo can change behind the same rId."""
    pending = [part]
    visited = set()
    hashes = {}
    while pending:
        source = pending.pop()
        if source in visited:
            continue
        visited.add(source)
        directory, name = posixpath.split(source)
        relfile = posixpath.join(directory, "_rels", name + ".rels")
        try:
            pkg.getinfo(relfile)
        except KeyError:
            continue
        relationships = read_xml(pkg, relfile)
        for rel in relationships:
            target = rel.get("Target")
            if not target:
                raise ValueError(f"缺少关系目标：{relfile}")
            key = (source, rel.get("Id"), rel.get("Type"))
            if rel.get("TargetMode") == "External":
                hashes[key] = ("external", target)
                continue
            target = posixpath.normpath(posixpath.join(directory, target)).lstrip("/")
            if target not in hashes:
                digest = hashlib.sha256()
                with pkg.open(target) as stream:
                    for chunk in iter(lambda: stream.read(65536), b""):
                        digest.update(chunk)
                hashes[target] = digest.digest()
            hashes[key] = target
            pending.append(target)
    return hashes


def inventory(path):
    with ZipFile(path) as pkg:
        doc = read_xml(pkg, DOCUMENT)
        if doc.tag != w("document") or doc.find(w("body")) is None:
            raise ValueError("需要 Word 过渡型 OOXML 主文档。请将文件另存为常规 DOCX 后再检查。")
        sections = section_parts(pkg, doc)
        parts = {}
        for part in {p for sec in sections for p in sec.values()}:
            root = read_xml(pkg, part)
            # A blank paragraph style may still show a border, so report even empty parts.
            parts[part] = {
                "xml": ET.tostring(root, method="c14n", exclusive=True),
                "links": linked_content(pkg, part),
                "preview": "".join(root.itertext()).strip()[:100],
                "has_field": bool(root.xpath(".//w:fldChar | .//w:fldSimple", namespaces=NS)),
                "has_object": bool(root.xpath(".//w:drawing | .//w:pict | .//w:object", namespaces=NS)),
            }
        markers = []
        for i, p in enumerate(doc.xpath(BODY, namespaces=NS), 1):
            fragments = []
            nodes = p.xpath(".//w:t | .//w:br | .//w:cr | .//w:tab | .//m:oMath",
                            namespaces={**NS, "m": "http://schemas.openxmlformats.org/officeDocument/2006/math"})
            for node in nodes:
                if next(node.iterancestors(w("p")), None) is not p:
                    continue
                if any(a.tag in (w("del"), w("moveFrom")) for a in node.iterancestors()):
                    continue
                if node.tag == w("t"):
                    fragments.append(node.text or "")
                elif node.tag in (w("br"), w("cr")):
                    fragments.append("\n")
                elif node.tag == w("tab"):
                    fragments.append("\t")
                elif node.tag.endswith("}oMath"):
                    fragments.append("\ufffc")
            line = "".join(fragments)
            cleaned = clean_text_prefixes(line)
            if cleaned != line:
                markers.append({"paragraph": f"P{i}", "text": line[:120], "suggested": cleaned[:120]})
    return sections, parts, markers


def inspect(path, template):
    sections, parts, markers = inventory(path)
    baseline, originals, _ = inventory(template) if template else ([], {}, [])
    result = []
    for i in range(max(len(sections), len(baseline))):
        actual = sections[i] if i < len(sections) else {}
        expected = baseline[i] if i < len(baseline) else {}
        for key in sorted(actual.keys() | expected.keys()):
            part = parts.get(actual.get(key))
            original = originals.get(expected.get(key))
            if template is None:
                status = "核对是否有明确要求"
            elif part is None:
                status = "母版有，文稿中缺少"
            elif original is None:
                status = "母版同节未设置"
            elif part["xml"] == original["xml"] and part["links"] == original["links"]:
                status = "与母版同节相同"
            else:
                status = "与母版同节有差异"
            result.append({"section": i + 1, "area": key[0], "variant": key[1], "status": status,
                           **{k: v for k, v in (part or {}).items() if k not in {"xml", "links"}}})
    return {"headers_footers": result, "typed_markers": markers}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    parser.add_argument("--template", type=Path)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    try:
        result = inspect(args.file, args.template)
    except (ValueError, OSError, BadZipFile, KeyError, ET.XMLSyntaxError) as exc:
        parser.exit(2, f"检查失败：{exc}\n")
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return
    print("分节引用的页眉页脚（含继承）：" + str(len(result["headers_footers"])))
    for row in result["headers_footers"]:
        print(f"  S{row['section']} {row['area']}/{row['variant']}  {row['status']}  {row.get('preview', '')}")
    print("疑似手打装饰点的段落：" + str(len(result["typed_markers"])))
    for row in result["typed_markers"]:
        print(f"  {row['paragraph']}  {row['text']!r} → {row['suggested']!r}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
