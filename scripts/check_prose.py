"""Review bilingual academic prose locally. Results are editorial questions."""

import argparse
import json
import re
import sys
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from lxml import etree as ET

if __package__:
    from .audit_layout import DOCUMENT, NS, read_xml, w
else:
    from audit_layout import DOCUMENT, NS, read_xml, w


# Each expression matches the wording under review, not the substantive claim.
RULES = [
    ("empty-disclaimer",
     r"任何研究都(?:不可避免地|难免)?(?:存在|有)(?:一定的|一些)?局限性|与(?:所有|任何)研究一样[，,]\s*本研究(?:也)?(?:有|存在)(?:一定的|一些)?局限性|"
     r"这并不意味着(?:该|本|这一)?(?:研究|方法|方案)(?:是)?(?:完美无缺|毫无局限)(?:的)?",
     r"\b(?:no study is without limitations|as with (?:all|any) (?:research|studies|study),? (?:our|this) study (?:has|is subject to) (?:some |certain )?limitations|"
     r"this (?:does not mean|is not to say) (?:that )?(?:our|the|this) (?:approach|method|study) is (?:perfect|without limitations))\b",
     "笼统地承认局限，读者还不知道哪个结论受影响。",
     "哪项设计、数据或假设限制了哪个结论？若下文已说明，可直接从那里开始。",
     "The caveat leaves the affected claim unspecified.",
     "Which design choice, data limit or assumption constrains which conclusion?"),
    ("vague-attribution",
     r"(?:有(?:关)?研究|已有研究|众多研究|大量研究)(?:表明|指出|显示|认为)|(?<![\u3400-\u9fff])研究(?:表明|显示)|(?:有专家|业内人士|不少学者|一些专家|有学者|专家们)(?:普遍)?(?:认为|指出|表示)",
     r"\b(?:(?:some |many |numerous |previous )?(?:studies|researchers|experts) (?:have )?(?:shown|show|suggest|argue|believe|agree|say)|"
     r"(?:previous |prior )?research (?:has shown|shows|suggests)|industry (?:observers|experts) (?:have )?(?:noted|say|believe))\b",
     "观点或结果被归给了未指明的来源。", "哪项研究或哪位作者支持这句话？核对来源后补引，或改述自己掌握的证据。",
     "The evidence is attributed to an unnamed group.",
     "Which study or author supports the claim? Check the source before attributing it."),
    ("grandiose-impact",
     r"(?:具有|有着)(?:划时代|里程碑式|颠覆性)(?:的)?意义|(?:产生|带来)(?:了)?(?:广泛而)?深远(?:的)?影响|(?:彻底改变|颠覆)(?:整个)?(?:行业|领域)(?:格局)?|为[^。！？；\n]{0,12}(?:开辟了|开启了)(?:全新|崭新)(?:的)?(?:时代|纪元)",
     r"\b(?:(?:marks?|represents?) (?:a |an )?(?:groundbreaking |historic )?(?:milestone|turning point) in (?:the history|the evolution) of|"
     r"(?:revolutioni[sz](?:e|es|ing)|transform(?:s|ing)?) the entire (?:field|industry)|ushers? in a (?:new|transformative) era|"
     r"(?:far-reaching|profound) implications for the (?:whole|entire) (?:field|industry))\b",
     "宣称的影响范围大于短语本身提供的证据。", "实际改变了什么指标、流程或做法？影响在哪些范围内得到验证？",
     "The phrase makes a broad claim about impact.", "What measurable outcome or practice changed, and over what scope?"),
    ("stacked-hedges",
     r"(?:或许|也许)(?:在一定程度上)?(?:可能|也许)|(?:似乎|可能)(?:在某种程度上|在一定程度上)(?:可能|似乎|或许)|可能(?:也许|或许)|似乎(?:有可能|可能)",
     r"\b(?:(?:may|might|could) (?:perhaps|possibly|potentially)|(?:perhaps|possibly) (?:may|might|could)|"
     r"(?:seems?|appears?) (?:that (?:it|this) (?:might|may) possibly|to (?:perhaps|potentially|possibly)))\b",
     "相邻的词重复表达同一层不确定性。", "数据支持哪一种程度的判断？保留有依据的限定和统计区间。",
     "Several nearby words express overlapping uncertainty.", "Which qualifier reflects the evidence? Keep any statistical interval and its interpretation."),
    ("hollow-transition",
     r"值得(?:特别)?(?:注意|指出|一提)的是|(?:需要|有必要)(?:特别)?(?:强调|指出)的是|众所周知[，,]|毋庸置疑(?:的是)?[，,]",
     r"\b(?:it (?:is|should be) (?:also )?(?:worth noting|important to note|noted) that|"
     r"it (?:goes|should go) without saying that|needless to say)\b",
     "开头提醒读者留意，却没有说明与上文的关系。", "能否从观察结果或具体关系起笔？若确需强调，请点明原因。",
     "The opening asks for attention without explaining the connection.", "Can the sentence start with the finding or name its relation to the preceding claim?"),
]
PATTERNS = [(category, re.compile(pattern, re.I), reason, prompt)
            for category, zh, en, zh_reason, zh_prompt, en_reason, en_prompt in RULES
            for pattern, reason, prompt in [(zh, zh_reason, zh_prompt), (en, en_reason, en_prompt)]]

QUOTED = re.compile(r'''“[^”]*”|‘[^’]*’|「[^」]*」|『[^』]*』|"[^"\n]+"|(?<!\w)'[^'\n]+'(?!\w)|(`+)[^`\n]*?\1''')
REFERENCE = re.compile(r"\[\s*\d+(?:\s*[,，;；–—-]\s*\d+)*\s*\]|"
                       r"[（(][^()（）\n]{0,80}(?:19|20)\d{2}[a-z]?[^()（）\n]{0,40}[）)]|"
                       r"\b(?:doi\s*:|https?://doi\.org/)\s*10\.", re.I)
SENTENCE_END = re.compile(r"[。！？!?]|\.(?=\s+[A-Z]|\s*$)")
FENCE = re.compile(r"^\s{0,3}(`{3,}|~{3,})")


def text_paragraphs(path):
    """Use blank lines as paragraph breaks; retain line numbers in the file."""
    markdown = path.suffix.lower() == ".md"
    rows = []
    first = number = 0
    fence = ""
    for line_no, line in enumerate(path.read_text(encoding="utf-8-sig").splitlines() + [""], 1):
        opener = FENCE.match(line) if markdown else None
        skip = False
        if markdown and fence:
            skip = True
            if re.fullmatch(r" {0,3}" + re.escape(fence[0]) + "{" + str(len(fence)) + r",}\s*", line):
                fence = ""
        elif opener:
            fence = opener[1]
            skip = True
        elif markdown and line.lstrip().startswith(">"):
            skip = True
        if skip or not line.strip():
            if rows:
                number += 1
                yield number, first, "\n".join(rows)
                rows = []
        else:
            if not rows:
                first = line_no
            rows.append(line)


def docx_paragraphs(path):
    with ZipFile(path) as pkg:
        root = read_xml(pkg, DOCUMENT)
    body = root.find("w:body", NS)
    if body is None:
        raise ValueError("Missing Word document body.")
    valid = "not(ancestor::w:del or ancestor::w:moveFrom or ancestor::w:txbxContent or ancestor::*[local-name()='Fallback'])"
    for number, p in enumerate(body.xpath(".//w:p[" + valid + "]", namespaces=NS), 1):
        fragments = []
        for node in p.xpath(".//w:t | .//w:tab | .//w:br | .//w:cr", namespaces=NS):
            if next(node.iterancestors(w("p")), None) is not p:
                continue
            if any(a.tag in (w("del"), w("moveFrom")) for a in node.iterancestors()):
                continue
            fragments.append((node.text or "") if node.tag == w("t") else " ")
        yield number, None, "".join(fragments)


def review(path):
    suffix = path.suffix.lower()
    if suffix not in {".md", ".txt", ".docx"}:
        raise ValueError("Use a .txt, .md or .docx file.")
    paragraphs = docx_paragraphs(path) if suffix == ".docx" else text_paragraphs(path)
    findings = []
    for number, first_line, original in paragraphs:
        # Preserve offsets while shielding quoted examples and inline code.
        searchable = QUOTED.sub(lambda m: " " * len(m[0]), original)
        searchable = re.sub(r"\s", " ", searchable)
        spans = []
        for category, pattern, reason, prompt in PATTERNS:
            for match in pattern.finditer(searchable):
                if category == "vague-attribution":
                    # Sources commonly appear after the claim. Stop at the sentence,
                    # so a reference supporting the next claim cannot suppress this one.
                    sentence = SENTENCE_END.split(searchable[match.end():], 1)[0]
                    before = SENTENCE_END.split(searchable[:match.start()])[-1]
                    if REFERENCE.search(before + match[0] + sentence):
                        continue
                item = {"paragraph": f"P{number}", "category": category, "phrase": original[match.start():match.end()],
                        "reason": reason, "prompt": prompt}
                if first_line is not None:
                    item["line"] = first_line + original.count("\n", 0, match.start())
                spans.append((match.start(), item))
        findings.extend(item for _, item in sorted(spans, key=lambda pair: pair[0]))
    return {"findings": findings}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path, help="UTF-8 .txt/.md or Word .docx")
    parser.add_argument("--json", action="store_true", help="Print structured review prompts")
    args = parser.parse_args()
    try:
        report = review(args.file)
    except (OSError, ValueError, KeyError, BadZipFile, ET.XMLSyntaxError) as error:
        parser.exit(2, f"无法检查文稿：{error}\n")
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    elif not report["findings"]:
        print("未发现规则覆盖的措辞。")
    else:
        for row in report["findings"]:
            location = row["paragraph"] + (f"（第 {row['line']} 行）" if "line" in row else "")
            print(f"{location}　{row['phrase']}\n  {row['reason']}\n  {row['prompt']}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    main()
