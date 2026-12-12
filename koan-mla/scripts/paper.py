"""Build an ESP submission from author-approved paragraphs. Python 3, offline."""
import argparse
import json
import re
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
ET.register_namespace("w", W)
ET.register_namespace("r", R)


def word(parent, tag, **attrs):
    return ET.SubElement(parent, f"{{{W}}}{tag}", {f"{{{W}}}{k}": str(v) for k, v in attrs.items()})


def paragraph(parent, text, kind):
    p = word(parent, "p")
    props = word(p, "pPr")
    if kind == "works-title":
        word(props, "pageBreakBefore")
    word(props, "spacing", before=0, after=0, line=360, lineRule="auto")
    indent = {"body": {"firstLine": 720}, "entry": {"left": 720, "hanging": 720},
              "quote": {"left": 720}, "quote-continuation": {"left": 720, "firstLine": 360}}.get(kind)
    if indent:
        word(props, "ind", **indent)
    align = {"title": "center", "works-title": "center", "header": "right"}.get(kind, "left")
    word(props, "jc", val=align)
    for fragment in re.split(r"(\*[^*]+\*)", text):
        if not fragment:
            continue
        run = word(p, "r")
        rp = word(run, "rPr")
        word(rp, "rFonts", ascii="Times New Roman", hAnsi="Times New Roman", eastAsia="Times New Roman", cs="Times New Roman")
        if fragment.startswith("*") and fragment.endswith("*") and len(fragment) > 2:
            word(rp, "i")
            fragment = fragment[1:-1]
        word(rp, "sz", val=24)
        node = word(run, "t")
        node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        node.text = fragment
    return p


def relationships(rows):
    root = ET.Element("Relationships", xmlns=PKG)
    for rid, kind, target in rows:
        ET.SubElement(root, "Relationship", Id=rid, Type=f"{R}/{kind}", Target=target)
    return root


def required_string(value):
    if not isinstance(value, str) or not value.strip():
        raise ValueError("Empty or invalid text field")
    return value


def body_paragraphs(entries):
    for entry in entries:
        if isinstance(entry, str):
            yield "body", required_string(entry)
            continue
        if not isinstance(entry, dict) or set(entry) != {"quote"}:
            raise ValueError("Expected a paragraph or quote object")
        parts = entry["quote"]
        if isinstance(parts, str):
            parts = [parts]
        if not isinstance(parts, list) or not parts:
            raise ValueError("A block quote needs at least one paragraph")
        for index, part in enumerate(parts):
            yield "quote-continuation" if index else "quote", required_string(part)


REVIEW_ITEMS = {
    "selection": "選文搭配",
    "evidence": "兩個文本的具體證據與引文核對",
    "comparison": "比較分析",
    "reflection": "結論的個人事件",
    "citations": "文內引用與書目對應",
}


def build(data, output, mode="auto"):
    gaps, pending = [], []
    heading = []
    for key, label in [("name", "英文全名"), ("student_number", "學號"),
                       ("surname", "頁首姓氏"), ("title", "英文標題")]:
        value = data.get(key, "")
        if not isinstance(value, str):
            raise ValueError(f"{key} must be text")
        if not value.strip():
            gaps.append(label)
        heading.append(value.strip())
    name, number, surname, title = heading
    body, works = data["body"], data.get("works", [])
    if not isinstance(body, list) or not body or not isinstance(works, list):
        raise ValueError("Provide body paragraphs and a works array")
    works = [required_string(entry) for entry in works]
    if not works:
        gaps.append("缺少書目")
    review = data.get("review", {})
    if not isinstance(review, dict):
        raise ValueError("review must be an object")
    for key, label in REVIEW_ITEMS.items():
        state = review.get(key, "pending")
        if state == "missing":
            gaps.append(label)
        elif state == "pending":
            pending.append(label)
        elif state != "ok":
            raise ValueError(f"Invalid review status for {key}")
    document = ET.Element(f"{{{W}}}document")
    content = word(document, "body")
    for line in [f"{name} / {number}", "Professor Hsinya Huang", "English Short Stories, Zen Koans, and Critical Reading (ESP)", "22 December 2026"]:
        paragraph(content, line, "heading")
    paragraph(content, title, "title")
    paragraphs = list(body_paragraphs(body))
    for kind, value in paragraphs:
        paragraph(content, value, kind)
    if works:
        paragraph(content, "Works Cited" if len(works) > 1 else "Work Cited", "works-title")
    for entry in works:
        paragraph(content, required_string(entry), "entry")
    section = word(content, "sectPr")
    header_ref = word(section, "headerReference", type="default")
    header_ref.set(f"{{{R}}}id", "rIdHeader")
    word(section, "pgSz", w=12240, h=15840)
    word(section, "pgMar", top=1440, right=1440, bottom=1440, left=1440, header=720, footer=720, gutter=0)
    header = ET.Element(f"{{{W}}}hdr")
    hp = paragraph(header, surname + " ", "header")
    field = word(hp, "fldSimple", instr=" PAGE ")
    field.append(paragraph(ET.Element("holder"), "1", "header").find(f"{{{W}}}r"))
    types = ET.Element("Types", xmlns=CT)
    ET.SubElement(types, "Default", Extension="rels", ContentType="application/vnd.openxmlformats-package.relationships+xml")
    for part, kind in [("document", "document.main"), ("header1", "header")]:
        ET.SubElement(types, "Override", PartName=f"/word/{part}.xml",
                      ContentType=f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml")
    parts = {"[Content_Types].xml": types, "_rels/.rels": relationships([("rId1", "officeDocument", "word/document.xml")]),
             "word/document.xml": document, "word/header1.xml": header,
             "word/_rels/document.xml.rels": relationships([("rIdHeader", "header", "header1.xml")])}
    count = sum(len(value.split()) for _, value in paragraphs)
    print(f"正文估算 {count:,} 字（只計正文與其引文）。")
    if count < 1500:
        gaps.append(f"距離 1,500 字下限仍差 {1500-count:,} 字")
    elif count > 2000:
        gaps.append(f"超過 2,000 字上限 {count-2000:,} 字")
    for label, items in [("確定缺口", gaps), ("待確認", pending)]:
        if items:
            print(f"{label}：" + "、".join(items))
    if mode == "final" and (gaps or pending):
        raise ValueError("正式版尚未輸出。請先補足缺口並核對待確認項目。")
    draft = mode == "draft" or bool(gaps or pending)
    output = Path(output)
    if draft and not output.stem.endswith("-草稿"):
        output = output.with_name(output.stem + "-草稿" + output.suffix)
    with ZipFile(output, "x", ZIP_DEFLATED) as archive:
        for path, element in parts.items():
            archive.writestr(path, ET.tostring(element, encoding="utf-8", xml_declaration=True))
    with ZipFile(output) as archive:
        if archive.testzip():
            raise ValueError("Invalid DOCX data")
        for path in parts:
            ET.fromstring(archive.read(path))
        ns = {"w": W}
        doc = ET.fromstring(archive.read("word/document.xml"))
        hdr = ET.fromstring(archive.read("word/header1.xml"))
        for tree in [doc, hdr]:
            for para in tree.findall(".//w:p", ns):
                spacing = para.find("w:pPr/w:spacing", ns)
                if spacing is None or (spacing.get(f"{{{W}}}line"), spacing.get(f"{{{W}}}lineRule")) != ("360", "auto"):
                    raise ValueError("Word 行距驗證失敗")
            for run in tree.findall(".//w:r", ns):
                font = run.find("w:rPr/w:rFonts", ns)
                size = run.find("w:rPr/w:sz", ns)
                if (font is None or font.get(f"{{{W}}}ascii") != "Times New Roman"
                        or size is None or size.get(f"{{{W}}}val") != "24"):
                    raise ValueError("Word 字體或字級驗證失敗")
        margins = doc.find(".//w:pgMar", ns)
        page = hdr.find(".//w:fldSimple", ns)
        if (margins is None or any(margins.get(f"{{{W}}}{side}") != "1440"
                                   for side in ("top", "bottom", "left", "right"))
                or page is None or page.get(f"{{{W}}}instr", "").strip() != "PAGE"):
            raise ValueError("Word 邊界或頁碼驗證失敗")
        saved = doc.findall("w:body/w:p", ns)
        for para, (kind, _) in zip(saved[5:], paragraphs):
            indent = para.find("w:pPr/w:ind", ns)
            expected = {"body": {"firstLine": "720"}, "quote": {"left": "720"},
                        "quote-continuation": {"left": "720", "firstLine": "360"}}[kind]
            if indent is None or indent.attrib != {f"{{{W}}}{k}": v for k, v in expected.items()}:
                raise ValueError("正文縮排驗證失敗")
        for para in saved[6 + len(paragraphs):]:
            indent = para.find("w:pPr/w:ind", ns)
            if indent is None or indent.get(f"{{{W}}}hanging") != "720":
                raise ValueError("書目縮排驗證失敗")
    print(f"已核對 Word 字體、行距、邊界、縮排及頁碼。輸出：{output}")
    return output


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--mode", choices=["auto", "draft", "final"], default="auto")
    args = parser.parse_args()
    try:
        build(json.loads(args.input.read_text(encoding="utf-8")), args.output, args.mode)
    except (ValueError, KeyError, FileExistsError) as error:
        parser.exit(1, f"{error}\n")
