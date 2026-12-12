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
              "quote": {"left": 720}}.get(kind)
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


def build(data, output):
    name, number, surname, title = [required_string(data[k]) for k in ("name", "student_number", "surname", "title")]
    body, works = data["body"], data["works"]
    if not all(isinstance(items, list) and items for items in (body, works)):
        raise ValueError("body and works must each be a nonempty array")
    document = ET.Element(f"{{{W}}}document")
    content = word(document, "body")
    for line in [f"{name} / {number}", "Professor Hsinya Huang", "English Short Stories, Zen Koans, and Critical Reading (ESP)", "22 December 2026"]:
        paragraph(content, line, "heading")
    paragraph(content, title, "title")
    paragraphs = []
    for entry in body:
        quote = isinstance(entry, dict) and set(entry) == {"quote"}
        value = required_string(entry["quote"] if quote else entry)
        paragraph(content, value, "quote" if quote else "body")
        paragraphs.append(value)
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
    with ZipFile(output, "x", ZIP_DEFLATED) as archive:
        for path, element in parts.items():
            archive.writestr(path, ET.tostring(element, encoding="utf-8", xml_declaration=True))
    with ZipFile(output) as archive:
        if archive.testzip():
            raise ValueError("Invalid DOCX data")
        for path in parts:
            ET.fromstring(archive.read(path))
    count = len(" ".join(paragraphs).split())
    print(f"Body word estimate: {count}. Course range: 1500–2000. Verify selected body text in Word.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    build(json.loads(args.input.read_text(encoding="utf-8")), args.output)
