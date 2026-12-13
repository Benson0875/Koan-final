"""Read direct DOCX formatting for the ESP course. No AI, edits or network."""
import argparse
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def check_setting(element, attribute, expected, location, advice):
    actual = None if element is None else element.get(W + attribute)
    if actual is None:
        return f"待確認｜{location}：請在 Word 核對（可能繼承樣式）。{advice}"
    if actual != expected:
        return f"請核對｜{location}：{advice}"
    return f"符合直接設定｜{location}"


def inspect(document):
    sections = document.findall(".//" + W + "sectPr")
    for number, section in enumerate(sections, 1):
        for side, label in [("top", "上"), ("bottom", "下"), ("left", "左"), ("right", "右")]:
            yield check_setting(section.find(W + "pgMar"), side, "1440",
                                f"第 {number} 節{label}邊界", "設定為 1 英吋（2.54 公分）。")
    if not sections:
        yield "待確認｜請在 Word 核對各節的四邊邊界。"
    in_works = False
    for number, para in enumerate(document.findall(f"{W}body/{W}p"), 1):
        text = "".join(t.text or "" for t in para.iter(W + "t")).strip()
        if not text:
            continue
        props = para.find(W + "pPr")
        if text in ("Works Cited", "Work Cited"):
            in_works = True
            yield check_setting(para.find(f"{W}pPr/{W}jc"), "val", "center",
                                "書目標題", "將標題置中。")
            continue
        location = f"第 {number} 段"
        if in_works:
            yield check_setting(para.find(f"{W}pPr/{W}ind"), "hanging", "720",
                                location + "書目縮排", "第二行起懸掛縮排 0.5 英吋。")
        spacing = props.find(W + "spacing") if props is not None else None
        if spacing is None or spacing.get(W + "lineRule") != "auto":
            yield f"待確認｜{location}行距：請在 Word 段落設定核對 1.5 倍。"
        else:
            yield check_setting(spacing, "line", "360", location + "行距", "本課設定採 1.5 倍。")
    if not in_works:
        yield "待確認｜未辨認到獨立的書目標題段，請自行核對。"


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx")
    args = parser.parse_args()
    try:
        with ZipFile(args.docx) as archive:
            doc = ET.fromstring(archive.read("word/document.xml"))
        print("本機格式檢查：邊界、段落行距、書目標題與懸掛縮排。只檢查直接設定。")
        print("書目暫依課堂白板套用 1.5 倍；通用 MLA 採雙倍。")
        for result in inspect(doc):
            print(result)
        print("請另自行核對首頁、頁碼、字體、引文與書目對應及實際頁面。")
    except (OSError, BadZipFile, KeyError, ET.ParseError) as error:
        parser.exit(1, f"無法讀取 Word .docx：{error}\n")
