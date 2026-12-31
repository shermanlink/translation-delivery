#!/usr/bin/env python3
"""Apply the documented bilingual rules to an unpacked copy of the A/B fixture.
This is the deterministic 'translation action' shared by both test arms; the
difference between arms is which workflow/tooling drives setup, inspection,
term baseline and audit."""

import argparse
import json
import re
from pathlib import Path

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def q(tag):
    return "{%s}%s" % (W, tag)


TEXT = {
    "数据导出操作规范": "Data Export Operation Specification",
    "1 范围": "1 Scope",
    "2 操作步骤": "2 Operation Steps",
    "本规范适用于业务数据的导出作业。": "This specification applies to the export operation of business data.",
    "导出前应确认账号权限与数据版本一致。": "Before exporting, confirm that the account permission matches the data version.",
    "系统接口 ExportAPI（0x1A）用于导出前校验。": "The system interface ExportAPI (0x1A) is used for validation before export.",
    "导出完成后应清理临时文件并重新核对记录数。": "After exporting, clean up temporary files and verify the record count again.",
    "阶段": "Stage",
    "步骤": "Step",
    "说明": "Description",
    "准备": "Preparation",
    "检查存储空间": "Check storage space",
    "确认可用空间充足": "Confirm sufficient free space",
    "确认导出参数": "Confirm export parameters",
    "参数应与记录一致": "Parameters must match the records",
    "执行": "Execution",
    "执行导出": "Perform export",
    "导出超时时间不超过 5000 ms": "Export timeout must not exceed 5000 ms",
    "示例文档 仅供参考": "Sample Document. For Reference Only.",
}


def make_run(text, size=None, with_break=True, color="002060"):
    run = etree.Element(q("r"))
    rpr = etree.SubElement(run, q("rPr"))
    fonts = etree.SubElement(rpr, q("rFonts"))
    fonts.set(q("ascii"), "Arial")
    fonts.set(q("hAnsi"), "Arial")
    fonts.set(q("eastAsia"), "Arial")
    etree.SubElement(rpr, q("color")).set(q("val"), color)
    if size:
        etree.SubElement(rpr, q("sz")).set(q("val"), str(size))
        etree.SubElement(rpr, q("szCs")).set(q("val"), str(size))
    if with_break:
        etree.SubElement(run, q("br"))
    node = etree.SubElement(run, q("t"))
    node.set(XML_SPACE, "preserve")
    node.text = text
    return run


def para_text(p):
    return "".join(t.text or "" for t in p.iter(q("t")))


def find_paragraph(root, text):
    for p in root.iter(q("p")):
        if para_text(p) == text:
            return p
    raise ValueError("paragraph not found: %s" % text)


def append_english(p, text, size=None):
    p.append(make_run(text, size=size))


def clone_body_paragraph(p, text, size=24):
    clone = etree.fromstring(etree.tostring(p))
    ppr = clone.find(q("pPr"))
    if ppr is not None:
        for spacing in ppr.findall(q("spacing")):
            ppr.remove(spacing)
        spacing = etree.Element(q("spacing"))
        spacing.set(q("before"), "0")
        spacing.set(q("after"), "0")
        # spacing belongs before ind/jc; after pStyle is valid for our fixture
        pstyle = ppr.find(q("pStyle"))
        if pstyle is not None:
            pstyle.addnext(spacing)
        else:
            ppr.insert(0, spacing)
    for child in list(clone):
        if child.tag != q("pPr"):
            clone.remove(child)
    clone.append(make_run(text, size=size))
    p.addnext(clone)


def translate_document(xml_path):
    tree = etree.parse(str(xml_path))
    root = tree.getroot()
    stats = {"paragraphs_soft_break": 0, "paragraphs_cloned": 0, "toc_inline": 0}

    # Title: soft break + normalise hanging indent (style 720/360 -> 360/0)
    title = find_paragraph(root, "数据导出操作规范")
    ppr = title.find(q("pPr"))
    for child in list(ppr):
        if child.tag == q("ind"):
            ppr.remove(child)
    ind = etree.SubElement(ppr, q("ind"))
    ind.set(q("left"), "360")
    append_english(title, TEXT["数据导出操作规范"], size=32)
    stats["paragraphs_soft_break"] += 1

    # Section headings: soft break, keep TOC entry count unchanged
    for heading, size in (("1 范围", 28), ("2 操作步骤", 28)):
        p = find_paragraph(root, heading)
        append_english(p, TEXT[heading], size=size)
        stats["paragraphs_soft_break"] += 1

    # Body paragraphs: clone, keep ind via basedOn style, zero paragraph spacing
    body_paras = [
        "本规范适用于业务数据的导出作业。",
        "导出前应确认账号权限与数据版本一致。",
        "系统接口 ExportAPI（0x1A）用于导出前校验。",
        "导出完成后应清理临时文件并重新核对记录数。",
    ]
    for text in body_paras:
        p = find_paragraph(root, text)
        clone_body_paragraph(p, TEXT[text])
        stats["paragraphs_cloned"] += 1

    # TOC entries: inline " / English" inside <w:hyperlink>, before the tab run
    toc_map = {"_Toc1": "Scope", "_Toc2": "Operation Steps"}
    for hyperlink in root.iter(q("hyperlink")):
        anchor = hyperlink.get(q("anchor")) or ""
        if anchor not in toc_map:
            continue
        tab_run = None
        for run in hyperlink.iter(q("r")):
            if run.find(q("tab")) is not None:
                tab_run = run
                break
        if tab_run is None:
            continue
        tab_run.addprevious(make_run(" / " + toc_map[anchor], size=24, with_break=False))
        stats["toc_inline"] += 1

    # Table cells: same-cell soft break; exact row height -> atLeast
    for tbl in root.iter(q("tbl")):
        for tr in tbl.findall(q("tr")):
            trpr = tr.find(q("trPr"))
            trh = trpr.find(q("trHeight")) if trpr is not None else None
            if trh is not None and trh.get(q("hRule")) == "exact":
                trh.set(q("hRule"), "atLeast")
        for tc in tbl.iter(q("tc")):
            cell_text = "".join(t.text or "" for t in tc.iter(q("t"))).strip()
            if cell_text in TEXT:
                paragraphs = tc.findall(q("p"))
                if paragraphs:
                    append_english(paragraphs[0], TEXT[cell_text], size=24)

    tree.write(str(xml_path), xml_declaration=True, encoding="UTF-8", standalone=True)
    return stats


def translate_header_footer(xml_path, source_text, target_text):
    tree = etree.parse(str(xml_path))
    root = tree.getroot()
    for p in root.iter(q("p")):
        if para_text(p) == source_text:
            append_english(p, target_text, size=16)
            tree.write(str(xml_path), xml_declaration=True, encoding="UTF-8", standalone=True)
            return True
    raise ValueError("text not found in %s: %s" % (xml_path, source_text))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("unpacked_dir")
    parser.add_argument("--report")
    args = parser.parse_args()

    root = Path(args.unpacked_dir)
    stats = translate_document(root / "word" / "document.xml")
    stats["header_updated"] = translate_header_footer(
        root / "word" / "header1.xml", "数据导出操作规范", "Data Export Operation Specification")
    stats["footer_updated"] = translate_header_footer(
        root / "word" / "footer1.xml", "示例文档 仅供参考", "Sample Document. For Reference Only.")
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    if args.report:
        Path(args.report).write_text(json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
