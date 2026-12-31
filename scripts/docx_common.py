#!/usr/bin/env python3
"""Read-only DOCX inspection helpers shared by the scripts."""

import hashlib
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

CN_RE = re.compile(r"[\u4e00-\u9fff]")
EN_RE = re.compile(r"[A-Za-z]{2,}")
AI_PATTERNS = ["含 AI 生成", "本文由 AI 生成", "内容由 AI 生成", "AILabel"]
INLINE_EN_RE = re.compile(r"[（(][^）)]*[A-Za-z]{2,}[^）)]*[）)]")
NAME_LIST_RE = re.compile(r"^[\u4e00-\u9fff]{2,4}(?:[、,，;；/\s]+[\u4e00-\u9fff]{2,4})*$")


def q(tag, ns=W):
    return "{%s}%s" % (ns, tag)


def direct_grid_cols(tbl):
    """Only the table's own w:tblGrid; never nested tables' gridCol."""
    grid = tbl.find(q("tblGrid"))
    if grid is None:
        return []
    return [int(gc.get(q("w")) or 0) for gc in grid.findall(q("gridCol"))]


def iter_body_blocks(container):
    """Yield w:p / w:tbl in document order, including those wrapped in w:sdt."""
    for child in list(container):
        if child.tag in (q("p"), q("tbl")):
            yield child
        elif child.tag == q("sdt"):
            content = child.find(q("sdtContent"))
            if content is not None:
                for item in iter_body_blocks(content):
                    yield item


def docprops_audit(xml_parts):
    core = xml_parts.get("docProps/core.xml", "")
    app = xml_parts.get("docProps/app.xml", "")
    custom = xml_parts.get("docProps/custom.xml", "")
    findings = []

    for prop in ("KSOProductBuildVer", "ICV"):
        if prop in custom:
            findings.append({"level": "FAIL", "field": "custom.xml", "detail": "WPS property %s" % prop})

    match = re.search(r"<Application>([^<]*)</Application>", app)
    application = match.group(1).strip() if match else None
    if application and any(token in application.lower() for token in ("wps", "kingsoft", "python", "openpyxl")):
        findings.append({"level": "FAIL", "field": "app.xml", "detail": "Application=%s" % application})

    core_fields = {}
    for tag in ("dc:title", "cp:keywords", "dc:description", "cp:lastModifiedBy"):
        match = re.search(r"<%s[^>]*>(.*?)</%s>" % (tag, tag), core, re.S)
        core_fields[tag] = (match.group(1).strip() if match else "")
    if not core_fields["dc:title"]:
        findings.append({"level": "WARN", "field": "core.xml", "detail": "dc:title empty"})
    if core_fields["cp:keywords"]:
        findings.append({"level": "WARN", "field": "core.xml", "detail": "cp:keywords non-empty"})
    if core_fields["dc:description"]:
        findings.append({"level": "WARN", "field": "core.xml", "detail": "dc:description non-empty"})
    modified_by = core_fields["cp:lastModifiedBy"].lower()
    if any(token in modified_by for token in ("wps", "kingsoft", "python", "openai", "trae")):
        findings.append({"level": "WARN", "field": "core.xml",
                         "detail": "lastModifiedBy=%s" % core_fields["cp:lastModifiedBy"]})

    return {
        "application": application,
        "core": core_fields,
        "findings": findings,
        "has_fail": any(item["level"] == "FAIL" for item in findings),
    }


def text_width_of(sect):
    pgsz = sect.find(q("pgSz"))
    pgmar = sect.find(q("pgMar"))
    width = int(pgsz.get(q("w")) or 0) if pgsz is not None else 0
    left = int(pgmar.get(q("left")) or 0) if pgmar is not None else 0
    right = int(pgmar.get(q("right")) or 0) if pgmar is not None else 0
    return max(0, width - left - right)


def md5_file(path):
    h = hashlib.md5()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def text_of(elem):
    return "".join(t.text or "" for t in elem.iter(q("t")))


def has_cn(text):
    return bool(CN_RE.search(text or ""))


def has_en(text):
    return bool(EN_RE.search(text or ""))


def run_is_english(run):
    rpr = run.find(q("rPr"))
    if rpr is None:
        return False
    fonts = rpr.find(q("rFonts"))
    if fonts is not None:
        ascii_font = fonts.get(q("ascii")) or ""
        if "arial" in ascii_font.lower():
            return True
    color = rpr.find(q("color"))
    if color is not None and (color.get(q("val")) or "").upper() == "002060":
        return True
    return False


def hyperlink_english_info(p):
    toc_cn = 0
    toc_missing_en = 0
    for hyperlink in p.iter(q("hyperlink")):
        anchor = hyperlink.get(q("anchor")) or ""
        if not anchor.startswith("_Toc"):
            continue
        hyperlink_text = text_of(hyperlink)
        if not has_cn(hyperlink_text):
            continue
        toc_cn += 1
        has_formatted_en = any(
            run_is_english(run) and has_en(text_of(run))
            for run in hyperlink.iter(q("r"))
        )
        if not has_formatted_en:
            toc_missing_en += 1
    return toc_cn, toc_missing_en


def para_info(p):
    text = text_of(p)
    runs = list(p.iter(q("r")))
    english = [text_of(r) for r in runs if run_is_english(r) and has_en(text_of(r))]
    english_like = [text_of(r) for r in runs if has_en(text_of(r))]
    toc_cn, toc_missing_en = hyperlink_english_info(p)
    return {
        "text": text,
        "has_cn": has_cn(text),
        "has_en": has_en(text),
        "english_runs": len(english),
        "english_like_runs": len(english_like),
        "english_text": " | ".join(english)[:300],
        "in_hyperlink": any(True for _ in p.iter(q("hyperlink"))),
        "inline_en_translation": bool(INLINE_EN_RE.search(text)),
        "toc_cn_hyperlinks": toc_cn,
        "toc_missing_en": toc_missing_en,
    }


def count_ai_marks(xml_parts):
    total = 0
    for text in xml_parts.values():
        for pattern in AI_PATTERNS:
            total += text.count(pattern)
    return total


def comments_info(names, doc_xml, xml_parts):
    parts = [n for n in names if re.match(r"word/(comments.*|people)\.xml$", n)]
    refs = sum(doc_xml.count(x) for x in ("commentReference", "commentRangeStart", "commentRangeEnd"))
    rels = xml_parts.get("word/_rels/document.xml.rels", "")
    content_types = xml_parts.get("[Content_Types].xml", "")
    registered = ("comments" in rels) or ("comments" in content_types)
    return {
        "parts": parts,
        "refs": refs,
        "registered": registered,
        "count": len(parts) + refs + (1 if registered else 0),
    }


def parse_docx(path):
    path = Path(path)
    info = {"file": str(path), "size": path.stat().st_size, "md5": md5_file(path)}
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        xml_parts = {}
        for name in names:
            if name.endswith((".xml", ".rels")):
                try:
                    xml_parts[name] = zf.read(name).decode("utf-8", "ignore")
                except Exception:
                    pass

    doc_xml = xml_parts.get("word/document.xml", "")
    if not doc_xml:
        raise ValueError("word/document.xml not found in %s" % path)
    root = ET.fromstring(doc_xml)

    paragraphs = [para_info(p) for p in root.iter(q("p"))]
    info["paragraphs"] = paragraphs
    info["paragraph_count"] = len(paragraphs)
    info["paragraphs_with_cn"] = sum(1 for p in paragraphs if p["has_cn"])
    info["paragraphs_with_en"] = sum(1 for p in paragraphs if p["has_en"])
    info["english_runs"] = sum(p["english_runs"] for p in paragraphs)
    info["english_like_runs"] = sum(p["english_like_runs"] for p in paragraphs)
    info["runs"] = sum(1 for _ in root.iter(q("r")))

    tables = []
    for tbl in root.iter(q("tbl")):
        grid = direct_grid_cols(tbl)
        rows = [tr for tr in tbl.findall(q("tr"))]
        exact_with_en = 0
        exact_bilingual = 0
        for tr in rows:
            trpr = tr.find(q("trPr"))
            trh = trpr.find(q("trHeight")) if trpr is not None else None
            if trh is None or (trh.get(q("hRule")) or "") != "exact":
                continue
            row_text = text_of(tr)
            if has_en(row_text):
                exact_with_en += 1
                if has_cn(row_text):
                    exact_bilingual += 1
        tables.append({
            "grid_cols": grid,
            "grid_sum": sum(grid),
            "rows": len(rows),
            "exact_height_with_en": exact_with_en,
            "exact_height_bilingual": exact_bilingual,
        })
    info["tables"] = tables
    info["table_count"] = len(tables)
    info["max_table_width"] = max([t["grid_sum"] for t in tables], default=0)
    info["exact_height_with_en"] = sum(t["exact_height_with_en"] for t in tables)
    info["exact_height_bilingual"] = sum(t["exact_height_bilingual"] for t in tables)

    sections = []
    for sect in root.iter(q("sectPr")):
        pgsz = sect.find(q("pgSz"))
        pgmar = sect.find(q("pgMar"))
        width = int(pgsz.get(q("w")) or 0) if pgsz is not None else 0
        height = int(pgsz.get(q("h")) or 0) if pgsz is not None else 0
        left = int(pgmar.get(q("left")) or 0) if pgmar is not None else 0
        right = int(pgmar.get(q("right")) or 0) if pgmar is not None else 0
        sections.append({
            "page_w": width,
            "page_h": height,
            "orient": pgsz.get(q("orient")) if pgsz is not None else None,
            "left": left,
            "right": right,
            "text_width": max(0, width - left - right),
        })
    info["sections"] = sections
    info["section_count"] = len(sections)
    info["min_text_width"] = min([s["text_width"] for s in sections if s["text_width"] > 0], default=0)
    info["max_text_width"] = max([s["text_width"] for s in sections], default=0)

    section_details = []
    pending_tables = []
    pending_images = []
    body = root.find(q("body"))
    if body is not None:
        for child in iter_body_blocks(body):
            if child.tag == q("tbl"):
                pending_tables.append(sum(direct_grid_cols(child)))
                pending_images.extend(int(e.get("cx") or 0) for e in child.iter(q("extent", WP)))
            elif child.tag == q("p"):
                pending_images.extend(int(e.get("cx") or 0) for e in child.iter(q("extent", WP)))
                ppr = child.find(q("pPr"))
                sect = ppr.find(q("sectPr")) if ppr is not None else None
                if sect is not None:
                    section_details.append({
                        "text_width": text_width_of(sect),
                        "tables": pending_tables,
                        "images": pending_images,
                    })
                    pending_tables = []
                    pending_images = []
        body_sect = body.find(q("sectPr"))
        if body_sect is not None:
            section_details.append({
                "text_width": text_width_of(body_sect),
                "tables": pending_tables,
                "images": pending_images,
            })
            pending_tables = []
            pending_images = []
    if pending_tables or pending_images:
        section_details.append({
            "text_width": sections[-1]["text_width"] if sections else 0,
            "tables": pending_tables,
            "images": pending_images,
        })
    info["section_details"] = section_details

    table_violations = []
    image_violations = []
    for detail in section_details:
        limit = detail["text_width"]
        if limit <= 0:
            continue
        for width in detail["tables"]:
            if width > limit:
                table_violations.append({"width": width, "limit": limit, "over": width - limit})
        for cx in detail["images"]:
            twips = round(cx / 635)
            if twips > limit:
                image_violations.append({"cx_emu": cx, "cx_twips": twips, "limit": limit,
                                         "over": twips - limit})
    info["table_violations"] = table_violations
    info["image_violations"] = image_violations

    info["hyperlinks"] = sum(1 for _ in root.iter(q("hyperlink")))
    info["field_chars"] = sum(1 for _ in root.iter(q("fldChar")))
    info["instr_texts"] = [t.text or "" for t in root.iter(q("instrText"))]
    info["has_toc"] = any("TOC" in t.upper() for t in info["instr_texts"])
    info["drawings"] = sum(1 for _ in root.iter(q("drawing")))
    info["pictures"] = sum(1 for _ in root.iter(q("pict")))
    info["image_extents"] = [int(e.get("cx") or 0) for e in root.iter(q("extent", WP))]
    info["max_image_width"] = max(info["image_extents"], default=0)
    info["max_image_width_twips"] = max([round(cx / 635) for cx in info["image_extents"]], default=0)
    info["revisions"] = {
        "ins": sum(1 for _ in root.iter(q("ins"))),
        "del": sum(1 for _ in root.iter(q("del"))),
    }
    info["headers"] = [n for n in names if re.match(r"word/header\d*\.xml$", n)]
    info["footers"] = [n for n in names if re.match(r"word/footer\d*\.xml$", n)]
    settings = xml_parts.get("word/settings.xml", "")
    info["settings_track_revisions"] = ("trackRevisions" in settings) or ("revisionView" in settings)
    info["ai_marks"] = count_ai_marks(xml_parts)
    info["comments"] = comments_info(names, doc_xml, xml_parts)
    info["docprops"] = docprops_audit(xml_parts)
    info["all_text"] = "\n".join(p["text"] for p in paragraphs)
    info["zip_names"] = names
    return info


def summarize(info):
    return {
        "file": info["file"],
        "size": info["size"],
        "md5": info["md5"],
        "paragraphs": info["paragraph_count"],
        "paragraphs_with_chinese": info["paragraphs_with_cn"],
        "runs": info["runs"],
        "english_runs": info["english_runs"],
        "tables": info["table_count"],
        "hyperlinks": info["hyperlinks"],
        "field_chars": info["field_chars"],
        "has_toc": info["has_toc"],
        "sections": info["sections"],
        "section_count": info["section_count"],
        "headers": info["headers"],
        "footers": info["footers"],
        "drawings": info["drawings"],
        "pictures": info["pictures"],
        "max_table_width": info["max_table_width"],
        "max_image_width": info["max_image_width"],
        "max_image_width_twips": info["max_image_width_twips"],
        "min_text_width": info["min_text_width"],
        "max_text_width": info["max_text_width"],
        "section_details": info["section_details"],
        "table_violations": info["table_violations"],
        "image_violations": info["image_violations"],
        "exact_height_with_en": info["exact_height_with_en"],
        "exact_height_bilingual": info["exact_height_bilingual"],
        "revisions": info["revisions"],
        "ai_marks": info["ai_marks"],
        "comments": info["comments"],
        "docprops": info["docprops"],
    }
