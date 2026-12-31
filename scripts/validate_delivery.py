#!/usr/bin/env python3
"""Compare a translation source with its bilingual output and report PASS/FAIL."""

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

from docx_common import CN_RE, EN_RE, NAME_LIST_RE, has_cn, has_en, parse_docx

TWIP_TOLERANCE = 8  # 0.14 mm: absorbs integer twip rounding when scaling table columns

ID_PATTERNS = [
    r"\b0x[0-9A-Fa-f]+\b",
    r"\b0b[01]+\b",
    r"\b[A-Z]{2,8}\s*[:=#]\s*[0-9A-Fa-fx]+\b",
    r"\b[A-Z]{2,8}[-_]\d{2,}\b",
    r"\b\d{4}[-/]\d{1,2}[-/]\d{1,2}\b",
]
AI_PATTERNS = ["含 AI 生成", "本文由 AI 生成", "内容由 AI 生成", "AILabel"]


def identifiers(text):
    found = set()
    for pattern in ID_PATTERNS:
        for match in re.finditer(pattern, text or "", re.IGNORECASE):
            found.add(re.sub(r"\s+", "", match.group(0)).upper())
    return found


def check(name, status, detail):
    return {"name": name, "status": status, "detail": detail}


def collect_pdf(path):
    import pdfplumber

    chunks = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages[:20]:
            chunks.append(page.extract_text() or "")
    return "\n".join(chunks)


def collect_xlsx(path):
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    chunks = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(values_only=True):
            for value in row:
                if value is not None:
                    chunks.append(str(value))
    return "\n".join(chunks)


def collect_pptx(path):
    from pptx import Presentation

    prs = Presentation(path)
    chunks = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                chunks.append(shape.text)
    return "\n".join(chunks)


def zip_text(path, name_filter=None):
    chunks = []
    with zipfile.ZipFile(path) as zf:
        for name in zf.namelist():
            if not name.endswith((".xml", ".rels")):
                continue
            if name_filter and not name_filter(name):
                continue
            try:
                chunks.append(zf.read(name).decode("utf-8", "ignore"))
            except Exception:
                pass
    return "\n".join(chunks)


def zip_comment_parts(path):
    with zipfile.ZipFile(path) as zf:
        return [
            n for n in zf.namelist()
            if re.search(r"(^|/)(comments.*|people)\.xml$", n)
        ]


def zip_ai_marks(path):
    text = zip_text(path)
    return sum(text.count(p) for p in AI_PATTERNS)


def metadata_marks(path):
    text = zip_text(path, lambda n: n.startswith("docProps/"))
    return [mark for mark in ("KSOProductBuildVer", "ICV", "WPS") if mark in text]


def text_from_any(path):
    suffix = Path(path).suffix.lower()
    if suffix == ".docx":
        return parse_docx(path)["all_text"]
    if suffix == ".xlsx":
        return collect_xlsx(path)
    if suffix == ".pptx":
        return collect_pptx(path)
    if suffix == ".pdf":
        return collect_pdf(path)
    raise ValueError("unsupported format: %s" % suffix)


def docx_checks(src, out):
    checks = []
    source_ids = identifiers(src["all_text"])
    output_ids = identifiers(out["all_text"])
    missing_ids = sorted(source_ids - output_ids)
    checks.append(
        check("identifiers", "FAIL" if missing_ids else "PASS",
              "missing: %s" % ", ".join(missing_ids) if missing_ids else "%d identifiers present" % len(source_ids))
    )

    missing_strong = []
    missing_weak = []
    missing_names = []
    inline_covered = 0
    paragraphs = out["paragraphs"]
    for index, para in enumerate(paragraphs):
        if not para["has_cn"]:
            continue
        if para["english_runs"] > 0:
            continue
        nxt = paragraphs[index + 1] if index + 1 < len(paragraphs) else None
        if nxt and nxt["english_runs"] > 0 and not nxt["has_cn"]:
            continue
        if para.get("inline_en_translation"):
            inline_covered += 1
            continue
        text = re.sub(r"\s+", " ", para["text"]).strip()
        if NAME_LIST_RE.match(text):
            missing_names.append(text[:100])
            continue
        item = text[:100]
        if len(CN_RE.findall(para["text"])) <= 4:
            missing_weak.append(item)
        else:
            missing_strong.append(item)

    if missing_strong:
        checks.append(check("coverage", "FAIL",
                            "%d paragraph(s) without English: %s" % (len(missing_strong), " | ".join(missing_strong[:5]))))
    else:
        checks.append(check("coverage", "PASS",
                            "no strong missing paragraphs (inline English terms: %d)" % inline_covered))
    if missing_weak:
        checks.append(check("coverage-short", "WARN",
                            "%d short Chinese paragraph(s) without English: %s" % (len(missing_weak), " | ".join(missing_weak[:5]))))
    if missing_names:
        checks.append(check("coverage-names", "WARN",
                            "%d Chinese name-list paragraph(s) left untranslated: %s" % (
                                len(missing_names), " | ".join(missing_names[:5]))))

    toc_cn = sum(p.get("toc_cn_hyperlinks", 0) for p in paragraphs)
    toc_bad = sum(p.get("toc_missing_en", 0) for p in paragraphs)
    if toc_bad:
        checks.append(check("toc-hyperlink", "FAIL",
                            "%d/%d _Toc hyperlink(s) with Chinese have no formatted English inside <w:hyperlink>" % (
                                toc_bad, toc_cn)))
    elif toc_cn:
        checks.append(check("toc-hyperlink", "PASS",
                            "%d _Toc hyperlink(s) carry English inside <w:hyperlink>" % toc_cn))
    else:
        checks.append(check("toc-hyperlink", "INFO", "no _Toc hyperlink with Chinese text"))

    if out["english_runs"] == 0:
        checks.append(check("english-runs", "FAIL", "no Arial/002060 English runs found"))
    else:
        checks.append(check("english-runs", "PASS",
                            "%d formatted English run(s), %d English-like run(s)" % (out["english_runs"], out["english_like_runs"])))

    checks.append(check("ai-marks", "FAIL" if out["ai_marks"] else "PASS",
                        "%d AI mark(s) found" % out["ai_marks"]))
    checks.append(check("comments", "FAIL" if out["comments"]["count"] else "PASS",
                        "parts=%s refs=%s registered=%s" % (
                            out["comments"]["parts"], out["comments"]["refs"], out["comments"]["registered"])))
    revisions = out["revisions"]["ins"] + out["revisions"]["del"]
    checks.append(check("revisions", "FAIL" if (revisions or out["settings_track_revisions"]) else "PASS",
                        "ins=%d del=%d trackRevisions=%s" % (
                            out["revisions"]["ins"], out["revisions"]["del"], out["settings_track_revisions"])))

    if out["paragraph_count"] < src["paragraph_count"]:
        checks.append(check("paragraph-count", "FAIL",
                            "output %d < source %d" % (out["paragraph_count"], src["paragraph_count"])))
    else:
        checks.append(check("paragraph-count", "INFO",
                            "source %d, output %d" % (src["paragraph_count"], out["paragraph_count"])))

    if out["section_count"] < src["section_count"]:
        checks.append(check("sections", "WARN",
                            "output %d < source %d" % (out["section_count"], src["section_count"])))
    else:
        checks.append(check("sections", "PASS",
                            "source %d, output %d" % (src["section_count"], out["section_count"])))

    raw_tables = out.get("table_violations", [])
    raw_images = out.get("image_violations", [])
    table_bad = [v for v in raw_tables if v.get("over", v["width"] - v["limit"]) > TWIP_TOLERANCE]
    image_bad = [v for v in raw_images if v.get("over", v["cx_twips"] - v["limit"]) > TWIP_TOLERANCE]
    table_rounding = len(raw_tables) - len(table_bad)
    image_rounding = len(raw_images) - len(image_bad)

    if out.get("section_details"):
        checks.append(check("table-width",
                            "FAIL" if table_bad else "PASS",
                            ("%d table(s) exceed section width by >%d twips: %s" % (
                                len(table_bad), TWIP_TOLERANCE, table_bad[:5]))
                            if table_bad else "all tables fit their section (within %d twips)" % TWIP_TOLERANCE))
        if table_rounding:
            checks.append(check("table-width-rounding", "INFO",
                                "%d table(s) within %d-twip rounding tolerance" % (table_rounding, TWIP_TOLERANCE)))
        checks.append(check("image-width",
                            "FAIL" if image_bad else "PASS",
                            ("%d image(s) exceed section width by >%d twips: %s" % (
                                len(image_bad), TWIP_TOLERANCE, image_bad[:5]))
                            if image_bad else "all images fit their section (within %d twips)" % TWIP_TOLERANCE))
        if image_rounding:
            checks.append(check("image-width-rounding", "INFO",
                                "%d image(s) within %d-twip rounding tolerance" % (image_rounding, TWIP_TOLERANCE)))
    else:
        width = out["min_text_width"]
        if width > 0:
            checks.append(check("table-width",
                                "FAIL" if out["max_table_width"] > width + TWIP_TOLERANCE else "PASS",
                                "max table %d, min text width %d" % (out["max_table_width"], width)))
            checks.append(check("image-width",
                                "FAIL" if out["max_image_width_twips"] > width + TWIP_TOLERANCE else "PASS",
                                "max image %d, min text width %d" % (out["max_image_width_twips"], width)))
        else:
            checks.append(check("geometry", "WARN", "no section width found; check manually"))

    bilingual_exact = out.get("exact_height_bilingual", out["exact_height_with_en"])
    en_only_exact = max(0, out["exact_height_with_en"] - bilingual_exact)
    checks.append(check("row-height",
                        "FAIL" if bilingual_exact else "PASS",
                        "%d exact-height row(s) contain Chinese+English" % bilingual_exact))
    if en_only_exact:
        checks.append(check("row-height-en-only", "WARN",
                            "%d exact-height row(s) contain English only (may be inherited from source)" % en_only_exact))

    docprops = out.get("docprops", {"findings": [], "has_fail": False})
    findings = docprops.get("findings", [])
    if docprops.get("has_fail"):
        checks.append(check("metadata", "FAIL",
                            "; ".join("%s: %s" % (f["field"], f["detail"]) for f in findings)))
    elif findings:
        checks.append(check("metadata", "WARN",
                            "; ".join("%s: %s" % (f["field"], f["detail"]) for f in findings)))
    else:
        checks.append(check("metadata", "PASS",
                            "docProps clean (Application=%s)" % docprops.get("application")))
    return checks


def basic_checks(src_path, out_path):
    checks = []
    source_text = text_from_any(src_path)
    output_text = text_from_any(out_path)

    source_ids = identifiers(source_text)
    output_ids = identifiers(output_text)
    missing_ids = sorted(source_ids - output_ids)
    checks.append(check("identifiers", "FAIL" if missing_ids else "PASS",
                        "missing: %s" % ", ".join(missing_ids) if missing_ids else "%d identifiers present" % len(source_ids)))

    if Path(src_path).suffix.lower() == Path(out_path).suffix.lower():
        source_cn = set(re.findall(r"[\u4e00-\u9fff]{2,}", source_text))
        missing_cn = sorted([s for s in source_cn if s not in output_text and len(s) > 4])
        checks.append(check("coverage", "FAIL" if missing_cn else "PASS",
                            "missing Chinese fragments: %s" % " | ".join(missing_cn[:5]) if missing_cn else "all long Chinese fragments present"))
    else:
        checks.append(check("coverage", "INFO", "cross-format comparison; only identifiers checked"))

    marks = zip_ai_marks(out_path)
    checks.append(check("ai-marks", "FAIL" if marks else "PASS", "%d AI mark(s) found" % marks))
    parts = zip_comment_parts(out_path)
    checks.append(check("comments", "FAIL" if parts else "PASS", "parts=%s" % parts))
    meta = metadata_marks(out_path)
    checks.append(check("metadata", "WARN" if meta else "PASS",
                        "tool marks: %s" % ", ".join(meta) if meta else "no WPS/AI metadata marks"))
    return checks


def main():
    parser = argparse.ArgumentParser(description="Compare a source document with its bilingual output.")
    parser.add_argument("source")
    parser.add_argument("output")
    parser.add_argument("--json", help="write the report to this path")
    args = parser.parse_args()

    source = Path(args.source).expanduser().resolve()
    output = Path(args.output).expanduser().resolve()
    for path in (source, output):
        if not path.is_file():
            print("ERROR not found: %s" % path, file=sys.stderr)
            return 1

    try:
        if source.suffix.lower() == ".docx" and output.suffix.lower() == ".docx":
            checks = docx_checks(parse_docx(source), parse_docx(output))
        else:
            checks = basic_checks(source, output)
    except Exception as exc:
        print("ERROR %s" % exc, file=sys.stderr)
        return 1

    summary = {
        "PASS": sum(1 for c in checks if c["status"] == "PASS"),
        "FAIL": sum(1 for c in checks if c["status"] == "FAIL"),
        "WARN": sum(1 for c in checks if c["status"] == "WARN"),
        "INFO": sum(1 for c in checks if c["status"] == "INFO"),
    }
    report = {
        "source": str(source),
        "output": str(output),
        "checks": checks,
        "summary": summary,
        "result": "FAIL" if summary["FAIL"] else "PASS",
    }

    for item in checks:
        print("[%s] %-18s %s" % (item["status"], item["name"], item["detail"]))
    print("\nRESULT: %s (PASS=%d FAIL=%d WARN=%d INFO=%d)" % (
        report["result"], summary["PASS"], summary["FAIL"], summary["WARN"], summary["INFO"]))

    if args.json:
        Path(args.json).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print("Report: %s" % args.json)

    return 1 if summary["FAIL"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
