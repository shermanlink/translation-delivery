#!/usr/bin/env python3
"""Preflight checks for translation sources, especially PDF Creator routing."""

import argparse
import hashlib
import json
import re
import sys
from datetime import datetime
from pathlib import Path


def md5_file(path):
    h = hashlib.md5()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def pdf_regex_metadata(path):
    path = Path(path)
    size = path.stat().st_size
    with path.open("rb") as fh:
        head = fh.read(min(65536, size))
        if size > 65536:
            fh.seek(size - 65536)
            tail = fh.read(65536)
        else:
            tail = b""
    raw = head + b"\n" + tail
    creator = re.search(rb"/Creator\s*\(([^)]*)\)", raw)
    producer = re.search(rb"/Producer\s*\(([^)]*)\)", raw)
    return {
        "Creator": creator.group(1).decode("latin-1", "ignore") if creator else None,
        "Producer": producer.group(1).decode("latin-1", "ignore") if producer else None,
    }


def sample_pages(total, limit=10):
    if total <= limit:
        return list(range(total))
    return sorted(set(round(i * (total - 1) / (limit - 1)) for i in range(limit)))


def merge_regex_metadata(info, path):
    fallback = pdf_regex_metadata(path)
    metadata = info.setdefault("metadata", {})
    for key, value in fallback.items():
        if value and not metadata.get(key):
            metadata[key] = value


def pdf_info(path):
    info = {"kind": "pdf"}
    try:
        import pdfplumber

        with pdfplumber.open(path) as pdf:
            meta = pdf.metadata or {}
            info["metadata"] = {k: str(v) for k, v in meta.items() if v is not None}
            info["pages"] = len(pdf.pages)
            sizes = []
            text_lengths = []
            sampled = sample_pages(len(pdf.pages))
            for index in sampled[:3]:
                page = pdf.pages[index]
                sizes.append({"width": round(page.width, 1), "height": round(page.height, 1)})
            for index in sampled:
                page = pdf.pages[index]
                text_lengths.append(len(page.extract_text() or ""))
            info["page_sizes"] = sizes
            info["text_sample_pages"] = [i + 1 for i in sampled]
            info["text_lengths_sampled"] = text_lengths
            info["has_text_layer"] = any(length > 20 for length in text_lengths)
            merge_regex_metadata(info, path)
            return info
    except Exception as exc:
        info["pdfplumber_error"] = str(exc)

    try:
        import fitz

        doc = fitz.open(path)
        meta = doc.metadata or {}
        info["metadata"] = {k: str(v) for k, v in meta.items() if v}
        info["pages"] = doc.page_count
        sizes = []
        text_lengths = []
        sampled = sample_pages(doc.page_count)
        for index in sampled[:3]:
            page = doc[index]
            sizes.append({"width": round(page.rect.width, 1), "height": round(page.rect.height, 1)})
        for index in sampled:
            page = doc[index]
            text_lengths.append(len(page.get_text() or ""))
        info["page_sizes"] = sizes
        info["text_sample_pages"] = [i + 1 for i in sampled]
        info["text_lengths_sampled"] = text_lengths
        info["has_text_layer"] = any(length > 20 for length in text_lengths)
        merge_regex_metadata(info, path)
        return info
    except Exception as exc:
        info["fitz_error"] = str(exc)

    info["metadata"] = pdf_regex_metadata(path)
    info["has_text_layer"] = None
    return info


def non_pdf_info(path):
    info = {"kind": Path(path).suffix.lower().lstrip(".") or "unknown"}
    try:
        import zipfile

        with zipfile.ZipFile(path) as zf:
            names = zf.namelist()
            info["zip_entries"] = len(names)
            info["has_document_xml"] = "word/document.xml" in names
            info["has_workbook_xml"] = "xl/workbook.xml" in names
            info["has_presentation_xml"] = "ppt/presentation.xml" in names
    except Exception as exc:
        info["zip_error"] = str(exc)
    return info


def main():
    parser = argparse.ArgumentParser(description="Preflight a translation source.")
    parser.add_argument("source")
    parser.add_argument("--inbox", help="optional inbox original to compare MD5")
    parser.add_argument("--json", help="write the full report to this path")
    args = parser.parse_args()

    source = Path(args.source).expanduser().resolve()
    if not source.is_file():
        print("ERROR source not found: %s" % source, file=sys.stderr)
        return 1

    report = {
        "source": str(source),
        "size": source.stat().st_size,
        "mtime": datetime.fromtimestamp(source.stat().st_mtime).isoformat(timespec="seconds"),
        "md5": md5_file(source),
        "warnings": [],
        "halt": False,
        "reason": None,
    }

    suffix = source.suffix.lower()
    if suffix == ".pdf":
        report.update(pdf_info(source))
        creator = str(report.get("metadata", {}).get("Creator") or "")
        producer = str(report.get("metadata", {}).get("Producer") or "")
        report["creator"] = creator
        report["producer"] = producer
        if "pscript5" in creator.lower():
            report["halt"] = True
            report["reason"] = "PDF Creator is PScript5.dll (Word-generated). Ask the user to save it as DOCX."
        elif report.get("has_text_layer") is False:
            report["warnings"].append("No text layer detected; scanned PDF. Do not pretend image text can be translated.")
        elif report.get("has_text_layer") is None:
            report["warnings"].append("Text layer could not be determined; inspect manually before translating.")
        if not creator and not producer:
            report["halt"] = True
            report["reason"] = "PDF Creator/Producer missing; ask the user before extracting."
    else:
        report.update(non_pdf_info(source))
        if suffix == ".doc":
            report["halt"] = True
            report["reason"] = "Legacy .doc is not supported; ask the user to save it as .docx."
        elif suffix not in (".docx", ".xlsx", ".pptx"):
            report["halt"] = True
            report["reason"] = "Unsupported format %s; confirm the conversion route with the user." % suffix
        elif report.get("zip_error"):
            report["halt"] = True
            report["reason"] = "File is not a valid OOXML zip package."

    if args.inbox:
        inbox = Path(args.inbox).expanduser().resolve()
        if not inbox.is_file():
            report["warnings"].append("Inbox original not found: %s" % inbox)
        else:
            inbox_md5 = md5_file(inbox)
            report["inbox"] = str(inbox)
            report["inbox_md5"] = inbox_md5
            report["inbox_match"] = inbox_md5 == report["md5"]
            if not report["inbox_match"]:
                report["halt"] = True
                report["reason"] = "Source MD5 differs from the inbox original. Stop and ask the user which copy is authoritative."

    print(json.dumps(report, ensure_ascii=False, indent=2))
    if args.json:
        Path(args.json).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print("Report: %s" % args.json, file=sys.stderr)

    if report["halt"]:
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
