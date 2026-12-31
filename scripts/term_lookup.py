#!/usr/bin/env python3
"""Read-only lookup of existing translations in <root>/**/releases/**/*.docx.

Example:
    python3 scripts/term_lookup.py --root translations --term 导出 --term 权限
"""

import argparse
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path

from docx_common import has_en, q, run_is_english, text_of


def extract_pairs(path, max_cn=40, max_en=120):
    """Yield (cn_text, en_text) from paragraphs where formatted English runs exist."""
    with zipfile.ZipFile(path) as zf:
        try:
            root = ET.fromstring(zf.read("word/document.xml"))
        except Exception:
            return
    for para in root.iter(q("p")):
        cn_parts = []
        en_parts = []
        for run in para.iter(q("r")):
            text = text_of(run).strip()
            if not text:
                continue
            if run_is_english(run) and has_en(text):
                en_parts.append(text)
            else:
                cn_parts.append(text)
        cn_text = " ".join(cn_parts).strip()
        en_text = " ".join(en_parts).strip()
        if not cn_text or not en_text:
            continue
        if len(cn_text) <= max_cn and len(en_text) <= max_en:
            yield cn_text, en_text


def search(root, terms, max_cn=40, max_en=120):
    hits = defaultdict(lambda: {"count": 0, "docs": set(), "examples": []})
    files = sorted(root.glob("**/releases/**/*.docx"))
    for path in files:
        for cn_text, en_text in extract_pairs(path, max_cn=max_cn, max_en=max_en):
            for term in terms:
                if term in cn_text:
                    key = (term, en_text)
                    entry = hits[key]
                    entry["count"] += 1
                    entry["docs"].add(str(path))
                    if len(entry["examples"]) < 3 and cn_text not in entry["examples"]:
                        entry["examples"].append(cn_text)
    rows = []
    for (term, en_text), value in hits.items():
        rows.append({
            "term": term,
            "translation": en_text,
            "count": value["count"],
            "documents": len(value["docs"]),
            "examples": value["examples"],
            "sources": sorted(value["docs"])[:3],
        })
    rows.sort(key=lambda item: (item["term"], -item["count"], item["translation"]))
    return rows


def main():
    parser = argparse.ArgumentParser(description="Look up existing translations in bilingual releases (read-only).")
    parser.add_argument("--root", default=os.environ.get("TRANSLATION_ROOT", "translations"),
                        help="project root (default: $TRANSLATION_ROOT or translations)")
    parser.add_argument("--term", action="append", required=True, help="Chinese term; repeat for multiple terms")
    parser.add_argument("--max-cn", type=int, default=40, help="ignore source segments longer than this (default 40)")
    parser.add_argument("--max-en", type=int, default=120, help="ignore English segments longer than this (default 120)")
    parser.add_argument("--json", help="write JSON result to this path")
    args = parser.parse_args()

    root = Path(args.root).expanduser().resolve()
    if not root.is_dir():
        print("ERROR root not found: %s" % root, file=sys.stderr)
        return 2
    rows = search(root, args.term, max_cn=args.max_cn, max_en=args.max_en)
    if not rows:
        print("No matches found under %s" % root)
    else:
        print("| 术语 | 候选译法 | 命中次数 | 文档数 | 示例原文 |")
        print("|---|---|---|---|---|")
        for row in rows:
            print("| %s | %s | %d | %d | %s |" % (
                row["term"], row["translation"], row["count"], row["documents"],
                " / ".join(row["examples"])))
    if args.json:
        Path(args.json).write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
        print("Report: %s" % args.json)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
