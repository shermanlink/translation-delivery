#!/usr/bin/env python3
"""Inspect a DOCX structure and emit a read-only JSON report."""

import argparse
import json
import sys
from pathlib import Path

from docx_common import parse_docx, summarize


def main():
    parser = argparse.ArgumentParser(description="Inspect DOCX structure without modifying it.")
    parser.add_argument("docx", help="path to the source DOCX")
    parser.add_argument("--json", help="write the full report to this path")
    args = parser.parse_args()

    try:
        info = parse_docx(args.docx)
    except Exception as exc:
        print("ERROR %s" % exc, file=sys.stderr)
        return 1

    summary = summarize(info)
    print(json.dumps(summary, ensure_ascii=False, indent=2))

    if args.json:
        Path(args.json).write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
        print("Full report: %s" % args.json, file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
