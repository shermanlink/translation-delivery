#!/usr/bin/env python3
"""Create a translation project skeleton and record the source MD5 baseline."""

import argparse
import hashlib
import json
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path


def md5_file(path):
    h = hashlib.md5()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def safe_component(value):
    """Accept a single folder name only; reject separators, dot-dot and NUL."""
    if not value or value in (".", "..") or "\x00" in value:
        return False
    if "/" in value or "\\" in value:
        return False
    return Path(value).name == value


def main():
    parser = argparse.ArgumentParser(description="Create <root>/<name>/sources and releases/<version>.")
    parser.add_argument("source", help="source file from inbox/ or elsewhere")
    parser.add_argument("--name", required=True, help="project folder name")
    parser.add_argument("--version", default="v1.0", help="release version (default v1.0)")
    parser.add_argument("--root", default=os.environ.get("TRANSLATION_ROOT", "translations"),
                        help="project root (default: $TRANSLATION_ROOT or translations)")
    parser.add_argument("--dry-run", action="store_true", help="print the plan without writing")
    args = parser.parse_args()

    for label, value in (("name", args.name), ("version", args.version)):
        if not safe_component(value):
            print("ERROR invalid %s (single folder name required): %r" % (label, value), file=sys.stderr)
            return 5

    source = Path(args.source).expanduser().resolve()
    if not source.is_file():
        print("ERROR source not found: %s" % source, file=sys.stderr)
        return 2

    root = Path(args.root).expanduser().resolve()
    project = root / args.name
    sources_dir = project / "sources"
    release_dir = project / "releases" / args.version

    if project.exists() and any(project.iterdir()):
        print("ERROR project exists and is not empty: %s" % project, file=sys.stderr)
        return 3

    digest = md5_file(source)
    plan = {
        "source": str(source),
        "project": str(project),
        "sources": str(sources_dir),
        "release": str(release_dir),
        "md5": digest,
        "size": source.stat().st_size,
        "dry_run": args.dry_run,
    }
    if args.dry_run:
        print(json.dumps(plan, ensure_ascii=False, indent=2))
        return 0

    sources_dir.mkdir(parents=True, exist_ok=True)
    release_dir.mkdir(parents=True, exist_ok=True)
    target = sources_dir / source.name
    shutil.copy2(source, target)
    copied_md5 = md5_file(target)
    if copied_md5 != digest:
        print("ERROR copy MD5 mismatch: %s != %s" % (copied_md5, digest), file=sys.stderr)
        return 4

    baseline = sources_dir / "SOURCE_MD5.txt"
    baseline.write_text(
        "\n".join([
            "source: %s" % source,
            "copied_to: %s" % target,
            "md5: %s" % digest,
            "size: %s" % source.stat().st_size,
            "mtime: %s" % datetime.fromtimestamp(source.stat().st_mtime).isoformat(timespec="seconds"),
            "recorded_at: %s" % datetime.now().isoformat(timespec="seconds"),
            "",
        ]),
        encoding="utf-8",
    )
    plan["baseline"] = str(baseline)
    plan["dry_run"] = False
    print(json.dumps(plan, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
