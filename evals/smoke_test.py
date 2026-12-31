#!/usr/bin/env python3
"""Runnable regression checks for translation-delivery scripts.

Covers: PScript5 PDF halt (head/tail metadata), project skeleton/MD5 and name
validation, DOCX structure inspection, clean vs dirty bilingual validation
(AI marks/comments/revisions/docProps), TOC hyperlinks, nested table grid,
multi-section geometry/image width, and XLSX basic path.
"""

import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

from docx_common import parse_docx  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

CORE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>smoke</dc:title></cp:coreProperties>"""

APP = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office Word</Application></Properties>"""

PORTRAIT_SECT = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr>'
LANDSCAPE_SECT = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr>'


def write_docx(path, body_xml, custom_xml=None, extra_parts=None, final_sect=PORTRAIT_SECT):
    document = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:wp="{WP_NS}">'
        f'<w:body>{body_xml}{final_sect}</w:body></w:document>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES)
        zf.writestr("_rels/.rels", ROOT_RELS)
        zf.writestr("word/document.xml", document)
        zf.writestr("docProps/core.xml", CORE)
        zf.writestr("docProps/app.xml", APP)
        if custom_xml:
            zf.writestr("docProps/custom.xml", custom_xml)
        for name, content in (extra_parts or {}).items():
            zf.writestr(name, content)


def write_xlsx(path, a1_text):
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""
    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
    workbook = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"""
    escaped = a1_text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>%s</t></is></c></row></sheetData>'
        "</worksheet>" % escaped
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet)


def run(script, *args):
    env = dict(os.environ)
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    return subprocess.run(
        [sys.executable, str(SCRIPTS / script), *map(str, args)],
        capture_output=True, text=True, encoding="utf-8", errors="replace", env=env,
    )


CHECK_COUNT = 0


def check(name, condition, detail=""):
    global CHECK_COUNT
    if not condition:
        raise AssertionError("%s: %s" % (name, detail))
    CHECK_COUNT += 1
    print("PASS %s" % name)


def load_fixture_builder():
    path = ROOT / "evals" / "ab-test" / "build_fixture.py"
    spec = importlib.util.spec_from_file_location("build_fixture", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def main():
    tmp = Path(tempfile.mkdtemp(prefix="translation_delivery_smoke_"))
    try:
        # 1. PScript5 PDF must halt with exit 2 (metadata beyond first 8 KB)
        pdf = tmp / "word.pdf"
        pdf.write_bytes(
            b"%PDF-1.4\n" + b"%" * 12000 + b"\n"
            b"1 0 obj<</Creator (PScript5.dll Version 5.2.2)>>endobj\n"
            b"trailer<</Info 1 0 R>>\n%%EOF\n"
        )
        res = run("preflight.py", pdf, "--json", tmp / "preflight.json")
        report = json.loads((tmp / "preflight.json").read_text(encoding="utf-8"))
        check("preflight-pscript5-exit2", res.returncode == 2, res.stdout + res.stderr)
        check("preflight-pscript5-halt", report["halt"] is True and "PScript5" in report["reason"])

        # 2. Project skeleton + MD5 baseline + path validation
        fixture = tmp / "source.docx"
        load_fixture_builder().build_fixture(fixture)
        root = tmp / "translations"
        res = run("make_project.py", fixture, "--name", "demo", "--version", "v1.0", "--root", root)
        check("make-project-exit0", res.returncode == 0, res.stderr)
        project = root / "demo"
        check("make-project-structure",
              (project / "sources" / "source.docx").is_file()
              and (project / "releases" / "v1.0").is_dir()
              and (project / "sources" / "SOURCE_MD5.txt").is_file()
              and not (project / "drafts").exists())
        res_dup = run("make_project.py", fixture, "--name", "demo", "--root", root)
        check("make-project-duplicate-exit3", res_dup.returncode == 3, res_dup.stderr)
        res_bad = run("make_project.py", fixture, "--name", "../escape", "--root", root)
        check("make-project-reject-traversal",
              res_bad.returncode == 5 and not (root.parent / "escape").exists(),
              res_bad.stderr)
        res_bad_v = run("make_project.py", fixture, "--name", "demo2", "--version", "a/b", "--root", root)
        check("make-project-reject-version-path", res_bad_v.returncode == 5, res_bad_v.stderr)

        # 3. Fixture inspection contracts
        info = parse_docx(fixture)
        check("fixture-structure",
              info["table_count"] == 1 and info["hyperlinks"] == 2 and info["has_toc"]
              and info["sections"][0]["text_width"] == 8306
              and info["max_table_width"] == 8306)
        check("fixture-toc-missing-en-detected",
              sum(p["toc_missing_en"] for p in info["paragraphs"]) == 2)

        # 4. Clean vs dirty bilingual validation
        source = tmp / "clean_src.docx"
        write_docx(source, '<w:p><w:r><w:t>本规范适用于业务数据的导出作业。</w:t></w:r></w:p>')
        clean = tmp / "clean_out.docx"
        write_docx(
            clean,
            '<w:p><w:r><w:t>本规范适用于业务数据的导出作业。</w:t></w:r></w:p>'
            '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:color w:val="002060"/></w:rPr>'
            '<w:t>This specification applies to the export operation of business data.</w:t></w:r></w:p>',
        )
        res = run("validate_delivery.py", source, clean, "--json", tmp / "clean_audit.json")
        check("validator-clean-pass", res.returncode == 0 and "RESULT: PASS" in res.stdout, res.stdout)

        dirty = tmp / "dirty_out.docx"
        write_docx(
            dirty,
            '<w:p><w:r><w:t>本规范适用于业务数据的导出作业。</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>含 AI 生成</w:t></w:r></w:p>'
            '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:color w:val="002060"/></w:rPr>'
            '<w:t>This specification applies to the export operation of business data.</w:t></w:r></w:p>',
        )
        res = run("validate_delivery.py", source, dirty)
        check("validator-ai-mark-fail", res.returncode == 1 and "ai-marks" in res.stdout and "FAIL" in res.stdout)

        commented = tmp / "commented_out.docx"
        write_docx(
            commented,
            '<w:p><w:r><w:t>本规范适用于业务数据的导出作业。</w:t></w:r></w:p>'
            '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:color w:val="002060"/></w:rPr>'
            '<w:t>This specification applies to the export operation of business data.</w:t></w:r></w:p>',
            extra_parts={"word/comments.xml": '<w:comments xmlns:w="%s"/>' % W_NS},
        )
        res = run("validate_delivery.py", source, commented)
        check("validator-comments-fail", res.returncode == 1 and "comments" in res.stdout and "FAIL" in res.stdout)

        revised = tmp / "revised_out.docx"
        write_docx(
            revised,
            '<w:p><w:r><w:t>本规范适用于业务数据的导出作业。</w:t></w:r></w:p>'
            '<w:p><w:ins w:id="1" w:author="t" w:date="2026-01-01T00:00:00Z">'
            '<w:r><w:t>contains tracked change.</w:t></w:r></w:ins>'
            '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:color w:val="002060"/></w:rPr>'
            '<w:t>This specification applies to the export operation of business data.</w:t></w:r></w:p>',
        )
        res = run("validate_delivery.py", source, revised)
        check("validator-revisions-fail", res.returncode == 1 and "revisions" in res.stdout and "FAIL" in res.stdout)

        # 5. Nested table grid must not be double counted
        nested = tmp / "nested.docx"
        nested_table = (
            '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid>'
            '<w:tr><w:tc><w:p><w:r><w:t>outer</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:tbl><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>'
            '<w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>'
        )
        write_docx(nested, nested_table)
        nested_info = parse_docx(nested)
        check("nested-table-grid",
              nested_info["max_table_width"] == 7000,
              "max_table_width=%s" % nested_info["max_table_width"])

        # 6. WPS custom property must be detected as FAIL
        wps = tmp / "wps.docx"
        custom = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties">'
            '<property name="KSOProductBuildVer"><vt:lpwstr xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">2052-8.1</vt:lpwstr></property>'
            '</Properties>'
        )
        write_docx(wps, '<w:p><w:r><w:t>测试</w:t></w:r></w:p>', custom_xml=custom)
        wps_info = parse_docx(wps)
        check("docprops-wps-fail", wps_info["docprops"]["has_fail"] is True)
        res = run("validate_delivery.py", source, wps)
        check("validator-wps-fail", res.returncode == 1 and "metadata" in res.stdout)

        # 7. Multi-section geometry: image overflow in portrait, table fits landscape
        sections = tmp / "sections.docx"
        multi_body = (
            '<w:p><w:r><w:t>section one</w:t></w:r></w:p>'
            '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="5397500" cy="100000"/></wp:inline></w:drawing></w:r></w:p>'
            '<w:p><w:pPr>' + PORTRAIT_SECT + '</w:pPr></w:p>'
            '<w:tbl><w:tblGrid><w:gridCol w:w="6500"/><w:gridCol w:w="6500"/></w:tblGrid>'
            '<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
        )
        write_docx(sections, multi_body, final_sect=LANDSCAPE_SECT)
        sec_info = parse_docx(sections)
        check("multi-section-widths",
              sec_info["section_count"] == 2
              and [s["text_width"] for s in sec_info["sections"]] == [8306, 13238],
              str(sec_info["sections"]))
        check("multi-section-image-overflow",
              len(sec_info["image_violations"]) == 1
              and sec_info["image_violations"][0]["cx_twips"] == 8500
              and not sec_info["table_violations"],
              "images=%s tables=%s" % (sec_info["image_violations"], sec_info["table_violations"]))

        # 8. XLSX basic path
        xlsx_src = tmp / "data_src.xlsx"
        xlsx_out = tmp / "data_out.xlsx"
        write_xlsx(xlsx_src, "本规范适用于业务数据的导出作业。")
        write_xlsx(xlsx_out, "本规范适用于业务数据的导出作业。\nThis specification applies to the export operation of business data.")
        res = run("validate_delivery.py", xlsx_src, xlsx_out)
        check("xlsx-basic-pass", res.returncode == 0 and "RESULT: PASS" in res.stdout, res.stdout + res.stderr)

        # 9. Term lookup against an existing bilingual release (read-only)
        lookup_root = tmp / "lookup_root"
        release_dir = lookup_root / "demo" / "releases" / "v1.0"
        release_dir.mkdir(parents=True)
        write_docx(
            release_dir / "demo.docx",
            '<w:p><w:r><w:t>导出任务</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:color w:val="002060"/></w:rPr>'
            '<w:t>export job</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>导出任务</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:color w:val="002060"/></w:rPr>'
            '<w:t>export job</w:t></w:r></w:p>',
        )
        res = run("term_lookup.py", "--root", lookup_root, "--term", "导出", "--json", tmp / "term.json")
        rows = json.loads((tmp / "term.json").read_text(encoding="utf-8"))
        check("term-lookup-hit",
              res.returncode == 0
              and rows and rows[0]["translation"] == "export job"
              and rows[0]["count"] == 2,
              res.stdout + res.stderr)

        print("\nSMOKE TEST PASSED (%d checks)" % CHECK_COUNT)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
