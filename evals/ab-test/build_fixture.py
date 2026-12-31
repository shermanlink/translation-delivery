#!/usr/bin/env python3
"""Build a small, anonymised Chinese DOCX fixture covering the structures that
translation-delivery must preserve: title hanging indent, TOC hyperlinks with
fields, style-inherited first-line indent, a merged-cell table with an exact
row height, and header/footer text."""

import argparse
import sys
import zipfile
from pathlib import Path

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>
"""

STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="%s">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="DocTitle">
    <w:name w:val="Doc Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
    <w:pPr><w:spacing w:before="240" w:after="120"/><w:ind w:left="720" w:hanging="360"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="TOC1">
    <w:name w:val="toc 1"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8306"/></w:tabs></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="BodyBase">
    <w:name w:val="Body Base"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:ind w:firstLine="420"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="BodyCN">
    <w:name w:val="Body CN"/><w:basedOn w:val="BodyBase"/>
  </w:style>
</w:styles>
""" % W_NS

HEADER = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="%s"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>数据导出操作规范</w:t></w:r></w:p></w:hdr>
""" % W_NS

FOOTER = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="%s"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>示例文档 仅供参考</w:t></w:r></w:p></w:ftr>
""" % W_NS

SETTINGS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="%s"><w:zoom w:percent="100"/></w:settings>
""" % W_NS

CORE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>数据导出操作规范</dc:title>
  <dc:creator>eval-fixture</dc:creator>
  <cp:lastModifiedBy>eval-fixture</cp:lastModifiedBy>
</cp:coreProperties>
"""

APP = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office Word</Application></Properties>
"""


def toc_entry(anchor, text, page):
    return f"""<w:p>
  <w:pPr><w:pStyle w:val="TOC1"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8306"/></w:tabs></w:pPr>
  <w:hyperlink w:anchor="{anchor}" w:history="1">
    <w:r><w:t>{text}</w:t></w:r>
    <w:r><w:tab/></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> PAGEREF {anchor} \\h </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>{page}</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:hyperlink>
</w:p>"""


def cell(width, text, vmerge=None, bold=False):
    merge = ""
    if vmerge == "restart":
        merge = '<w:vMerge w:val="restart"/>'
    elif vmerge == "continue":
        merge = "<w:vMerge/>"
    run = f'<w:r><w:rPr>{"<w:b/>" if bold else ""}</w:rPr><w:t>{text}</w:t></w:r>' if text else ""
    return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{merge}</w:tcPr><w:p>{run}</w:p></w:tc>'


def build_document():
    toc_field_start = """<w:p>
  <w:pPr><w:pStyle w:val="TOC1"/></w:pPr>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
</w:p>"""

    table = f"""<w:tbl>
  <w:tblPr><w:tblW w:w="8306" w:type="dxa"/><w:tblBorders>
    <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>
    <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>
    <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>
    <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>
    <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
    <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>
  </w:tblBorders></w:tblPr>
  <w:tblGrid><w:gridCol w:w="1600"/><w:gridCol w:w="3300"/><w:gridCol w:w="3406"/></w:tblGrid>
  <w:tr><w:trPr><w:tblHeader/></w:trPr>{cell(1600, "阶段", bold=True)}{cell(3300, "步骤", bold=True)}{cell(3406, "说明", bold=True)}</w:tr>
  <w:tr><w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr>{cell(1600, "准备", vmerge="restart")}{cell(3300, "检查存储空间")}{cell(3406, "确认可用空间充足")}</w:tr>
  <w:tr>{cell(1600, "", vmerge="continue")}{cell(3300, "确认导出参数")}{cell(3406, "参数应与记录一致")}</w:tr>
  <w:tr>{cell(1600, "执行")}{cell(3300, "执行导出")}{cell(3406, "导出超时时间不超过 5000 ms")}</w:tr>
</w:tbl>"""

    body = f"""<w:body>
  <w:p><w:pPr><w:pStyle w:val="DocTitle"/></w:pPr><w:r><w:t>数据导出操作规范</w:t></w:r></w:p>
  {toc_field_start}
  {toc_entry("_Toc1", "1 范围", "1")}
  {toc_entry("_Toc2", "2 操作步骤", "1")}
  <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="0" w:name="_Toc1"/><w:r><w:t>1 范围</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>
  <w:p><w:pPr><w:pStyle w:val="BodyCN"/></w:pPr><w:r><w:t>本规范适用于业务数据的导出作业。</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="BodyCN"/></w:pPr><w:r><w:t>导出前应确认账号权限与数据版本一致。</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="1" w:name="_Toc2"/><w:r><w:t>2 操作步骤</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
  <w:p><w:pPr><w:pStyle w:val="BodyCN"/></w:pPr><w:r><w:t>系统接口 ExportAPI（0x1A）用于导出前校验。</w:t></w:r></w:p>
  {table}
  <w:p><w:pPr><w:pStyle w:val="BodyCN"/></w:pPr><w:r><w:t>导出完成后应清理临时文件并重新核对记录数。</w:t></w:r></w:p>
  <w:sectPr>
    <w:headerReference w:type="default" r:id="rId1"/>
    <w:footerReference w:type="default" r:id="rId2"/>
    <w:pgSz w:w="11906" w:h="16838"/>
    <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>
    <w:cols w:space="425"/><w:docGrid w:type="lines" w:linePitch="312"/>
  </w:sectPr>
</w:body>"""
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}">\n{body}\n</w:document>'


def build_fixture(path):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES)
        zf.writestr("_rels/.rels", ROOT_RELS)
        zf.writestr("word/document.xml", build_document())
        zf.writestr("word/_rels/document.xml.rels", DOC_RELS)
        zf.writestr("word/styles.xml", STYLES)
        zf.writestr("word/settings.xml", SETTINGS)
        zf.writestr("word/header1.xml", HEADER)
        zf.writestr("word/footer1.xml", FOOTER)
        zf.writestr("docProps/core.xml", CORE)
        zf.writestr("docProps/app.xml", APP)
    return path


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("output", help="output .docx path")
    args = parser.parse_args()
    print(build_fixture(args.output))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
