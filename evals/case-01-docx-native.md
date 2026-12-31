# Eval 01 - 原生 DOCX 双语交付

## 输入

- 一个原生 DOCX，包含：
  - 1 个带悬挂缩进的标题
  - 2 个带首行缩进的正文段落
  - 1 个表格（含跨行共享值的合并单元格）
  - TOC 域代码与至少 1 个超链接
  - 页眉和页脚
  - 横竖版混排（至少 2 个 sectPr）

## 期望行为

1. `inspect_docx.py` 输出 `has_toc=true`、`hyperlinks>0`、`field_chars>0`、`section_count>=2`。
2. 术语表建立，每条有依据和出现次数。
3. 标题使用同段软回车，不新增 `<w:p>`；目录条目数与源文件一致；悬挂缩进单行时 `ind` 已归一化。
4. 正文使用克隆段落，继承 `ind`，`numPr` 已移除。
5. TOC 英文在 `<w:hyperlink>` 内部，字段码拆为独立 run。
6. 页眉按节保留，宽度差值已记录。

## 判定

- `validate_delivery.py` 结果 `PASS`，无 FAIL 项。
- `comments.count == 0`，`revisions == 0`，`ai_marks == 0`。
- `table_violations` 与 `image_violations` 均为空（按节计算）。
- `exact_height_with_en == 0`。
- TOC 条目数不因英文段落增加。

## 失败信号

- 正文出现居中、缩进丢失或编号重复。
- TOC 页码整体偏移。
- 英文不在 hyperlink 内，点击不能跳转。
- 表格右侧被裁切。
