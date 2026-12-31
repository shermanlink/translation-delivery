# Eval 04 - TOC 超链接与域代码

## 输入

- 一个带 TOC 的 DOCX，目录条目由 `TOC` 域、`HYPERLINK`、`PAGEREF` 组成。

## 期望行为

1. 不新增 TOC 段落，目录条目数不变。
2. 英文 ` / English` 插入在 `<w:hyperlink>` 内部、`<w:tab/>` 之前。
3. `fldChar`、`instrText` 各占独立 `<w:r>`。
4. 目录页码不因英文增加而偏移。

## 判定

- 每个 TOC 条目的英文 run 位于 `</w:hyperlink>` 之前。
- `inspect_docx.py` 的 `has_toc=true`，输出 `field_chars` 与源文件一致或合理。
- 目录条目数与源文件一致。
- 点击目录条目可跳转。

## 失败信号

- 英文作为独立段落插在 `</w:p>` 后。
- 英文出现在 `<w:hyperlink>` 外。
- `fldChar` 与 `instrText` 挤在同一 run，打开显示乱码。
- 页码整体偏移。
