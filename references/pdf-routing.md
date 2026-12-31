# PDF 路由与可行性判定

## 1. Creator 判定（硬性）

收到 PDF 翻译任务，第一轮先查元数据：

| Creator | 判定 | 动作 |
|---|---|---|
| 含 `PScript5.dll` | Word 生成的 PDF | HALT，请用户用 Word 打开 → 另存 DOCX → 放入 `sources/` |
| Adobe / ReportLab / 其他 | 普通 PDF | 继续提取 |
| 无 Creator / 解析失败 | 未知 | HALT，报告并询问，不直接提取 |
| `.doc` 旧格式 | 二进制 Word | HALT，请用户另存为 `.docx` 后重跑 |

禁止：

- 不查元数据直接 pdfplumber 提取
- 用户转换 DOCX 期间自行并行处理
- 把检查推迟到提取后

```bash
python3 scripts/preflight.py source.pdf --json /tmp/preflight.json
```

`halt=true` 时停止，先回复用户，不要继续下一步。

## 2. 页面尺寸

- `page.width/height` 单位 pt，转 DXA 乘 20。
- 生成 DOCX/PPTX 时必须使用源尺寸，禁止硬编码 A4。
- 横版与竖版分别记录，后续表格、图片、页眉宽度按各自版心计算。

## 3. 内容类型路由

| PDF 内容 | 目标格式 | 工具 |
|---|---|---|
| 纯文字/段落密集 | DOCX | unpack-repack 或新建 DOCX |
| 表格为主 | XLSX | Excel MCP |
| 框图/流程图/结构图 | PPTX | pptxgenjs `addShape` |
| 图文混排 | 按主体判断 | 文字为主 DOCX，图形为主 PPTX |

判断依据：表格数量、图形/连线数量、文字密度。拿不准时先向用户说明两种方案的取舍。

## 4. 扫描件

- 无文字层：明确告知“图片内文字无法直接提取翻译”，不要把空白当译文。
- 文本层判定最多均匀抽样 10 页（不是只看前 3 页）；长文档避免误判。
- 需要 OCR 时作为独立步骤，先确认工具与样例，再决定是否进入翻译流程。
- OCR 结果必须人工核对专有名词、代码、单位。

## 5. 禁止

- 用 reportlab/PyPDF2 生成 PDF；PDF 导出由用户在可编辑应用中完成。
- 硬编码页面尺寸。
- 把“提取到少量文字”误判为“PDF 可完整解析”。
