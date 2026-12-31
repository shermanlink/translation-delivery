---
name: translation-delivery
description: Preserve-format bilingual document delivery for DOCX, XLSX, PPTX and PDF. Use for 翻译, 双语 or 中英对照 requests with a source file. Do not use for plain text translation.
version: 1.0.0
updated: 2026-12-23
---

# 文档翻译交付

把源文件译成中英双语，保留原格式、统一术语、清除 AI 痕迹，并交付到 `releases/vX.X/`。

版本：1.0.0（2026-12-23，首次公开发布版本，尚未发布）。变更记录随发布仓库的 `CHANGELOG.md` 维护。

## 适用范围

- 输入：DOCX、XLSX、PPTX、PDF 源文件
- 输出：双语文件、术语表、审计结果
- 不适用：无源文件的纯文本翻译、图片内文字、扫描件重建

## 环境与依赖

- Python 3.10+。核心脚本只用标准库；可选依赖：
  - `pdfplumber`：PDF preflight（元数据/页面尺寸/文本层）；缺失时退回内置正则，功能降级
  - `openpyxl`：XLSX 审计读取（只读）
  - `python-pptx`：PPTX 审计读取（只读）
- 编辑工具链（本 skill 不打包，需宿主环境自备）：
  - DOCX/PPTX：`docx`/`pptx` skill 的 `unpack.py` → 编辑 XML → `pack.py` → `validate.py`
  - XLSX：Excel MCP（`mcp_Excel_excel_*`）或等价 OOXML 编辑器
- 脚本不发起网络请求；翻译文本会进入宿主模型上下文，涉密材料按组织规定处理。

## 路径约定（可配置）

- 项目根：默认 `translations/`，用 `--root <dir>` 或环境变量 `TRANSLATION_ROOT` 覆盖
- 收件箱：默认 `inbox/`（只放原件）
- 可选知识库：默认 `knowledge_base/markdown/`；工作区没有该目录时跳过第 9 步同步
- 项目结构固定为 `<项目根>/<项目>/sources/` 与 `releases/vX.X/`，禁止 `draft/`

## 硬约束

1. 工具路径：DOCX/PPTX 走 unpack → edit XML → repack；XLSX 走 Excel MCP；PDF 只提取，不生成。禁止 python-docx/openpyxl/python-pptx 写入。
2. 项目位置：所有项目建在项目根下（默认 `translations/<项目>/`），只含 `sources/` 和 `releases/vX.X/`，禁止 `draft/`。
3. 源文件：从收件箱取件，复制到 `sources/` 并记录 MD5；与 inbox 原件不一致立即停止，输出文件大小、MD5、修改时间、文本差异摘要后再询问。
4. PDF：第一轮先查 Creator；`PScript5.dll` 直接 HALT，请用户另存 DOCX；旧 `.doc` 先另存 `.docx`；无 Creator/Producer 或无法判定时也停下询问。
5. 交付停点：文件放进 `releases/vX.X/` 后必须停下等用户审阅，禁止直接归档。
6. 批注与修订：全过程禁止新增；交付前断言为 0。
7. 去痕后不要用企业版 Office/WPS 打开另存，否则标记会回写。

## 流程

### 1. 判定与路由

- 看扩展名和文件头，确认格式。
- PDF 先跑：

```bash
python3 scripts/preflight.py <source.pdf> --json /tmp/preflight.json
```

- `halt=true` 时停止，按 `references/pdf-routing.md` 回复用户。
- 扫描件无文字层：说明不能直接译图片内文字，不假装可译。

GATE：格式确认；PDF 已完成 Creator 判定；无未处理的 halt。

### 2. 建项目与源文件基线

```bash
python3 scripts/make_project.py <source> --name <项目名> --version v1.0
```

- 确认 `sources/SOURCE_MD5.txt` 已生成。
- 若同时给了 inbox 原件，核对 MD5。
- 不同工作区用 `--root <项目根>` 或 `TRANSLATION_ROOT` 指定。

GATE：目录结构正确；MD5 与 inbox 原件一致，或差异已向用户说明并获得指令。

### 3. 结构侦察

DOCX：

```bash
python3 scripts/inspect_docx.py <source.docx> --json /tmp/structure.json
```

XLSX/PPTX/PDF 按 `references/pdf-routing.md` 的方式取结构（XLSX/PPTX 只读提取）。

必须列出：段落数、表格数、超链接、域代码、TOC、页眉页脚、横竖版、页面尺寸、图片。

GATE：特殊元素清单完成；用户确认翻译范围。

### 4. 领域与术语基准

按 `references/term-base.md`：

1. 识别专业领域，写出取证依据。
2. 抽取候选术语（出现 ≥2 次，或位于标题/表头/关键步骤）。
3. 在 `<项目根>/**/releases/**` 既有成品中反查译法及命中次数（默认 `translations/`）；可用只读脚本辅助：

```bash
python3 scripts/term_lookup.py --root translations --term <中文词> [--term <另一个词>]
```
4. 按“既有语料 > 国际标准名 > 行业惯用”定译法。
5. 落盘术语表，至少四列：原文、选定译法、依据、出现次数。

GATE：术语表存在；冲突项已按规则处理；无法决定项已标“待用户确认”。

### 5. 翻译策略

逐段分类：可译、保留、公式、代码、标识符、图片。

分段方式：

| 情形 | 处理 |
|---|---|
| 标题 | 同段软回车，保留 TOC；悬挂缩进按 `format-rules.md` 第 2 节处理 |
| 正文 | 克隆段落，继承 `ind`，移除 `numPr`，段距 0 |
| 含域代码/编号/图形/文本框 | 保留原段，英文用 `<w:br/>` 追加 |
| TOC 条目 | 行内 ` / English`，英文放进 `<w:hyperlink>` 内部 |
| XLSX | 同单元格内换行，不新增列 |
| PPTX | 同 shape 新增 `<a:p>` |

以 `references/format-rules.md` 为准。标题软回车保 TOC，正文克隆保缩进。

执行细节：

- 匹配优先级：短文本（标题、标签、状态）优先精确匹配；长文本（段落、说明）精确匹配；fallback 先剥离换行与尾部标点、做同义词归一化再匹配；短文本先于长文本，避免被长文本前缀误匹配。
- 人名不翻译；无法判断是否为专有名称时标注待确认，不自行猜测。
- Token 预算：提取文本用最简方式（`pandoc --to plain`、MCP 按页读取、pdfplumber 一次提取）；不要 Read 整个 XML；拿到完整遗漏清单后一次性补全；调试只输出差异点（前 80 字）。

GATE：每个待译单元都有分类和分段策略，无未分类项。

### 6. 注入

- DOCX：unpack → edit `word/document.xml`（及页眉页脚）→ pack → validate。
- XLSX：Excel MCP 写入，重读验证。
- PPTX：unpack → edit slide XML → repack。
- 英文格式：Arial、原字号、`#002060`；中文格式不动。

GATE：repack 成功且 validate 通过；没有写入型 python-docx/openpyxl/python-pptx 调用。

### 7. 审计

```bash
python3 scripts/validate_delivery.py <source> <output> --json /tmp/audit.json
```

再按 `references/delivery-checklist.md` 核对视觉、几何、术语、去痕。

`validate_delivery.py` 覆盖：标识符、覆盖率（含括号英文术语/人名清单分流）、`_Toc` 超链接英文位置、格式化英文 run、AI 标记、批注附属部件、修订、段落/节数、逐节表格/图片宽度（8 twips 取整容差）、exact 行高（双语行 FAIL / 源文件纯英文行 WARN）、docProps（WPS 属性/Application/core 字段）。

去痕动作要点：AI 标记整段删除（不是只清文本），并删除伴生空段；`docProps/custom.xml` 删除 `KSOProductBuildVer`/`ICV`；`docProps/app.xml` 的 `Application` 改为 `Microsoft Office Word`；图片内水印只记录并告知用户，不自动改图。

GATE：0 未解释遗漏；0 AI 标记；0 批注/修订；几何检查 PASS；TOC 超链接检查 PASS。

### 8. 交付审阅

- 输出放 `releases/vX.X/`，附术语表和审计结果。
- 停下，等用户明确确认。

GATE：用户确认。未确认不得归档。

### 9. 对比归档与经验回流

- 按 `delivery-checklist.md` 做源文件 vs 输出全面对比。
- 若工作区存在可选知识库目录（默认 `knowledge_base/markdown/`），生成 RAG Markdown 并同步；没有则跳过。
- 清理临时文件，检查目录结构。

新问题回流：

1. 在 `references/lessons.md` 追加一条。
2. 能机器判断的，补进 `scripts/` 或 `evals/`。
3. 重跑 `evals/smoke_test.py`，确认无回归。

GATE：全面对比 PASS；结构检查通过；新经验已归位。

## 命令速查

```bash
python3 scripts/preflight.py <source> [--inbox <原件>] [--json <out>]
python3 scripts/make_project.py <source> --name <项目名> [--version v1.0] [--root <项目根>] [--dry-run]
python3 scripts/inspect_docx.py <source.docx> [--json <out>]
python3 scripts/validate_delivery.py <source> <output> [--json <out>]
python3 scripts/term_lookup.py --root translations --term <中文词> [--json <out>]
python3 evals/smoke_test.py
```

若 `pack.py` / `validate.py` 报 Python 版本错误，改用本机 Python 3.10+ 解释器（如 Homebrew/pyenv 安装的 `python3`）；本 skill 自带脚本只用标准库，不依赖特定小版本。

## 能力边界（需人工兜底）

- 术语译法本身是否正确、是否漏译短标题/人名
- TOC 是否可点击、页码是否偏移（脚本只验证结构）
- 页眉表格宽度差值是否可接受
- XLSX/PPTX 视觉溢出、行高、字体回退
- 图片内文字、扫描件 OCR
- 最终责任签署

## 失败处理

- 同一问题失败 2 次：停止，输出尝试、预期、实际、推测，向用户要决策。
- 不得跳过 GATE，不得用“看起来没问题”代替审计输出。
- 源文件被外部改写、PDF 为 PScript5、术语冲突未决：一律停止，不自行决定。

## 参考

- `references/pdf-routing.md`
- `references/format-rules.md`
- `references/term-base.md`
- `references/delivery-checklist.md`
- `references/lessons.md`
- `evals/smoke_test.py`（可执行回归）
- `evals/ab-test/`（A/B 对照测试夹具与脚本）
- `README.md`（安装、使用要求与发布红线）
