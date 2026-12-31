# translation-delivery

English overview: an Agent Skill for **preserve-format bilingual document delivery** on DOCX/XLSX/PPTX. It injects English into the original OOXML (instead of converting to Markdown and rebuilding), audits terminology against existing bilingual releases, removes AI traces/comments/WPS metadata, and checks per-section layout geometry. Best for technical documentation with strict formatting and audit requirements; not a general machine-translation app and not a GUI tool.

Quick start: copy this folder to your agent skills directory (e.g. `.trae/skills/translation-delivery` or `~/.claude/skills/translation-delivery`), install `requirements.txt` (optional readers), and provide DOCX/PPTX unpack-pack-validate tooling plus Excel MCP for XLSX. Run `python3 evals/smoke_test.py` to verify the environment. See `SKILL.md` for the 9-step workflow and `README.md` below for prerequisites, configuration, and publishing rules.

---

保留原格式、可审计的双语文档交付 Agent Skill。

它不是通用机器翻译器，而是面向技术文档的“最后一公里”交付工具：在原始 DOCX/XLSX/PPTX 上做双语注入，保留目录、域码、缩进、合并单元格和页眉页脚；从既有双语成品反查术语，交付前自动检查 AI 痕迹、批注、修订与版式几何。

## 为什么用它

- **不重建文档**：直接在原始 OOXML 上注入英文，尽量保留 TOC、域码、超链接、标题/正文缩进、合并单元格、页眉页脚与节布局。
- **术语有据可查**：用 `term_lookup.py` 从既有双语 `releases` 反查译文与命中次数，再落盘术语基准，避免同一术语前后不一致。
- **交付前可机器审计**：`validate_delivery.py` 检查标识符、覆盖率、TOC 超链接英文位置、AI 标记、批注/修订、WPS 元数据、逐节版心/表格/图片宽度与固定行高裁切，输出 PASS/FAIL。
- **清理 AI 痕迹**：处理 `AILabel`、`含 AI 生成`、批注部件、修订记录与 WPS `docProps` 残留。
- **有流程治理**：固定 `sources/` + `releases/vX.X/`，记录源文件 MD5，禁止 `draft/`，关键节点设 GATE 停点。
- **轻量可验证**：核心脚本仅用 Python 标准库，本地运行、无服务端；附 20 项自动回归测试与 GitHub Actions CI。

## 和同类工具的区别

| 能力 | 普通网页/文档翻译 | 通用文档翻译 API | translation-delivery |
|---|---|---|---|
| 翻译文本 | 可以 | 可以 | 依赖宿主 Agent 模型 |
| 保留原排版 | 经常重排 | 部分保留 | **原地 OOXML 注入，重点保 TOC/域码/缩进/合并单元格** |
| 术语一致 | 弱 | 需另配术语库 | **从既有双语成品反查，形成术语基准** |
| 交付审计 | 基本没有 | 有限 | **PASS/FAIL 脚本审计 + 几何/去痕检查** |
| 清理 AI 痕迹 | 不管 | 不管 | **专门处理** |
| 流程与复现 | 无 | 无 | **sources/releases、MD5、GATE、测试、CI** |

**适合**：需要交付双语 Word/Excel/PPT 的技术文档、规范、手册、协议，且对版式、术语一致性、归档审查有要求的团队。
**不适合**：只想快速看懂外文资料；扫描件/图片内文字翻译；想要双击即用的桌面翻译软件。

> 定位：技术文档的**受控交付流程**，不是通用机器翻译器。通用翻译工具适合快速初稿；本 skill 适合要求格式保真、术语一致、可审计的交付场景。

## 谁能直接拿去用

**可以直接使用的人群**：使用支持 Agent Skill 的宿主（如 Claude Code、Trae 等兼容 skills 的工具），具备 Python 3.10+，并能提供 DOCX/PPTX/XLSX 编辑工具链的工程/技术文档人员。

**前置条件**（缺一会降级或无法完成对应格式）：

- Python 3.10+（核心脚本只用标准库）
- 可选依赖：`pip install -r requirements.txt`（`pdfplumber` 用于 PDF preflight；`openpyxl`/`python-pptx` 用于 XLSX/PPTX 只读审计；`lxml` 仅 evals 夹具使用）
- DOCX/PPTX 编辑需要宿主提供 unpack/pack/validate 工具链（例如官方 `docx`/`pptx` skill 的 `office/*.py` 脚本，本 skill 不打包、不转发这些第三方脚本）
- XLSX 编辑需要 Excel MCP（`mcp_Excel_excel_*`）或等价 OOXML 编辑器
- 翻译动作由 Agent 按 `SKILL.md` 与 `references/format-rules.md` 执行；本 skill 不提供独立 GUI/CLI 翻译程序

**不适合直接使用**：只需要一句话翻译的普通用户（用通用翻译工具更省事）；没有 Agent 宿主/执行环境；要求扫描件 OCR 或图片内文字翻译；需要完全零配置的桌面软件。

## 解决什么问题

- 标题软回车保 TOC 条目数，正文克隆保首行缩进
- TOC 英文在 `<w:hyperlink>` 内部，字段码（`fldChar`/`instrText`）不拆坏
- 既有双语 releases 反查术语，落盘四列术语表
- 去 AI 痕迹：`AILabel`、`含 AI 生成`、批注附属部件、WPS `docProps` 属性
- 几何审计：逐节版心、表格/图片宽度、`hRule=exact` 行高
- 脚本化审计输出 PASS/FAIL，可复核

## 目录

```text
translation-delivery/
  SKILL.md                 # 触发条件、流程、GATE、命令、失败出口
  README.md                # 安装、使用要求、发布红线
  requirements.txt         # 可选依赖
  references/
    format-rules.md        # 双语格式/分段/表格/页眉页脚规范
    term-base.md           # 领域识别、术语基准、术语审计
    pdf-routing.md         # PDF Creator 判定、扫描件、内容类型路由
    delivery-checklist.md  # 交付检查清单
    lessons.md             # 翻译类经验条目
  scripts/
    preflight.py           # PDF/格式预检、MD5 基线比对
    make_project.py        # 建项目骨架 + SOURCE_MD5.txt（校验 name/version 路径安全）
    inspect_docx.py        # DOCX 只读结构侦察
    validate_delivery.py   # 源文件 vs 输出审计
    term_lookup.py         # 既有双语 releases 术语反查（只读）
    docx_common.py         # 共享只读解析
  evals/
    case-01..04.md         # 回归用例规格
    smoke_test.py          # 可执行回归（20 项检查）
    ab-test/               # A/B 对照夹具与脚本
  examples/
    README.md              # 30 秒中性演示命令
  .github/workflows/ci.yml # Ubuntu/macOS/Windows × Python 3.10/3.12 回归
```

## 安装

将 `translation-delivery/` 整个目录复制到宿主的 skills 目录：

```bash
# 示例：项目级
cp -r translation-delivery <workspace>/.trae/skills/translation-delivery
# 或用户级（按宿主工具约定）
cp -r translation-delivery ~/.claude/skills/translation-delivery
```

也可以不安装为 skill，直接运行 `scripts/*.py`（每个脚本都有 `--help`）。

## 使用要求

1. **触发说法**：翻译 / 双语 / 中英对照 + 一个源文件（DOCX/XLSX/PPTX/PDF）；不用于无源文件的纯文本翻译。
2. **工作区路径（可配置）**：
   - 项目根默认 `translations/`，用 `--root <dir>` 或 `TRANSLATION_ROOT` 覆盖
   - 收件箱默认 `inbox/`
   - 可选知识库默认 `knowledge_base/markdown/`，不存在时跳过
   - 项目结构固定为 `<项目根>/<项目>/sources/` 与 `releases/vX.X/`，禁止 `draft/`
3. **流程**：按 `SKILL.md` 9 步执行，不得跳过 GATE；产出放 `releases/vX.X/` 后必须停下等用户审阅。
4. **源文件完整性**：从收件箱复制到 `sources/` 并记录 MD5；与 inbox 原件不一致立即停止。
5. **审计**：交付前必须通过 `validate_delivery.py`（FAIL=0）并过完 `delivery-checklist.md`；人工兜底项（术语正确性、TOC 可点击、页眉宽度、视觉溢出、OCR、最终签署）不能省略。
6. **禁止写入栈**：不得用 python-docx/openpyxl/python-pptx 写入交付文件；DOCX/PPTX 必须 unpack→edit XML→repack，XLSX 走 Excel MCP 或等价 OOXML 编辑器。
7. **去痕后**：不要再用企业版 Office/WPS 打开另存，避免 AI 标记/批注部件回写。

## 验证命令

```bash
python3 scripts/preflight.py <source> [--inbox <原件>] [--json <out>]
python3 scripts/make_project.py <source> --name <项目名> [--version v1.0] [--root <项目根>]
python3 scripts/inspect_docx.py <source.docx> [--json <out>]
python3 scripts/validate_delivery.py <source> <output> [--json <out>]
python3 scripts/term_lookup.py --root translations --term <中文词> [--json <out>]
python3 evals/smoke_test.py
```

`smoke_test.py` 覆盖 20 项：PScript5 PDF halt（头尾元数据）、项目骨架/MD5/路径穿越检查、夹具结构、干净/脏双语审计（AI 标记/批注/修订/docProps）、TOC 超链接检查、嵌套表格 gridCol、多节横竖版与图片溢出、XLSX 基础路径、术语反查。CI 配置在 `.github/workflows/ci.yml`。

## 发布到个人 GitHub 的要求

### 1. 发布内容

- 只发布 `translation-delivery/` 目录（可加根 `LICENSE`、`CHANGELOG.md`、示例目录）。
- 内部评审/决策文档、真实项目 `sources/`/`releases/`、真实收件箱 **不进入公开仓库**。

### 2. 脱敏红线（发布前必须 grep 为 0）

```bash
# 敏感词表放在仓库外（不随 skill 发布），内容为公司名/客户名/项目号/型号/内部标准号等
cd translation-delivery
grep -rnE -f /path/to/private-terms.txt . --exclude-dir=__pycache__
```

- 不包含客户数据、内部项目名、真实术语库、内部标准号、真实交付文档、个人姓名/路径。
- `references/` 里的示例必须匿名化；术语表只提供示例格式，不提供真实术语库。
- `evals/ab-test` 使用合成夹具（数据导出流程为行业中性示例），不得替换为真实项目文件。

### 3. 许可证与第三方代码

- `license` 是「别人可以怎么合法使用你这份代码」的授权声明。没有 `LICENSE` 文件时默认保留所有权利，别人不能合法复制/修改/再分发；公开仓库建议明确选一个：
  - **MIT**（推荐，简单宽松）：任何人可免费使用、修改、分发、商用，只需保留版权声明与许可声明，不提供担保。
  - **Apache-2.0**：同样允许商用/修改/分发，另含明确的专利授权与商标条款，条款更长。
- 发布前由作者最终确认并添加 `LICENSE` 文件。
- 不复制 Anthropic 等方的 Proprietary 脚本（如官方 `docx`/`pptx`/`xlsx` skill 的 `office/pack.py` 等）；本 skill 只声明依赖或调用外部工具链，不打包其代码。
- 本目录脚本为本项目自写，使用 Python 标准库；`evals/ab-test` 使用 `lxml`（见 `requirements.txt`）。

### 4. 职务成果与保密

- 发布前确认职务成果归属与公司保密要求；使用公司资源开发、含公司业务场景的内容可能归公司所有。
- 公开前删除本工作区路径与内部说明；本 skill 的默认目录已改为中性名称（`translations/`、`inbox/`、`knowledge_base/markdown/`）。

### 5. 版本与回归

- 修改 `SKILL.md`/`references/`/`scripts/` 后：升 `version`（语义化版本）、更新 `CHANGELOG.md`、跑 `python3 evals/smoke_test.py` 必须全 PASS。
- 公开仓库建议保留 4 条 `evals/case-*.md` 规格 + `smoke_test.py` + `evals/ab-test/` 合成夹具，作为可复现证据。
- 不得用“看起来没问题”代替验证输出；发布前贴出 `smoke_test.py` 全 PASS 结果。

### 6. 隐私与合规提示

- 本 skill 的脚本只读写本地文件，不联网；但翻译过程会把文档文本发送到宿主 LLM，需遵守所在组织的数据分级/保密规定。
- 扫描件/图片内文字不在能力范围；不得假装可译。
- 最终交付责任由使用者签署确认。

## 能力边界

已自动化：PDF Creator 判定、MD5 基线、项目初始化、DOCX 结构侦察、标识符/覆盖率/TOC 超链接/格式化英文、AI 标记/批注部件/修订、docProps、逐节几何与行高检查。

仍需人工：术语译法正确性、TOC 可点击与页码偏移、页眉表格宽度取舍、XLSX/PPTX 视觉溢出、图片内文字/OCR、最终责任签署。
