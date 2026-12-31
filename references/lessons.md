# 翻译类经验条目

本文件只收翻译相关问题。通用问题（分类判断、数据分析、任务清单质量）保留在全局 `lessons-learned.md`。

## 已有条目与落点

| 原编号 | 问题 | 预防 | 落点 |
|---|---|---|---|
| 1 | 项目建在源文件同级目录 | 先查看项目根（默认 `translations/`）已有结构照搬 | 阶段 2 + `make_project.py` |
| 3 | DOCX 用 python-docx 写入导致格式丢失 | 第一轮查工具路径 | 硬约束 1 + 阶段 6 |
| 5 | 把图片内文字当可提取文字 | 无文字层标注，不产生译文 | `pdf-routing.md` §4 |
| 6 | TOC 英文插到 hyperlink 外导致不能跳转 | 英文放进 `<w:hyperlink>` 内，`rfind` 定位 | `format-rules.md` §3 + eval-04 |
| 8 | 建 `draft/` 中间目录造成冗余 | 只保留 `sources/` + `releases/` | 硬约束 2 + `make_project.py` |
| 9 | pack/validate 依赖 Python 3.10+ | 用最高版本解释器或 stdlib | `SKILL.md` 命令速查 |
| 11 | 术语只靠模型判断，未查既有语料 | 译前建术语表，反查 releases | `term-base.md` |
| 12 | 源文件副本被外部改写 | 译前 MD5 基线，重建前再比对 | 阶段 2 + `preflight.py --inbox` |
| 13 | “含 AI 生成”标记被误判为翻译产物 | 打包后断言，先定位再整段删除 | `delivery-checklist.md` C |
| 14 | commentsIds/people 残留导致灰色批注区 | 断言批注附属部件全部清零 | `delivery-checklist.md` C + `validate_delivery.py` |
| 15 | 英文被固定行高裁掉、表格/图片超版心 | 几何审计逐项 PASS/FAIL | `delivery-checklist.md` B + `validate_delivery.py` |
| 16 | 标题/正文分段与页眉页脚方案反复返工 | 标题软回车保 TOC，正文克隆保缩进；悬挂缩进按条件处理 | `format-rules.md` §2/§4 |
| 17 | 几何审计把嵌套子表 `gridCol` 重复计入父表，误报超宽 | 只读直接子 `w:tblGrid`，嵌套表单独检查 | `docx_common.py` + `smoke_test.py` |
| 18 | 覆盖率审计把括号英文术语和人名清单当作漏译 | 括号内含英文视为已覆盖；人名清单单独 WARN | `validate_delivery.py` + `smoke_test.py` |
| 19 | license 检查把源文件自带的纯英文 exact 行当成新问题 | 只对中英双语 exact 行 FAIL；纯英文行 WARN 并说明 | `validate_delivery.py` + `smoke_test.py` |
| 20 | docProps 里 WPS 属性残留仅记为 WARN，未阻止交付 | 结构化检查 core/app/custom，WPS 属性或非 Word Application 判 FAIL | `docx_common.py` + `validate_delivery.py` |

## 新增经验的写法

每次交付发现问题，追加：

```markdown
### N. 标题

**日期**：YYYY-MM-DD
**错误**：一句话
**根因**：一句话
**预防**：可操作动作
**落点**：阶段 X / 某脚本 / 某 eval
**状态**：active
```

## 分流规则

1. 能机器判断 → 补进 `scripts/validate_delivery.py` 或新增 eval
2. 需要人判断 → 留在本文件，并在 `delivery-checklist.md` 增加勾选项
3. 只适用于单次项目 → 写进项目交付说明，不进本文件
4. 已由工具链永久封堵 → 标 `status: retired`，保留记录

一条经验如果没有变成检查、脚本或用例，它只是笔记，交付时仍会被跳过。
