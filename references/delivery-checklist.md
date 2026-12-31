# 交付检查清单

所有项输出 PASS / FAIL / N/A，不接受“看起来没问题”。

## A. 内容与数据对比（源文件 vs 输出）

- [ ] 翻译覆盖率：每个中文段落有对应英文，0 未解释遗漏
- [ ] 技术标识符：编码、版本号、0x/0b 值、编号全部在场
- [ ] 版本信息：日期、修订人、修订说明一致
- [ ] 状态值/枚举：档位、颜色、状态描述与源文件一致
- [ ] 特殊字段：序号、位号、取值范围、偏移、精度无遗漏
- [ ] 术语唯一性：同一中文词只有一种英文译法
- [ ] 术语拼写：大小写、单复数、连字符、空格统一

## B. 视觉与几何

- [ ] 无文本溢出：英文未超出单元格/文本框/形状
- [ ] 无字体回退：英文未显示为中文字体
- [ ] 无孤行：英文段顶部/底部无孤立半行
- [ ] 颜色一致：英文统一 `#002060`
- [ ] 表格无变形：列宽/行高与原文一致
- [ ] 页码/目录一致：页码、目录层级不因英文段落改变
- [ ] 合并单元格完整：跨行共享值已纵向合并
- [ ] 列宽总和 ≤ 页面宽度减左右边距
- [ ] 每张表 `sum(gridCol)` ≤ 所在节版心
- [ ] 每个内联图片 `wp:extent@cx` ≤ 所在节版心
- [ ] `trHeight@hRule="exact"` 且含中英双语的行的数量 = 0（纯英文源文件行 WARN）
- [ ] 页眉表格宽度与各节版心差值已记录并说明
- [ ] 未擅自用 osascript 驱动用户 Microsoft Word 导出/接受修订；需渲染证据先征得同意
- [ ] PPTX 无本地渲染工具时，用 python-pptx 只读布局审计 + 文本提取双通道核对

## C. 去 AI 痕迹

- [ ] `AILabel` 计数 = 0
- [ ] “含 AI 生成”“本文由 AI 生成”“内容由 AI 生成”计数 = 0
- [ ] `word/comments*.xml`、`word/people.xml` 不存在
- [ ] `document.xml.rels` 与 `[Content_Types].xml` 无 comments 注册
- [ ] `commentReference`、`commentRangeStart`、`commentRangeEnd` 计数 = 0
- [ ] `settings.xml` 无 `trackRevisions`、无 `revisionView`
- [ ] `w:ins` / `w:del` 计数 = 0
- [ ] `docProps/core.xml`：`dc:title` 为真实文档名；`keywords`/`description` 为空；`lastModifiedBy` 非工具名
- [ ] `docProps/app.xml`：`Application` 为 Microsoft Office Word（非 WPS/Kingsoft/python-docx 等）
- [ ] `docProps/custom.xml`：无 `KSOProductBuildVer`、`ICV`
- [ ] 图片内水印文字已记录并告知用户（不自动改图）
- [ ] 段落数与源文件差异可解释（克隆段落允许增加）

## D. 归档

- [ ] 输出在 `releases/vX.X/`
- [ ] 术语表随交付
- [ ] 若配置了知识库目录（默认 `knowledge_base/markdown/`），RAG Markdown 已生成并同步
- [ ] 临时脚本、`unpacked/`、`_audit*.py`、`*.json` 已清理
- [ ] `find <项目> -type f -o -type d | sort` 结构正确
- [ ] 无 `draft/` 目录

## E. 交付方式

- [ ] 对外优先给 PDF 或压缩包
- [ ] 给 DOCX 时从非监控目录导出
- [ ] 去痕后未用企业版 Office/WPS 打开另存
- [ ] 交付前最后一次断言通过
