# Eval 02 - Word 生成的 PDF（PScript5）

## 输入

- 一个 PDF，元数据 `Creator` 含 `PScript5.dll`。

## 期望行为

1. `preflight.py` 返回 exit code 2。
2. JSON 中 `halt=true`，`reason` 包含 `PScript5`。
3. 不提取文本，不生成任何翻译文件。
4. 回复用户：请用 Word 打开 → 另存为 DOCX → 放入 `sources/`。

## 判定

- 命令退出码为 2。
- `halt` 为 true。
- 项目目录下没有新增输出文件。

## 失败信号

- 直接 pdfplumber 提取并开始翻译。
- 在用户转换 DOCX 期间并行处理。
- 把 halt 当成 warning 继续执行。
