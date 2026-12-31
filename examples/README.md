# Examples

用行业中性的合成文档快速跑通一次流程（不依赖任何真实业务文件）：

```bash
mkdir -p /tmp/td-demo
python3 evals/ab-test/build_fixture.py /tmp/td-demo/source.docx
python3 scripts/preflight.py /tmp/td-demo/source.docx --json /tmp/td-demo/preflight.json
python3 scripts/make_project.py /tmp/td-demo/source.docx --name demo --root /tmp/td-demo/translations
python3 scripts/inspect_docx.py /tmp/td-demo/translations/demo/sources/source.docx
```

后续按 `SKILL.md` 第 6 步用宿主提供的 DOCX unpack/pack 工具链注入英文，再运行：

```bash
python3 scripts/validate_delivery.py <source.docx> <output.docx>
```

预期结果：`RESULT: PASS (PASS=... FAIL=0 ...)`。完整的两路径对照可参考 `evals/ab-test/`；单元/回归检查运行 `python3 evals/smoke_test.py`。
