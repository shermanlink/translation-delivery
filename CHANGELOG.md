# Changelog

## 1.0.0 - 2026-12-23 (unreleased, first public release)

Initial public release candidate. No earlier version has been published.

### Workflow and references
- 9-step delivery workflow with GATEs, project layout (`sources/` + `releases/vX.X/`), PDF Creator routing, term base, format rules, delivery checklist and lessons.
- Neutral default paths: `translations/`, `inbox/`, `knowledge_base/markdown/` (configurable via `--root` / `TRANSLATION_ROOT`).
- Matching priority, token budget, MD5 mismatch difference summary and de-tracing cleanup actions documented.

### Scripts
- `preflight.py`: PDF Creator routing, 10-page text-layer sampling, streaming head/tail metadata read, MD5 baseline comparison, unsupported format / legacy `.doc` halt.
- `make_project.py`: project skeleton + `SOURCE_MD5.txt`; rejects path traversal via `--name` / `--version`.
- `inspect_docx.py` / `docx_common.py`: DOCX structure inspection, SDT-wrapped tables/images, nested table gridCol isolation, TOC hyperlink English, docProps audit.
- `validate_delivery.py`: identifiers, coverage (parenthetical English terms / name lists), TOC hyperlink check, AI marks, comments, revisions, geometry (8-twip tolerance), exact row height, docProps; generic checks for XLSX/PPTX/PDF.
- `term_lookup.py`: read-only term lookup across existing bilingual releases.

### Evals and examples
- `evals/smoke_test.py`: 20 executable checks (PScript5 halt, project skeleton/path safety, clean/dirty DOCX validation, comments/revisions/docProps, nested table, multi-section/landscape + image width, XLSX basic path, term lookup).
- `evals/ab-test/`: neutral synthetic fixture + A/B scripts (data export procedure).
- `examples/README.md`: quick neutral demo commands.
- `.github/workflows/ci.yml`: Ubuntu/macOS/Windows x Python 3.10/3.12 smoke test.

### Docs
- `README.md`: English overview, who can use it directly, prerequisites, install, usage requirements, publishing checklist (including MIT / Apache-2.0 license explanation), privacy note.
