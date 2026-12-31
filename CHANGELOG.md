# Changelog

## v1.1.3

- Fixed `--grep` on OCR pages matching the `[OCR]` display marker itself: OCR records now strip line-leading `[OCR]` markers for matching only (display output still keeps them); searching `OCR` no longer matches every OCR page unless the recognized text actually contains it. Added regression test (`hello_ocr.pdf`); `strictcheck` 150 → 151.

## v1.1.2

- DOCX worker pagination: unified paragraph numbering with the Python fallback — only body paragraphs consume paragraph numbers (`[N]`, `--offset`/`--limit`, `--grep` labels); table cells no longer count as blocks; tables attach to the preceding paragraph's page; header reports `段落 n + 表格 m = n+m 块`; table-only documents display normally without a false out-of-range message.
- Numeric arguments: `--offset`/`--limit` beyond `Number.MAX_SAFE_INTEGER` (e.g. `1e21`) now exit 2 instead of reaching Python as scientific notation; invalid numeric arguments on the Python side return an explicit error instead of silently falling back to defaults; value-taking flags missing a trailing value exit 2.
- CSV Python fallback: header-only files report empty content (`0 行数据，另有表头`) instead of `--offset 1` out of range.
- Regression tests: `strictcheck` 144 → 150 (unified docx numbering, table-only docx, huge numeric args, header-only CSV, trailing missing option).

## v1.1.1

- Documentation accuracy: corrected remaining "scanned PDFs belong to office" wording for the optional `--ocr` path in README / SKILL.md; documented that `strictcheck` requires test-only Pillow via `requirements-dev.txt` (README / INSTALL / README.zh-CN / INSTALL.zh-CN / MAINTENANCE).
- Documentation: official `office` does not provide OCR (it provides rendering via `document_render`, conversion and recalculation); corrected README / README.zh-CN / INSTALL / SKILL wording that implied layout/table OCR belongs to `office` — layout/table OCR requires rendering pages first, then using a dedicated OCR engine.
- `strictcheck.mjs`: Python probe now requires Pillow too and reports a clear message pointing to `requirements-dev.txt` instead of failing later in fixture generation.

## v1.1.0

- Added optional `--ocr` for PDF: uses the built-in Windows OCR through Windows PowerShell 5.1 (`scripts/ocr-pdf-win.ps1`, `Windows.Data.Pdf` + `Windows.Media.Ocr`), only on pages with no extractable text, rendered at higher resolution (about 1800–2600 px wide, shrunk to actual bitmap dimensions when needed to fit `OcrEngine.MaxImageDimension`); `[OCR]` lines are marked and `--offset` / `--limit` / `--raw` / `--grep` apply to the merged text (`--grep` on OCR records ignores whitespace). No new Python runtime dependencies; default path unchanged. `--ocr` on non-PDF exits 2; missing PowerShell 5.1 / OCR language pack reports a clear error.
- Added synthetic image-PDF regression coverage (`--ocr` output or clear missing-language error; `--ocr + --grep`), raising `strictcheck` from 141 to **144** tests. Added test-only `requirements-dev.txt` (Pillow).
- Updated README / README.zh-CN / INSTALL / SKILL / MAINTENANCE / SECURITY for OCR usage, language requirements, and limits.

## v1.0.1

- 文档表述修正：`MAINTENANCE.md` 与当前公开版本对齐并清理旧版本记录；补全 worker 自动回退条件（`READ_DOC_NO_WORKER=1`、`output-budget` 截断）；README 指向独立上游校验说明。
- 仓库启用 GitHub 私下漏洞报告（Security Advisory），与 `SECURITY.md` 的说明一致。
- 无功能、参数或输出行为变化。

## v1.0.0

- 面向 DeepSeek Harness（DSH）的只读文档读取技能：支持 `.docx` / `.pdf` / `.xlsx` / `.xlsm` / `.csv` / `.tsv`，提供分页（`--offset` / `--limit` / `--raw`）、`--grep` 全文检索、`--sheet` 选表与表格行列坐标。
- `.docx` / `.csv` / `.tsv` 优先使用内置 `dsh-ops` worker（0.5.13）；worker 不可用或遇到不支持的内容时回退 Python。PDF 优先 `pypdfium2`（PDFium），回退 `pypdf`；xlsx 使用 `openpyxl`。
- Python 回退支持合并单元格按底层 `<w:tc>` 去重、`--no-dedup`、GBK / UTF-16 CSV、超长字段，以及扫描件 / 纯图 PDF 的 OCR 指引。
- 安全与验证：`scripts/verify-worker.mjs`（`provenance.json` 校验与 `--upstream` 上游 worker 交叉核对）、`SECURITY.md`、`READ_DOC_NO_WORKER=1` 禁用 worker；`requirements.txt` 固定 Python 依赖版本；GitHub Actions 固定到 commit SHA。
- 回归：`selfcheck` 19 项（无外部样例；同时提供 DOCX+PDF 样例时 23 项）与 `strictcheck` 141 项；CI 覆盖 PDFium 与纯 `pypdf` 回退两条路径。
