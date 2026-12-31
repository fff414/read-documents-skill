**English** | [简体中文](README.zh-CN.md)

# read-documents

[![tests](https://github.com/fff414/read-documents-skill/actions/workflows/test.yml/badge.svg)](https://github.com/fff414/read-documents-skill/actions/workflows/test.yml)

**read-documents** is a read-only document-reading skill for **DeepSeek Harness (DSH)** on **Windows x64**. It reads `.docx`, `.pdf`, `.xlsx`, `.xlsm`, `.csv`, and `.tsv` with pagination, table-aware output, `--grep` full-text search, and optional built-in Windows OCR for text-less PDF pages (`--ocr`). It never modifies target files or uses the network. Requires Node.js ≥18 and Python 3 (`openpyxl`, `python-docx`, `pypdf`; `pypdfium2` recommended for faster PDF extraction with `pypdf` fallback).

> **Read-only** · **No network access** · **No tools/model channels registered** · **No credentials read**

**Positioning:** This is a lightweight, read-only text-retrieval helper, not a replacement for the official DSH `office` skill. The official `office` skill (bundled Python libraries plus LibreOffice-based `document_*` tools) is the general-purpose choice for reading with layout, converting, editing, creating, rendering, recalculating formulas, and legacy formats; it can also read text. This skill is for fast paginated text reading, keyword search, worksheet selection, and table row/column coordinates.

## Features

- **Word / CSV / TSV**: uses the bundled `dsh-ops-worker.exe` (dsh-ops 0.5.13, MIT) first; tables keep row/column coordinates.
- **PDF / XLSX / XLSM**: PDF prefers `pypdfium2` (PDFium) and falls back to `pypdf`; Excel uses `openpyxl`; docx with nested tables or drawings, and non-UTF-8 CSV, automatically fall back to Python.
- **Fine-grained pagination**: `--offset N` / `--limit N`; `--raw` ignores pagination and prints everything.
- **Worksheet selection**: `--sheet NAME` (xlsx/xlsm only) reads just that worksheet; row numbers, `--offset` / `--limit`, `--raw` and `--grep` apply to the selected sheet only.
- **Optional PDF OCR**: `--ocr` (PDF only) runs built-in Windows OCR on pages without a text layer using Windows PowerShell 5.1 + Windows.Data.Pdf / Windows.Media.Ocr; no extra Python packages. Text-less pages are rendered at higher resolution (about 1800–2600 px wide) for small print. OCR lines are prefixed `[OCR]`; pagination, `--grep`, and `--raw` apply to the merged text; `--grep` on `[OCR]` records ignores whitespace so split words like `TW O` can still match `TWO`, and the `[OCR]` display marker itself is not matched. Default reads never invoke OCR.
- **Full-text search**: `--grep KEYWORD` prints matching items with one context item before and after; case-insensitive.
- **Safe merged-cell deduplication**: the Python docx fallback deduplicates by the underlying `<w:tc>` object, so only repeated cells of the same merged cell are removed; adjacent identical independent cells are preserved. `--no-dedup` shows the raw rows.
- **Quiet and read-only**: target files are never written; temporary files are deleted on normal completion (they may remain if the process is killed).
- **Relationship to the official `office` skill**: the official `office` skill is the primary general Office toolkit (its Python libraries and `document_*` tools can read text too, plus render/convert/edit/recalculate). This skill is an optional lightweight read-only helper for quick paginated text lookup and `--grep`, plus optional plain-text OCR for text-less PDF pages; legacy formats, `.pptx`, layout/charts/rendering/editing belong to `office`. The official `office` skill does not provide OCR: for layout/table OCR, render pages (e.g. `document_render`) and pass the images to a dedicated OCR engine. Plain text/code belongs to the built-in `read` tool.

## Installation

### Option A: git clone (recommended)

Windows PowerShell:

```powershell
New-Item -ItemType Directory -Force "$env:USERPROFILE\.agents\skills" | Out-Null
git clone https://github.com/fff414/read-documents-skill.git "$env:USERPROFILE\.agents\skills\read-documents"
```

### Option B: download ZIP

Download `read-documents-skill.zip` from [Releases](https://github.com/fff414/read-documents-skill/releases/latest) (it extracts directly to a `read-documents` folder; each release also ships `SHA256SUMS.txt`); or use **Code → Download ZIP** on GitHub (rename `read-documents-skill-main` to `read-documents`). Then place the folder at:

- Windows: `%USERPROFILE%\.agents\skills\read-documents`

No `dsh-ops` plugin and no DSH configuration changes are required. Open a new DSH session (or reload) and the skill will be discovered.

### Requirements

- OS: **Windows x64**.
- DeepSeek Harness (DSH).
- **Node.js ≥ 18** (tested with Node 24).
- **Python 3** with `openpyxl`, `python-docx`, `pypdf`, and optionally `pypdfium2` (recommended for faster PDF extraction; `pypdf` is the fallback):

  ```bash
  pip install -r requirements.txt
  ```

  Run this from the skill folder (or `pip install pypdfium2 pypdf openpyxl python-docx`). `pypdfium2` is included in `requirements.txt`: PDF extraction uses PDFium when installed (typically much faster on long PDFs) and falls back to `pypdf`.

- The bundled worker is Windows x64 `dsh-ops-worker.exe`: `scripts/bin/dsh-ops-worker.exe` (from dsh-ops 0.5.13, MIT). It works immediately after extraction.
- Optional `--ocr` requires no extra Python packages: it uses the system Windows PowerShell 5.1 and a Windows OCR language pack (e.g. `zh-Hans-CN`; check **Settings → Time & language → Language & region**).

See [INSTALL.md](INSTALL.md) for the full installation and self-check guide.

## Usage

```bash
node "$HOME/.agents/skills/read-documents/scripts/read-doc.mjs" <file> [options]
```

| Option | Description | Default |
|---|---|---|
| `--offset N` | Start at paragraph / page / row N (1-based; xlsx uses global row numbers across sheets; within the selected sheet when `--sheet` is used) | 1 |
| `--limit N` | Show at most N items (xlsx uses a global budget across sheets; within the selected sheet when `--sheet` is used) | 200 |
| `--raw` | Print everything without pagination (ignores `--offset`; only the selected worksheet when `--sheet` is used) | off |
| `--no-dedup` | Disable merged-cell deduplication in the Python docx fallback | off |
| `--grep KEYWORD` | Full-text search: matching rows plus one context item before and after (ignores `--offset` / `--limit`) | off |
| `--sheet NAME` | xlsx/xlsm only: read just the named worksheet (exact name); row numbers, pagination, `--raw`, and `--grep` apply to that sheet only | all sheets |
| `--ocr` | PDF only: OCR pages with no extractable text using built-in Windows OCR; output lines start with `[OCR]`; requires Windows PowerShell 5.1 + an OCR language pack | off |

Exit codes: `0` success; `1` file missing / unsupported / read failure; `2` argument error. See [SKILL.md](SKILL.md) for detailed behavior.

Examples:

```bash
node scripts/read-doc.mjs ~/Desktop/report.docx --limit 20
node scripts/read-doc.mjs ~/Desktop/data.xlsx --offset 25001 --limit 10
node scripts/read-doc.mjs ~/Desktop/data.xlsx --sheet "明细 表" --limit 20
node scripts/read-doc.mjs ~/Desktop/contract.pdf --grep penalty
node scripts/read-doc.mjs ~/Desktop/scan.pdf --ocr --grep invoice
node scripts/read-doc.mjs ~/Desktop/data.csv --offset 2 --limit 50
```

## Self-check and regression

```bash
cd "$HOME/.agents/skills/read-documents"
node scripts/selfcheck.mjs     # ~1.5–2 s; 19 pass / 0 fail when external samples are absent
node scripts/strictcheck.mjs   # adversarial regression: 151 pass / 0 fail, ~30–60 s; creates and removes its own fixtures
```

`selfcheck` skips docx/pdf sample tests when no samples are provided. Set `READ_DOC_TEST_DOCX` and `READ_DOC_TEST_PDF` to local real files to additionally verify sample reads and `--grep`. `strictcheck` needs test-only Pillow: install with `pip install -r requirements-dev.txt` before running it (CI uses the same file).

## Security and verification

- The bundled worker is an **unsigned**, unmodified upstream `dsh-ops` binary; `node scripts/verify-worker.mjs` checks it against `scripts/bin/provenance.json`, and `--upstream <extracted worker>` cross-checks it against the official upstream release artifact. See [SECURITY.md](SECURITY.md) for the exact steps and upstream hash.
- Set `READ_DOC_NO_WORKER=1` to disable the bundled worker and use the Python fallback only.
- Runtime Python dependencies are pinned in `requirements.txt`; CI installs `requirements-dev.txt`, which uses those exact runtime versions plus test-only Pillow.

## Known limitations

- Word (`.docx`) headers, footers, and text boxes are not read; images in docx are not read (text only). PDF extraction returns page text (headers/footers that are part of the page text may appear); scanned/image-only PDFs produce an empty-page warning. Without `--ocr`, an explicit hint suggests an OCR workflow or preprocessing; with `--ocr`, only pages without extractable text are OCR'd by built-in Windows OCR (output marked `[OCR]`, recognition can contain errors; accuracy depends on the installed language pack and scan quality). OCR is PDF-only.
- Legacy `.doc/.xls/.ppt/.wps` and `.pptx` are not supported; the error message asks you to save as `.docx` / `.xlsx`, PDF, or export text (for conversion or layout work, use the official `office` skill).
- xlsx formulas without cached values appear empty; merged regions have values only in the top-left cell; dates include `00:00:00`.
- **Diagnostics**: set `READ_DOC_DEBUG=1` to print worker fallback/partial reasons to stderr (worker failure, CSV/TSV `output-budget` truncation, DOCX nested table/drawing → Python); normal output is unchanged.
- **DOCX fallback performance**: when the bundled worker is unavailable or a DOCX contains nested tables/drawings, Python (`python-docx`) is used; complex documents can be noticeably slower than the worker path. Prefer `--offset` / `--limit` for large reads.
- **Performance**:
  - For normal pagination, PDF extracts only pages in the requested window; `--grep` / `--raw` extract all pages. When `pypdfium2` is installed, text extraction uses PDFium (typically much faster); otherwise it falls back to `pypdf`. Whitespace and reading order can differ slightly between the two engines.
  - For normal pagination, xlsx converts and serializes only rows in the window into JSON, but still streams through the whole workbook to count rows. `--sheet NAME` avoids scanning other worksheets. **This saves memory but does not guarantee a noticeable speedup.**
  - `--grep` / `--raw` still read the whole document; very large workbooks or long PDFs can be slow or memory-heavy. Split files or use the official `office` skill if needed.
  - **Measured baselines** (Windows, Node 24, PDFium 5.16.1 / pypdf 6.21.4 / openpyxl 3.1.5): a 96-page, ~3.7 MB text-layer PDF took about 0.6–0.9 s for `--grep` with `pypdfium2`, and about 3.8 s with the `pypdf` fallback; a 30,000-row xlsx reading the first 5 rows took about 4 s (openpyxl traversal dominates). File size alone is not a reliable predictor — page/row count and whether the whole file is scanned (`--grep` / `--raw`) matter much more. For large files use `--offset` / `--limit` or `--sheet` first; for text-less scans use `--ocr` with `--offset` / `--limit` rather than repeatedly OCR-ing the whole PDF.
- The bundled worker is an **unsigned** Rust executable; `scripts/bin/provenance.json` records its SHA-256 (dsh-ops 0.5.13). The provenance hash alone is not independent proof of upstream integrity — see **Security and verification** for checking against the official upstream artifact.
- Optional `--ocr` renders only text-less PDF pages at higher resolution and runs offline via Windows OCR; no extra Python dependencies and no network access. OCR text is approximate and is always marked `[OCR]`; dense small Chinese text can still be misread, and OCR-only `--grep` ignores whitespace.
- Extracted text is briefly written to `%TEMP%` intermediate files; they are removed on normal exit but may remain if the process is killed.

## Repository layout

```text
read-documents-skill/
├─ SKILL.md / INSTALL.md / INSTALL.zh-CN.md / MAINTENANCE.md
├─ scripts/
│  ├─ read-doc.mjs          main script (reading + pagination + dedup + --grep)
│  ├─ worker-doc.mjs        calls the dsh-ops worker
│  ├─ selfcheck.mjs         quick self-check
│  ├─ strictcheck.mjs       adversarial regression (151 tests)
│  ├─ ocr-pdf-win.ps1       optional Windows OCR helper (PowerShell 5.1 + WinRT)
│  ├─ verify-worker.mjs     verifies the bundled worker against provenance / an upstream copy
│  ├─ sync-worker.mjs       syncs a newer worker from a profile
│  └─ bin/                  dsh-ops-worker.exe + provenance + MIT licenses
└─ README.md / README.zh-CN.md / requirements.txt / requirements-dev.txt / SECURITY.md / LICENSE / THIRD_PARTY_NOTICES.md / CHANGELOG.md
```

## License and credits

- Project code and documentation in this repository are licensed under the **MIT License** (see [LICENSE](LICENSE)).
- **dsh-ops** — [T-Auto and the dsh-ops contributors](https://github.com/T-Auto/dsh-ops), MIT License. The bundled `scripts/bin/dsh-ops-worker.exe` is the unmodified dsh-ops **v0.5.13** Windows x64 worker. Copyright (c) 2026 T-Auto and the dsh-ops contributors. Its original LICENSE and NOTICE are retained under `scripts/bin/licenses/`; SHA-256 is pinned in `scripts/bin/provenance.json`. If you redistribute this skill or the bundled worker, keep those files and this attribution. See also [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
- Thanks to all contributors and testers who reported edge cases.
