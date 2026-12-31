**English** | [简体中文](INSTALL.zh-CN.md)

# read-documents skill · Installation Guide

For installers: this is a **DeepSeek Harness (DSH) skill** that lets the AI read `.docx` / `.pdf` / `.xlsx` / `.xlsm` / `.csv` / `.tsv` read-only, with pagination, keyword full-text search, and table row/column coordinates. It uses no network and never writes to target files.

## Requirements

- OS: **Windows x64**.
- DeepSeek Harness (DSH); no `dsh-ops` plugin is required.
- Node.js ≥ 18 (tested with Node 24; `node` must work on the command line).
- Python 3 (needed for PDF / Excel and some fallbacks). From the skill folder:
  `pip install -r requirements.txt` (or `pip install pypdfium2 pypdf openpyxl python-docx`). `pypdfium2` is recommended for faster PDF extraction; `pypdf` is the fallback.
- The bundled worker is the **Windows x64** `dsh-ops-worker.exe` (from dsh-ops 0.5.13, MIT; license under `scripts/bin/licenses/`); it works immediately after extraction.

## Installation

1. Extract this release ZIP to get a `read-documents` folder (do not rename it). If you use **Code → Download ZIP** on the repository page instead, rename the extracted `read-documents-skill-main` folder to `read-documents`. Alternatively:

   ```powershell
   New-Item -ItemType Directory -Force "$env:USERPROFILE\.agents\skills" | Out-Null
   git clone https://github.com/fff414/read-documents-skill.git "$env:USERPROFILE\.agents\skills\read-documents"
   ```

2. Place the folder in the user-level skill directory: `%USERPROFILE%\.agents\skills\read-documents` (create `.agents\skills` if it does not exist).
3. Confirm `...\skills\read-documents\SKILL.md` exists. Open a new DSH session (or reload) and it will appear in the skill list — no plugin install and no configuration change needed.

## Self-check

```bash
cd "$HOME/.agents/skills/read-documents"
node scripts/selfcheck.mjs
```

Exit code 0 with 0 failures means it passed (without local sample files, the docx/pdf sample reads and `--grep` sample tests are skipped automatically — this is normal). To also verify sample reads, set `READ_DOC_TEST_DOCX` and `READ_DOC_TEST_PDF` to local docx / pdf files.

Optional full regression (about 60 seconds; creates and removes its own fixtures; install test-only Pillow first: `pip install -r requirements-dev.txt`):

```bash
node scripts/strictcheck.mjs
```

## Usage

```bash
node "$HOME/.agents/skills/read-documents/scripts/read-doc.mjs" <file> [--offset N] [--limit N] [--raw] [--no-dedup] [--grep KEYWORD] [--sheet NAME] [--ocr]
```

- `--offset` / `--limit` are 1-based; the default limit is 200 items; `--raw` disables pagination; `--grep` performs a full-text search with context.
- `--sheet NAME` (xlsx/xlsm only) selects one worksheet by exact name; rows, pagination, `--raw` and `--grep` apply only to that sheet. Unknown names error and list available sheets.
- `--ocr` (PDF only) runs built-in Windows OCR on pages with no extractable text, rendered at higher resolution; lines are prefixed `[OCR]`, and pagination / `--raw` / `--grep` apply to the merged text (OCR-only grep ignores whitespace and the `[OCR]` display marker). Uses Windows PowerShell 5.1 + the installed Windows OCR language pack (`zh-Hans-CN` preferred; `READ_DOC_OCR_LANG` overrides); no extra Python packages. Missing language pack or PowerShell 5.1 gives a clear error.
- Exit codes: 0 success; 1 file missing / unsupported / read failure; 2 argument error.
- See `SKILL.md` for detailed usage and output format, and `MAINTENANCE.md` for maintainer notes.

## Relationship to other tools

- For general Office work — reading with layout/fidelity, converting, editing, creating, rendering, recalculating formulas, or legacy formats — the official `office` skill is the primary choice (its Python libraries and LibreOffice-based `document_*` tools can also read text). This skill is an optional lightweight read-only helper for paginated text lookup, `--grep`, and worksheet selection; it is not a replacement for `office`.
- Plain text, Markdown, JSON, code → DSH built-in `read` tool.
- Legacy `.doc/.xls/.ppt/.wps`, `.pptx`, layout/chart inspection, page rendering, formula recalculation, document editing → official `office` skill (`document_convert` / `document_render` / `document_recalculate`). The official `office` skill does not provide OCR; for layout/table OCR, render pages (e.g. `document_render`) and use a dedicated OCR tool.
- This skill specializes in precise `.docx/.pdf/.xlsx/.csv/.tsv` reading by paragraph/page/table row and column, pagination, and `--grep` search; optional `--ocr` adds plain-text OCR for text-less PDF pages.

## Privacy and license

- Read-only on target files throughout; no network access and no credentials read; temporary files are removed on normal completion (they may remain if the process is killed).
- Scripts are the author's maintained implementation; the bundled worker comes from dsh-ops (MIT); license and NOTICE texts are under `scripts/bin/licenses/`.
- For worker verification and opt-out (`verify-worker.mjs`, `READ_DOC_NO_WORKER=1`), see `SECURITY.md`.

## Performance notes

- Normal pagination: PDF extracts text only from pages `offset..offset+limit-1`; xlsx serializes only rows in the window into JSON (other rows are streamed only for counting, without converting all cells to strings or writing them to JSON). Long PDFs are noticeably faster with pagination; xlsx mainly saves memory and may not be noticeably faster (openpyxl iterating the whole table is still the main cost).
- `--grep` / `--raw` need the full content and still read the whole document; very large workbooks or long PDFs can be slow or memory-heavy — split the file or use the official `office` skill if needed.
- `--ocr` renders only text-less PDF pages and runs Windows OCR; it is optional and slower than text extraction, with recognition accuracy depending on language pack and scan quality.
