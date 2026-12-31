# Security / 安全说明

This skill is read-only, makes no network requests at runtime, and never reads credentials. Target files are never modified; temporary files under the system temp directory are removed on normal completion (they may remain if the process is killed).

本技能只读、运行时不联网、不读取凭据；不会修改目标文件；系统临时目录中的中转文件在正常结束时清理（进程被强杀时可能残留）。

## Bundled worker / 内置 worker

- `scripts/bin/dsh-ops-worker.exe` is the **unsigned**, unmodified Windows x64 worker from [T-Auto/dsh-ops](https://github.com/T-Auto/dsh-ops) **v0.5.13** (MIT); its hash is recorded in `scripts/bin/provenance.json` and pinned in `THIRD_PARTY_NOTICES.md`.
- Verify locally against the provenance record:
  `node scripts/verify-worker.mjs`
- Cross-check against the official upstream artifact: download `dsh-ops-0.5.13.tgz` and `SHA256SUMS` from the [dsh-ops v0.5.13 release](https://github.com/T-Auto/dsh-ops/releases/tag/v0.5.13), verify the tgz SHA-256 (`e130d07d6f7e4fd6640ae6375ec9dd852ad3ce8a869cae36f41ad42d6a734e26`), extract `package/runtime/win32-x64/dsh-ops-worker.exe`, then run:
  `node scripts/verify-worker.mjs --upstream <extracted-dsh-ops-worker.exe>`
- The same upstream tgz contains the Rust source under `native/` (`Cargo.toml`, `Cargo.lock`, crates) for audit or a local build with Rust 1.88+. Local builds may not byte-match the official binary; the hash comparison above applies to the official upstream artifact.
- To disable the bundled worker entirely and use Python fallbacks only, set `READ_DOC_NO_WORKER=1`.

## Optional PDF OCR / 可选 PDF OCR

- `--ocr` is opt-in and only renders PDF pages with no extractable text. It runs offline through the built-in Windows PowerShell 5.1 WinRT helper (`scripts/ocr-pdf-win.ps1`: `Windows.Data.Pdf` + `Windows.Media.Ocr`); no extra Python packages, models, or network access are used.
- `--ocr` 仅在显式指定时启用，只渲染没有文字层的 PDF 页；通过系统自带的 Windows PowerShell 5.1 与 `scripts/ocr-pdf-win.ps1`（`Windows.Data.Pdf` + `Windows.Media.Ocr`）离线识别，不新增 Python 包、模型或网络访问。
- Recognition accuracy varies with the installed OCR language pack and scan quality; OCR lines are marked `[OCR]`. Temporary request/response files are removed on normal completion (they may remain if the process is killed). Set `READ_DOC_OCR_LANG` to choose a language tag (default `zh-Hans-CN`).

## Reporting / 报告问题

Please report security issues privately through this repository's **Security → Report a vulnerability** (GitHub Security Advisory), not in a public issue with exploit details.

如发现安全问题，请通过本仓库 **Security → Report a vulnerability** 私下报告，不要带利用细节公开发 issue。
