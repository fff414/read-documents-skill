# read-documents 维护手册

> 本文件**不会随技能自动加载**；只在改脚本、同步 worker、DSH 升级适配时按需阅读。
> 使用说明看同目录 `SKILL.md`。

## 文件清单

```
SKILL.md                     使用说明（加载入口，保持精简）
MAINTENANCE.md               本文件
SECURITY.md                  安全说明：worker 校验、禁用方式与问题报告
scripts/read-doc.mjs         主脚本：读取 + 分页 + 去重 + --grep + 输出
scripts/worker-doc.mjs       调 dsh-ops 原生 worker（findWorker / callWorker）
scripts/selfcheck.mjs        一键自检（19 项，无外部样例时；同时提供 DOCX+PDF 样例时 23 项；约 1.5–2 秒）
scripts/strictcheck.mjs      对抗性回归（151 项，自动生成临时样本、跑完即删；约 60 秒）
scripts/verify-worker.mjs    校验内置 worker 与 provenance / 上游副本一致
scripts/sync-worker.mjs      检查并同步 profile 里的新版 worker（默认只读，--apply 才改）
scripts/ocr-pdf-win.ps1      可选 --ocr 的 Windows PowerShell 5.1 WinRT 辅助脚本
scripts/bin/dsh-ops-worker.exe  自带 worker（dsh-ops 0.5.13，MIT）
scripts/bin/provenance.json     来源记录（version + sha256）
scripts/bin/licenses/           MIT LICENSE + NOTICE
```

## 解析路径与探测顺序

- **worker 查找顺序**：自带 `scripts/bin/` → 环境变量 `DSH_OPS_WORKER_BIN` → 扫描 `<DSH_HOME>\profiles\*\node_modules\dsh-ops\runtime\<platform>-<arch>\dsh-ops-worker`（`DSH_HOME` 缺省 `~\.dsh`）。自带的那份优先。
- **python 探测顺序**：`DSH_PYTHON` → `DSH_PRIMARY_RUNTIME\dependencies\python\python.exe` → `<DSH_HOME>\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe` → `python` / `python3`
- **worker 处理**：`.docx` / `.csv` / `.tsv`；`.pdf` / `.xlsx` / `.xlsm` 走 python。
- **自动回退 python 的条件**：worker 不可用、第一页失败或 `READ_DOC_NO_WORKER=1`；docx 报 `partial` 且原因是 `nested table` / `drawing`；csv/tsv 报 `partial`（非 UTF-8 的 `ERR_INVALID_ENCODING`，或输出超预算 `pageComplete=false` / `output-budget`）。
- **依赖版本（测试环境）**：python-docx 1.2.0、pypdf 6.21.4、pypdfium2 5.16.1（可选，优先使用；未装/失败回退 pypdf）、openpyxl 3.1.5；Node 24.22.3（脚本用 `.mjs` + `fs.rmSync`，建议 Node ≥18）。测试另装 Pillow 12.3.0（`requirements-dev.txt`，只用于生成合成 OCR 图片 PDF，不是运行时依赖）。
- 跑 `strictcheck.mjs` 前先安装测试依赖：`pip install -r requirements-dev.txt`（包含 `requirements.txt` + Pillow）。

## 和 ops 插件的关系

- ops 插件开着时，`ops_read_docx` / `ops_read_pdf` / `ops_read_table` 用的是同一个解析器，走插件更省事；插件关着时用本技能直接调独立 worker exe。
- 本技能直接调 worker，不经过插件加载，所以 dsh-ops 插件被禁用/卸载/升级不影响读文档。
- worker 为独立可执行文件，不依赖 dsh-ops 插件目录是否存在。

## worker 来源与自检提示

- 自带 worker 来自 **dsh-ops 0.5.13**，SHA256：`54e38dc7dd15c03627e2b1ee462c9f232980c32e95e2081451dfede7fdd438d4`，与 `provenance.json` 一致（从官方 `dsh-ops-0.5.13.tgz` 提取并核对 SHA256SUMS）。
- worker 的 `--version` 当前打印 `dsh-ops-worker 0.5.13`，但该字符串可能滞后于包版本；判断版本仍以 SHA256 和 `provenance.json` / 包 `package.json` 的 `version` 为准。
- 如果将来 DSH 本体大改：技能自带 worker 是独立 exe，**不受 DSH 插件门禁影响**，读文档仍可用；`selfcheck.mjs` 第 6 节会打印当前 DSH 版本是否落在 profile 里 dsh-ops 的 `engines.dsh` 范围内（只提示，不算失败）。
- **`selfcheck.mjs` 第 6 节还做**：自带 exe 与 `provenance.json` 的 sha256 校验；扫描 profile 里的 worker，只有版本比自带新才算失败并提示同步；旧版本、同版本不同哈希、版本未知的候选只提示、不自动同步。
- **回退调试**：设 `READ_DOC_DEBUG=1` 时，`read-doc.mjs` 会把 worker 失败、CSV/TSV partial/`output-budget` 截断、docx nested table/drawing 等改用 Python 重读的原因打印到 stderr；默认静默回退。

## 同步新版 worker

```bash
# 只读检查
node scripts/sync-worker.mjs
# 确认有「比自带新」的版本再同步（旧 exe 备份到 %TEMP%\read-doc-worker-bak-*）
node scripts/sync-worker.mjs --apply
```

- 只同步**版本比自带新**的候选（与 `provenance.json` 的 `version` 按数字段比较）；**旧版本 / 同版本但哈希不同 / 版本未知一律不同步**，避免降级或误覆盖。
- 同步后重写 `provenance.json`（sha256 以实际落盘 exe 重算）。
- 同步完必须跑 `selfcheck.mjs` + `strictcheck.mjs` 回归。

## 自检与回归

```bash
node scripts/selfcheck.mjs     # 19 项（无外部样例）/ 23 项（同时提供 DOCX+PDF 样例），约 1.5–2 秒
node scripts/strictcheck.mjs   # 151 项，约 60 秒（自动生成临时样本、跑完即删）
```

- **selfcheck**：语法、参数错误码、worker/python 探测、DOCX / PDF 样例读取（环境变量提供时）、临时残留、worker 来源与 DSH 适配体检。所有独立子进程并发（并发上限 6），仍走文件 fd。
- **strictcheck 覆盖**：参数严格校验（含超出安全整数范围的 `--offset/--limit`、末尾缺值的选项）；worker/Python docx 统一段落编号与分页语义（`段落+表格=块` 文件头、表格挂前一段所在页、不切半表格行、仅表格 docx）；python 回退 docx（嵌套表/合并格按 `_tc` 去重/相邻同文独立格/drawing）与分页不变量；csv/tsv 编码（GBK、UTF-16、单字段 140000 字符、多行单元格、UTF-8 超长字段触发 worker output-budget 截断时回退 Python、仅表头 csv Python 回退报空）；`--grep` 边界（含 xlsx 忽略 limit/offset 的全量检索）；xlsx 跨表全局行号、窗口化分页、合并单元格/日期/无缓存公式、`--sheet`（选表/带空格表名/缺表/非 xlsx/与 offset/limit/raw/grep 组合）；PDF 空白页/窗口化分页与部分读取提示/加密/越界/强制 pypdf 回退、整份/所读页全空时的扫描件+不做 OCR 指引、`--ocr`（非 PDF 退出 2、合成图片 PDF 得 `[OCR]`/`HELLO` 或明确 OCR 报错、`--ocr + --grep`）；错配文件头/损坏文件；无 worker 回退与 `READ_DOC_NO_WORKER=1` 强制 Python；`sync-worker` 隔离假环境（升级/不降级/未知版本）；只读与残留。
- 改动技能后必须先跑这两条，全绿再交付；改前在备份目录留备份。
- **CI**：`.github/workflows/test.yml` 在 `windows-latest` 上用 `pip install -r requirements-dev.txt` 安装依赖，先跑 `selfcheck` + `strictcheck`（151 项，优先 PDFium），再卸载 `pypdfium2` 重跑 `strictcheck` 验证全量 pypdf 回退；推送到 `main` 或 PR 时触发。发布 workflow 也用 `requirements-dev.txt` 安装依赖。
- **发布**：推一个**新版本 tag**（如 `v1.0.1`）会触发 `.github/workflows/release.yml`：先跑 `selfcheck` + `strictcheck`，再打包 `read-documents-skill.zip` 与 `SHA256SUMS.txt`，自动创建/更新对应 GitHub Release。不要强推旧 tag；每次改动发新版本号。

## 实现说明

- worker 通信：stdin 喂一行 JSON、stdout 回一行 JSON；请求与回包**都走临时文件 fd，不走管道**（Windows 沙箱下子进程 `stdio:'pipe'` 会 EPERM）。临时文件用完即删。
- python 回退：脚本写临时 `.py`，结果写临时 JSON；stdout/stderr 也重定向到临时文件；用完即删。
- worker docx 分页：先拉完整 item 序列并转换成与 Python 回退一致的段落/表格模型；只给正文段落编号（表格单元格不占段号），`--offset`/`--limit` 按段落号切片，表格整体挂到前面第 k 段所在页（开头表格归第一页、末尾表格归最后段落页），表格行不切半；文件头 `段落 n + 表格 m = n+m 块`，`--grep` 段落标签用同一段落号。
- python docx 分页：段落按 `[N]` 编号并参与分页；表格不占段落号，归到前面第 k 段所在页（开头表格归第一页，末尾表格归最后一段那页）。
- xlsx：`--offset`/`--limit` 默认跨工作表全局行号/预算（指定 `--sheet` 时仅该表内）；`--raw` 忽略 `--offset`；`data_only=True`（公式只读缓存值）。普通分页在 python 侧流式遍历全表计数，但只把窗口内的行转字符串并序列化进 JSON；`--grep`/`--raw` 才读全量 `sheetData`。
- pdf：普通分页在 python 侧只抽取 `offset..offset+limit-1` 页的文本并序列化；`--grep`/`--raw` 才抽全量页。装了 pypdfium2 时优先 PDFium，失败/未装回退 pypdf；只读部分页时空白警告会说明「已读的 X 页中有」。
- csv/tsv 编码探测：`utf-8-sig` → 带 BOM 的 `utf-16` → `gb18030`，都不行按 UTF-8 替换并打 ⚠️ 警告。
- 表格输出里单元格内换行压成 `⏎`；`--no-dedup` 只作用于 python 回退的合并单元格去重。
- 可选 `--ocr`：仅 PDF；默认路径不触发。Python 仍用 pypdfium2/pypdf 抽文字，Node 对窗口内（或 `--grep`/`--raw` 的全量）无文字页，把页号列表写到临时请求 JSON，调用 Windows PowerShell 5.1 执行 `ocr-pdf-win.ps1`（Windows.Data.Pdf 高分辨率渲染：目标宽度 1800–2600 px 并保持宽高比 + Windows.Media.Ocr 识别；会检查实际位图尺寸并按 `OcrEngine.MaxImageDimension` 与系统 DPI 自动回缩，避免超长页面超限）；结果回传后按页合并，OCR 行前缀 `[OCR]`，后续分页与 `--grep` 作用在合并文本上；`--grep` 对 OCR 记录额外做去空白匹配（普通文本不启用），匹配前剥掉行首 `[OCR]` 标记（显示保留）；临时请求/响应文件用完即删。默认语言 `zh-Hans-CN`（`READ_DOC_OCR_LANG` 可改）；找不到 PowerShell 5.1 / 无 OCR 语言包 / 单页渲染失败会明确报错退出 1。
- 全程只读目标文件，临时文件在正常结束时清理（进程被强杀时可能残留）。

## 版本说明

- 公开版本以 GitHub Releases 与 `CHANGELOG.md` 为准。
