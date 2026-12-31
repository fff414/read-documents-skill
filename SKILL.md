---
name: read-documents
description: 读取 .docx / .pdf / .xlsx / .xlsm / .csv / .tsv 文件内容。当用户给 Word、PDF、Excel 或 CSV 文件要求看内容、读章节、核对数据、提取表格时使用；当官方 read 工具报 binary file（二进制文档）或明确不支持该格式时使用；当需要按页/按段翻页读取大文档，或扫描 PDF 需可选 --ocr 时使用。Do not use for plain text, markdown, json, code files — the built-in read tool handles those.
---

# 读文档（docx / pdf / xlsx / xlsm / csv / tsv）

## 使用前自检（必须）

每次加载本技能、第一次读文档之前，先跑一次 `selfcheck.mjs`（约 1.5–2 秒）：

```bash
node "$HOME/.agents/skills/read-documents/scripts/selfcheck.mjs"
```

- 退出码 0 且全绿 → 直接按下面「怎么用」读文档
- 有失败，或第 6 节出现 ⚠️（DSH 版本不匹配、profile 里有比自带更新的 worker 等）→ 再跑 `node "$HOME/.agents/skills/read-documents/scripts/strictcheck.mjs"` 看细项，并按提示处理：有新版 worker 用 `node "$HOME/.agents/skills/read-documents/scripts/sync-worker.mjs" --apply` 同步；DSH 不匹配就等 dsh-ops 出新版；脚本坏了按失败项修
- 同一会话内已经跑过且环境没变，不必重复跑
- 维护细节（DSH 适配、worker 来源与同步、python 探测顺序、Node 要求、实现说明）见同目录 `MAINTENANCE.md`

## 它是干什么的

官方内置 `read` 只读文本，读不了这些办公文档：对 `.docx` / `.pdf` / `.xlsx` 会直接报 `binary file`，不会解析内容。官方 `office` 技能（自带 Python 库 + 基于 LibreOffice 的 `document_*` 工具）是通用 Office 主力，也能读文字，还能渲染/转换/编辑/重算/处理旧格式；本技能**不是替代品**，只是可选、轻量的只读文字速查工具：分页、表格行列坐标、`--grep`、`--sheet`。

## 选路与回退（按优先级）

| 格式 | 首选 | 回退 |
|---|---|---|
| `.docx` / `.csv` / `.tsv` | 自带 worker（表格带行列坐标） | worker 缺失或失败、docx 含嵌套表或图片(drawing)、csv/tsv 编码非法或输出被截断（pageComplete=false / output-budget）→ python |
| `.pdf` / `.xlsx` / `.xlsm` | python（PDF 优先 pypdfium2、回退 pypdf；xlsx 用 openpyxl）；PDF 加 `--ocr` 时无文字层的页走 Windows 内置 OCR | — |
| 纯文本 / md / json / 代码 | 官方 `read`（不归本技能） | — |

- worker 是随技能打包的独立 exe（`scripts\bin\dsh-ops-worker.exe`，来自 dsh-ops 0.5.13，MIT，SHA256 记在 `provenance.json`），卸载/升级 dsh-ops 插件不影响它。
- 设环境变量 `READ_DOC_NO_WORKER=1` 可完全禁用内置 worker，只走 Python 回退；校验 worker 见 `scripts/verify-worker.mjs` 与 `SECURITY.md`。
- 排查回退：设环境变量 `READ_DOC_DEBUG=1` 会把 worker 失败、CSV/TSV partial/`output-budget` 截断、docx 嵌套表/drawing 等改用 Python 重读的原因输出到 stderr；默认不输出。
- 性能预期：docx 走 Python 回退（遇到嵌套表/drawing、worker 缺失或设了 `READ_DOC_NO_WORKER=1`）时由 python-docx 解析，复杂文档会明显慢于 worker 快路径；大文档优先用 `--offset` / `--limit`。
- 可选 `--ocr` 不新增 Python 依赖：调用系统 Windows PowerShell 5.1 的 Windows.Data.Pdf + Windows.Media.Ocr；需要系统安装 OCR 语言包（默认优先 `zh-Hans-CN`，可用环境变量 `READ_DOC_OCR_LANG` 指定）。

## 怎么用

```bash
node "$HOME/.agents/skills/read-documents/scripts/read-doc.mjs" <文件路径> [--offset N] [--limit N] [--raw] [--no-dedup] [--grep 关键词] [--sheet 工作表名] [--ocr]
```

### 参数

| 参数 | 作用 | 默认 |
|---|---|---|
| `<文件路径>` | 必填，支持 .docx / .pdf / .xlsx / .xlsm / .csv / .tsv | — |
| `--offset N` | 从第 N 个段落 / 页 / 行开始（**从 1 开始**）；docx 只给正文段落编号（worker/Python 一致，表格单元格不占段号）；xlsx 默认跨表全局行号（指定 `--sheet` 时仅该表内），csv/tsv 数据行号（不含表头） | 1 |
| `--limit N` | 最多显示 N 个（xlsx 默认跨表全局预算，指定 `--sheet` 时仅该表内） | 200 |
| `--raw` | 不分页，整份输出（**忽略 `--offset`**；指定 `--sheet` 时仅该表） | 关闭 |
| `--no-dedup` | 关掉合并单元格去重（只看 python 回退路径） | 去重开启 |
| `--grep 关键词` | 全文检索：命中 + 前后各一条上下文（**忽略 `--offset` / `--limit`**，大小写不敏感） | 关闭 |
| `--sheet 工作表名` | 仅 xlsx/xlsm：只读指定工作表（精确表名）；行号、分页、`--raw`、`--grep` 都只对该表生效 | 全部工作表 |
| `--ocr` | 仅 PDF：对抽不出文字的页用 Windows 内置 OCR，输出行标 `[OCR]`；分页、`--raw`、`--grep` 作用于合并后的文本 | 关闭 |

⚠️ `--offset` / `--limit` 非数字或超出安全整数范围（如 `1e21`）、未知选项（如 `--limt`）、多余位置参数、选项写在路径前或末尾缺值、`--sheet` 缺表名或用于非 xlsx/xlsm、`--ocr` 用于非 PDF → 报错退出 2；`--sheet` 指定的表不存在 → 退出 1 并列出可用表名。
退出码：0 成功；1 文件不存在 / 不是文件 / 不支持类型 / 读取失败；2 参数错误。

### 输出要点

- **docx**
  - worker 路径：`[N]` 正文段落号（参与分页，表格单元格不占号）+ 表格坐标（`--- 表格 X · 第 Y 行 ---`、`列N:`）
  - python 回退：按原文顺序输出段落与表格（表格内联无坐标）；合并单元格默认按同一底层 `<w:tc>` 去重（只留一次），相邻独立同文格不会误删；`--no-dedup` 看原样
  - worker 与 python 统一分页语义：只按正文段落号切片；表格整体归到前一段所在页（开头表格归第一页，末尾表格归最后一段那页），表格行不切半；同一 docx 在两种后端下段落号/offset 一致
- **csv / tsv**：worker 原生；非 UTF-8 自动转 python，按 `UTF-8(含 BOM) → UTF-16(带 BOM) → GB18030` 探测并标 `编码: ...`；单元格内换行压成 `⏎`
- **xlsx / xlsm**：按工作表；`data_only=True`——公式只读缓存值（无缓存显示空），合并区域仅左上角有值，日期输出 `YYYY-MM-DD HH:MM:SS`；普通分页只序列化窗口内的行（`--grep` / `--raw` 仍读全量）；`--sheet 工作表名` 只遍历并输出选中表（工作簿元数据仍由 openpyxl 读取）
- **pdf**：按页；普通分页只抽取窗口内的页（`--grep` / `--raw` 仍抽全量）；优先用 `pypdfium2`（PDFium，更快），未安装或失败回退 `pypdf`（可用环境变量 `READ_DOC_PDF_ENGINE=pypdf` 强制回退）；两个引擎的空白/换行/阅读顺序可能略有差异；空白/扫描页打 ⚠️ 提示需 OCR/人工（只读部分页时会说明是「已读的 X 页中有」），没有 `--ocr` 时整份或所读页全无文字会额外提示「疑似扫描件/纯图片…本技能不做 OCR，请改用 OCR 流程或先预处理」。加 `--ocr` 时，只对无文字层的页按高分辨率（约 1800–2600 px 宽）渲染并用 Windows 内置 OCR：开头会注明 OCR 语言与识别页，OCR 行标 `[OCR]`，可能有识别错误；识别后仍为空的页会提示“OCR 后仍没有识别到文字”；OCR 结果照常参与分页、`--raw` 与 `--grep`（`--grep` 对 OCR 记录忽略空白）。需要 Windows PowerShell 5.1 与 Windows OCR 语言包，缺失时明确报错退出 1；`--ocr` 只支持 PDF。加密 PDF 明确报「需要密码，不做解密」退出 1
- **`--grep 关键词`**：命中行前缀 `>`、上下文行前缀空格；带 `[N]` / `表格 X 行 Y` / `[第N页]` / `[工作表 行N]`；对含 `[OCR]` 的记录额外忽略空白（`TW O` 可匹配 `TWO`），行首 `[OCR]` 显示标记不参与匹配；无命中明确说「没有命中（共查 N 条）」
- 空文档：明确报「文档可读，但内容为空」退出 0，不混同读取失败
- 损坏文件或扩展名与内容错配 → 退出 1 报「读取失败」
- 全程只读，临时文件在正常结束时清理（进程被强杀时可能残留）

## 失败时怎么判断

| 输出 | 含义 | 该怎么办 |
|---|---|---|
| `读取失败: <错误>` + 退出码 1 | 真的读不出来（损坏/错配/缺库） | 看错误；不要把「读取失败」当「文件是空的」 |
| `文档可读，但内容为空（共 0 ...）` | 文件是好的，只是没内容 | 确认文件选对没 |
| `--offset N 超出范围：本文件只有 X ...` | 翻页翻过头了 | 用范围内的 offset |
| `参数 --limit 需要数字，收到: "abc"` + 退出码 2 | 参数写错 | 改成数字 |
| `未知参数: --limt` / `多余的位置参数` + 退出码 2 | 选项拼错/多给参数 | 照用法改；文件路径只取第一个参数 |

## 已知限制

- docx 页眉/页脚、文本框内容不读；docx 图片内容读不出（只有文字）；PDF 按整页文字抽取（若页眉/页脚在页面文本里会一起出现）；扫描件/纯图 PDF 默认只警告并建议 OCR 流程，可加 `--ocr` 用 Windows 内置 OCR 尝试识别文字（仅 PDF；识别质量取决于语言包与扫描清晰度）
- 段内软回车 `<w:br/>`：一条段落输出多行，**物理行号 ≠ 段落号**
- 不支持老格式 `.doc` / `.xls` / `.ppt` / `.wps` 与 `.pptx`（报错提示另存 `.docx` / `.xlsx`、PDF 或导出文字）；这类文件，以及需要看版面/图表或不想用 `--ocr` 的扫描页时，改用官方 `office` skill：`document_convert` 转换（支持 `.doc/.xls/.ppt` 等旧格式转新格式），`document_render` 渲染页面/幻灯片看版式，`document_recalculate` 重算 Excel 公式（需要生成、编辑、校验 Office 文档也走 `office`）。官方 `office` 不提供 OCR；版面/表格 OCR 需先用 `document_render` 等渲染页面，再交给专门的 OCR 引擎。
- xlsx 无缓存值的公式显示为空；合并区域只在左上角有值；日期带 `00:00:00`
- 老格式/纯文本的替代：纯文本、md、json、代码 → 官方 `read`；ops 插件开着时优先 `ops_read_docx` / `ops_read_pdf` / `ops_read_table`
