[English](README.md) | **简体中文**

# read-documents

[![tests](https://github.com/fff414/read-documents-skill/actions/workflows/test.yml/badge.svg)](https://github.com/fff414/read-documents-skill/actions/workflows/test.yml)

面向 **DeepSeek Harness（DSH）** 的只读文档技能：让 AI 能按段落 / 页 / 表格行读取 `.docx`、`.pdf`、`.xlsx`、`.xlsm`、`.csv`、`.tsv`，支持分页、表格行列坐标、全文关键词检索，以及可选的 Windows 内置 OCR（`--ocr`，只处理没有文字层的 PDF 页）。

> **只读** · **不联网** · **不注册工具/模型通道** · 不读取凭据

**定位**：本技能是轻量的只读文字速查工具，**不替代** DSH 官方 `office` 技能。官方 `office`（自带 Python 库 + 基于 LibreOffice 的 `document_*` 工具）是通用 Office 主力，覆盖带版式阅读、转换、编辑、创建、渲染、公式重算和旧格式，也能读文字；本技能只负责快速分页读文字、关键词检索、选工作表与表格行列坐标。

## 特性

- **Word / CSV / TSV**：优先使用自带的 `dsh-ops-worker.exe`（dsh-ops 0.5.13，MIT）提取；表格带行列结构。
- **PDF / XLSX / XLSM**：PDF 优先用 `pypdfium2`（PDFium），未安装或失败时回退 `pypdf`；Excel 用 `openpyxl`；docx 遇到嵌套表、图片（drawing）或 CSV 非 UTF-8 时自动回退到 Python。
- **精细分页**：`--offset N` / `--limit N`；`--raw` 忽略分页看全文。
- **工作表选择**：`--sheet 工作表名`（仅 xlsx/xlsm）只读指定工作表；行号、`--offset` / `--limit`、`--raw`、`--grep` 都只作用于该表。
- **可选 PDF OCR**：`--ocr`（仅 PDF）只对没有文字层的页用 Windows 内置 OCR（Windows PowerShell 5.1 + Windows.Data.Pdf / Windows.Media.Ocr）识别，不新增 Python 依赖；无文字页会以更高分辨率（约 1800–2600 px 宽）渲染，照顾小字。OCR 行统一标 `[OCR]`，分页、`--grep`、`--raw` 照常作用于合并后的文本；`--grep` 对 `[OCR]` 记录忽略空白，因此 `TW O` 这类被拆开的词仍可被 `TWO` 搜到，`[OCR]` 显示标记本身不参与匹配。默认读取不会调用 OCR。
- **全文检索**：`--grep 关键词` 命中条目及前后各一条上下文，大小写不敏感。
- **合并单元格安全去重**：docx 回退路径按底层 `<w:tc>` 对象去重（只去掉同一合并单元格的重复格，相邻独立同文格不会被误删）；`--no-dedup` 看原样。
- **只读且安静**：不写目标文件，不访问网络，临时文件在正常结束时清理（进程被强杀时可能残留）。
- **与官方 `office` 技能的关系**：官方 `office` 是主力通用 Office 工具（自带 Python 库和 `document_*` 工具同样能读文字，还能渲染/转换/编辑/重算）；本技能是可选、轻量的只读速查工具，专做分页读文字、`--grep`，以及无文字层 PDF 页的可选纯文本 OCR。旧格式、`.pptx`、版面/图表/渲染/编辑交给 `office`。官方 `office` 不提供 OCR：版面/表格 OCR 需先用 `document_render` 等渲染页面，再交给专门的 OCR 引擎。纯文本/代码交给内置 `read`。

## 安装

### 方式 A：git clone（推荐）

Windows PowerShell：

```powershell
New-Item -ItemType Directory -Force "$env:USERPROFILE\.agents\skills" | Out-Null
git clone https://github.com/fff414/read-documents-skill.git "$env:USERPROFILE\.agents\skills\read-documents"
```

### 方式 B：下载 ZIP

从 [Releases](https://github.com/fff414/read-documents-skill/releases/latest) 下载 `read-documents-skill.zip`（解压后直接得到 `read-documents` 文件夹；每个 Release 还附带 `SHA256SUMS.txt` 校验文件）；或在仓库页面点 **Code → Download ZIP**（解压后的 `read-documents-skill-main` 重命名为 `read-documents`）。然后把该文件夹放到：

- Windows：`%USERPROFILE%\.agents\skills\read-documents`

不需要安装 `dsh-ops` 插件，也不需要改 DSH 配置。打开新的 DSH 会话（或重载）后技能即可被发现。

### 环境要求

- 系统：**Windows x64**。
- DeepSeek Harness（DSH）。
- **Node.js ≥ 18**（测试用 Node 24）。
- **Python 3**，以及 `openpyxl`、`python-docx`、`pypdf`，可选装 `pypdfium2`（推荐，PDF 抽取更快；没装时回退 `pypdf`）：
  ```bash
  pip install -r requirements.txt
  ```
  在技能目录内执行（或 `pip install pypdfium2 pypdf openpyxl python-docx`）。`pypdfium2` 已列入 `requirements.txt`：装上后 PDF 优先用 PDFium（长 PDF 通常快很多），未装或失败回退 `pypdf`。
- 内置 worker 是 Windows x64 的 `dsh-ops-worker.exe`：`scripts/bin/dsh-ops-worker.exe`（来自 dsh-ops 0.5.13，MIT），解压即用。
- 可选 `--ocr` 不需要额外 Python 包：使用系统自带 Windows PowerShell 5.1 与 Windows OCR 语言包（如 `zh-Hans-CN`，可在 **设置 → 时间和语言 → 语言和区域** 确认）。

更详细的安装/自检说明见 [INSTALL.zh-CN.md](INSTALL.zh-CN.md)。

## 使用

```bash
node "$HOME/.agents/skills/read-documents/scripts/read-doc.mjs" <文件路径> [选项]
```

| 选项 | 作用 | 默认 |
|---|---|---|
| `--offset N` | 从第 N 个段落 / 页 / 行开始（从 1 开始；xlsx 默认跨表全局行号，指定 `--sheet` 时仅该表内行号） | 1 |
| `--limit N` | 最多显示 N 项（xlsx 默认跨表全局预算，指定 `--sheet` 时仅该表内） | 200 |
| `--raw` | 不分页，整份输出（忽略 `--offset`；指定 `--sheet` 时仅该表） | 关 |
| `--no-dedup` | 关闭 python 回退 docx 的合并单元格去重 | 关 |
| `--grep 关键词` | 全文检索：命中行 + 前后各一条上下文（忽略 `--offset` / `--limit`） | 关 |
| `--sheet 工作表名` | 仅 xlsx/xlsm：只读指定工作表（精确表名）；行号、分页、`--raw`、`--grep` 都只对该表生效 | 全部工作表 |
| `--ocr` | 仅 PDF：对抽不出文字的页使用 Windows 内置 OCR，输出行标 `[OCR]`；需要 Windows PowerShell 5.1 和 OCR 语言包 | 关 |

退出码：`0` 成功；`1` 文件不存在 / 不支持 / 读取失败；`2` 参数错误。详细行为见 [SKILL.md](SKILL.md)。

示例：

```bash
node scripts/read-doc.mjs ~/Desktop/报告.docx --limit 20
node scripts/read-doc.mjs ~/Desktop/数据.xlsx --offset 25001 --limit 10
node scripts/read-doc.mjs ~/Desktop/数据.xlsx --sheet "明细 表" --limit 20
node scripts/read-doc.mjs ~/Desktop/合同.pdf --grep 违约金
node scripts/read-doc.mjs ~/Desktop/扫描件.pdf --ocr --grep 发票
node scripts/read-doc.mjs ~/Desktop/数据.csv --offset 2 --limit 50
```

## 自检与回归

```bash
cd "$HOME/.agents/skills/read-documents"
node scripts/selfcheck.mjs     # 约 1.5–2 秒；无外部样例时 19 通过 / 0 失败
node scripts/strictcheck.mjs   # 对抗性回归：151 通过 / 0 失败，约 30–60 秒，自动生成临时样本跑完即删
```

`selfcheck` 会自动跳过没有提供的 docx / pdf 样例；可设 `READ_DOC_TEST_DOCX`、`READ_DOC_TEST_PDF` 指向本地真实文件来额外验证样例读取与 `--grep`。`strictcheck` 需要测试专用的 Pillow：先执行 `pip install -r requirements-dev.txt`（CI 使用同一文件）。

## 安全与验证

- 内置 worker 是 **无数字签名** 的上游 `dsh-ops` 原样二进制；`node scripts/verify-worker.mjs` 会对照 `scripts/bin/provenance.json` 校验，加 `--upstream <解压出的 worker>` 可再与官方上游发布件交叉核对。具体步骤与上游哈希见 [SECURITY.md](SECURITY.md)。
- 设 `READ_DOC_NO_WORKER=1` 可完全禁用内置 worker，只走 Python 回退。
- 运行时 Python 依赖已在 `requirements.txt` 固定版本；CI 安装 `requirements-dev.txt`（沿用同组运行时版本 + 仅测试用的 Pillow）。

## 已知限制

- docx 页眉/页脚、文本框内容不读；docx 图片内容读不出（只有文字）。PDF 按整页文字抽取（若页眉/页脚在页面文本里会一起出现）；扫描件/纯图 PDF 会有空白警告。不加 `--ocr` 时会提示改用 OCR 流程或先预处理；加 `--ocr` 时只对没有文字层的页用 Windows 内置 OCR（输出标 `[OCR]`，可能有识别错误，准确度取决于语言包与扫描质量）。OCR 只支持 PDF。
- `.doc/.xls/.ppt/.wps`、`.pptx` 不支持；报错会提示另存为 `.docx` / `.xlsx`、PDF 或导出文字（需要格式转换或看版面时用官方 `office` 技能）。
- xlsx 无缓存值的公式显示为空；合并区域只在左上角有值；日期带 `00:00:00`。
- **调试点**：设 `READ_DOC_DEBUG=1` 时，会把 worker 失败、CSV/TSV `output-budget` 截断回退、docx 嵌套表/drawing 等改用 Python 重读的原因输出到 stderr；默认输出不变。
- **docx 回退性能**：内置 worker 不可用，或 docx 含嵌套表/drawing 时会改用 Python（python-docx），复杂文档会明显慢于 worker 路径；大文档优先用 `--offset` / `--limit`。
- **性能**：
  - 普通分页时 PDF 只抽取请求窗口内的页；`--grep` / `--raw` 才抽全页。装了 `pypdfium2` 时用 PDFium 抽取（通常快很多），否则回退 `pypdf`；两个引擎的空白/换行/阅读顺序可能略有差异。
  - 普通分页时 xlsx 只把窗口内的行转字符串并序列化进 JSON；但仍会流式遍历全表计数；`--sheet 工作表名` 可跳过其它工作表。**省内存，但不保证明显提速**。
  - `--grep` / `--raw` 仍然整份读取；超大工作簿/长 PDF 可能慢或占内存，必要时拆文件或改用官方 `office` 技能。
  - **实测基线**（Windows，Node 24，PDFium 5.16.1 / pypdf 6.21.4 / openpyxl 3.1.5）：96 页、约 3.7 MB 带文字层 PDF 的 `--grep`，走 `pypdfium2` 约 0.6–0.9 秒，走 `pypdf` 回退约 3.8 秒；3 万行 xlsx 取前 5 行约 4 秒（openpyxl 遍历占主导）。文件大小本身不是可靠指标——页数/行数以及是否整份扫描（`--grep` / `--raw`）更关键。超大文件先用 `--offset` / `--limit` 或 `--sheet`；对没有文字层的扫描 PDF，需要 OCR 时配合 `--offset` / `--limit`，不要反复 OCR 整本。
- 内置 worker 为 **无数字签名** 的 Rust 可执行文件；包内 `scripts/bin/provenance.json` 记录其 SHA256（dsh-ops 0.5.13）。仅靠包内哈希不等于独立验明上游，独立校验方法见「安全与验证」。
- 可选 `--ocr` 只渲染没有文字层的 PDF 页（高分辨率）并经 Windows OCR 离线识别；不新增 Python 依赖，不联网，OCR 文本属于近似结果且始终标 `[OCR]`；密排小字中文仍可能识别出错，OCR 记录的 `--grep` 会忽略空白。
- 提取出的文字会短暂写入 `%TEMP%` 中转文件；正常结束会清理，进程被强杀时可能残留。

## 目录结构

```text
read-documents-skill/
├─ SKILL.md / INSTALL.zh-CN.md / INSTALL.md / MAINTENANCE.md
├─ scripts/
│  ├─ read-doc.mjs          主脚本（读取 + 分页 + 去重 + --grep + --sheet）
│  ├─ worker-doc.mjs        调 dsh-ops worker
│  ├─ selfcheck.mjs         快速自检
│  ├─ strictcheck.mjs       对抗性回归（151 项）
│  ├─ ocr-pdf-win.ps1       可选 Windows OCR 辅助脚本（PowerShell 5.1 + WinRT）
│  ├─ verify-worker.mjs     校验内置 worker 与 provenance / 上游副本是否一致
│  ├─ sync-worker.mjs       从 profile 同步新版 worker
│  └─ bin/                  dsh-ops-worker.exe + provenance + MIT 许可
└─ README.zh-CN.md / README.md / requirements.txt / requirements-dev.txt / SECURITY.md / LICENSE / THIRD_PARTY_NOTICES.md / CHANGELOG.md
```

## 许可与致谢

- 本仓库的项目代码与文档采用 **MIT License**（见 [LICENSE](LICENSE)）。
- **dsh-ops** — [T-Auto and the dsh-ops contributors](https://github.com/T-Auto/dsh-ops), MIT License. The bundled `scripts/bin/dsh-ops-worker.exe` is the unmodified dsh-ops **v0.5.13** Windows x64 worker. Copyright (c) 2026 T-Auto and the dsh-ops contributors. Its original LICENSE and NOTICE are retained under `scripts/bin/licenses/`; SHA-256 is pinned in `scripts/bin/provenance.json`. If you redistribute this skill or the bundled worker, keep those files and this attribution.
- 第三方许可与完整声明另见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
- 感谢所有贡献者与测试者反馈的问题。
