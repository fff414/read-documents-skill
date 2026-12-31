[English](INSTALL.md) | **简体中文**

# read-documents 技能 · 安装说明

给安装者：这是一个 **DeepSeek Harness（DSH）技能**，让 AI 能只读地读取 `.docx` / `.pdf` / `.xlsx` / `.xlsm` / `.csv` / `.tsv`，支持分页、按关键词全文检索、表格行列坐标。**不联网、不写目标文件**。

## 环境要求

- 系统：**Windows x64**。
- DeepSeek Harness（DSH）；不需要安装 `dsh-ops` 插件。
- Node.js ≥ 18（测试用 Node 24；命令行能跑 `node` 即可）。
- Python 3（读取 PDF / Excel 以及部分回退需要）。在技能目录内执行：
  `pip install -r requirements.txt`（或 `pip install pypdfium2 pypdf openpyxl python-docx`）。推荐装 `pypdfium2` 加速 PDF，未装/失败时回退 `pypdf`。
- 内置 worker 是 **Windows x64** 的 `dsh-ops-worker.exe`（来自 dsh-ops 0.5.13，MIT，许可见 `scripts/bin/licenses/`），解压即用。

## 安装

1. 解压本 Release 压缩包，得到名为 `read-documents` 的文件夹（不要改这个名字）；如果是在仓库页面点 **Code → Download ZIP**，解压后要把 `read-documents-skill-main` 重命名为 `read-documents`。也可以直接：
   ```powershell
   New-Item -ItemType Directory -Force "$env:USERPROFILE\.agents\skills" | Out-Null
   git clone https://github.com/fff414/read-documents-skill.git "$env:USERPROFILE\.agents\skills\read-documents"
   ```
2. 把它放到用户级技能目录：`%USERPROFILE%\.agents\skills\read-documents`（`.agents\skills` 不存在就新建）。
3. 确认 `...\skills\read-documents\SKILL.md` 存在即可。打开新的 DSH 会话（或重载）后它会出现在技能目录里，**不用装插件、不用改配置**。

## 自检

```bash
cd "$HOME/.agents/skills/read-documents"
node scripts/selfcheck.mjs
```

退出码 0、失败数 0 即通过（没有本地样例文件时，docx/pdf 样例读取与 `--grep` 样例测试会自动跳过，这是正常的）。想顺便验样例读取，可设环境变量 `READ_DOC_TEST_DOCX`、`READ_DOC_TEST_PDF` 指向本地真实的 docx / pdf。

可选完整回归（约 60 秒，自动生成临时样本、跑完自动清理；先安装测试专用的 Pillow：`pip install -r requirements-dev.txt`）：

```bash
node scripts/strictcheck.mjs
```

## 怎么用

```bash
node "$HOME/.agents/skills/read-documents/scripts/read-doc.mjs" <文件路径> [--offset N] [--limit N] [--raw] [--no-dedup] [--grep 关键词] [--sheet 工作表名] [--ocr]
```

- `--offset` / `--limit` 从 1 开始；默认显示 200 项；`--raw` 不分页；`--grep` 全文检索并给上下文。
- `--sheet 工作表名`（仅 xlsx/xlsm）按精确表名只读一张工作表；行号、分页、`--raw`、`--grep` 只作用于该表；表名不存在会报错并列出可用工作表。
- `--ocr`（仅 PDF）对抽不出文字的页以高分辨率渲染后用 Windows 内置 OCR；OCR 行标 `[OCR]`，分页 / `--raw` / `--grep` 作用于合并后的文本（OCR 记录的 `--grep` 忽略空白，且不匹配 `[OCR]` 显示标记）。使用系统 Windows PowerShell 5.1 + Windows OCR 语言包（优先 `zh-Hans-CN`，可用 `READ_DOC_OCR_LANG` 指定）；不新增 Python 包；缺语言包或 PowerShell 5.1 会明确报错。
- 退出码：0 成功；1 文件不存在 / 不支持 / 读取失败；2 参数错误。
- 详细用法与输出格式见 `SKILL.md`，维护说明见 `MAINTENANCE.md`。

## 与其他工具的关系

- 通用 Office 工作——带版式/高保真阅读、转换、编辑、创建、渲染、公式重算或旧格式——首选官方 `office` 技能（自带 Python 库和基于 LibreOffice 的 `document_*` 工具也能读文字）。本技能是可选、轻量的只读速查工具，只做分页文字检索、`--grep` 和选工作表，**不替代** `office`。
- 纯文本、Markdown、JSON、代码 → DSH 内置 `read` 工具。
- 老格式 `.doc/.xls/.ppt/.wps`、`.pptx`、需要看版面/图表/渲染页面、重算公式、编辑文档 → 官方 `office` 技能（`document_convert` / `document_render` / `document_recalculate`）。官方 `office` 不提供 OCR；版面/表格 OCR 需先渲染页面（如 `document_render`）再交给专门的 OCR 工具。
- 这个技能专长：按段落/页/表格行列坐标精细读取 `.docx/.pdf/.xlsx/.csv/.tsv`，分页与 `--grep` 检索；可选 `--ocr` 为无文字层 PDF 页补纯文本 OCR。

## 隐私与许可

- 全程只读目标文件，不访问网络、不读取凭据；临时文件在正常结束时清理（进程被强杀时可能残留）。
- 脚本是原创维护版本；内置 worker 来自 dsh-ops（MIT），许可与 NOTICE 文本在 `scripts/bin/licenses/`。
- worker 验证与禁用方式（`verify-worker.mjs`、`READ_DOC_NO_WORKER=1`）见 `SECURITY.md`。

## 性能说明

- 普通分页：PDF 只抽取 `offset..offset+limit-1` 页的文本；xlsx 只把窗口内的行序列化进 JSON（其余行仅流式计数，不再全部转字符串/写 JSON）。因此 PDF 长文档分页明显更快，xlsx 主要省内存，耗时不一定明显下降（openpyxl 遍历全表仍是主要开销）。
- `--grep` / `--raw` 需要全量内容，仍会读取整份文档；超大工作簿/长 PDF 可能慢或占内存，必要时拆文件或改用官方 `office` 技能。
- `--ocr` 只渲染没有文字层的 PDF 页并调用 Windows OCR；属可选慢路径，识别准确度取决于语言包与扫描质量。
