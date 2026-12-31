#!/usr/bin/env node
/**
 * read-doc.mjs — read-only text extractor for docx / pdf / xlsx / xlsm / csv / tsv
 *
 * A standalone CLI helper: no plugin registration and no DSH configuration changes.
 * The built-in read tool handles UTF-8 text only and reports "binary file" for
 * office formats such as .docx / .pdf / .xlsx.
 *
 * Usage:
 *   node scripts/read-doc.mjs <file> [options]
 *
 * Options:
 *   --offset N     Start at item N (1-based; default 1)
 *   --limit N      Show at most N items (default 200)
 *   --raw          Disable pagination and print the full document/sheet
 *   --no-dedup     Disable merged-cell deduplication in the Python docx fallback
 *   --grep TERM    Case-insensitive full-text search with one context item around hits
 *   --sheet NAME   xlsx/xlsm only: read only the named worksheet (exact match)
 *   --ocr          PDF only: OCR pages without a text layer using built-in Windows OCR
 *
 * Requirements:
 *   Node.js >= 18; Python 3 with openpyxl, python-docx, pypdf
 *   (pypdfium2 recommended for faster PDF extraction; pypdf is the fallback).
 *   --ocr additionally uses the built-in Windows PowerShell 5.1 + Windows OCR language pack.
 *   Missing libraries are reported explicitly; an empty result is never silently returned.
 *
 * Read-only: target files are never modified, moved, or renamed.
 */

import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { findWorker, callWorker, WORKER_EXTS } from './worker-doc.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));

// ---------- 参数 ----------
const argv = process.argv.slice(2);
if (argv.length === 0 || argv[0] === '-h' || argv[0] === '--help') {
  console.log('用法: node scripts/read-doc.mjs <文件路径> [--offset N] [--limit N] [--raw] [--no-dedup] [--grep 关键词] [--sheet 工作表名] [--ocr]');
  process.exit(argv.length === 0 ? 2 : 0);
}

if (argv[0].startsWith('-')) {
  console.error('第一个参数必须是文件路径（收到: ' + argv[0] + '）\n用法: node scripts/read-doc.mjs <文件路径> [--offset N] [--limit N] [--raw] [--no-dedup] [--grep 关键词] [--sheet 工作表名] [--ocr]');
  process.exit(2);
}

// 参数严格校验：未知选项 / 多余位置参数一律退出 2，绝不静默忽略
// 未知选项与多余位置参数必须拒绝，不能静默忽略拼写错误。
{
  const valueFlags = new Set(['--offset', '--limit', '--grep', '--sheet']);
  const boolFlags = new Set(['--raw', '--no-dedup', '--ocr']);
  const usage = '用法: node scripts/read-doc.mjs <文件路径> [--offset N] [--limit N] [--raw] [--no-dedup] [--grep 关键词] [--sheet 工作表名] [--ocr]';
  for (let i = 1; i < argv.length; i++) {
    const a = argv[i];
    if (valueFlags.has(a)) {
      if (i + 1 >= argv.length) {
        if (a === '--grep') console.error('参数 --grep 后面缺少关键词');
        else if (a === '--sheet') console.error('参数 --sheet 后面缺少工作表名');
        else console.error('参数 ' + a + ' 后面缺少数值');
        process.exit(2);
      }
      i++;
      continue;
    }
    if (boolFlags.has(a)) continue;
    if (a.startsWith('-')) console.error('未知参数: ' + a + '\n' + usage);
    else console.error('多余的位置参数: ' + a + '（文件路径只取第一个参数，其余必须是选项）');
    process.exit(2);
  }
}

const target = path.resolve(argv[0]);

/**
 * 读一个数值参数。非数字必须当场报错退出 —— 绝不能让 NaN 流下去，
 * 否则 Math.max(1, NaN) === NaN，分页直接吞掉全部输出且不报错（假 0）。
 */
function getNumArg(name, def, min) {
  const i = argv.indexOf(name);
  if (i < 0) return def;
  const raw = argv[i + 1];
  if (raw === undefined) {
    console.error('参数 ' + name + ' 后面缺少数值');
    process.exit(2);
  }
  const n = Number(raw);
  if (!Number.isFinite(n)) {
    console.error('参数 ' + name + ' 需要数字，收到: ' + JSON.stringify(raw));
    process.exit(2);
  }
  const t = Math.trunc(n);
  if (!Number.isSafeInteger(t)) {
    console.error('参数 ' + name + ' 超出安全整数范围: ' + JSON.stringify(raw) + '（最大 ' + Number.MAX_SAFE_INTEGER + '）');
    process.exit(2);
  }
  return Math.max(min, t);
}

const OFFSET = getNumArg('--offset', 1, 1);
const LIMIT = getNumArg('--limit', 200, 1);
const RAW = argv.includes('--raw');
// 合并单元格去重（默认开）：docx 走 python 回退时，同一合并单元格的底层 <w:tc>
// 会在 row.cells 里重复出现。只跳过同一个 _tc 对象，不按「文字相同」判断。
// 加 --no-dedup 关掉看原样。
const NO_DEDUP = argv.includes('--no-dedup');
// 可选 OCR：仅 PDF；只对没有可提取文字的页调用 Windows 内置 OCR（显式开启）。
const OCR = argv.includes('--ocr');
// 全文检索：--grep 关键词。命中输出条目 + 前后各一条上下文，忽略 --offset。
const GREP_IDX = argv.indexOf('--grep');
const GREP = GREP_IDX >= 0 ? argv[GREP_IDX + 1] : null;
if (GREP_IDX >= 0 && (!GREP || GREP.startsWith('--'))) {
  console.error('参数 --grep 后面缺少关键词');
  process.exit(2);
}
// 只读指定工作表（仅 xlsx / xlsm）：--offset / --limit / 行号 / --grep 都只对该表生效。
const SHEET_IDX = argv.indexOf('--sheet');
const SHEET = SHEET_IDX >= 0 ? argv[SHEET_IDX + 1] : null;
if (SHEET_IDX >= 0 && (!SHEET || SHEET.startsWith('--'))) {
  console.error('参数 --sheet 后面缺少工作表名');
  process.exit(2);
}

// ---------- 前置检查 ----------
if (!fs.existsSync(target)) {
  console.error('文件不存在: ' + target);
  process.exit(1);
}
const stat = fs.statSync(target);
if (!stat.isFile()) {
  console.error('不是文件: ' + target);
  process.exit(1);
}

const ext = path.extname(target).toLowerCase();
const SUPPORTED = ['.docx', '.pdf', '.xlsx', '.xlsm', '.csv', '.tsv'];
if (!SUPPORTED.includes(ext)) {
  const legacyTarget = {
    '.doc': '请先另存为 .docx 再读。',
    '.wps': '请先另存为 .docx 再读。',
    '.xls': '请先另存为 .xlsx 再读。',
    '.ppt': '本技能不支持 PPT 格式，请先另存为 PDF 或导出文字后再读。',
    '.pptx': '本技能不支持 PPTX 格式，请先另存为 PDF 或导出文字后再读。',
  };
  const hint = legacyTarget[ext] || '纯文本（txt / md / json / 代码）请直接用官方 read 工具。';
  console.error(
    '不支持的类型: ' + (ext || '(无扩展名)') + '\n' +
    '本脚本只处理: ' + SUPPORTED.join(' / ') + '\n' + hint
  );
  process.exit(1);
}
if (SHEET !== null && ext !== '.xlsx' && ext !== '.xlsm') {
  console.error('--sheet 只适用于 .xlsx / .xlsm 文件（当前: ' + ext + '）');
  process.exit(2);
}
if (OCR && ext !== '.pdf') {
  console.error('--ocr 只适用于 .pdf 文件（当前: ' + ext + '）');
  process.exit(2);
}

/**
 * 可选 PDF OCR：仅在显式 --ocr 且页没有可提取文字时，调用 Windows PowerShell 5.1
 * 的 WinRT 辅助脚本（Windows.Data.Pdf + Windows.Media.Ocr）。默认路径不触发，不增加 Python 依赖。
 */
function applyOcrToPdfPages(pdfPath, data) {
  const meta = data.meta || (data.meta = {});
  meta.ocrRequested = true;
  const items = data.items || [];
  const pageStart = Number(meta.pageStart) || 1;
  const emptyIdx = [];
  items.forEach((t, i) => { if (!String(t || '').trim()) emptyIdx.push(i); });
  if (emptyIdx.length === 0) return;

  let err = null;
  const ps5 = process.env.READ_DOC_PS5_EXE || path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  if (!fs.existsSync(ps5)) {
    err = '找不到 Windows PowerShell 5.1（' + ps5 + '）；--ocr 需要系统自带的 PowerShell 5.1 与 Windows OCR 语言包';
  }
  const helper = path.join(HERE, 'ocr-pdf-win.ps1');
  if (!err && !fs.existsSync(helper)) err = '缺少辅助脚本 ' + helper;

  const stamp = process.pid + '-' + Date.now();
  const reqFile = path.join(os.tmpdir(), 'read-doc-ocr-req-' + stamp + '.json');
  const resFile = path.join(os.tmpdir(), 'read-doc-ocr-res-' + stamp + '.json');
  const pages = emptyIdx.map((i) => pageStart + i);
  const lang = process.env.READ_DOC_OCR_LANG || 'zh-Hans-CN';
  try {
    if (!err) {
      fs.writeFileSync(reqFile, JSON.stringify({ pdf: path.resolve(pdfPath), pages, lang }), 'utf8');
      const r = spawnSync(ps5, ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', helper, '-RequestFile', reqFile, '-ResponseFile', resFile], { stdio: 'ignore', windowsHide: true, timeout: 300000 });
      let resp = null;
      try { if (fs.existsSync(resFile)) resp = JSON.parse(fs.readFileSync(resFile, 'utf8')); } catch {}
      if (!resp) {
        const why = r.error ? r.error.message : (r.signal ? ('signal ' + r.signal) : ('exit ' + r.status));
        err = 'Windows OCR 辅助脚本没有返回结果（' + why + '）';
      } else if (!resp.ok) {
        err = resp.error || '未知错误';
      } else {
        const byPage = new Map();
        const respPages = Array.isArray(resp.pages) ? resp.pages : (resp.pages ? [resp.pages] : []);
        for (const p of respPages) byPage.set(Number(p.page), p);
        for (const idx of emptyIdx) {
          const pno = pageStart + idx;
          const p = byPage.get(pno);
          if (!p) { err = '第 ' + pno + ' 页没有返回结果'; break; }
          if (p.error) { err = '第 ' + pno + ' 页: ' + p.error; break; }
          const lines = (Array.isArray(p.lines) ? p.lines : (p.lines ? [p.lines] : []))
            .map((x) => String(x || '').trim()).filter(Boolean);
          if (lines.length) data.items[idx] = lines.map((x) => '[OCR] ' + x).join('\n');
        }
        if (!err) {
          meta.ocrAttempted = true;
          meta.ocrEngine = resp.engine || 'windows-ocr';
          meta.ocrLanguage = resp.language || lang;
          meta.ocrPages = pages;
        }
      }
    }
  } catch (e) {
    err = e.message;
  } finally {
    try { fs.unlinkSync(reqFile); } catch {}
    try { fs.unlinkSync(resFile); } catch {}
  }
  if (err) {
    console.error('OCR 失败: ' + err);
    process.exit(1);
  }
}

// ---------- 第一优先级：dsh-ops 的原生 worker ----------
// docx / csv / tsv 交给它（Rust 实现，表格带行列坐标）。
// 它不可用时静默回退 python —— 不因为 worker 缺了就让整个工具瘫掉。
let workerUsed = null;
const workerPath = findWorker();
// worker docx 与 python 回退统一语义：只给正文段落编号，表格单元格不占段号；
// 表格整体挂在前面第 k 段所在页（开头表格归第一页；末尾表格归最后段落页）。
function buildWorkerDocxModel(items) {
  const seq = [];
  let paraNo = 0;
  let tblSeen = 0;
  let curTbl = null;
  let curRow = null;
  const startRow = (it) => {
    curRow = { rowNo: curTbl.rows.length + 1, row: it.row, cells: [] };
    curTbl.rows.push(curRow);
  };
  for (const it of items || []) {
    const isCell = it && it.table !== undefined && it.row !== undefined;
    if (!isCell) {
      curTbl = null;
      curRow = null;
      paraNo++;
      seq.push({ kind: 'p', paraNo, text: String(it.text || ''), block: it.block });
      continue;
    }
    if (!curTbl || curTbl.table !== it.table) {
      tblSeen++;
      curTbl = { kind: 'table', tableNo: tblSeen, table: it.table, afterPara: paraNo, rows: [] };
      curRow = null;
      seq.push(curTbl);
    }
    if (!curRow || curRow.row !== it.row) startRow(it);
    curRow.cells.push({ cell: it.cell, text: String(it.text || '') });
  }
  return { items: seq, npara: paraNo, ntbl: tblSeen, total: paraNo + tblSeen };
}
if (workerPath && WORKER_EXTS.has(ext)) {
  // --raw / --grep 要整份；docx 分页也要先整份拿到，再统一建段落/表格模型（表格不占段号）。
  // worker 自己也有限幅（docx 一次最多 1000 段），要按 nextOffset 续拉。
  const wantAll = RAW || !!GREP;
  const fetchAll = wantAll || ext === '.docx';
  let collected = [];
  let seen = 0;
  let cursor = fetchAll ? 1 : OFFSET;
  let firstPage = null;
  let total = 0;
  let status = 'completed';
  let partialReason = null;

  while (true) {
    const pageLimit = fetchAll ? 1000 : LIMIT;
    const r = callWorker(workerPath, ext === '.docx' ? 'read_docx' : 'read_table', target, {
      offset: cursor,
      limit: pageLimit,
    });
    if (!r.ok) {
      if (firstPage === null) {
        // 第一页就彻底失败 → 整体回退 python
        if (process.env.READ_DOC_DEBUG) console.error('[worker 失败，回退 python] ' + r.reason);
        collected = null;
      } else if (process.env.READ_DOC_DEBUG) {
        console.error('[worker 续拉失败，用已拿到的部分] ' + r.reason);
      }
      break;
    }
    const d = r.data;
    if (firstPage === null) {
      firstPage = d;
      // partial 时 worker 不给 total，只有 blocksObserved。
      // 用 items 数兜底，别让 total=0 触发「空文档」分支。
      total = d.total ?? d.blocksObserved ?? (d.items || []).length;
      status = d.status || 'completed';
    }
    // worker 的 CSV/TSV 输出有预算：单行/单字段过大时会返回 pageComplete=false /
    // truncatedBy=output-budget，并在 items 里静默少行（甚至整行不给）。这种情况
    // 不能当成功读全，必须回退 Python —— Python 分支已放宽 csv.field_size_limit。
    if ((ext === '.csv' || ext === '.tsv') && !partialReason) {
      if (d.pageComplete === false || d.truncatedBy === 'output-budget') {
        partialReason = 'worker 表格输出被截断（truncatedBy=' + (d.truncatedBy || 'unknown') + '）';
        status = 'partial';
      }
    }
    if ((ext === '.csv' || ext === '.tsv') && partialReason) break;
    // 记录 partial 原因（比如遇到嵌套表），输出时要如实说明「没读全」
    if (r.partial && !partialReason) partialReason = r.partialReason;
    const items = d.items || [];
    if (items.length === 0) break;
    collected.push(...items);
    seen += items.length;

    // partial 说明后面可能有解析不了的内容，继续拉也拿不到更多，停
    if (r.partial) break;

    if (!fetchAll) break; // 非 docx 的分页模式只取一页
    if (!d.nextOffset || d.nextOffset <= cursor || seen >= total) break;
    cursor = d.nextOffset;
  }

  if (collected !== null && firstPage !== null) {
    const pageItems = collected;
    const pageNext = fetchAll ? null : firstPage.nextOffset;
    const docxModel = ext === '.docx' ? buildWorkerDocxModel(collected) : null;
    workerUsed = {
      ...firstPage,
      items: pageItems,
      docxModel,
      total: docxModel ? docxModel.total : total,
      status,
      partialReason,
      nextOffset: pageNext,
    };

    // 表格（csv/tsv）worker 报 partial（典型：GBK 等非 UTF-8 → ERR_INVALID_ENCODING）时
    // 改走 python 重读 —— python 分支会做编码探测，避免把非空文件误报成「内容为空」。
    if (partialReason && (ext === '.csv' || ext === '.tsv')) {
      if (process.env.READ_DOC_DEBUG) console.error('[worker 表格 partial（' + partialReason + '），改用 python 重读]');
      workerUsed = null;
    }

    // 互补：worker 遇到嵌套表 / 图片（drawing）这类「正文内容不支持」就放弃（报 partial），
    // 但 python-docx 能读。判据只认 worker 的完整原文 `Unsupported DOCX main-body content: <reason>; ...`，
    // reason 白名单：nested table / drawing（以及其它已知会 partial 的 unsupported 正文）；
    // 不能只匹配 "nested" 二字，否则别的原因里带这个词会误转。
    // worker 遇到嵌套表 / 图片（drawing）等不支持的正文内容会报 partial；
    // python-docx 可以读取这些内容。只按 worker 原文的 reason 白名单匹配。
    const unsupportedBody =
      partialReason && /unsupported docx main-body content:\s*(nested table|drawing)\b/i.test(partialReason);
    if (unsupportedBody && ext === '.docx') {
      if (process.env.READ_DOC_DEBUG) {
        console.error('[worker 报正文内容不支持（' + (partialReason.match(/main-body content:\s*([^;]+)/i) || [])[1].trim() + '），改用 python 重读]');
      }
      workerUsed = null; // 交给 python 分支
    }
  }
}

function renderWorkerDocxModel(model, offset, limit, raw) {
  // 段落序号只算正文段落；表格按「表-行」聚合，整体挂在前面第 k 段所在页。
  const windowEnd = offset + limit - 1;
  const out = [];
  let lastTable = false;
  for (const it of model.items || []) {
    if (it.kind === 'p') {
      if (!(raw || (it.paraNo >= offset && it.paraNo <= windowEnd))) continue;
      if (lastTable) out.push('');
      lastTable = false;
      const text = String(it.text || '');
      const head = '[' + it.paraNo + '] ';
      out.push(head + text.replace(/\r?\n/g, '\n' + ' '.repeat(head.length)));
    } else if (it.kind === 'table') {
      const inWindow = raw
        || (it.afterPara >= offset && it.afterPara <= windowEnd)
        || (it.afterPara === 0 && offset === 1);
      if (!inWindow) continue;
      for (const row of it.rows) {
        out.push('');
        out.push('--- 表格 ' + it.tableNo + ' · 第 ' + row.rowNo + ' 行 ---');
        for (const cell of row.cells) out.push('    列' + cell.cell + ': ' + cell.text);
      }
      lastTable = true;
    }
  }
  const nextOffset = (!raw && offset <= model.npara && windowEnd < model.npara) ? windowEnd + 1 : null;
  return { lines: out, nextOffset };
}

/** 单元格内的换行压成 ⏎，保证「一行一个记录」的输出格式不被撑断（与 --grep 一致）。 */
function flatCell(v) {
  return String(v == null ? '' : v).replace(/\r?\n/g, ' ⏎ ');
}

function renderWorkerTable(d) {
  const out = [];
  if (d.columns && d.columns.length) out.push('列: ' + d.columns.map(flatCell).join(' | '));
  for (const row of d.items || []) {
    out.push(String(row.row).padStart(5) + ' | ' + (row.cells || []).map(flatCell).join(' | '));
  }
  return out;
}

// 用统一后的段落/表格模型生成检索记录；段落号与 Python 回退一致。
function workerDocxRecords(model) {
  const recs = [];
  for (const it of model.items || []) {
    if (it.kind === 'p') {
      recs.push({ label: '[' + it.paraNo + ']', text: it.text });
    } else if (it.kind === 'table') {
      for (const row of it.rows) {
        recs.push({
          label: '表格 ' + it.tableNo + ' 行 ' + row.rowNo,
          text: row.cells.map((c) => String(c.text || '')).join(' | '),
        });
      }
    }
  }
  return recs;
}

/**
 * 表格一行转字符串。
 * 合并单元格去重已在 python 回退的 _dump_table 里按底层 <w:tc> 对象完成：
 * 同一个合并单元格在 row.cells 中会重复出现同一个 _tc，只保留第一个。
 * 这里绝不能按「文字相等」去重——两个相邻的独立单元格可能恰好文字相同。
 * --no-dedup 时 python 分支保留全部原始重复格。
 */
function formatTableRow(cells) {
  return (cells || []).map(flatCell).join(' | ');
}

// 全文检索：命中记录 + 前后各一条上下文。返回是否命中（命中数 0 也算「跑过」）。
function grepRecords(records, kw) {
  const needle = String(kw).toLowerCase();
  const compact = (s) => String(s || '').toLowerCase().replace(/\s+/g, '');
  const compactNeedle = compact(needle);
  const hits = [];
  records.forEach((r, i) => {
    const rawText = String(r.text || '');
    // Display keeps the [OCR] markers, but matching must not see them as document text.
    const text = r.ocr ? rawText.replace(/(^|\n)\[OCR\]\s*/g, '$1') : rawText;
    if (text.toLowerCase().includes(needle)) { hits.push(i); return; }
    // OCR lines may contain inserted spaces (e.g. "TW O"); only OCR-marked records
    // get a whitespace-insensitive fallback so ordinary text matching is unchanged.
    if (r.ocr && compactNeedle && compact(text).includes(compactNeedle)) hits.push(i);
  });
  if (!hits.length) {
    console.log('\n--- 没有命中「' + kw + '」（共查 ' + records.length + ' 条）---');
    return 0;
  }
  console.log('\n--- 命中 ' + hits.length + ' 处（关键词: ' + kw + '）---');
  const shown = new Set();
  hits.forEach((i) => {
    for (let j = Math.max(0, i - 1); j <= Math.min(records.length - 1, i + 1); j++) shown.add(j);
  });
  const sorted = [...shown].sort((a, b) => a - b);
  let prev = -2;
  for (const j of sorted) {
    if (j > prev + 1) console.log('  ...');
    const r = records[j];
    const mark = hits.includes(j) ? '>' : ' ';
    console.log(mark + ' ' + r.label + ' ' + String(r.text || '').replace(/\r?\n/g, ' ⏎ '));
    prev = j;
  }
  return hits.length;
}

// ---------- 找 python（只在 worker 没用上时才需要） ----------
// 不再写死单个路径：先看显式环境变量，再按 DSH 运行时目录推，最后 PATH 兜底。
function buildPythonCandidates() {
  const out = [];
  if (process.env.DSH_PYTHON) out.push(process.env.DSH_PYTHON);
  const pyName = process.platform === 'win32' ? 'python.exe' : 'python';
  if (process.env.DSH_PRIMARY_RUNTIME) {
    out.push(path.join(process.env.DSH_PRIMARY_RUNTIME, 'dependencies', 'python', pyName));
  }
  const dshHome = process.env.DSH_HOME || path.join(os.homedir(), '.dsh');
  out.push(path.join(dshHome, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', pyName));
  out.push('python', 'python3');
  return [...new Set(out.filter(Boolean))];
}
const PY_CANDIDATES = buildPythonCandidates();

// 走文件 fd 而不是 stdio:'pipe'——Windows 沙箱里子进程管道可能报 EPERM。
// stdout 重定向到临时文件；不用的 stderr 指向 nul。
const NUL_DEVICE = process.platform === 'win32' ? '\\\\.\\NUL' : '/dev/null';

function findPython() {
  for (const p of PY_CANDIDATES) {
    try {
      const oFile = path.join(os.tmpdir(), 'read-doc-pyprobe-' + process.pid + '-' + Date.now() + '.txt');
      let oFd = null;
      let eFd = null;
      try {
        oFd = fs.openSync(oFile, 'w');
        eFd = fs.openSync(NUL_DEVICE, 'w');
        const r = spawnSync(p, ['-c', 'print(1)'], { stdio: ['ignore', oFd, eFd], timeout: 15000 });
        try { fs.closeSync(oFd); } catch {} oFd = null;
        try { fs.closeSync(eFd); } catch {} eFd = null;
        if (r.status === 0 && fs.readFileSync(oFile, 'utf8').trim() === '1') return p;
      } finally {
        if (oFd !== null) { try { fs.closeSync(oFd); } catch {} }
        if (eFd !== null) { try { fs.closeSync(eFd); } catch {} }
        try { fs.unlinkSync(oFile); } catch {}
      }
    } catch {
      /* 下一个 */
    }
  }
  return null;
}

let python = null;
if (!workerUsed) {
  python = findPython();
  if (!python) {
    console.error(
      '找不到可用的 python，且 dsh-ops worker 也不可用。\n' +
      '试过这些 python 路径:\n  ' + PY_CANDIDATES.join('\n  ') + '\n' +
      '可以用环境变量 DSH_PYTHON 指定一个。\n' +
      'worker 位置: ' + (workerPath || '(未找到 dsh-ops-worker.exe)')
    );
    process.exit(1);
  }
}

// ---------- python 取文档内容 ----------
// 输出走临时文件而不是管道：Windows 上子进程管道在某些沙箱模式下会 EPERM，
// 落文件更稳。
const tmpOut = path.join(os.tmpdir(), 'read-doc-' + process.pid + '-' + Date.now() + '.json');

const PY_SRC = `
import sys, io, json, traceback, os
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

src = sys.argv[1]
out_path = sys.argv[2]
ext = sys.argv[3]
no_dedup = len(sys.argv) > 4 and sys.argv[4] == "1"
read_mode = sys.argv[5] if len(sys.argv) > 5 else "full"
arg_error = None
try:
    py_offset = int(sys.argv[6]) if len(sys.argv) > 6 else 1
    py_limit = int(sys.argv[7]) if len(sys.argv) > 7 else 200
except Exception as e:
    arg_error = "参数解析失败（--offset / --limit 需要整数）: %s" % e
    py_offset = 1
    py_limit = 200
sheet_name = sys.argv[8] if len(sys.argv) > 8 and sys.argv[8] else None

result = {"ok": False, "kind": None, "total": 0, "items": [], "meta": {}, "error": None}
if arg_error:
    result["error"] = arg_error
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False)
    sys.exit(0)

def _has_nested(tbl):
    """这个表里有没有嵌套表（有的话要提前声明，别假装读全了）。"""
    try:
        for row in tbl.rows:
            for cell in row.cells:
                if getattr(cell, "tables", None):
                    return True
    except Exception:
        pass
    return False

def _dump_table(tbl, depth=0, max_depth=3):
    """
    把表格导成 [[cell文字, ...], ...]。
    嵌套表展开成 '外层文字 [嵌套: a | b]' 这种内联形式，不丢内容。
    depth 限深防止恶意深嵌套打爆递归。
    """
    out = []
    try:
        for row in tbl.rows:
            line = []
            prev_tc = None
            for cell in row.cells:
                # 合并单元格在 row.cells 中会重复返回同一个底层 <w:tc> 对象；
                # 只跳过同一个对象，不能按文字相同去重（相邻独立格可能同文）。
                tc = getattr(cell, "_tc", None)
                if not no_dedup and tc is not None and prev_tc is not None and tc is prev_tc:
                    continue
                if tc is not None:
                    prev_tc = tc
                text = (cell.text or "").strip()
                nested = getattr(cell, "tables", None)
                if nested and depth < max_depth:
                    parts = []
                    for nt in nested:
                        for nrow in _dump_table(nt, depth + 1, max_depth):
                            parts.append(" | ".join(nrow))
                    marker = " [嵌套: " + " ; ".join(parts) + "]"
                    # cell.text 对含嵌套表的单元格只给换行符，用嵌套内容替换
                    text = (text + marker).strip() if text and text != "\\n" else marker.strip()
                elif nested:
                    text = (text + " [嵌套过深，未展开]").strip()
                line.append(text)
            out.append(line)
    except Exception as e:
        out.append(["[表格解析失败: %s]" % type(e).__name__])
    return out


try:
    if ext == ".docx":
        import docx
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        d = docx.Document(src)

        # 关键：按文档原始顺序遍历段落和表格，不要把表格抽到文末。
        # python-docx 1.1+ 的 iter_inner_content() 就按 body 子元素顺序产出。
        items = []       # 每项 {"kind":"p","text":...} 或 {"kind":"table","rows":[[...]]}
        try:
            iterator = d.iter_inner_content()
        except AttributeError:
            iterator = None

        if iterator is not None:
            for blk in iterator:
                if isinstance(blk, Paragraph):
                    items.append({"kind": "p", "text": blk.text})
                elif isinstance(blk, Table):
                    rows = _dump_table(blk)
                    items.append({"kind": "table", "rows": rows, "nested": _has_nested(blk)})
        else:
            # 老版本 python-docx 回退：先段落再表格（会丢顺序，但至少能读）
            for p in d.paragraphs:
                items.append({"kind": "p", "text": p.text})
            for t in d.tables:
                rows = _dump_table(t)
                items.append({"kind": "table", "rows": rows, "nested": _has_nested(t)})

        npara = sum(1 for x in items if x["kind"] == "p")
        ntbl = sum(1 for x in items if x["kind"] == "table")
        result["ok"] = True
        result["kind"] = "docx"
        result["items"] = items
        # total 算段落+表格：只有表格的文档不能报成「空文档」。
        # 段落仍按 npara 编号（paraSeen），表格不进编号，但计入 total 与 blocks。
        result["total"] = npara + ntbl
        result["meta"] = {"tables": ntbl, "blocks": len(items), "paragraphs": npara}

    elif ext == ".pdf":
        def _pdf_pages_pypdf():
            from pypdf import PdfReader
            r = PdfReader(src)
            if getattr(r, "is_encrypted", False):
                try:
                    ok_dec = r.decrypt("")
                except Exception:
                    ok_dec = 0
                if not ok_dec:
                    raise ValueError("PDF 已加密且需要密码，本技能不做解密；请先解密后再读")
            total_pages = len(r.pages)
            pages = []
            if read_mode == "window":
                # 普通分页：只抽取请求窗口内的页，不把整本 PDF 文本序列化进 JSON。
                start = max(0, py_offset - 1)
                end = min(total_pages, start + py_limit)
                for idx in range(start, end):
                    pg = r.pages[idx]
                    try:
                        pages.append(pg.extract_text() or "")
                    except Exception as e:
                        pages.append("[本页提取失败: %s]" % type(e).__name__)
                meta = {"pages": total_pages, "windowed": True, "pageStart": start + 1}
            else:
                # --grep / --raw 仍需要全量文本。
                for pg in r.pages:
                    try:
                        pages.append(pg.extract_text() or "")
                    except Exception as e:
                        pages.append("[本页提取失败: %s]" % type(e).__name__)
                meta = {"pages": total_pages}
            return total_pages, pages, meta

        def _pdf_pages_pdfium():
            import pypdfium2 as pdfium
            doc = pdfium.PdfDocument(src)
            try:
                total_pages = len(doc)
                if read_mode == "window":
                    start = max(0, py_offset - 1)
                    end = min(total_pages, start + py_limit)
                    idxs = range(start, end)
                    meta = {"pages": total_pages, "windowed": True, "pageStart": start + 1}
                else:
                    idxs = range(total_pages)
                    meta = {"pages": total_pages}
                pages = []
                for idx in idxs:
                    try:
                        page = doc[idx]
                        try:
                            tp = page.get_textpage()
                            try:
                                pages.append(tp.get_text_range() or "")
                            finally:
                                tp.close()
                        finally:
                            page.close()
                    except Exception as e:
                        pages.append("[本页提取失败: %s]" % type(e).__name__)
                return total_pages, pages, meta
            finally:
                doc.close()

        # 优先 pypdfium2（PDFium，通常明显更快）；没装或打开/提取失败时自动回退 pypdf。
        # READ_DOC_PDF_ENGINE=pypdf 可强制走 pypdf（测试/排障用）。
        force_pypdf = os.environ.get("READ_DOC_PDF_ENGINE", "").lower() == "pypdf"
        pages = None
        total_pages = None
        pdf_meta = {}
        pdf_engine = "pypdf"
        if not force_pypdf:
            try:
                total_pages, pages, pdf_meta = _pdf_pages_pdfium()
                pdf_engine = "pypdfium2"
            except Exception:
                pages = None
        if pages is None:
            total_pages, pages, pdf_meta = _pdf_pages_pypdf()
            pdf_engine = "pypdf"
        pdf_meta["engine"] = pdf_engine
        result["meta"] = pdf_meta
        result["ok"] = True
        result["kind"] = "pdf"
        result["items"] = pages
        result["total"] = total_pages

    elif ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(src, data_only=True, read_only=True)
        sheet_names = list(wb.sheetnames)
        if sheet_name is not None:
            if sheet_name not in sheet_names:
                wb.close()
                raise ValueError("找不到工作表: %s（可用工作表: %s）" % (sheet_name, "、".join(sheet_names)))
            sheet_names = [sheet_name]
        if read_mode == "window":
            # 普通分页：只保留窗口内的行到 JSON；其余行只计数，不再全部转字符串/序列化。
            start_row = max(1, py_offset)
            end_row = start_row + py_limit - 1
            info = []
            selected = []
            total = 0
            for name in sheet_names:
                ws = wb[name]
                count = 0
                rows = []
                first_row = None
                for row in ws.iter_rows(values_only=True):
                    count += 1
                    total += 1
                    if start_row <= total <= end_row:
                        if first_row is None:
                            first_row = total
                        rows.append(["" if v is None else str(v) for v in row])
                info.append([name, count])
                if rows:
                    selected.append([name, first_row, rows])
            wb.close()
            result["ok"] = True
            result["kind"] = "xlsx"
            result["items"] = []
            result["total"] = total
            result["meta"] = {
                "sheets": [x[0] for x in info],
                "sheetInfo": info,
                "sheetRows": selected,
                "windowed": True,
                "sheet": sheet_name,
            }
        else:
            # --grep / --raw 需要全部行文本。
            sheets = {}
            total = 0
            for name in sheet_names:
                ws = wb[name]
                rows = []
                for row in ws.iter_rows(values_only=True):
                    rows.append(["" if v is None else str(v) for v in row])
                    total += 1
                sheets[name] = rows
            wb.close()
            result["ok"] = True
            result["kind"] = "xlsx"
            result["items"] = []
            result["total"] = total
            result["meta"] = {"sheets": list(sheets.keys()), "sheetData": sheets, "sheet": sheet_name}

    elif ext in (".csv", ".tsv"):
        # worker 不可用 / 失败时的回退：标准库 csv。
        # 编码按顺序探测：UTF-8（含 BOM）→ 带 BOM 的 UTF-16 → GB18030（覆盖 GBK/GB2312）；
        # 都不行再按 UTF-8 替换非法字节并带 ⚠️ 警告，不让乱码静默混过去。
        import csv
        delim = "\t" if ext == ".tsv" else ","
        raw = open(src, "rb").read()
        text = None
        enc_used = None
        enc_warn = None
        for enc in ("utf-8-sig", "utf-16", "gb18030"):
            if enc == "utf-16" and raw[:2] not in (bytes([255, 254]), bytes([254, 255])):
                continue
            try:
                text = raw.decode(enc)
                enc_used = enc
                break
            except Exception:
                pass
        if text is None:
            text = raw.decode("utf-8-sig", errors="replace")
            enc_used = "utf-8(replace)"
            enc_warn = "文件编码既不是 UTF-8/UTF-16 也不是 GB18030，已按 UTF-8 替换非法字节（内容可能有乱码）"
        # csv 默认字段上限 131072；长文本字段会抛 field larger than field limit。
        # 放宽到 Python 允许的最大值（Windows 的 C long 上限 2^31-1）。
        try:
            csv.field_size_limit(min(sys.maxsize, 2147483647))
        except Exception:
            pass
        rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
        header = rows[0] if rows else []
        body = rows[1:]
        result["ok"] = True
        result["kind"] = "csv"
        result["items"] = body
        result["total"] = len(body) + (1 if header else 0)
        result["meta"] = {"columns": header, "header": 1 if header else 0, "rows": body, "encoding": enc_used, "encodingWarning": enc_warn}

    else:
        result["error"] = "未实现的类型: " + ext

except ModuleNotFoundError as e:
    result["error"] = "缺少 python 库: %s（需要 pip install %s）" % (e.name, e.name)
except Exception as e:
    result["error"] = "%s: %s" % (type(e).__name__, e)
    result["trace"] = traceback.format_exc()

with open(out_path, "w", encoding="utf-8") as f:
    json.dump(result, f, ensure_ascii=False)
`;

// ---------- worker 成功：直接输出，不进 python ----------
if (workerUsed) {
  const d = workerUsed;
  console.log('[read-doc] ' + path.basename(target) + '  (native: dsh-ops worker)');

  if (ext === '.docx') {
    const model = d.docxModel || buildWorkerDocxModel(d.items || []);
    // 空文档要单独说，不能落到「offset 超出范围」那句里 —— 那是两回事
    if (!model.total || model.total === 0) {
      console.log('文档可读，但内容为空（共 0 个段落）。这不是读取失败。');
      process.exit(0);
    }
    console.log(
      '类型: docx   段落 ' + model.npara + ' + 表格 ' + model.ntbl + ' = ' + model.total + ' 块   大小: ' + stat.size + ' B'
    );
    if (d.status === 'partial') {
      console.log('\n⚠️ 没读全：' + (d.partialReason || '部分内容无法解析'));
      console.log('   已读到的内容在下面，缺失部分请换工具或人工核对。');
    }
    if (GREP) {
      grepRecords(workerDocxRecords(model), GREP);
      process.exit(0);
    }
    console.log('');
    const view = renderWorkerDocxModel(model, OFFSET, LIMIT, RAW);
    view.lines.forEach((l) => console.log(l));
    if (!RAW) {
      if (model.npara === 0) {
        if (OFFSET > 1) {
          console.log('\n--offset ' + OFFSET + ' 超出范围：本文件没有段落（只有 ' + model.ntbl + ' 个表格），--offset 从 1 开始。');
        }
      } else if (OFFSET > model.npara) {
        console.log('\n--offset ' + OFFSET + ' 超出范围：本文件只有 ' + model.npara + ' 段，--offset 从 1 开始。');
      } else if (view.nextOffset) {
        console.log('\n--- 还有 ' + (model.npara - view.nextOffset + 1) + ' 段没显示，接着读用 --offset ' + view.nextOffset + ' ---');
      }
    }
  } else {
    const hasHeaderCols = d.columns && d.columns.length;
    console.log(
      '类型: ' + d.format + '   共 ' + d.total + ' 行数据' + (hasHeaderCols ? '（另有表头）' : '') + '   大小: ' + stat.size + ' B'
    );
    if (GREP) {
      const recs = (d.items || []).map((row) => ({ label: String(row.row).padStart(5), text: (row.cells || []).map(flatCell).join(' | ') }));
      if (d.columns && d.columns.length) recs.unshift({ label: '列', text: d.columns.map(flatCell).join(' | ') });
      grepRecords(recs, GREP);
      process.exit(0);
    }
    console.log('');
    if (d.total === 0) {
      if (hasHeaderCols) renderWorkerTable(d).forEach((l) => console.log(l));
      console.log('\n文档可读，但内容为空（共 0 行数据）。这不是读取失败。');
      process.exit(0);
    }
    if (!RAW && OFFSET > d.total) {
      console.log('\n--offset ' + OFFSET + ' 超出范围：本文件只有 ' + d.total + ' 行数据，--offset 从 1 开始。');
      process.exit(0);
    }
    renderWorkerTable(d).forEach((l) => console.log(l));
    if (!RAW && d.nextOffset && d.nextOffset <= d.total) {
      console.log('\n--- 还有 ' + (d.total - d.nextOffset + 1) + ' 行没显示，接着读用 --offset ' + d.nextOffset + ' ---');
    }
  }
  process.exit(0);
}

const pyFile = path.join(os.tmpdir(), 'read-doc-' + process.pid + '-' + Date.now() + '.py');
fs.writeFileSync(pyFile, PY_SRC, 'utf8');

// 走文件 fd 而不是 stdio:'pipe'（Windows 沙箱里管道会 EPERM）。
// pyFile 已经落盘；目标文件由 python 读；stdout/stderr 各重定向到临时文件，错了好照抄。
const pyErrFile = path.join(os.tmpdir(), 'read-doc-' + process.pid + '-' + Date.now() + '.err');
let pyRun = null;
let pyStdoutFile = path.join(os.tmpdir(), 'read-doc-' + process.pid + '-' + Date.now() + '.out');
{
  let iFd = null, oFd = null, eFd = null;
  try {
    iFd = fs.openSync(pyFile, 'r');
    oFd = fs.openSync(pyStdoutFile, 'w');
    eFd = fs.openSync(pyErrFile, 'w');
    pyRun = spawnSync(python, [pyFile, target, tmpOut, ext, NO_DEDUP ? '1' : '0', (GREP ? 'grep' : (RAW ? 'raw' : 'window')), String(OFFSET), String(LIMIT), SHEET || ''], { stdio: [iFd, oFd, eFd], timeout: 180000 });
  } catch (e) {
    pyRun = e;
  } finally {
    for (const fd of [iFd, oFd, eFd]) { if (fd !== null && fd !== undefined) { try { fs.closeSync(fd); } catch {} } }
  }
}
const pyStdout = fs.existsSync(pyStdoutFile) ? fs.readFileSync(pyStdoutFile, 'utf8') : '';
const pyStderr = fs.existsSync(pyErrFile) ? fs.readFileSync(pyErrFile, 'utf8') : '';

// 清理脚本本体 + 输出中转
for (const f of [pyFile, pyStdoutFile, pyErrFile]) { try { fs.unlinkSync(f); } catch {} }

if (pyRun instanceof Error || !pyRun) {
  console.error('调用 python 失败: ' + (pyRun ? pyRun.message : '(未知)'));
  try { fs.unlinkSync(tmpOut); } catch {}
  process.exit(1);
}

// python 直接崩掉（语法错、段错误、被超时杀）时结果文件不会有，
// 而 stderr 里才有真话。必须把它亮出来，不能静默退出。
if (pyRun.status !== 0 && !fs.existsSync(tmpOut)) {
  console.error(
    'python 退出码 ' + pyRun.status + '，没有产出结果。\n' +
    'stderr:\n' + (pyStderr || '(空)') + '\n' +
    (pyRun.signal ? 'signal: ' + pyRun.signal + '\n' : '') +
    (pyRun.status === null ? '（很可能是超时被终止）' : '')
  );
  process.exit(1);
}

if (!fs.existsSync(tmpOut)) {
  console.error(
    'python 没有产出结果文件（退出码 ' + pyRun.status + '）。\n' +
    'stderr:\n' + (pyStderr || '(空)')
  );
  process.exit(1);
}

let data;
try {
  data = JSON.parse(fs.readFileSync(tmpOut, 'utf8'));
} catch (e) {
  console.error('结果文件解析失败: ' + e.message);
  process.exit(1);
} finally {
  try { fs.unlinkSync(tmpOut); } catch {}
}

// ---------- 输出 ----------
if (!data.ok) {
  // 「读不出来」必须和「内容为空」分开报，绝不静默返回空
  console.error('读取失败: ' + (data.error || '(未知原因)'));
  if (data.trace) console.error(data.trace);
  process.exit(1);
}

if (OCR && data.kind === 'pdf') applyOcrToPdfPages(target, data);

const total = data.total;
if (total === 0) {
  // 读成功但真的是空文档 —— 和上一条区分开
  console.log('[read-doc] ' + path.basename(target) + '  (' + data.kind + ')');
  console.log('文档可读，但内容为空（共 0 个段落/页/行）。这不是读取失败。');
  process.exit(0);
}

console.log('[read-doc] ' + path.basename(target));
{
  const meta = data.meta || {};
  let label = '总' + unitOf(data.kind) + ': ' + total;
  if (data.kind === 'docx') {
    // total = 段落 + 表格，分开说清楚，免得「只有表格」时看起来像空文档
    label = '段落 ' + (meta.paragraphs || 0) + ' + 表格 ' + (meta.tables || 0) + ' = ' + total + ' 块';
  }
  console.log('类型: ' + data.kind + '   ' + label + '   大小: ' + stat.size + ' B');
  if (data.kind === 'csv' && meta.encoding && meta.encoding !== 'utf-8-sig') {
    console.log('编码: ' + meta.encoding);
  }
  if (data.kind === 'csv' && meta.encodingWarning) {
    console.log('\n⚠️ ' + meta.encodingWarning);
  }
  if (data.kind === 'pdf' && meta.ocrRequested) {
    if (meta.ocrAttempted) {
      console.log('OCR: ' + (meta.ocrEngine || 'windows-ocr') + '（' + (meta.ocrLanguage || '?') + '），识别页: ' + (meta.ocrPages || []).join('、') + '；[OCR] 行是 OCR 文本，可能有识别错误。');
    } else if (!(data.items || []).length) {
      console.log('OCR: 当前窗口没有可检查的页（可能 --offset 超出范围），未调用 OCR。');
    } else {
      console.log('OCR: 所有已读页已有可提取文字，未调用 OCR。');
    }
  }
  if (data.kind === 'pdf') {
    const pages = data.items || [];
    const pageStart = Number(meta.pageStart) || 1;
    const empty = [];
    pages.forEach((p, i) => { if (!String(p || '').trim()) empty.push(pageStart + i); });
    if (empty.length) {
      const partial = !!meta.windowed && pages.length < total;
      if (meta.ocrAttempted) {
        console.log('\n⚠️ ' + (partial ? ('已读的 ' + pages.length + ' 页中有 ') : '有 ') + empty.length + ' 页在 OCR 后仍没有识别到文字（第 ' + empty.slice(0, 20).join('、') + (empty.length > 20 ? ' 等' : '') + ' 页）——可能是空白页、低质量扫描或 OCR 语言不匹配，请人工查看或先预处理。');
      } else {
        console.log('\n⚠️ ' + (partial ? ('已读的 ' + pages.length + ' 页中有 ') : '有 ') + empty.length + ' 页没有可提取文字（第 ' + empty.slice(0, 20).join('、') + (empty.length > 20 ? ' 等' : '') + ' 页）——可能是扫描件/纯图片或空白页，需要 OCR 或人工查看。');
        if (empty.length === pages.length) {
          console.log(partial
            ? '   所读页没有任何可提取文字——疑似扫描页/纯图片或空白页；本技能不做 OCR，若是扫描件请改用 OCR 流程或先预处理后再读。'
            : '   整份 PDF 没有可提取文字——疑似扫描件/纯图片 PDF；本技能不做 OCR，请改用 OCR 流程或先预处理后再读。');
        }
      }
    }
  }
}

if (GREP) {
  // python 回退路径的全文检索：把 items 归一成 [{label,text}] 再复用 grepRecords
  const items = data.items || [];
  let recs = [];
  if (data.kind === 'docx') {
    let paraSeen = 0, tblSeen = 0;
    for (const it of items) {
      if (it.kind === 'p') {
        paraSeen++;
        recs.push({ label: '[' + paraSeen + ']', text: String(it.text || '') });
      } else if (it.kind === 'table') {
        tblSeen++;
        (it.rows || []).forEach((r, i) => {
          recs.push({ label: '表格 ' + tblSeen + ' 行 ' + (i + 1), text: formatTableRow(r) });
        });
      }
    }
  } else if (data.kind === 'pdf') {
    const ocrMode = !!(data.meta && data.meta.ocrAttempted);
    recs = items.map((t, i) => ({ label: '[第' + (i + 1) + '页]', text: String(t || ''), ocr: ocrMode && String(t || '').includes('[OCR]') }));
  } else if (data.kind === 'xlsx') {
    const sheets = data.meta.sheetData || {};
    for (const [name, rows] of Object.entries(sheets)) {
      rows.forEach((r, i) => recs.push({ label: '[' + name + ' 行' + (i + 1) + ']', text: r.map(flatCell).join(' | ') }));
    }
  } else if (data.kind === 'csv') {
    const meta = data.meta || {};
    const rows = meta.rows || [];
    if ((meta.columns || []).length) recs.push({ label: '列', text: meta.columns.map(flatCell).join(' | ') });
    rows.forEach((r, i) => recs.push({ label: '[' + (i + 1) + ']', text: r.map(flatCell).join(' | ') }));
  }
  grepRecords(recs, GREP);
  process.exit(0);
}

if (data.kind === 'xlsx') {
  const xm = data.meta || {};
  if (xm.windowed && Array.isArray(xm.sheetInfo)) {
    // Python 已按 offset/limit 只序列化窗口内行；这里只按原格式输出。
    const selected = new Map((xm.sheetRows || []).map(([name, firstRow, rows]) => [name, { firstRow, rows }]));
    const startRow = OFFSET;
    let budget = LIMIT;
    let emitted = 0;
    for (const [name, count] of xm.sheetInfo) {
      console.log('\n===== 工作表: ' + name + ' (' + count + ' 行) =====');
      const sel = selected.get(name);
      if (sel) {
        sel.rows.forEach((r, i) => {
          console.log(String(sel.firstRow + i).padStart(5) + ' | ' + r.map(flatCell).join(' | '));
        });
        emitted += sel.rows.length;
        budget -= sel.rows.length;
      }
      if (budget <= 0) break;
    }
    if (startRow > total) {
      console.log('\n--offset ' + OFFSET + ' 超出范围：本文件只有 ' + total + ' 行，--offset 从 1 开始。');
    } else if (startRow - 1 + emitted < total) {
      console.log('\n--- 还有 ' + (total - (startRow - 1 + emitted)) + ' 行没显示，接着读用 --offset ' + (startRow + emitted) + ' ---');
    }
  } else {
    const sheets = xm.sheetData || {};
    // --offset / --limit 是跨工作表的全局行号 / 预算（1 起始）；--raw 忽略 --offset。
    const startRow = RAW ? 1 : OFFSET;
    let budget = RAW ? Infinity : LIMIT;
    let nextRow = 1;               // 当前工作表第一行对应的全局行号（永远从 1 起算）
    let emitted = 0;               // 本次已输出行数
    let skip = startRow - 1;       // 还要跳过多少行
    for (const [name, rows] of Object.entries(sheets)) {
      console.log('\n===== 工作表: ' + name + ' (' + rows.length + ' 行) =====');
      const sheetFirstRow = nextRow;
      let localStart = 0;
      if (skip > 0) {
        localStart = Math.min(skip, rows.length);
        skip -= localStart;
      }
      const avail = Math.max(0, Math.min(rows.length - localStart, budget));
      const slice = rows.slice(localStart, localStart + avail);
      slice.forEach((r, i) => {
        console.log(String(sheetFirstRow + localStart + i).padStart(5) + ' | ' + r.map(flatCell).join(' | '));
      });
      emitted += slice.length;
      budget -= slice.length;
      nextRow += rows.length;
      if (!RAW && budget <= 0) break;
    }
    if (!RAW) {
      if (startRow > total) {
        console.log('\n--offset ' + OFFSET + ' 超出范围：本文件只有 ' + total + ' 行，--offset 从 1 开始。');
      } else if (startRow - 1 + emitted < total) {
        console.log('\n--- 还有 ' + (total - (startRow - 1 + emitted)) + ' 行没显示，接着读用 --offset ' + (startRow + emitted) + ' ---');
      }
    }
  }
} else if (data.kind === 'csv') {
  // python 回退的 csv/tsv：表头 + 数据行；--raw 忽略 --offset。
  const meta = data.meta || {};
  const cols = meta.columns || [];
  if (cols.length) console.log('\n列: ' + cols.map(flatCell).join(' | '));
  const rows = meta.rows || [];
  const start = RAW ? 0 : OFFSET - 1;
  const slice = RAW ? rows : rows.slice(start, start + LIMIT);
  console.log('');
  slice.forEach((r, i) => {
    console.log(String(start + i + 1).padStart(5) + ' | ' + r.map(flatCell).join(' | '));
  });
  if (!RAW) {
    const endIdx = start + slice.length;
    if (rows.length === 0) {
      console.log('\n文档可读，但内容为空（共 0 行数据' + (cols.length ? '，另有表头' : '') + '）。这不是读取失败。');
    } else if (slice.length === 0) {
      console.log('\n--offset ' + OFFSET + ' 超出范围：本文件只有 ' + rows.length + ' 行数据，--offset 从 1 开始。');
    } else if (endIdx < rows.length) {
      console.log('\n--- 还有 ' + (rows.length - endIdx) + ' 行没显示，接着读用 --offset ' + (endIdx + 1) + ' ---');
    }
  }
} else {
  const meta = data.meta || {};
  const items = data.items || [];
  // 段落按出现顺序编号 [N]；分页窗口按段落号。表格不占段落号，
  // 它归到「前面第 k 段」那一页（开头的表格归第一页；末尾的表格归最后一个段落那页），
  // 保证继续阅读时不重不漏。
  const isBlock = data.kind === 'docx';
  const windowEnd = OFFSET + LIMIT - 1;
  let paraSeen = 0;
  let tblSeen = 0;
  const out = [];
  for (const it of items) {
    if (isBlock) {
      if (it.kind === 'p') {
        paraSeen++;
        if (RAW || (paraSeen >= OFFSET && paraSeen <= windowEnd)) {
          const head = '[' + paraSeen + '] ';
          out.push(head + indentContinuation(it.text, ' '.repeat(head.length)));
        }
      } else if (it.kind === 'table') {
        tblSeen++;
        const inWindow = RAW
          || (paraSeen >= OFFSET && paraSeen <= windowEnd)
          || (paraSeen === 0 && OFFSET === 1);
        if (inWindow) {
          out.push('\n--- 表格 ' + tblSeen + ' (' + it.rows.length + ' 行) ---');
          it.rows.forEach((r) => out.push('  ' + formatTableRow(r)));
          out.push('');
        }
      }
    } else {
      out.push(it);
    }
  }

/**
 * 续行缩进：段落内含换行（docx 的 <w:br/>）时，后续行前面补空格，
 * 避免一条记录跨两行把编号撑乱、按行搜索时错位。
 */
function indentContinuation(text, prefix) {
  return String(text).replace(/\r?\n/g, '\n' + prefix);
}

  if (!isBlock) {
    // PDF 在普通分页下由 Python 侧窗口化返回 items；--raw/--grep 仍是全量，沿用 JS 切片/全量。
    const windowedPdf = data.kind === 'pdf' && !!meta.windowed;
    let slice, base;
    if (windowedPdf) {
      slice = items;
      base = Number(meta.pageStart) || OFFSET;
    } else {
      slice = RAW ? items : items.slice(OFFSET - 1, OFFSET - 1 + LIMIT);
      base = RAW ? 1 : OFFSET;
    }
    out.length = 0;
    slice.forEach((text, i) => {
      const n = base + i;
      const head = '[' + n + '] ';
      out.push(head + indentContinuation(text, ' '.repeat(head.length)));
    });
  }

  console.log('');
  out.forEach((l) => console.log(l));

  if (!RAW) {
    if (isBlock) {
      const npara = items.reduce((a, it) => a + (it.kind === 'p' ? 1 : 0), 0);
      const ntbl = items.length - npara;
      if (npara === 0) {
        if (OFFSET > 1) {
          console.log('\n--offset ' + OFFSET + ' 超出范围：本文件没有段落（只有 ' + ntbl + ' 个表格），--offset 从 1 开始。');
        }
      } else if (OFFSET > npara) {
        console.log('\n--offset ' + OFFSET + ' 超出范围：本文件只有 ' + npara + ' 段，--offset 从 1 开始。');
      } else if (windowEnd < npara) {
        console.log('\n--- 还有 ' + (npara - windowEnd) + ' 段没显示，接着读用 --offset ' + (windowEnd + 1) + ' ---');
      }
    } else {
      const sliceLen = Math.min(LIMIT, Math.max(0, total - (OFFSET - 1)));
      const shownTo = OFFSET - 1 + sliceLen;
      if (sliceLen === 0) {
        console.log('\n--offset ' + OFFSET + ' 超出范围：本文件只有 ' + total + ' ' + unitOf(data.kind) + '，--offset 从 1 开始。');
      } else if (shownTo < total) {
        console.log('\n--- 还有 ' + (total - shownTo) + ' 个没显示，接着读用 --offset ' + (shownTo + 1) + ' ---');
      }
    }
  }
}

function unitOf(kind) {
  return kind === 'pdf' ? '页' : kind === 'xlsx' || kind === 'csv' ? '行' : '段';
}
