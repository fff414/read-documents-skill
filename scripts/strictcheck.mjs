#!/usr/bin/env node
/**
 * strictcheck.mjs —— read-documents 技能的对抗性回归自检
 *
 * Complementary to selfcheck.mjs: selfcheck covers normal paths; strictcheck covers
 * adversarial edges — bad inputs, pagination invariants, encodings, strict argument validation.
 *
 * 全部样本由本脚本自己生成到系统临时目录（需要 python + python-docx +
 * openpyxl + pypdf），跑完即删，不碰用户文件。
 *
 * 用法: node scripts/strictcheck.mjs
 * 退出码 0 = 全部通过；1 = 有失败项。
 */
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const SKILL_DIR = path.dirname(HERE);
const READ = path.join(HERE, 'read-doc.mjs');
const WORKER_DOC = path.join(HERE, 'worker-doc.mjs');
const WORKER_EXE = path.join(HERE, 'bin', process.platform === 'win32' ? 'dsh-ops-worker.exe' : 'dsh-ops-worker');
const NODE = process.execPath;

let pass = 0, fail = 0;
const fails = [];
function check(name, ok, detail) {
  if (ok) { pass++; console.log('  ✅ ' + name); }
  else {
    fail++;
    const d = detail !== undefined ? ' — ' + String(detail).replace(/\s+/g, ' ').slice(0, 300) : '';
    fails.push(name + d);
    console.log('  ❌ ' + name + d);
  }
}

let seq = 0;
function spawnFd(cmd, args, env, timeout = 180000) {
  const stamp = process.pid + '-' + Date.now() + '-' + (seq++);
  const o = path.join(os.tmpdir(), 'rd-sc-out-' + stamp + '.txt');
  const e = path.join(os.tmpdir(), 'rd-sc-err-' + stamp + '.txt');
  let ofd = null, efd = null;
  try {
    ofd = fs.openSync(o, 'w');
    efd = fs.openSync(e, 'w');
    const r = spawnSync(cmd, args, { stdio: ['ignore', ofd, efd], timeout, env: env ? { ...process.env, ...env } : process.env });
    try { fs.closeSync(ofd); } catch {} ofd = null;
    try { fs.closeSync(efd); } catch {} efd = null;
    return {
      status: r.status,
      out: fs.existsSync(o) ? fs.readFileSync(o, 'utf8') : '',
      err: fs.existsSync(e) ? fs.readFileSync(e, 'utf8') : '',
    };
  } finally {
    if (ofd !== null) { try { fs.closeSync(ofd); } catch {} }
    if (efd !== null) { try { fs.closeSync(efd); } catch {} }
    try { fs.unlinkSync(o); } catch {}
    try { fs.unlinkSync(e); } catch {}
  }
}

// 与 read-doc.mjs 相同的 python 探测顺序，并验证三个库都在
function findPython() {
  const out = [];
  if (process.env.DSH_PYTHON) out.push(process.env.DSH_PYTHON);
  const pyName = process.platform === 'win32' ? 'python.exe' : 'python';
  if (process.env.DSH_PRIMARY_RUNTIME) out.push(path.join(process.env.DSH_PRIMARY_RUNTIME, 'dependencies', 'python', pyName));
  const dshHome = process.env.DSH_HOME || path.join(os.homedir(), '.dsh');
  out.push(path.join(dshHome, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', pyName));
  out.push('python', 'python3');
  for (const p of [...new Set(out.filter(Boolean))]) {
    const r = spawnFd(p, ['-c', 'import docx, openpyxl, pypdf, PIL'], undefined, 20000);
    if (r.status === 0) return p;
  }
  return null;
}

const TMP = path.join(os.tmpdir(), 'read-doc-strict-' + process.pid + '-' + Date.now());
const FX = path.join(TMP, 'fx');
let python = null;
let fatal = null;

try {
  python = findPython();
  if (!python) throw new Error('找不到带 python-docx / openpyxl / pypdf / Pillow 的 python，无法生成样本；请先 pip install -r requirements-dev.txt 或检查 python');
  fs.mkdirSync(FX, { recursive: true });

  // ---- 自造样本（写进临时 .py 再跑，避免命令行转义和长度限制）----
  const GEN_PY = `
import os, sys, struct, zlib, shutil, csv
from datetime import date
from docx import Document
from docx.shared import Inches
import openpyxl
from pypdf import PdfWriter

OUT = sys.argv[1]
os.makedirs(OUT, exist_ok=True)
def P(n): return os.path.join(OUT, n)
NL = chr(10)

Document().save(P('empty.docx'))

d = Document()
for i in range(1, 4):
    d.add_paragraph('P%02d' % i)
t = d.add_table(rows=2, cols=2)
t.cell(0, 0).text = 'T00'; t.cell(0, 1).text = 'T01'
t.cell(1, 0).text = 'T10'; t.cell(1, 1).text = 'T11'
for i in range(4, 8):
    d.add_paragraph('P%02d' % i)
d.save(P('table_doc.docx'))

d = Document()
t = d.add_table(rows=1, cols=2)
t.cell(0, 0).text = 'ONLYA'; t.cell(0, 1).text = 'ONLYB'
d.save(P('table_only.docx'))

d = Document()
d.add_paragraph('开头AAA')
t = d.add_table(rows=2, cols=2)
t.cell(0, 0).text = '外层A1'; t.cell(0, 1).text = '外层A2'; t.cell(1, 0).text = '外层B1'
nt = t.cell(1, 1).add_table(rows=1, cols=2)
nt.cell(0, 0).text = '内层X'; nt.cell(0, 1).text = '内层Y'
d.add_paragraph('结尾BBB')
d.save(P('nested.docx'))

d = Document()
d.add_paragraph('去重测试文档')
t = d.add_table(rows=2, cols=3)
a = t.cell(0, 0).merge(t.cell(0, 2)); a.text = '合并标题内容'
t.cell(1, 0).text = 'a'; t.cell(1, 1).text = 'b'; t.cell(1, 2).text = 'c'
nt = t.cell(1, 0).add_table(rows=1, cols=1)
nt.cell(0, 0).text = '嵌套触发'
d.save(P('merged_nested.docx'))

d = Document()
d.add_paragraph('同文独立格与合并格')
t = d.add_table(rows=3, cols=4)
t.cell(0, 0).text = '独立格1'; t.cell(0, 1).text = '独立格1'; t.cell(0, 2).text = '其他'; t.cell(0, 3).text = '独立格1'
a = t.cell(1, 0).merge(t.cell(1, 1)); a.text = '合并同文'
t.cell(1, 2).text = '合并同文'; t.cell(1, 3).text = '尾'
nt = t.cell(2, 0).add_table(rows=1, cols=2)
nt.cell(0, 0).text = '嵌套A'; nt.cell(0, 1).text = '嵌套B'
t.cell(2, 1).text = 'X'; t.cell(2, 2).text = 'Y'; t.cell(2, 3).text = 'Z'
d.save(P('dup_cells_nested.docx'))

def tiny_png(pth):
    sig = bytes([137, 80, 78, 71, 13, 10, 26, 10])
    def chunk(tag, data):
        return struct.pack('>I', len(data)) + tag + data + struct.pack('>I', zlib.crc32(tag + data) & 0xffffffff)
    ihdr = struct.pack('>IIBBBBB', 1, 1, 8, 2, 0, 0, 0)
    open(pth, 'wb').write(sig + chunk(b'IHDR', ihdr) + chunk(b'IDAT', zlib.compress(bytes([0, 255, 0, 0]))) + chunk(b'IEND', b''))

png = P('_tiny.png'); tiny_png(png)
d = Document()
d.add_paragraph('图之前段落')
d.add_picture(png, width=Inches(1))
d.add_paragraph('图之后ZZZ')
d.save(P('drawing.docx'))

d = Document()
for i in range(1, 1206):
    d.add_paragraph('L%04d' % i)
d.save(P('long.docx'))

d = Document(); d.add_paragraph('空格路径内容 OK'); d.save(P('测试 空格 文件.docx'))
d = Document(); d.add_paragraph('特殊文件名内容'); d.save(P('测试 (1) [x] & 名字.docx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '杂项'
ws.merge_cells('A1:C1'); ws['A1'] = '合并标题'
ws['A2'] = '项目'; ws['B2'] = '日期'; ws['C2'] = '数值'
ws['A3'] = '甲'; ws['B3'] = date(2026, 12, 17); ws['C3'] = 12345.6789
ws['A4'] = '乙'; ws['B4'] = '=1+1'; ws['C4'] = 0.5
wb.save(P('edge.xlsx'))

w = PdfWriter(); w.add_blank_page(width=200, height=200); w.add_blank_page(width=200, height=200)
with open(P('blank.pdf'), 'wb') as f: w.write(f)
w = PdfWriter()
with open(P('empty0.pdf'), 'wb') as f: w.write(f)
w = PdfWriter(); w.add_blank_page(width=100, height=100); w.encrypt('secret123')
with open(P('encrypted.pdf'), 'wb') as f: w.write(f)

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '表一'
ws.append(['名称', '值']); ws.append(['苹果', 1]); ws.append(['香蕉', 2]); ws.append(['樱桃', 3])
ws2 = wb.create_sheet('表二')
ws2.append(['项目', '备注']); ws2.append(['项目A', 'ALPHA']); ws2.append(['项目B', '无']); ws2.append(['项目C', 'end'])
wb.save(P('sample.xlsx'))
shutil.copyfile(P('sample.xlsx'), P('sample.xlsm'))
openpyxl.Workbook().save(P('empty.xlsx'))

wb = openpyxl.Workbook(); wb.active.title = '空表'
ws2 = wb.create_sheet('数据表')
ws2.append(['列A', '列B'])
for i in range(1, 6):
    ws2.append(['r%d' % i, i * 10])
wb.save(P('emptyfirst.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '汇总'
ws.append(['项目', '值']); ws.append(['甲', 1]); ws.append(['乙', 2])
ws2 = wb.create_sheet('明细 表')
ws2.append(['编号', '备注']); ws2.append(['A1', 'ALPHA']); ws2.append(['A2', 'beta'])
wb.save(P('sheets.xlsx'))

try:
    from PIL import Image, ImageDraw, ImageFont
    im = Image.new('RGB', (1100, 380), 'white')
    dr = ImageDraw.Draw(im)
    font = ImageFont.truetype('C:/Windows/Fonts/arial.ttf', 72)
    dr.text((60, 120), 'OCR HELLO 2026', fill='black', font=font)
    im.save(P('scan_ocr.pdf'), 'PDF', resolution=150.0)
    im2 = Image.new('RGB', (1100, 380), 'white')
    ImageDraw.Draw(im2).text((60, 120), 'HELLO WORLD', fill='black', font=font)
    im2.save(P('hello_ocr.pdf'), 'PDF', resolution=150.0)
except Exception as e:
    print('GEN_PY scan_ocr fixture failed: ' + str(e), file=sys.stderr)

open(P('sample.csv'), 'w', encoding='utf-8-sig', newline='').write(NL.join(['姓名,备注', '张三,"含逗号,内容"', '李四,kwALPHA']) + NL)
open(P('sample.tsv'), 'w', encoding='utf-8', newline='').write(NL.join(['a' + chr(9) + 'b', '1' + chr(9) + 'x', '2' + chr(9) + 'kwALPHA']) + NL)
open(P('empty.csv'), 'w', encoding='utf-8').write('')
open(P('header_only.csv'), 'w', encoding='utf-8').write('列A,列B' + NL)
open(P('multiline.csv'), 'w', encoding='utf-8', newline='').write('标题,说明' + NL + '第一行,"a' + NL + 'b"' + NL + '第二行,x' + NL)
open(P('mix.csv'), 'w', encoding='utf-8').write(NL.join(['Key,Val', 'Alpha,one', 'BETA,two', 'last,KwALPHA']) + NL)
open(P('gbk.csv'), 'wb').write(('姓名,备注' + NL + '张三,你好' + NL + '李四,再见' + NL).encode('gbk'))
long_field = 'LONGSTART' + ('A' * 140000) + 'LONGEND'
open(P('gbk_long.csv'), 'wb').write(('列A,列B' + NL + '短,值' + NL + long_field + ',尾' + NL).encode('gbk'))
utf8_long = 'U8START' + ('A' * 140000) + 'U8END'
open(P('utf8_long.csv'), 'w', encoding='utf-8', newline='').write('列A,列B' + NL + '短,值' + NL + utf8_long + ',尾' + NL)
open(P('utf16.csv'), 'wb').write(bytes([255, 254]) + ('列1,列2' + NL + '值A,值B' + NL).encode('utf-16-le'))

open(P('corrupt.docx'), 'wb').write(b'not a zip')
open(P('corrupt.xlsx'), 'wb').write(b'not a zip')
for n in ('zero.docx', 'zero.pdf', 'zero.xlsx'):
    open(P(n), 'wb').write(b'')
open(P('fakezip.docx'), 'wb').write(bytes([80, 75, 3, 4]) + b'0' * 100)
open(P('text_as.docx'), 'w', encoding='utf-8').write('hello world')
open(P('text_as.pdf'), 'w', encoding='utf-8').write('hello world')
open(P('text_as.xlsx'), 'w', encoding='utf-8').write('hello world')
shutil.copyfile(P('sample.csv'), P('csv_as.docx'))
shutil.copyfile(P('sample.xlsx'), P('xlsx_as.docx'))
shutil.copyfile(P('drawing.docx'), P('docx_as.pdf'))
shutil.copyfile(P('drawing.docx'), P('docx_as.xlsx'))
shutil.copyfile(P('sample.xlsx'), P('UpperXlsx.XLSX'))
shutil.copyfile(P('sample.csv'), P('UpperCsv.CSV'))
shutil.copyfile(P('nested.docx'), P('UpperDocx.DOCX'))
open(P('legacy.doc'), 'wb').write(b'legacy')
open(P('old.wps'), 'wb').write(b'wps')
open(P('old.xls'), 'wb').write(b'xls')
open(P('slide.pptx'), 'wb').write(b'pptx')
open(P('note.txt'), 'w', encoding='utf-8').write('hello')
print('fixtures ok')
`;
  const genPath = path.join(TMP, 'gen.py');
  fs.writeFileSync(genPath, GEN_PY, 'utf8');
  const gen = spawnFd(python, [genPath, FX]);
  if (gen.status !== 0 || !fs.existsSync(path.join(FX, 'table_doc.docx'))) {
    throw new Error('生成样本失败: ' + (gen.out + gen.err).slice(0, 500));
  }

  const fx = (n) => path.join(FX, n);
  const rdRaw = (readScript, file, args = [], env) => {
    const r = spawnFd(NODE, [readScript, file, ...args], env);
    return { ...r, text: r.out + r.err };
  };
  const rd = (file, args = [], env) => rdRaw(READ, file, args, env);
  const count = (s, sub) => s.split(sub).length - 1;
  function walk(file, limit) {
    let offset = 1, all = '', pages = 0;
    while (pages < 30) {
      const r = rd(file, ['--offset', String(offset), '--limit', String(limit)]);
      if (r.status !== 0) { all += '\n[walk non-zero ' + r.status + ']' + r.text; break; }
      all += '\n' + r.text;
      const m = r.out.match(/接着读用 --offset (\d+)/);
      if (!m) break;
      const next = Number(m[1]);
      if (next <= offset) { all += '\n[walk stuck]'; break; }
      offset = next; pages++;
    }
    return { all, pages };
  }

  const roFiles = [fx('table_doc.docx'), fx('sample.xlsx'), fx('sample.csv'), fx('nested.docx')];
  const roBefore = new Map();
  for (const f of roFiles) {
    const st = fs.statSync(f);
    roBefore.set(f, { sha: crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex'), mtimeMs: st.mtimeMs });
  }

  console.log('== 1. 参数严格校验 ==');
  {
    const h = spawnFd(NODE, [READ, '--help']);
    check('--help 退出 0 且含用法', h.status === 0 && h.out.includes('用法'), h.err);
    check('无参数退出 2', spawnFd(NODE, [READ]).status === 2);
    const miss = rd(fx('nope.docx'));
    check('文件不存在退出 1', miss.status === 1 && miss.text.includes('文件不存在'), miss.text);
    const dir = rd(FX);
    check('目录退出 1 且说明不是文件', dir.status === 1 && dir.text.includes('不是文件'), dir.text);
    check('--limit 非数字退出 2', rd(fx('nested.docx'), ['--limit', 'abc']).status === 2);
    check('--offset 非数字退出 2', rd(fx('nested.docx'), ['--offset', 'abc']).status === 2);
    check('--limit 缺值退出 2', rd(fx('nested.docx'), ['--limit']).status === 2);
    check('--grep 缺词退出 2', rd(fx('nested.docx'), ['--grep']).status === 2);
    check('--grep 后跟选项退出 2', rd(fx('nested.docx'), ['--grep', '--raw']).status === 2);
    const u = rd(fx('nested.docx'), ['--limt', '2']);
    check('未知选项退出 2 且说明（--limt）', u.status === 2 && u.err.includes('未知参数: --limt'), u.text);
    const e1 = rd(fx('nested.docx'), ['extra_arg']);
    check('多余位置参数退出 2 且说明', e1.status === 2 && e1.err.includes('多余的位置参数'), e1.text);
    const f1 = rdRaw.bind(null, READ)('--limit', ['2', fx('nested.docx')]);
    check('选项写在路径前退出 2', f1.status === 2 && f1.err.includes('第一个参数必须是文件路径'), f1.text);
    const trail = rd(fx('nested.docx'), ['--offset', '2', '--offset']);
    check('重复选项末尾缺值退出 2', trail.status === 2, trail.text);
    const hugeO = rd(fx('sample.xlsx'), ['--offset', '1e21', '--limit', '3']);
    check('--offset 1e21 超出安全整数范围退出 2', hugeO.status === 2 && hugeO.text.includes('超出安全整数范围'), hugeO.text.slice(0, 200));
    const hugeL = rd(fx('blank.pdf'), ['--limit', '1e21']);
    check('--limit 1e21 超出安全整数范围退出 2', hugeL.status === 2 && hugeL.text.includes('超出安全整数范围'), hugeL.text.slice(0, 200));
    const txt = rd(fx('note.txt'));
    check('txt 提示官方 read', txt.status === 1 && txt.text.includes('官方 read'), txt.text);
    const doc = rd(fx('legacy.doc'));
    check('doc 提示另存为 .docx', doc.status === 1 && doc.text.includes('另存为 .docx'), doc.text);
    const wps = rd(fx('old.wps'));
    check('wps 提示另存为 .docx', wps.status === 1 && wps.text.includes('另存为 .docx'), wps.text);
    const xls = rd(fx('old.xls'));
    check('xls 提示另存为 .xlsx', xls.status === 1 && xls.text.includes('另存为 .xlsx'), xls.text);
    const pptx = rd(fx('slide.pptx'));
    check('pptx 明确不支持', pptx.status === 1 && pptx.text.includes('本技能不支持 PPTX 格式'), pptx.text);
    const spc = rd(fx('测试 空格 文件.docx'));
    check('中文+空格路径可读', spc.status === 0 && spc.out.includes('空格路径内容 OK'), spc.text);
    const spc2 = rd(fx('测试 (1) [x] & 名字.docx'));
    check('括号/方括号/& 特殊字符路径可读', spc2.status === 0 && spc2.out.includes('特殊文件名内容'), spc2.text);
  }

  console.log('== 2. worker docx 分页与统一段落编号 ==');
  {
    const em = rd(fx('empty.docx'));
    check('空 docx 报内容为空退出 0', em.status === 0 && em.text.includes('内容为空'), em.text);
    const full = rd(fx('table_doc.docx'));
    const markers = ['P01','P02','P03','P04','P05','P06','P07','T00','T01','T10','T11'];
    check('table_doc 默认全出 7 段 + 4 格（段落 7 + 表格 1 = 8 块）', full.status === 0 && markers.every((m) => full.out.includes(m)) && full.out.includes('段落 7 + 表格 1 = 8 块'), full.text.slice(0, 300));
    const l2 = rd(fx('table_doc.docx'), ['--limit', '2']);
    check('limit2 只出 P01/P02 并提示 offset 3', l2.status === 0 && l2.out.includes('P01') && l2.out.includes('P02') && !l2.out.includes('P03') && l2.out.includes('--offset 3'), l2.text.slice(0, 300));
    const o3 = rd(fx('table_doc.docx'), ['--offset', '3', '--limit', '2']);
    check('offset3 limit2 出 P03 + 完整表格 + P04，提示 offset 5', o3.status === 0 && o3.out.includes('[3] P03') && ['T00','T01','T10','T11'].every((m) => o3.out.includes(m)) && o3.out.includes('[4] P04') && !o3.out.includes('P05') && o3.out.includes('--offset 5'), o3.text.slice(0, 400));
    const o4 = rd(fx('table_doc.docx'), ['--offset', '4', '--limit', '3']);
    check('offset4 limit3 出 P04/P05/P06，不重复表格，提示 offset 7', o4.status === 0 && ['[4] P04','[5] P05','[6] P06'].every((m) => o4.out.includes(m)) && !o4.out.includes('T00') && !o4.out.includes('P07') && o4.out.includes('--offset 7'), o4.text.slice(0, 400));
    const o7 = rd(fx('table_doc.docx'), ['--offset', '7', '--limit', '2']);
    check('offset7 limit2 出 P07，不重复表格、无续读提示', o7.status === 0 && o7.out.includes('[7] P07') && !o7.out.includes('T10') && !o7.out.includes('P04') && !o7.out.includes('接着读用'), o7.text.slice(0, 400));
    const o8 = rd(fx('table_doc.docx'), ['--offset', '8', '--limit', '2']);
    check('offset8 超出范围（本文件只有 7 段）', o8.status === 0 && o8.out.includes('超出范围') && o8.out.includes('只有 7 段'), o8.text.slice(0, 400));
    const over = rd(fx('table_doc.docx'), ['--offset', '12', '--limit', '2']);
    check('table_doc offset12 提示超出范围', over.status === 0 && over.text.includes('超出范围'), over.text.slice(0, 300));
    const gtab = rd(fx('table_doc.docx'), ['--grep', 'T10']);
    check('worker docx 表格 --grep 标签为「表格 X 行 Y」', gtab.status === 0 && gtab.text.includes('表格 1 行 2') && gtab.out.includes('T10'), gtab.text.slice(0, 300));
    const pyTable = rd(fx('table_doc.docx'), ['--offset', '4', '--limit', '3'], { READ_DOC_NO_WORKER: '1' });
    check('worker/python docx 段落编号与 offset 语义一致', pyTable.status === 0 && pyTable.out.includes('段落 7 + 表格 1 = 8 块') && pyTable.out.includes('[4] P04') && pyTable.out.includes('[5] P05') && !pyTable.out.includes('T00') && !pyTable.out.includes('[8] P04'), pyTable.text.slice(0, 400));
    const toW = rd(fx('table_only.docx'));
    const toP = rd(fx('table_only.docx'), [], { READ_DOC_NO_WORKER: '1' });
    check('仅表格 docx 默认出表格且不误报 offset 越界（worker/Python 一致）', toW.status === 0 && toW.out.includes('ONLYA') && !toW.out.includes('超出范围') && toP.status === 0 && toP.out.includes('ONLYA') && !toP.out.includes('超出范围'), toW.text.slice(0, 300));
    for (const lim of [2, 3]) {
      const w = walk(fx('table_doc.docx'), lim);
      check('table_doc 逐页续读 limit' + lim + '：11 个内容各恰好一次', markers.every((m) => count(w.all, m) === 1), markers.map((m) => m + ':' + count(w.all, m)).join(' '));
    }
    const l3 = rd(fx('long.docx'), ['--limit', '3']);
    check('long limit3 显示 [1]-[3]、提示 offset 4', l3.status === 0 && l3.out.includes('[1] L0001') && l3.out.includes('[3] L0003') && !l3.out.includes('[4] L0004') && l3.out.includes('--offset 4'), l3.text.slice(0, 300));
    const l1200 = rd(fx('long.docx'), ['--offset', '1200', '--limit', '10']);
    check('long offset1200 读出 L1200-L1205', l1200.status === 0 && l1200.out.includes('[1200] L1200') && l1200.out.includes('[1205] L1205') && !l1200.out.includes('没显示'), l1200.text.slice(0, 300));
    const raw = rd(fx('long.docx'), ['--raw']);
    const rawHits = (raw.out.match(/^\[\d+\] L\d+/gm) || []).length;
    check('long --raw 跨 1000 页上限拉全 1205 段', raw.status === 0 && rawHits === 1205 && raw.out.includes('[1205] L1205'), 'hits=' + rawHits);
    const rawOff = rd(fx('long.docx'), ['--raw', '--offset', '5']);
    check('--raw 忽略 --offset（仍从 [1] 开始）', rawOff.status === 0 && rawOff.out.includes('[1] L0001') && rawOff.out.includes('[1205] L1205'), rawOff.text.slice(0, 200));
  }

  console.log('== 3. python 回退 docx（嵌套表 / 去重 / drawing） ==');
  {
    const nf = rd(fx('nested.docx'));
    const iA = nf.out.indexOf('开头AAA'), iT = nf.out.indexOf('表格 1 ('), iB = nf.out.indexOf('结尾BBB');
    check('nested 默认按原文顺序（段-表-段）', nf.status === 0 && iA >= 0 && iT > iA && iB > iT && nf.out.includes('内层X'), nf.text.slice(0, 300));
    const md = rd(fx('merged_nested.docx'));
    check('合并单元格默认去重 1 次', md.status === 0 && count(md.out, '合并标题内容') === 1, count(md.out, '合并标题内容'));
    const mn = rd(fx('merged_nested.docx'), ['--no-dedup']);
    check('--no-dedup 保留 3 次', mn.status === 0 && count(mn.out, '合并标题内容') === 3, count(mn.out, '合并标题内容'));
    const dup = rd(fx('dup_cells_nested.docx'));
    check('相邻独立同文格不被误删（4 格完整）', dup.status === 0 && /^\s*独立格1 \| 独立格1 \| 其他 \| 独立格1\s*$/m.test(dup.out), dup.text.slice(0, 500));
    check('合并格只去重自身，独立同文格保留', dup.status === 0 && /^\s*合并同文 \| 合并同文 \| 尾\s*$/m.test(dup.out), dup.text.slice(0, 500));
    const dupRaw = rd(fx('dup_cells_nested.docx'), ['--no-dedup']);
    check('--no-dedup 保留合并格与独立格原样（4 格）', dupRaw.status === 0 && /^\s*合并同文 \| 合并同文 \| 合并同文 \| 尾\s*$/m.test(dupRaw.out), dupRaw.text.slice(0, 500));
    const dr = rd(fx('drawing.docx'));
    check('带图 docx 回退 python 且正文可读', dr.status === 0 && !dr.out.includes('native: dsh-ops worker') && dr.out.includes('图之前段落') && dr.out.includes('图之后ZZZ'), dr.text.slice(0, 300));
    const o1 = rd(fx('nested.docx'), ['--offset', '1', '--limit', '1']);
    check('nested offset1 limit1 出 [1]+表格 并提示 offset 2', o1.status === 0 && o1.out.includes('[1] 开头AAA') && o1.out.includes('表格 1 (') && !o1.out.includes('结尾BBB') && o1.out.includes('--offset 2'), o1.text.slice(0, 400));
    const o2 = rd(fx('nested.docx'), ['--offset', '2', '--limit', '1']);
    check('nested offset2 limit1 只出 [2]、表格不重复', o2.status === 0 && o2.out.includes('[2] 结尾BBB') && !o2.out.includes('表格 1 (') && !o2.out.includes('接着读用'), o2.text.slice(0, 400));
    const o3 = rd(fx('nested.docx'), ['--offset', '3', '--limit', '1']);
    check('nested offset3 超范围（只有 2 段）', o3.status === 0 && o3.text.includes('超出范围') && o3.text.includes('本文件只有 2 段'), o3.text.slice(0, 300));
    const w1 = walk(fx('nested.docx'), 1);
    check('nested limit1 逐页续读不重不漏', count(w1.all, '开头AAA') === 1 && count(w1.all, '结尾BBB') === 1 && count(w1.all, '表格 1 (') === 1, w1.all.slice(0, 300));
    const nraw = rd(fx('nested.docx'), ['--raw', '--offset', '2']);
    check('nested --raw 忽略 offset', nraw.status === 0 && nraw.out.includes('[1] 开头AAA') && nraw.out.includes('[2] 结尾BBB'), nraw.text.slice(0, 300));
    const up = rd(fx('UpperDocx.DOCX'));
    check('大写 .DOCX 可读（回退 python）', up.status === 0 && up.out.includes('开头AAA') && up.out.includes('内层X'), up.text.slice(0, 300));
  }

  console.log('== 4. csv / tsv（worker + 编码 + 多行） ==');
  {
    const c = rd(fx('sample.csv'));
    check('csv 走 worker 且引号逗号完整', c.status === 0 && c.out.includes('native: dsh-ops worker') && c.out.includes('姓名') && c.out.includes('张三') && c.out.includes('含逗号,内容'), c.text.slice(0, 300));
    const craw = rd(fx('sample.csv'), ['--raw', '--offset', '2']);
    check('csv worker --raw 忽略 offset，行号从 1 起', craw.status === 0 && /^\s*1 \| 张三 \| 含逗号,内容$/m.test(craw.out) && /^\s*2 \| 李四 \| kwALPHA$/m.test(craw.out), craw.text.slice(0, 300));
    const co = rd(fx('sample.csv'), ['--offset', '2', '--limit', '5']);
    check('csv offset2 只出第 2 行数据', co.status === 0 && /^\s*2 \| 李四 \| kwALPHA$/m.test(co.out) && !co.out.includes('张三'), co.text.slice(0, 300));
    const t = rd(fx('sample.tsv'));
    check('tsv 走 worker 且内容可读', t.status === 0 && t.out.includes('native: dsh-ops worker') && t.text.includes('kwALPHA'), t.text.slice(0, 300));
    const traw = rd(fx('sample.tsv'), ['--raw', '--offset', '2']);
    check('tsv worker --raw 忽略 offset，行号从 1 起', traw.status === 0 && /^\s*1 \| 1 \| x$/m.test(traw.out) && /^\s*2 \| 2 \| kwALPHA$/m.test(traw.out), traw.text.slice(0, 300));
    const gc = rd(fx('sample.csv'), ['--grep', 'ALPHA']);
    check('csv --grep 命中', gc.status === 0 && gc.text.includes('命中') && gc.text.includes('李四'), gc.text.slice(0, 300));
    const g0 = rd(fx('sample.csv'), ['--grep', 'zzz-不存在-zzz']);
    check('csv --grep 无命中明确报告', g0.status === 0 && g0.text.includes('没有命中'), g0.text.slice(0, 300));
    const gbk = rd(fx('gbk.csv'));
    check('GBK csv 自动回退 python 并正确解码', gbk.status === 0 && gbk.out.includes('编码: gb18030') && gbk.out.includes('张三') && gbk.out.includes('你好') && !gbk.out.includes('内容为空'), gbk.text.slice(0, 400));
    const gbg = rd(fx('gbk.csv'), ['--grep', '张三']);
    check('GBK csv --grep 命中', gbg.status === 0 && gbg.text.includes('命中 1 处') && gbg.text.includes('张三'), gbg.text.slice(0, 300));
    const gbu = rd(fx('gbk.csv'), ['--raw', '--offset', '2']);
    check('GBK csv --raw 忽略 offset', gbu.status === 0 && /^\s*1 \| 张三 \| 你好$/m.test(gbu.out) && /^\s*2 \| 李四 \| 再见$/m.test(gbu.out), gbu.text.slice(0, 300));
    const glong = rd(fx('gbk_long.csv'), ['--raw']);
    check('GBK csv 单字段 140000 字符不超限可读', glong.status === 0 && glong.out.includes('编码: gb18030') && glong.out.includes('LONGSTART') && glong.out.includes('LONGEND'), glong.text.slice(0, 200));
    const ulong = rd(fx('utf8_long.csv'), ['--offset', '2', '--limit', '1']);
    check('UTF-8 超长字段 worker 截断时回退 python 不丢行', ulong.status === 0 && !ulong.out.includes('native: dsh-ops worker') && ulong.out.includes('U8START') && ulong.out.includes('U8END'), ulong.text.slice(0, 200));
    const ulongRaw = rd(fx('utf8_long.csv'), ['--raw']);
    check('UTF-8 超长字段 --raw 回退 python 完整', ulongRaw.status === 0 && !ulongRaw.out.includes('native: dsh-ops worker') && ulongRaw.out.includes('U8START') && ulongRaw.out.includes('U8END'), ulongRaw.text.slice(0, 200));
    const ulongGrep = rd(fx('utf8_long.csv'), ['--grep', 'U8END']);
    check('UTF-8 超长字段 --grep 回退 python 命中', ulongGrep.status === 0 && ulongGrep.text.includes('命中') && ulongGrep.text.includes('U8END'), ulongGrep.text.slice(0, 200));
    const u16 = rd(fx('utf16.csv'));
    check('UTF-16 BOM csv 可读并标编码', u16.status === 0 && u16.out.includes('列1') && u16.out.includes('值A') && u16.out.includes('编码: utf-16'), u16.text.slice(0, 300));
    const ml = rd(fx('multiline.csv'));
    check('多行单元格压成一行（含 ⏎）', ml.status === 0 && /^\s*1 \| 第一行 \| a ⏎ b$/m.test(ml.out), ml.text.slice(0, 300));
    const mlg = rd(fx('multiline.csv'), ['--grep', 'b']);
    check('多行单元格 --grep 命中正常', mlg.status === 0 && mlg.text.includes('命中') && mlg.text.includes('第一行'), mlg.text.slice(0, 300));
    const ho = rd(fx('header_only.csv'));
    check('只有表头的 csv 报 0 行数据并保留表头', ho.status === 0 && ho.out.includes('列A') && ho.text.includes('内容为空'), ho.text.slice(0, 300));
    const hop = rd(fx('header_only.csv'), [], { READ_DOC_NO_WORKER: '1' });
    check('仅表头 CSV Python 回退报空而非 offset 越界', hop.status === 0 && hop.text.includes('内容为空') && hop.text.includes('另有表头') && !hop.text.includes('超出范围'), hop.text.slice(0, 300));
    const zc = rd(fx('empty.csv'));
    check('0 字节 csv 报内容为空退出 0', zc.status === 0 && zc.text.includes('内容为空'), zc.text.slice(0, 300));
    const g1 = rd(fx('mix.csv'), ['--grep', 'alpha']);
    check('--grep 大小写不敏感', g1.status === 0 && g1.text.includes('命中 2 处') && g1.out.includes('Alpha') && g1.out.includes('KwALPHA'), g1.text.slice(0, 300));
    const g3 = rd(fx('mix.csv'), ['--grep', '(one']);
    check('--grep 正则特殊字符按字面匹配不崩', g3.status === 0 && g3.text.includes('没有命中'), g3.text.slice(0, 300));
    const g4 = rd(fx('mix.csv'), ['--grep', 'ALPHA', '--limit', '1', '--offset', '99']);
    check('--grep 忽略 --limit/--offset', g4.status === 0 && g4.text.includes('命中') && g4.out.includes('KwALPHA'), g4.text.slice(0, 300));
    const upc = rd(fx('UpperCsv.CSV'));
    check('大写 .CSV 可读', upc.status === 0 && upc.out.includes('张三'), upc.text.slice(0, 300));
  }

  console.log('== 5. xlsx / xlsm 全局行号与分页 ==');
  {
    const x = rd(fx('sample.xlsx'));
    check('xlsx 默认两表内容全', x.status === 0 && x.out.includes('工作表: 表一') && x.out.includes('工作表: 表二') && x.out.includes('苹果') && x.out.includes('项目C'), x.text.slice(0, 300));
    const o3 = rd(fx('sample.xlsx'), ['--offset', '3', '--limit', '4']);
    const okO3 = o3.status === 0
      && /^\s*3 \| 香蕉 \| 2$/m.test(o3.out) && /^\s*4 \| 樱桃 \| 3$/m.test(o3.out)
      && /^\s*5 \| 项目 \| 备注$/m.test(o3.out) && /^\s*6 \| 项目A \| ALPHA$/m.test(o3.out);
    check('xlsx offset3 limit4 行号 3-6 正确（跨表）', okO3, o3.text.slice(0, 400));
    check('xlsx offset3 limit4 续读提示 offset 7', o3.out.includes('还有 2 行没显示') && o3.out.includes('--offset 7'), o3.text.slice(0, 400));
    const o7 = rd(fx('sample.xlsx'), ['--offset', '7', '--limit', '4']);
    check('xlsx offset7 limit4 出 7/8 无续读提示', o7.status === 0 && /^\s*7 \| 项目B \| 无$/m.test(o7.out) && /^\s*8 \| 项目C \| end$/m.test(o7.out) && !o7.out.includes('接着读用'), o7.text.slice(0, 300));
    const xr = rd(fx('sample.xlsx'), ['--raw', '--offset', '3']);
    check('xlsx --raw 忽略 offset（第 1 行起 8 行）', xr.status === 0 && /^\s*1 \| 名称 \| 值$/m.test(xr.out) && /^\s*8 \| 项目C \| end$/m.test(xr.out) && (xr.out.match(/^\s*\d+ \| /gm) || []).length === 8, xr.text.slice(0, 300));
    const wx = walk(fx('sample.xlsx'), 3);
    const nums = (wx.all.match(/^\s*(\d+) \| /gm) || []).map((l) => Number(l.trim().split(' ')[0]));
    check('xlsx limit3 逐页续读：行号 1..8 连续各一次', JSON.stringify(nums) === JSON.stringify([1,2,3,4,5,6,7,8]), 'nums=' + JSON.stringify(nums));
    const ef = rd(fx('emptyfirst.xlsx'), ['--limit', '2']);
    check('emptyfirst 首表为空仍按全局行号出数据表前 2 行', ef.status === 0 && /^\s*1 \| 列A \| 列B$/m.test(ef.out) && /^\s*2 \| r1 \| 10$/m.test(ef.out) && ef.out.includes('--offset 3'), ef.text.slice(0, 400));
    const wef = walk(fx('emptyfirst.xlsx'), 2);
    const numsEf = (wef.all.match(/^\s*(\d+) \| /gm) || []).map((l) => Number(l.trim().split(' ')[0]));
    check('emptyfirst limit2 逐页续读：行号 1..6 连续', JSON.stringify(numsEf) === JSON.stringify([1,2,3,4,5,6]), 'nums=' + JSON.stringify(numsEf));
    const xg = rd(fx('sample.xlsx'), ['--grep', 'ALPHA']);
    check('xlsx --grep 命中表二', xg.status === 0 && xg.text.includes('命中') && xg.text.includes('ALPHA'), xg.text.slice(0, 300));
    const xg2 = rd(fx('sample.xlsx'), ['--grep', 'ALPHA', '--limit', '1', '--offset', '2']);
    check('xlsx --grep 全量检索不受 --limit/--offset 限制', xg2.status === 0 && xg2.text.includes('命中') && xg2.text.includes('ALPHA'), xg2.text.slice(0, 300));
    const sh1 = rd(fx('sheets.xlsx'), ['--sheet', '汇总']);
    check('--sheet 汇总只输出汇总表', sh1.status === 0 && sh1.out.includes('工作表: 汇总') && sh1.out.includes('甲') && !sh1.out.includes('明细 表') && !sh1.out.includes('ALPHA'), sh1.text.slice(0, 400));
    const sh2 = rd(fx('sheets.xlsx'), ['--sheet', '明细 表']);
    check('--sheet 表名带空格且行号从 1 起', sh2.status === 0 && sh2.out.includes('工作表: 明细 表') && /^\s*1 \| 编号 \| 备注$/m.test(sh2.out) && /^\s*2 \| A1 \| ALPHA$/m.test(sh2.out) && !sh2.out.includes('汇总'), sh2.text.slice(0, 400));
    const sh3 = rd(fx('sheets.xlsx'), ['--sheet', '明细 表', '--offset', '2', '--limit', '1']);
    check('--sheet 与 offset/limit 组合正确', sh3.status === 0 && /^\s*2 \| A1 \| ALPHA$/m.test(sh3.out) && !sh3.out.includes('A2') && sh3.out.includes('还有 1 行没显示'), sh3.text.slice(0, 400));
    const sh4 = rd(fx('sheets.xlsx'), ['--sheet', '不存在']);
    check('--sheet 不存在时退出 1 并列出可用表', sh4.status === 1 && sh4.text.includes('找不到工作表') && sh4.text.includes('汇总') && sh4.text.includes('明细 表'), sh4.text.slice(0, 300));
    const sh5 = rd(fx('sample.csv'), ['--sheet', '汇总']);
    check('--sheet 用于非 xlsx 时退出 2', sh5.status === 2 && sh5.text.includes('--sheet 只适用于'), sh5.text.slice(0, 200));
    const sh6 = rd(fx('sheets.xlsx'), ['--raw', '--sheet', '汇总']);
    check('--raw + --sheet 只输出选中表', sh6.status === 0 && sh6.out.includes('甲') && !sh6.out.includes('ALPHA') && !sh6.out.includes('明细 表'), sh6.text.slice(0, 300));
    const sh7 = rd(fx('sheets.xlsx'), ['--grep', 'ALPHA', '--sheet', '汇总']);
    check('--grep + --sheet 只在选中表检索', sh7.status === 0 && sh7.text.includes('没有命中') && !sh7.out.includes('A1'), sh7.text.slice(0, 300));
    const sh8 = rd(fx('sheets.xlsx'), ['--sheet']);
    check('--sheet 缺工作表名时退出 2', sh8.status === 2 && sh8.text.includes('缺少工作表名'), sh8.text.slice(0, 200));
    const xm = rd(fx('sample.xlsm'));
    check('xlsm 可读', xm.status === 0 && xm.out.includes('表一'), xm.text.slice(0, 300));
    const upx = rd(fx('UpperXlsx.XLSX'));
    check('大写 .XLSX 可读', upx.status === 0 && upx.out.includes('表一'), upx.text.slice(0, 300));
    const xo = rd(fx('sample.xlsx'), ['--offset', '100', '--limit', '5']);
    check('xlsx offset100 提示超出范围', xo.status === 0 && xo.text.includes('超出范围'), xo.text.slice(0, 300));
    const xem = rd(fx('empty.xlsx'));
    check('空工作簿报内容为空退出 0', xem.status === 0 && xem.text.includes('内容为空'), xem.text.slice(0, 300));
    const xe = rd(fx('edge.xlsx'));
    check('xlsx 合并单元格只在左上角出现一次、日期/数值正常', xe.status === 0 && xe.out.split('合并标题').length - 1 === 1 && xe.out.includes('2026-12-17 00:00:00') && xe.out.includes('12345.6789'), xe.text.slice(0, 400));
    check('xlsx 无缓存公式显示为空（data_only）', xe.status === 0 && /^\s*4 \| 乙 \|  \| 0\.5$/m.test(xe.out), xe.text.slice(0, 400));
  }

  console.log('== 6. pdf ==');
  {
    const b = rd(fx('blank.pdf'));
    check('空白 pdf 明确警告 2 页无文字', b.status === 0 && b.out.includes('有 2 页没有可提取文字'), b.text.slice(0, 300));
    check('整份无文字 PDF 给出扫描件 + 不做 OCR 指引', b.status === 0 && b.out.includes('疑似扫描件/纯图片 PDF') && b.out.includes('本技能不做 OCR') && b.out.includes('请改用 OCR 流程或先预处理'), b.text.slice(0, 500));
    const bo = rd(fx('blank.pdf'), ['--offset', '5']);
    check('PDF offset5（只有 2 页）提示超出范围且量词带空格', bo.status === 0 && bo.text.includes('超出范围') && bo.text.includes('本文件只有 2 页'), bo.text.slice(0, 300));
    const b1 = rd(fx('blank.pdf'), ['--limit', '1']);
    check('PDF 分页只读窗口页并提示已读页空白', b1.status === 0 && b1.out.includes('已读的 1 页中有 1 页没有可提取文字') && b1.out.includes('还有 1 个没显示') && !b1.out.includes('有 2 页没有可提取文字'), b1.text.slice(0, 400));
    check('分页所读页全空也给 OCR 指引', b1.status === 0 && b1.out.includes('疑似扫描页/纯图片或空白页') && b1.out.includes('本技能不做 OCR'), b1.text.slice(0, 500));
    const b1p = rd(fx('blank.pdf'), ['--limit', '1'], { READ_DOC_PDF_ENGINE: 'pypdf' });
    check('PDF 强制 pypdf 引擎回退路径正常', b1p.status === 0 && b1p.out.includes('已读的 1 页中有 1 页没有可提取文字') && b1p.out.includes('还有 1 个没显示'), b1p.text.slice(0, 300));
    const br = rd(fx('blank.pdf'), ['--raw', '--offset', '3']);
    check('PDF --raw 忽略 offset（从第 1 页起）', br.status === 0 && br.out.includes('[1] '), br.text.slice(0, 300));
    const bg = rd(fx('blank.pdf'), ['--grep', 'abc']);
    check('PDF --grep 无命中明确报告', bg.status === 0 && bg.text.includes('没有命中'), bg.text.slice(0, 300));
    check('PDF --grep 无命中时同时给出扫描件 OCR 指引', bg.status === 0 && bg.text.includes('没有命中') && bg.text.includes('疑似扫描件/纯图片 PDF') && bg.text.includes('本技能不做 OCR'), bg.text.slice(0, 600));
    const z0 = rd(fx('empty0.pdf'));
    check('0 页 PDF 报内容为空退出 0', z0.status === 0 && z0.text.includes('内容为空'), z0.text.slice(0, 300));
    const enc = rd(fx('encrypted.pdf'));
    check('加密 PDF 退出 1 且中文说明需密码', enc.status === 1 && enc.err.includes('PDF 已加密且需要密码'), enc.text.slice(0, 300));
    const ocrBad = rd(fx('sample.csv'), ['--ocr']);
    check('--ocr 只适用于 PDF（非 PDF 退出 2）', ocrBad.status === 2 && ocrBad.text.includes('--ocr 只适用于'), ocrBad.text.slice(0, 200));
    const ocrImg = rd(fx('scan_ocr.pdf'), ['--ocr']);
    const ocrWorks = ocrImg.status === 0 && ocrImg.out.includes('[OCR]') && ocrImg.out.includes('HELLO') && ocrImg.out.includes('识别页');
    const ocrNoLang = ocrImg.status === 1 && ocrImg.err.includes('OCR 失败');
    check('图片型 PDF --ocr 输出 [OCR]（无 OCR 语言包时明确报错）', ocrWorks || ocrNoLang, ocrImg.text.slice(0, 300));
    const ocrGrep = rd(fx('scan_ocr.pdf'), ['--ocr', '--grep', 'HELLO']);
    check('--ocr + --grep 检索 OCR 文本', ocrWorks ? (ocrGrep.status === 0 && ocrGrep.text.includes('命中') && ocrGrep.out.includes('HELLO')) : (ocrGrep.status === 1 && ocrGrep.err.includes('OCR 失败')), ocrGrep.text.slice(0, 300));
    const ocrMarker = rd(fx('hello_ocr.pdf'), ['--ocr', '--grep', 'OCR']);
    check('OCR 标记 [OCR] 不参与 --grep 匹配', ocrMarker.status === 0 ? ocrMarker.text.includes('没有命中') : (ocrMarker.status === 1 && ocrMarker.err.includes('OCR 失败')), ocrMarker.text.slice(0, 300));
  }

  console.log('== 7. 错配文件头 / 损坏文件必须失败 ==');
  {
    const bads = ['corrupt.docx', 'corrupt.xlsx', 'zero.docx', 'zero.pdf', 'zero.xlsx', 'fakezip.docx', 'text_as.docx', 'text_as.pdf', 'text_as.xlsx', 'csv_as.docx', 'xlsx_as.docx', 'docx_as.pdf', 'docx_as.xlsx'];
    for (const n of bads) {
      const r = rd(fx(n));
      check('坏文件 ' + n + ' 退出 1 且明确失败', r.status === 1 && r.err.includes('读取失败') && !r.out.includes('内容为空'), 'status=' + r.status + ' ' + r.text.slice(0, 200));
    }
  }

  console.log('== 8. 无 worker 回退 python（副本、空 DSH_HOME） ==');
  {
    const nobinDir = path.join(TMP, 'nobin');
    fs.mkdirSync(path.join(nobinDir, 'scripts'), { recursive: true });
    fs.copyFileSync(READ, path.join(nobinDir, 'scripts', 'read-doc.mjs'));
    fs.copyFileSync(WORKER_DOC, path.join(nobinDir, 'scripts', 'worker-doc.mjs'));
    const emptyHome = path.join(TMP, 'emptyhome');
    fs.mkdirSync(emptyHome, { recursive: true });
    const copyREAD = path.join(nobinDir, 'scripts', 'read-doc.mjs');
    const env = { DSH_HOME: emptyHome, DSH_OPS_WORKER_BIN: '', DSH_PYTHON: python, DSH_PRIMARY_RUNTIME: '' };
    const c1 = rdRaw(copyREAD, fx('sample.csv'), [], env);
    check('无 worker csv 回退 python 内容完整', c1.status === 0 && !c1.out.includes('native: dsh-ops worker') && c1.out.includes('姓名') && c1.out.includes('李四'), 'status=' + c1.status + ' ' + c1.text.slice(0, 300));
    const c2 = rdRaw(copyREAD, fx('sample.csv'), ['--raw', '--offset', '2'], env);
    check('python csv --raw 忽略 offset，行号从 1 起', c2.status === 0 && /^\s*1 \| 张三 \| 含逗号,内容$/m.test(c2.out) && /^\s*2 \| 李四 \| kwALPHA$/m.test(c2.out), c2.text.slice(0, 300));
    const c3 = rdRaw(copyREAD, fx('gbk.csv'), [], env);
    check('无 worker GBK csv 回退 python 正确解码', c3.status === 0 && c3.out.includes('张三') && c3.out.includes('你好') && c3.out.includes('编码: gb18030'), c3.text.slice(0, 300));
    const c4 = rdRaw(copyREAD, fx('utf16.csv'), [], env);
    check('无 worker UTF-16 csv 正常解码', c4.status === 0 && c4.out.includes('列1') && c4.out.includes('值A') && c4.out.includes('编码: utf-16'), c4.text.slice(0, 300));
    const c5 = rdRaw(copyREAD, fx('multiline.csv'), [], env);
    check('无 worker 多行单元格压成一行', c5.status === 0 && /^\s*1 \| 第一行 \| a ⏎ b$/m.test(c5.out), c5.text.slice(0, 300));
    const c6 = rdRaw(copyREAD, fx('nested.docx'), [], env);
    check('无 worker docx 回退 python 可读', c6.status === 0 && c6.out.includes('内层X'), 'status=' + c6.status + ' ' + c6.text.slice(0, 300));
    const c7 = rdRaw(copyREAD, fx('empty.docx'), [], env);
    check('无 worker 空 docx 报内容为空退出 0', c7.status === 0 && c7.text.includes('内容为空'), 'status=' + c7.status + ' ' + c7.text.slice(0, 300));
    const c8 = rdRaw(copyREAD, fx('sample.csv'), [], { ...env, DSH_OPS_WORKER_BIN: WORKER_EXE });
    check('DSH_OPS_WORKER_BIN 指定时走 worker', c8.status === 0 && c8.out.includes('native: dsh-ops worker'), 'status=' + c8.status + ' ' + c8.text.slice(0, 300));
    const c9 = rdRaw(copyREAD, fx('sample.csv'), [], { ...env, DSH_OPS_WORKER_BIN: WORKER_EXE, READ_DOC_NO_WORKER: '1' });
    check('READ_DOC_NO_WORKER=1 强制 python 回退', c9.status === 0 && !c9.out.includes('native: dsh-ops worker') && c9.out.includes('张三'), 'status=' + c9.status + ' ' + c9.text.slice(0, 300));
    const probeCode = "import('file:///" + path.join(nobinDir, 'scripts', 'worker-doc.mjs').replace(/\\/g, '/') + "').then(m => console.log(JSON.stringify({ w: m.findWorker(), c: m.listWorkerCandidates() })))";
    const p1 = spawnFd(NODE, ['--input-type=module', '-e', probeCode], env);
    let j1 = null; try { j1 = JSON.parse(p1.out.trim()); } catch {}
    check('无 bin/无 env/空 DSH_HOME 时 findWorker 返回 null', p1.status === 0 && j1 && j1.w === null, p1.out.slice(0, 200) + p1.err.slice(0, 200));
    const p2 = spawnFd(NODE, ['--input-type=module', '-e', probeCode], { ...env, DSH_OPS_WORKER_BIN: WORKER_EXE });
    let j2 = null; try { j2 = JSON.parse(p2.out.trim()); } catch {}
    check('DSH_OPS_WORKER_BIN 进入 findWorker 候选', p2.status === 0 && j2 && j2.w === WORKER_EXE, p2.out.slice(0, 200) + p2.err.slice(0, 200));
  }

  console.log('== 9. sync-worker 版本/降级保护（隔离假环境） ==');
  {
    const syncDir = path.join(TMP, 'syncfake');
    fs.mkdirSync(path.join(syncDir, 'bin'), { recursive: true });
    fs.copyFileSync(path.join(HERE, 'sync-worker.mjs'), path.join(syncDir, 'sync-worker.mjs'));
    const fakeHome = path.join(syncDir, 'dshhome');
    const wname = process.platform === 'win32' ? 'dsh-ops-worker.exe' : 'dsh-ops-worker';
    const writeProfile = (name, ver, content, withVersion) => {
      const pkgDir = path.join(fakeHome, 'profiles', name, 'node_modules', 'dsh-ops');
      const rtDir = path.join(pkgDir, 'runtime', `${process.platform}-${process.arch}`);
      fs.mkdirSync(rtDir, { recursive: true });
      const pkg = withVersion === false ? { name: 'dsh-ops' } : { name: 'dsh-ops', version: ver };
      fs.writeFileSync(path.join(pkgDir, 'package.json'), JSON.stringify(pkg));
      fs.writeFileSync(path.join(rtDir, wname), content);
    };
    const sha = (f) => crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex');
    const bundledFile = path.join(syncDir, 'bin', wname);
    const bundledContent = 'BUNDLED-0.5.9';
    fs.writeFileSync(bundledFile, bundledContent);
    fs.writeFileSync(path.join(syncDir, 'bin', 'provenance.json'), JSON.stringify({ version: '0.5.9', sha256: sha(bundledFile) }));
    writeProfile('oldp', '0.5.8', 'OLD-PROFILE-0.5.8', true);
    writeProfile('newp', '0.5.10', 'NEW-PROFILE-0.5.10', true);
    writeProfile('unkp', '0.0.0', 'UNK-PROFILE-VERSION', false);
    const beforeBak = new Set(fs.readdirSync(os.tmpdir()).filter((n) => n.startsWith('read-doc-worker-bak-')));
    const syncScript = path.join(syncDir, 'sync-worker.mjs');
    const r1 = spawnFd(NODE, [syncScript], { DSH_HOME: fakeHome });
    check('sync-worker 只读：识别新版并提示 --apply、旧版不降级、版本未知不自动同步', r1.status === 0 && r1.out.includes('比自带新') && r1.out.includes('--apply') && r1.out.includes('比自带旧') && r1.out.includes('版本未知'), r1.out.slice(0, 500));
    check('sync-worker 只读不改自带 exe', fs.readFileSync(bundledFile, 'utf8') === bundledContent, 'changed');
    const r2 = spawnFd(NODE, [syncScript, '--apply'], { DSH_HOME: fakeHome });
    check('sync-worker --apply 同步较新版本（0.5.10）', r2.status === 0 && fs.readFileSync(bundledFile, 'utf8') === 'NEW-PROFILE-0.5.10', r2.out.slice(0, 400));
    let prov2 = null; try { prov2 = JSON.parse(fs.readFileSync(path.join(syncDir, 'bin', 'provenance.json'), 'utf8')); } catch {}
    check('sync-worker --apply 更新 provenance（sha 与版本一致）', !!prov2 && prov2.sha256 === sha(bundledFile) && String(prov2.version) === '0.5.10', JSON.stringify(prov2));
    const bakDirs = fs.readdirSync(os.tmpdir()).filter((n) => n.startsWith('read-doc-worker-bak-') && !beforeBak.has(n));
    check('sync-worker 同步前备份旧 exe', bakDirs.length >= 1, 'bakDirs=' + bakDirs.length);
    const r3 = spawnFd(NODE, [syncScript], { DSH_HOME: fakeHome });
    check('同步后再查：不把自带新版降级回旧 profile', r3.status === 0 && fs.readFileSync(bundledFile, 'utf8') === 'NEW-PROFILE-0.5.10', r3.out.slice(0, 300));
    for (const d of bakDirs) { try { fs.rmSync(path.join(os.tmpdir(), d), { recursive: true, force: true }); } catch {} }
  }

  console.log('== 10. 只读保证与临时残留 ==');
  {
    for (const f of roFiles) {
      const st = fs.statSync(f);
      const sha = crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex');
      const b = roBefore.get(f);
      check('只读未改文件: ' + path.basename(f), st.mtimeMs === b.mtimeMs && sha === b.sha, 'mtime/sha changed');
    }
    const leftovers = fs.readdirSync(os.tmpdir()).filter((n) => /^read-doc-(in|out|err|pyprobe|[0-9])/.test(n));
    check('临时目录无 read-doc-* 残留', leftovers.length === 0, leftovers.join(', '));
    const own = fs.readdirSync(os.tmpdir()).filter((n) => /^rd-sc-(out|err)-/.test(n));
    check('strictcheck 自身临时文件无残留', own.length === 0, own.join(', '));
  }
} catch (e) {
  fatal = e;
  console.log('  ❌ 致命错误: ' + (e && e.message ? e.message : e));
} finally {
  try { fs.rmSync(TMP, { recursive: true, force: true }); } catch {}
}

if (fatal) {
  console.log('\n== 结果: ' + pass + ' 通过, ' + (fail + 1) + ' 失败（含致命错误） ==');
  process.exit(1);
}
console.log('\n== 结果: ' + pass + ' 通过, ' + fail + ' 失败 ==');
if (fail > 0) { fails.forEach((f) => console.log('  - ' + f)); process.exit(1); }
