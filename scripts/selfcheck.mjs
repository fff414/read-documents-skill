#!/usr/bin/env node
/**
 * selfcheck.mjs —— read-documents 技能一键自检
 *
 * 覆盖：语法、worker/python 探测、docx/pdf 读取、错误退出码、
 * 临时文件残留、worker 来源与 DSH 适配体检。
 *
 * 实现：所有独立子进程异步并发（并发上限 6），仍走文件 fd（不走管道，
 * Windows 沙箱下管道会 EPERM）；输出按固定顺序汇总，临时文件用完即删。
 *
 * 用法: node scripts/selfcheck.mjs
 * 退出码 0 = 全部通过；1 = 有失败项。
 */
import { spawn } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const SKILL_DIR = path.dirname(HERE);
const NODE = process.execPath;
const readDoc = path.join(HERE, 'read-doc.mjs');
const workerDoc = path.join(HERE, 'worker-doc.mjs');
const workerExe = path.join(HERE, 'bin', process.platform === 'win32' ? 'dsh-ops-worker.exe' : 'dsh-ops-worker');
const SAMPLE_DOCX = process.env.READ_DOC_TEST_DOCX || '';
const SAMPLE_PDF = process.env.READ_DOC_TEST_PDF || '';

let pass = 0, fail = 0;
const fails = [];
function check(name, ok, detail) {
  if (ok) { pass++; console.log('  ✅ ' + name); }
  else { fail++; fails.push(name + (detail ? ' — ' + detail : '')); console.log('  ❌ ' + name + (detail ? ' — ' + detail : '')); }
}

let seq = 0;
// 异步版：走文件 fd 而不是 stdio:'pipe'（Windows 沙箱里子进程管道会 EPERM）。
// 输出落临时文件，读回后立刻删掉；文件名带 read-doc-out-/err- 前缀，残留会被第 4 节抓到。
function spawnFd(cmd, args, env = null, timeout = 120000) {
  return new Promise((resolve) => {
    const stamp = process.pid + '-' + Date.now() + '-' + (seq++);
    const outFile = path.join(os.tmpdir(), 'read-doc-out-sc-' + stamp + '.txt');
    const errFile = path.join(os.tmpdir(), 'read-doc-err-sc-' + stamp + '.txt');
    let oFd = null, eFd = null, done = false, timer = null;
    const finish = (status, errorCode) => {
      if (done) return;
      done = true;
      if (timer) clearTimeout(timer);
      if (oFd !== null) { try { fs.closeSync(oFd); } catch {} oFd = null; }
      if (eFd !== null) { try { fs.closeSync(eFd); } catch {} eFd = null; }
      let stdout = '', stderr = '';
      try { stdout = fs.existsSync(outFile) ? fs.readFileSync(outFile, 'utf8') : ''; } catch {}
      try { stderr = fs.existsSync(errFile) ? fs.readFileSync(errFile, 'utf8') : ''; } catch {}
      try { fs.unlinkSync(outFile); } catch {}
      try { fs.unlinkSync(errFile); } catch {}
      resolve({ status, stdout, stderr, error: errorCode });
    };
    try {
      oFd = fs.openSync(outFile, 'w');
      eFd = fs.openSync(errFile, 'w');
      const child = spawn(cmd, args, {
        stdio: ['ignore', oFd, eFd],
        env: env ? { ...process.env, ...env } : process.env,
      });
      timer = setTimeout(() => { try { child.kill(); } catch {} }, timeout);
      child.on('error', (e) => finish(null, e && e.code ? e.code : String(e)));
      child.on('close', (code) => finish(code === undefined ? null : code, undefined));
    } catch (e) {
      finish(null, e && e.code ? e.code : 'EXCEPTION');
    }
  });
}

async function run(script, args, env = null) {
  const r = await spawnFd(NODE, [script, ...args], env);
  return { status: r.status, out: r.stdout + r.stderr };
}

async function pool(tasks, limit = 6) {
  const results = new Array(tasks.length);
  let next = 0;
  const worker = async () => {
    while (true) {
      const i = next++;
      if (i >= tasks.length) return;
      results[i] = await tasks[i]();
    }
  };
  await Promise.all(Array.from({ length: Math.max(1, Math.min(limit, tasks.length)) }, worker));
  return results;
}

try {
  // ---------- 1. 先并发跑所有独立子进程 ----------
  const hasSampleDocx = fs.existsSync(SAMPLE_DOCX);
  const hasSamplePdf = fs.existsSync(SAMPLE_PDF);
  const dshExe = process.env.DSH_NODE_EXECUTABLE || '';
  const wantDshVer = process.platform === 'win32' && !!dshExe && fs.existsSync(dshExe);
  const probeScript = `
import { findWorker, listWorkerCandidates } from 'file:///${workerDoc.replace(/\\/g, '/')}';
console.log(JSON.stringify({ found: findWorker(), candidates: listWorkerCandidates() }));
`;

  const T = [];
  const add = (key, fn) => { const i = T.length; T.push(null); T[i] = fn; return i; };
  const idx = {};
  idx.syntaxRead = add('syntaxRead', () => spawnFd(NODE, ['--check', readDoc]));
  idx.syntaxWorker = add('syntaxWorker', () => spawnFd(NODE, ['--check', workerDoc]));
  idx.help = add('help', () => run(readDoc, ['--help']));
  idx.noargs = add('noargs', () => run(readDoc, []));
  idx.missing = add('missing', () => run(readDoc, ['C:\\__definitely_missing__.docx']));
  idx.badArg = add('badArg', () => run(readDoc, ['C:\\__definitely_missing__.docx', '--limit', 'abc']));
  idx.unknownArg = add('unknownArg', () => run(readDoc, ['C:\\__definitely_missing__.docx', '--limt', '2']));
  idx.extraPos = add('extraPos', () => run(readDoc, ['C:\\__definitely_missing__.docx', 'extra']));
  idx.flagFirst = add('flagFirst', () => run(readDoc, ['--limit', '2', 'C:\\__definitely_missing__.docx']));
  idx.unsupported = add('unsupported', () => run(readDoc, [path.join(SKILL_DIR, 'SKILL.md')]));
  idx.probe = add('probe', () => spawnFd(NODE, ['--input-type=module', '-e', probeScript]));
  if (hasSampleDocx) {
    idx.g1 = add('g1', () => run(readDoc, [SAMPLE_DOCX, '--grep', '清晨']));
    idx.g2 = add('g2', () => run(readDoc, [SAMPLE_DOCX, '--grep', 'zzz-不可能存在-zzz']));
  }
  idx.g3 = add('g3', () => run(readDoc, [SAMPLE_DOCX, '--grep']));
  if (hasSampleDocx) idx.sampleDocx = add('sampleDocx', () => run(readDoc, [SAMPLE_DOCX, '--limit', '1']));
  if (hasSamplePdf) idx.samplePdf = add('samplePdf', () => run(readDoc, [SAMPLE_PDF, '--limit', '1']));
  if (wantDshVer) {
    idx.dshVer = add('dshVer', () => spawnFd('powershell.exe',
      ['-NoProfile', '-Command', "(Get-Item -LiteralPath $env:DSH_VER_EXE).VersionInfo.FileVersion"],
      { DSH_VER_EXE: dshExe }, 20000));
  }
  const R = await pool(T, 6);

  // ---------- 2. 按固定顺序汇总 ----------
  console.log('== 1. 文件与语法 ==');
  check('read-doc.mjs 存在', fs.existsSync(readDoc));
  check('worker-doc.mjs 存在', fs.existsSync(workerDoc));
  check('自带 worker 存在', fs.existsSync(workerExe), workerExe);
  check('SKILL.md 存在', fs.existsSync(path.join(SKILL_DIR, 'SKILL.md')));
  check('read-doc.mjs 语法', R[idx.syntaxRead].status === 0);
  check('worker-doc.mjs 语法', R[idx.syntaxWorker].status === 0);

  console.log('== 2. 参数与错误路径 ==');
  check('--help 退出 0', R[idx.help].status === 0);
  check('无参数退出 2', R[idx.noargs].status === 2);
  check('文件不存在退出 1', R[idx.missing].status === 1);
  const badArg = R[idx.badArg];
  check('--limit 非数字退出 2', badArg.status === 2, '实际 ' + badArg.status);
  const unknownArg = R[idx.unknownArg];
  check('未知参数（拼写错误）退出 2', unknownArg.status === 2 && unknownArg.out.includes('未知参数'), '实际 ' + unknownArg.status);
  const extraPos = R[idx.extraPos];
  check('多余位置参数退出 2', extraPos.status === 2 && extraPos.out.includes('多余的位置参数'), '实际 ' + extraPos.status);
  const flagFirst = R[idx.flagFirst];
  check('选项写在路径前退出 2', flagFirst.status === 2 && flagFirst.out.includes('第一个参数必须是文件路径'), '实际 ' + flagFirst.status);
  const unsupported = R[idx.unsupported];
  check('不支持的类型退出 1 且提示官方 read', unsupported.status === 1 && unsupported.out.includes('官方 read'), unsupported.out.split('\n')[0]);

  console.log('== 3. worker / python 探测 ==');
  const probe = R[idx.probe];
  let found = null;
  try { found = JSON.parse(probe.stdout.trim()).found; } catch {}
  check('findWorker() 返回可用路径', !!found && fs.existsSync(found), String(found));

  console.log('== 3b. --grep 检索 ==');
  if (hasSampleDocx) {
    const g1 = R[idx.g1];
    check('--grep 命中段落带 [N] 与上下文', g1.status === 0 && /命中 \d+ 处/.test(g1.out) && /^> \[2\] 清晨/m.test(g1.out), g1.out.slice(0, 160));
    const g2 = R[idx.g2];
    check('--grep 无命中时明确说没有命中', g2.status === 0 && /没有命中/.test(g2.out), g2.out.slice(0, 160));
  } else {
    console.log('  ⏭  未设置 READ_DOC_TEST_DOCX，跳过 --grep 测试');
  }
  const g3 = R[idx.g3];
  check('--grep 缺关键词退出 2', g3.status === 2, '实际 ' + g3.status);

  console.log('== 4. 临时文件残留 ==');
  const leftovers = fs.readdirSync(os.tmpdir()).filter((n) => /^read-doc-(in|out|err|pyprobe|[0-9])/.test(n));
  check('临时目录无 read-doc-* 残留', leftovers.length === 0, leftovers.join(', '));

  console.log('== 5. 样例读取（若样本存在） ==');
  if (hasSampleDocx) {
    const r = R[idx.sampleDocx];
    check('样例 docx 可读（worker 路径）', r.status === 0 && /类型: docx/.test(r.out), r.out.slice(0, 120));
  } else {
    console.log('  ⏭  未设置 READ_DOC_TEST_DOCX，跳过');
  }
  if (hasSamplePdf) {
    const r = R[idx.samplePdf];
    check('pdf 可读（python 路径）', r.status === 0 && /类型: pdf/.test(r.out), r.out.slice(0, 120));
  } else {
    console.log('  ⏭  未设置 READ_DOC_TEST_PDF，跳过');
  }

  console.log('== 6. worker 来源与 DSH 适配体检 ==');
  {
    // 6a. 自带 exe 与 provenance 的 sha256 必须一致
    const provPath = path.join(HERE, 'bin', 'provenance.json');
    let prov = null;
    try { prov = JSON.parse(fs.readFileSync(provPath, 'utf8')); } catch {}
    const bundledSha = crypto.createHash('sha256').update(fs.readFileSync(workerExe)).digest('hex');
    check('自带 worker 与 provenance.json 的 sha256 一致', !!prov && prov.sha256 === bundledSha, prov ? ('prov=' + prov.sha256 + ' actual=' + bundledSha) : 'provenance 缺失/无法解析');

    const verCmp = (a, b) => {
      const pa = String(a).split('.').map((x) => Number(String(x).replace(/[^0-9].*$/, '')) || 0);
      const pb = String(b).split('.').map((x) => Number(String(x).replace(/[^0-9].*$/, '')) || 0);
      for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
        const x = pa[i] || 0, y = pb[i] || 0;
        if (x !== y) return x - y;
      }
      return 0;
    };
    const bundledVer = prov && prov.version ? String(prov.version) : null;
    const dshHome = process.env.DSH_HOME || path.join(os.homedir(), '.dsh');
    const profilesDir = path.join(dshHome, 'profiles');
    const platformDir = `${process.platform}-${process.arch}`;
    const workerName = process.platform === 'win32' ? 'dsh-ops-worker.exe' : 'dsh-ops-worker';
    const profs = [];
    try {
      for (const name of fs.readdirSync(profilesDir)) {
        const pkg = path.join(profilesDir, name, 'node_modules', 'dsh-ops');
        const w = path.join(pkg, 'runtime', platformDir, workerName);
        if (!fs.existsSync(w)) continue;
        let version = null, enginesDsh = null;
        try {
          const j = JSON.parse(fs.readFileSync(path.join(pkg, 'package.json'), 'utf8'));
          version = j.version || null;
          enginesDsh = j.engines && j.engines.dsh ? j.engines.dsh : null;
        } catch {}
        let sha;
        try { sha = crypto.createHash('sha256').update(fs.readFileSync(w)).digest('hex'); } catch { continue; }
        profs.push({ profile: name, worker: w, version, enginesDsh, sha });
      }
    } catch { /* no profiles dir */ }

    // 只有「版本比自带新」才算需要同步；旧版本/同版本哈希不同只提示，不算失败（也避免误降级）
    const newer = profs.filter((p) => {
      if (p.sha === bundledSha) return false;
      if (!bundledVer) return true;
      if (!p.version || !/^\d/.test(p.version)) return false; // 候选版本未知：不自动当新版
      return verCmp(p.version, bundledVer) > 0;
    });
    const unknownVer = profs.filter((p) => p.sha !== bundledSha && bundledVer && (!p.version || !/^\d/.test(p.version)));
    if (unknownVer.length) console.log('  ⚠️ 版本无法比较的 profile worker（不会自动同步）: ' + unknownVer.map((p) => p.profile + ' v' + (p.version || '?')).join(', '));
    check('profile 里没有比自带更新的 worker（有则跑 sync-worker --apply）', newer.length === 0, newer.map((p) => p.profile + ' v' + p.version).join(', '));
    if (profs.length === 0) console.log('  ⏭  没找到任何 profile 里的 dsh-ops worker');
    else {
      console.log('  profile worker: ' + profs.map((p) => p.profile + ' v' + (p.version || '?')).join(' / ') + '；自带 v' + (bundledVer || '?'));
      const sameVerDiff = profs.filter((p) => p.sha !== bundledSha && bundledVer && p.version && verCmp(p.version, bundledVer) === 0);
      if (sameVerDiff.length) console.log('  ⚠️ 同版本但哈希不同（不会自动覆盖）: ' + sameVerDiff.map((p) => p.profile).join(', '));
      const older = profs.filter((p) => p.sha !== bundledSha && bundledVer && p.version && verCmp(p.version, bundledVer) < 0);
      if (older.length) console.log('  ℹ️ 旧版本 profile worker（不会降级同步）: ' + older.map((p) => p.profile + ' v' + p.version).join(', '));
    }

    // 6b. 当前 DSH 版本 vs profile dsh-ops 的 engines.dsh（只提示，不判失败：skill 自带 worker 不依赖插件门禁）
    let dshVer = null;
    if (wantDshVer) {
      const r = R[idx.dshVer];
      const v = (r && r.stdout ? r.stdout : '').trim();
      if (/^\d+\.\d+\.\d+/.test(v)) dshVer = v;
    }
    const ranges = [...new Set(profs.map((p) => p.enginesDsh).filter(Boolean))];
    if (dshVer && ranges.length) {
      // semver-lite：支持 >= / <= / > / < / =（含 -rc.N 这类预发布号）与 ^ / ~
      const parseVer = (v) => {
        const m = String(v).trim().match(/^v?(\d+)\.(\d+)\.(\d+)(?:-([0-9A-Za-z.-]+))?/);
        return m ? { nums: [+m[1], +m[2], +m[3]], pre: m[4] || null } : null;
      };
      const verCmp = (a, b) => {
        const A = parseVer(a), B = parseVer(b);
        if (!A || !B) return null;
        for (let i = 0; i < 3; i++) if (A.nums[i] !== B.nums[i]) return A.nums[i] - B.nums[i];
        if (!A.pre && !B.pre) return 0;
        if (!A.pre) return 1;
        if (!B.pre) return -1;
        const pa = A.pre.split('.'), pb = B.pre.split('.');
        for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
          if (pa[i] === undefined) return -1;
          if (pb[i] === undefined) return 1;
          const na = /^\d+$/.test(pa[i]) ? Number(pa[i]) : pa[i];
          const nb = /^\d+$/.test(pb[i]) ? Number(pb[i]) : pb[i];
          if (na === nb) continue;
          if (typeof na === 'number' && typeof nb === 'number') return na - nb;
          if (typeof na === 'number') return -1;
          if (typeof nb === 'number') return 1;
          return String(na).localeCompare(String(nb));
        }
        return 0;
      };
      const supports = (ver, range) => String(range).split('||').map((s) => s.trim()).some((tok) => {
        if (!tok) return false;
        if (tok === '*') return true;
        if (tok.startsWith('^') || tok.startsWith('~')) return ver.startsWith(tok.slice(1).split('.').slice(0, 2).join('.'));
        return tok.split(/\s+/).every((c) => {
          const m = c.match(/^(>=|<=|>|<|=)?(.+)$/);
          if (!m) return false;
          const op = m[1] || '=', d = verCmp(ver, m[2]);
          if (d === null) return false;
          return op === '>=' ? d >= 0 : op === '<=' ? d <= 0 : op === '>' ? d > 0 : op === '<' ? d < 0 : d === 0;
        });
      });
      const bad = ranges.filter((r) => !supports(dshVer, r));
      if (bad.length) {
        console.log('  ⚠️ DSH 适配：当前 DSH ' + dshVer + ' 不在 profile dsh-ops 的 engines.dsh 范围内（' + bad.join(' ; ') + '）');
        console.log('     skill 自带 worker 是独立 exe，不依赖 DSH 插件门禁，读文档仍可用；但 profile 里的 dsh-ops 插件可能被新版 DSH 判不兼容，需等 dsh-ops 出新版再同步 worker。');
      } else {
        console.log('  DSH 适配：当前 DSH ' + dshVer + ' 与 profile dsh-ops 的 engines.dsh 相符');
      }
    } else {
      console.log('  ⏭  DSH 版本或 dsh-ops engines 未知，跳过版本适配检查');
    }
  }
} catch (e) {
  fail++;
  fails.push('致命错误: ' + (e && e.stack ? e.stack : e));
  console.log('  ❌ 致命错误: ' + (e && e.message ? e.message : e));
}

console.log('\n== 结果: ' + pass + ' 通过, ' + fail + ' 失败 ==');
if (fail > 0) {
  fails.forEach((f) => console.log('  - ' + f));
  process.exit(1);
}
