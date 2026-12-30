#!/usr/bin/env node
/**
 * sync-worker.mjs —— 检查 / 同步技能自带的 dsh-ops worker 与 profile 里 dsh-ops 的版本
 *
 * 默认只读：对比 SHA256 + 版本号，只报告，不动任何文件。
 * --apply：仅当 profile 里有比自带版本**更新**的 worker（按 provenance.version 比较）时，
 *          备份旧 exe、复制新的进来，并更新 scripts/bin/provenance.json。
 *          旧版本或同版本不同哈希的 profile worker 一律不同步（避免降级/误覆盖）。
 *
 * 为什么只比 SHA256、不看 --version：worker 的 --version 字符串可能滞后于包版本，
 * 不能单独当版本判据；版本以 provenance.version / package.json 为准。
 */
import { spawnSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const BIN_DIR = path.join(HERE, 'bin');
const workerName = process.platform === 'win32' ? 'dsh-ops-worker.exe' : 'dsh-ops-worker';
const bundled = path.join(BIN_DIR, workerName);
const provFile = path.join(BIN_DIR, 'provenance.json');
const argv = process.argv.slice(2);
const APPLY = argv.includes('--apply');

function sha256(file) {
  return crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
}

function listProfileWorkers() {
  const dshHome = process.env.DSH_HOME || path.join(os.homedir(), '.dsh');
  const profilesDir = path.join(dshHome, 'profiles');
  const platformDir = `${process.platform}-${process.arch}`;
  const out = [];
  try {
    for (const name of fs.readdirSync(profilesDir)) {
      const pkg = path.join(profilesDir, name, 'node_modules', 'dsh-ops');
      const pkgJson = path.join(pkg, 'package.json');
      const w = path.join(pkg, 'runtime', platformDir, workerName);
      const prov = path.join(pkg, 'runtime', platformDir, 'provenance.json');
      if (!fs.existsSync(w)) continue;
      let version = '(unknown)';
      try { version = JSON.parse(fs.readFileSync(pkgJson, 'utf8')).version || version; } catch {}
      let provVersion = null;
      try { provVersion = JSON.parse(fs.readFileSync(prov, 'utf8')).version || null; } catch {}
      out.push({ profile: name, worker: w, version, provVersion, sha: sha256(w), size: fs.statSync(w).size });
    }
  } catch { /* no profiles dir */ }
  return out;
}

if (!fs.existsSync(bundled)) {
  console.error('自带 worker 不存在: ' + bundled);
  process.exit(1);
}
const bundledSha = sha256(bundled);
const bundledSize = fs.statSync(bundled).size;
let bundledProv = null;
try { bundledProv = JSON.parse(fs.readFileSync(provFile, 'utf8')); } catch {}

console.log('自带 worker: ' + bundled);
console.log('  大小 ' + bundledSize + ' B   sha256 ' + bundledSha);
console.log('  provenance: ' + (bundledProv ? JSON.stringify(bundledProv) : '(缺失/无法解析)'));

const profiles = listProfileWorkers();
if (profiles.length === 0) {
  console.log('\n没找到任何 profile 里的 dsh-ops worker（可能 DSH_HOME 不对，或没装 dsh-ops）。');
  process.exit(0);
}

let diffCount = 0;
let newerCount = 0;
let newest = null;
// 包版本比较（0.5.10 > 0.5.8；按数字段比，不能按字典序）
const verCmp = (a, b) => {
  const pa = String(a).split('.').map(Number), pb = String(b).split('.').map(Number);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const x = pa[i] || 0, y = pb[i] || 0;
    if (x !== y) return x - y;
  }
  return 0;
};
const bundledVer = bundledProv && bundledProv.version ? String(bundledProv.version) : null;
for (const p of profiles) {
  const same = p.sha === bundledSha;
  let relation = '一致';
  if (!same) {
    if (!bundledVer) relation = '不一致（自带版本未知，按新版候选处理）';
    else if (!p.version || !/^\d/.test(p.version)) relation = '版本未知（不会自动同步）';
    else if (verCmp(p.version, bundledVer) > 0) relation = '比自带新';
    else if (verCmp(p.version, bundledVer) < 0) relation = '比自带旧（不同步，避免降级）';
    else relation = '同版本但哈希不同（不自动覆盖）';
  }
  console.log('\nprofile ' + p.profile + ':');
  console.log('  dsh-ops 版本 ' + p.version + (p.provVersion ? '（worker provenance ' + p.provVersion + '）' : ''));
  console.log('  worker ' + p.worker);
  console.log('  大小 ' + p.size + ' B   sha256 ' + p.sha);
  console.log('  与自带那份: ' + relation);
  if (!same) {
    diffCount++;
    const isNewer = !bundledVer
      ? true
      : !!(p.version && /^\d/.test(p.version) && verCmp(p.version, bundledVer) > 0);
    if (isNewer) {
      newerCount++;
      if (!newest || verCmp(p.version, newest.version) > 0) newest = p;
    }
  }
}

if (newerCount === 0) {
  if (diffCount === 0) console.log('\n结论: 全部一致，无需同步。');
  else console.log('\n结论: 有 ' + diffCount + ' 份 profile worker 与自带不同，但没有比自带更新的版本（不会降级覆盖）；无需同步。');
  process.exit(0);
}

console.log('\n结论: 有 ' + newerCount + ' 份 profile worker 比自带新（旧版本不同步，避免降级）。');
if (!APPLY) {
  console.log('这是只读检查，未改动任何文件。确认要同步请加 --apply。');
  process.exit(0);
}

if (!newest) {
  console.log('没有可用的新版候选，退出。');
  process.exit(1);
}

// 同步前备份旧 exe（带时间戳）
const ts = new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14);
const backupDir = path.join(os.tmpdir(), 'read-doc-worker-bak-' + ts);
fs.mkdirSync(backupDir, { recursive: true });
const backupExe = path.join(backupDir, workerName);
fs.copyFileSync(bundled, backupExe);
fs.copyFileSync(provFile, path.join(backupDir, 'provenance.json'));

// 原子替换：先写临时文件再 rename
const tmp = bundled + '.new-' + process.pid;
fs.copyFileSync(newest.worker, tmp);
fs.renameSync(tmp, bundled);

// 更新 provenance.json：优先读 profile 的 provenance，缺了就用包版本拼
let newProv = null;
const profProv = path.join(path.dirname(newest.worker), 'provenance.json');
try { newProv = JSON.parse(fs.readFileSync(profProv, 'utf8')); } catch {}
if (!newProv) {
  newProv = {
    version: newest.version,
    target: `${process.platform}-${process.arch}`,
    executable: workerName,
    sha256: sha256(bundled),
    source: 'synced from profile ' + newest.profile,
  };
}
// 以实际落盘的新 exe 为准重算 sha256，不盲信来源 provenance 里的旧摘要
newProv.sha256 = sha256(bundled);
fs.writeFileSync(provFile, JSON.stringify(newProv, null, 2) + '\n', 'utf8');

console.log('\n已同步: ' + newest.profile + ' (' + newest.version + ') → 自带 worker');
console.log('旧 exe 备份: ' + backupExe);
console.log('新 sha256: ' + sha256(bundled));
console.log('provenance.json 已更新: ' + JSON.stringify(newProv));
