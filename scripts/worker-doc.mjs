/**
 * worker-doc.mjs — bridge to the bundled dsh-ops native parser
 * (works without enabling the dsh-ops plugin)
 *
 * dsh-ops ships a Rust document parser at runtime/<platform>-<arch>/dsh-ops-worker(.exe).
 * The copy under scripts/bin is a standalone executable; it returns docx tables with
 * table/row/cell coordinates.
 *
 * License: dsh-ops is MIT; see scripts/bin/licenses/.
 *
 * Protocol: one JSON line on stdin -> one JSON line on stdout. Required fields:
 *   root (workspace boundary), scope, tool (read_docx | read_pdf | read_table),
 *   read_only: true, args { path, offset?, limit?, ... }.
 * The worker and this module never write user files.
 */
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

// 本模块所在目录 → 技能目录
const HERE = path.dirname(fileURLToPath(import.meta.url));

/**
 * worker 可执行文件。顺序：
 *   1 技能自带的 bin/dsh-ops-worker.exe（推荐，完全独立，卸载 ops 也不影响）
 *   2 dsh-ops 包里的原件（回退，技能升级时 bin 可能还没同步）
 *
 * 自带的那份来自 dsh-ops 0.5.13，MIT 许可，副本许可见 scripts/bin/licenses/。
 * SHA256 记录在 scripts/bin/provenance.json，可与上游核对。
 */
function workerFileName() {
  return process.platform === 'win32' ? 'dsh-ops-worker.exe' : 'dsh-ops-worker';
}

/**
 * 动态生成 worker 候选路径（不再写死 desktop/webd profile 名）：
 *   1 技能自带的 bin/dsh-ops-worker.exe（优先，独立于 ops）
 *   2 环境变量 DSH_OPS_WORKER_BIN（显式指定）
 *   3 <DSH_HOME>/profiles/<任意 profile>/node_modules/dsh-ops/runtime/<platform>-<arch>/dsh-ops-worker
 * 其中 DSH_HOME 取环境变量，缺省 ~/.dsh。
 */
export function listWorkerCandidates() {
  const out = [path.join(HERE, 'bin', workerFileName())];
  if (process.env.DSH_OPS_WORKER_BIN) out.push(process.env.DSH_OPS_WORKER_BIN);
  const dshHome = process.env.DSH_HOME || path.join(os.homedir(), '.dsh');
  const profilesDir = path.join(dshHome, 'profiles');
  const platformDir = `${process.platform}-${process.arch}`;
  try {
    for (const name of fs.readdirSync(profilesDir)) {
      const p = path.join(profilesDir, name, 'node_modules', 'dsh-ops', 'runtime', platformDir, workerFileName());
      if (fs.existsSync(p)) out.push(p);
    }
  } catch {
    /* profiles 目录不存在 → 只剩自带与显式路径 */
  }
  return [...new Set(out)];
}

export function findWorker() {
  if (process.env.READ_DOC_NO_WORKER === '1') return null;
  for (const p of listWorkerCandidates()) {
    if (fs.existsSync(p)) return p;
  }
  return null;
}

/**
 * 调 worker。
 * @returns {{ok:true, data:object} | {ok:false, reason:string, workerMissing?:boolean}}
 */
export function callWorker(workerPath, tool, filePath, opts = {}) {
  const { offset = 1, limit = 200 } = opts;

  // root 用文件所在目录：worker 用它做路径边界检查
  const root = path.dirname(path.resolve(filePath));

  const req = {
    root,
    scope: 'read-documents-skill',
    tool,
    read_only: true,
    args: {
      path: path.resolve(filePath),
      offset,
      limit,
    },
  };

  // 走文件 fd 而不是 stdio:'pipe'——Windows 沙箱里子进程管道可能报 EPERM。
  // 请求 json 写进临时文件当 stdin，stdout/stderr 各重定向到临时文件，读完即删。
  const stamp = process.pid + '-' + Date.now() + '-' + Math.random().toString(36).slice(2, 8);
  const inFile = path.join(os.tmpdir(), 'read-doc-in-' + stamp + '.json');
  const outFile = path.join(os.tmpdir(), 'read-doc-out-' + stamp + '.json');
  const errFile = path.join(os.tmpdir(), 'read-doc-err-' + stamp + '.txt');
  let fds = null;
  let run;
  let stdout = '';
  let stderr = '';
  try {
    fs.writeFileSync(inFile, JSON.stringify(req), 'utf8');
    fds = {
      i: fs.openSync(inFile, 'r'),
      o: fs.openSync(outFile, 'w'),
      e: fs.openSync(errFile, 'w'),
    };
    run = spawnSync(workerPath, [], {
      stdio: [fds.i, fds.o, fds.e],
      timeout: 120000,
    });
    for (const k of ['i', 'o', 'e']) {
      try { fs.closeSync(fds[k]); } catch { /* ignore */ }
      fds[k] = null;
    }
    stdout = fs.existsSync(outFile) ? fs.readFileSync(outFile, 'utf8') : '';
    stderr = fs.existsSync(errFile) ? fs.readFileSync(errFile, 'utf8') : '';
  } catch (e) {
    if (fds) for (const k of ['i', 'o', 'e']) { if (fds[k] != null) { try { fs.closeSync(fds[k]); } catch {} } }
    for (const f of [inFile, outFile, errFile]) { try { fs.unlinkSync(f); } catch {} }
    return { ok: false, reason: 'worker 调用失败: ' + e.message };
  }
  for (const f of [inFile, outFile, errFile]) { try { fs.unlinkSync(f); } catch {} }

  if (run.error) {
    return { ok: false, reason: 'worker 调用失败: ' + run.error.message };
  }

  const out = String(stdout || '').trim();
  if (!out) {
    return {
      ok: false,
      reason:
        'worker 没有输出（退出码 ' + run.status + '）\nstderr:\n' + (stderr || '(空)'),
    };
  }

  let data;
  try {
    data = JSON.parse(out);
  } catch (e) {
    return { ok: false, reason: 'worker 输出不是合法 JSON: ' + e.message };
  }

  // status 可能是 completed / partial（如遇到嵌套表、不支持的算子）。
  // ⚠️ partial 也会带 error 字段，但它已经拿到的 items 是有效数据，不能丢。
  //    只有 status === 'error' 才是彻底失败。
  if (data.status === 'error') {
    const err = data.error || {};
    let reason = (err.code || 'ERROR') + ': ' + (err.message || '(无消息)');
    if (err.nextAction) reason += '\n  建议: ' + err.nextAction;
    return { ok: false, reason, code: err.code };
  }

  if (data.status === 'partial') {
    // 保留数据，同时把「没读全」这件事告诉上层
    const err = data.error || {};
    return {
      ok: true,
      data,
      partial: true,
      partialReason: (err.code || 'PARTIAL') + ': ' + (err.message || '部分内容未解析'),
    };
  }

  return { ok: true, data };
}

/** worker 能处理哪些扩展名 */
export const WORKER_EXTS = new Set(['.docx', '.csv', '.tsv']);
