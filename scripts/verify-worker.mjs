#!/usr/bin/env node
/**
 * verify-worker.mjs — verify the bundled dsh-ops worker against its provenance record
 * and optionally against an independently obtained upstream worker binary.
 *
 * Usage:
 *   node scripts/verify-worker.mjs
 *   node scripts/verify-worker.mjs --upstream <path-to-upstream-dsh-ops-worker.exe>
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const BIN = path.join(HERE, 'bin', 'dsh-ops-worker.exe');
const PROV = path.join(HERE, 'bin', 'provenance.json');

function sha256(file) {
  return crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
}

function fail(message) {
  console.error('FAIL: ' + message);
  process.exit(1);
}

let prov;
try {
  prov = JSON.parse(fs.readFileSync(PROV, 'utf8'));
} catch (e) {
  fail('cannot read provenance.json: ' + e.message);
}
if (!fs.existsSync(BIN)) fail('bundled worker not found: ' + BIN);

const actual = sha256(BIN);
console.log('bundled worker: ' + BIN);
console.log('provenance: version=' + prov.version + ' target=' + prov.target + ' sha256=' + prov.sha256);
console.log('actual sha256: ' + actual);
if (actual !== prov.sha256) fail('bundled worker hash does not match provenance.json');

const upIdx = process.argv.indexOf('--upstream');
if (upIdx >= 0) {
  const upstream = process.argv[upIdx + 1];
  if (!upstream) fail('--upstream requires a path');
  if (!fs.existsSync(upstream)) fail('upstream worker not found: ' + upstream);
  const upSha = sha256(upstream);
  console.log('upstream sha256: ' + upSha);
  if (upSha !== actual) fail('upstream worker hash does not match the bundled worker');
  console.log('OK: bundled worker matches provenance.json and the supplied upstream worker.');
} else {
  console.log('OK: bundled worker matches provenance.json.');
  console.log('Independent check: download dsh-ops ' + prov.version + ' tgz + SHA256SUMS from');
  console.log('  https://github.com/T-Auto/dsh-ops/releases/tag/v' + prov.version);
  console.log('verify the tgz hash, extract package/runtime/win32-x64/dsh-ops-worker.exe, then rerun:');
  console.log('  node scripts/verify-worker.mjs --upstream <extracted-dsh-ops-worker.exe>');
}
