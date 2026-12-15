/**
 * 在线更新：从 update.json 清单检查/下载/解压更新包。
 *
 * 更新包只允许覆盖程序文件（server.js / package.json / launcher.py / lib/ / public/ / shell/），
 * 绝不碰 data/（数据）、config/（登录态与账号）、node_modules、runtime、logs。
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { APP_ROOT } = require('./paths');

const ALLOW_FILES = ['server.js', 'package.json', 'launcher.py'];
const ALLOW_DIRS = ['lib/', 'public/', 'shell/'];
const SKIP_RE = /\.bak|\.pyc$|\.log$|__pycache__/;

function currentVersion() {
  try {
    return String(JSON.parse(fs.readFileSync(path.join(APP_ROOT, 'package.json'), 'utf8')).version || '0.0.0');
  } catch (e) {
    return '0.0.0';
  }
}

function cmpVer(a, b) {
  const pa = String(a || '0').replace(/^v/i, '').split('.').map(x => parseInt(x, 10) || 0);
  const pb = String(b || '0').replace(/^v/i, '').split('.').map(x => parseInt(x, 10) || 0);
  const n = Math.max(pa.length, pb.length);
  for (let i = 0; i < n; i++) {
    const d = (pa[i] || 0) - (pb[i] || 0);
    if (d) return d > 0 ? 1 : -1;
  }
  return 0;
}

function resolveUrl(base, rel) {
  if (!rel) return '';
  if (/^https?:/i.test(rel) || /^file:/i.test(rel) || /^[A-Za-z]:[\\/]/.test(rel)) return rel;
  try { return new URL(rel, base).toString(); } catch (e) { return rel; }
}

async function fetchBuf(url, timeoutMs) {
  const raw = String(url || '').trim();
  if (!raw) throw new Error('地址为空');
  if (/^file:/i.test(raw)) return fs.promises.readFile(decodeURIComponent(raw.replace(/^file:(\/\/)?/i, '')));
  if (/^[A-Za-z]:[\\/]/.test(raw) || raw.startsWith('/') || raw.startsWith('\\')) return fs.promises.readFile(raw);
  if (!/^https?:/i.test(raw)) return fs.promises.readFile(path.join(APP_ROOT, raw));
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs || 20000);
  try {
    const r = await fetch(raw, { signal: ctrl.signal, headers: { 'User-Agent': 'douyin-compass-updater' } });
    if (!r.ok) throw new Error('HTTP ' + r.status);
    return Buffer.from(await r.arrayBuffer());
  } catch (e) {
    if (e.name === 'AbortError') throw new Error('网络超时');
    throw new Error('网络错误：' + e.message);
  } finally {
    clearTimeout(timer);
  }
}

async function check(url) {
  const cur = currentVersion();
  let man;
  try {
    man = JSON.parse((await fetchBuf(url, 15000)).toString('utf8'));
  } catch (e) {
    return { ok: false, current: cur, error: '读取更新清单失败：' + e.message };
  }
  const latest = String(man.version || '').trim();
  if (!latest) return { ok: false, current: cur, error: '更新清单缺少版本号' };
  const files = Array.isArray(man.files) ? man.files.map(x => String(x || '').replace(/\\/g, '/')).filter(Boolean) : [];
  const bases = Array.isArray(man.bases) ? man.bases.filter(Boolean) : (man.base ? [String(man.base)] : []);
  return {
    ok: true,
    current: cur,
    latest,
    hasUpdate: cmpVer(latest, cur) > 0,
    notes: String(man.notes || ''),
    url: resolveUrl(url, man.url || man.zipUrl || ''),
    files,
    bases,
    sha256: String(man.sha256 || ''),
    size: Number(man.size) || 0,
    builtAt: String(man.builtAt || ''),
  };
}

function isAllowedRel(rel) {
  if (!rel || rel.split('/').some(seg => seg === '..' || seg === '.' || seg === '')) return false;
  const allowed = ALLOW_FILES.includes(rel) || ALLOW_DIRS.some(d => rel.startsWith(d));
  return allowed && !SKIP_RE.test(rel);
}

async function applyFiles(info) {
  const bases = info.bases.length ? info.bases : [];
  if (!bases.length) throw new Error('更新清单缺少文件下载地址（bases / base）');
  let base = null;
  // 取第一个能连通的文件源（默认 jsDelivr，失败回退 GitHub raw）
  for (const b of bases) {
    try {
      const probe = String(b).replace(/\/+$/, '') + '/package.json';
      await fetchBuf(probe, 12000);
      base = String(b).replace(/\/+$/, '');
      break;
    } catch (e) { /* try next base */ }
  }
  if (!base) throw new Error('所有更新源都无法访问（请检查网络）');
  let updated = 0;
  const done = [];
  for (const rel of info.files) {
    if (!isAllowedRel(rel)) continue;
    const buf = await fetchBuf(base + '/' + rel.split('/').map(encodeURIComponent).join('/'), 60000);
    const dest = path.join(APP_ROOT, ...rel.split('/'));
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.writeFileSync(dest, buf);
    updated++;
    done.push(rel);
  }
  if (!updated) throw new Error('更新清单里没有可更新的程序文件');
  return { ok: true, updated, files: done, latest: info.latest, needRestart: true };
}

function detectRootPrefix(files) {
  const paths = files.map(f => String(f.path || '').replace(/\\/g, '/'));
  if (paths.some(p => ALLOW_FILES.includes(p.split('/')[0]))) return '';
  const segs = new Set(paths.map(p => p.split('/')[0]).filter(Boolean));
  if (segs.size === 1) {
    const seg = [...segs][0];
    if (paths.some(p => p === seg + '/server.js' || p.startsWith(seg + '/lib/'))) return seg + '/';
  }
  return '';
}

async function applyFrom(url) {
  const info = await check(url);
  if (!info.ok) throw new Error(info.error);
  if (!info.hasUpdate) return { ok: true, alreadyLatest: true, version: info.current, updated: 0 };
  // 方式 A：清单列文件清单 + 文件源（jsDelivr / raw.githubusercontent，免 zip、国内可访问）
  if (info.files && info.files.length) return applyFiles(info);
  // 方式 B：清单给 zip 地址（GitHub archive / Release 资产）
  if (!info.url) throw new Error('更新清单缺少下载地址（files 或 url）');

  const buf = await fetchBuf(info.url, 180000);
  if (info.sha256) {
    const h = crypto.createHash('sha256').update(buf).digest('hex');
    if (h.toLowerCase() !== info.sha256.toLowerCase()) throw new Error('更新包校验失败（sha256 不一致）');
  }

  let unzipper;
  try { unzipper = require('unzipper'); } catch (e) { throw new Error('缺少解压组件 unzipper，无法安装更新'); }
  const dir = await unzipper.Open.buffer(buf);
  const prefix = detectRootPrefix(dir.files);
  let updated = 0;
  const done = [];
  for (const f of dir.files) {
    if (f.type !== 'File') continue;
    let rel = String(f.path || '').replace(/\\/g, '/');
    if (prefix && rel.startsWith(prefix)) rel = rel.slice(prefix.length);
    if (!rel || rel.split('/').some(seg => seg === '..' || seg === '.' || seg === '')) continue;
    const allowed = ALLOW_FILES.includes(rel) || ALLOW_DIRS.some(d => rel.startsWith(d));
    if (!allowed || SKIP_RE.test(rel)) continue;
    const dest = path.join(APP_ROOT, ...rel.split('/'));
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    const content = await f.buffer();
    fs.writeFileSync(dest, content);
    updated++;
    done.push(rel);
  }
  if (!updated) throw new Error('更新包里没有可更新的程序文件');
  return { ok: true, updated, files: done, latest: info.latest, needRestart: true };
}

module.exports = { currentVersion, cmpVer, check, applyFrom, fetchBuf, ALLOW_FILES, ALLOW_DIRS };
