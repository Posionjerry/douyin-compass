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

// 有些 Windows 机器（带公司代理 / 证书检查）上 Node 默认 CA 链不完整，合并系统证书库再请求
try {
  const tls = require('tls');
  if (typeof tls.setDefaultCACertificates === 'function' && typeof tls.getCACertificates === 'function') {
    const sys = tls.getCACertificates('system') || [];
    if (sys.length) tls.setDefaultCACertificates([...tls.rootCertificates, ...sys]);
  }
} catch (e) {}

const ALLOW_FILES = ['server.js', 'package.json', 'launcher.py', '使用说明.md'];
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

// jsDelivr 主节点 cdn.jsdelivr.net 对 @main 的解析结果缓存 12 小时（s-maxage=43200），
// 长期指向旧提交。备用节点（Fastly/Gcore/腾讯云）各自独立缓存，发版后首次请求即是最新，
// 实测能把「看到新版本」从 12 小时缩短到秒级。都加入候选，取版本最高的那个。
const JSDELIVR_MIRRORS = ['cdn.jsdelivr.net', 'fastly.jsdelivr.net', 'gcore.jsdelivr.net', 'testingcf.jsdelivr.net'];
// 国内可用的 GitHub 原始文件短缓存镜像（实测 60~300 秒缓存），补上它们不再被 jsDelivr 12h 卡住
const GH_PROXIES = ['https://ghproxy.net/', 'https://gh-proxy.com/', 'https://ghfast.top/'];

function manifestCandidates(url) {
  const list = [url];
  const u = String(url || '');
  let m = u.match(/(?:cdn|fastly|gcore|testingcf)\.jsdelivr\.net\/gh\/([^/@]+)\/([^@/]+)@([^/]+)\/(.+)$/);
  if (m) {
    const [, owner, repo, ref, path] = m;
    for (const host of JSDELIVR_MIRRORS) list.push(`https://${host}/gh/${owner}/${repo}@${ref}/${path}`);
    // @latest 的解析缓存与 @main 分开，可多一个刷新窗口（仍属 CDN 缓存，优先级低）
    list.push(`https://cdn.jsdelivr.net/gh/${owner}/${repo}@latest/${path}`);
    const rawUrl = `https://raw.githubusercontent.com/${owner}/${repo}/${ref}/${path}`;
    list.push(rawUrl);
    list.push(`https://github.com/${owner}/${repo}/raw/${ref}/${path}`);
    for (const p of GH_PROXIES) list.push(p + rawUrl);
  }
  m = u.match(/raw\.githubusercontent\.com\/([^/]+)\/([^/]+)\/([^/]+)\/(.+)$/);
  if (m) {
    const [, owner, repo, ref, path] = m;
    for (const host of JSDELIVR_MIRRORS) list.push(`https://${host}/gh/${owner}/${repo}@${ref}/${path}`);
    for (const p of GH_PROXIES) list.push(p + u);
  }
  return [...new Set(list.filter(Boolean))];
}

// jsDelivr 对分支/标签（@main / @latest 等）的解析结果缓存 12 小时。
// 原始 GitHub 地址、代理镜像和 commit sha 不受这个缓存影响，判断版本时优先采信它们。
function isSlowCachedSource(cand) {
  return /jsdelivr\.net\/gh\/.+@(?:main|master|latest|refs\/)/i.test(String(cand || ''));
}

async function check(url) {
  const cur = currentVersion();
  const cands = manifestCandidates(url);
  // CDN（jsDelivr）会缓存 update.json，导致客户端一直看到旧版本、误判「已是最新」。
  // 检查时给清单 URL 加一个随机 query，强制每次回源拿最新；用户配置的地址不变。
  const bust = Date.now();
  const results = await Promise.all(cands.map(async (cand) => {
    try {
      const fetched = /^https?:/i.test(cand)
        ? cand + (cand.includes('?') ? '&' : '?') + '_t=' + bust
        : cand;
      const m = JSON.parse((await fetchBuf(fetched, 9000)).toString('utf8'));
      const v = String(m.version || '').trim();
      if (!v) return null;
      return { cand, man: m };
    } catch (e) { return null; }
  }));
  const valid = results.filter(Boolean);
  if (!valid.length) return { ok: false, current: cur, error: '无法连接更新服务（网络不可用时可在 GitHub 手动下载）' };
  const vOf = (x) => String(x.man.version || '').trim();
  const versions = [...new Set(valid.map(vOf))];
  const failed = results.length - valid.length;
  // 短缓存源（GitHub 原始/代理镜像）只要有一个成功，就以它们为准；
  // 只有 12h 缓存的 jsDelivr 分支源时才算「无法确认是否最新」。
  const trusted = valid.filter((x) => !isSlowCachedSource(x.cand));
  const trustedVersions = [...new Set(trusted.map(vOf))];
  const staleSuspect = trusted.length ? (trustedVersions.length > 1) : true;
  // 取版本号最高的源；同为最高时优先用短缓存源
  valid.sort((a, b) => cmpVer(vOf(b), vOf(a)));
  const maxV = vOf(valid[0]);
  const picked = valid.find((x) => vOf(x) === maxV && !isSlowCachedSource(x.cand)) || valid[0];
  const { cand: source, man } = picked;
  const latest = String(man.version || '').trim();
  const files = Array.isArray(man.files) ? man.files.map(x => String(x || '').replace(/\\/g, '/')).filter(Boolean) : [];
  const bases = Array.isArray(man.bases) ? man.bases.filter(Boolean) : (man.base ? [String(man.base)] : []);
  return {
    ok: true,
    current: cur,
    latest,
    hasUpdate: cmpVer(latest, cur) > 0,
    currentNewer: cmpVer(cur, latest) > 0,
    staleSuspect,
    sources: valid.map(x => ({ url: x.cand, version: String(x.man.version || '').trim(), commit: String(x.man.commit || '') })),
    sourceVersions: versions,
    sourcesFailed: failed,
    notes: String(man.notes || ''),
    url: resolveUrl(source || url, man.url || man.zipUrl || ''),
    files,
    bases,
    sha256: String(man.sha256 || ''),
    size: Number(man.size) || 0,
    builtAt: String(man.builtAt || ''),
    source,
    releaseUrl: String(man.releaseUrl || 'https://github.com/Posionjerry/douyin-compass'),
  };
}

function isAllowedRel(rel) {
  if (!rel || rel.split('/').some(seg => seg === '..' || seg === '.' || seg === '')) return false;
  const allowed = ALLOW_FILES.includes(rel) || ALLOW_DIRS.some(d => rel.startsWith(d));
  return allowed && !SKIP_RE.test(rel);
}

function pickBase(basesMapped) {
  const bases = basesMapped.some(b => /^file:|^[A-Za-z]:/.test(b)) ? basesMapped : basesMapped;
  return bases;
}

async function applyFiles(info, report, isCancelled) {
  const bases = info.bases.length ? info.bases : [];
  if (!bases.length) throw new Error('更新清单缺少文件下载地址（bases / base）');
  // 选一个 package.json 版本与清单一致的文件源（避免 CDN 缓存滞后拿到旧文件）
  let base = null;
  const candidates = [];
  for (const b of bases) candidates.push(String(b).replace(/\/+$/, ''));
  for (const b of candidates) {
    try {
      const probe = await fetchBuf(b + '/package.json', 12000);
      const pv = String(JSON.parse(probe.toString('utf8')).version || '');
      if (info.latest && pv && cmpVer(pv, info.latest) !== 0) continue;  // 该源还是旧版本，跳过
      base = b;
      break;
    } catch (e) { /* try next base */ }
  }
  if (!base) throw new Error('更新源还没同步到最新版本，请稍后重试（或检查网络）');
  const list = info.files.filter(isAllowedRel);
  if (!list.length) throw new Error('更新清单里没有可更新的程序文件');
  const bufs = new Array(list.length);
  let nextIdx = 0, finished = 0;
  const order = [base, ...candidates.filter(x => x !== base)];
  async function worker() {
    while (true) {
      if (isCancelled()) throw new Error('已取消更新');
      const i = nextIdx++;
      if (i >= list.length) return;
      const rel = list[i];
      let buf = null, lastErr = null;
      for (const b of order) {
        try {
          buf = await fetchBuf(b + '/' + rel.split('/').map(encodeURIComponent).join('/'), 60000);
          break;
        } catch (e) { lastErr = e; }
      }
      if (!buf) throw new Error('下载 ' + rel + ' 失败：' + (lastErr ? lastErr.message : '未知错误'));
      bufs[i] = [rel, buf];
      finished++;
      report('download', 4 + Math.round((finished / list.length) * 66),
        `下载更新包（${finished}/${list.length}）：${rel}`);
    }
  }
  await Promise.all(Array.from({ length: Math.min(6, list.length) }, worker));
  if (isCancelled()) throw new Error('已取消更新');
  report('verify', 78, '校验文件…');
  // 校验：新 package.json 必须是合法 JSON
  for (const [rel, buf] of bufs) {
    if (rel === 'package.json') {
      const nj = JSON.parse(buf.toString('utf8'));
      if (!nj.version) throw new Error('更新包校验失败：package.json 无版本号');
    }
  }
  if (isCancelled()) throw new Error('已取消更新');
  report('replace', 86, '替换程序…');
  const done = [];
  for (const [rel, buf] of bufs) {
    if (rel === 'package.json' && isCancelled()) throw new Error('已取消更新');
    const dest = path.join(APP_ROOT, ...rel.split('/'));
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.writeFileSync(dest, buf);
    done.push(rel);
  }
  report('restart', 100, '更新完成，正在启动新版…');
  return { ok: true, updated: done.length, files: done, latest: info.latest, needRestart: true };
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

async function applyFrom(url, opts) {
  opts = opts || {};
  const report = typeof opts.onProgress === 'function' ? opts.onProgress : function () {};
  const isCancelled = typeof opts.shouldCancel === 'function' ? opts.shouldCancel : function () { return false; };
  report('check', 2, '正在连接更新服务…');
  const info = await check(url);
  if (!info.ok) throw new Error(info.error);
  if (!info.hasUpdate) return { ok: true, alreadyLatest: true, version: info.current, updated: 0 };
  if (isCancelled()) throw new Error('已取消更新');
  // 方式 A：清单列文件清单 + 文件源（jsDelivr / raw.githubusercontent，免 zip、国内可访问）
  if (info.files && info.files.length) return applyFiles(info, report, isCancelled);
  // 方式 B：清单给 zip 地址（GitHub archive / Release 资产）
  if (!info.url) throw new Error('更新清单缺少下载地址（files 或 url）');

  report('download', 6, '下载更新包…');
  const buf = await fetchBuf(info.url, 180000);
  if (isCancelled()) throw new Error('已取消更新');
  report('download', 70, '更新包下载完成');
  report('verify', 80, '校验文件…');
  if (info.sha256) {
    const h = crypto.createHash('sha256').update(buf).digest('hex');
    if (h.toLowerCase() !== info.sha256.toLowerCase()) throw new Error('更新包校验失败（sha256 不一致）');
  }

  let unzipper;
  try { unzipper = require('unzipper'); } catch (e) { throw new Error('缺少解压组件 unzipper，无法安装更新'); }
  const dir = await unzipper.Open.buffer(buf);
  const prefix = detectRootPrefix(dir.files);
  const entries = [];
  for (const f of dir.files) {
    if (f.type !== 'File') continue;
    let rel = String(f.path || '').replace(/\\/g, '/');
    if (prefix && rel.startsWith(prefix)) rel = rel.slice(prefix.length);
    if (!isAllowedRel(rel)) continue;
    entries.push([rel, f]);
  }
  if (!entries.length) throw new Error('更新包里没有可更新的程序文件');
  if (isCancelled()) throw new Error('已取消更新');
  report('replace', 88, '替换程序…');
  let updated = 0;
  const done = [];
  for (const [rel, f] of entries) {
    const dest = path.join(APP_ROOT, ...rel.split('/'));
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.writeFileSync(dest, await f.buffer());
    updated++;
    done.push(rel);
  }
  report('restart', 100, '更新完成，正在启动新版…');
  return { ok: true, updated, files: done, latest: info.latest, needRestart: true };
}

module.exports = { currentVersion, cmpVer, check, applyFrom, fetchBuf, ALLOW_FILES, ALLOW_DIRS };
