/**
 * 抖店罗盘数据抓取软件 - 本地服务
 *
 * 店铺模型：一个登录态 + 罗盘「切换数据视角」可访问的多个店铺。
 * 每次抓取前会切到目标店铺，数据按店铺分别缓存。
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const express = require('express');
const XLSX = require('xlsx');
const { fetchExport, openExportSession, listShops } = require('./lib/fetcher');
const { fetchExtra } = require('./lib/extraFetcher');
const { parseExport, aggregate, mergeInto, sliceByDate, diffDates, CORE_METRICS,
  METRIC_AGG, RATIO_METRICS, RAW_ONLY_METRICS, SUMMABLE_METRICS } = require('./lib/excel');
// 入库前自动校验：三口径对不上 / 缺列 / 日期抓串 → 直接报失败，不写库
const { validateSales, validateExtra, describe: describeBad } = require('./lib/validate');
const { parseGeneric } = require('./lib/genericExcel');
const { manualFetch, confirmManual } = require('./lib/manualFetch');
const { fetchHistoryByApi } = require('./lib/historyApi');
const { acquire: acquireProfile, current: lockHolder } = require('./lib/profileLock');
const { launch, profilePath, detectBrowsers, hasCaptcha, detectLoginPage } = require('./lib/browser');
const { APP_ROOT: ROOT } = require('./lib/paths');
const { buildDailyWorkbook, saveDailyArchive, archiveDir, yearStart, todayStr } = require('./lib/archive');
const dataBackup = require('./lib/dataBackup');
const { saveDaily, loadDaily, listDates, loadRange, inferDataDate, summarize, summarizeTotal } = require('./lib/extraDaily');
const refundLib = require('./lib/refund');
const netReport = require('./lib/netReport');
const compositionLib = require('./lib/composition');
const { CARRIER_METRICS, carrierPivot } = require('./lib/carrier');
const { buildCarrierAoa, buildCarrierMonthlyAoa, styleCarrierSheet } = require('./lib/carrierExport');
const exportArchive = require('./lib/exportArchive');
exportArchive.init(ROOT);
// 飞瓜（第三方参考数据）：node 直连飞瓜 MCP，抓单场直播的流量/投放/商品明细
const feigua = require('./lib/feigua');
// 飞瓜全量指标导出（与即时生成脚本共用同一套列定义）
const feiguaExport = require('./lib/feiguaExport');

/**
 * 发一个导出文件给浏览器，同时留一份到「导出文件」里。
 * 统一走这里，才不会出现「有的导出留档、有的没留」。
 */
function sendExport(res, { buf, fname, kind, label, range, rows }) {
  const rec = exportArchive.record({ buf, fname, kind, label, range, rows });
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(fname)}`);
  res.setHeader('X-Export-Id', rec ? encodeURIComponent(rec.id) : '');
  res.end(buf);
  return rec;
}

/** 同 sendExport，但用于 CSV */
function sendExportCsv(res, { buf, fname, kind, label, range, rows }) {
  exportArchive.record({ buf, fname, kind, label, range, rows });
  res.setHeader('Content-Type', 'text/csv; charset=utf-8');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(fname)}`);
  res.end(buf);
}

const CONFIG_DIR = path.join(ROOT, 'config');
const CACHE_DIR = path.join(ROOT, 'data', 'cache');
const SHOPS_FILE = path.join(CONFIG_DIR, 'shops.json');
// Electron 壳（shell/main.js）用 DC_PORT 指定端口并 loadURL 到这个端口，
// 但这里以前只认 PORT —— 设 DC_PORT 起测试实例时，窗口去连 5199、服务却仍监听 5178，
// 结果和正式实例抢端口把它挤掉（2026-12-10 踩到，正式实例直接没了）。两个都认，DC_PORT 优先。
const PORT = Number(process.env.DC_PORT || process.env.PORT) || 5178;
const PROFILE_KEY = 'default';

fs.mkdirSync(CONFIG_DIR, { recursive: true });
fs.mkdirSync(CACHE_DIR, { recursive: true });

const app = express();
app.use(express.json({ limit: '2mb' }));
// 打包后 public 在只读快照里，直接读进内存吐出去。
// 但开发时经常改界面，若只在启动时读一次，改完必须重启才生效（踩过这个坑），
// 所以按文件 mtime 缓存：文件没变就复用内存，改了就下次请求自动重读。
const INDEX_PATH = path.join(__dirname, 'public', 'index.html');
let _htmlCache = null, _htmlMtime = 0;
function indexHtml() {
  try {
    const st = fs.statSync(INDEX_PATH);
    if (!_htmlCache || st.mtimeMs !== _htmlMtime) {
      _htmlCache = fs.readFileSync(INDEX_PATH, 'utf8');
      _htmlMtime = st.mtimeMs;
    }
    return _htmlCache;
  } catch (e) {
    return _htmlCache || '<h1>index.html 缺失</h1>';
  }
}
// 主页面必须强制不缓存：数据事故后重抓写盘，浏览器若用启发式缓存继续跑旧 JS，
// 会出现「API 已是新数据、页面仍显示旧的 0 值」这种最难排查的假故障（2026-11-24 踩到）。
app.get('/', (req, res) => {
  res.set('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
  res.set('Pragma', 'no-cache');
  res.set('Expires', '0');
  res.type('html').send(indexHtml());
});
// 浏览器自动请求的图标，没这个路由会在控制台刷 404 噪音
app.get('/favicon.ico', (req, res) => res.status(204).end());

// 外观主题的背景插画（public/themes/*.svg）
const THEME_DIR = path.join(__dirname, 'public', 'themes');
app.get('/themes/:name', (req, res) => {
  const name = path.basename(String((req.params && req.params.name) || ''));
  if (!/^[a-z0-9_-]+\.svg$/i.test(name)) return res.status(404).end();
  const f = path.join(THEME_DIR, name);
  if (!f.startsWith(THEME_DIR) || !fs.existsSync(f)) return res.status(404).end();
  try {
    res.set('Cache-Control', 'public, max-age=86400');
    res.type('image/svg+xml');
    res.send(fs.readFileSync(f));
  } catch (e) {
    res.status(500).end();
  }
});

const shopHash = (name) => crypto.createHash('md5').update(String(name || 'default')).digest('hex').slice(0, 12);

// ---------------- 配置 ----------------
function loadCfg() {
  try {
    const j = JSON.parse(fs.readFileSync(SHOPS_FILE, 'utf8'));
    if (j && Array.isArray(j.shops)) return j;
  } catch (e) {}
  return { loggedIn: false, shops: [], active: null };
}
function saveCfg(cfg) { fs.writeFileSync(SHOPS_FILE, JSON.stringify(cfg, null, 2), 'utf8'); }

/**
 * 商品「售卖类型=直播」恒空的店铺（2026-11-26 用户确认永久跳过）。
 * 这些店在罗盘商品列表里从来就没有直播商品成交（实测 394 天 0 条，页面显示「暂无数据」），
 * 每天抓一份空表纯属浪费时间。配置在 config/shops.json 的 skipProductLive，删掉该字段即可恢复。
 */
function productLiveSkipped() {
  try {
    return new Set(loadCfg().shops.filter(s => s.skipProductLive === true).map(s => s.name));
  } catch (e) { return new Set(); }
}

/**
 * 重新从罗盘读店铺列表时，把旧配置里累积的每店字段继承回来。
 * 不然「重新读取店铺列表」/重新登录会把 skipProductLive、firstSeen 冲掉。
 */
function inheritShopFlags(oldShops, newShops) {
  const old = new Map((oldShops || []).map(s => [s.name, s]));
  return (newShops || []).map(s => {
    const p = old.get(s.name);
    return {
      ...s,
      firstSeen: (p && p.firstSeen) || new Date().toISOString(),
      ...(p && p.skipProductLive === true ? { skipProductLive: true } : {}),
    };
  });
}

function activeShop() {
  const cfg = loadCfg();
  return cfg.shops.find(s => s.name === cfg.active) || cfg.shops[0] || null;
}

// ---------------- 缓存 ----------------
function cacheFile(shopName) { return path.join(CACHE_DIR, shopHash(shopName) + '.json'); }

/**
 * 缓存保留天数。
 *
 * 原来固定 400 天结果很致命：2026-11-11 时 400 天前是 2025-10-07，
 * 而罗盘还能查到 2025-09-07 —— 抓回来的 9 月数据会被 mergeInto 的 slice(-400) 当场扔掉，
 * 界面报「抓取成功」但库里什么都没有，而且罗盘过期后永久补不回来。
 *
 * 改成「至少 400 天，且覆盖到去年 1 月 1 日」：跨年后去年的数据继续留在库里，
 * 只在每年 1 月 1 日之后才自然纳入上上年，增长可控。
 */
function keepDays() {
  const now = new Date();
  const jan1 = new Date(now.getFullYear() - 1, 0, 1);
  const days = Math.ceil((now.getTime() - jan1.getTime()) / 86400000) + 7;
  return Math.max(400, days);
}

/**
 * 历史年度快照（data/archive/{YYYY}年度/明细快照/{hash}.json）
 *
 * 为什么要有：缓存是滚动保留的（keepDays()，默认至少覆盖到去年 1 月 1 日），
 * 罗盘那边同样是滚动窗口（实测 2026-11-11 时最早只能选 2025-09-07），挤掉之后就再也抓不回来。
 * 所以年度快照一旦落盘就当作只读历史库，查询时与缓存合并：**缓存优先**（罗盘会回溯修正数值）。
 *
 * 只读一次并常驻内存；快照按年份目录扫描，新增年份不用重启。
 */
let _histSnap = null;          // {shopName: {daily, carrier, account, product}}
let _histDirs = '';            // 已扫描过的年度目录清单，变了才重扫
let _histScanAt = 0;           // 上次扫盘时间，3 秒内不重复扫（loadCache 调用很频繁）
function loadHistorySnapshots() {
  if (_histSnap && Date.now() - _histScanAt < 3000) return _histSnap;
  const base = path.join(ROOT, 'data', 'archive');
  let dirs = [];
  try {
    dirs = fs.readdirSync(base).filter(d => /年度$/.test(d)).sort();
  } catch (e) { _histScanAt = Date.now(); return _histSnap; }
  const stamp = dirs.join('|');
  if (_histSnap && stamp === _histDirs) { _histScanAt = Date.now(); return _histSnap; }

  const out = {};
  for (const dir of dirs) {
    const snapDir = path.join(base, dir, '明细快照');
    let files = [];
    try { files = fs.readdirSync(snapDir).filter(f => f.endsWith('.json')); } catch (e) { continue; }
    for (const f of files) {
      try {
        const j = JSON.parse(fs.readFileSync(path.join(snapDir, f), 'utf8'));
        if (!j || !j.shop) continue;
        const cur = out[j.shop] || { daily: {}, carrier: [], account: [], product: [], terminal: [], category: [], priceBand: [], crowd: [] };
        for (const [d, v] of Object.entries(j.daily || {})) if (!cur.daily[d]) cur.daily[d] = v;
        for (const f of ['carrier', 'account', 'product', 'terminal', 'category', 'priceBand', 'crowd']) {
          if (Array.isArray(j[f]) && j[f].length) cur[f] = (cur[f] || []).concat(j[f]);
        }
        out[j.shop] = cur;
      } catch (e) {}
    }
  }
  _histSnap = out;
  _histDirs = stamp;
  return out;
}

/**
 * 读缓存的进程内缓存（2026-11-13）。
 *
 * 六家店的 cache json 合计约 118MB（旗舰店单个 44MB），完整 JSON.parse 一次约 1.6 秒。
 * 以前每次请求都重新读盘+解析：/api/state 里光 cacheInfo 就调 loadCache 7 次，
 * 点一下店铺下拉光等解析就 1.8~2 秒；/api/summary 同理 3.7 秒。
 * 现在按「文件 mtime + 大小 + 历史快照版本」缓存解析结果，写盘时由 saveCache 主动失效，
 * 命中后完全不碰磁盘。所有调用点都只读返回对象（mergeInto 也会新建对象），共享是安全的。
 */
const _cacheMemo = new Map();
function loadCache(shopName) {
  if (!shopName) return null;
  const file = cacheFile(shopName);
  let mtimeMs = 0, size = 0;
  try { const st = fs.statSync(file); mtimeMs = st.mtimeMs; size = st.size; } catch (e) { /* 文件还不存在 */ }
  const hist = loadHistorySnapshots();
  const hit = _cacheMemo.get(shopName);
  if (hit && hit.mtimeMs === mtimeMs && hit.size === size && hit.hist === hist) return hit.value;
  const value = buildCache(shopName, file, hist);
  _cacheMemo.set(shopName, { mtimeMs, size, hist, value });
  return value;
}

/**
 * 轻量索引文件（2026-11-13 二次提速）。
 *
 * 实测 44MB 的旗舰店缓存里 meta+daily 只有 1.35MB，其余 25MB 全是
 * product(19.9MB/8.5万行) / carrier / account 三个下钻明细。而 /api/state、
 * /api/data、/api/summary 这些每次点击都会走的接口，一个下钻字段都不用。
 * 只做进程内 memo 的话，重启后首次仍要解析 118MB（1.8 秒），且常驻约 197MB。
 *
 * 所以额外维护 `{hash}.core.json`（只含 meta+daily），主文件**原样保留**：
 * 老版本 exe 不认识这个文件，照样读主文件，零迁移、向后兼容。
 * core 用「主文件 mtime:size」当版本戳，主文件一变就自动重建，不会读到脏数据。
 */
function coreFile(shopName) { return cacheFile(shopName).replace(/\.json$/, '.core.json'); }
function srcTag(file) {
  try { const st = fs.statSync(file); return st.mtimeMs + ':' + st.size; } catch (e) { return ''; }
}
function readCore(shopName, file) {
  const cf = coreFile(shopName);
  const tag = srcTag(file);
  let cached = null;
  try { cached = JSON.parse(fs.readFileSync(cf, 'utf8')); } catch (e) { /* 没有就重建 */ }
  if (cached && cached.__src === tag && cached.daily) return cached;

  let full = null;
  try { full = JSON.parse(fs.readFileSync(file, 'utf8')); }
  catch (e) {
    // 抓取正在写主文件，可能读到半截 JSON：宁可先返回旧 core，也别把页面打成「无数据」
    return (cached && cached.daily) ? cached : null;
  }
  const core = { __src: tag, meta: full.meta || {}, daily: full.daily || {} };
  try { fs.writeFileSync(cf, JSON.stringify(core), 'utf8'); } catch (e) { /* 只读盘也行，下次再试 */ }
  return core;
}

/** 真正读盘解析 + 合并年度历史快照（只在文件/快照变化时跑）。
 *  三个下钻数组改成惰性 getter：只有真的点「载体构成 / 商品下钻」或抓取合并时才去解析 44MB 主文件。 */
function buildCache(shopName, file, hist) {
  const core = readCore(shopName, file);
  const h = hist && hist[shopName];
  if (!core && !h) return null;

  const meta = core ? { ...core.meta } : { shopName, historical: true };
  let daily = core ? core.daily : {};
  if (h) {
    daily = { ...h.daily, ...daily };
    const dates = Object.keys(daily).sort();
    meta.days = dates.length;
    meta.rangeStart = dates[0] || null;
    meta.rangeEnd = dates[dates.length - 1] || null;
    meta.dates = dates;
  }

  const c = { meta, daily };
  let parts = null;
  const ensureParts = () => {
    if (parts) return parts;
    let full = null;
    try { full = JSON.parse(fs.readFileSync(file, 'utf8')); } catch (e) { /* 文件还没生成 */ }
    parts = {
      carrier: (full && full.carrier && full.carrier.length) ? full.carrier : (h && h.carrier) || [],
      account: (full && full.account && full.account.length) ? full.account : (h && h.account) || [],
      product: (full && full.product && full.product.length) ? full.product : (h && h.product) || [],
      terminal: (full && full.terminal && full.terminal.length) ? full.terminal : (h && h.terminal) || [],
      category: (full && full.category && full.category.length) ? full.category : (h && h.category) || [],
      priceBand: (full && full.priceBand && full.priceBand.length) ? full.priceBand : (h && h.priceBand) || [],
      crowd: (full && full.crowd && full.crowd.length) ? full.crowd : (h && h.crowd) || [],
      carrierGmv: (full && full.carrierGmv) || (h && h.carrierGmv) || {},
    };
    return parts;
  };
  for (const k of ['carrier', 'account', 'product', 'terminal', 'category', 'priceBand', 'crowd']) {
    Object.defineProperty(c, k, {
      enumerable: true, configurable: true,
      get() { return ensureParts()[k]; },
      set(v) { ensureParts()[k] = v || []; },
    });
  }
  Object.defineProperty(c, 'carrierGmv', {
    enumerable: true, configurable: true,
    get() { return ensureParts().carrierGmv; },
    set(v) { ensureParts().carrierGmv = v || {}; },
  });
  return c;
}
function saveCache(shopName, data) {
  const file = cacheFile(shopName);
  fs.writeFileSync(file, JSON.stringify(data), 'utf8');
  // 同步写轻量索引，避免重启后第一次请求又去解析 118MB
  try {
    fs.writeFileSync(coreFile(shopName), JSON.stringify({
      __src: srcTag(file), meta: data.meta || {}, daily: data.daily || {},
    }), 'utf8');
  } catch (e) { /* 索引写失败不影响主数据，下次 readCore 会补建 */ }
  _cacheMemo.delete(shopName);   // 写盘后立即失效，下次读取一定是新数据
}
function cacheInfo(shopName) {
  const c = loadCache(shopName);
  if (!c) return null;
  return {
    rangeStart: c.meta.rangeStart, rangeEnd: c.meta.rangeEnd,
    days: c.meta.days, fetchedAt: c.meta.fetchedAt,
    fileName: c.meta.fileName, shopName: c.meta.shopName,
  };
}

// ---------------- 任务 ----------------
const jobs = new Map();
// 内存优化（2026-11-20）：jobs 从不清理的话，长时间批量抓取（一天几十个 job，
// 每个带最多 300 行日志 + result）会持续累积、GC 不掉。保留最近 30 个，
// 更早的「已完成」job 定期清掉；正在 running 的一律不动。
setInterval(() => {
  try {
    const ids = [...jobs.keys()];
    if (ids.length <= 30) return;
    const done = ids.filter(id => jobs.get(id) && jobs.get(id).status !== 'running');
    for (const id of done.slice(0, Math.max(0, done.length - 30))) jobs.delete(id);
  } catch (e) { /* 清理失败不影响抓取 */ }
}, 5 * 60 * 1000).unref();
// 竞品同步正在等加密狗授权时的状态：让前端能显示「已等 X 秒」，
// 否则界面上什么都不动，用户以为程序卡死（2026-11-04 反馈）
let cpAuthWait = null;
let jobSeq = 0;
function newJob() {
  const id = 'job' + (++jobSeq) + '_' + Date.now();
  // progress 由各抓取循环自己写（ok/fail 用 getter 实时读局部变量，见 setJobProgress）
  jobs.set(id, { id, status: 'running', logs: [], error: null, result: null, progress: null, startedAt: Date.now() });
  return jobs.get(id);
}
/**
 * 手动抓取进度弹窗的数据源（2026-11-13）。
 * ok / fail 用 getter 实时读各抓取循环里的局部变量，/api/job/:id 序列化时拿到的就是当前值，
 * 不用在每个成功/失败分支里手动同步，也不会把某个分支漏掉。
 */
function setJobProgress(job, stage, total, getters, extra) {
  if (!job) return;
  job.progress = {
    stage, total, ...(extra || {}),
    get ok() { try { return getters.ok(); } catch (e) { return 0; } },
    get fail() { try { return getters.fail(); } catch (e) { return 0; } },
    get updatedAt() { return Date.now(); },
  };
}
function logTo(job, msg) {
  job.logs.push(`[${new Date().toLocaleTimeString('zh-CN')}] ${msg}`);
  if (job.logs.length > 300) job.logs.shift();
}

/**
 * 「重任务」互斥：补抓 / 补历史 / 退款分析 / 定时任务共用同一个 Chrome profile。
 *
 * 以前不挡：第二个任务照样启动，先去排队等 profile 锁，等满 180 秒抛
 * 「浏览器占用等待超时」，界面上表现为「152 个任务全失败、成功 0」——
 * 用户完全看不出是「另一个任务在跑」，只会以为程序坏了（2026-11-12 外部反馈）。
 *
 * 现在改成启动前就挡住，并说清楚是谁在占着、跑了多久。
 * 注意：这只挡「同时两个重任务」，单个任务内部的并发（多会话）不受影响。
 */
let HEAVY = null;
function busyInfo() {
  if (HEAVY) return HEAVY;
  if (typeof schedActive !== 'undefined' && schedActive && schedActive.rec) {
    return { label: '定时任务', since: schedActive.rec.startedAt };
  }
  return null;
}
function beginHeavy(label) {
  const cur = busyInfo();
  if (cur) {
    const sec = Math.max(0, Math.round((Date.now() - (cur.since || Date.now())) / 1000));
    const dur = sec >= 60 ? `已 ${Math.floor(sec / 60)} 分钟` : `刚跑了 ${Math.max(1, sec)} 秒`;
    return {
      ok: false,
      reason: `已有任务在跑：${cur.label}（${dur}）。同一个浏览器会话只能跑一个任务，`
        + '等它结束再试；急着换任务就先在日志面板确认它跑完。',
    };
  }
  HEAVY = { label, since: Date.now() };
  return { ok: true };
}
function endHeavy() { HEAVY = null; }

// ---------------- API ----------------
/**
 * 构建标识：日志面板上显示，出问题时一眼就能问出「你装的是哪一版」。
 * 用 server.js 的修改时间，比手写版本号可靠（忘了改版本号是常事）。
 */
const BUILD_TAG = (() => {
  try {
    const d = fs.statSync(path.join(ROOT, 'server.js')).mtime;
    const p = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}`;
  } catch (e) { return ''; }
})();

app.get('/api/state', (req, res) => {
  const cfg = loadCfg();
  const shop = activeShop();
  res.json({
    ver: require('./package.json').version,
    build: BUILD_TAG,
    loggedIn: !!cfg.loggedIn,
    shops: cfg.shops.map(s => ({
      name: s.name, type: s.type, status: s.status,
      skipProductLive: s.skipProductLive === true,
      active: shop ? s.name === shop.name : false,
      hasCache: !!cacheInfo(s.name),
    })),
    activeShop: shop ? shop.name : null,
    cache: shop ? cacheInfo(shop.name) : null,
    metrics: CORE_METRICS,
  });
});

// 刷新可访问店铺列表（读罗盘切换面板）
app.post('/api/shops/refresh', async (req, res) => {
  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    try {
      logTo(job, '读取罗盘可切换店铺列表 ...');
      const r = await listShops(PROFILE_KEY, (m) => logTo(job, m));
      if (!r.ok || !r.shops.length) throw new Error(r.reason || '没有读到店铺列表');

      const cfg = loadCfg();
      const next = inheritShopFlags(cfg.shops, r.shops);
      // 罗盘弹层偶尔渲染不全，读到的比已知少时取并集，避免误删店铺
      if (next.length < cfg.shops.length) {
        const names = new Set(next.map(x => x.name));
        const missed = cfg.shops.filter(x => !names.has(x.name));
        if (missed.length) logTo(job, `本次只读到 ${next.length} 个，保留原有 ${missed.length} 个（罗盘弹层可能未渲染完整）`);
        cfg.shops = next.concat(missed);
      } else {
        cfg.shops = next;
      }
      cfg.loggedIn = true;
      if (!cfg.active || !cfg.shops.find(s => s.name === cfg.active)) {
        cfg.active = (r.current && cfg.shops.find(s => s.name === r.current)?.name) || cfg.shops[0].name;
      }
      saveCfg(cfg);
      logTo(job, `共 ${cfg.shops.length} 个店铺，当前：${cfg.active}`);
      job.status = 'done';
      job.result = { total: cfg.shops.length, active: cfg.active, shops: cfg.shops.map(s => s.name) };
    } catch (e) {
      job.status = 'error';
      job.error = /登录/.test(e.message) ? '登录态失效，请重新登录' : e.message;
      logTo(job, '失败: ' + job.error);
    }
  })();
});

// 切换当前店铺
app.post('/api/shops/activate', (req, res) => {
  const { name } = req.body || {};
  const cfg = loadCfg();
  if (!cfg.shops.find(s => s.name === name)) return res.status(400).json({ error: '店铺不存在' });
  cfg.active = name;
  saveCfg(cfg);
  res.json({ ok: true, cache: cacheInfo(name) });
});

// 调整店铺顺序
app.post('/api/shops/reorder', (req, res) => {
  const { names } = req.body || {};
  if (!Array.isArray(names)) return res.status(400).json({ error: '参数错误' });
  const cfg = loadCfg();
  const map = new Map(cfg.shops.map(s => [s.name, s]));
  const next = names.map(n => map.get(n)).filter(Boolean);
  // 补上未出现在 names 里的（防止误删）
  for (const s of cfg.shops) if (!next.find(x => x.name === s.name)) next.push(s);
  cfg.shops = next;
  saveCfg(cfg);
  res.json({ ok: true, order: cfg.shops.map(s => s.name) });
});

// 从列表中移除店铺（不影响罗盘可访问列表，只是不显示）
app.post('/api/shops/remove', (req, res) => {
  const { name } = req.body || {};
  const cfg = loadCfg();
  cfg.shops = cfg.shops.filter(s => s.name !== name);
  if (cfg.active === name) cfg.active = cfg.shops[0] ? cfg.shops[0].name : null;
  saveCfg(cfg);
  res.json({ ok: true, shops: cfg.shops.map(s => s.name), active: cfg.active });
});

// 恢复全部店铺（重新从罗盘读取）
// 见 /api/shops/refresh

// 重置为全新状态（准备发给别人时用）
app.post('/api/reset', (req, res) => {
  try {
    const rm = (p) => { try { fs.rmSync(p, { recursive: true, force: true }); } catch (e) {} };
    rm(path.join(CONFIG_DIR, 'shops.json'));
    rm(path.join(CONFIG_DIR, 'targets.json'));
    rm(CACHE_DIR);
    rm(path.join(ROOT, 'data', 'downloads'));
    fs.mkdirSync(CACHE_DIR, { recursive: true });
    res.json({ ok: true, note: '已清除店铺、缓存、导出文件；登录态保留。如需彻底清空请手动删除 data/profiles 目录。' });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 登录 / 重新登录
app.post('/api/login', async (req, res) => {
  const job = newJob();
  res.json({ jobId: job.id });

  (async () => {
    let ctx = null;
    let release = null;
    try {
      release = await acquireProfile('登录', 180000);
      logTo(job, '打开浏览器，请用抖音 App 扫码登录（窗口已弹出）');
      ctx = await launch({ headless: false, shopKey: PROFILE_KEY, big: true });
      const page = ctx.pages()[0] || await ctx.newPage();
      await page.goto('https://fxg.jinritemai.com/login/common', { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
      await page.bringToFront().catch(() => {});

      const t0 = Date.now();
      let ok = false;
      while (Date.now() - t0 < 8 * 60 * 1000) {
        if (!/\/login/.test(page.url())) {
          // 扫码后可能落到罗盘「请选择您的身份」页，那还不算登录完成
          await page.waitForTimeout(1200);
          const lp = await detectLoginPage(page);
          if (!lp.hit) { ok = true; break; }
        }
        await page.waitForTimeout(2000);
      }
      if (!ok) throw new Error('登录超时（仍停在登录/身份选择页）');

      logTo(job, '登录成功，读取可切换店铺列表 ...');
      await page.goto('https://compass.jinritemai.com/shop', { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
      await page.waitForTimeout(9000);

      const shopSwitch = require('./lib/shopSwitch');
      const r = await shopSwitch.listShops(page);   // listShops 内部已用通用发现兜底，新装用户也能读
      const cur = await shopSwitch.currentShop(page, null, true);

      if (r.ok && r.shops.length) {
        const cfg = loadCfg();
        cfg.shops = inheritShopFlags(cfg.shops, r.shops);
        cfg.loggedIn = true;
        cfg.active = cur && r.shops.find(s => cur.includes(s.name) || s.name.includes(cur))?.name || r.shops[0].name;
        saveCfg(cfg);
        logTo(job, `已登录，可访问 ${r.shops.length} 个店铺，当前：${cfg.active}`);
        job.result = { total: r.shops.length, active: cfg.active };
      } else {
        const cfg = loadCfg();
        cfg.loggedIn = true;
        if (!cfg.shops.length) cfg.shops = [{ name: cur || '未知店铺', type: '', status: '' }];
        if (!cfg.active) cfg.active = cfg.shops[0].name;
        saveCfg(cfg);
        logTo(job, '已登录，但未读到店铺列表（可稍后点「刷新店铺」重试）');
        job.result = { total: cfg.shops.length, active: cfg.active };
      }
      job.status = 'done';
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '失败: ' + e.message);
    } finally {
      if (ctx) await ctx.close().catch(() => {});
      if (release) { try { release(); } catch (e) {} }
    }
  })();
});

// 抓取
app.post('/api/fetch', async (req, res) => {
  const { range, shopName } = req.body || {};
  const shop = shopName ? loadCfg().shops.find(s => s.name === shopName) : activeShop();
  if (!shop) return res.status(400).json({ error: '未选择店铺' });

  const job = newJob();
  res.json({ jobId: job.id });

  (async () => {
    try {
      logTo(job, `开始抓取【${shop.name}】${range || '30d'} 数据`);
      const out = await fetchExport({
        range: range || '30d',
        shopKey: PROFILE_KEY,
        shopName: shop.name,
        log: (m) => logTo(job, m),
      });
      logTo(job, '解析导出文件 ...');
      const parsed = parseExport(out.file);
      parsed.meta.shopName = shop.name;
      parsed.meta.shopKey = PROFILE_KEY;
      const oldC = loadCache(shop.name);
      const diff = diffDates(oldC, parsed);
      const merged = mergeInto(oldC, parsed, { maxDays: keepDays() });
      saveCache(shop.name, merged);
      logTo(job, `覆盖 ${diff.added + diff.changed} 天（新增 ${diff.added}、数值变动 ${diff.changed}、未变 ${diff.unchanged}），其余 ${diff.kept} 天原样保留`);
      job.status = 'done';
      job.result = {
        shopName: shop.name,
        days: parsed.meta.days,
        rangeStart: parsed.meta.rangeStart,
        rangeEnd: parsed.meta.rangeEnd,
        fileName: parsed.meta.fileName,
        carriers: parsed.carrier.length,
        products: parsed.product.length,
      };
      logTo(job, `完成：${parsed.meta.rangeStart} ~ ${parsed.meta.rangeEnd}，共 ${parsed.meta.days} 天`);
    } catch (e) {
      job.status = 'error';
      job.error = e.code === 'LOGIN_REQUIRED' ? '登录态已失效，请重新扫码登录' : e.message;
      logTo(job, '抓取失败: ' + job.error);
    }
  })();
});

// 任务总览（2026-11-23）：排查「卡住但看不到在跑什么」时用，
// 一次性列出所有在跑/最近任务 + 各自最后一条日志，不用挨个猜 jobId。
app.get('/api/jobs', (req, res) => {
  const list = [];
  for (const j of jobs.values()) {
    const last = (j.logs || [])[j.logs.length - 1] || '';
    list.push({
      id: j.id, status: j.status, startedAt: j.startedAt,
      ageSec: Math.round((Date.now() - j.startedAt) / 1000),
      progress: j.progress || null, error: j.error,
      lastLog: String(last).slice(0, 200),
    });
  }
  list.sort((a, b) => b.startedAt - a.startedAt);
  res.json({ running: list.filter(x => x.status === 'running'), all: list.slice(0, 40) });
});

app.get('/api/job/:id', (req, res) => {
  const j = jobs.get(req.params.id);
  if (!j) return res.status(404).json({ error: '任务不存在' });
  res.json({
    id: j.id, status: j.status, logs: j.logs, error: j.error, result: j.result,
    progress: j.progress || null, startedAt: j.startedAt,
  });
});

// 取数据（历史区间）
/**
 * 多店合并 daily：把各店「日期→口径→指标」Σ可加指标，比率按合并后的分子/分母逐日重算。
 *
 * 比率列（客单价/退款率/转化率/费比/千次曝光…）绝不能相加，但也不能丢：
 * 逐日明细里每天就是一个独立样本，跨店合并 = 分子相加 ÷ 分母相加，结果是精确的。
 * 以前只累加 SUMMABLE_METRICS，把 13 个比率列整个丢掉，导致多店勾选时
 * 「每日明细」这 13 列直接消失、导出 Excel 少 13 列（2026-12-04 实测发现）。
 * 公式与 aggregate() 完全一致（METRIC_AGG），保证按天与区间汇总同口径。
 *
 * agg='none' 的 12 列（两日内发货率、7日/14日结算金额、投放效率…）罗盘不给分子分母，
 * 跨店无法合并，仍然不输出——调用方据 rawOnlyCols 在界面上明说「多店不支持合并」。
 */
function mergeDailyForData(caches) {
  const out = {};
  const scopes = ['全店', '自营', '合作(达播)'];
  for (const cache of caches) {
    for (const [date, byScope] of Object.entries(cache.daily || {})) {
      const day = out[date] = out[date] || {};
      for (const sc of scopes) {
        const m = byScope[sc];
        if (!m) continue;
        const bucket = day[sc] = day[sc] || {};
        for (const k of SUMMABLE_METRICS) {
          const v = m[k];
          if (typeof v === 'number' && isFinite(v)) bucket[k] = (bucket[k] || 0) + v;
        }
      }
    }
  }
  // 比率/单价/占比：合并后的分子 ÷ 合并后的分母（与 aggregate 同精度规则）
  for (const day of Object.values(out)) {
    for (const bucket of Object.values(day)) {
      for (const f of RATIO_METRICS) {
        const a = bucket[f.num], b = bucket[f.den];
        if (typeof a !== 'number' || !(b > 0)) continue;
        const v = (a / b) * (f.mul || 1);
        if (!Number.isFinite(v)) continue;
        bucket[f.key] = /率|占比|费比/.test(f.key)
          ? Math.round(v * 1e6) / 1e6
          : Math.round(v * 100) / 100;
      }
    }
  }
  return out;
}

/** 多店合并「罗盘成交概览的载体拆分」（carrierGmv）：同一天各店同载体金额相加 */
function mergeCarrierGmvForData(caches) {
  const out = {};
  const scopes = ['全店', '自营', '合作(达播)'];
  for (const cache of caches) {
    for (const [date, byScope] of Object.entries(cache.carrierGmv || {})) {
      const day = out[date] = out[date] || {};
      for (const sc of scopes) {
        const m = byScope[sc];
        if (!m) continue;
        const bucket = day[sc] = day[sc] || {};
        for (const [k, v] of Object.entries(m)) {
          if (typeof v === 'number' && isFinite(v)) bucket[k] = (bucket[k] || 0) + v;
        }
      }
    }
  }
  return out;
}

/** 多店合并时无法合并的列（agg='none'），给界面/导出用来明说原因，而不是空白 */
function rawOnlyColsOf(caches) {
  const hit = new Set();
  for (const c of caches) {
    for (const byScope of Object.values(c.daily || {})) {
      for (const m of Object.values(byScope || {})) {
        for (const k of RAW_ONLY_METRICS) if (typeof m[k] === 'number' && isFinite(m[k])) hit.add(k);
      }
    }
  }
  return RAW_ONLY_METRICS.filter(k => hit.has(k));
}

app.get('/api/data', (req, res) => {
  // shops：单店明细多选店铺时传入（店名用 | 分隔）。不传则走原来的 activeShop 单店逻辑。
  const shopsParam = req.query.shops ? String(req.query.shops).split('|').filter(Boolean) : null;
  const active = activeShop();
  const names = shopsParam && shopsParam.length ? shopsParam : (active ? [active.name] : []);
  if (!names.length) return res.status(400).json({ error: '未选择店铺' });

  // 店名与缓存必须成对保留：filter(Boolean) 之后索引会错位，
  // 后面按索引取店名（文件名/前缀/合计店数）就会张冠李戴。
  const pairs = names.map(n => [n, loadCache(n)]).filter(([, c]) => c);
  if (!pairs.length) return res.status(404).json({ error: '所选店铺都还没有历史数据，请先抓取' });
  const realNames = pairs.map(([n]) => n);
  const caches = pairs.map(([, c]) => c);
  const missingShops = names.filter(n => !realNames.includes(n));
  // 「N 店合计」按真正有数据的店数算，不是按勾选数——否则选 3 家只有 1 家有数据时
  // 页面会写「3 店合计」，读起来像另外两家也算了进去。
  const multi = realNames.length > 1;

  const { start, end, scope } = req.query;
  // 区间取所有选中店的并集边界
  const allStart = caches.map(c => c.meta && c.meta.rangeStart).filter(Boolean).sort()[0];
  const allEnd = caches.map(c => c.meta && c.meta.rangeEnd).filter(Boolean).sort().pop();
  const s = start || allStart;
  const e = end || allEnd;
  const sc = scope || '全店';

  // 多店：合并成一个虚拟 daily 再交给同一套 aggregate，保证比率口径一致
  const merged = multi ? mergeDailyForData(caches) : caches[0].daily;
  const dates = Object.keys(merged).filter(d => d >= s && d <= e).sort();
  const daily = dates.map(d => ({ date: d, ...((merged[d] || {})[sc] || {}) }));
  const summary = aggregate(merged, s, e, sc);
  const scopes = ['全店', '自营', '合作(达播)'];
  const scopeSummary = {};
  for (const x of scopes) scopeSummary[x] = aggregate(merged, s, e, x);

  /**
   * 退货率（派生指标，罗盘不给区间值）。
   *
   * 罗盘只有单日的「已收货退货退款率（支付时间）」，没有对应的金额分子，
   * 而它被 METRIC_AGG 标成 agg:'none'，区间汇总里直接没有这一项。
   * 这里按定义还原：Σ(单日率 × 当日成交金额) ÷ Σ成交金额
   * —— 数学上等于 Σ已收货退货退款金额 ÷ Σ成交金额，和直接按金额算完全一致；
   * 绝不能把各天的率简单平均（会被小销量日拉偏）。
   * 多店时逐店分别加权再合并，同样等价。
   */
  const returnRate = (scopeName) => {
    let num = 0, den = 0;
    for (const c of caches) {
      for (const d of dates) {
        const m = (c.daily[d] || {})[scopeName] || {};
        const r = Number(m['已收货退货退款率（支付时间）']);
        const g = Number(m['成交金额']);
        if (Number.isFinite(r) && Number.isFinite(g) && g > 0) { num += r * g; den += g; }
      }
    }
    return den > 0 ? Math.round((num / den) * 1e6) / 1e6 : null;
  };
  const rr = returnRate(sc);
  if (rr !== null) summary['退货率'] = rr;
  for (const x of scopes) {
    const v = returnRate(x);
    if (v !== null) scopeSummary[x]['退货率'] = v;
  }

  res.json({
    meta: caches[0].meta,
    shopName: multi ? `${realNames.length} 店合计` : realNames[0],
    shopNames: realNames,
    multiShop: multi,
    // 勾了但没有历史数据的店：界面要明说没参与合计，不能悄悄少算
    missingShops,
    // 多店时跨店无法合并的列（罗盘不给分子分母），界面保留列并写明原因
    rawOnlyCols: multi ? rawOnlyColsOf(caches) : [],
    range: { start: s, end: e, days: dates.length },
    scope: sc, summary, scopeSummary, daily, metrics: CORE_METRICS,
  });
});

/** 消掉浮点累加噪声（89828319.50999999 → 89828319.51），不做四舍五入取整。
 *  只对金额/单量这类「和」用，比率列是小数（0.4615…）不能用，会把有效位抹掉。 */
const r6 = (v) => (typeof v === 'number' && isFinite(v) ? Math.round(v * 1e6) / 1e6 : v);

/** Excel 数字格式：率→百分比、金额/单价→千分位两位、人数/件数/订单数→整数。
 *  只改显示格式，单元格里始终是原始值（不取整）。 */
function fmtRateCols(ws) {
  if (!ws || !ws['!ref']) return ws;
  const range = XLSX.utils.decode_range(ws['!ref']);
  for (let c = 0; c <= range.e.c; c++) {
    const h = ws[XLSX.utils.encode_cell({ r: 0, c })];
    if (!h) continue;
    const name = String(h.v);
    // 覆盖罗盘 58 个指标：率/占比/费比 → 百分比；金额/单价/消耗/效率 → 两位小数；
    // 人数/件数/订单数/订单量/次数 → 整数。以前只认「率」和「金额」，
    // 导致投放贡献成交占比、投放费比、净成交订单量这些列导出后是没格式的裸小数。
    // 「效率」是倍数不是百分比（28.4 倍 ≠ 2840%），但名字里含「率」字，必须先排除。
    const z = /率|占比|费比/.test(name) && !/效率/.test(name) ? '0.0000%'
      : /金额|单价|消耗|效率/.test(name) ? '#,##0.00'
        : /人数|件数|订单数|订单量|笔数|次数/.test(name) ? '#,##0'
          : null;
    if (!z) continue;
    for (let r = 1; r <= range.e.r; r++) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      if (cell && cell.t === 'n') cell.z = z;
    }
  }
  return ws;
}

// 导出
app.get('/api/export', (req, res) => {
  const shopsParam = req.query.shops ? String(req.query.shops).split('|').filter(Boolean) : null;
  const active = activeShop();
  const names = shopsParam && shopsParam.length ? shopsParam : (active ? [active.name] : []);
  // 店名与缓存成对保留：只按「真正有数据的店」命名文件和算区间，
  // 否则勾选的第 1 家没缓存时，文件名会写成它、导出的却是别家的数据。
  const pairs = names.map(n => [n, loadCache(n)]).filter(([, c]) => c);
  const exportCaches = pairs.map(([, c]) => c);
  const realNames = pairs.map(([n]) => n);
  if (!exportCaches.length) return res.status(404).send('无数据');
  const multi = exportCaches.length > 1;
  // 多店：合并 daily（可加指标相加，比率由 aggregate 重算），导出口径与页面一致
  const cache = multi
    ? { ...exportCaches[0], daily: mergeDailyForData(exportCaches) }
    : exportCaches[0];
  const shop = { name: multi ? `${exportCaches.length}店合计` : realNames[0] };

  const { start, end, scope, format, cols } = req.query;
  // 不传区间时取所有店的并集（以前用第一家店的 meta，会漏掉其他店更早/更晚的日期）
  const allStart = exportCaches.map(c => c.meta && c.meta.rangeStart).filter(Boolean).sort()[0];
  const allEnd = exportCaches.map(c => c.meta && c.meta.rangeEnd).filter(Boolean).sort().pop();
  const s = start || allStart || cache.meta.rangeStart;
  const e = end || allEnd || cache.meta.rangeEnd;
  const scopes = (!scope || scope === 'all') ? ['全店', '自营', '合作(达播)'] : [scope];
  const dates = Object.keys(cache.daily).filter(d => d >= s && d <= e).sort();
  // 列跟随页面上「指标配置」勾选与顺序（以前固定导出全部 40+ 个指标，
  // 用户挑好的表一导出就变样了）
  let METRICS = CORE_METRICS;
  if (cols) {
    const want = String(cols).split('|').map(x => x.trim()).filter(Boolean);
    const picked = want.filter(k => CORE_METRICS.includes(k));
    if (picked.length) METRICS = picked;
  }

  // 多店时跨店无法合并的列：写明原因，不能留空白（留空白会被当成「罗盘没给数」）
  const rawOnly = multi ? new Set(rawOnlyColsOf(exportCaches)) : new Set();

  // 单元格值：抓不到就留空；金额/单量消掉浮点噪声，比率保持原精度
  const cellVal = (k, v) => {
    if (v === undefined || v === null) return rawOnly.has(k) ? '多店不支持合并' : '';
    return /率|占比|费比/.test(k) ? v : r6(v);
  };

  const rows = [];
  for (const d of dates) {
    for (const sc of scopes) {
      const m = (cache.daily[d] || {})[sc];
      if (!m) continue;
      const row = { 日期: d, 口径: sc };
      for (const k of METRICS) row[k] = cellVal(k, m[k]);
      rows.push(row);
    }
  }
  for (const sc of scopes) {
    const agg = aggregate(cache.daily, s, e, sc);
    const row = { 日期: '合计', 口径: sc };
    for (const k of METRICS) row[k] = cellVal(k, agg[k]);
    rows.push(row);
  }

  const base = `${shop.name}_${s}_${e}`.replace(/[\\/:*?"<>|]/g, '_');

  if (format === 'xlsx') {
    const ws = XLSX.utils.json_to_sheet(rows);
    fmtRateCols(ws);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '成交数据');
    for (const sc of scopes) {
      const r2 = dates.map(d => {
        const m = (cache.daily[d] || {})[sc] || {};
        const row = { 日期: d };
        for (const k of METRICS) row[k] = cellVal(k, m[k]);
        return row;
      });
      if (r2.length) {
        const ws2 = XLSX.utils.json_to_sheet(r2);
        fmtRateCols(ws2);
        XLSX.utils.book_append_sheet(wb, ws2, sc.slice(0, 20));
      }
    }
    const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    return sendExport(res, {
      buf, fname: base + '.xlsx', kind: 'sales', label: '成交明细',
      range: `${s}~${e}`, rows: rows.length,
    });
  }

  const headers = ['日期', '口径', ...METRICS];
  const esc = (v) => {
    if (v === null || v === undefined) return '';
    const s = String(v);
    return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  };
  const csv = [headers.join(',')].concat(rows.map(r => headers.map(h => esc(r[h])).join(','))).join('\n');
  sendExportCsv(res, {
    buf: Buffer.from('\uFEFF' + csv, 'utf8'), fname: base + '.csv',
    kind: 'sales', label: '成交明细(CSV)', range: `${s}~${e}`, rows: rows.length,
  });
});

// ================= 按天数据存档 =================
// 全部店铺、每店一个 sheet，行 = 日期 × 口径。save=1 时存到 data/archive 而不是下载
function collectShopsData(names) {
  const out = [];
  for (const n of names) {
    const c = loadCache(n);
    if (c && c.daily && Object.keys(c.daily).length) out.push({ name: n, daily: c.daily });
  }
  return out;
}

app.get('/api/export-daily', (req, res) => {
  const { start, end, save, shops } = req.query;
  const cfg = loadCfg();
  const names = shops ? String(shops).split('|').filter(Boolean) : cfg.shops.map(s => s.name);
  const shopsData = collectShopsData(names);
  if (!shopsData.length) return res.status(404).json({ error: '没有可导出的按天数据' });

  const all = shopsData.flatMap(s => Object.keys(s.daily)).sort();
  const s = start || all[0] || yearStart();
  const e = end || all[all.length - 1] || todayStr();

  if (String(save) === '1') {
    try {
      const r = saveDailyArchive({ shopsData, start: s, end: e });
      return res.json({ ok: true, ...r });
    } catch (err) {
      return res.status(500).json({ error: '存档失败：' + err.message });
    }
  }

  const { buf } = buildDailyWorkbook(shopsData, s, e);
  const base = `按天数据_${s}_${e}`.replace(/[\\/:*?"<>|]/g, '-');
  sendExport(res, {
    buf, fname: base + '.xlsx', kind: 'sales', label: '成交按天存档',
    range: `${s}~${e}`, rows: shopsData.reduce((a, x) => a + Object.keys(x.daily).length, 0),
  });
});

// 打开存档目录（资源管理器）
app.get('/api/open-archive', (req, res) => {
  const dir = archiveDir();
  try { require('child_process').exec(`explorer "${dir}"`); } catch (e) {}
  res.json({ ok: true, dir });
});

// ================= 导出文件管理 =================
// 每次「导出 Excel」都会在 data/exports 留一份，这里负责列出来 / 重新下载 / 删除
app.get('/api/exports/list', (req, res) => {
  try {
    const r = exportArchive.list({
      kind: String(req.query.kind || '').trim() || 'all',
      q: String(req.query.q || '').trim(),
      limit: Number(req.query.limit) || 0,
    });
    res.json(r);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.get('/api/exports/file', (req, res) => {
  const id = String(req.query.id || '');
  const rec = exportArchive.find(id);
  if (!rec) return res.status(404).send('文件不存在（可能已被清理）');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(rec.name)}`);
  try { res.end(fs.readFileSync(rec.path)); } catch (e) { res.status(500).send('读取失败：' + e.message); }
});

// 在资源管理器里打开（带 id 就定位到该文件，不带就打开目录）
app.post('/api/exports/open', (req, res) => {
  try {
    const id = String((req.body && req.body.id) || '');
    const rec = id ? exportArchive.find(id) : null;
    const target = rec ? rec.path : exportArchive.filesDir();
    require('child_process').exec(`explorer /select,"${target}"`);
    res.json({ ok: true, dir: exportArchive.filesDir(), target });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/exports/delete', (req, res) => {
  try {
    const ids = Array.isArray((req.body || {}).ids) ? req.body.ids : [];
    const n = exportArchive.remove(ids);
    res.json({ ok: true, removed: n });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/exports/clear', (req, res) => {
  try { res.json({ ok: true, removed: exportArchive.clear() }); }
  catch (e) { res.status(500).json({ error: e.message }); }
});

// ---------- 商品 / 直播 的按天数据 ----------
function collectExtraDaily(kind, shop, start, end, opt = {}) {
  const cfg = loadCfg();
  // shop 支持多店：传 "A|B" 就返回两家（商品/直播/退款页的多选 chips 用）。
  // 以前把整个字符串当成一个店名，多选后查不到任何数据。
  const names = shop
    ? String(shop).split('|').map(s => s.trim()).filter(Boolean)
    : cfg.shops.map(s => s.name);
  const carrier = opt.carrier || '全部';
  const out = [];
  for (const n of names) {
    const dates = listDates(n, kind, carrier).filter(d => (!start || d >= start) && (!end || d <= end));
    if (!dates.length) continue;
    // metaOnly：只统计有哪些日期，不加载快照、不做汇总。
    // summarize 是纯 CPU 同步计算，几千天数据会把 event loop 堵死，连带所有接口一起卡住。
    if (opt.metaOnly) {
      out.push({ shop: n, dates, snaps: [], summary: { headers: [], rows: [], days: dates.length } });
      continue;
    }
    const snaps = dates.map(d => loadDaily(n, kind, d, carrier)).filter(Boolean);
    out.push({ shop: n, dates, snaps, summary: summarize(snaps, kind) });
  }
  return out;
}

/**
 * /api/extra-daily 结果缓存（2026-12-10 加）。
 *
 * 背景：Electron 版把 Express 跑在主进程里，和界面共享同一个事件循环。
 * summarize 是纯 CPU 同步计算，实测「3 店 × 36 天 × 6256 行商品」一次要 **3.9 秒**，
 * 这期间主进程完全阻塞 → 所有接口超时、界面直接卡死（用户报「卡机」）。
 * 界面在切视图/切店铺/刷新时会用同样参数重复请求，每次都重算一遍纯属浪费。
 * 这里按参数缓存 30 秒；抓取落盘（saveDaily）后主动 clear，保证不会长时间拿旧数据。
 */
const _extraDailyCache = new Map();
const EXTRA_DAILY_TTL = 30 * 1000;
const _extraDailyKey = (q) => [q.kind, q.shop || '', q.start || '', q.end || '', q.carrier || '全部',
  String(q.byday) === '1' ? '1' : '0', String(q.meta) === '1' ? '1' : '0'].join('|');
function bustExtraDailyCache() { _extraDailyCache.clear(); }

/**
 * collectExtraDaily 的「分店让出」版：每处理完一家店就 setImmediate 让出事件循环。
 *
 * Electron 版 Express 跑在主进程，和界面共享事件循环。实测 3 店 × 36 天商品要 ~4 秒，
 * 整段同步跑完期间主进程完全冻结（HTTP 全超时、界面像卡死）。
 * 按店切开后，单次最长阻塞约 1/店数，其他请求能穿插进来，界面不再假死。
 * 同步版仍留给 /api/export-extra-daily（用户主动导出，等一下能接受）。
 */
async function collectExtraDailyAsync(kind, shop, start, end, opt = {}) {
  const cfg = loadCfg();
  const names = shop
    ? String(shop).split('|').map(s => s.trim()).filter(Boolean)
    : cfg.shops.map(s => s.name);
  const carrier = opt.carrier || '全部';
  const out = [];
  for (let i = 0; i < names.length; i++) {
    if (i > 0) await new Promise(r => setImmediate(r));   // 让出，别把事件循环钉死
    const n = names[i];
    const dates = listDates(n, kind, carrier).filter(d => (!start || d >= start) && (!end || d <= end));
    if (!dates.length) continue;
    if (opt.metaOnly) {
      out.push({ shop: n, dates, snaps: [], summary: { headers: [], rows: [], days: dates.length } });
      continue;
    }
    const snaps = dates.map(d => loadDaily(n, kind, d, carrier)).filter(Boolean);
    out.push({ shop: n, dates, snaps, summary: summarize(snaps, kind) });
  }
  return out;
}

app.get('/api/extra-daily', async (req, res) => {
  const { kind, shop, start, end, meta, carrier } = req.query;
  if (!EXTRA_KINDS[kind]) return res.status(400).json({ error: '未知数据类型' });
  const ck = _extraDailyKey(req.query);
  const hit = _extraDailyCache.get(ck);
  if (hit && Date.now() - hit.at < EXTRA_DAILY_TTL) return res.json(hit.payload);
  // 不带店铺/范围时一律只返回目录，不汇总（早期只有 1 天数据时无所谓，现在上千天会卡死）
  const metaOnly = String(meta) === '1' || (!shop && !start && !end);
  // byday=1：额外返回「逐日」明细，供页面「按天明细」视图用。
  // 每天单独跑一次 summarize（同一套加总与比率重算规则），不是拿区间汇总去瞎拆。
  // 商品按天锁成「全店合计」一行（summarizeTotal）——商品 × 天会撑爆表格，
  // 而且用户要的是「这一天整店卖了多少」，不是每个商品每天一行。
  const byDay = String(req.query.byday) === '1' && !metaOnly;
  const list = await collectExtraDailyAsync(kind, shop, start, end, { metaOnly, carrier });
  const daySummary = (s) => (kind === 'product' ? summarizeTotal([s], kind) : summarize([s], kind));
  const payload = {
    kind,
    carrier: carrier || '全部',
    shops: list.map(x => ({
      shop: x.shop, dates: x.dates, days: x.dates.length,
      headers: x.summary.headers, rows: x.summary.rows,
      byDay: byDay ? x.snaps.map(s => {
        const sm = daySummary(s);
        return { date: s.date, headers: sm.headers, rows: sm.rows };
      }) : undefined,
    })),
  };
  _extraDailyCache.set(ck, { at: Date.now(), payload });
  // 只留最近 12 个组合，避免缓存本身把内存撑大（每个响应可达 6MB）
  if (_extraDailyCache.size > 12) {
    const oldest = [..._extraDailyCache.entries()].sort((a, b) => a[1].at - b[1].at)[0];
    if (oldest) _extraDailyCache.delete(oldest[0]);
  }
  res.json(payload);
});

// 哪些日期有数据（日历用来把没数据的日期灰掉，避免选到空区间）
app.get('/api/available-dates', (req, res) => {
  const { kind, shops } = req.query;
  const names = shops ? String(shops).split('|').filter(Boolean) : [];
  const cfg = loadCfg();
  const use = names.length ? names : cfg.shops.map(s => s.name);
  const set = new Set();

  for (const n of use) {
    if (kind === 'sales') {
      const c = loadCache(n);
      const daily = (c && c.daily) || {};
      Object.keys(daily).forEach(d => { if (daily[d]) set.add(d); });
    } else if (EXTRA_KINDS[kind]) {
      try { listDates(n, kind).forEach(d => set.add(d)); } catch (e) {}
    } else if (kind === 'refund' || kind === 'refundrt') {
      try { refundLib.listDays(n, kind === 'refundrt' ? 'rt' : 'pay').forEach(d => set.add(d)); } catch (e) {}
    }
  }

  res.json({ kind, dates: [...set].sort() });
});

app.get('/api/export-extra-daily', (req, res) => {
  const { kind, shop, start, end, save, cols, carrier } = req.query;
  if (!EXTRA_KINDS[kind]) return res.status(400).json({ error: '未知数据类型' });
  const list = collectExtraDaily(kind, shop, start, end, { carrier });
  if (!list.length) return res.status(404).json({ error: `没有 ${EXTRA_KINDS[kind]} 的按天数据（先用「近1天」抓一次）` });

  // 明细：所有天的列取并集，避免某天缺列导致错位
  const dimHeaders = ['店铺', '日期'];
  const colSet = new Set();
  for (const x of list) for (const s of x.snaps) (s.headers || []).forEach(h => colSet.add(h));
  let detailHeaders = dimHeaders.concat([...colSet].filter(h => h !== '统计周期'));

  // cols：页面上选了几列就导几列（店铺/日期 永远保留），跟屏幕所见一致
  const want = cols ? String(cols).split('|').filter(Boolean) : null;
  // 前端可能把「店铺/日期」也一起传上来（屏幕表头里有），这里剔除，避免出现两列同名
  if (want && want.length) detailHeaders = dimHeaders.concat(want.filter(h => h !== '店铺' && h !== '日期' && colSet.has(h)));

  // 按「日期 → 店铺 → 商品名」排序：用户要的是每天一段一段排好，自己在 Excel 里整合
  const snapsAll = [];
  for (const x of list) for (const s of x.snaps) snapsAll.push({ shop: x.shop, snap: s });
  snapsAll.sort((a, b) => a.snap.date === b.snap.date
    ? String(a.shop).localeCompare(String(b.shop), 'zh')
    : (a.snap.date < b.snap.date ? -1 : 1));
  const nameKey = colSet.has('商品名称') ? '商品名称' : (colSet.has('渠道名称') ? '渠道名称' : null);

  const detailRows = [];
  // 「这一天到底有没有这一列」必须区分清楚：
  //   罗盘的商品导出模板会变（18 / 20 / 21 / 29 / 32 / 36 / 37 / 66 / 83 列都见过），
  //   老的日子压根没有「电商平台补贴金额」这一列，导出成空白的话用户会当成 0。
  //   所以缺列写「未抓到数据」，列存在但罗盘自己给空值才留空。
  /**
   * 「按天明细」容量上限 —— 按**单元格总数**算，不按行数。
   *
   * 内存主要由「行 × 列」决定：xlsx 的 json_to_sheet 会把每个格子实例化成 JS 对象。
   * 实测（2026-12-10）：
   *   13.9 万行 × 84 列 ≈ 1165 万格 → 直接 OOM，6GB 堆也崩；
   *   13.9 万行 × 31 列 ≈  430 万格 → 18 秒、RSS 1.9GB，完好。
   * 所以固定「3 万行」是错的：列少时明明能全导（用户 36 天 3 店只要 31 列），
   * 却被砍到 8 天（用户当场反馈「我要 10-07~11-11」）。
   * 现在改成 600 万格上限：31 列可导 19 万行，够覆盖任何单店全区间；
   * 84 列则自动降到 7 万行，避免崩。
   */
  const DETAIL_CELL_LIMIT = 6000000;
  const DETAIL_ROW_LIMIT = Math.max(20000, Math.floor(DETAIL_CELL_LIMIT / Math.max(1, detailHeaders.length)));
  /**
   * 商品明细剔除「成交金额 = 0」的行（默认开，?zero=1 可保留全部）。
   *
   * 商品快照会把当天有曝光的商品**全部**列出来，没成交的也占一行：
   * 实测 3 店 × 36 天共 138,709 行，其中 120,255 行（86.7%）成交金额为 0。
   * 这些行既没有分析价值，又是内存爆掉的真正原因。剔掉后只剩 18,454 行，
   * 连完整 84 列都能一次导完（用户 2026-12-10 提议：「帮我踢掉成交金额为 0 的」）。
   */
  const skipZeroRows = kind === 'product' && String(req.query.zero) !== '1';
  let detailTotal = 0;         // 快照里的全部明细行（未过滤）
  let detailCut = 0;           // 被单元格上限截断、没导出的行数
  let detailZero = 0;          // 因成交金额为 0 被剔除的行数
  const missStat = new Map();   // 列名 -> 缺这一列的天数
  for (const { shop: sn, snap } of snapsAll) {
    const have = new Set(snap.headers || []);
    const rows = nameKey
      ? (snap.rows || []).slice().sort((a, b) => String(a[nameKey] || '').localeCompare(String(b[nameKey] || ''), 'zh'))
      : (snap.rows || []);
    for (const r of rows) {
      detailTotal++;
      if (skipZeroRows) {
        const gmv = Number(r['成交金额']);
        if (!isFinite(gmv) || gmv <= 0) { detailZero++; continue; }
      }
      if (detailRows.length >= DETAIL_ROW_LIMIT) { detailCut++; continue; }
      const row = { 店铺: sn, 日期: snap.date };
      for (const h of detailHeaders.slice(2)) {
        if (!have.has(h)) { row[h] = '未抓到数据'; continue; }
        row[h] = r[h] === undefined || r[h] === null ? '' : r[h];
      }
      detailRows.push(row);
    }
    for (const h of detailHeaders.slice(2)) if (!have.has(h)) missStat.set(h, (missStat.get(h) || 0) + 1);
  }
  const detailTruncated = detailCut > 0;
  const totalDays = snapsAll.length;

  const sumHeaders = ['店铺'].concat(list[0].summary.headers);
  const sumRows = [];
  for (const x of list) for (const r of x.summary.rows) sumRows.push({ 店铺: x.shop, ...r });

  // view=day：页面在「按天明细」视图时，导出第一张表要和屏幕同口径。
  // 商品：每天把所有商品压成一行（summarizeTotal）；
  // 直播：每天按渠道各一行，「整体」是当天合计 —— 与页面完全一致，
  //       罗盘的「同行同级优秀值」是行业参照、不是本店渠道，和页面一样剔除。
  const dayView = String(req.query.view) === 'day';
  const dayRows = [];
  if (dayView) {
    for (const x of list) {
      for (const s of x.snaps) {
        const one = kind === 'product' ? summarizeTotal([s], kind) : summarize([s], kind);
        let rows = one.rows || [];
        if (kind !== 'product') {
          const real = rows.filter(r => String(r['渠道名称'] || '') !== '同行同级优秀值');
          if (real.length) rows = real;
        }
        for (const r of rows) {
          const out = { 店铺: x.shop, 日期: s.date };
          // 累加会带出 423973.9399999999 这种浮点噪声，按 6 位小数收敛（比率精度不受影响）
          for (const [k, v] of Object.entries(r)) out[k] = (typeof v === 'number' && isFinite(v)) ? Math.round(v * 1e6) / 1e6 : v;
          dayRows.push(out);
        }
      }
    }
    dayRows.sort((a, b) => a.日期 === b.日期
      ? String(a.店铺).localeCompare(String(b.店铺), 'zh')
      : (a.日期 < b.日期 ? -1 : 1));
  }

  // 给表套上数字格式：比率列显示成 21.71%（值仍是 0.2171，能继续参与计算），
  // 金额两位小数，人数/次数千分位。原来全是裸小数，肉眼很难判断量级。
  const applyNumFmt = (ws, isRate, isMoney, isInt) => {
    if (!ws['!ref']) return;
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let C = range.s.c; C <= range.e.c; C++) {
      const hCell = ws[XLSX.utils.encode_cell({ r: range.s.r, c: C })];
      const head = hCell ? String(hCell.v || '') : '';
      // 比率按 4 位小数显示，跟界面上的「原始精度」保持一致（单元格里仍是完整值，只是显示格式）
      const fmt = isRate(head) ? '0.0000%' : isInt(head) ? '#,##0' : isMoney(head) ? '#,##0.00' : null;
      if (!fmt) continue;
      for (let R = range.s.r + 1; R <= range.e.r; R++) {
        const cell = ws[XLSX.utils.encode_cell({ r: R, c: C })];
        if (cell && typeof cell.v === 'number') cell.z = fmt;
      }
    }
  };
  // 「效率」是倍数不是百分比（投放效率 28.4 倍 ≠ 2840%），名字里含「率」字，必须排除
  const isRate = (h) => /率|占比|比例/.test(h) && !/效率/.test(h);
  const isInt = (h) => /人数|笔数|订单数|件数|次数|天数/.test(h);
  const isMoney = (h) => /金额|消耗|客单价|支付|补贴|优惠券/.test(h) && !isRate(h);

  const wb = XLSX.utils.book_new();
  // 按天视图：第一张就是屏幕上的那张表（每天一行），明细/区间汇总照旧放后面备查
  /**
   * 第一张 sheet 必须和屏幕上看到的那张表一致，否则用户打开 Excel 会以为「导错了」。
   * 商品页默认是「区间汇总」（每个商品一行、没有日期列），以前却永远把「按天明细」放第一张：
   * 按日期排序后前一千多行全是同一天，用户看到满屏「2026-10-07」直接判定「日期不对」
   *（2026-12-10 反馈）。只有屏幕切到「按天明细」时才把按天表放前面。
   */
  const addDaySummarySheet = () => {
    if (!(dayView && dayRows.length)) return;
    const ws0 = XLSX.utils.json_to_sheet(dayRows);
    ws0['!cols'] = [{ wch: 22 }, { wch: 12 }].concat(Object.keys(dayRows[0]).slice(2).map(h => ({ wch: h.length > 8 ? 16 : 12 })));
    if (ws0['!ref']) { ws0['!freeze'] = { xSplit: 2, ySplit: 1 }; applyNumFmt(ws0, isRate, isMoney, isInt); }
    XLSX.utils.book_append_sheet(wb, ws0, '按天汇总');
  };
  const addSumSheet = () => {
    const ws2 = XLSX.utils.json_to_sheet(sumRows);
    ws2['!cols'] = sumHeaders.map(h => ({ wch: h.length > 8 ? 16 : 12 }));
    if (ws2['!ref']) { ws2['!freeze'] = { xSplit: 1, ySplit: 1 }; applyNumFmt(ws2, isRate, isMoney, isInt); }
    XLSX.utils.book_append_sheet(wb, ws2, '区间汇总');
  };
  const addDetailSheet = () => {
    const ws1 = XLSX.utils.json_to_sheet(detailRows);
    ws1['!cols'] = [{ wch: 22 }, { wch: 12 }].concat(detailHeaders.slice(2).map(h => ({ wch: h.length > 8 ? 16 : 12 })));
    if (ws1['!ref']) { ws1['!freeze'] = { xSplit: 2, ySplit: 1 }; applyNumFmt(ws1, isRate, isMoney, isInt); }
    XLSX.utils.book_append_sheet(wb, ws1, '按天明细');
  };

  if (dayView) {
    addDaySummarySheet();   // 屏幕=按天明细 → 第一张按天汇总
    addDetailSheet();
    addSumSheet();
  } else {
    addSumSheet();          // 屏幕=区间汇总 → 第一张就是屏幕那张表
    addDetailSheet();
  }

  // 有列缺失时才加第三个 sheet：把「哪一列少几天」写清楚。
  // 不加这页的话，用户看到区间汇总里「电商平台补贴金额 4,831.99」会以为是全区间合计，
  // 其实是 36 天里只有 12 天有这一列——差额不是漏算，是那 24 天罗盘导出里没有这一列。
  if (missStat.size || detailTruncated || detailZero > 0) {
    const totalSnaps = snapsAll.length;
    const missRows = [...missStat.entries()]
      .sort((a, b) => b[1] - a[1])
      .map(([col, n]) => ({
        列名: col,
        有数据快照数: totalSnaps - n,
        缺列快照数: n,
        覆盖率: (totalSnaps - n) / totalSnaps,
      }));
    const aoa = [
      ['数据完整性说明'],
      [''],
      ...(detailZero > 0 ? [
        [`「按天明细」已剔除 ${detailZero.toLocaleString()} 行「成交金额 = 0」的商品（当天有曝光、但整店这个商品没卖出）。`],
        [`  实际导出 ${detailRows.length.toLocaleString()} 行「有成交」的商品明细，覆盖全区间每一天。`],
        ['  快照里这类 0 成交商品占了八成以上，剔除后明细更干净，也能一次导完整个区间。'],
        [''],
      ] : []),
      ...(detailTruncated ? [
        [`⚠「按天明细」只导出了前 ${DETAIL_ROW_LIMIT.toLocaleString()} 行（本区间共 ${detailTotal.toLocaleString()} 行，未导出 ${detailCut.toLocaleString()} 行）。`],
        [`  明细实际覆盖日期：${detailRows[0] ? detailRows[0].日期 : '—'} ~ ${detailRows.length ? detailRows[detailRows.length - 1].日期 : '—'}（更晚的日期没有明细）。`],
        ['  数据量过大时全量导出会把程序内存撑爆（实测 13 万行 × 84 列会直接崩溃），所以做了保护性截断。'],
        ['  需要完整明细：把日期范围缩小（建议单店一次不超过 7 天），或分店铺分别导出。'],
        ['  「区间汇总」「按天汇总」不受影响，仍是全区间完整数据。'],
        [''],
      ] : []),
      ['「按天明细」里部分单元格显示「未抓到数据」，意思是：那一天的原始导出文件里没有这一列。'],
      ['原因是罗盘商品导出的模板会随版本变化（见过 18 / 20 / 21 / 29 / 32 / 36 / 37 / 66 / 83 列），'],
      ['老日子用的旧模板，本来就不含「电商平台补贴金额」「千川智能优惠券金额」等列。'],
      ['「区间汇总」里这些列的合计只统计有数据的天，不是整段区间的全额。'],
      [''],
      ['补法：把缺失的日期重新补抓一次即可——程序会在抓取前自动把罗盘「指标配置」勾全，'],
      ['      再导出的文件就是完整列了（页面上：商品 → 选好日期 → 点「补抓这段历史」）。'],
      [''],
      ['列名', '有数据快照数', '缺列快照数', '覆盖率'],
    ].concat(missRows.map(r => [r.列名, r.有数据快照数, r.缺列快照数, r.覆盖率]));
    const ws3 = XLSX.utils.aoa_to_sheet(aoa);
    ws3['!cols'] = [{ wch: 34 }, { wch: 16 }, { wch: 14 }, { wch: 12 }];
    // 表头行位置是动态的（上面可能插了「明细截断」的几行），不能写死索引，
    // 否则覆盖率那一列的百分比格式会套到说明文字上
    const headRow = aoa.findIndex(r => r[0] === '列名');
    for (let R = (headRow >= 0 ? headRow + 1 : 0); R < aoa.length; R++) {
      const c = ws3[XLSX.utils.encode_cell({ r: R, c: 3 })];
      if (c && typeof c.v === 'number') c.z = '0.00%';
    }
    XLSX.utils.book_append_sheet(wb, ws3, '数据说明');
  }

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const dStart = start || list.flatMap(x => x.dates).sort()[0];
  const dEnd = end || list.flatMap(x => x.dates).sort().pop();
  const title = dayView ? `${EXTRA_KINDS[kind]}按天汇总` : `${EXTRA_KINDS[kind]}按天`;
  // 文件名带上店铺 + 自定义区间 + 售卖类型，下载后一眼能认出是哪份
  // （原来只有「商品数据按天_起_止」，下载目录里几份同名分不清是哪店哪个售卖类型）
  const shNames = [...new Set(list.map(x => x.shop))];
  const shopPart = shNames.length === 1 ? shNames[0] : (shNames.length ? `${shNames.length}店` : '多店');
  const carrierPart = (kind === 'product' && carrier && String(carrier) !== '全部') ? `_${carrier}` : '';
  const base = `${shopPart}_${title}${carrierPart}_${dStart}_${dEnd}`.replace(/[\\/:*?"<>|]/g, '-');

  if (String(save) === '1') {
    const monthDir = path.join(archiveDir(), String(dEnd || '').slice(0, 7) || 'unknown');
    try { fs.mkdirSync(monthDir, { recursive: true }); } catch (e) {}
    const file = path.join(monthDir, base + '.xlsx');
    fs.writeFileSync(file, buf);
    exportArchive.record({
      buf, fname: base + '.xlsx', kind, label: title,
      range: `${dStart}~${dEnd}`, rows: detailRows.length,
    });
    return res.json({ ok: true, file, rows: detailRows.length, sheets: wb.SheetNames.length, bytes: buf.length });
  }

  sendExport(res, {
    buf, fname: base + '.xlsx', kind,
    label: title, range: `${dStart}~${dEnd}`, rows: detailRows.length,
  });
});

// 手动触发一次存档（界面按钮用）
// 带 year = 存「整个往年」（如 2025 全年），落到 data/archive/2025年度/，和今年那份滚动的分开
app.post('/api/archive-now', (req, res) => {
  const cfg = loadCfg();
  const thisYear = new Date().getFullYear();
  const year = Number((req.body && req.body.year) || 0);
  if (year && (year < 2000 || year > thisYear)) return res.status(400).json({ error: '年份不合法' });

  let shopsData = collectShopsData(cfg.shops.map(s => s.name));
  if (!shopsData.length) return res.status(404).json({ error: '没有可存档的数据' });

  try {
    // 往年：只留该年有数据的店铺，否则会生成一堆空 sheet
    if (year && year !== thisYear) {
      shopsData = shopsData.filter(sd => Object.keys(sd.daily || {}).some(d => d.startsWith(`${year}-`)));
      if (!shopsData.length) return res.status(404).json({ error: `${year} 年没有任何已入库数据` });
      const r = saveDailyArchive({
        shopsData, start: `${year}-01-01`, end: `${year}-12-31`,
        tag: `按天数据_${year}年`, subdir: `${year}年度`,
      });
      return res.json({ ok: true, year, ...r });
    }

    const r = saveDailyArchive({ shopsData, start: yearStart(), end: todayStr() });
    res.json({ ok: true, ...r });
  } catch (err) {
    res.status(500).json({ error: '存档失败：' + err.message });
  }
});

// 明细表
app.get('/api/detail', (req, res) => {
  const shop = activeShop();
  const cache = shop ? loadCache(shop.name) : null;
  if (!cache) return res.status(404).json({ error: '无数据' });
  const { type, start, end } = req.query;
  const s = start || cache.meta.rangeStart;
  const e = end || cache.meta.rangeEnd;
  const src = type === 'product' ? cache.product : type === 'account' ? cache.account : cache.carrier;
  const rows = (src || []).filter(r => r.date >= s && r.date <= e);
  res.json({ rows: rows.slice(0, 5000), total: rows.length });
});

// ================= 多店铺汇总 =================

const TARGETS_FILE = path.join(CONFIG_DIR, 'targets.json');
function loadTargets() {
  try { return JSON.parse(fs.readFileSync(TARGETS_FILE, 'utf8')); } catch (e) { return {}; }
}
function saveTargets(t) { fs.writeFileSync(TARGETS_FILE, JSON.stringify(t, null, 2), 'utf8'); }

app.get('/api/targets', (req, res) => res.json(loadTargets()));
app.post('/api/targets', (req, res) => {
  const { name, selfTarget, talentTarget } = req.body || {};
  if (!name) return res.status(400).json({ error: '缺少店铺名' });
  const t = loadTargets();
  t[name] = { selfTarget: Number(selfTarget) || 0, talentTarget: Number(talentTarget) || 0 };
  saveTargets(t);
  res.json({ ok: true, targets: t });
});

/** 单店某区间汇总：自营 / 达播 / 退款(退款时间) 等 */
function shopAgg(shopName, s, e) {
  const cache = loadCache(shopName);
  if (!cache) return null;
  const dates = Object.keys(cache.daily).filter(d => d >= s && d <= e).sort();
  if (!dates.length) return { ...emptyAgg(shopName), noData: true };
  const self = aggregate(cache.daily, s, e, '自营');
  const talent = aggregate(cache.daily, s, e, '合作(达播)');
  const all = aggregate(cache.daily, s, e, '全店');

  // 把「全店」口径的 58 个指标原样平铺出来（key 用罗盘原字段名），
  // 这样「选择列」里能选到任意指标，不必每加一个就改一次这里。
  // 自营/达播/退款 等简写 key 保留在下面，兼容用户已经保存的列配置。
  const flat = {};
  for (const [k, v] of Object.entries(all)) {
    if (k.startsWith('__')) continue;
    flat[k] = v;
  }

  // 自营 / 达播口径：同一批指标按口径各铺一份（与按天分支保持完全一致）
  const scoped = {};
  for (const m of SCOPE_SUM_METRICS) {
    scoped[scopeKey('自营', m)] = self[m] || 0;
    scoped[scopeKey('达播', m)] = talent[m] || 0;
  }

  return {
    name: shopName,
    days: dates.length,
    自营: self['成交金额'] || 0,
    达播: talent['成交金额'] || 0,
    退款: all['成交退款金额（退款时间）'] || 0,
    退款支付时间: all['成交退款金额（支付时间）'] || 0,
    退款率: all['退款率（支付时间）'] || 0,
    自营退款: self['成交退款金额（退款时间）'] || 0,
    达播退款: talent['成交退款金额（退款时间）'] || 0,
    ...flat,
    ...scoped,
    覆盖起: dates[0],
    覆盖止: dates[dates.length - 1],
  };
}
function emptyAgg(shopName) {
  return {
    name: shopName, days: 0,
    自营: 0, 达播: 0, 成交金额: 0, 用户支付金额: 0,
    退款: 0, 退款支付时间: 0, 退款率: 0, 成交订单数: 0,
    自营退款: 0, 达播退款: 0, 覆盖起: null, 覆盖止: null,
  };
}

/**
 * 汇总视图的列定义 —— 页面「选择列」和导出共用。
 *
 * 前面是「自营 / 达播口径」的组合列（自营·用户支付金额 等）+ 几个历史简写 key
 * （退款/退款率…），简写保留是为了兼容用户已保存的列配置；
 * 其余全部由 METRIC_AGG 自动生成，以后新增指标只改 lib/excel.js 一处即可。
 * 前端不再自己维护一份清单，而是通过 /api/metric-defs 读取同一份定义，避免两边漂移。
 */
const SUM_KIND = (k) =>
  (/率|占比|费比/.test(k) ? 'pct'
    : /人数|笔数|订单数|件数|次数|订单量/.test(k) ? 'int' : 'money');

/**
 * 口径拆分的指标清单。只放「可累加」的：比率类（退款率等）在跨天/跨店合并时必须
 * 用「分子之和 ÷ 分母之和」重算，不能直接相加，所以不在这里铺，避免汇总页出现错数。
 */
const SCOPE_NAMES = ['自营', '达播'];
const SCOPE_SUM_METRICS = [
  '成交金额', '用户支付金额', '结算金额',
  '成交退款金额（支付时间）', '成交退款金额（退款时间）', '退款金额（支付时间）',
  '成交订单数', '成交人数',
  '投放消耗（店铺被投）', '投放贡献成交金额',
];
const scopeKey = (sc, m) => `${sc}·${m}`;
/** 默认选中的列（不带 col 参数时用），与前端 DEFAULT_COLS 保持一致 */
const DEFAULT_SUM_COLS = [scopeKey('自营', '成交金额'), scopeKey('达播', '成交金额'), '退款'];
/** 老配置的简写 key → 新 key；只在「读已保存列配置」时用，存储里不再写简写 */
const SCOPE_LEGACY_ALIAS = {
  自营: scopeKey('自营', '成交金额'),
  达播: scopeKey('达播', '成交金额'),
  自营退款: scopeKey('自营', '成交退款金额（退款时间）'),
  达播退款: scopeKey('达播', '成交退款金额（退款时间）'),
};

const SUM_COL_DEFS = (() => {
  /**
   * 自营 / 达播口径（2026-11-12 加）：
   * 罗盘每个指标都能按「自营 / 合作(达播)」拆开看，我们以前只拆了成交金额和退款，
   * 想看「自营用户支付金额」只能回罗盘翻。这里把常用且可累加的指标统一按口径铺一份，
   * key 形如 `自营·用户支付金额`；老配置里的简写 key（自营/达播/自营退款/达播退款）继续兼容。
   */
  const legacy = [
    ...SCOPE_NAMES.flatMap(sc => SCOPE_SUM_METRICS.map(m => ({
      key: scopeKey(sc, m),
      label: sc + m,
      kind: SUM_KIND(m),
      agg: 'sum',
      scope: sc,
    }))),
    { key: '退款',        label: '成交退款金额（退款时间）',       kind: 'money', agg: 'sum' },
    { key: '成交金额',    label: '成交金额',                     kind: 'money', agg: 'sum' },
    { key: '用户支付金额', label: '用户支付金额',                 kind: 'money', agg: 'sum' },
    { key: '退款支付时间', label: '成交退款金额（支付时间）',       kind: 'money', agg: 'sum' },
    { key: '退款率',      label: '退款率（支付时间）',             kind: 'pct',   agg: 'ratio' },
    { key: '成交订单数',  label: '成交订单数',                   kind: 'int',   agg: 'sum' },
  ];
  // 去重要按 key 和 label 各去一次：
  //   key   —— 成交金额 / 用户支付金额 / 成交订单数 已经就是罗盘原名
  //   label —— 简写 key 的显示名与罗盘原名一致（退款→成交退款金额（退款时间）、
  //            退款支付时间→成交退款金额（支付时间）、退款率→退款率（支付时间）），
  //            不去掉的话弹窗里会出现两个一模一样的指标，用户根本分不清该勾哪个
  const seen = new Set(legacy.map(c => c.key));
  const seenLabel = new Set(legacy.map(c => c.label));
  const rest = Object.keys(METRIC_AGG)
    .filter(k => !seen.has(k) && !seenLabel.has(k))
    .map(k => ({
      key: k,
      label: k,
      kind: SUM_KIND(k),
      agg: METRIC_AGG[k].agg,          // sum / ratio / none，前端据此决定是否标注「不支持区间汇总」
      dedup: !!METRIC_AGG[k].dedup,
      rolling: !!METRIC_AGG[k].rolling,
    }));
  return [...legacy, ...rest];
})();

// 列定义对外暴露一份，供前端渲染「选择列」，保证两边永远同一套
app.get('/api/metric-defs', (req, res) => res.json({ cols: SUM_COL_DEFS }));

/**
 * 汇总视图的唯一数据源 —— 页面 /api/summary 和导出 /api/summary-export 都走这里。
 * 以前导出是另写一套「一店一行」的逻辑，于是页面上换成「按天汇总」后导出还是按店铺，
 * 用户看到的表和拿到的表对不上。现在只要视图参数一样，两者必然一致。
 *
 * byDay=false          → 一行 = 一个店铺（店铺列）
 * byDay=true, sum=false → 一行 = 一个店铺的一天（店铺 + 日期）
 * byDay=true, sum=true  → 一行 = 一天（全部店铺合计，日期）
 */
function buildSummary({ start, end, names, byDay = false, sum = false, sort = 'shop' }) {
  const num = (v) => (typeof v === 'number' && isFinite(v) ? v : 0);

  // 重算出来的比率/单价统一精度，避免 JSON 里冒出 458.6176097675511 这种长尾
  // 率/占比保留 6 位（罗盘自己只到 4 位），单价等金额保留 2 位 —— 与 lib/excel.js 的 aggregate 保持一致
  const roundRatio = (k, v) => {
    if (!Number.isFinite(v)) return null;
    return /率|占比|费比/.test(k) ? Math.round(v * 1e6) / 1e6 : Math.round(v * 100) / 100;
  };

  // 区间里一条数据都没有时，合计不能显示成 0（0 会被当成「真的 0 成交」）→ 留空，页面显示「—」
  const blankTotal = (rows, total) => {
    const hasAny = (rows || []).some(r => r && !r.noCache && !r.noData && (r.date === undefined || r.date));
    if (!hasAny) for (const k of Object.keys(total)) if (typeof total[k] === 'number') total[k] = null;
    return total;
  };

  // 可累加的列：简写列（自营/达播/退款…）+ 指标表里所有 sum 类。
  // 不硬编码清单，新增指标只要进 lib/excel.js 的 METRIC_AGG 就自动生效。
  const SUM_KEYS = [...new Set([
    '自营', '达播', '退款', '退款支付时间', '自营退款', '达播退款', '退款金额支付时间',
    ...SCOPE_NAMES.flatMap(sc => SCOPE_SUM_METRICS.map(m => scopeKey(sc, m))),
    ...Object.keys(METRIC_AGG).filter(k => METRIC_AGG[k].agg === 'sum'),
  ])];

  /**
   * 把一批行折叠成合计行。
   *   sum   → 直接相加
   *   ratio → 用「分子之和 ÷ 分母之和」重算（把比率相加会放大成 N 倍，是报表最典型的错法）
   *   none  → 留 null（滚动快照 / 罗盘不给分子，多区间无法还原，页面显示「—」）
   */
  const foldRows = (list) => {
    const o = { name: '合计', date: '' };
    for (const k of SUM_KEYS) o[k] = list.reduce((x, r) => x + num(r[k]), 0);
    for (const f of RATIO_METRICS) {
      const a = o[f.num], b = o[f.den];
      o[f.key] = (a !== undefined && b > 0) ? roundRatio(f.key, (a / b) * (f.mul || 1)) : null;
    }
    o.退款率 = o['用户支付金额'] > 0 ? roundRatio('退款率', o['退款金额支付时间'] / o['用户支付金额']) : null;
    for (const k of RAW_ONLY_METRICS) if (!(k in o)) o[k] = null;
    return o;
  };

  // 按天拆分：一行 = 一个店铺的某一天；sum=true 时再按日期合并成「全部店铺」一行
  if (byDay) {
    const rows = [];
    for (const n of names) {
      const c = loadCache(n);
      if (!c) { rows.push({ name: n, date: null, noCache: true }); continue; }
      const fetchedAt = (c.meta && c.meta.fetchedAt) || null;
      const ds = Object.keys(c.daily)
        .filter(d => (!start || d >= start) && (!end || d <= end))
        .sort();
      if (!ds.length) { rows.push({ name: n, date: null, noCache: true }); continue; }
      for (const d of ds) {
        const day = c.daily[d] || {};
        const all = day['全店'] || {};
        const self = day['自营'] || {};
        const tal = day['合作(达播)'] || {};
        const nz = (v) => (v === null || v === undefined ? null : v);
        // 单日行：全店口径的 58 个指标原样带上（罗盘原值，不做任何重算）
        const flat = {};
        for (const [k, v] of Object.entries(all)) {
          if (typeof v === 'number' && isFinite(v)) flat[k] = v;
        }
        // 自营 / 达播口径：同一批指标按口径各铺一份（只铺常用可累加的，见 SCOPE_SUM_METRICS）
        const scoped = {};
        for (const m of SCOPE_SUM_METRICS) {
          scoped[scopeKey('自营', m)] = nz(self[m]);
          scoped[scopeKey('达播', m)] = nz(tal[m]);
        }
        rows.push({
          name: n,
          date: d,
          fetchedAt,
          自营: nz(self['成交金额']),
          达播: nz(tal['成交金额']),
          退款: nz(all['成交退款金额（退款时间）']),
          退款支付时间: nz(all['成交退款金额（支付时间）']),
          退款率: nz(all['退款率（支付时间）']),
          自营退款: nz(self['成交退款金额（退款时间）']),
          达播退款: nz(tal['成交退款金额（退款时间）']),
          // 退款率的分子：罗盘的「退款率（支付时间）」是它 ÷ 用户支付金额
          // （实测全量 2096 条吻合，用「成交退款金额（支付时间）」算是错的）
          退款金额支付时间: nz(all['退款金额（支付时间）']),
          ...flat,
          ...scoped,
        });
      }
    }

    // 按天汇总：把同一天的多个店铺合成一行。
    // 比率类必须用「汇总后的分子 ÷ 分母」重算，直接相加会放大成 N 倍（N=店铺数）
    if (sum) {
      const byDate = new Map();
      for (const r of rows) {
        if (!r.date) continue;
        let a = byDate.get(r.date);
        if (!a) {
          a = { name: '全部店铺', date: r.date, fetchedAt: r.fetchedAt, shops: 0 };
          SUM_KEYS.forEach(k => { a[k] = 0; });
          byDate.set(r.date, a);
        }
        a.shops++;
        for (const k of SUM_KEYS) {
          const v = r[k];
          if (typeof v === 'number' && isFinite(v)) a[k] += v;
        }
        if (r.fetchedAt && (!a.fetchedAt || r.fetchedAt > a.fetchedAt)) a.fetchedAt = r.fetchedAt;
      }
      const dayRows = [...byDate.values()].sort((x, y) => (x.date < y.date ? -1 : 1));
      const outRows = dayRows.map(a => {
        const o = { name: a.name, date: a.date, fetchedAt: a.fetchedAt, shops: a.shops };
        for (const k of SUM_KEYS) o[k] = a[k];
        for (const f of RATIO_METRICS) {
          const n0 = o[f.num], d0 = o[f.den];
          o[f.key] = (d0 > 0 && n0 !== undefined) ? roundRatio(f.key, (n0 / d0) * (f.mul || 1)) : null;
        }
        o.退款率 = o['用户支付金额'] > 0 ? roundRatio('退款率', o['退款金额支付时间'] / o['用户支付金额']) : null;
        for (const k of RAW_ONLY_METRICS) if (!(k in o)) o[k] = null;
        return o;
      });

      const total = foldRows(outRows);

      // 参与汇总的店铺数（去重后），前端状态栏要显示「N 个店铺合计」
      const shopCount = new Set(rows.filter(r => r.date).map(r => r.name)).size;
      return { byDay: true, summed: true, shopCount, range: { start, end }, rows: outRows, total: blankTotal(outRows, total) };
    }

    // 按天明细的排序：按店铺（保持用户拖出来的店铺顺序）或按天。
    // 以前是前端排的，导出的文件拿不到这个顺序，所以挪到后端统一处理。
    const pos = new Map(names.map((n, i) => [n, i]));
    const rank = (n) => (pos.has(n) ? pos.get(n) : 999);
    rows.sort((a, b) => {
      const da = a.date || '', db = b.date || '';
      if (sort === 'date') {
        if (da !== db) return da < db ? -1 : 1;
        return rank(a.name) - rank(b.name);
      }
      const ra = rank(a.name), rb = rank(b.name);
      if (ra !== rb) return ra - rb;
      return da < db ? -1 : (da > db ? 1 : 0);
    });

    const total = foldRows(rows);
    return { byDay: true, range: { start, end }, rows, total: blankTotal(rows, total) };
  }

  const rows = names.map(n => {
    const a = shopAgg(n, start, end) || { ...emptyAgg(n), noCache: true };
    const c = loadCache(n);
    return { ...a, fetchedAt: (c && c.meta && c.meta.fetchedAt) || null };
  });
  const total = foldRows(rows);

  return { range: { start, end }, rows, total: blankTotal(rows, total) };
}

app.get('/api/summary', (req, res) => {
  const { start, end, shops, byDay, sum, sort } = req.query;
  const cfg = loadCfg();
  const names = shops ? String(shops).split('|').filter(Boolean)
                      : cfg.shops.map(s => s.name);
  res.json(buildSummary({
    start, end, names,
    byDay: String(byDay) === '1',
    sum: String(sum) === '1',
    sort: sort || 'shop',
  }));
});

/** 载体构成聚合（页面 / 按天 / 导出共用一套口径）——实现与去重说明见 lib/carrier.js */


/**
 * 直播口径对照：罗盘「直播复盘」页只统计自营直播，达播（合作）直播只出现在
 * 成交页的「载体构成」里。直播面板把两边数字并排显示，用户才不会以为少抓了。
 * 返回区间内 carrier=直播 的 自营 / 合作 用户支付金额合计。
 */
app.get('/api/live-scope', (req, res) => {
  const { shop, start, end } = req.query;
  if (!shop) return res.status(400).json({ error: '缺少 shop' });
  const cache = loadCache(shop);
  if (!cache) return res.json({ shop, found: false, self: 0, blogger: 0, days: 0 });
  const s = start || '', e = end || '';
  let self = 0, blogger = 0;
  const days = new Set();
  for (const c of (cache.carrier || [])) {
    if (c.carrier !== '直播') continue;
    if (s && c.date < s) continue;
    if (e && c.date > e) continue;
    const v = (c.metrics && c.metrics['用户支付金额']) || 0;
    if (c.scope === '自营') self += v; else blogger += v;
    days.add(c.date);
  }
  const r2 = n => Math.round(n * 100) / 100;
  res.json({ shop, found: true, self: r2(self), blogger: r2(blogger), days: days.size });
});

/**
 * 载体构成用的虚拟 cache：单店直接用原 cache，多店把 carrier 拼起来（douyinId 加店名前缀，
 * 防止 carrierPivot 按 douyinId 去重时把不同店的同一账号当成改名重复丢掉），
 * daily 用合并后的（差额自检的「成交概览」基准要和载体合计同一批店）。
 * /api/carrier-daily 和 /api/carrier-daily-export 共用，避免两边口径漂移。
 */
function carrierCacheFor(names) {
  const pairs = names.map(n => [n, loadCache(n)]).filter(([, c]) => c);
  const realNames = pairs.map(([n]) => n);
  const caches = pairs.map(([, c]) => c);
  if (!caches.length) return { cache: null, realNames, caches, missingShops: names };
  let cache = caches[0];
  if (caches.length > 1) {
    const carrier = [];
    for (let i = 0; i < caches.length; i++) {
      for (const r of (caches[i].carrier || [])) {
        // 只给「有抖音号」的行加店名前缀。商品卡渠道来源（通用功能/顶tab聚合/分享…）没有抖音号，
        // 若给空值也加上前缀，它就不再是空串，会被 carrierPivot 的「达人改名去重」误判：
        // 同一天同载体、指标恰好相同的两个来源会被当成同一个人改名，丢掉一条，
        // 再由「校准成交概览」补成未归类差额（2026-12-07 实测：运动专卖店 12-06 通用功能/顶tab聚合 各 224）。
        carrier.push({ ...r, douyinId: r.douyinId ? (realNames[i] + '\u0001' + r.douyinId) : '' });
      }
    }
    cache = { ...caches[0], carrier, daily: mergeDailyForData(caches), carrierGmv: mergeCarrierGmvForData(caches) };
  }
  return { cache, realNames, caches, missingShops: names.filter(n => !realNames.includes(n)) };
}

app.get('/api/carrier-daily', (req, res) => {
  const shopsParam = req.query.shops ? String(req.query.shops).split('|').filter(Boolean) : null;
  const active = activeShop();
  const names = shopsParam && shopsParam.length ? shopsParam : (active ? [active.name] : []);
  if (!names.length) return res.status(404).json({ error: '无数据' });

  const { cache, realNames, caches, missingShops } = carrierCacheFor(names);
  if (!cache) return res.status(404).json({ error: '无数据' });
  const multi = realNames.length > 1;

  const { start, end } = req.query;
  const s = start || caches.map(c => c.meta && c.meta.rangeStart).filter(Boolean).sort()[0];
  const e = end || caches.map(c => c.meta && c.meta.rangeEnd).filter(Boolean).sort().pop();
  // metric：对应罗盘「载体/账号构成 → 指标配置」，取值见 CARRIER_METRICS
  const metric = CARRIER_METRICS.includes(req.query.metric) ? req.query.metric : '成交金额';
  // align=true：以「成交概览」为准，把载体表覆盖不到的差额单列为「未归类差额」，
  // 保证合计恒等于罗盘成交金额（差 0）。去重只能解决改名重复，源表缺行/「更多账号」重叠要靠它。
  const { CARRIERS, data, dates, scale, dupDropped, dupAmount, align } = carrierPivot(cache, s, e, { align: true, metric });
  // 差额自检：只跟「有载体数据的那些天」的成交概览比，否则大区间里没抓载体的日子会被算成假差异。
  // 换成别的指标时没有可比基准（概览里没有同日同口径的对照），diff 给 null，页面不显示差额提示。
  let diff = null;
  if (metric === '成交金额') {
    let carrSum = 0;
    for (const dt of dates) {
      const o = data[dt] || {};
      for (const sc of ['自营', '达播']) for (const c of CARRIERS) carrSum += (o[sc] || {})[c] || 0;
    }
    let headSum = 0;
    for (const d of dates) {
      const row = (cache.daily || {})[d] || {};
      headSum += (row['全店'] || {})['成交金额'] || 0;
    }
    diff = Math.round((carrSum - headSum) * 100) / 100;
  }
  // 多店时若有店在这个区间完全没有载体明细，它的成交会被算进「未归类差额」——
  // 数学上没错，但看着像载体抓漏了，必须把店名带出去让界面说明。
  const missingCarrierShops = [];
  if (multi) {
    for (let i = 0; i < caches.length; i++) {
      const hit = (caches[i].carrier || []).some(r => r.date >= s && r.date <= e);
      if (!hit) missingCarrierShops.push(realNames[i]);
    }
  }
  res.json({
    carriers: CARRIERS, dates, data, scale, range: { start: s, end: e },
    shopName: multi ? `${realNames.length} 店合计` : realNames[0],
    shopNames: realNames,
    multiShop: multi,
    missingShops,
    missingCarrierShops,
    diff, dupDropped, dupAmount, align, metric, metrics: CARRIER_METRICS,
  });
});

/**
 * 载体构成导出 Excel（布局跟页面一致：单日 = 载体×口径；多日 = 项目×日期）
 *
 * 2026-12-07 修：以前这里只认 activeShop()，完全没看单店明细勾了哪些店 ——
 * 用户勾着「鞋服店」点导出，拿到的却是官旗的数据和文件名（activeShop 还是官旗）。
 * 现在和 /api/carrier-daily 用同一个 carrierCacheFor()，勾几家导几家，多店自动合并。
 */
app.get('/api/carrier-daily-export', (req, res) => {
  const shopsParam = req.query.shops ? String(req.query.shops).split('|').filter(Boolean) : null;
  const active = activeShop();
  const names = shopsParam && shopsParam.length ? shopsParam : (active ? [active.name] : []);
  if (!names.length) return res.status(404).send('无数据');

  const { cache, realNames, caches } = carrierCacheFor(names);
  if (!cache) return res.status(404).send('无数据');
  const multi = realNames.length > 1;
  const shopLabel = multi ? `${realNames.length}店合计` : realNames[0];

  const { start, end } = req.query;
  const s = start || caches.map(c => c.meta && c.meta.rangeStart).filter(Boolean).sort()[0] || cache.meta.rangeStart;
  const e = end || caches.map(c => c.meta && c.meta.rangeEnd).filter(Boolean).sort().pop() || cache.meta.rangeEnd;
  const metric = CARRIER_METRICS.includes(req.query.metric) ? req.query.metric : '成交金额';
  // 默认同时导出「按月汇总」+「按天明细」两张表（用户两个都要）；
  // 旧链接若显式带 group=month / group=day 仍兼容，只导出对应那一张。
  const group = String(req.query.group || 'both');
  const wantMonth = group !== 'day';
  const wantDay = group !== 'month';

  const wb = XLSX.utils.book_new();
  const safeSheet = (raw, fallback) => (String(raw || '').replace(/[\\/*?:\[\]]/g, '_').slice(0, 31) || fallback);
  let dayCount = 0, monthCount = 0;

  /** 往工作簿追加某个口径/店铺的按月与按天表；返回是否有表加入 */
  const addTables = (c, titleLabel, sheetBase, combined) => {
    let added = false;
    if (wantMonth) {
      const one = buildCarrierMonthlyAoa(c, s, e, titleLabel, metric);
      if (!one.empty) {
        const ws = XLSX.utils.aoa_to_sheet(one.aoa);
        styleCarrierSheet(ws, one.moneyFrom, one.isPctCol, one.dates, one.isRatio, one.pctCol);
        const nm = combined ? '合计-按月' : (multi ? safeSheet(sheetBase + '-按月', '按月') : '按月汇总');
        XLSX.utils.book_append_sheet(wb, ws, nm);
        monthCount = Math.max(monthCount, one.dates.length);
        added = true;
      }
    }
    if (wantDay) {
      const one = buildCarrierAoa(c, s, e, titleLabel, metric);
      if (!one.empty) {
        const ws = XLSX.utils.aoa_to_sheet(one.aoa);
        styleCarrierSheet(ws, one.moneyFrom, one.isPctCol, one.dates, one.isRatio, one.pctCol);
        const nm = combined ? '合计-按天' : (multi ? safeSheet(sheetBase + '-按天', '按天') : '按天明细');
        XLSX.utils.book_append_sheet(wb, ws, nm);
        dayCount = Math.max(dayCount, one.dates.length);
        added = true;
      }
    }
    return added;
  };

  if (!addTables(cache, shopLabel, '合计', multi)) {
    return res.status(404).send('该区间没有载体数据');
  }

  /**
   * 多店导出：先合计（按月 + 按天），后面按勾选顺序每店两张独立 sheet（按月 / 按天）。
   * 单店不追加，避免和前面重复。
   * 每店用它自己的 cache 调 buildCarrierAoa / buildCarrierMonthlyAoa，口径（含未归类差额/比率重算）和页面上完全一致；
   * 某店该区间没数据时跳过，不生成空 sheet。
   */
  if (multi) {
    for (let i = 0; i < caches.length; i++) {
      const base = realNames[i].replace(/[\\/*?:\[\]]/g, '_').slice(0, 26) || `店铺${i + 1}`;
      addTables(caches[i], realNames[i], base, false);
    }
  }
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const fn = `载体构成_${shopLabel}_${s}_${e}${metric === '成交金额' ? '' : '_' + metric}.xlsx`.replace(/[\\/:*?"<>|]/g, '_');
  sendExport(res, {
    buf, fname: fn, kind: 'sales', label: '载体构成',
    range: `${s}~${e}`, rows: dayCount || monthCount || 1,
  });
});

/** 批量抓取核心逻辑（端点与定时任务共用） */
/** 生成 start~end 的每一天（YYYY-MM-DD），按本地时区，避免 toISOString 的 UTC 偏移 */
function eachDate(start, end) {
  const out = [];
  const s = new Date(String(start) + 'T00:00:00');
  const e = new Date(String(end) + 'T00:00:00');
  if (isNaN(s.getTime()) || isNaN(e.getTime()) || s > e) return out;
  for (let d = new Date(s); d <= e; d.setDate(d.getDate() + 1)) {
    out.push(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`);
  }
  return out;
}

/** 解析完删掉下载的 xlsx（避免目录膨胀）。
 * KEEP_RAW=1 或 config/app.json 的 keepRawFiles=true 时保留原文件——核对罗盘口径时要用。 */
function dropRaw(file) {
  const keep = process.env.KEEP_RAW === '1' || loadAppCfg().keepRawFiles;
  if (keep) { console.log('[keep] 保留原始导出:', file); return; }
  try { fs.unlinkSync(file); } catch (e) {}
}

/** 档位 → 日期区间（近1天 = 昨天；近7/30天 = 昨天往前推）。自定义直接用传入的 start/end */
function rangeBounds(range, start, end) {
  if ((range === 'custom' || !range) && start && end) return { start, end };
  const y = new Date(); y.setHours(12, 0, 0, 0); y.setDate(y.getDate() - 1);
  // 罗盘同款自然档：日=昨天单日；周=昨天所在周一~周日（未到周日截到昨天）；
  // 月=本月1号~月底（未到月底截到昨天）。终点一律昨天，和前端 naturalRange 同口径。
  if (range === 'day') return { start: ymdOf(y), end: ymdOf(y) };
  if (range === 'week') {
    const dow = y.getDay() || 7;
    const mon = new Date(y); mon.setDate(y.getDate() - (dow - 1));
    const sun = new Date(mon); sun.setDate(mon.getDate() + 6);
    return { start: ymdOf(mon), end: ymdOf(sun > y ? y : sun) };
  }
  if (range === 'month') {
    const first = new Date(y.getFullYear(), y.getMonth(), 1);
    const last = new Date(y.getFullYear(), y.getMonth() + 1, 0);
    return { start: ymdOf(first), end: ymdOf(last > y ? y : last) };
  }
  const n = range === '1d' ? 1 : (range === '30d' ? 30 : 7);
  const s = new Date(y); s.setDate(s.getDate() - (n - 1));
  return { start: ymdOf(s), end: ymdOf(y) };
}

/** 某店某天的按天数据是否已存在 */
function hasDate(name, kind, d, carrier) {
  if (kind === 'sales') {
    const c = loadCache(name);
    return !!(c && c.daily && c.daily[d]);
  }
  try { return listDates(name, kind, carrier).includes(d); } catch (e) { return false; }
}

/**
 * 按天回溯补抓。
 * 罗盘的「自然日 / 自定义」日历可以选任意历史日期，所以能逐天抓历史，
 * 不再受限于"只能拿昨天"。抓到的每天单独落盘，可自由汇总任意区间。
 */
async function doBackfill(job, opt = {}) {
  const kind = opt.kind;
  const names = (opt.shops || []).filter(Boolean);
  const dates = eachDate(opt.start, opt.end);
  const force = !!opt.force;
  const carrier = opt.carrier || '全部';
  /**
   * 一次要抓几个售卖类型（2026-11-26 用户要求）：
   * 「点商品抓取的时候也把商品里直播的那份抓了」—— 商品默认抓「全部 + 直播」两份，
   * 同一天连抓两次，按天库各存一份（全部 84 列 / 直播同结构，载体列=直播）。
   * 显式传 carriers 时按传的来；显式传了单一 carrier（非全部）时只抓那一个维度。
   */
  const carrierList = kind !== 'product'
    ? [carrier]
    : (Array.isArray(opt.carriers) && opt.carriers.length
      ? [...new Set(opt.carriers.map(c => String(c || '全部')))]
      : (carrier && carrier !== '全部' ? [carrier] : ['全部', '直播']));
  // 按店跳过直播维度：三家专卖店罗盘里根本没有直播商品成交（见 productLiveSkipped）。
  // 这里按店过滤，不能全局改 carrierList——其余店铺仍要抓两份。
  const noLive = kind === 'product' ? productLiveSkipped() : new Set();
  const menuBudgetMs = opt.menuBudgetMs;   // 单日菜单重试预算：主抓取短、补漏守护长
  const label = kind === 'sales' ? '成交数据' : (EXTRA_KINDS[kind] || kind);
  let ok = 0, fail = 0;
  const failed = [];

  if (!dates.length) { logTo(job, '日期范围无效：' + opt.start + ' ~ ' + opt.end); return { ok, fail, failed }; }
  if (!names.length) { logTo(job, '未选择店铺'); return { ok, fail, failed }; }

  // ===== 独立报表（搜索概况 / 商品卡）专用分支 =====
  // 这两个页面用独立的浏览器与 ecom/aurora 日历，和交易/商品那套 openExportSession 不同，
  // 直接逐天调 insightFetcher（它自己管 profile 锁与浏览器生命周期）。
  if (INSIGHT_KINDS.has(kind)) {
    const insight = require('./lib/insightFetcher.js');
    const total = names.length * dates.length;
    setJobProgress(job, `补抓${label}`, total, { ok: () => ok, fail: () => fail }, { shops: names.length, skipped: 0 });
    logTo(job, `补抓${label}：${names.length} 店 × ${dates.length} 天 = ${total} 天（逐天，${force ? '强制重抓' : '已有跳过'}）`);
    let skippedInsight = 0;
    for (const name of names) {
      for (const d of dates) {
        if (!force && hasDate(name, kind, d)) { skippedInsight++; continue; }
        try {
          const r = await insight.fetchOnce({
            kind, shop: name, start: d,
            log: (m) => logTo(job, `[${name.slice(-6)}] ${m}`),
          });
          ok++;
          logTo(job, `✓ ${name} · ${d}：${r.msg}`);
        } catch (e) {
          fail++;
          failed.push({ name, date: d, error: e.message });
          logTo(job, `✗ ${name} · ${d}：${e.message}`);
        }
      }
    }
    logTo(job, `补抓${label}完成：成功 ${ok}，失败 ${fail}，跳过 ${skippedInsight}`);
    return { ok, fail, skipped: skippedInsight, failed };
  }

  const tasks = [];
  let skipped = 0;
  // 成交数据走「区间分块」：交易页选单日时，罗盘会自动带出该日往前约 30 天的每日明细
  // （实测：设 2025-10-28 → 导出 20250930-20251028，29 天）。所以每 30 天只需设一次单日，
  // 比逐天快 30 倍。注意不能用区间选择（点第二次时面板已关，点击落在隐藏节点上，无效）。
  // 商品/直播是区间累计值拆不出单天，只能逐天。
  const CHUNK = kind === 'sales' ? (opt.chunkDays || 30) : 1;
  for (const name of names) {
    if (CHUNK > 1) {
      // 步长取 CHUNK-1，让相邻块重叠 1 天，防罗盘某次少给几天导致中间断档
      const step = Math.max(1, CHUNK - 1);
      for (let i = 0; i < dates.length; i += step) {
        const s = dates[i];
        const e = dates[Math.min(i + step - 1, dates.length - 1)];
        const span = eachDate(s, e);
        if (!force && span.every(d => hasDate(name, kind, d, carrier))) { skipped += span.length; continue; }
        tasks.push({ name, start: s, end: e, chunk: true });
      }
    } else {
      for (const d of dates) {
        // 一天可能有多个售卖类型（商品=全部+直播）：全部都有才跳过，缺哪个补哪个
        // skipProductLive 的店直接把「直播」剔除——force 也不抓（用户要求永久跳过）
        const todo = carrierList.filter(c =>
          !(noLive.has(name) && c === '直播') && (force || !hasDate(name, kind, d, c)));
        if (!todo.length) { skipped++; continue; }
        tasks.push({ name, date: d, carriers: todo });
      }
    }
  }
  const total = names.length * dates.length;
  setJobProgress(job, `补抓${label}`, tasks.length, { ok: () => ok, fail: () => fail },
    { shops: names.length, skipped });
  logTo(job, `补抓${label}：${names.length} 店 × ${dates.length} 天 = ${total} 天`);
  if (kind === 'product' && carrierList.length > 1) {
    logTo(job, `售卖类型：${carrierList.join(' + ')}（默认每天 ${carrierList.length} 次导出，skipProductLive 的店只抓全部）`);
  }
  if (noLive.size) {
    logTo(job, `按配置跳过商品·直播售卖类型：${[...noLive].join('、')}`
      + '（罗盘本来就没有直播商品数据；要恢复就删掉 shops.json 里的 skipProductLive）');
  }
  logTo(job, `已存在跳过 ${skipped} 天，实际待抓 ${tasks.length} 个任务（${CHUNK > 1 ? `按 ${CHUNK} 天分块` : '逐天'}）${force ? '，强制重抓' : ''}`);
  if (!tasks.length) { logTo(job, '全部已有数据，无需补抓'); return { ok, fail, failed }; }

  // 只用登录态有效的会话（启动时检查过），避免把任务派给已经失效的 profile
  let keys = usableWorkerKeys(Math.max(1, opt.parallel || 2));
  if (!keys.length) keys = fallbackWorkerKey();
  keys = keys.slice(0, Math.min(keys.length, Math.max(1, opt.parallel || 2)));
  logTo(job, `并行会话 ${keys.length} 个：${keys.join('、')}（多开会抢 CPU，实测 2 个比 3 个稳）`);


  const queue = tasks.slice();
  let done = 0;
  const t0 = Date.now();

  async function runWorker(wk) {
    let session = null;
    let pendingShop = null;
    try {
      logTo(job, `[${wk}] 建立会话 ...`);
      session = await openExportSession(wk, (m) => logTo(job, `[${wk}]   ${m}`));
      pendingShop = session.currentShop || null;
      logTo(job, `[${wk}] 就绪${pendingShop ? `（当前停留：${pendingShop}）` : ''}`);
    } catch (e) {
      if (e.code === 'CAPTCHA_REQUIRED') {
        noteCaptcha(wk, e.message);
        logTo(job, `[${wk}] ⚠️ ${e.message} › 到顶部「登录状态 → 详情 → 打开窗口」拖一下滑块`);
        return;
      }
      if (e.code === 'LOGIN_REQUIRED' && opt.onBlock) opt.onBlock('login', e.message);
      logTo(job, `[${wk}] 会话建立失败：${e.message}`);
      return;
    }

    try {
      while (true) {
        let task = null;
        if (pendingShop) {
          const i = queue.findIndex(t => t.name === pendingShop || t.name.includes(pendingShop) || pendingShop.includes(t.name));
          if (i >= 0) { task = queue.splice(i, 1)[0]; logTo(job, `[${wk}] 直接续用当前店铺`); }
          pendingShop = null;
        }
        if (!task) {
          // 优先取同一店铺的连续日期，减少店铺切换
          if (queue.length) {
            const firstName = queue[0].name;
            let i = queue.findIndex(t => t.name === firstName);
            if (i < 0) i = 0;
            task = queue.splice(i, 1)[0];
          }
        }
        if (!task) break;

        done++;
        const pct = Math.round((done / tasks.length) * 100);
        const taskLabel = task.chunk ? `${task.start} ~ ${task.end}` : task.date;
        logTo(job, `[${wk}] (${done}/${tasks.length} · ${pct}%) ${task.name} · ${taskLabel}`);
        try {
          if (kind === 'sales') {
            /**
             * 分块模式必须「显式设区间」。
             *
             * 原先的写法是只设单日锚点（块的结束日），依赖「罗盘会自动带出往前约 30 天」。
             * 2026-11-11 实测这条已失效：设 2026-10-29 导出的文件名就是
             * `抖音电商罗盘-成交分析-20261029-20261029.xlsx`，只有 1 天。
             * 后果很隐蔽：每块只抓到块尾那一天，块的中间全部漏抓，而日志仍然显示成功。
             * 交易页「自定义」本身支持连续区间（上限 31 天），直接传整块即可。
             */
            const anchor = task.chunk ? task.end : task.date;
            const qStart = task.chunk ? task.start : task.date;
            const qEnd = task.chunk ? task.end : task.date;
            const out = await fetchExport({
              range: '1d', start: qStart, end: qEnd,
              shopKey: wk, shopName: task.name, page: session.page,
              log: (m) => logTo(job, `[${wk}]   ${m}`),
            });
            let parsed = parseExport(out.file);
            // 分块模式整段都要；逐天模式只取那一天
            if (!task.chunk) parsed = sliceByDate(parsed, anchor, anchor);
            // 兜底：分块时核对「是不是整段都回来了」。少了就明说，别把漏抓当成功。
            if (task.chunk) {
              const got = new Set(Object.keys(parsed.daily || {}));
              const span = eachDate(task.start, task.end);
              const lack = span.filter(d => !got.has(d));
              if (lack.length) {
                logTo(job, `[${wk}]   ⚠ 区间只回了 ${span.length - lack.length}/${span.length} 天，`
                  + `缺 ${lack.length} 天（${lack.slice(0, 4).join(',')}${lack.length > 4 ? ' 等' : ''}）`);
              }
            }
            const badS = validateSales(parsed);
            if (!badS.ok) throw new Error('数据校验未通过（未入库）：' + describeBad(badS));
            parsed.meta.shopName = task.name;
            parsed.meta.shopKey = wk;
            const oldC = loadCache(task.name);
            const merged = mergeInto(oldC, parsed, { maxDays: keepDays() });
            saveCache(task.name, merged);
            dropRaw(out.file);
            const got = Object.keys(parsed.daily || {}).length;
            logTo(job, `[${wk}]   ✓ ${taskLabel}（本次 ${got} 天，累计 ${merged.meta.days} 天）`);
          } else {
            // 一天可能对应多个售卖类型（商品默认「全部 + 直播」）：逐个抓、逐个落盘，
            // 一个维度失败只影响这一天，重跑时已有的维度会被 hasDate 跳过
            const taskCarriers = (Array.isArray(task.carriers) && task.carriers.length) ? task.carriers : carrierList;
            for (let ci = 0; ci < taskCarriers.length; ci++) {
              const c = taskCarriers[ci];
              const cTag = (c && c !== '全部') ? ` · ${c}` : '';
              if (taskCarriers.length > 1) {
                logTo(job, `[${wk}]   ${task.date}${cTag}（${ci + 1}/${taskCarriers.length}）`);
              }
              const out = await fetchExtra({
                kind, start: task.date, shopKey: wk, shopName: task.name,
                carrier: c, page: session.page, menuBudgetMs,
                // 载体=直播等维度：商品页默认「自然日」日历下载按钮出不来，改走「自定义」区间日历
                dateEntries: (kind === 'product' && c && c !== '全部') ? ['自定义', '自然日'] : undefined,
                log: (m) => logTo(job, `[${wk}]     ${m}`),
              });
              const parsed = parseGeneric(out.file);
              const badE = validateExtra(kind, parsed, task.date);
              if (!badE.ok && badE.empty) {
                // 那天本来就没数据（比如没开播）：不写库，也不算失败
                logTo(job, `[${wk}]   ⚠ ${task.date}${cTag} 没抓到数据行（当天可能无数据/未开播），跳过不入库`);
                continue;
              }
              if (!badE.ok) throw new Error('数据校验未通过（未入库）：' + describeBad(badE));
              parsed.meta = {
                shopName: task.name, kind, carrier: out.carrier || c,
                fetchedAt: new Date().toISOString(), fileName: out.filename,
                rows: parsed.rows.length, cols: parsed.headers.length,
              };
              saveDaily(task.name, kind, task.date, { ...parsed, dateSource: '自定义日期' }, c);
              bustExtraDailyCache();
              dropRaw(out.file);
              logTo(job, `[${wk}]   ✓ ${task.date}${cTag}（${parsed.rows.length} 行 × ${parsed.headers.length} 列）`);
            }
          }
          ok++;
          // 任务间隔：请求次数不变，1.5s → 600ms（11-09）→ 300ms（11-11）。
          // 只留够「上一次下载的收尾 + 下一次切页」的时间，不再空等。
          await new Promise(r => setTimeout(r, 300));
        } catch (e) {
          if (e.code === 'LOGIN_REQUIRED') {
            logTo(job, `[${wk}] 登录态失效，任务交回队列`);
            if (opt.onBlock) opt.onBlock('login', e.message);
            queue.unshift(task);
            throw e;
          }
          if (e.code === 'CAPTCHA_REQUIRED') {
            noteCaptcha(wk, e.message);
            logTo(job, `[${wk}] ⚠️ ${e.message} › 到顶部「登录状态 → 详情 → 打开窗口」拖一下滑块`);
            queue.unshift(task);
            throw e;
          }
          /**
           * 数据其实已经写进缓存，只是收尾动作抛了错 —— 不能算失败。
           *
           * 实测 2026-11-12 09:02 那次定时：6 个店的成交全部在 09:06~09:08 写入缓存
           * （meta.fetchedAt 可查），但记录里是「成功 0 / 失败 6」，
           * 报错都是 `page.waitForTimeout: Target page, context or browser has been closed`
           * ——导出文件已经落盘并入库，浏览器是在收尾阶段被另一个实例关掉的。
           * 界面上报「失败 6」会让人以为当天没数据，转头再补抓一遍，纯属白做。
           * 判定依据用缓存里的 fetchedAt（saveCache 成功才会更新），比看异常可靠。
           */
          if (kind === 'sales') {
            const landed = (() => {
              try {
                const c = loadCache(task.name);
                if (!c || !c.meta) return false;
                // mergeInto 会把本次抓取的区间记在 lastFetch；老缓存没有这个字段就退回 fetchedAt
                const lf = c.meta.lastFetch || null;
                const stamp = Date.parse((lf && lf.at) || c.meta.fetchedAt || '') || 0;
                // 分块时还要求「本次抓到的最晚日期覆盖到本块结尾」，防止拿上一块的时间误判
                const covers = !task.chunk || !lf || !lf.rangeEnd || lf.rangeEnd >= task.end;
                return stamp >= t0 - 60000 && covers;
              } catch (err) { return false; }
            })();
            if (landed) {
              ok++;
              logTo(job, `[${wk}]   ✓ ${taskLabel} 已入库（收尾动作被中断：${e.message}）`);
              await new Promise(r => setTimeout(r, 300));
              continue;
            }
          }
          fail++;
          failed.push({ name: task.name, date: taskLabel, error: e.message });
          logTo(job, `[${wk}]   ✗ ${taskLabel} 失败：${e.message}`);
        }
      }
    } catch (e) {
      logTo(job, `[${wk}] 中断：${e.message}`);
    } finally {
      if (session) await session.close().catch(() => {});
    }
  }

  await Promise.all(keys.map(runWorker));

  const mins = Math.round((Date.now() - t0) / 60000);
  logTo(job, `补抓完成：成功 ${ok}，失败 ${fail}，用时约 ${mins} 分钟`);
  return { ok, fail, failed, total: tasks.length, skipped };
}

// ===== 未抓完的店铺（会话被滑块/登录问题拦住）=====
// 不把它们算成「失败」（那是真的报错了），而是记下来，顶部给一个「继续未完成」按钮，
// 用户拖完滑块后点一下只补这些店铺，不用整批重跑。
const pendingRuns = {};   // kind -> { kind, shops, range, start, end, carrier, at }
const PENDING_FILE = path.join(CONFIG_DIR, 'pending.json');

function savePendingFile() {
  try { fs.writeFileSync(PENDING_FILE, JSON.stringify(pendingRuns, null, 1), 'utf8'); } catch (e) {}
}
// 启动时读回来：重启（改代码/关窗重开）不该把「还有哪些店没抓」这件事忘掉
try {
  const j = JSON.parse(fs.readFileSync(PENDING_FILE, 'utf8'));
  const keep = Date.now() - 3 * 86400000;
  for (const k of Object.keys(j || {})) {
    const x = j[k];
    if (x && Array.isArray(x.shops) && x.shops.length && (x.at || 0) > keep) pendingRuns[k] = x;
  }
} catch (e) {}

function notePending(kind, info) {
  if (!info || !Array.isArray(info.shops) || !info.shops.length) delete pendingRuns[kind];
  else pendingRuns[kind] = { kind, ...info, at: Date.now() };
  savePendingFile();
}

// 一批里两家店的成交序列完全一致是不可能的（只可能是罗盘把上一家的导出文件给了这一家）。
// 用于入库前的最后一道防串行校验：发现重复就不入库，重新下载一次。
function salesSeriesSig(parsed) {
  const days = Object.keys(parsed.daily || {}).sort();
  return days.map((d) => {
    const q = (parsed.daily[d] || {})['全店'] || {};
    return d + ':' + (q['成交金额'] || 0) + '/' + (q['成交退款金额（退款时间）'] || 0);
  }).join('|');
}

async function doBatchFetch(names, range, log, opt = {}) {
  const { start, end } = opt;
  let ok = 0, fail = 0;
  const failed = [];
  setJobProgress(opt.job, '刷新成交数据', names.length, { ok: () => ok, fail: () => fail },
    { shops: names.length });

  // 可用会话：profile 已登录且登录检查没判失效的才用；主会话兜底
  let keys = usableWorkerKeys(Math.min(names.length, 6));
  if (!keys.length) keys = fallbackWorkerKey();
  keys = keys.slice(0, Math.min(keys.length, names.length, 6));

  log(`并行会话 ${keys.length} 个：${keys.join('、')}${keys.length > 1 ? '（多开并行）' : '（单会话串行）'}`);

  const queue = names.slice();
  // 本批已入库的数据指纹：同一批出现两份完全一样的成交数据 = 罗盘串行，
  // 后到的那家必须重下（并发多会话也能兜住，不限相邻两家）
  const seenSigs = new Map();

  async function runWorker(wk) {
    let session = null;
    let pendingShop = null;   // 会话当前正停留的店铺，若在待抓列表里就直接接着抓
    const openIt = async (tag) => {
      session = await openExportSession(wk, (m) => log(`${tag}${m}`));
      pendingShop = session.currentShop || null;
    };
    try {
      log(`[${wk}] 建立会话 ...`);
      await openIt(`[${wk}]   `);
      log(`[${wk}] 就绪${pendingShop ? `（当前停留：${pendingShop}）` : ''}`);
    } catch (e) {
      // 风控滑块：先让用户拖一下，别继续硬试（越试越容易被封）
      if (e.code === 'CAPTCHA_REQUIRED') {
        noteCaptcha(wk, e.message);
        log(`[${wk}] ⚠️ ${e.message} › 到顶部「登录状态 → 详情 → 打开窗口」拖一下滑块`);
        return;
      }
      // 首页加载超时（不是登录失效）→ 重试一次；6 个会话一起开时最容易撞上
      if (e.code === 'LOAD_TIMEOUT') {
        log(`[${wk}] ${e.message}`);
        log(`[${wk}] 10 秒后重试一次 ...`);
        await new Promise(r => setTimeout(r, 10000));
        try {
          await openIt(`[${wk}]   `);
          log(`[${wk}] 重试成功${pendingShop ? `（当前停留：${pendingShop}）` : ''}`);
        } catch (e2) {
          log(`[${wk}] 重试仍失败：${e2.message}（该会话的任务将由其他会话接手）`);
          return;
        }
      } else {
        log(`[${wk}] 会话建立失败：${e.message}（该会话的任务将由其他会话接手）`);
        return;
      }
    }

    try {
      while (true) {
        // 优先接「会话当前已经停在这个店铺」的任务，省掉一次切换
        let name = null;
        if (pendingShop) {
          const i = queue.findIndex(n => n === pendingShop || n.includes(pendingShop) || pendingShop.includes(n));
          if (i >= 0) {
            name = queue.splice(i, 1)[0];
            log(`[${wk}] 直接续用当前店铺，省一次切换`);
          }
          pendingShop = null;
        }
        if (!name) name = queue.shift();
        if (!name) break;
        log(`[${wk}] 【${name}】`);
        try {
          let out = null, parsed = null, sig = '';
          // 罗盘导出是异步生成的：上一家的文件可能在本店点击之后才落地，
          // 光靠时间戳挡不住。入库前再核一次内容指纹，重复就重下一次。
          for (let attempt = 0; ; attempt++) {
            out = await fetchExport({
              range: range || '30d', shopKey: wk, shopName: name, page: session.page,
              log: (m) => log(`[${wk}]     ${m}`),
            });
            parsed = parseExport(out.file);
            if (start && end) parsed = sliceByDate(parsed, start, end);
            sig = salesSeriesSig(parsed);
            const dupShop = seenSigs.get(sig);
            if (!dupShop || dupShop === name) break;
            dropRaw(out.file);
            if (attempt >= 1) {
              throw new Error(`连续两次拿到与「${dupShop}」完全一致的数据，判定为罗盘串行，已放弃入库`);
            }
            log(`[${wk}]   ⚠ 导出内容与「${dupShop}」完全一致，判定为罗盘串行，重新下载一次`);
          }
          const bad = validateSales(parsed);
          if (!bad.ok) throw new Error('数据校验未通过（未入库）：' + describeBad(bad));
          parsed.meta.shopName = name;
          parsed.meta.shopKey = wk;
          const oldC = loadCache(name);
          const diff = diffDates(oldC, parsed);
          const merged = mergeInto(oldC, parsed, { maxDays: keepDays() });
          saveCache(name, merged);
          // 源 Excel 已解析进 cache，立即删除，避免下载目录越积越多
          dropRaw(out.file);
          seenSigs.set(sig, name);
          ok++;
          log(`[${wk}]   ✓ ${name}：本次 ${parsed.meta.rangeStart} ~ ${parsed.meta.rangeEnd}`);
          log(`[${wk}]       覆盖 ${diff.added + diff.changed} 天（新增 ${diff.added}、变动 ${diff.changed}、未变 ${diff.unchanged}）；其余 ${diff.kept} 天原样保留`);
          log(`[${wk}]       累计覆盖 ${merged.meta.rangeStart} ~ ${merged.meta.rangeEnd}（${merged.meta.days} 天）`);
        } catch (e) {
          if (e.code === 'LOGIN_REQUIRED') {
            log(`[${wk}] 登录态失效，${name} 交回队列给其他会话`);
            queue.unshift(name);
            throw e;
          }
          if (e.code === 'CAPTCHA_REQUIRED') {
            // 只「停用这个会话」，不中断整个任务：
            // 店铺交回队列，其他还活着的会话会接着抓；一个会话都没了才算没抓成。
            // 注意不要计 fail —— 它是「没轮到抓」，不是「抓取失败」，否则会和最后 pending 重复计数。
            noteCaptcha(wk, e.message);
            log(`[${wk}] ⚠️ ${e.message} › 该会话停用，${name} 交回队列；到顶部「登录状态 → 详情 → 打开窗口」拖一下滑块`);
            queue.unshift(name);
            throw e;
          }
          fail++;
          failed.push({ name, error: e.message });
          log(`[${wk}]   ✗ ${name} 失败：${e.message}`);
        }
      }
    } catch (e) {
      log(`[${wk}] 会话中止：${e.message}`);
    } finally {
      if (session) await session.close().catch(() => {});
      log(`[${wk}] 会话已关闭`);
    }
  }

  // 错峰启动：6 个会话同一秒登录是罗盘风控最敏感的特征，拉开 2.5 秒能明显降低弹滑块的概率
  await Promise.all(keys.map((w, i) => (async () => {
    if (i) await new Promise(r => setTimeout(r, i * 2500));
    await runWorker(w);
  })().catch(e => log(`[${w}] 异常：${e.message}`))));

  // 没抓完的店铺（所有会话都被滑块/登录问题拦住）→ 单独报「未抓」，
  // 不计入 fail，并记下来供顶部「继续未完成」一键补抓
  const pending = queue.slice();
  if (pending.length) {
    const show = pending.slice(0, 6).join('、') + (pending.length > 6 ? ` 等 ${pending.length} 个` : '');
    log(`⚠ 还有 ${pending.length} 个店铺没抓到（${show}）：可用会话都被滑块/登录问题拦住了`);
    log('   拖完滑块后点顶部「继续未完成」，只补这些店铺，不用整批重跑');
  }
  notePending('sales', { shops: pending, range, start, end });

  return { total: names.length, ok, fail, failed, pending };
}

/** 批量抓取多个店铺 */
app.post('/api/batch-fetch', async (req, res) => {
  const { shops, range, start, end, kinds } = req.body || {};
  const cfg = loadCfg();
  const names = Array.isArray(shops) && shops.length ? shops : cfg.shops.map(s => s.name);
  // kinds 可以让一次「刷新所选店铺」连带把商品/直播/退款一起刷了，
  // 不用再去各自面板点一遍。默认只刷成交，避免无谓的长耗时。
  const useKinds = (Array.isArray(kinds) && kinds.length ? kinds : ['sales'])
    .filter(k => k === 'sales' || EXTRA_KINDS[k] || k === 'refund');
  // 同一个罗盘会话只能跑一个任务。这道闸原来只有 /api/backfill 有，「刷新成交数据」漏了：
  // 补抓还在跑时再点一次，两个任务会互相把页面切走（2026-11-26 实测：补抓那边
  // 「日期入口还没出现」连续重试 3 次直接失败，另一头卡在等浏览器锁 3 分钟）。
  // 闸必须在 newJob() 之前：先建 job 再拒绝会在任务列表里留一条永远 running 的僵尸。
  const guard = beginHeavy('批量刷新');
  if (!guard.ok) return res.status(409).json({ error: guard.reason });
  const job = newJob();
  res.json({ jobId: job.id });

  (async () => {
    try {
      const stages = [];
      for (const k of useKinds) {
        if (k === 'sales') {
          if (useKinds.length > 1) logTo(job, '\n===== 成交数据 =====');
          const r = await doBatchFetch(names, range, (m) => logTo(job, m), { start, end, job });
          stages.push({ kind: 'sales', ok: r.ok, fail: r.fail, pending: (r.pending || []).length, failed: r.failed || [] });
          logTo(job, `成交：成功 ${r.ok}，失败 ${r.fail}` + extraPendingTxt(r.pending));
        } else if (k === 'refund') {
          // 退款按自然月分块、两个口径（支付时间 + 退款时间）一起抓；
          // 罗盘退款页只保留 2026-08-01 起，早于此的下界直接 clamp，避免白跑一整段空区间。
          logTo(job, '\n===== 退款分析（支付时间 + 退款时间） =====');
          const b = rangeBounds(range, start, end);
          const REFUND_FLOOR = '2026-08-01';
          const rs = b.start < REFUND_FLOOR ? REFUND_FLOOR : b.start;
          if (rs > b.end) {
            logTo(job, `退款页最早只到 ${REFUND_FLOOR}，所选区间 ${b.start} ~ ${b.end} 无退款可抓，跳过`);
          } else {
            logTo(job, `退款抓取 ${rs} ~ ${b.end}（${names.length} 店 × 2 口径，按自然月分块，已有数据跳过）`);
            const r = await doRefundBackfill(job, { names, start: rs, end: b.end, scopes: ['pay', 'rt'] });
            stages.push({ kind: 'refund', ok: r.ok, fail: r.fail, pending: 0, failed: r.failed || [], skipped: r.skipped || 0 });
            logTo(job, `退款分析：成功 ${r.ok}，失败 ${r.fail}${r.skipped ? `，跳过 ${r.skipped} 天` : ''}`);
          }
        } else {
          logTo(job, `\n===== ${EXTRA_KINDS[k]} =====`);
          // 商品/直播一律「按天」抓，不用罗盘的区间累计值：
          //   ① 区间档是累计值，拆不出单天，进不了按天库；
          //   ② 商品/直播面板现在读的就是按天库，抓快照会在界面上"看不见"。
          const b = rangeBounds(range, start, end);
          const dayList = eachDate(b.start, b.end);
          if (!dayList.length) {
            logTo(job, `日期范围无效：${b.start} ~ ${b.end}，跳过 ${EXTRA_KINDS[k]}`);
          } else {
            logTo(job, `按天抓取 ${b.start} ~ ${b.end}（${dayList.length} 天 × ${names.length} 店，已有数据的日期自动跳过）`
              + (k === 'product' ? '；商品含「全部 + 直播」两份，每天 2 次导出' : ''));
            const r = await doBackfill(job, { kind: k, start: b.start, end: b.end, shops: names });
            stages.push({ kind: k, ok: r.ok, fail: r.fail, pending: 0, failed: r.failed || [] });
            logTo(job, `${EXTRA_KINDS[k]}：成功 ${r.ok} 次（店×天），失败 ${r.fail} 次`);
          }
        }
      }
      job.status = 'done';
      job.result = {
        ok: stages.reduce((a, s) => a + s.ok, 0),
        fail: stages.reduce((a, s) => a + s.fail, 0),
        pending: stages.reduce((a, s) => a + (s.pending || 0), 0),
        failed: stages.flatMap(s => s.failed || []),
        stages,
      };
      logTo(job, `\n全部完成：成功 ${job.result.ok}，失败 ${job.result.fail}`
        + (job.result.pending ? `，未抓 ${job.result.pending}（会话被滑块拦住，验证后可点顶部「继续未完成」）` : ''));
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '批量刷新异常：' + e.message);
    } finally {
      endHeavy();
    }
  })();
});

const extraPendingTxt = (p) => (p && p.length ? `，未抓 ${p.length}（会话被滑块拦住）` : '');

/** 还没抓完的店铺（顶部「继续未完成」用） */
app.get('/api/pending', (req, res) => {
  res.json({ items: Object.values(pendingRuns) });
});

/** 只补抓「未完成」的那些店铺 */
app.post('/api/pending/retry', async (req, res) => {
  const kind = (req.body || {}).kind;
  const p = pendingRuns[kind];
  if (!p || !p.shops || !p.shops.length) return res.status(400).json({ error: '没有待补抓的店铺' });
  const shops = p.shops.slice();
  // 同样要排队：不然「继续未完成」可以在别的任务跑着时再抢一次浏览器。
  // 和 batch-fetch 一样，闸放在 newJob() 前面，避免留下永远 running 的僵尸任务。
  const guard = beginHeavy('继续未完成');
  if (!guard.ok) return res.status(409).json({ error: guard.reason });
  const job = newJob();
  res.json({ jobId: job.id, kind, shops: shops.length });
  (async () => {
    try {
      logTo(job, `继续补抓 ${shops.length} 个未完成的店铺：${shops.join('、')}`);
      const r = kind === 'sales'
        ? await doBatchFetch(shops, p.range, (m) => logTo(job, m), { start: p.start, end: p.end })
        : await doExtraBatch(shops, kind, p.range, p.carrier || '全部', (m) => logTo(job, m));
      job.status = 'done';
      job.result = { ok: r.ok, fail: r.fail, pending: (r.pending || []).length };
      const label = kind === 'sales' ? '成交' : (EXTRA_KINDS[kind] || kind);
      logTo(job, `补抓完成：${label} 成功 ${r.ok}，失败 ${r.fail}` + extraPendingTxt(r.pending));
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '补抓失败：' + e.message);
    } finally {
      endHeavy();
    }
  })();
});

/** 汇总表导出 —— 与页面同源：走 buildSummary，视图（按店铺/按天明细/按天汇总）、
 *  店铺顺序与勾选、列顺序与勾选、排序，全部跟随当前视图，不再另写一套口径。 */
app.get('/api/summary-export', (req, res) => {
  const { start, end, shops, cols, byDay, sum, sort } = req.query;
  const cfg = loadCfg();
  const names = shops ? String(shops).split('|').filter(Boolean) : cfg.shops.map(s => s.name);
  if (!names.length) return res.status(400).json({ error: '没有选中店铺' });

  const bDay = String(byDay) === '1';
  const bSum = String(sum) === '1';
  const view = !bDay ? 'shop' : (bSum ? 'daySum' : 'day');

  const d = buildSummary({
    start, end, names, byDay: bDay, sum: bSum, sort: sort || 'shop',
  });

  // 列：按用户在「选择列」里拖出来的顺序，勾了哪些导哪些
  const want = cols ? String(cols).split('|') : DEFAULT_SUM_COLS;
  let useCols = want.map(k => SUM_COL_DEFS.find(c => c.key === k)).filter(Boolean);
  if (!useCols.length) useCols = DEFAULT_SUM_COLS.map(k => SUM_COL_DEFS.find(c => c.key === k)).filter(Boolean);

  // 非指标列：按天汇总只有日期；按天明细是店铺+日期；按店铺只有店铺
  const leadCols = bSum ? ['日期'] : (bDay ? ['店铺', '日期'] : ['店铺']);
  const headCols = leadCols.length;
  const header = [...leadCols, ...useCols.map(c => c.label)];

  const body = [];
  for (const r of d.rows || []) {
    const miss = !!(r.noCache || r.noData);
    const lead = bSum ? [r.date || ''] : (bDay ? [r.name, r.date || ''] : [r.name]);
    if (miss) {
      // 抓不到就写「未抓到数据」，绝不用 0 或空白顶替（0 会被当成真的 0 成交）
      body.push([...lead, ...useCols.map(() => '未抓到数据')]);
      continue;
    }
    body.push([...lead, ...useCols.map(c => (r[c.key] === undefined || r[c.key] === null ? '' : (c.key === '退款率' ? r[c.key] : r6(r[c.key]))))]);
  }

  const t = d.total;
  if (t) {
    const lead = bSum ? ['合计'] : (bDay ? ['合计', '全部日期'] : ['合计']);
    body.push([...lead, ...useCols.map(c => {
      const v = t[c.key];
      if (v === null || v === undefined) return '';
      return c.key === '退款率' ? v : r6(v);
    })]);
  }

  const aoa = [header, ...body];
  // 视图 / 口径说明，放在数据下方空一行，避免被当成数据行
  aoa.push([]);
  aoa.push([`视图：${view === 'shop' ? '按店铺（一店一行）' : view === 'day' ? '按天明细（店铺×日期）' : '按天汇总（全部店铺合计，一天一行）'}`
    + `　区间：${start || d.range.start} ~ ${end || d.range.end}　店铺：${names.length} 个`
    + `　导出时间：${new Date().toLocaleString('zh-CN', { hour12: false })}`]);
  aoa.push(['说明：金额为原始值未取整；退款率（支付时间）按「退款金额（支付时间）÷ 用户支付金额」重算，未抓到数据的行写「未抓到数据」。']);

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  // 数字格式：金额千分位两位、比率百分比四位、订单数整数（只影响显示，单元格里存的是原始值）
  for (let ri = 1; ri <= (d.rows || []).length + (t ? 1 : 0); ri++) {
    for (let ci = 0; ci < useCols.length; ci++) {
      const addr = XLSX.utils.encode_cell({ r: ri, c: headCols + ci });
      const cell = ws[addr];
      if (!cell || cell.t !== 'n') continue;
      const kind = useCols[ci].kind;
      cell.z = kind === 'pct' ? '0.0000%' : kind === 'int' ? '0' : '#,##0.00';
    }
  }
  ws['!cols'] = header.map((h, i) => ({ wch: i < headCols ? (bDay && !bSum ? 22 : 26) : Math.max(12, String(h).length * 2 + 2) }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, view === 'shop' ? '多店汇总' : view === 'day' ? '按天明细' : '按天汇总');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const viewName = view === 'shop' ? '按店铺' : view === 'day' ? '按天明细' : '按天汇总';
  const s2 = start || d.range.start, e2 = end || d.range.end;
  const fname = `多店汇总_${viewName}_${s2}_${e2}.xlsx`.replace(/[\\/:*?"<>|]/g, '_');
  sendExport(res, {
    buf, fname, kind: 'sales', label: `多店汇总 · ${viewName}`,
    range: `${s2}~${e2}`, rows: (d.rows || []).length,
  });
});

// ================= 每天定时抓取 =================
const SCHED_FILE = path.join(CONFIG_DIR, 'schedule.json');
const SCHED_RUNS_FILE = path.join(CONFIG_DIR, 'sched-runs.json');
function ymdOf(d) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}
/**
 * 定时配置。默认每天 09:00 抓「前一天」：
 *   罗盘 = 成交（以昨天为锚点，罗盘会带出往前约 30 天每日明细）/ 商品 / 直播
 *   竞品 = 昨天的单日导出（skipExisting 跳过已抓过的）
 * range 是可选的区间档位：'1d' 只抓昨天（默认）/'7d'/'30d' 补最近 N 天。
 *   区间模式下「缺的天补抓，最近几天重抓」—— 罗盘退款/结算会回溯改数，
 *   已抓过不等于永远正确，所以区间末尾几天每次都重抓一遍。
 */
function loadSched() {
  const DEF = {
    enabled: true, time: '09:00', range: '1d', shops: [], lastRun: null,
    compass: true, competitor: true, extra: true, refund: true, cpWaitAuthSec: 300,
    // skipDate：只跳过这一天的自动执行（不写 lastRun，所以「跳过」和「跑过」语义分开）。
    // 存具体日期而不是布尔值，第二天自然失效，不需要用户记得手动打开 ——
    // 场景：9 点想自己手动点一遍抓取，先跳过当天自动任务，避免两边撞车。
    skipDate: null,
  };
  try {
    const j = JSON.parse(fs.readFileSync(SCHED_FILE, 'utf8'));
    // 关键迁移：老配置里的 range 是「存而不用」的历史遗留字段（值恒为 '30d'）。
    // 现在这个字段真会生效，不迁移的话升级后定时任务会突然按近 30 天抓。
    // rangeVer 标记迁移过一次，之后用户自己选的档位就不会被覆盖了。
    if (j.rangeVer !== 2) { j.range = '1d'; j.rangeVer = 2; }
    else if (!['1d', '7d', '30d'].includes(j.range)) j.range = '1d';
    return { ...DEF, ...j };
  } catch (e) {
    return { ...DEF };
  }
}
function saveSched(s) { fs.writeFileSync(SCHED_FILE, JSON.stringify(s, null, 2), 'utf8'); }

/** 前一天（本地时间，定时抓的目标数据日） */
function yesterdayYmd(now = new Date()) { return ymdOf(new Date(now.getTime() - 86400000)); }
const nap = (ms) => new Promise(r => setTimeout(r, ms));

/** 最近若干次定时运行的记录（存在 config/sched-runs.json，重启后仍能看到上次结果） */
function loadSchedRuns() {
  try {
    const a = JSON.parse(fs.readFileSync(SCHED_RUNS_FILE, 'utf8'));
    return Array.isArray(a) ? a : [];
  } catch (e) { return []; }
}
function saveSchedRuns(a) {
  try { fs.writeFileSync(SCHED_RUNS_FILE, JSON.stringify(a.slice(-20), null, 1), 'utf8'); } catch (e) {}
}
function upsertSchedRun(rec) {
  const a = loadSchedRuns();
  const i = a.findIndex(x => x.id === rec.id);
  if (i >= 0) a[i] = { ...a[i], ...rec }; else a.push(rec);
  saveSchedRuns(a);
  return rec;
}

// ---------- 定时任务：人工介入卡点 ----------
// 只有「必须人动手」的事才弹窗：滑块验证、扫码登录、加密狗授权、竞品站重新登录。
// 普通的抓取失败（超时/空表/校验不过）只写日志，不骚扰用户。
const ATTN_META = {
  captcha: {
    title: '罗盘弹出了滑块验证',
    how: '点「打开罗盘窗口」，在窗口里拖一下滑块，拖完直接关掉窗口。验证通过后会自己接着抓，不用再点开始。',
  },
  login: {
    title: '罗盘登录态失效',
    how: '点「打开罗盘窗口」，用抖音 App 扫码重新登录，登录完关掉窗口即可。',
  },
  usb: {
    title: '竞品站需要加密狗授权',
    how: '竞品窗口已打开：先看窗口左下角「抖店罗盘」状态条——显示「未登录」就点「重新登录」（账号被别的设备挤下线时，右上角本来就不会有头像和更新按钮）；已登录再点状态条的「连接加密狗」，或右上角头像 /「更新」→ 选 USBKey → 连接。授权只对当前窗口有效，连接前别关窗口。',
  },
  'cp-login': {
    title: '竞品站需要重新登录',
    how: '点「打开竞品窗口」，程序会用配置里的账号自动登录；登录完保持窗口开着，再点「已处理，继续抓取」。',
  },
};
// 当前待处理的卡点。放在内存里即可，同时写进运行记录（重启后还能看到上次卡在哪）。
let schedAttention = null;

function setSchedAttention(kind, message, extra = {}) {
  const meta = ATTN_META[kind] || { title: '需要人工处理', how: '' };
  // 同类卡点不重复刷新 id，免得界面反复弹同一个窗
  if (schedAttention && schedAttention.kind === kind && !schedAttention.acked) {
    if (message) schedAttention.message = message;
    return schedAttention;
  }
  schedAttention = {
    id: 'a' + Date.now() + '_' + kind,
    kind, title: meta.title, how: meta.how,
    message: message || meta.how,
    since: Date.now(), date: ymdOf(new Date()),
    runId: (schedActive && schedActive.rec && schedActive.rec.id) || extra.runId || null,
    acked: false,
  };
  // 立刻落盘：任务崩了/程序重启，界面也知道上次卡在哪
  if (schedActive) {
    schedActive.rec.attention = { ...schedAttention };
    upsertSchedRun(schedActive.rec);
  }
  return schedAttention;
}
/** 用户点了「稍后再说」/「已处理」：不再弹这个卡点 */
function ackSchedAttention() {
  if (schedAttention) schedAttention.acked = true;
  const a = loadSchedRuns();
  const last = a[a.length - 1];
  if (last && last.attention && !last.attention.acked) {
    last.attention.acked = true;
    saveSchedRuns(a);
  }
}
/** 卡点自行解除（比如加密狗连上了） */
function clearSchedAttention(kind) {
  if (schedAttention && !schedAttention.acked && (!kind || schedAttention.kind === kind)) {
    schedAttention = null;
    if (schedActive && schedActive.rec.attention && (!kind || schedActive.rec.attention.kind === kind)) {
      delete schedActive.rec.attention;
      upsertSchedRun(schedActive.rec);
    }
  }
}

// 上次程序退出时还在跑的记录 → 标记为中断，避免界面一直显示「进行中」
(function markInterruptedSchedRuns() {
  const a = loadSchedRuns();
  let dirty = false;
  a.forEach(r => {
    if (r.status === 'running') {
      r.status = 'error';
      r.error = '程序重启，任务中断（未跑完）';
      r.endedAt = r.endedAt || Date.now();
      r.logTail = (r.logTail || []).slice(-8);
      dirty = true;
    }
  });
  // 升级前跑的那次没有结果记录：补一条占位，界面上明确告诉用户「今天跑过但没留明细」，
  // 而不是让人对着「上次运行：今天」猜到底刷没刷成功
  const s = loadSched();
  const today = ymdOf(new Date());
  if (s.lastRun === today && !a.some(r => r.date === today)) {
    a.push({
      id: 'legacy_' + today, date: today, plannedTime: s.time, range: s.range,
      startedAt: 0, endedAt: 0, status: 'unknown', reason: 'legacy',
      shops: 0, ok: 0, fail: 0, failed: [], archive: null,
      error: '这次是升级前的版本跑的，没有留下结果明细',
      logTail: [],
    });
    dirty = true;
  }
  if (dirty) saveSchedRuns(a);
})();

app.get('/api/schedule', (req, res) => res.json(loadSched()));

// 上次定时运行的结果（含存档信息）
app.get('/api/last-scheduled', (req, res) => {
  const j = lastSchedJobId ? jobs.get(lastSchedJobId) : null;
  res.json(j ? { id: j.id, status: j.status, logs: j.logs, error: j.error, result: j.result } : { id: null });
});

/** 定时任务的当前状态：是否到点、今天跑没跑、最近一次结果 */
app.get('/api/schedule/last', (req, res) => {
  const s = loadSched();
  const now = new Date();
  const today = ymdOf(now);
  const [sh, sm] = String(s.time || '09:00').split(':').map(Number);
  const nowMin = now.getHours() * 60 + now.getMinutes();
  const due = nowMin >= (sh || 0) * 60 + (sm || 0);
  const runs = loadSchedRuns();
  const run = runs.length ? runs[runs.length - 1] : null;
  // 有没有可刷新的店铺（刚装好的空程序不该弹「今天还没刷新」）
  const readyNames = (s.shops && s.shops.length)
    ? s.shops
    : loadCfg().shops.filter(x => { try { return fs.existsSync(cacheFile(x.name)); } catch (e) { return false; } });
  const shopsReady = readyNames.length;
  const live = schedActive ? {
    id: schedActive.job.id, stage: schedActive.stage,
    ok: schedActive.progress.ok, fail: schedActive.progress.fail,
    total: schedActive.total, startedAt: schedActive.rec.startedAt,
    logs: schedActive.job.logs.slice(-6),
  } : null;
  // 待人工处理的卡点：优先当前任务，其次最近一次运行留下的（重启后仍能看到）
  const recAttn = run && run.attention && !run.attention.acked ? run.attention : null;
  const attention = (schedAttention && !schedAttention.acked) ? schedAttention : recAttn;
  let cpShopsReady = 0;
  try { cpShopsReady = require('./lib/competitor').loadShops().filter(x => x.shopId).length; } catch (e) {}
  // 今天被用户手动跳过（只跳过当天，明天自动恢复）
  const skippedToday = s.skipDate === today;
  const tomorrow = ymdOf(new Date(now.getTime() + 86400000));
  // 下次自动执行时间：今天跳过了 / 今天已经跑过，都指向明天，别让人以为今天还会跑
  let nextRunAt = null;
  if (!s.enabled) nextRunAt = null;
  else if (skippedToday || s.lastRun === today) nextRunAt = `${tomorrow} ${s.time}`;
  else if (!due) nextRunAt = `${today} ${s.time}`;
  res.json({
    sched: s, today, due, ranToday: s.lastRun === today, skippedToday,
    running: !!schedActive,
    shopsReady, cpShopsReady,
    dataDate: (run && run.dataDate) || yesterdayYmd(now),
    attention,
    nowMin, nextRunAt,
    run, live, history: runs.slice(-6).reverse(),
  });
});

// 跳过今天 / 取消跳过：9 点想自己手动点一遍抓取时先跳过当天自动任务，避免两边撞车。
// 只作用于「今天」这一天，明天自动恢复；不动 enabled，所以不会因为忘了打开而漏抓。
app.post('/api/schedule/skip', (req, res) => {
  const s = loadSched();
  const today = ymdOf(new Date());
  const on = !(req.body && req.body.on === false);
  if (on) {
    if (schedActive) return res.status(409).json({ error: '自动抓取正在进行中，跳过只对还没开始的任务有效' });
    if (s.lastRun === today) return res.status(409).json({ error: `今天 ${s.time} 的自动抓取已经跑过了，不用再跳过` });
    s.skipDate = today;
    saveSched(s);
    console.log(`[定时] 用户跳过 ${today} 的自动抓取`);
    return res.json({ ok: true, skippedToday: true, sched: s, message: `已跳过今天，明天 ${s.time} 自动恢复` });
  }
  // 取消跳过：如果今天其实已经手动跑过，顺手记成「今天跑过了」，
  // 否则过点状态下取消跳过会立刻再自动跑一遍，白白重复抓（用户手动跑就是想省这一步）
  const ranAnyToday = loadSchedRuns().some(r => r.date === today);
  s.skipDate = null;
  if (ranAnyToday) s.lastRun = today;
  saveSched(s);
  console.log(`[定时] 用户取消跳过 ${today}${ranAnyToday ? '（今天已跑过，不再重复执行）' : ''}`);
  res.json({
    ok: true, skippedToday: false, sched: s,
    message: ranAnyToday ? '已恢复；今天已经跑过一次，不会再重复执行' : '已恢复，今天到点后会正常自动抓取',
  });
});

// 手动补跑一次（不改 lastRun 语义，只是立刻跑）
app.post('/api/schedule/run', (req, res) => {
  const r = startScheduled({ reason: 'manual', force: true });
  if (r.error) return res.status(409).json({ error: r.error });
  res.json(r);
});

// 人工处理完卡点后一键续跑：正在跑的任务不会被重复启动
app.post('/api/schedule/retry', (req, res) => {
  if (schedActive) return res.json({ ok: true, running: true, message: '任务还在运行，处理完会自动继续' });
  ackSchedAttention();
  const r = startScheduled({ reason: 'resume', force: true });
  if (r.error) return res.status(409).json({ error: r.error });
  res.json({ ...r, running: false });
});

// 用户点「稍后再说」：这个卡点不再弹窗（数据缺口仍写在运行记录里）
app.post('/api/schedule/attention/ack', (req, res) => {
  ackSchedAttention();
  res.json({ ok: true });
});

app.post('/api/schedule', (req, res) => {
  const cur = loadSched();
  const { enabled, time, range, shops, compass, competitor, extra, refund, cpWaitAuthSec } = req.body || {};
  const next = {
    ...cur,
    enabled: enabled === undefined ? cur.enabled : !!enabled,
    time: /^\d{2}:\d{2}$/.test(time || '') ? time : cur.time,
    range: ['1d', '7d', '30d'].includes(range) ? range : cur.range,   // 区间档位：只抓昨天 / 近7天 / 近30天
    shops: Array.isArray(shops) ? shops : cur.shops,
    compass: compass === undefined ? cur.compass : !!compass,
    competitor: competitor === undefined ? cur.competitor : !!competitor,
    extra: extra === undefined ? cur.extra : !!extra,
    refund: refund === undefined ? cur.refund : !!refund,
    cpWaitAuthSec: Number(cpWaitAuthSec) > 0 ? Math.min(3600, Number(cpWaitAuthSec)) : cur.cpWaitAuthSec,
  };
  saveSched(next);
  res.json(next);
});

// 每 30 秒检查一次是否到点（同一天只跑一次）
let schedActive = null;      // { job, rec, stage, progress, total }
let lastSchedJobId = null;
let skipLoggedFor = null;    // 「今天跳过」只打一次日志，别每 30 秒刷屏

/**
 * 启动一次定时刷新（区间抓取 → 按天存档 → 商品/直播单日快照）
 *
 * 抽成函数是为了让「到点自动跑」和「立即补跑」共用同一套逻辑与同一份运行记录，
 * 界面上的弹窗提示直接读这份记录。
 */
function startScheduled(opts = {}) {
  if (schedActive) return { error: '定时刷新正在运行中，请等它跑完' };
  // 手动任务正在抓：不要挤进去抢 profile 锁，等它跑完下一轮（30 秒后）自动补上
  if (HEAVY) return { error: `有手动任务在跑（${HEAVY.label}），等它结束再自动补跑` };
  const s = loadSched();
  const now = new Date();
  const today = ymdOf(now);
  const targetDate = yesterdayYmd(now);       // 每天 9 点抓的是「前一天」的数据

  // 区间档位：'1d' 只抓昨天（默认）/ '7d' / '30d' 补最近 N 天。
  // 「补」的含义：区间内缺的天补抓；区间末尾 RECHECK_DAYS 天每次都重抓
  // （罗盘退款/结算会回溯改数，几天前抓的数不等于今天的数）。
  const schedRange = ['1d', '7d', '30d'].includes(s.range) ? s.range : '1d';
  const rb = rangeBounds(schedRange);          // end 就是昨天
  const rangeStart = rb.start;
  const rangeEnd = rb.end;
  const RECHECK_DAYS = 3;
  const forceSince = (() => {
    const d = new Date(rangeEnd + 'T12:00:00');
    d.setDate(d.getDate() - (RECHECK_DAYS - 1));
    return ymdOf(d);
  })();
  const rangeTxt = rangeStart === rangeEnd ? rangeEnd : `${rangeStart} ~ ${rangeEnd}`;
  const cfg = loadCfg();
  const names = (s.shops && s.shops.length)
    ? s.shops
    : cfg.shops.filter(x => cacheInfo(x.name)).map(x => x.name);
  const wantCompass = s.compass !== false;
  const wantCompetitor = s.competitor !== false;
  let cpShops = [];
  try { cpShops = require('./lib/competitor').loadShops().filter(x => x.shopId); } catch (e) {}
  if (!wantCompass && !wantCompetitor) return { error: '罗盘和竞品都没勾选，没有可抓的数据' };
  if (!names.length && !cpShops.length) {
    return { error: '罗盘和竞品都还没有可抓的店铺：先在「刷新成交数据」抓一次罗盘，或在竞品页点「匹配店铺」' };
  }

  const [sh, sm] = String(s.time || '09:00').split(':').map(Number);
  const nowMin = now.getHours() * 60 + now.getMinutes();
  const late = nowMin !== (sh || 0) * 60 + (sm || 0);

  // 手动补跑不动 lastRun：8 点手动跑一次，9 点的自动刷新照样要跑
  if (!opts.force) { s.lastRun = today; saveSched(s); }

  const job = newJob();
  lastSchedJobId = job.id;
  // 存档段会写 job.result.archive，先建好对象（别等成交跑完才赋值）
  job.result = { scheduled: true, date: today, dataDate: targetDate };
  const rec = {
    id: 'r' + now.getTime(), jobId: job.id, date: today, plannedTime: s.time,
    range: s.range, dataDate: targetDate, startedAt: Date.now(), endedAt: null, status: 'running',
    late, reason: opts.reason || 'auto', shops: names.length,
    compass: wantCompass, competitor: wantCompetitor,
    compassResult: null, extraResult: null, cp: null, warnings: [], attention: null,
    ok: 0, fail: 0, failed: [], archive: null, error: null, logTail: [],
  };
  upsertSchedRun(rec);
  schedActive = {
    job, rec, stage: wantCompass && names.length ? '成交数据' : '竞品数据',
    progress: { ok: 0, fail: 0 }, total: names.length || cpShops.length,
  };
  // 新一轮开始，上一次没处理的卡点不再挡路（未处理的缺口仍在旧记录里）
  schedAttention = null;
  logTo(job, `[定时 ${s.time}]${opts.force ? '手动补跑' : (late ? '补跑（今天还没跑过）' : '')}`
    + ` 目标数据日 ${targetDate}（前一天） · 区间 ${schedRange === '1d' ? '只抓昨天' : `${rangeTxt}（缺的补、近 ${RECHECK_DAYS} 天重抓）`}`
    + ` · 罗盘 ${wantCompass ? names.length + ' 店' : '关'}`
    + ` / 竞品 ${wantCompetitor ? cpShops.length + ' 店' : '关'}`);

  (async () => {
    try {
      // ---------- 1) 罗盘成交：以「前一天」为单日锚点 ----------
      // 成交不需要按区间逐天抓：交易页选单日时罗盘会自动带出往前约 30 天的每日明细
      // （补抓功能已验证），所以「抓昨天一次」= 把整个近 30 天区间的最新数都拿回来，
      // 退款 / 结算的回溯修正天然被覆盖。区间档位下也只是语义上覆盖，抓取动作不变。
      if (wantCompass && names.length) {
        if (schedActive) schedActive.stage = '成交数据';
        logTo(job, `[罗盘] 成交数据：锚点 ${targetDate}（单日导出会连带往前约 30 天的最新明细`
          + (schedRange === '1d' ? '' : `，覆盖区间 ${rangeTxt}`)
          + `），${names.length} 个店铺，单会话串行`);
        const salesRes = await doBackfill(job, {
          kind: 'sales', start: targetDate, end: targetDate,
          shops: names, force: true, parallel: 1,
          onBlock: (kind, msg) => setSchedAttention(kind, msg),
        });
        Object.assign(rec, {
          ok: salesRes.ok || 0, fail: salesRes.fail || 0,
          failed: (salesRes.failed || []).slice(0, 40),
          compassResult: { ok: salesRes.ok || 0, fail: salesRes.fail || 0, skipped: salesRes.skipped || 0 },
        });
        if (schedActive) {
          schedActive.progress.ok = rec.ok;
          schedActive.progress.fail = rec.fail;
        }
        logTo(job, `[罗盘] 成交完成：成功 ${rec.ok}，失败 ${rec.fail}`);
      } else {
        logTo(job, '[罗盘] 本次跳过（没勾选，或还没有抓过任何店铺）');
      }

      if (wantCompass && names.length) {
      // 抓完自动落一份按天存档（今年 1 月 1 日 ~ 当天），跨年自动滚动
      // 注意：存档用「全部有缓存的店铺」，不是本次抓取的店铺 —— 定时可能只刷部分店，
      // 但存档是留底用的，必须始终是完整全量，否则会把之前的多店存档覆盖成单店
      if (schedActive) schedActive.stage = '按天存档';
      try {
        const allNames = loadCfg().shops.map(x => x.name);
        const shopsData = collectShopsData(allNames.length ? allNames : names);
        if (shopsData.length) {
          const a = saveDailyArchive({ shopsData, start: yearStart(), end: today });
          job.result.archive = a;
          rec.archive = { file: path.basename(a.file), rows: a.rows, sheets: a.sheets, bytes: a.bytes };
          logTo(job, `[存档] ${path.basename(a.file)}（${a.rows} 行 / ${a.sheets} 个店铺 / ${Math.round(a.bytes / 1024)}KB）`);
        }
      } catch (ae) {
        logTo(job, '[存档] 失败：' + ae.message);
      }

      // 商品 / 直播 单日快照：用页面上的「自然日 / 自定义」日历显式选昨天，逐天累积成按天库。
      // 说明：直播页忽略 URL 的 date_type（date_type=1/2 结果一样），但页面上的自定义日历有效，
      //       所以两种都能拿到真正的单日粒度。显式传日期也避免了靠文件名猜日期
      //       （直播导出的文件名是导出时刻，如 1028_1226，不是数据日期）。
      //
      // 性能/风控：以前每个店铺都新开一次浏览器（83 店 × 2 类 = 166 次启动），
      // 既慢又极容易触发罗盘滑块验证。现在整段复用同一个会话，只在会话挂掉时重建。
      if (s.extra !== false) {
        // 要抓的天：区间内倒序 —— 先把昨天拿到手，历史缺口慢慢补，中途被滑块打断也不亏
        const dayList = eachDate(rangeStart, rangeEnd).slice().reverse();
        const multiDay = dayList.length > 1;
        // 已有的天不再抓；但「昨天」和区间末尾 RECHECK_DAYS 天每次都重抓
        // （罗盘退款/结算会回溯改数，三天前抓的那天今天可能已经不一样了）
        const needDay = (have, d) => d === rangeEnd || d >= forceSince || !have.has(d);
        // 每店每类只扫一次按天目录：listDates 要 readdir 整个目录，逐天调会明显拖慢
        // 商品固定抓「全部 + 直播」两份（2026-11-26 用户要求）；直播复盘只有一份
        const noLive = productLiveSkipped();
        const schedCarriers = (k, name) => {
          if (k !== 'product') return ['全部'];
          // skipProductLive 的店（三家专卖店）罗盘里从来没有直播商品成交，
          // 每日定时别再为它们白抓一份空表（394 天 × 3 店 = 约 10 小时）
          return noLive.has(name) ? ['全部'] : ['全部', '直播'];
        };
        const haveMap = new Map();
        const haveOf = (name, kind, carrier) => {
          const key = name + '|' + kind + '|' + (carrier || '全部');
          if (!haveMap.has(key)) {
            let set = new Set();
            try { set = new Set(listDates(name, kind, carrier)); } catch (e) {}
            haveMap.set(key, set);
          }
          return haveMap.get(key);
        };
        let planTotal = 0, planSkip = 0;
        if (multiDay) {
          for (const name of names) {
            for (const kind of ['product', 'live']) {
              for (const c of schedCarriers(kind, name)) {
                const have = haveOf(name, kind, c);
                for (const d of dayList) (needDay(have, d) ? planTotal++ : planSkip++);
              }
            }
          }
        }
        let extraSess = null;
        let captchaHit = false;
        let extraOk = 0, extraFail = 0, extraDone = 0, extraSkip = 0, extraEmpty = 0;
        try {
          // 按「店铺 → 类型 → 日期」循环。
          // 切店铺是罗盘风控最敏感的动作（每次都要点开顶部店铺名 → 「切换数据视角」），
          // 所以同一店铺的商品 + 直播连着做完；同一类型里再按天连续抓，页面不用来回跳，
          // 只是重开一次日历。extraFetcher 会「复用会话，跳过首页」，切店次数不变。
          logTo(job, `[定时] 抓取 商品数据（全部 + 直播，skipProductLive 的店只抓全部）+ 直播复盘（${rangeTxt}，${names.length} 个店铺）`
            + (multiDay
              ? `：共 ${planTotal + planSkip} 个「店 × 类 × 售卖类型 × 天」，已有 ${planSkip} 个跳过，本次抓 ${planTotal} 个`
              : ''));
          for (const name of names) {
            if (captchaHit) break;
            for (const kind of ['product', 'live']) {
              if (captchaHit) break;
              // 商品要抓「全部」和「直播」两份：同店连续抓，只多切一次类型，不重开页面
              for (const c of schedCarriers(kind, name)) {
                if (captchaHit) break;
                const cTag = c === '全部' ? '' : ` · ${c}`;
                const have = multiDay ? haveOf(name, kind, c) : new Set();
                for (const ymd of dayList) {
                  if (captchaHit) break;
                  if (multiDay && !needDay(have, ymd)) { extraSkip++; continue; }
                  if (schedActive) {
                    schedActive.stage = EXTRA_KINDS[kind] + cTag
                      + (multiDay ? `（${extraDone + extraSkip + 1}/${planTotal + planSkip}）` : '');
                  }
                  try {
                    if (!extraSess) {
                      logTo(job, '  [复用会话] 打开罗盘首页 ...');
                      extraSess = await openExportSession(PROFILE_KEY, (m) => logTo(job, '    ' + m));
                    }
                    const out = await fetchExtra({
                      kind, start: ymd, shopKey: PROFILE_KEY, shopName: name, carrier: c,
                      page: extraSess.page,
                      log: (m) => logTo(job, '    ' + m),
                    });
                    const parsed = parseGeneric(out.file);
                    const badSched = validateExtra(kind, parsed, ymd);
                    if (!badSched.ok && badSched.empty) {
                      // 空表 = 导出来一行数据都没有。多数是该店当天没开播，但也可能是页面没刷新，
                      // 所以单独计数如实报出来，不要混进「成功」里让人以为抓到了。
                      logTo(job, `  ⚠ ${name} ${EXTRA_KINDS[kind]}${cTag}：${ymd} 没抓到数据行（当天可能无数据），跳过不入库`);
                      extraEmpty++;
                      extraDone++;
                      continue;
                    }
                    if (!badSched.ok) throw new Error('数据校验未通过（未入库）：' + describeBad(badSched));
                    parsed.meta = {
                      shopName: name, kind, carrier: out.carrier || c,
                      fetchedAt: new Date().toISOString(),
                      fileName: out.filename, rows: parsed.rows.length, cols: parsed.headers.length,
                    };
                    saveExtra(name, kind, parsed, out.carrier || c);
                    saveDaily(name, kind, ymd, { ...parsed, dateSource: '自定义日期' }, c);
                    bustExtraDailyCache();
                    have.add(ymd);
                    extraOk++;
                    extraDone++;
                    logTo(job, `  ✓ ${name} ${EXTRA_KINDS[kind]}${cTag} → 按天存档 ${ymd}（${parsed.rows.length} 行）`);
                  } catch (ee) {
                    extraFail++;
                    extraDone++;
                    logTo(job, `  ✗ ${name} ${EXTRA_KINDS[kind]}${cTag} ${ymd} 失败：${ee.message}`);
                    // 区间模式下失败会攒很多条（一个店一天一条），别把记录撑爆
                    if (rec.warnings.length < 80) rec.warnings.push(`${name} ${EXTRA_KINDS[kind]}${cTag}：${ymd} ${ee.message}`);
                    // 会话可能已经崩了/被顶掉，下一次重建一次
                    if (extraSess) { await extraSess.close().catch(() => {}); extraSess = null; }
                    if (ee.code === 'CAPTCHA_REQUIRED') {
                      captchaHit = true;
                      noteCaptcha(PROFILE_KEY, ee.message);   // 内部会挂上定时任务的「需要人工处理」
                      logTo(job, `  ⚠️ 罗盘弹出了滑块验证，商品/直播快照先停下；界面会弹窗让你打开窗口拖一下滑块`);
                    } else if (ee.code === 'LOGIN_REQUIRED' || /登录态|重新登录|login/i.test(String(ee.message || ''))) {
                      captchaHit = true;
                      setSchedAttention('login', ee.message);
                      logTo(job, `  ⚠️ 罗盘登录态失效，商品/直播快照先停下；界面会弹窗让你扫码重新登录`);
                    }
                  }
                }
              }
            }
          }
        } finally {
          if (extraSess) await extraSess.close().catch(() => {});
        }
        rec.extraResult = {
          date: rangeEnd, start: rangeStart, end: rangeEnd,
          ok: extraOk, fail: extraFail, skipped: extraSkip, empty: extraEmpty, blocked: captchaHit,
        };
        logTo(job, `[罗盘] 商品/直播：成功 ${extraOk}，失败 ${extraFail}`
          + (extraSkip ? `，已有跳过 ${extraSkip}` : '')
          + (extraEmpty ? `，空表 ${extraEmpty}（导出没数据行，多为该店当天没开播）` : '')
          + (captchaHit ? '（被滑块/登录卡住，等人工处理）' : ''));
      }

      // 退款分析：按自然月抓（一块 = 一个月，既拿到每天的数，也拿到这个月的明细）。
      /**
       * 抓「上月 1 号 ~ 昨天」（跨两个月，refundChunks 自动按自然月分块）。
       *
       * 2026-12-04 修：以前只抓「昨天所在月 1 号 ~ 昨天」且 force=false，
       * 而 force=false 会把「已有数据 + 明细」的月份整月跳过 —— 结果每月 1 号封口之后，
       * 上个月的退款就再也不更新了。实测 11 月数据停在 12-01 抓的那一版，
       * 到 12-04 罗盘已经又回溯了 2%~7%（官方旗舰 30.5 万、鞋服店 11.8 万），
       * 用户拿软件和罗盘一对就发现对不上。
       *
       * 现在把上个月也纳入范围并强制重抓：退款回溯在订单支付后的 1~2 个月内最活跃，
       * 每天刷一次这两个月就够；更早的月份已稳定，不再重复消耗罗盘请求。
       * 成本：2 个月 × 店数 × 2 口径（6 店 = 24 次导出，约 10 分钟）。
       */
      if (s.refund !== false) {
        if (schedActive) schedActive.stage = '退款分析';
        const yD = new Date(targetDate + 'T12:00:00');
        const prevM = new Date(yD.getFullYear(), yD.getMonth() - 1, 1);
        const refundStart = ymdOf(prevM);
        logTo(job, `[罗盘] 退款分析：${refundStart} ~ ${targetDate}（上月 + 本月，支付时间 + 退款时间两个口径）`);
        try {
          const rr = await doRefundBackfill(job, {
            names, start: refundStart, end: targetDate, scopes: REFUND_SCOPES.slice(), force: true,
          });
          rec.refundResult = { start: refundStart, end: targetDate, ok: rr.ok, fail: rr.fail, skipped: rr.skipped, failed: (rr.failed || []).slice(0, 20) };
          logTo(job, `[罗盘] 退款分析完成：成功 ${rr.ok}，失败 ${rr.fail}${rr.skipped ? `，跳过 ${rr.skipped} 天` : ''}`);
        } catch (ee) {
          if (rec.warnings.length < 80) rec.warnings.push('退款分析：' + ee.message);
          logTo(job, `[罗盘] 退款分析中断（不影响其他数据）：${ee.message}`);
          if (ee.code === 'CAPTCHA_REQUIRED') setSchedAttention('captcha', ee.message);
          if (ee.code === 'LOGIN_REQUIRED') setSchedAttention('login', ee.message);
        }
      }
      }   // if (wantCompass && names.length)

      // ---------- 2) 竞品：前一天的单日导出 ----------
      // 罗盘和竞品用两套独立的 Chrome profile，串行跑不抢锁。
      // 竞品金额精确到元需要插加密狗授权一次，连不上时会挂卡点弹窗找人操作，
      // 而不是让整个定时任务失败（罗盘数据照常入库）。
      if (wantCompetitor) {
        const cp = require('./lib/competitor');
        if (!cpShops.length) {
          logTo(job, '[竞品] 还没配好竞品店铺（顶部「竞品」页 → 导入店铺 → 点「匹配店铺」绑定 shopId），本次跳过；罗盘数据不受影响');
          rec.cp = { date: targetDate, skipped: true, reason: '店铺清单为空' };
        } else {
          if (schedActive) schedActive.stage = '竞品数据';
          const code = targetDate.replace(/-/g, '');
          logTo(job, `[竞品] 抓取 ${targetDate}（前一天）单日数据，${cpShops.length} 家店铺，已抓过的自动跳过`);
          const runCp = () => cp.syncWithAuth({
            ranges: [{ from: code, to: code, label: targetDate }],
            skipExisting: true, light: true, conc: 2,
            waitAuthSec: Number(s.cpWaitAuthSec) || 300,
            onNeedUsb: (lbl) => {
              setSchedAttention('usb', lbl || '请在竞品窗口里点右上角头像 /「更新」→ 选 USBKey → 连接');
              cpAuthWait = { since: Date.now(), label: lbl || '' };
              logTo(job, '⚠ 竞品站需要加密狗授权：界面会弹窗提示，窗口别关');
            },
            onWait: (sec) => { if (sec % 30 === 0) logTo(job, `等待加密狗授权 ... ${sec}s`); },
            onAuthed: () => {
              cpAuthWait = null;
              clearSchedAttention('usb');
              logTo(job, '✓ 加密狗已授权，开始导出');
            },
            onItem: (i, n, shop, err) => {
              if (i === n || i % 20 === 0) logTo(job, `  ${err ? '✗' : '✓'} ${i}/${n} ${shop}${err ? '（' + err + '）' : ''}`);
            },
          });

          let cpRes = null, cpErr = null;
          for (let attempt = 1; attempt <= 2; attempt++) {
            try {
              cpRes = await runCp();
              break;
            } catch (e) {
              cpErr = e;
              cpAuthWait = null;
              const msg = String((e && e.message) || e || '');
              logTo(job, `[竞品] 第 ${attempt} 次失败：${msg}`);
              // 需要人动手的：不白等第二次授权，直接弹窗
              if (/加密狗|USBKey|授权|readTrue/i.test(msg)) { setSchedAttention('usb', msg); break; }
              if (/402|重新登录|登录|login/i.test(msg)) { setSchedAttention('cp-login', msg); break; }
              // 站点偶发卡住（导出超时等）：自动重试一次，已抓过的会跳过
              if (attempt < 2) {
                logTo(job, '[竞品] 15 秒后自动重试一次（skipExisting 会跳过已抓的）');
                await nap(15000);
              }
            }
          }
          if (cpRes) {
            cpAuthWait = null;
            clearSchedAttention('usb');
            rec.cp = {
              date: targetDate, ok: cpRes.ok || 0, failed: cpRes.failed || 0,
              skipped: cpRes.skipped || 0, exact: !!cpRes.exact, partial: cpRes.partial || 0,
            };
            logTo(job, `[竞品] 完成：成功 ${rec.cp.ok} 条，失败 ${rec.cp.failed} 条，跳过已抓 ${rec.cp.skipped} 条`);
            if (cpRes.failed) rec.warnings.push(`竞品 ${cpRes.failed} 家没抓到`);
          } else {
            const why = String((cpErr && cpErr.message) || cpErr || '未知原因');
            rec.cp = { date: targetDate, ok: 0, failed: cpShops.length, error: why };
            rec.warnings.push('竞品数据没抓到：' + why);
            logTo(job, '[竞品] 本次没抓到数据（罗盘数据不受影响）；处理完卡点后点「已处理，继续抓取」即可补上');
          }
        }
      } else {
        logTo(job, '[竞品] 本次跳过（没勾选）');
      }

      job.status = 'done';
      job.result = {
        ...(job.result || {}), scheduled: true, date: today, dataDate: targetDate,
        compass: rec.compassResult, extra: rec.extraResult, cp: rec.cp,
      };
      rec.status = 'done';
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      rec.status = 'error';
      rec.error = e.message;
      logTo(job, '[定时] 失败：' + e.message);
    } finally {
      rec.endedAt = Date.now();
      rec.logTail = job.logs.slice(-14);
      rec.warnings = (rec.warnings || []).slice(0, 20);
      // 卡点状态以内存为准：用户已经点过「稍后再说」的，别在重启后又弹一遍
      if (schedAttention && !schedAttention.acked) rec.attention = { ...schedAttention };
      else if (rec.attention) rec.attention = { ...rec.attention, acked: true };
      upsertSchedRun(rec);
      schedActive = null;
    }
  })();

  return { jobId: job.id, dataDate: targetDate, total: names.length || cpShops.length };
}

setInterval(() => {
  const s = loadSched();
  if (!s.enabled || schedActive) return;
  const now = new Date();
  const today = ymdOf(now);
  // 过点就补跑：只要今天还没跑过，到点之后任何时刻（含程序后开）都补上，
  // 不再要求「必须正好 09:00 那一刻程序是开着的」
  const [sh, sm] = String(s.time || '09:00').split(':').map(Number);
  const nowMin = now.getHours() * 60 + now.getMinutes();
  if (nowMin < (sh || 0) * 60 + (sm || 0)) return;
  if (s.lastRun === today) return;
  // 用户手动点了「今天跳过」：当天不再自动跑。只判断具体日期，跨天自动失效
  if (s.skipDate === today) {
    if (skipLoggedFor !== today) {
      skipLoggedFor = today;
      console.log(`[定时] ${today} 已设置为跳过，今天不再自动抓取（明天 ${s.time} 恢复）`);
    }
    return;
  }

  const r = startScheduled({ reason: 'auto' });
  if (r.error) {
    // 没有可刷新的店铺：不写 lastRun，等用户抓过一次后当天还会自动补上
    if (!/正在运行|在跑/.test(r.error)) console.log('[定时] 跳过：' + r.error);
  }
}, 30 * 1000).unref();

// 退出程序（只允许本机调用：开放局域网后，避免同网段有人误点把服务关掉）
const isLocalReq = (req) => {
  const ip = (req.socket && req.socket.remoteAddress) || '';
  return ip === '127.0.0.1' || ip === '::1' || ip === '::ffff:127.0.0.1';
};
app.post('/api/shutdown', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '退出程序只允许在服务器本机操作' });
  res.json({ ok: true });
  setTimeout(() => {
    try { require('child_process').exec('taskkill /F /PID ' + process.pid); } catch (e) {}
    process.exit(0);
  }, 300);
});

// ================= 商品数据 / 直播复盘 =================
const EXTRA_KINDS = { product: '商品数据', live: '直播复盘·渠道分析', search: '搜索概况', merchant: '商品卡' };
// 独立报表（搜索概况/商品卡）走自己的浏览器与日期选择器，不复用 openExportSession
const INSIGHT_KINDS = new Set(['search', 'merchant']);

function extraCacheFile(shopName, kind, carrier) {
  const suf = (kind === 'product' && carrier && carrier !== '全部') ? '.c_' + encodeURIComponent(carrier) : '';
  return path.join(CACHE_DIR, shopHash(shopName) + '.' + kind + suf + '.json');
}
function loadExtra(shopName, kind, carrier) {
  try { return JSON.parse(fs.readFileSync(extraCacheFile(shopName, kind, carrier), 'utf8')); } catch (e) { return null; }
}
function saveExtra(shopName, kind, data, carrier) {
  fs.writeFileSync(extraCacheFile(shopName, kind, carrier), JSON.stringify(data), 'utf8');
}

/** 批量抓取商品/直播数据 */
// 按天回溯补抓：罗盘「自然日 / 自定义」日历可选任意历史日期，逐天抓并存按天库
app.post('/api/backfill', async (req, res) => {
  const { kind, start, end, shops, force, carrier, carriers, menuBudgetMs } = req.body || {};
  // kind='auto' 表示一次跑完商品+直播两类，跑完自动接力，不用人守着
  const isAuto = kind === 'auto';
  if (!kind || !start || !end) return res.status(400).json({ error: '缺少 kind / start / end' });
  if (!isAuto && kind !== 'sales' && !EXTRA_KINDS[kind]) return res.status(400).json({ error: '未知数据类型' });

  const cfg = loadCfg();
  const names = Array.isArray(shops) && shops.length ? shops : cfg.shops.map(s => s.name);
  if (!names.length) return res.status(400).json({ error: '未选择店铺' });

  const days = eachDate(start, end).length;
  if (!days) return res.status(400).json({ error: '日期范围无效：' + start + ' ~ ' + end });
  if (days > 400) return res.status(400).json({ error: `一次最多补抓 400 天（罗盘保留期约 1 年），当前 ${days} 天，请分批` });

  const kinds = isAuto ? ['product', 'live'] : [kind];
  const guard = beginHeavy(isAuto ? '补抓商品/直播' : `补抓${EXTRA_KINDS[kind] || (kind === 'sales' ? '成交' : kind)}`);
  if (!guard.ok) return res.status(409).json({ error: guard.reason });

  const job = newJob();
  // 商品按「全部 + 直播」两份算，前端按这个数字估时；
  // skipProductLive 的店只算「全部」那一份，别让界面预估比实际多一倍
  const noLive = productLiveSkipped();
  const perDay = (k, n) => {
    if (k !== 'product') return 1;
    let cnt = (Array.isArray(carriers) && carriers.length) ? carriers.length
      : ((carrier && carrier !== '全部') ? 1 : 2);
    if (noLive.has(n)) cnt = Math.max(0, cnt - 1);
    return cnt;
  };
  const taskCount = kinds.reduce((a, k) => a + names.reduce((s, n) => s + days * perDay(k, n), 0), 0);
  res.json({ jobId: job.id, tasks: taskCount, days, shops: names.length, kinds });

  (async () => {
    try {
      const results = [];
      for (let i = 0; i < kinds.length; i++) {
        const k = kinds[i];
        if (kinds.length > 1) logTo(job, `\n===== 阶段 ${i + 1}/${kinds.length}：${EXTRA_KINDS[k] || k} =====`);
        const r = await doBackfill(job, {
          kind: k, start, end, shops: names, force, carrier, carriers,
          parallel: req.body && req.body.parallel,
          menuBudgetMs,
        });
        results.push({ kind: k, ...r });
      }
      job.status = 'done';
      job.result = kinds.length === 1 ? results[0] : { stages: results };
      if (kinds.length > 1) {
        logTo(job, '\n===== 全部阶段完成 =====');
        for (const r of results) logTo(job, `${EXTRA_KINDS[r.kind] || r.kind}：成功 ${r.ok}，失败 ${r.fail}`);
      }
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '补抓异常：' + e.message);
    } finally {
      endHeavy();
    }
  })();
});

// 查询某店铺某类数据已按天覆盖了哪些日期（界面用于显示缺口）
app.get('/api/backfill-status', (req, res) => {
  const { kind, shop, start, end } = req.query;
  if (!kind || !shop) return res.json({ dates: [], days: 0 });
  let dates = [];
  try {
    dates = kind === 'sales'
      ? Object.keys((loadCache(shop) || {}).daily || {}).sort()
      : listDates(shop, kind);
  } catch (e) {}
  if (start && end) {
    const want = eachDate(start, end);
    const has = new Set(dates);
    return res.json({ dates, days: dates.length, missing: want.filter(d => !has.has(d)), range: want.length });
  }
  return res.json({ dates, days: dates.length });
});

// ================= 退款分析（罗盘「交易 → 全店退款分析」）=================
/**
 * 罗盘退款分析导出 4 个 sheet：
 *   本店数据（按天）/ 退款商品 / 退款原因 / 退款载体（后三个只有「整个导出区间」的合计）
 *
 * 所以按「自然月」分块抓：一块 = 一个自然月，
 *   - 每天的数从「本店数据」拆出来，一天一个文件；
 *   - 这个月的明细（商品/原因/载体）整月存一份。
 * 自定义区间上限 31 天（和交易页一致），整月正好卡在上限内。
 *
 * 两种口径分开存：pay = 订单支付时间（罗盘默认）、rt = 退款时间。
 */
const REFUND_SCOPES = ['pay', 'rt'];
const REFUND_SCOPE_LABEL = { pay: '支付时间口径', rt: '退款时间口径' };

/** 把 [start,end] 按自然月切块，每块 ≤31 天 */
function refundChunks(start, end) {
  const out = [];
  let cur = new Date(String(start) + 'T00:00:00');
  if (isNaN(cur.getTime())) return out;
  let guard = 0;
  while (ymdOf(cur) <= end && guard++ < 60) {
    const y = cur.getFullYear(), m = cur.getMonth();
    const ms = `${y}-${String(m + 1).padStart(2, '0')}-01`;
    const me = ymdOf(new Date(y, m + 1, 0));
    out.push({
      month: ms.slice(0, 7),
      start: ms < start ? start : ms,
      end: me > end ? end : me,
    });
    cur = new Date(y, m + 1, 1);
  }
  return out;
}

const money0 = (n) => (Math.round(Number(n) || 0)).toLocaleString('zh-CN');

/**
 * 用成交缓存核对一次退款导出（同一天、同一口径的退款金额应当一致）。
 * 只用来发现「页面没算完就导出」这类坏文件，不参与入库判断：
 *   - 成交页还没有这一天的数据 → 跳过（没法比）
 *   - 差额 > max(1 元, 1%) 记一天
 */
function checkRefundChunk(name, scope, days, dayMap) {
  const cache = loadCache(name);
  const cd = (cache && cache.daily) || {};
  let badDays = 0, maxPct = 0, sample = '';
  for (const d of days) {
    const rows = dayMap.get(d);
    if (!rows || !rows.length) continue;
    const c = cd[d] && cd[d]['全店'];
    if (!c) continue;
    const theirs = Number(scope === 'rt' ? c['退款金额（退款时间）'] : c['退款金额（支付时间）']) || 0;
    if (theirs <= 0) continue;
    const ours = refundLib.stageSums(rows).all.amount;
    const diff = Math.abs(ours - theirs);
    if (diff > Math.max(1, theirs * 0.01)) {
      badDays++;
      const pct = (diff / theirs) * 100;
      if (pct > maxPct) { maxPct = pct; sample = `${d} ${money0(ours)} vs ${money0(theirs)}`; }
    }
  }
  return { badDays, maxPct: Math.round(maxPct * 10) / 10, sample };
}

/**
 * 退款分析补抓（网页按钮与每天 09:00 的定时任务共用一套逻辑）。
 * 一个任务 = 一家店 × 一个口径 × 一个自然月；失败不清库、已有就跳过。
 * @param {object} opt { names, start, end, scopes, force }
 */
async function doRefundBackfill(job, opt = {}) {
  const names = opt.names || [];
  const scopes = (opt.scopes && opt.scopes.length) ? opt.scopes : REFUND_SCOPES.slice();
  const { start, end } = opt;
  const force = !!opt.force;
  const chunks = refundChunks(start, end);
  let ok = 0, fail = 0, skipped = 0;
  const failed = [];
  setJobProgress(job, '退款分析', names.length * scopes.length * chunks.length,
    { ok: () => ok, fail: () => fail }, { shops: names.length });
  let session = null;
  let wk = null;
  try {
    logTo(job, `退款分析：${names.length} 家店 × ${chunks.length} 个月 × ${scopes.length} 个口径 = ${names.length * scopes.length * chunks.length} 次导出`);
    logTo(job, `分块：${chunks.map(c => `${c.month}（${c.start}~${c.end}）`).join('、')}`);
    wk = (usableWorkerKeys(1)[0]) || fallbackWorkerKey();

    for (const name of names) {
      for (const scope of scopes) {
        for (const chunk of chunks) {
          const tag = `${name} · ${REFUND_SCOPE_LABEL[scope]} · ${chunk.month}`;
          const have = new Set(refundLib.listDays(name, scope));
          const chunkDays = eachDate(chunk.start, chunk.end);
          const need = chunkDays.filter(d => force || !have.has(d));
          const detail = refundLib.loadDetail(name, scope, chunk.month);
          if (!need.length && detail && !force) {
            skipped += chunkDays.length;
            logTo(job, `· ${tag}：已有 ${chunkDays.length} 天 + 明细，跳过`);
            continue;
          }
          if (schedActive) schedActive.stage = `退款分析 · ${chunk.month}`;
          try {
            if (!session) {
              logTo(job, '  [会话] 打开罗盘 ...');
              session = await openExportSession(wk, (m) => logTo(job, '    ' + m));
            }
            logTo(job, `→ ${tag}（${chunk.start} ~ ${chunk.end}）`);
            /**
             * 罗盘偶尔会在页面还没按新区间算完时就把文件吐出来 —— 表现为整月金额只有真值的
             * 三到七成，但行数、日期、列都正常，光看导出内容发现不了（2026-11-12 踩过：
             * 鞋服店 9 月抓到 115,630，真实 306,300）。用成交页同口径的退款金额逐日核对，
             * 对不上就重导一次；重导仍不一致才存下来并记警告（可能是成交页那边还没回溯到位）。
             */
            let out = null, parsed = null, dayMap = null;
            for (let attempt = 0; attempt < 2; attempt++) {
              out = await fetchExtra({
                kind: 'refund', start: chunk.start, end: chunk.end, scope,
                shopKey: wk, shopName: name, page: session.page,
                log: (m) => logTo(job, '    ' + m),
              });
              parsed = refundLib.parseFile(out.file);
              dayMap = refundLib.splitDays(parsed.sheets[refundLib.SHEET_MAIN]);
              const chk = checkRefundChunk(name, scope, chunkDays, dayMap);
              if (!chk.badDays) break;
              logTo(job, `  ⚠ 与成交页对不上：${chk.badDays} 天有差异，最大 ${chk.maxPct}%（如 ${chk.sample}）`
                + (attempt === 0 ? '，重新导一次' : '，重导后仍不一致，先存下'));
              if (attempt === 0) {
                dropRaw(out.file);
                await new Promise(r => setTimeout(r, 800));
              }
            }
            const missing = chunkDays.filter(d => !dayMap.has(d));
            if (missing.length) {
              logTo(job, `  ⚠ 只回了 ${chunkDays.length - missing.length}/${chunkDays.length} 天，缺 ${missing.length} 天（${missing.slice(0, 4).join(',')}${missing.length > 4 ? ' 等' : ''}）`);
            }
            const stamp = new Date().toISOString();
            // 只有「整段都回来了」才敢把没数据的日期写成空快照；
            // 少天的时候只存真的有行的那几天，免得把「漏抓」记成「当天零退款」
            const saveList = missing.length ? [...dayMap.keys()] : chunkDays;
            for (const d of saveList) {
              refundLib.saveDay(name, scope, d, dayMap.get(d) || [], {
                fetchedAt: stamp, fileName: out.filename,
                rangeStart: chunk.start, rangeEnd: chunk.end, shopKey: wk,
              });
            }
            if (refundLib.hasDetail(parsed.sheets)) {
              refundLib.saveDetail(name, scope, chunk.month, parsed.sheets, {
                fetchedAt: stamp, fileName: out.filename,
                rangeStart: chunk.start, rangeEnd: chunk.end, shopKey: wk,
              });
            } else {
              logTo(job, '  ⚠ 这次导出没有明细行（商品/原因/载体为空）');
            }
            dropRaw(out.file);
            ok++;
            const amt = saveList.reduce((s, d) => s + refundLib.stageSums(dayMap.get(d) || []).all.amount, 0);
            logTo(job, `  ✓ ${tag}：${saveList.length} 天，退款金额合计 ${money0(amt)}`);
            await new Promise(r => setTimeout(r, 300));
          } catch (e) {
            fail++;
            failed.push({ name, date: tag, error: e.message });
            logTo(job, `  ✗ ${tag} 失败：${e.message}`);
            if (session) { await session.close().catch(() => {}); session = null; }
            if (e.code === 'CAPTCHA_REQUIRED') {
              noteCaptcha(wk, e.message);
              logTo(job, '  ⚠️ 罗盘弹出了滑块验证，退款抓取先停下；到顶部「登录状态 → 详情 → 打开窗口」拖一下滑块');
              throw e;   // 被滑块挡住时后面的店也点不动，直接结束这一轮
            }
            if (e.code === 'LOGIN_REQUIRED') throw e;
          }
        }
      }
    }
    logTo(job, `退款分析抓取完成：成功 ${ok}，失败 ${fail}${skipped ? `，跳过 ${skipped} 天` : ''}`);
  } finally {
    if (session) await session.close().catch(() => {});
  }
  return { ok, fail, skipped, failed, chunks: chunks.length, days: eachDate(start, end).length, shops: names.length, scopes };
}

app.post('/api/refund/backfill', async (req, res) => {
  const body = req.body || {};
  const { start, end } = body;
  const force = !!body.force;
  const scopes = body.scope === 'rt' ? ['rt'] : (body.scope === 'pay' ? ['pay'] : REFUND_SCOPES.slice());
  if (!start || !end) return res.status(400).json({ error: '缺少 start / end' });
  const names = Array.isArray(body.shops) && body.shops.length
    ? body.shops : loadCfg().shops.map(s => s.name);
  if (!names.length) return res.status(400).json({ error: '未选择店铺' });
  const days = eachDate(start, end).length;
  if (!days) return res.status(400).json({ error: '日期范围无效：' + start + ' ~ ' + end });
  if (days > 400) return res.status(400).json({ error: `一次最多补 400 天，当前 ${days} 天，请分批` });

  const chunks = refundChunks(start, end);
  const guard = beginHeavy('退款分析补抓');
  if (!guard.ok) return res.status(409).json({ error: guard.reason });

  const job = newJob();
  res.json({
    jobId: job.id, days, shops: names.length, scopes, chunks: chunks.length,
    tasks: names.length * scopes.length * chunks.length,
  });
  doRefundBackfill(job, { names, start, end, scopes, force })
    .then(r => { job.status = 'done'; job.result = r; })
    .catch(e => {
      job.status = 'error';
      job.error = e.message;
      job.result = { ok: 0, fail: 0, failed: [] };
      logTo(job, '退款分析中断：' + e.message);
    })
    .finally(() => endHeavy());
});

/**
 * 前端「退款分析」页：按天明细 + 区间合计 + 与成交页对账。
 * 支持 shops=A|B 多店合并（商品/直播/退款三页统一用多选 chips）：
 * 金额/订单/人数按天相加，比率用「Σ退款 ÷ Σ用户支付」重算，绝不逐日/逐店平均。
 */
app.get('/api/refund', (req, res) => {
  const shopsParam = req.query.shops ? String(req.query.shops).split('|').filter(Boolean) : null;
  const names = shopsParam && shopsParam.length ? shopsParam : [String(req.query.shop || activeShop())];
  const multi = names.length > 1;
  const shop = multi ? `${names.length} 店合计` : names[0];
  const scope = req.query.scope === 'rt' ? 'rt' : 'pay';
  const end = req.query.end || yesterdayYmd();
  let start = req.query.start;
  if (!start) {
    const d = new Date(String(end) + 'T12:00:00');
    if (isNaN(d.getTime())) return res.status(400).json({ error: '日期无效' });
    d.setDate(d.getDate() - 29);
    start = ymdOf(d);
  }
  const want = eachDate(start, end);
  if (!want.length) return res.status(400).json({ error: '日期范围无效' });

  // 逐店取快照，按日期合并；同时按天累计「成交页」对照值（多店要一起加）
  const dayMap = new Map();
  const reconMap = new Map();     // date -> {a, rt, up}
  const capturedSet = new Set();
  let lastFetchAt = null;
  for (const n of names) {
    const cache = loadCache(n);
    const cacheDaily = (cache && cache.daily) || {};
    const snaps = refundLib.loadDays(n, scope, start, end);
    for (const s of snaps) {
      if (s.meta && s.meta.fetchedAt && (!lastFetchAt || s.meta.fetchedAt > lastFetchAt)) lastFetchAt = s.meta.fetchedAt;
      const row = refundLib.dayRow(s, cacheDaily[s.date] ? cacheDaily[s.date]['全店'] : null);
      const cur = dayMap.get(row.date);
      if (!cur) {
        dayMap.set(row.date, {
          date: row.date,
          stage: JSON.parse(JSON.stringify(row.stage)),
          amount: row.amount, orders: row.orders, people: row.people,
          carriers: { ...(row.carriers || {}) },
          saleTypes: JSON.parse(JSON.stringify(row.saleTypes || {})),
          userPay: (row.userPay === null || row.userPay === undefined) ? 0 : row.userPay,
          hasPay: row.userPay !== null && row.userPay !== undefined,
          rate: row.rate, empty: row.empty,
        });
      } else {
        cur.amount += row.amount; cur.orders += row.orders; cur.people += row.people;
        for (const st of refundLib.STAGES) {
          cur.stage[st.key].amount += row.stage[st.key].amount;
          cur.stage[st.key].orders += row.stage[st.key].orders;
          cur.stage[st.key].people += row.stage[st.key].people;
        }
        for (const [k, v] of Object.entries(row.carriers || {})) cur.carriers[k] = (cur.carriers[k] || 0) + v;
        for (const [t, o] of Object.entries(row.saleTypes || {})) {
          const c = cur.saleTypes[t] || (cur.saleTypes[t] = { amount: 0, orders: 0, people: 0 });
          c.amount += o.amount; c.orders += o.orders; c.people += o.people;
        }
        if (row.userPay !== null && row.userPay !== undefined) { cur.userPay += row.userPay; cur.hasPay = true; }
      }
    }
    refundLib.listDays(n, scope).forEach(d => capturedSet.add(d));
    for (const d of want) {
      const cd = cacheDaily[d] ? cacheDaily[d]['全店'] : null;
      if (!cd) continue;
      const r = reconMap.get(d) || { a: 0, rt: 0, up: 0, st: {} };
      r.a += Number(cd['退款金额（支付时间）']) || 0;
      r.rt += Number(cd['退款金额（退款时间）']) || 0;
      r.up += Number(cd['用户支付金额']) || 0;
      // 成交页 daily[d] 按口径分 scope：{ 全店, 自营, 合作(达播) }，各 scope 里有「用户支付金额」
      if (!r.st) r.st = {};
      const scopes = cacheDaily[d] || {};
      const scSelf = scopes['自营'], scCoop = scopes['合作(达播)'] || scopes['合作'];
      if (scSelf && scSelf['用户支付金额'] !== undefined) r.st['自营'] = (r.st['自营'] || 0) + (Number(scSelf['用户支付金额']) || 0);
      if (scCoop && scCoop['用户支付金额'] !== undefined) r.st['合作'] = (r.st['合作'] || 0) + (Number(scCoop['用户支付金额']) || 0);
      reconMap.set(d, r);
    }
  }
  // 比率：多店/多天都必须是「分子之和 ÷ 分母之和」
  for (const r of dayMap.values()) {
    r.rate = (r.hasPay && r.userPay > 0) ? r.amount / r.userPay : null;
    r.userPay = r.hasPay ? r.userPay : null;
    delete r.hasPay;
  }
  const days = want.map(d => dayMap.get(d) || { date: d, missing: true });

  const round = (n) => Math.round(n * 1e6) / 1e6;
  const stage = {};
  for (const st of refundLib.STAGES) stage[st.key] = { amount: 0, orders: 0, people: 0 };
  // 售卖类型（自营/合作）总计：金额/订单/人数来自退款快照，支付额来自成交页同口径
  const saleTypes = {};
  const saleTypeUserPay = {};
  let amount = 0, orders = 0, people = 0, userPay = 0, rateAmount = 0;
  let cacheAmount = 0, cacheAmountRt = 0, cacheUserPay = 0;
  for (const d of days) {
    if (d.missing) continue;
    amount += d.amount; orders += d.orders; people += d.people;
    for (const st of refundLib.STAGES) {
      stage[st.key].amount += d.stage[st.key].amount;
      stage[st.key].orders += d.stage[st.key].orders;
      stage[st.key].people += d.stage[st.key].people;
    }
    for (const [t, o] of Object.entries(d.saleTypes || {})) {
      const c = saleTypes[t] || (saleTypes[t] = { amount: 0, orders: 0, people: 0, stage: {} });
      c.amount += o.amount; c.orders += o.orders; c.people += o.people;
      if (!c.stage) c.stage = {};
      for (const [sk, sv] of Object.entries(o.stage || {})) {
        const cs = c.stage[sk] || (c.stage[sk] = { amount: 0, orders: 0, people: 0 });
        cs.amount += sv.amount; cs.orders += sv.orders; cs.people += sv.people;
      }
    }
    if (d.userPay !== null && d.userPay !== undefined) { userPay += d.userPay; rateAmount += d.amount; }
    const rc = reconMap.get(d.date);
    if (rc) {
      cacheAmount += rc.a; cacheAmountRt += rc.rt; cacheUserPay += rc.up;
      for (const [t, v] of Object.entries(rc.st || {})) saleTypeUserPay[t] = (saleTypeUserPay[t] || 0) + v;
    }
  }
  // 退款率 = 该类型退款额 ÷ 该类型用户支付额（都是 Σ分子 ÷ Σ分母，不逐日平均）
  for (const t of Object.keys(saleTypes)) {
    saleTypes[t].userPay = round(saleTypeUserPay[t] || 0);
    saleTypes[t].rate = saleTypeUserPay[t] > 0 ? saleTypes[t].amount / saleTypeUserPay[t] : null;
    // 阶段表要求 5 个阶段固定齐全（某阶段这天没数据就补 0），前端不用做缺失判断
    if (!saleTypes[t].stage) saleTypes[t].stage = {};
    for (const st of refundLib.STAGES) {
      if (!saleTypes[t].stage[st.key]) saleTypes[t].stage[st.key] = { amount: 0, orders: 0, people: 0 };
      saleTypes[t].stage[st.key].amount = round(saleTypes[t].stage[st.key].amount);
    }
  }
  const reconDays = reconMap.size;
  for (const k of Object.keys(stage)) stage[k].amount = round(stage[k].amount);
  const have = days.filter(d => !d.missing).length;

  res.json({
    shop, scope, start, end, multiShop: multi, shopNames: names,
    days,
    totals: {
      amount: round(amount), orders, people,
      userPay: round(userPay), rate: userPay > 0 ? rateAmount / userPay : null,
      stage, saleTypes,
    },
    coverage: {
      total: want.length, have, missing: days.filter(d => d.missing).map(d => d.date),
      captured: [...capturedSet].sort(),
    },
    recon: {
      days: reconDays,
      ours: round(amount),
      cache: scope === 'rt' ? round(cacheAmountRt) : round(cacheAmount),
      diff: round(amount - (scope === 'rt' ? cacheAmountRt : cacheAmount)),
      cacheUserPay: round(cacheUserPay),
    },
    months: [...new Set(names.flatMap(n => refundLib.listDetailMonths(n, scope)))].sort(),
    lastFetchAt,
  });
});

/** 月度明细：退款原因 / 退款商品 / 退款载体（罗盘明细只有区间合计，所以按月看）
 *  支持 shops=A|B：多店时把各店的明细行并起来再按维度合并（同商品/同账号跨店相加） */
app.get('/api/refund/detail', (req, res) => {
  const shopsParam = req.query.shops ? String(req.query.shops).split('|').filter(Boolean) : null;
  const names = shopsParam && shopsParam.length ? shopsParam : [String(req.query.shop || activeShop())];
  const shop = names.length > 1 ? `${names.length} 店合计` : names[0];
  const scope = req.query.scope === 'rt' ? 'rt' : 'pay';
  const month = String(req.query.month || '');
  if (!/^\d{4}-\d{2}$/.test(month)) return res.status(400).json({ error: 'month 需要 YYYY-MM' });
  const reasonsAll = [], productsAll = [], carriersAll = [];
  const metas = [];
  for (const n of names) {
    const d = refundLib.loadDetail(n, scope, month);
    if (!d) continue;
    reasonsAll.push(...(d.sheets[refundLib.SHEET_REASON] || []));
    productsAll.push(...(d.sheets[refundLib.SHEET_PRODUCT] || []));
    carriersAll.push(...(d.sheets[refundLib.SHEET_CARRIER] || []));
    if (d.meta) metas.push(d.meta);
  }
  if (!metas.length) return res.json({ available: false, shop, scope, month, shopNames: names });
  const reasons = refundLib.groupBy(reasonsAll, ['原因分类', '具体原因']);
  const products = refundLib.groupBy(productsAll, ['商品ID'], { carry: ['商品名称', '售卖类型', '载体'] });
  const carriers = refundLib.groupBy(carriersAll, ['载体', '账号名称'], { carry: ['抖音号ID'] });
  const sum = (arr, k) => Math.round(arr.reduce((s, x) => s + (Number(x[k]) || 0), 0) * 1e6) / 1e6;
  res.json({
    available: true, shop, scope, month, multiShop: names.length > 1, shopNames: names,
    meta: metas[0] || {},
    reasons, products, carriers,
    totals: {
      reasonAmount: sum(reasons, 'allAmount'),
      productAmount: sum(products, 'allAmount'),
      carrierAmount: sum(carriers, 'allAmount'),
    },
  });
});

/** 导出退款分析（Excel） */
/**
 * 退款分析导出 Excel。支持 shops=A|B 多店合并：
 * 金额/订单/人数按天相加，退款率用「Σ退款 ÷ Σ当日用户支付」重算；明细各店拼接后按维度合并。
 */
app.get('/api/refund/export', (req, res) => {
  const shopsParam = req.query.shops ? String(req.query.shops).split('|').filter(Boolean) : null;
  const names = shopsParam && shopsParam.length ? shopsParam : [String(req.query.shop || activeShop())];
  const multi = names.length > 1;
  const shop = multi ? `${names.length}店合计` : names[0];
  const scope = req.query.scope === 'rt' ? 'rt' : 'pay';
  const { start, end } = req.query;
  if (!start || !end) return res.status(400).send('缺少 start / end');
  const want = eachDate(start, end);
  const money = (v) => (v === null || v === undefined || v === '' ? null : Math.round(Number(v) * 100) / 100);

  // 逐店取快照，按日期合并成一份「虚拟单店」
  const byDate = new Map();
  for (const n of names) {
    const cache = loadCache(n);
    const cacheDaily = (cache && cache.daily) || {};
    for (const s of refundLib.loadDays(n, scope, start, end)) {
      const row = refundLib.dayRow(s, cacheDaily[s.date] ? cacheDaily[s.date]['全店'] : null);
      const cur = byDate.get(row.date);
      if (!cur) { byDate.set(row.date, row); continue; }
      for (const st of refundLib.STAGES) {
        cur.stage[st.key].amount += row.stage[st.key].amount;
        cur.stage[st.key].orders += row.stage[st.key].orders;
        cur.stage[st.key].people += row.stage[st.key].people;
      }
      cur.amount += row.amount; cur.orders += row.orders; cur.people += row.people;
      cur.empty = !!(cur.empty && row.empty);
      const a = (cur.userPay === null || cur.userPay === undefined) ? null : cur.userPay;
      const b = (row.userPay === null || row.userPay === undefined) ? null : row.userPay;
      cur.userPay = (a === null && b === null) ? null : (a || 0) + (b || 0);
    }
  }
  // 退款率一律重算（单店多天、多店单天、多店多天都不例外）
  for (const r of byDate.values()) {
    r.rate = (r.userPay && r.userPay > 0) ? r.stage.all.amount / r.userPay : null;
  }

  const head = ['日期', '全部退款金额', '发货前退款金额', '未收货退款金额', '已收货退款金额', '已收货退货退款金额',
    '退款订单数', '退款人数', '当日用户支付金额', '退款率', '备注'];
  const aoa = [head];
  const sum = { all: 0, pre: 0, unrecv: 0, recv: 0, return: 0, orders: 0, people: 0, userPay: 0 };
  let got = 0, miss = 0;
  for (const d of want) {
    const row = byDate.get(d);
    if (!row) {
      miss++;
      aoa.push([d, null, null, null, null, null, null, null, null, null, '未抓到数据']);
      continue;
    }
    got++;
    sum.all += row.stage.all.amount;
    sum.pre += row.stage.pre.amount;
    sum.unrecv += row.stage.unrecv.amount;
    sum.recv += row.stage.recv.amount;
    sum.return += row.stage.return.amount;
    sum.orders += Number(row.orders) || 0;
    sum.people += Number(row.people) || 0;
    if (row.userPay !== null && row.userPay !== undefined) sum.userPay += row.userPay;
    aoa.push([d, money(row.stage.all.amount), money(row.stage.pre.amount), money(row.stage.unrecv.amount),
      money(row.stage.recv.amount), money(row.stage.return.amount), row.orders, row.people,
      (row.userPay === null || row.userPay === undefined) ? null : money(row.userPay),
      // 退款时间口径没有退款率：分母是「同一天的支付额」，和分子不是同一批钱
      (scope !== 'pay' || row.rate === null) ? null : Math.round(row.rate * 1e6) / 1e6,
      row.empty ? '当天无退款' : (scope !== 'pay' ? '退款时间口径：无退款率' : '')]);
  }
  const dayRate = (scope !== 'pay' || !sum.userPay) ? null : Math.round((sum.all / sum.userPay) * 1e6) / 1e6;
  const totalNote = (miss ? `只含已抓到的 ${got} 天，另有 ${miss} 天未抓到` : `逐日累加，共 ${got} 天`)
    + (scope !== 'pay' ? '；退款时间口径：无退款率' : '')
    + (multi ? `；已合并 ${names.length} 家店` : '');
  aoa.push(['合计', money(sum.all), money(sum.pre), money(sum.unrecv), money(sum.recv), money(sum.return),
    sum.orders, sum.people, money(sum.userPay), dayRate, totalNote]);

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  const widths = [12, 14, 14, 14, 14, 18, 11, 10, 16, 10, 12];
  ws['!cols'] = widths.map(w => ({ wch: w }));
  for (let r = 1; r < aoa.length; r++) {
    [1, 2, 3, 4, 5, 8].forEach(c => { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell && cell.t === 'n') cell.z = '#,##0.00'; });
    const rateCell = ws[XLSX.utils.encode_cell({ r, c: 9 })];
    if (rateCell && rateCell.t === 'n') rateCell.z = '0.0000%';
    const ord = ws[XLSX.utils.encode_cell({ r, c: 6 })]; if (ord && ord.t === 'n') ord.z = '#,##0';
    const ppl = ws[XLSX.utils.encode_cell({ r, c: 7 })]; if (ppl && ppl.t === 'n') ppl.z = '#,##0';
  }
  XLSX.utils.book_append_sheet(wb, ws, '按天明细');

  // 明细：只有区间正好落在一个自然月时才带上；多店把各店明细拼起来再按维度合并
  const months = [...new Set(want.map(d => d.slice(0, 7)))];
  if (months.length === 1) {
    const dets = names.map(n => refundLib.loadDetail(n, scope, months[0])).filter(Boolean);
    if (dets.length) {
      const M = (v) => (v === null || v === undefined || v === '' ? null : Math.round(Number(v) * 100) / 100);
      const R = (v) => (v === null || v === undefined || v === '' ? null : Math.round(Number(v) * 1e6) / 1e6);
      const reasons = refundLib.groupBy(dets.flatMap(d => d.sheets[refundLib.SHEET_REASON] || []), ['原因分类', '具体原因']);
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(
        [['原因分类', '具体原因', '全部退款金额', '全部退款订单数', '全部退款人数',
          '发货前退款金额', '未收货退款金额', '已收货退款金额', '已收货退货退款金额']]
          .concat(reasons.map(r => [r['原因分类'], r['具体原因'], M(r.allAmount), r.allOrders, r.allPeople,
            M(r.preAmount), M(r.unrecvAmount), M(r.recvAmount), M(r.returnAmount)]))
      ), '退款原因');

      const prods = refundLib.groupBy(dets.flatMap(d => d.sheets[refundLib.SHEET_PRODUCT] || []), ['商品ID'], { carry: ['商品名称', '售卖类型', '载体'] });
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(
        [['商品ID', '商品名称', '售卖类型', '载体', '全部退款金额', '全部退款订单数', '全部退款人数', '用户支付金额', '退款率']]
          .concat(prods.map(r => [String(r['商品ID'] || ''), r['商品名称'], r['售卖类型'], r['载体'],
            M(r.allAmount), r.allOrders, r.allPeople, M(r.userPay), R(r.rate)]))
      ), '退款商品');

      const cars = refundLib.groupBy(dets.flatMap(d => d.sheets[refundLib.SHEET_CARRIER] || []), ['载体', '账号名称'], { carry: ['抖音号ID'] });
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(
        [['载体', '账号名称', '抖音号ID', '全部退款金额', '全部退款订单数', '全部退款人数', '用户支付金额', '退款率']]
          .concat(cars.map(r => [r['载体'], r['账号名称'], String(r['抖音号ID'] || ''),
            M(r.allAmount), r.allOrders, r.allPeople, M(r.userPay), R(r.rate)]))
      ), '退款载体');
    }
  }

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const fname = `退款分析_${shop}_${start}_${end}_${REFUND_SCOPE_LABEL[scope]}.xlsx`.replace(/[\\/:*?"<>|]/g, '-');
  sendExport(res, { buf, fname, kind: 'refund', label: '退款分析', range: `${start}~${end}`, rows: aoa.length - 1 });
});

// ================= 数据核对：罗盘重新导出 vs 库内（只读，不写库）=================
/**
 * 为什么需要：
 *   库里的数是「某天抓下来的那一版」。罗盘会回溯改数（退款、结算、达人归属调整），
 *   区间导出偶尔还会把一笔成交重复记进「更多账号」。不重新导一次，就不知道差在哪、差多少。
 *
 * 做法：
 *   和补抓完全相同的分块（交易页设单日锚点，罗盘自动带出往前约 30 天每日明细），
 *   解析后只做比对，**不写任何缓存**，导出文件也删掉。
 */
const RECON_METRICS = [
  '成交金额', '用户支付金额', '结算金额', '成交订单数', '成交人数', '客单价',
  '成交退款金额（退款时间）', '退款金额（退款时间）', '退款订单数（退款时间）',
  '成交退款金额（支付时间）', '退款金额（支付时间）', '退款率（支付时间）',
  '商品曝光人数', '商品点击人数', '商品曝光-点击转化率（人数）', '商品点击-成交转化率（人数）',
];

/** 逐天逐口径逐指标比对。金额/计数容差 0.5（分位舍入），比率容差 1e-6 */
function reconDiffDay(ours, theirs, metrics) {
  const diffs = [];
  for (const scope of Object.keys(theirs || {})) {
    const o = (ours || {})[scope] || {};
    const t = theirs[scope] || {};
    for (const m of metrics) {
      const ov = o[m], tv = t[m];
      if (ov === undefined && tv === undefined) continue;
      const on = typeof ov === 'number' ? ov : null;
      const tn = typeof tv === 'number' ? tv : null;
      if (on === null || tn === null) {
        if (String(ov) !== String(tv)) diffs.push({ scope, metric: m, ours: ov, theirs: tv });
        continue;
      }
      const tol = /率|转化/.test(m) ? 1e-6 : 0.5;
      const d = Math.round((on - tn) * 1e6) / 1e6;
      if (Math.abs(d) > tol) diffs.push({ scope, metric: m, ours: on, theirs: tn, delta: d });
    }
  }
  return diffs;
}

async function reconcileSales(job, opt = {}) {
  const names = (opt.shops || []).filter(Boolean);
  const dates = eachDate(opt.start, opt.end);
  const metrics = (opt.metrics && opt.metrics.length) ? opt.metrics : RECON_METRICS;
  if (!dates.length || !names.length) return { error: '参数无效' };

  // 与 doBackfill 同一套分块：步长 29 天，相邻块重叠 1 天防断档
  const tasks = [];
  const step = 29;
  for (const name of names) {
    for (let i = 0; i < dates.length; i += step) {
      tasks.push({ name, start: dates[i], end: dates[Math.min(i + step - 1, dates.length - 1)] });
    }
  }

  let keys = usableWorkerKeys(1);
  if (!keys.length) keys = fallbackWorkerKey();
  const wk = keys[0];

  const days = [];
  const blocked = [];
  let okTasks = 0, failed = 0;
  let session = null;

  logTo(job, `核对成交：${names.length} 店 × ${dates.length} 天 = ${tasks.length} 个导出任务（30 天一块）`);
  logTo(job, '只读模式：只比对，不写库、不留导出文件');

  try {
    session = await openExportSession(wk, (m) => logTo(job, '  ' + m));
  } catch (e) {
    logTo(job, '会话建立失败：' + e.message);
    return { error: e.message, days, blocked, metrics };
  }

  try {
    for (let i = 0; i < tasks.length; i++) {
      const t = tasks[i];
      logTo(job, `(${i + 1}/${tasks.length}) ${t.name} · ${t.start} ~ ${t.end}`);
      try {
        // 显式设置区间。以前靠「单日锚点带出往前 30 天」，2026-11-11 实测已失效：
        // 设单日导出的文件名就是 `20261029-20261029`，只有 1 天。
        // 交易页「自定义」支持连续区间（上限 31 天），所以直接传整块区间。
        const out = await fetchExport({
          range: '1d', start: t.start, end: t.end,
          shopKey: wk, shopName: t.name, page: session.page,
          log: (m) => logTo(job, '    ' + m),
        });
        const parsed = parseExport(out.file);
        const bad = validateSales(parsed);
        if (!bad.ok) logTo(job, `    ⚠ 本次导出自身校验不通过：${describeBad(bad)}（仍参与比对，可能增大差异）`);

        const ours = (loadCache(t.name) || {}).daily || {};
        let dayOk = 0, dayDiff = 0;
        for (const d of eachDate(t.start, t.end)) {
          const theirs = parsed.daily[d];
          if (!theirs) { days.push({ shop: t.name, date: d, status: 'notInExport' }); continue; }
          if (!ours[d]) {
            days.push({
              shop: t.name, date: d, status: 'missing',
              amount: (theirs['全店'] || {})['成交金额'],
            });
            continue;
          }
          const diffs = reconDiffDay(ours[d], theirs, metrics);
          if (diffs.length) {
            dayDiff++;
            days.push({
              shop: t.name, date: d, status: 'diff', diffs,
              oursAmount: (ours[d]['全店'] || {})['成交金额'],
              amount: (theirs['全店'] || {})['成交金额'],
            });
          } else {
            dayOk++;
            days.push({ shop: t.name, date: d, status: 'ok', amount: (theirs['全店'] || {})['成交金额'] });
          }
        }
        dropRaw(out.file);
        okTasks++;
        logTo(job, `    ✓ 比对 ${dayOk + dayDiff} 天：一致 ${dayOk}，有差 ${dayDiff}`);
      } catch (e) {
        failed++;
        blocked.push({ shop: t.name, range: `${t.start}~${t.end}`, error: e.message });
        logTo(job, `    ✗ 失败：${e.message}`);
        if (e.code === 'CAPTCHA_REQUIRED' || e.code === 'LOGIN_REQUIRED') {
          logTo(job, '    卡在滑块/登录，核对提前结束');
          break;
        }
      }
      await new Promise(r => setTimeout(r, 300));
    }
  } finally {
    if (session) await session.close().catch(() => {});
  }

  const pick = (st) => days.filter(d => d.status === st);
  const summary = {
    ok: pick('ok').length,
    diff: pick('diff').length,
    missing: pick('missing').length,
    notInExport: pick('notInExport').length,
    failed,
    tasks: tasks.length,
    okTasks,
  };
  logTo(job, `核对完成：一致 ${summary.ok} 天 / 有偏差 ${summary.diff} 天 / 库内缺失 ${summary.missing} 天`
    + ` / 导出未覆盖 ${summary.notInExport} 天 / 失败任务 ${failed}`);

  return {
    range: { start: opt.start, end: opt.end },
    shops: names,
    metrics,
    summary,
    diffDays: pick('diff'),
    missingDays: pick('missing'),
    notInExportDays: pick('notInExport'),
    blocked,
  };
}

app.post('/api/reconcile', async (req, res) => {
  const { start, end, shops } = req.body || {};
  if (!start || !end) return res.status(400).json({ error: '缺少 start / end' });
  const cfg = loadCfg();
  const names = Array.isArray(shops) && shops.length ? shops : cfg.shops.map(s => s.name);
  const span = eachDate(start, end);
  if (!span.length) return res.status(400).json({ error: `日期范围无效：${start} ~ ${end}` });
  if (span.length > 400) return res.status(400).json({ error: `一次最多核对 400 天，当前 ${span.length} 天` });

  const job = newJob();
  res.json({ jobId: job.id, days: span.length, shops: names.length });

  (async () => {
    try {
      const out = await reconcileSales(job, { start, end, shops: names });
      job.result = out;
      if (out && out.error) { job.status = 'error'; job.error = out.error; }
      else job.status = 'done';
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '核对异常：' + e.message);
    }
  })();
});

/**
 * 逐店抓商品/直播数据（多会话并行）。
 * 之前是 for 循环串行，6 个店铺要排队跑；改成和成交一样的「会话池 + 队列」模式。
 */
async function doExtraBatch(names, kind, range, carrier, log) {
  const curCarrier = carrier || '全部';
  const useRange = range || '7d';
  let ok = 0, fail = 0;
  const failed = [];

  // 会话有多少用多少（上限 6），6 个店铺就是一批跑完，不再分两批。
  // 商品/直播页确实比成交重，但这台机器上已经拦掉了图片/字体请求，
  // 6 路并发的渲染压力可以接受（早期卡死是因为没拦资源）。
  let keys = usableWorkerKeys(Math.min(names.length, 6));
  if (!keys.length) keys = fallbackWorkerKey();
  keys = keys.slice(0, Math.min(keys.length, names.length, 6));
  log(`并行会话 ${keys.length} 个：${keys.join('、')}${keys.length > 1 ? '（多开并行）' : '（单会话串行）'}`);


  const queue = names.slice();

  async function runWorker(wk) {
    let session = null;
    let pendingShop = null;
    try {
      session = await openExportSession(wk, (m) => log(`[${wk}]   ${m}`));
      pendingShop = session.currentShop || null;
      log(`[${wk}] 就绪${pendingShop ? `（当前停留：${pendingShop}）` : ''}`);
    } catch (e) {
      if (e.code === 'CAPTCHA_REQUIRED') {
        noteCaptcha(wk, e.message);
        log(`[${wk}] ⚠️ ${e.message} › 到顶部「登录状态 → 详情 → 打开窗口」拖一下滑块`);
        return;
      }
      log(`[${wk}] 会话建立失败：${e.message}（该会话的任务由其他会话接手）`);
      return;
    }

    try {
      while (true) {
        // 优先接「会话已经停在这个店铺」的任务，省掉一次切换
        let name = null;
        if (pendingShop) {
          const i = queue.findIndex(n => n === pendingShop || n.includes(pendingShop) || pendingShop.includes(n));
          if (i >= 0) { name = queue.splice(i, 1)[0]; log(`[${wk}] 直接续用当前店铺，省一次切换`); }
          pendingShop = null;
        }
        if (!name) name = queue.shift();
        if (!name) break;

        log(`[${wk}] 【${name}】· ${EXTRA_KINDS[kind]}`);
        try {
          const out = await fetchExtra({
            kind, range: useRange, shopKey: wk, shopName: name, carrier: curCarrier,
            page: session.page,   // 复用会话，省掉每店重新启动浏览器
            // 载体维度改走「自定义」区间日历（自然日单日下下载按钮不渲染）
            dateEntries: (kind === 'product' && curCarrier && curCarrier !== '全部') ? ['自定义', '自然日'] : undefined,
            log: (m) => log(`[${wk}]     ${m}`),
          });
          log(`[${wk}]   解析文件 ...`);
          const parsed = parseGeneric(out.file);
          // 表头像不像正常导出（列太少 / 缺关键列）就别写库
          const badE2 = validateExtra(kind, parsed, null);
          if (!badE2.ok && !badE2.empty) throw new Error('数据校验未通过（未入库）：' + describeBad(badE2));

          // 空表（该店铺该区间没开播/没数据）不要覆盖已有缓存，
          // 否则一次误抓就把之前攒的好数据清空了
          if (!parsed.rows || !parsed.rows.length) {
            log(`[${wk}]   ⚠ ${name}：该区间没有数据（空表），保留原有缓存不覆盖`);
            ok++;
            continue;
          }

          parsed.meta = {
            shopName: name, kind, carrier: out.carrier || curCarrier,
            fetchedAt: new Date().toISOString(),
            fileName: out.filename, rows: parsed.rows.length, cols: parsed.headers.length,
          };
          saveExtra(name, kind, parsed, out.carrier || curCarrier);

          // 单日档位（1d）额外落一份按天快照，供「按天留存 / 自定义区间汇总」用
          // 区间档位（7d/30d）是累计值，拆不出单天，不写按天库
          if (useRange === '1d') {
            const inf = inferDataDate(parsed, parsed.meta.fetchedAt);
            saveDaily(name, kind, inf.date, { ...parsed, dateSource: inf.source }, curCarrier);
            bustExtraDailyCache();
            log(`[${wk}]     按天存档 → ${inf.date}（日期来源：${inf.source}，售卖类型：${curCarrier}）`);
          }
          ok++;
          log(`[${wk}]   ✓ ${name}：${parsed.rows.length} 行 × ${parsed.headers.length} 列`);
        } catch (e) {
          if (e.code === 'CAPTCHA_REQUIRED') {
            // 同成交：只停这个会话，店铺交回队列给其他会话，不计失败
            noteCaptcha(wk, e.message);
            queue.unshift(name);
            log(`[${wk}] ⚠️ ${e.message} › 该会话停用，${name} 交回队列；到顶部「登录状态 → 详情 → 打开窗口」拖一下滑块`);
            break;
          }
          if (e.code === 'LOGIN_REQUIRED') {
            queue.unshift(name);
            log(`[${wk}] 登录态失效，${name} 交回队列`);
            break;
          }
          fail++;
          failed.push({ name, error: e.message });
          log(`[${wk}]   ✗ ${name} 失败：${e.message}`);
        }
      }
    } finally {
      if (session) await session.close().catch(() => {});
      log(`[${wk}] 会话已关闭`);
    }
  }

  // 错峰启动：6 个会话同一秒登录是罗盘风控最敏感的特征，拉开 2.5 秒能明显降低弹滑块的概率
  await Promise.all(keys.map((w, i) => (async () => {
    if (i) await new Promise(r => setTimeout(r, i * 2500));
    await runWorker(w);
  })().catch(e => log(`[${w}] 异常：${e.message}`))));

  const pending = queue.slice();
  if (pending.length) {
    const show = pending.slice(0, 6).join('、') + (pending.length > 6 ? ` 等 ${pending.length} 个` : '');
    log(`⚠ 还有 ${pending.length} 个店铺没抓到（${show}）：可用会话都被滑块/登录问题拦住了`);
    log('   拖完滑块后点顶部「继续未完成」，只补这些店铺，不用整批重跑');
  }
  notePending(kind, { shops: pending, range: useRange, carrier: curCarrier });

  return { total: names.length, ok, fail, failed, kind, pending };
}

app.post('/api/fetch-extra', async (req, res) => {
  const { kind, shops, range, carrier } = req.body || {};
  if (!EXTRA_KINDS[kind]) return res.status(400).json({ error: '未知数据类型' });
  const cfg = loadCfg();
  let names = Array.isArray(shops) && shops.length ? shops : cfg.shops.map(s => s.name);
  // 老路径也遵守 skipProductLive：这三店罗盘里没有直播商品成交，别再抓一份空表
  if (kind === 'product' && (carrier || '全部') === '直播') {
    const noLive = productLiveSkipped();
    names = names.filter(n => !noLive.has(n));
    if (!names.length) return res.status(400).json({ error: '所选店铺按配置都跳过了商品·直播抓取（罗盘无直播商品数据）' });
  }
  // 这条老入口同样没有并发闸，补上，避免和补抓/定时抢浏览器
  const guard = beginHeavy('商品/直播快照抓取');
  if (!guard.ok) return res.status(409).json({ error: guard.reason });
  const job = newJob();
  res.json({ jobId: job.id });

  (async () => {
    try {
      const r = await doExtraBatch(names, kind, range, carrier, (m) => logTo(job, m));
      job.status = 'done';
      job.result = r;
      logTo(job, `完成：成功 ${r.ok}，失败 ${r.fail}` + extraPendingTxt(r.pending));
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
    } finally {
      endHeavy();
    }
  })();
});

/** 读取某店铺的商品/直播数据 */
app.get('/api/extra', (req, res) => {
  const { kind, shop, carrier } = req.query;
  if (!EXTRA_KINDS[kind]) return res.status(400).json({ error: '未知数据类型' });
  const name = shop || (activeShop() || {}).name;
  if (!name) return res.status(400).json({ error: '未选择店铺' });
  const curCarrier = carrier || '全部';
  const d = loadExtra(name, kind, curCarrier);
  if (!d) {
    // 售卖类型维度没缓存：区分「这个店近期没有该售卖类型的数据」和「完全没抓过」，
    // 避免三家专卖店（近期无直播商品）被误提示成「没抓取」（2026-11-23 用户反馈）
    const msg = (kind === 'product' && curCarrier !== '全部')
      ? `该店铺近期没有「${curCarrier}」售卖类型的商品数据（罗盘该筛选下为空），可切回「全部」查看`
      : '该店铺还没有' + EXTRA_KINDS[kind] + '数据，请先抓取';
    return res.status(404).json({ error: msg });
  }
  res.json({
    ...d,
    shops: loadCfg().shops.map(s => ({
      name: s.name,
      has: !!loadExtra(s.name, kind),
    })),
  });
});

/** 导出商品/直播数据（按所选列，可多店合并） */
app.get('/api/extra-export', (req, res) => {
  const { kind, shops, cols, carrier } = req.query;
  if (!EXTRA_KINDS[kind]) return res.status(400).send('未知数据类型');
  const cfg = loadCfg();
  const names = shops ? String(shops).split('|').filter(Boolean) : cfg.shops.map(s => s.name);
  const want = cols ? String(cols).split('|') : null;

  const all = [];
  let headers = null;
  for (const n of names) {
    const d = loadExtra(n, kind, carrier || '全部');
    if (!d) continue;
    if (!headers) headers = d.headers;
    for (const r of d.rows) all.push({ 店铺: n, ...r });
  }
  if (!all.length) return res.status(404).send('无数据');

  const useHeaders = ['店铺'].concat(want ? headers.filter(h => want.includes(h)) : headers);
  const aoa = [useHeaders].concat(all.map(r => useHeaders.map(h => (r[h] === undefined ? '' : r[h]))));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), EXTRA_KINDS[kind].slice(0, 20));
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const fname = `${EXTRA_KINDS[kind]}_快照_${new Date().toISOString().slice(0, 10)}.xlsx`.replace(/[\\/:*?"<>|]/g, '_');
  sendExport(res, {
    buf, fname, kind, label: `${EXTRA_KINDS[kind]}快照（区间累计值）`,
    range: '', rows: all.length,
  });
});

// ================= 半自动：手动在罗盘选日期后下载 =================
app.post('/api/fetch-manual', async (req, res) => {
  const { shopName } = req.body || {};
  const shop = shopName ? loadCfg().shops.find(s => s.name === shopName) : activeShop();
  if (!shop) return res.status(400).json({ error: '未选择店铺' });

  const job = newJob();
  res.json({ jobId: job.id });

  (async () => {
    try {
      logTo(job, `【手动选日期】${shop.name}`);
      const out = await manualFetch({
        shopKey: PROFILE_KEY, shopName: shop.name,
        log: (m) => logTo(job, m),
      });
      logTo(job, '解析导出文件 ...');
      const parsed = parseExport(out.file);
      parsed.meta.shopName = shop.name;
      parsed.meta.shopKey = PROFILE_KEY;
      const oldC = loadCache(shop.name);
      const diff = diffDates(oldC, parsed);
      const merged = mergeInto(oldC, parsed, { maxDays: keepDays() });
      saveCache(shop.name, merged);
      job.status = 'done';
      job.result = {
        shopName: shop.name, manual: true,
        rangeStart: parsed.meta.rangeStart, rangeEnd: parsed.meta.rangeEnd, days: parsed.meta.days,
        added: diff.added, changed: diff.changed,
        accumStart: merged.meta.rangeStart, accumEnd: merged.meta.rangeEnd, accumDays: merged.meta.days,
      };
      logTo(job, `本次 ${parsed.meta.rangeStart} ~ ${parsed.meta.rangeEnd}（${parsed.meta.days} 天）`);
      logTo(job, `覆盖 ${diff.added + diff.changed} 天（新增 ${diff.added}、变动 ${diff.changed}），其余 ${diff.kept} 天保留`);
      logTo(job, `累计覆盖 ${merged.meta.rangeStart} ~ ${merged.meta.rangeEnd}（${merged.meta.days} 天）`);
    } catch (e) {
      job.status = 'error';
      job.error = e.code === 'LOGIN_REQUIRED' ? '登录态已失效，请重新登录' : e.message;
      logTo(job, '失败: ' + job.error);
    }
  })();
});

app.post('/api/manual/confirm', (req, res) => {
  const ok = confirmManual();
  res.json({ ok, message: ok ? '已收到确认，开始下载' : '当前没有等待中的手动任务' });
});

// ================= 补历史成交（走导出通道，可回溯约 1 年） =================
/**
 * 单店铺补历史。
 *
 * 原来走「接口逐日回放」（lib/historyApi）：直接 fetch 首页的 core_index_v3 接口。
 * 2026-11-12 实测该接口对任何回放（哪怕一个参数都不改、连 a_bogus 都原样带上）
 * 都返回「当前环境存在风险，请稍后重试」——签名与请求头做了绑定，逆向这条路彻底堵死。
 * 外部用户点了 152 天，程序老老实实跑了 9 分钟，最后报「没有任何一天取到数据」，
 * 一句有用信息都没有。
 *
 * 现在改成和「补抓历史成交」按钮完全相同的导出通道（每次导出带出约 30 天每日明细），
 * 速度和成功率都更好，而且能拿到接口口径里没有的「支付时间口径」退款 3 项。
 */
async function backfillOne(job, shopName, start, end, force) {

  const before = new Set(Object.keys((loadCache(shopName) || {}).daily || {}));
  await doBackfill(job, { kind: 'sales', start, end, shops: [shopName], force: !!force });

  const c = loadCache(shopName) || {};
  const daily = new Set(Object.keys(c.daily || {}));
  const want = eachDate(start, end);
  const got = want.filter(d => daily.has(d));
  if (!got.length) throw new Error('这个区间一天也没抓到，往上看日志里的失败原因');

  const meta = c.meta || {};
  return {
    shopName,
    okDays: got.length,
    addedDays: got.filter(d => !before.has(d)).length,
    failDays: want.length - got.length,
    accumStart: meta.rangeStart, accumEnd: meta.rangeEnd,
    accumDays: meta.days || daily.size,
  };
}

app.post('/api/fetch-history', async (req, res) => {
  const { shopName, shops, start, end, force } = req.body || {};
  const cfg = loadCfg();
  const names = Array.isArray(shops) && shops.length
    ? shops
    : (shopName ? [shopName] : (activeShop() ? [activeShop().name] : []));
  if (!names.length) return res.status(400).json({ error: '未选择店铺' });
  if (!start || !end) return res.status(400).json({ error: '缺少日期范围' });
  if (names.length > 1) return res.status(400).json({ error: '补历史一次只能一个店铺' });

  const guard = beginHeavy('补历史成交');
  if (!guard.ok) return res.status(409).json({ error: guard.reason });

  const job = newJob();
  res.json({ jobId: job.id });

  (async () => {
    try {
      logTo(job, `【补历史成交】${names[0]}  ${start} ~ ${end}`);
      logTo(job, '走导出通道（和上面「补抓历史成交」同一套），每块约 30 天，已有数据的日期自动跳过');
      const r = await backfillOne(job, names[0], start, end, !!force);
      job.status = 'done';
      job.result = r;
      logTo(job, `✓ ${names[0]}：区间内已有 ${r.okDays} 天（本次新增 ${r.addedDays} 天`
        + `${r.failDays ? `，仍缺 ${r.failDays} 天` : ''}），累计覆盖 ${r.accumStart} ~ ${r.accumEnd}（${r.accumDays} 天）`);
    } catch (e) {
      job.status = 'error';
      job.error = e.code === 'LOGIN_REQUIRED' ? '登录态已失效，请重新登录' : e.message;
      logTo(job, '失败：' + job.error);
    } finally {
      endHeavy();
    }
  })();
});

// ================= 多会话（多开浏览器并行） =================
const WORKERS_FILE = path.join(CONFIG_DIR, 'workers.json');

function loadWorkers() {
  try {
    const a = JSON.parse(fs.readFileSync(WORKERS_FILE, 'utf8'));
    if (Array.isArray(a) && a.length) return a;
  } catch (e) {}
  return [{ key: 'default', label: '会话 1', browser: 'chrome' }];
}
function saveWorkers(a) { fs.writeFileSync(WORKERS_FILE, JSON.stringify(a, null, 2), 'utf8'); }

function workerStatus() {
  // 最近一次登录检查的结果（启动时自动探测 / 手动点检查）
  // 注意：它只用于「要不要把这个会话排进批量任务」，不能反过来当成唯一真相 ——
  // 检查失败（busy/unknown）时 loginOk 是 null，仍然允许尝试。
  const ls = loadLoginState();
  const compassState = (ls && ls.results && ls.results.compass) || {};

  return loadWorkers().map((w) => {
    const dir = path.join(ROOT, 'data', 'profiles', w.key);
    let hasProfile = false;
    let size = 0;
    try {
      if (fs.existsSync(dir)) {
        // 会话正在创建/关闭时 readdir 可能抛错，退化成「目录存在即视为已登录」
        try {
          const files = fs.readdirSync(dir);
          hasProfile = files.length > 0;
          size = files.length;
        } catch (e2) {
          hasProfile = true;
        }
      }
    } catch (e) {}
    // 登录时用的浏览器和当前配置不一致 → cookie 不通用，视为未登录
    let loginBrowser = null;
    try { loginBrowser = fs.readFileSync(path.join(dir, '.wb_browser'), 'utf8').trim(); } catch (e) {}
    const cur = w.browser || 'chrome';
    if (loginBrowser && loginBrowser !== cur) hasProfile = false;

    const lr0 = compassState[w.key];
    // 每条结果按自己的时间算新鲜度（单会话重测不会刷新其他会话的时间）
    const lr = (lr0 && lr0.at && (Date.now() - lr0.at) < 12 * 3600 * 1000) ? lr0 : null;
    // 只有「被踢回登录页」和「滑块验证」算确认不可用；启动失败/加载慢（error/unknown/busy）不下结论，
    // 否则一次探测抽风就会把好会话排除掉，83 个店铺只能单会话慢慢跑
    const loginOk = lr ? (lr.state === 'ok' ? true : ((lr.state === 'expired' || lr.state === 'captcha') ? false : null)) : null;
    const loginReason = lr ? (lr.reason || '') : '';
    const loginAt = lr ? (lr.at || null) : null;

    return {
      ...w, browser: cur, loginBrowser, hasProfile,
      // 停用：保留登录态与配置，但不参与任何批量抓取 / 启动探测
      disabled: !!w.disabled,
      needRelogin: !!loginBrowser && loginBrowser !== cur,
      busy: !!lockHolder(w.key), primary: w.key === PROFILE_KEY,
      loginOk, loginReason, loginAt,
    };
  });
}

/**
 * 可用于批量抓取的会话
 *
 * 先剔掉「被手动停用」的会话：停用只影响调度，登录态和配置都保留，随时能启回来。
 * 再排除「检查明确失效」的会话，避免一次刷新刷出 5 条「登录态失效」；
 * 但如果全被判失效（可能是检查本身就失败了），退回全部启用的会话，
 * 不能因为一次探测把任务卡死。
 */
function usableWorkerKeys(limit) {
  const enabled = workerStatus().filter(w => !w.disabled);
  const all = enabled.filter(w => w.hasProfile);
  const good = all.filter(w => w.loginOk !== false);
  const use = good.length ? good : all;
  return use.map(w => w.key).slice(0, limit || use.length);
}

/**
 * 兜底会话：一个都挑不出来时用
 *
 * 注意别直接回退到 PROFILE_KEY —— 主会话可能被手动停用了，
 * 那样会绕开停用设置。优先在「启用中」的会话里挑（主会话优先）。
 */
function fallbackWorkerKey() {
  const en = workerStatus().filter(w => !w.disabled);
  if (en.length) {
    const pick = en.find(w => w.primary) || en.find(w => w.hasProfile) || en[0];
    return [pick.key];
  }
  return [PROFILE_KEY];
}

/** 记录某个会话被滑块验证拦住（前端顶部会显示「需验证」并给一键打开窗口） */
function noteCaptcha(key, reason) {
  try {
    setLoginResult(key, {
      ok: false, state: 'captcha',
      reason: reason || '罗盘弹出了滑块验证，需要人工拖一下',
      ms: 0,
    });
  } catch (e) {}
  // 定时任务撞上滑块时，除了顶部红条，还要弹窗把人叫过来（不用人盯着界面）
  if (schedActive) setSchedAttention('captcha', reason);
}

app.get('/api/browsers', (req, res) => {
  res.json({ browsers: detectBrowsers(), platform: process.platform });
});

// 给某个会话换浏览器（换浏览器 = 换 cookie 存储，需要重新登录）
app.post('/api/workers/set-browser', (req, res) => {
  const { key, browser } = req.body || {};
  const list = loadWorkers();
  const w = list.find(x => x.key === key);
  if (!w) return res.status(400).json({ error: '会话不存在' });
  const found = detectBrowsers().find(b => b.id === browser);
  if (!found) return res.status(400).json({ error: '本机没有该浏览器' });
  if (!found.supported) return res.status(400).json({ error: found.name + ' 不支持自动化驱动，请选 Chrome 或 Edge' });
  w.browser = browser;
  saveWorkers(list);
  res.json({ ok: true, workers: workerStatus() });
});

app.get('/api/workers', (req, res) => {
  res.json({ workers: workerStatus(), primary: PROFILE_KEY });
});

// 新增会话（只创建配置，登录要各自点一次）
app.post('/api/workers/add', (req, res) => {
  const n = Math.max(1, Math.min(6, Number((req.body || {}).count) || 1));
  const list = loadWorkers();
  if (list.length + n > 6) return res.status(400).json({ error: '最多 6 个会话' });
  // 优先用原生支持的（Chrome/Edge），第三方内核排后面
  const all = detectBrowsers().filter(b => b.supported);
  let POOL = all.filter(b => b.native).map(b => b.id).concat(all.filter(b => !b.native).map(b => b.id));
  if (!POOL.length) POOL = ['chrome'];
  for (let i = 0; i < n; i++) {
    let idx = 2;
    while (list.some(w => w.key === 'w' + idx)) idx++;
    // 尽量让各会话用不同浏览器
    const used = list.map(w => w.browser).filter(Boolean);
    const browser = POOL.find(b => !used.includes(b)) || POOL[list.length % POOL.length];
    list.push({ key: 'w' + idx, label: '会话 ' + (list.length + 1), browser });
  }
  saveWorkers(list);
  res.json({ ok: true, workers: workerStatus() });
});

// 停用 / 启用会话
// 停用 ≠ 删除：登录态目录、浏览器配置、历史登录检查结果全部保留，只是不再派任务给它。
// 想「少开几个会话降低风控」时用这个，比删除安全（删了要重新扫码登录）。
app.post('/api/workers/toggle', (req, res) => {
  const body = req.body || {};
  const key = body.key;
  const list = loadWorkers();
  const w = list.find(x => x.key === key);
  if (!w) return res.status(400).json({ error: '会话不存在' });
  const next = body.disabled === undefined ? !w.disabled : !!body.disabled;
  if (next) {
    // 至少留一个能用的，否则批量抓取无从下手
    const remain = list.filter(x => x.key !== key && !x.disabled);
    if (!remain.length) return res.status(400).json({ error: '至少要保留一个启用中的会话' });
    w.disabled = true;
  } else {
    delete w.disabled;
  }
  saveWorkers(list);
  res.json({ ok: true, key, disabled: !!w.disabled, workers: workerStatus() });
});

app.post('/api/workers/remove', (req, res) => {
  const { key } = req.body || {};
  if (key === PROFILE_KEY) return res.status(400).json({ error: '主会话不能删除' });
  const list = loadWorkers().filter(w => w.key !== key);
  saveWorkers(list.length ? list : [{ key: PROFILE_KEY, label: '会话 1', browser: 'chrome' }]);
  res.json({ ok: true, workers: workerStatus() });
});

// 给指定会话登录（弹出该 profile 的浏览器窗口扫码）
// 打开某个会话的浏览器窗口（人工处理滑块验证 / 亲眼看看当前店铺）
// 窗口会一直留着，用户关掉才结束；结束时顺便复检一次登录态
app.post('/api/workers/open', async (req, res) => {
  const key = (req.body || {}).key || PROFILE_KEY;
  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    let ctx = null;
    let release = null;
    try {
      release = await acquireProfile('人工处理:' + key, 10 * 60 * 1000, key);
      logTo(job, `打开浏览器（会话 ${key}），窗口会一直留着`);
      ctx = await launch({ headless: false, shopKey: key, big: true });
      const page = ctx.pages()[0] || await ctx.newPage();
      await page.goto('https://compass.jinritemai.com/shop', { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
      await page.bringToFront().catch(() => {});
      logTo(job, '如果有「请完成下列验证」的滑块，请在窗口里拖一下；拖完把窗口关掉即可（不需要点别的）');
      const t0 = Date.now();
      let lastCap = false;
      let lastLoginPage = false;
      // 边等边实时盯这个「你正在操作的」有头窗口：一旦滑块消失就记下来。
      // 关键：不再关窗后另开一个「无头」浏览器去复检——
      // 那个无头浏览器是另一套浏览器指纹，抖音会再次把它当成机器弹滑块，
      // 于是「刚验完又提示需验证」的死循环就是它造成的。直接读你手头这个窗口最准，也不额外触发风控。
      try {
        while (Date.now() - t0 < 15 * 60 * 1000) {
          try {
            lastCap = await hasCaptcha(page);
            lastLoginPage = (await detectLoginPage(page)).hit;
          }
          catch (e) { if (/has been closed|Target closed/i.test(String(e.message || ''))) break; }
          if (page.isClosed()) break;
          await page.waitForTimeout(2000);
        }
      } catch (e) {
        if (!/has been closed|Target closed/i.test(String(e.message || ''))) throw e;
      }
      // 先关窗口、释放锁
      if (!ctx.closed) { try { await ctx.close().catch(() => {}); } catch (e) {} }
      ctx = null;
      if (release) { try { release(); } catch (e) {} release = null; }

      // 基于你刚操作的窗口判断成败：关窗时页面已无滑块 = 验证成功，直接恢复该会话；
      // 否则维持「需验证」状态，但绝不再开无头浏览器复检（避免雪上加霜又弹一次）。
      if (lastLoginPage) {
        // 窗口关闭时还停在登录/身份选择页：「请重新登录」而不是当验证成功放行
        setLoginResult(key, {
          ok: false, state: 'expired',
          reason: '窗口停在登录页（请选择您的身份），登录态已失效，需要重新登录',
          at: Date.now(), ms: 0,
        });
        job.result = { key, recheck: { ok: false, state: 'expired', reason: '窗口停在登录页，需要重新登录' } };
        logTo(job, '❌ 窗口关闭时仍停在登录/身份选择页：需要重新登录（扫码）');
      } else if (!lastCap) {
        setLoginResult(key, { ok: true, state: 'ok', reason: '已在窗口中完成人工验证', at: Date.now(), ms: 0 });
        job.result = { key, recheck: { ok: true, state: 'ok', reason: '已在窗口中完成人工验证' } };
        logTo(job, '✅ 验证成功：窗口关闭时页面已无滑块验证，已恢复该会话');
        // 这个窗口如果是为定时任务的滑块/登录卡点开的，验证通过就自动续跑，
        // 用户不用再回界面点一次「继续抓取」（窗口和锁此时都已释放）。
        if (!schedActive && schedAttention && !schedAttention.acked
            && ['captcha', 'login'].includes(schedAttention.kind)
            && schedAttention.date === ymdOf(new Date())) {
          setTimeout(() => {
            try {
              if (schedActive) return;
              ackSchedAttention();
              const r = startScheduled({ reason: 'resume', force: true });
              console.log(r.error ? '[定时] 人工验证后自动续跑跳过：' + r.error : '[定时] 人工验证完成，已自动续跑');
            } catch (e) { console.log('[定时] 自动续跑失败：' + e.message); }
          }, 3000);
        }
      } else {
        noteCaptcha(key, '窗口关闭时页面仍有滑块验证，请重新打开窗口拖一下');
        job.result = { key, recheck: { ok: false, state: 'captcha', reason: '窗口关闭时页面仍有滑块验证' } };
        logTo(job, '❌ 验证未通过：窗口关闭时页面仍有滑块验证（请重新打开窗口拖一下）');
      }
      job.status = 'done';
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '失败: ' + e.message);
    } finally {
      if (ctx && !ctx.closed) { try { await ctx.close().catch(() => {}); } catch (e) {} }
      if (release) { try { release(); } catch (e) {} }
    }
  })();
});

app.post('/api/login-worker', async (req, res) => {
  const key = (req.body || {}).key || PROFILE_KEY;
  const job = newJob();
  res.json({ jobId: job.id });

  (async () => {
    let ctx = null;
    let release = null;
    try {
      release = await acquireProfile('登录:' + key, 180000, key);
      logTo(job, `打开浏览器（会话 ${key}），请用抖音 App 扫码`);
      ctx = await launch({ headless: false, shopKey: key, big: true });
      const page = ctx.pages()[0] || await ctx.newPage();
      await page.goto('https://fxg.jinritemai.com/login/common', { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
      await page.bringToFront().catch(() => {});

      const t0 = Date.now();
      let ok = false;
      while (Date.now() - t0 < 8 * 60 * 1000) {
        if (!/\/login/.test(page.url())) {
          await page.waitForTimeout(1200);
          const lp = await detectLoginPage(page);
          if (!lp.hit) { ok = true; break; }
        }
        await page.waitForTimeout(2000);
      }
      if (!ok) throw new Error('登录超时（仍停在登录/身份选择页）');

      logTo(job, '登录成功，验证能否读取店铺 ...');
      await page.goto('https://compass.jinritemai.com/shop', { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
      await page.waitForTimeout(9000);
      const shopSwitch = require('./lib/shopSwitch');
      const cur = await shopSwitch.currentShop(page);
      // 记录登录时用的浏览器：换了浏览器 cookie 不通用，需要重新登录
      try {
        const w = loadWorkers().find(x => x.key === key) || {};
        fs.writeFileSync(path.join(ROOT, 'data', 'profiles', key, '.wb_browser'), w.browser || 'chrome', 'utf8');
      } catch (e) {}

      logTo(job, `会话 ${key} 已就绪（${(loadWorkers().find(x=>x.key===key)||{}).browser || 'chrome'}），当前店铺：${cur || '未知'}`);
      // 刚扫码成功 → 立刻把该会话的登录态记为可用，下次批量抓取马上能用上
      setLoginResult(key, { ok: true, state: 'ok', reason: '刚刚重新扫码登录', shop: cur || null, ms: 0 });
      job.status = 'done';
      job.result = { key, currentShop: cur };
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '失败: ' + e.message);
    } finally {
      if (ctx) await ctx.close().catch(() => {});
      if (release) { try { release(); } catch (e) {} }
    }
  })();
});

// ================= 竞品数据（bigdatavoice.com · 独立账号） =================
const competitor = require('./lib/competitor');

app.get('/api/competitor/status', async (req, res) => {
  try {
    const s = await competitor.status({ probe: req.query.probe === '1' });
    s.waitingForAuth = cpAuthWait
      ? { sec: Math.round((Date.now() - cpAuthWait.since) / 1000), label: cpAuthWait.label || '' }
      : null;
    res.json(s);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 打开窗口并自动登录（账号密码来自 config/competitor.json）
app.post('/api/competitor/login', async (req, res) => {
  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    try {
      logTo(job, '启动竞品站浏览器（独立会话，不影响罗盘）...');
      await competitor.close();
      const ctx = await competitor.ensureCtx({ headed: true, keepAlive: true });
      logTo(job, '已打开页面，检查登录态 ...');
      const st = await competitor.getUsbState(ctx);
      const cfg = competitor.loadCfg();
      logTo(job, `登录账号：${cfg.account}`);
      job.status = 'done';
      job.result = { loggedIn: true, hasKey: st.hasKey, readTrue: st.readTrue };
      // 同步到登录状态面板
      try {
        const ls = loadLoginState() || { results: { compass: {}, competitor: null } };
        ls.ts = Date.now();
        ls.results = ls.results || { compass: {}, competitor: null };
        ls.results.competitor = {
          ok: true, state: 'ok', account: cfg.account,
          readTrue: st.readTrue, hasKey: st.hasKey, reason: '刚刚重新登录', at: Date.now(),
        };
        saveLoginState(ls);
      } catch (e) {}
      logTo(job, st.readTrue ? '已登录，且加密狗已授权（金额为精确值）'
        : '已登录，但加密狗未授权：金额只有区间值，请点「连接加密狗」');
    } catch (e) {
      job.status = 'error'; job.error = e.message;
      logTo(job, '失败: ' + e.message);
    }
  })();
});

// 连接加密狗：打开窗口，自动点击「更新」，等待人工在弹出的设备框选 USBKey
app.post('/api/competitor/usb', async (req, res) => {
  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    try {
      logTo(job, '打开店铺详情页，准备触发加密狗读取 ...');
      const ctx = await competitor.ensureCtx({ headed: true, keepAlive: true });
      const page = (ctx.pages() || [])[0] || await ctx.newPage();
      await page.bringToFront().catch(() => {});

      const shops = competitor.loadShops().filter(s => s.shopId);
      if (!shops.length) throw new Error('店铺清单还没匹配，请先点「匹配店铺」');
      await page.goto(competitor.BASE + '/app/' + shops[0].detail, { waitUntil: 'domcontentloaded' });
      await page.waitForTimeout(6000);
      logTo(job, '请在弹出的窗口里点右上角头像 /「更新」→ 选择 USBKey → 点「连接」（看不到右上角就点界面上的「修复窗口」）');

      const t0 = Date.now();
      let ok = false, lastClick = 0;
      while (Date.now() - t0 < 8 * 60 * 1000) {
        const st = await competitor.getUsbState(ctx);
        if (st.readTrue) { ok = true; break; }
        if (Date.now() - lastClick > 40000) {
          lastClick = Date.now();
          const el = await page.evaluate(() => {
            for (const e of document.querySelectorAll('a,button,span,div')) {
              const t = (e.innerText || '').trim();
              if ((t === '更新' || /USBKey|加密狗|连接设备/.test(t)) && e.offsetParent && !e.children.length) {
                // 按钮常被裁在视口外，先滚进来再取坐标，否则 mouse.click 点了个空气
                e.scrollIntoView({ block: 'center', inline: 'center' });
                const rc = e.getBoundingClientRect();
                return { x: Math.round(rc.x + rc.width / 2), y: Math.round(rc.y + rc.height / 2),
                         vw: window.innerWidth, vh: window.innerHeight };
              }
            }
            return null;
          }).catch(() => null);
          if (el && el.x > 0 && el.x < el.vw && el.y > 0 && el.y < el.vh) {
            await page.mouse.click(el.x, el.y).catch(() => {});
            logTo(job, '· 已触发「更新」，等待选择设备 ...');
          } else if (el) {
            logTo(job, '· 找到「更新」但它仍在窗口外：点界面「修复窗口」，或窗口左下角状态条的「显示右侧」');
          }
        }
        await page.waitForTimeout(3000);
      }
      if (!ok) throw new Error('8 分钟内未检测到加密狗授权');
      job.status = 'done';
      job.result = { readTrue: true };
      logTo(job, '加密狗已授权，之后金额为精确值（重开浏览器依然有效）');
    } catch (e) {
      job.status = 'error'; job.error = e.message;
      logTo(job, '失败: ' + e.message);
    }
  })();
});

// 一键修复「竞品窗口显示不全、点不到右上角头像 / 加密狗入口」：
// 把窗口最大化、清掉 Chrome 记住的缩放、按页面实际宽度自适应。
// 定时任务挂「加密狗授权」卡点时，弹窗里也会直接给这个按钮。
app.post('/api/competitor/fit-window', async (req, res) => {
  try {
    const ctx = await competitor.ensureCtx({ headed: true, keepAlive: true });
    const page = (ctx.pages() || []).find(p => !p.isClosed()) || await ctx.newPage();
    const r = await competitor.fitWindow(page);
    res.json({ ok: true, ...r });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 立刻释放竞品账号：关掉浏览器（= 停止心跳/轮询），下次抓取再自动重连。
// 竞品站是共享账号，同一时间只能一处登录，不用的时候要能一键让出来。
app.post('/api/competitor/close', async (req, res) => {
  try {
    await competitor.close();
    // 同步登录状态缓存：关掉浏览器 = 让出共享账号，弹窗/顶部条不能再显示「已登录占用中」。
    // Cookie 保留（profile 没删），下次抓取仍会自动重连，所以这里不是「需重登」。
    try {
      const ls = loadLoginState() || { results: { compass: {}, competitor: null } };
      ls.ts = Date.now();
      ls.results = ls.results || { compass: {}, competitor: null };
      const prev = ls.results.competitor || {};
      ls.results.competitor = {
        ok: false, state: 'released',
        account: prev.account || (competitor.loadCfg().account) || null,
        readTrue: null, hasKey: null,
        reason: '已主动退出，浏览器已关闭、账号已让出；Cookie 保留，下次抓取自动重连',
        at: Date.now(),
      };
      saveLoginState(ls);
    } catch (e) {}
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 竞品窗口用哪个浏览器：列出本机装了的，也允许直接指定 exe 路径
//（对方浏览器装在非标准目录 / 国产浏览器没被自动识别时，填路径就能用）
app.get('/api/competitor/browsers', (req, res) => {
  const cfg = competitor.loadCfg();
  res.json({
    browsers: detectBrowsers().filter(b => b.supported),
    current: cfg.browser || 'chrome',
    customPath: cfg.browserPath || '',
    account: cfg.account || '',
    hasPassword: !!cfg.password,
  });
});

app.post('/api/competitor/set-browser', async (req, res) => {
  const { browser } = req.body || {};
  const p = String((req.body || {}).browserPath || '').trim().replace(/^"|"$/g, '');
  if (p) {
    if (!fs.existsSync(p) || !/\.exe$/i.test(p)) {
      return res.status(400).json({ error: '浏览器 exe 路径不存在：' + p });
    }
  } else {
    const found = detectBrowsers().find(b => b.id === browser && b.supported);
    if (!found) return res.status(400).json({ error: '本机没有这个浏览器，请选列表里的或填 exe 路径' });
  }
  competitor.saveCfg(p ? { browser: 'custom', browserPath: p } : { browser, browserPath: '' });
  await competitor.close().catch(() => {});   // 换浏览器 = 换 cookie，旧会话必须关掉
  res.json({ ok: true, browser: p ? 'custom' : browser, browserPath: p });
});

// 店铺清单
app.get('/api/competitor/shops', (req, res) => {
  res.json(competitor.loadShops());
});

app.post('/api/competitor/shops', (req, res) => {
  const list = Array.isArray(req.body && req.body.shops) ? req.body.shops : [];
  competitor.saveShops(list);
  res.json({ ok: true, total: list.length });
});

// 批量搜索匹配 shopId
app.post('/api/competitor/match', async (req, res) => {
  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    try {
      logTo(job, '开始按店铺名逐个搜索匹配 ...');
      const r = await competitor.matchShops({
        force: !!(req.body && req.body.force),
        onProgress: (i, n) => { if (i % 10 === 0 || i === n) logTo(job, `匹配进度 ${i}/${n}`); },
      });
      job.status = 'done';
      job.result = { total: r.total, matched: r.matched, missing: r.missing };
      logTo(job, `匹配完成：${r.matched}/${r.total} 家`);
      if (r.missing.length) logTo(job, `未匹配 ${r.missing.length} 家：` + r.missing.join('、'));
    } catch (e) {
      job.status = 'error'; job.error = e.message;
      logTo(job, '失败: ' + e.message);
    }
  })();
});

// 搜索竞品站店铺（「新增店铺」用：输入名字 → 返回候选 → 直接加进清单）
app.post('/api/competitor/shop/search', async (req, res) => {
  const kw = String((req.body && req.body.keyword) || '').trim();
  if (!kw) return res.status(400).json({ error: '请输入店铺名关键字' });
  try {
    const size = Math.min(Number((req.body || {}).pageSize) || 20, 50);
    const list = await competitor.searchShopList(kw, size);
    // 已在清单里的标出来，避免重复添加
    const cur = new Map();
    competitor.loadShops().forEach(s => { if (s.shopId) cur.set(s.shopId, s.shop); });
    res.json({
      keyword: kw,
      list: list.map(x => ({ ...x, inList: !!cur.get(x.shopId), inListName: cur.get(x.shopId) || null })),
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 抓取：店铺 × 月份（走「导出」拿元位精度；需要加密狗授权）
app.post('/api/competitor/sync', async (req, res) => {
  const body = req.body || {};
  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    try {
      const ranges = Array.isArray(body.ranges) && body.ranges.length
        ? body.ranges.filter(x => x && x.from && x.to)
        : null;
      const months = Array.isArray(body.months) && body.months.length ? body.months : [competitor.prevMonth(1)];
      // 按日补抓会有几十个区间，全列出来刷屏，这里只写首尾 + 个数
      const label = ranges
        ? (ranges.length <= 6
            ? ranges.map(x => `${x.from}~${x.to}`).join('、')
            : `${ranges[0].from} ~ ${ranges[ranges.length - 1].to}（共 ${ranges.length} 个日区间）`)
        : months.join('、');
      // 竞品站会限流：默认单会话串行 + 断点续抓（只跳过已有精确值的组合）。
      const conc = Math.max(1, Math.min(Number(body.conc) || 1, 2));
      const skipExisting = body.skipExisting !== false;
      logTo(job, `开始抓取 ${label}（走导出，金额精确到元）${body.compare ? ' · 含去年同期' : ''} · 单会话串行`);
      if (skipExisting) logTo(job, '断点续抓：库里已有精确数据的组合直接跳过（区间值仍会重抓）');
      const r = await competitor.syncWithAuth({
        months,
        ranges,
        shops: Array.isArray(body.shops) ? body.shops : [],
        conc,
        compare: !!body.compare,
        skipExisting,
        onNote: (m) => logTo(job, m),
        light: !!body.light,
        waitAuthSec: body.waitAuthSec || 300,
        onNeedUsb: (lbl) => {
          cpAuthWait = { since: Date.now(), label: lbl || '' };
          logTo(job, '⚠ 需要加密狗授权：请在竞品窗口里点右上角头像 /「更新」→ 选 USBKey → 连接（顶部会显示等待秒数）');
        },
        onWait: (s) => { if (s % 10 === 0) logTo(job, `等待授权中 ... ${s}s`); },
        onAuthed: () => {
          cpAuthWait = null;
          logTo(job, '✓ 加密狗已授权，开始批量导出');
        },
        onProgress: (i, n) => { if (i % 50 === 0 || i === n) logTo(job, `导出进度 ${i}/${n}`); },
        // 每家的完成日志：几千条的任务按 50 条节流，否则日志面板会被刷爆
        onItem: (i, n, shop, err) => {
          const step = n > 600 ? 50 : (n > 200 ? 25 : 1);
          if (err) logTo(job, `  ✗ ${i}/${n} ${shop}（${err}）`);
          else if (i % step === 0 || i === n) logTo(job, `  ✓ ${i}/${n} ${shop}`);
        },
      });
      job.status = 'done';
      job.result = { ok: r.ok, failed: r.failed, fails: r.fails, exact: r.exact, partial: r.partial, skipped: r.skipped || 0, months, ranges: r.ranges };
      logTo(job, `完成：成功 ${r.ok} 条，失败 ${r.failed} 条` + (r.skipped ? `，跳过已抓 ${r.skipped} 条` : ''));
      const keys = new Set(ranges ? ranges.map(x => `${x.from}-${x.to}`) : []);
      const rows = competitor.loadRows().filter(x => ranges ? keys.has(x.rangeKey) : months.includes(x.month));
      const bad = rows.filter(x => !x.exact).length;
      if (bad) logTo(job, `⚠ 有 ${bad} 条金额是区间值（加密狗未授权）：这些店铺金额会显示「—」，占比仍准确。请插好加密狗后重新同步这一段。`);
      else logTo(job, '全部为元位精确值');
      if (r.failed) logTo(job, '失败样例：' + r.fails.slice(0, 5).map(f => `${f.shop}(${f.err})`).join('；'));
      cpAuthWait = null;
    } catch (e) {
      cpAuthWait = null;
      job.status = 'error'; job.error = e.message;
      const msg = String(e.message || '');
      if (/has been closed|Target page, context or browser/i.test(msg)) {
        logTo(job, '失败：浏览器窗口被关掉了。重新点「同步」会再开一个窗口，连上加密狗后不要关它。');
      } else {
        logTo(job, '失败: ' + msg);
      }
    }
  })();
});

// ---------- 竞品取行：整段抓过就用整段，否则拿区间内的单日行合并 ----------
// 竞品是「抓一次存一条区间记录」，所以选「近 7 天」这种任意区间时，
// 库里往往没有正好这一段——这时退化成把已有的单日数据加起来，界面标注清楚口径。
const CP_NUM_PATHS = [
  'gmv', 'saleCount', 'selfCount', 'blogCount', 'cardCount', 'videoCount', 'liveCount',
  'self.gmv', 'self.count', 'blogger.gmv', 'blogger.count', 'card.gmv', 'card.count',
  'video.gmv', 'video.self.gmv', 'video.blogger.gmv',
  'live.gmv', 'live.self.gmv', 'live.blogger.gmv',
];
function cpPathGet(o, p) {
  return String(p).split('.').reduce((a, k) => (a == null ? a : a[k]), o);
}
function cpPathSet(o, p, v) {
  const ks = String(p).split('.');
  let t = o;
  for (let i = 0; i < ks.length - 1; i++) { t[ks[i]] = t[ks[i]] || {}; t = t[ks[i]]; }
  t[ks[ks.length - 1]] = v;
}

/** 多天的单日行按店铺合并成一行：金额加总、占比重算、账号数保留一份 */
function cpMergeDaily(rows) {
  const byShop = new Map();
  for (const r of rows) {
    const key = r.shopId || r.shop;
    let o = byShop.get(key);
    if (!o) {
      o = JSON.parse(JSON.stringify(r));
      CP_NUM_PATHS.forEach(p => cpPathSet(o, p, 0));
      o.from = null; o.to = null; o.rangeKey = null; o.month = null;
      o.days = 0; o.dates = [];
      o.exact = true;
      byShop.set(key, o);
    }
    CP_NUM_PATHS.forEach(p => {
      const v = cpPathGet(r, p);
      if (typeof v === 'number') cpPathSet(o, p, (Number(cpPathGet(o, p)) || 0) + v);
    });
    o.days++;
    o.dates.push(r.from);
    if (r.exact === false) o.exact = false;
  }
  for (const o of byShop.values()) {
    const g = o.gmv || 0;
    const pct = v => (g ? v / g : null);
    if (o.self) o.self.ratio = pct(o.self.gmv);
    if (o.blogger) o.blogger.ratio = pct(o.blogger.gmv);
    if (o.card) o.card.ratio = pct(o.card.gmv);
    if (o.video) {
      o.video.ratio = pct(o.video.gmv);
      if (o.video.self) o.video.self.ratio = pct(o.video.self.gmv);
      if (o.video.blogger) o.video.blogger.ratio = pct(o.video.blogger.gmv);
    }
    if (o.live) {
      o.live.ratio = pct(o.live.gmv);
      if (o.live.self) o.live.self.ratio = pct(o.live.self.gmv);
      if (o.live.blogger) o.live.blogger.ratio = pct(o.live.blogger.gmv);
    }
    o.price = o.saleCount ? Math.round(g / o.saleCount) : null;
    o.priceRaw = o.price ? String(o.price) : null;
  }
  return [...byShop.values()];
}

/** 统一的取行入口（/data 和 /export 共用，保证「看到什么就导出什么」） */
function cpPickRows({ month, from, to, brand, q }) {
  const all = competitor.loadRows();
  let rows, agg = null;

  if (from && to && /^\d{8}$/.test(from) && /^\d{8}$/.test(to)) {
    rows = all.filter(r => r.rangeKey === from + '-' + to);
    if (rows.length) {
      agg = { mode: 'exact', label: '整段已抓取' };
    } else {
      const daily = all.filter(r => r.from && r.from === r.to && r.from >= from && r.from <= to);
      if (daily.length) {
        const dates = [...new Set(daily.map(r => r.from))].sort();
        rows = cpMergeDaily(daily);
        const allDays = cpYmdList(from, to);
        agg = {
          mode: 'daily',
          label: '按已抓的单日数据合并',
          days: dates.length,
          totalDays: allDays.length,
          missing: allDays.filter(d => !dates.includes(d)),
        };
      } else {
        rows = [];
        agg = { mode: 'none', label: '这段还没抓过', missing: cpYmdList(from, to) };
      }
    }
  } else if (month) {
    rows = all.filter(r => r.month === month);
    agg = { mode: 'month', label: '整月' };
  } else {
    rows = all;
    agg = { mode: 'all', label: '全部' };
  }

  if (brand) rows = rows.filter(r => r.brand === brand);
  if (q) {
    const k = String(q).toUpperCase();
    rows = rows.filter(r => (r.shop || '').toUpperCase().includes(k) || (r.brand || '').toUpperCase().includes(k));
  }
  return { rows, agg, all };
}

// 读已抓数据（前端表格 + 汇总）
app.get('/api/competitor/data', (req, res) => {
  const month = String(req.query.month || '').trim();
  const from = String(req.query.from || '').trim();
  const to = String(req.query.to || '').trim();
  const brand = String(req.query.brand || '').trim();
  const q = String(req.query.q || '').trim();
  const picked = cpPickRows({ month, from, to, brand, q });
  let rows = picked.rows;
  const agg = picked.agg;
  const allRows = picked.all;
  // 同比：把去年同期那条按 shopId 挂到本期行上（前端据此算增长率）
  let cmpCount = 0;
  if (from && to) {
    const key = from + '-' + to;
    const cmpRows = allRows.filter(r => r.isCompare && r.compareFor === key);
    cmpCount = cmpRows.length;
    if (cmpRows.length) {
      const m = new Map(cmpRows.map(r => [r.shopId, r]));
      rows = rows.map(r => ({ ...r, cmp: m.get(r.shopId) || null }));
    }
  }
  const months = [...new Set(allRows.map(r => r.month).filter(Boolean))].sort();
  const ranges = [...new Set(allRows.map(r => r.rangeKey).filter(Boolean))].sort();
  const brands = [...new Set(competitor.loadShops().map(s => s.brand))];

  // 汇总只在「全部精确」时给数：区间值（"1000w+"）无法相加，
  // 也不做任何估算——宁可显示「需连接加密狗」，也不能给看起来对、其实错的数。
  const sum = (fn) => rows.reduce((a, r) => a + (fn(r) || 0), 0);
  const exactRows = rows.filter(r => typeof r.gmv === 'number');
  const allExact = rows.length > 0 && exactRows.length === rows.length;
  const empty = rows.length === 0;

  const sSelf = sum(r => (r.self && r.self.gmv) || 0);
  const sBlog = sum(r => (r.blogger && r.blogger.gmv) || 0);
  const sCard = sum(r => (r.card && r.card.gmv) || 0);
  const sVideo = sum(r => (r.video && r.video.gmv) || 0);
  const sLive = sum(r => (r.live && r.live.gmv) || 0);
  // 交叉口径：品牌自营 / 达人推广 × 视频 / 直播
  const sSelfVideo = sum(r => (r.video && r.video.self && r.video.self.gmv) || 0);
  const sSelfLive = sum(r => (r.live && r.live.self && r.live.self.gmv) || 0);
  const sBlogVideo = sum(r => (r.video && r.video.blogger && r.video.blogger.gmv) || 0);
  const sBlogLive = sum(r => (r.live && r.live.blogger && r.live.blogger.gmv) || 0);
  const sAccounts = sum(r => r.accounts || 0);
  const gmv = allExact ? sum(r => r.gmv) : null;
  const node = (v) => (allExact ? (v || null) : null);

  res.json({
    rows,
    months, ranges, brands,
    agg,
    summary: {
      count: rows.length,
      exactCount: exactRows.length,
      allExact,
      empty,
      compareCount: cmpCount,
      // needUsb：有数据但金额不精确 → 前端提示去连加密狗，不显示汇总金额
      needUsb: !empty && !allExact,
      gmv,
      self: node(sSelf), blogger: node(sBlog), card: node(sCard),
      video: node(sVideo), live: node(sLive),
      svGmv: node(sSelfVideo), slGmv: node(sSelfLive),
      bvGmv: node(sBlogVideo), blGmv: node(sBlogLive),
      accounts: sAccounts || null,
      // 占比按「分量/总量」重算，绝不相加百分比
      selfRatio: gmv ? sSelf / gmv : null,
      bloggerRatio: gmv ? sBlog / gmv : null,
      cardRatio: gmv ? sCard / gmv : null,
      videoRatio: gmv ? sVideo / gmv : null,
      liveRatio: gmv ? sLive / gmv : null,
      svRatio: gmv ? sSelfVideo / gmv : null,
      slRatio: gmv ? sSelfLive / gmv : null,
      bvRatio: gmv ? sBlogVideo / gmv : null,
      blRatio: gmv ? sBlogLive / gmv : null,
    },
  });
});

// ---------- 按日序列（竞品每天一行）----------
// 只有「起止同一天」的抓取结果才是天级数据（整月区间是累计值，不能拆天）。
// 所以这里只认 from === to 的行。
function cpDailyRows({ from, to, brand, shop, q }) {
  const kw = q ? String(q).toUpperCase() : '';
  return competitor.loadRows().filter(r => {
    if (!r.from || r.from !== r.to) return false;
    if (r.from < from || r.from > to) return false;
    if (brand && r.brand !== brand) return false;
    if (shop && r.shop !== shop) return false;
    if (kw && !((r.shop || '').toUpperCase().includes(kw) || (r.brand || '').toUpperCase().includes(kw))) return false;
    return true;
  });
}

function cpYmdList(from, to) {
  const out = [];
  const y = Number(from.slice(0, 4)), m = Number(from.slice(4, 6)) - 1, d = Number(from.slice(6, 8));
  for (let t = Date.UTC(y, m, d); ; t += 86400000) {
    const dt = new Date(t);
    const s = `${dt.getUTCFullYear()}${String(dt.getUTCMonth() + 1).padStart(2, '0')}${String(dt.getUTCDate()).padStart(2, '0')}`;
    out.push(s);
    if (s >= to) break;
  }
  return out;
}

/** 把「单日行」聚合成按天序列（页面查询和 Excel 导出共用一份逻辑，避免两边算出不同的数） */
function cpDailySummary(rows) {
  const byDate = new Map();
  for (const r of rows) {
    let o = byDate.get(r.from);
    if (!o) {
      o = { date: r.from, shops: 0, gmv: 0, self: 0, blogger: 0, card: 0, video: 0, live: 0, saleCount: 0, exact: true };
      byDate.set(r.from, o);
    }
    o.shops++;
    if (typeof r.gmv === 'number') o.gmv += r.gmv;
    o.self += (r.self && r.self.gmv) || 0;
    o.blogger += (r.blogger && r.blogger.gmv) || 0;
    o.card += (r.card && r.card.gmv) || 0;
    o.video += (r.video && r.video.gmv) || 0;
    o.live += (r.live && r.live.gmv) || 0;
    if (typeof r.saleCount === 'number') o.saleCount += r.saleCount;
    if (!r.exact) o.exact = false;
  }
  return [...byDate.keys()].sort().map(d => {
    const o = byDate.get(d);
    const pct = v => (o.gmv ? v / o.gmv : null);
    return {
      date: d, shops: o.shops, exact: o.exact,
      gmv: o.gmv, saleCount: o.saleCount,
      self: o.self, blogger: o.blogger, card: o.card, video: o.video, live: o.live,
      selfRatio: pct(o.self), bloggerRatio: pct(o.blogger), cardRatio: pct(o.card),
      price: o.saleCount ? o.gmv / o.saleCount : null,
    };
  });
}

app.get('/api/competitor/daily', (req, res) => {
  try {
    const from = String(req.query.from || '').trim();
    const to = String(req.query.to || '').trim();
    if (!/^\d{8}$/.test(from) || !/^\d{8}$/.test(to)) return res.status(400).json({ error: 'from / to 需要 YYYYMMDD' });
    const brand = String(req.query.brand || '').trim();
    const shop = String(req.query.shop || '').trim();
    const rows = cpDailyRows({ from, to, brand, shop });
    const out = cpDailySummary(rows);

    const all = cpYmdList(from, to);
    const missing = all.filter(d => !out.some(o => o.date === d));
    res.json({
      from, to,
      days: out.length,
      total: all.length,
      missing,
      shops: shop ? (rows.length ? 1 : 0) : new Set(rows.map(r => r.shop)).size,
      rows: out,
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

/** 按日的两个 sheet（全店每天一行 + 每店每天一行）—— daily=1 和主导出「也按天」共用，保证两处算出同一份数 */
function buildCompetitorDailySheets(rows, { from, to, brand }) {
  const dstr = d => `${d.slice(0, 4)}-${d.slice(4, 6)}-${d.slice(6, 8)}`;
  const sum = cpDailySummary(rows);

  const a1 = [[`竞品按日 · 全店合计${brand ? ' · ' + brand : ''}`], [`${dstr(from)} ~ ${dstr(to)} · 有数据 ${sum.length} 天 · 单位：元`], []];
  a1.push(['日期', '店铺数', 'GMV', '销量', '客单价', '品牌自营', '自营占比', '达人推广', '达人占比', '商品卡', '商品卡占比', '视频号', '直播']);
  const moneyRow1 = a1.length;
  sum.forEach(o => a1.push([
    dstr(o.date), o.shops, o.gmv, o.saleCount, o.price || 0,
    o.self, o.selfRatio == null ? 0 : Number(o.selfRatio.toFixed(6)),
    o.blogger, o.bloggerRatio == null ? 0 : Number(o.bloggerRatio.toFixed(6)),
    o.card, o.cardRatio == null ? 0 : Number(o.cardRatio.toFixed(6)),
    o.video, o.live,
  ]));
  const ws1 = XLSX.utils.aoa_to_sheet(a1);
  const r1 = XLSX.utils.decode_range(ws1['!ref']);
  for (let R = moneyRow1; R <= r1.e.r; R++) {
    [2, 4, 5, 7, 9, 11, 12].forEach(C => {
      const c = ws1[XLSX.utils.encode_cell({ r: R, c: C })];
      if (c && typeof c.v === 'number') { c.t = 'n'; c.z = '#,##0.00'; }
    });
    [3, 1].forEach(C => {
      const c = ws1[XLSX.utils.encode_cell({ r: R, c: C })];
      if (c && typeof c.v === 'number') { c.t = 'n'; c.z = '#,##0'; }
    });
    [6, 8, 10].forEach(C => {
      const c = ws1[XLSX.utils.encode_cell({ r: R, c: C })];
      if (c && typeof c.v === 'number') { c.t = 'n'; c.z = '0.00%'; }
    });
  }
  ws1['!cols'] = [{ wch: 12 }, { wch: 8 }, { wch: 14 }, { wch: 9 }, { wch: 10 }, { wch: 14 }, { wch: 10 },
    { wch: 14 }, { wch: 10 }, { wch: 14 }, { wch: 12 }, { wch: 12 }, { wch: 14 }];

  const a2 = [[`竞品按日 · 店铺明细`], [`${dstr(from)} ~ ${dstr(to)} · ${rows.length} 行 · 单位：元`], []];
  a2.push(['日期', '店铺', '品牌', 'GMV', '销量', '品牌自营', '达人推广', '商品卡', '直播', '视频号', '精确值']);
  const moneyRow2 = a2.length;
  rows.slice().sort((a, b) => (a.from === b.from ? String(a.shop).localeCompare(String(b.shop), 'zh') : (a.from < b.from ? -1 : 1)))
    .forEach(r => a2.push([
      dstr(r.from), r.shop, r.brand || '—',
      typeof r.gmv === 'number' ? r.gmv : 0,
      typeof r.saleCount === 'number' ? r.saleCount : 0,
      (r.self && r.self.gmv) || 0, (r.blogger && r.blogger.gmv) || 0,
      (r.card && r.card.gmv) || 0, (r.live && r.live.gmv) || 0, (r.video && r.video.gmv) || 0,
      r.exact === false ? '否（区间值）' : '是',
    ]));
  const ws2 = XLSX.utils.aoa_to_sheet(a2);
  const r2 = XLSX.utils.decode_range(ws2['!ref']);
  for (let R = moneyRow2; R <= r2.e.r; R++) {
    [3, 5, 6, 7, 8, 9].forEach(C => {
      const c = ws2[XLSX.utils.encode_cell({ r: R, c: C })];
      if (c && typeof c.v === 'number') { c.t = 'n'; c.z = '#,##0.00'; }
    });
    const c = ws2[XLSX.utils.encode_cell({ r: R, c: 4 })];
    if (c && typeof c.v === 'number') { c.t = 'n'; c.z = '#,##0'; }
  }
  ws2['!cols'] = [{ wch: 12 }, { wch: 30 }, { wch: 14 }, { wch: 14 }, { wch: 9 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 12 }, { wch: 12 }];

  return [{ name: '按日汇总', ws: ws1 }, { name: '按日明细', ws: ws2 }];
}

/** 按日导出：sheet1 每天一行（全店合计），sheet2 每店每天一行 */
function buildCompetitorDailyExport(rows, { from, to, brand }) {
  const wb = XLSX.utils.book_new();
  for (const s of buildCompetitorDailySheets(rows, { from, to, brand })) {
    XLSX.utils.book_append_sheet(wb, s.ws, s.name);
  }
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

// 导出竞品数据为 xlsx（店铺明细 + 品牌汇总 + TOP商品），筛选口径与 /api/competitor/data 一致
app.get('/api/competitor/export', (req, res) => {
  try {
    // 按日导出：一次拿到「每天一行 + 每店每天一行」两个 sheet
    if (String(req.query.daily || '') === '1') {
      const dfrom = String(req.query.from || '').trim();
      const dto = String(req.query.to || '').trim();
      if (!/^\d{8}$/.test(dfrom) || !/^\d{8}$/.test(dto)) {
        return res.status(400).json({ error: '按日导出需要 from / to（YYYYMMDD）' });
      }
      const dbrand = String(req.query.brand || '').trim();
      const dshop = String(req.query.shop || '').trim();
      const drows = cpDailyRows({ from: dfrom, to: dto, brand: dbrand, shop: dshop });
      if (!drows.length) {
        return res.status(404).json({ error: '这个区间还没有按天数据，请先用「按日补抓」抓取' });
      }
      const buf = buildCompetitorDailyExport(drows, { from: dfrom, to: dto, brand: dbrand });
      const fname = `竞品按日_${dfrom}_${dto}.xlsx`;
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(fname)}`);
      return res.end(buf);
    }
    const month = String(req.query.month || '').trim();
    const from = String(req.query.from || '').trim();
    const to = String(req.query.to || '').trim();
    const brand = String(req.query.brand || '').trim();
    const q = String(req.query.q || '').trim();
    // 和 /api/competitor/data 走同一套取行逻辑：屏幕上是怎么合并的，导出的就是什么
    const picked = cpPickRows({ month, from, to, brand, q });
    const allRows = picked.all;
    let rows = picked.rows;
    const rangeKey = (picked.agg && picked.agg.mode === 'exact' && from && to) ? from + '-' + to : null;
    if (!rows.length) {
      const hint = picked.agg && picked.agg.mode === 'none'
        ? '这段区间还没有数据：要么先按整段「同步」，要么用「按日补抓」抓成单日'
        : '当前筛选下没有已抓取的竞品数据，请先点「同步」';
      return res.status(404).json({ error: hint });
    }

    // 同比：把去年同期那条按 shopId 挂到本期行上（和 /data 一致）
    if (rangeKey) {
      const cmpRows = allRows.filter(r => r.isCompare && r.compareFor === rangeKey);
      if (cmpRows.length) {
        const m = new Map(cmpRows.map(r => [r.shopId, r]));
        rows = rows.map(r => ({ ...r, cmp: m.get(r.shopId) || null }));
      }
    }

    // 也按天导出：当前区间/月份只要有抓到的单日数据，就把「按日汇总 + 按日明细」一起塞进同一份文件
    // 口径与主表一致（brand / q 同样过滤）；没有单日数据时不追加，保持原行为。
    let dFrom = '', dTo = '';
    if (from && to && /^\d{8}$/.test(from) && /^\d{8}$/.test(to)) {
      dFrom = from; dTo = to;
    } else if (month) {
      try { const rg = competitor.monthRange(month); dFrom = rg.from; dTo = rg.to; } catch (e) {}
    }
    let extraSheets = null;
    if (dFrom && dTo) {
      const drows = cpDailyRows({ from: dFrom, to: dTo, brand, q });
      if (drows.length) extraSheets = buildCompetitorDailySheets(drows, { from: dFrom, to: dTo, brand });
    }
    const buf = competitor.buildCompetitorExport(rows, { month, from, to, brand, extraSheets });
    const scope = rangeKey || month || '全部';
    const fname = `竞品数据_${scope}.xlsx`.replace(/[\\/:*?"<>|]/g, '_');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(fname)}`);
    res.end(buf);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ============ 导出文件归档 ============

// 列出归档的原始导出文件
app.get('/api/competitor/exports', (req, res) => {
  try {
    const stats = competitor.exportStats();
    const files = competitor.listExports({
      rangeKey: String(req.query.rangeKey || '').trim(),
      kind: String(req.query.kind || '').trim(),
      q: String(req.query.q || '').trim(),
    });
    res.json({ ...stats, files });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 在资源管理器里打开归档目录（只允许打开归档目录本身）
app.post('/api/competitor/exports/open', (req, res) => {
  try {
    const sub = String((req.body || {}).rangeKey || '').trim();
    const base = competitor.EXPORT_DIR;
    require('fs').mkdirSync(base, { recursive: true });
    let target = base;
    if (sub) {
      if (!/^\d{8}-\d{8}$/.test(sub)) return res.status(400).json({ error: '区间格式不对' });
      target = path.join(base, sub);
      require('fs').mkdirSync(target, { recursive: true });
    }
    const { spawn } = require('child_process');
    // explorer.exe 打开目录后退出码是 1，属正常，不当作失败
    spawn('explorer.exe', [target], { detached: true, stdio: 'ignore' }).unref();
    res.json({ ok: true, path: target });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 下载某个归档文件
app.get('/api/competitor/exports/file', (req, res) => {
  try {
    const key = String(req.query.key || '').trim();
    const rec = competitor.listExports().find(x => x.key === key);
    if (!rec) return res.status(404).json({ error: '文件不存在' });
    const full = path.join(competitor.EXPORT_DIR, rec.from + '-' + rec.to, rec.file);
    if (!full.startsWith(competitor.EXPORT_DIR)) return res.status(400).json({ error: '路径非法' });
    res.download(full, rec.file);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ============ 品牌维度 ============

// 品牌库搜索（按名字找 brandId）
app.get('/api/competitor/brand/search', async (req, res) => {
  try {
    const q = String(req.query.q || '').trim();
    if (!q) return res.json({ brands: [] });
    const ctx = await competitor.ensureCtx({ headless: true });
    res.json({ brands: await competitor.searchBrands(ctx, q, Number(req.query.n) || 10) });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 已抓取的品牌清单
app.get('/api/competitor/brand/list', (req, res) => {
  try {
    const list = competitor.loadBrands().map(b => ({
      brand: b.brand, brandId: b.brandId, logo: b.logo,
      from: b.from, to: b.to, rangeKey: b.rangeKey,
      shopTotal: b.shopTotal, shopSaved: (b.shops || []).length,
      goodsCount: b.goodsCount, goodsErr: b.goodsErr, at: b.at,
      stat: b.stat,
    }));
    res.json({ brands: list.sort((a, b) => (b.at || 0) - (a.at || 0)) });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 某品牌的 TOP 商品
app.get('/api/competitor/brand/goods', (req, res) => {
  try {
    const brand = String(req.query.brand || '').trim();
    const rangeKey = String(req.query.rangeKey || '').trim();
    const top = Math.min(Number(req.query.top) || 10, 100);
    let rows = competitor.loadBrandGoods();
    if (brand) {
      // 品牌名可能是「NIKE」「NIKE/耐克」两种写法，做前缀/包含匹配
      const k = competitor.shopNorm(brand);
      rows = rows.filter(r => {
        const bk = competitor.shopNorm(r.brandKey);
        return bk === k || bk.startsWith(k) || bk.includes(k);
      });
    }
    if (rangeKey) rows = rows.filter(r => r.rangeKey === rangeKey);
    else {
      // 默认取最近一次
      const latest = rows.reduce((a, b) => (!a || (b.at || 0) > (a.at || 0) ? b : a), null);
      if (latest) rows = rows.filter(r => r.rangeKey === latest.rangeKey && r.brandId === latest.brandId);
    }
    res.json({ rows: rows.sort((a, b) => a.rank - b.rank).slice(0, top) });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 某品牌旗下的店铺（已抓的）
app.get('/api/competitor/brand/shops', (req, res) => {
  try {
    const brand = String(req.query.brand || '').trim();
    const key = competitor.shopNorm(brand);
    const b = competitor.loadBrands().find(x => {
      const bk = competitor.shopNorm(x.brand);
      return bk === key || bk.startsWith(key) || bk.includes(key);
    });
    if (!b) return res.status(404).json({ error: '没抓过这个品牌' });
    const q = String(req.query.q || '').trim().toLowerCase();
    let shops = b.shops || [];
    if (q) shops = shops.filter(s => String(s.shop).toLowerCase().includes(q));
    res.json({ brand: b.brand, brandId: b.brandId, total: b.shopTotal, shops });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ---- 品牌清单导入：解析 → 匹配 → 批量抓取 ----
// 解析（只做文本/表格解析，不联网）
app.post('/api/competitor/brand/import/parse', (req, res) => {
  try {
    const rows = competitor.parseBrandInput(req.body || {});
    res.json({ rows, count: rows.length });
  } catch (e) {
    res.status(400).json({ error: e.message });
  }
});

// 匹配品牌库（逐个搜索，返回候选让人确认）
app.post('/api/competitor/brand/import/match', async (req, res) => {
  const items = Array.isArray((req.body || {}).items) ? req.body.items : [];
  if (!items.length) return res.status(400).json({ error: '没有要匹配的品牌' });
  try {
    const rows = await competitor.matchBrands(items, { conc: 4 });
    res.json({ rows });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 确认后批量抓取（概览 + 旗下店铺 + TOP 商品）
app.post('/api/competitor/brand/import/commit', (req, res) => {
  const body = req.body || {};
  const items = (Array.isArray(body.items) ? body.items : [])
    .filter(x => x && (x.brand || x.brandId))
    .map(x => ({ brand: String(x.brand || '').trim(), brandId: x.brandId ? String(x.brandId) : null }));
  // 同一个 brandId 只抓一次
  const seen = new Set();
  const uniq = items.filter(x => {
    const k = x.brandId || competitor.shopNorm(x.brand);
    if (seen.has(k)) return false;
    seen.add(k);
    return true;
  });
  if (!uniq.length) return res.status(400).json({ error: '没有选中品牌' });

  const job = newJob();
  res.json({ jobId: job.id, total: uniq.length });
  (async () => {
    try {
      const topN = Math.min(Number(body.topN) || 10, 100);
      const range = Array.isArray(body.ranges) ? body.ranges[0] : null;
      const from = range ? String(range.from) : (body.from ? String(body.from) : null);
      const to = range ? String(range.to) : (body.to ? String(body.to) : null);
      const month = body.month || competitor.prevMonth(1);
      logTo(job, `导入抓取 ${uniq.length} 个品牌${from ? `（${from}~${to}）` : `（${month}）`}`);
      // 先把加密狗状态说清楚：没授权时金额只有区间值，别让人抓完才发现
      try {
        const ctx = await competitor.ensureCtx({ headless: true });
        const usb = await competitor.getUsbState(ctx).catch(() => null);
        if (usb && !usb.readTrue) logTo(job, '⚠️ 加密狗未授权：本次金额可能只有区间值（如 1000w+），占比仍精确。插上 U 盘后点「连接加密狗」再抓。');
        else if (usb && usb.readTrue) logTo(job, '加密狗已授权，金额为精确值');
      } catch (e) { /* 探测失败不影响抓取 */ }
      const results = [];
      for (let i = 0; i < uniq.length; i++) {
        const it = uniq[i];
        const label = it.brand || it.brandId;
        logTo(job, `(${i + 1}/${uniq.length}) ${label} ...`);
        try {
          const r = await competitor.syncBrand({
            brand: it.brand || undefined, brandId: it.brandId || undefined,
            month, from, to, topN,
          });
          results.push({ ok: true, input: it.brand, brand: r.brand, brandId: r.brandId, shops: r.shopTotal, goods: r.goods, exact: !!r.exact });
          logTo(job, `  ✓ ${r.brand}（${r.brandId}）：旗下 ${r.shopTotal} 家店 · TOP ${r.goods}${r.goodsErr ? '（商品导出失败）' : ''}`);
        } catch (e) {
          results.push({ ok: false, input: it.brand, brandId: it.brandId, err: e.message });
          logTo(job, `  ✗ ${label} 失败：${e.message}`);
          if (/登录态失效|402/.test(e.message)) {
            logTo(job, '竞品站登录态失效，中止剩余品牌');
            break;
          }
        }
        await new Promise(r => setTimeout(r, 800));
      }
      const ok = results.filter(r => r.ok).length;
      job.status = 'done';
      job.result = { ok, fail: results.length - ok, total: uniq.length, results };
      logTo(job, `品牌导入完成：成功 ${ok}，失败 ${results.length - ok}${results.length < uniq.length ? `，未执行 ${uniq.length - results.length}` : ''}`);
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '失败: ' + e.message);
    }
  })();
});

// 抓品牌（概览 + 旗下店铺 + TOP 商品）
app.post('/api/competitor/brand/sync', (req, res) => {
  const body = req.body || {};
  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    try {
      const label = body.brand || body.brandId;
      if (!label) {
        job.status = 'error'; job.error = '请指定品牌名或 brandId';
        logTo(job, '请指定品牌名或 brandId');
        return;
      }
      const range = body.ranges && body.ranges[0];
      const from = range ? String(range.from) : null;
      const to = range ? String(range.to) : null;
      logTo(job, `开始抓取品牌「${label}」${from ? ` ${from}~${to}` : ''}`);
      const r = await competitor.syncBrand({
        brand: body.brand, brandId: body.brandId,
        month: body.month, from, to,
        topN: body.topN || 10,
        maxPages: body.maxPages || 8,
        withGoods: body.withGoods !== false,
      });
      job.status = 'done';
      job.result = r;
      logTo(job, `品牌 ${r.brand}（${r.brandId}）：旗下 ${r.shopTotal} 家店，已存 ${r.shops} 家`);
      logTo(job, `TOP 商品 ${r.goods} 条${r.goodsErr ? '（失败：' + r.goodsErr + '）' : ''}`);
      if (r.stat && !r.stat.exact) logTo(job, '注意：金额为区间值（加密狗未授权），占比是精确的');
    } catch (e) {
      job.status = 'error'; job.error = e.message;
      logTo(job, '失败: ' + e.message);
    }
  })();
});

// 批量抓所有品牌（店铺清单里出现的品牌，去重）
app.post('/api/competitor/brand/sync-all', (req, res) => {
  const body = req.body || {};
  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    try {
      const months = Array.isArray(body.months) && body.months.length
        ? body.months
        : [body.month || competitor.prevMonth(1)];
      const topN = body.topN || 10;
      // 品牌清单：显式传入 或 从店铺清单去重
      let names = Array.isArray(body.brands) ? body.brands.filter(Boolean) : [];
      if (!names.length) {
        const seen = new Set();
        competitor.loadShops().forEach(x => { if (x.brand) seen.add(x.brand); });
        names = [...seen];
      }
      if (!names.length) {
        job.status = 'error'; job.error = '没有品牌可抓';
        logTo(job, '没有品牌可抓：请先导入店铺清单或手动指定品牌');
        return;
      }

      // 先确认加密狗，不然抓到一堆区间值白费额度
      const st = await competitor.getUsbState(await competitor.ensureCtx({ headless: true })).catch(() => ({}));
      if (!st.readTrue) {
        logTo(job, '⚠ 加密狗未授权：抓出来会是区间值。请先点「连接加密狗」再重试');
        job.status = 'error';
        job.error = '加密狗未授权';
        return;
      }
      logTo(job, `开始抓 ${names.length} 个品牌 × ${months.join('、')}（共 ${names.length * months.length} 次导出）`);

      const results = [];
      for (let i = 0; i < names.length; i++) {
        for (const m of months) {
          try {
            const r = await competitor.syncBrand({ brand: names[i], month: m, topN });
            results.push({ brand: names[i], month: m, ok: true, ...r });
            logTo(job, `✓ ${names[i]} ${m} → ${r.brand}(${r.brandId}) 店 ${r.shopTotal} · TOP ${r.goods} · 精确=${r.exact}`);
          } catch (e) {
            results.push({ brand: names[i], month: m, ok: false, err: e.message });
            logTo(job, `✗ ${names[i]} ${m}：${e.message}`);
          }
        }
        if ((i + 1) % 5 === 0) logTo(job, `进度 ${i + 1}/${names.length}`);
      }
      const ok = results.filter(x => x.ok).length;
      const bad = results.length - ok;
      job.status = 'done';
      job.result = { total: results.length, ok, bad, results };
      logTo(job, `完成：成功 ${ok}/${results.length}${bad ? `，失败 ${bad}` : ''}`);
    } catch (e) {
      job.status = 'error'; job.error = e.message;
      logTo(job, '失败: ' + e.message);
    }
  })();
});

// 删除品牌
app.post('/api/competitor/brand/delete', (req, res) => {
  try {
    const brand = String((req.body || {}).brand || '').trim();
    if (!brand) return res.status(400).json({ error: '缺 brand' });
    const key = competitor.shopNorm(brand);
    competitor.saveBrands(competitor.loadBrands().filter(b => competitor.shopNorm(b.brand) !== key));
    competitor.saveBrandGoods(competitor.loadBrandGoods().filter(g => competitor.shopNorm(g.brandKey) !== key));
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 导入：解析粘贴的文本（同步，很快）
app.post('/api/competitor/import/parse-text', (req, res) => {
  try {
    const rows = competitor.parseImportInput({ text: (req.body || {}).text });
    res.json({ rows });
  } catch (e) {
    res.status(400).json({ error: e.message });
  }
});

// 导入：解析上传的 Excel / CSV（二进制直传，避开 JSON 体积上限）
app.post('/api/competitor/import/parse-file',
  express.raw({ type: '*/*', limit: '40mb' }),
  (req, res) => {
    try {
      const buf = Buffer.isBuffer(req.body) ? req.body : null;
      if (!buf || !buf.length) return res.status(400).json({ error: '没收到文件内容' });
      const name = decodeURIComponent(String(req.headers['x-file-name'] || 'upload.xlsx'));
      const rows = competitor.parseImportInput({ fileBase64: buf.toString('base64'), fileName: name });
      res.json({ rows, fileName: name, size: buf.length });
    } catch (e) {
      res.status(400).json({ error: '解析失败：' + e.message });
    }
  });

// ============ 吊牌价库（导入外部吊牌价，按货号/商品ID 匹配回填） ============

// 查看已导入的吊牌价库
app.get('/api/competitor/price/status', (req, res) => {
  try {
    const items = competitor.loadPriceList();
    const goods = competitor.loadBrandGoods();
    const m = items.length ? competitor.matchPriceList(items, goods) : null;
    res.json({
      count: items.length,
      at: items.length ? items.reduce((a, x) => Math.max(a, x.at || 0), 0) : null,
      matchAgainstGoods: m ? { total: m.total, hit: m.hit, miss: m.miss } : null,
      sample: items.slice(0, 20),
    });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// 解析吊牌价清单（粘贴文本）
app.post('/api/competitor/price/parse', (req, res) => {
  try {
    const items = competitor.parsePriceInput({ text: (req.body || {}).text });
    if (!items.length) return res.status(400).json({ error: '没解析到「货号/商品ID + 吊牌价」，请检查格式（每行：货号,吊牌价）' });
    const m = competitor.matchPriceList(items, competitor.loadBrandGoods());
    res.json({ parsed: items.length, ...m, items: items });
  } catch (e) { res.status(400).json({ error: e.message }); }
});

// 解析吊牌价清单（上传 Excel / CSV）
app.post('/api/competitor/price/parse-file',
  express.raw({ type: '*/*', limit: '40mb' }),
  (req, res) => {
    try {
      const buf = Buffer.isBuffer(req.body) ? req.body : null;
      if (!buf || !buf.length) return res.status(400).json({ error: '没收到文件内容' });
      const name = decodeURIComponent(String(req.headers['x-file-name'] || 'upload.xlsx'));
      const items = competitor.parsePriceInput({ buf });
      if (!items.length) return res.status(400).json({ error: '没解析到「货号/商品ID + 吊牌价」，请确认表头有「货号」或「商品ID」以及「吊牌价」' });
      const m = competitor.matchPriceList(items, competitor.loadBrandGoods());
      res.json({ parsed: items.length, fileName: name, ...m, items: items });
    } catch (e) { res.status(400).json({ error: '解析失败：' + e.message }); }
  });

// 提交：把吊牌价并入库（同货号/商品ID 覆盖）
app.post('/api/competitor/price/commit', (req, res) => {
  try {
    const items = Array.isArray((req.body || {}).items) ? req.body.items : [];
    if (!items.length) return res.status(400).json({ error: '没有要导入的吊牌价' });
    const map = new Map();
    for (const x of competitor.loadPriceList()) {
      const k = x.gid ? 'g:' + x.gid : 'c:' + String(x.code || '').toUpperCase();
      map.set(k, x);
    }
    const now = Date.now();
    let added = 0;
    for (const x of items) {
      const price = Number(x.price);
      if (!isFinite(price) || price <= 0) continue;
      const gid = x.gid ? String(x.gid) : null;
      const code = x.code ? String(x.code) : null;
      if (!gid && !code) continue;
      const k = gid ? 'g:' + gid : 'c:' + code.toUpperCase();
      map.set(k, { code, gid, price: Math.round(price), name: x.name || null, at: now });
      added++;
    }
    const list = [...map.values()];
    competitor.savePriceList(list);
    const m = competitor.matchPriceList(list, competitor.loadBrandGoods());
    res.json({ ok: true, added, count: list.length, ...m });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// 导入：到竞品站逐个匹配（后台任务，100 个名约 20 秒）
app.post('/api/competitor/import/match', async (req, res) => {
  const rows = Array.isArray((req.body || {}).rows) ? req.body.rows : [];
  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    try {
      if (!rows.length) {
        job.status = 'error'; job.error = '没有要匹配的店铺名';
        logTo(job, '没有要匹配的店铺名');
        return;
      }
      logTo(job, `开始到竞品站匹配 ${rows.length} 个店铺名（并发 8）...`);
      const matched = await competitor.matchImport(rows, {
        conc: 8,
        onProgress: (i, n) => logTo(job, `匹配进度 ${i}/${n}`),
      });
      const cnt = matched.reduce((a, r) => { a[r.hit] = (a[r.hit] || 0) + 1; return a; }, {});
      logTo(job, `匹配完成：已存在 ${cnt.exists || 0}、精确 ${cnt.exact || 0}、近似 ${cnt.near || 0}、待确认 ${cnt.fuzzy || 0}、搜不到 ${cnt.miss || 0}`);
      const bad = (cnt.miss || 0) + (cnt.fuzzy || 0) + (cnt.error || 0);
      if (bad) logTo(job, `有 ${bad} 个需要你手动确认或跳过`);
      job.status = 'done';
      job.result = { rows: matched, counts: cnt };
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '失败: ' + e.message);
    }
  })();
});

// 导入：确认写盘
app.post('/api/competitor/import/commit', (req, res) => {
  try {
    const rows = Array.isArray((req.body || {}).rows) ? req.body.rows : [];
    if (!rows.length) return res.status(400).json({ error: '没有要导入的行' });
    const r = competitor.commitImport(rows);
    res.json(r);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 品牌清单（用于筛选下拉与品牌管理）
app.get('/api/competitor/brands', (req, res) => {
  try {
    const shops = competitor.loadShops();
    const byBrand = {};
    shops.forEach(s => {
      const b = s.brand || '未分组';
      byBrand[b] = byBrand[b] || { brand: b, shops: 0, matched: 0 };
      byBrand[b].shops++;
      if (s.shopId) byBrand[b].matched++;
    });
    res.json({ brands: Object.values(byBrand).sort((a, b) => b.shops - a.shops) });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// 清空已抓数据
app.post('/api/competitor/clear', (req, res) => {
  try {
    const m = String((req.body && req.body.month) || '').trim();
    if (!m) { competitor.saveRows([]); return res.json({ ok: true, rows: 0 }); }
    const left = competitor.loadRows().filter(r => r.month !== m);
    competitor.saveRows(left);
    res.json({ ok: true, rows: left.length });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ================= 启动时检查各站点登录状态 =================
const LOGIN_STATE_FILE = path.join(CONFIG_DIR, 'login-state.json');
const LOGIN_CFG_FILE = path.join(CONFIG_DIR, 'login-check.json');

function loadLoginCfg() {
  try { return { auto: true, ...JSON.parse(fs.readFileSync(LOGIN_CFG_FILE, 'utf8')) }; }
  catch (e) { return { auto: true }; }
}
function saveLoginCfg(patch) {
  const c = { ...loadLoginCfg(), ...patch };
  fs.writeFileSync(LOGIN_CFG_FILE, JSON.stringify(c, null, 1), 'utf8');
  return c;
}
function loadLoginState() {
  try { return JSON.parse(fs.readFileSync(LOGIN_STATE_FILE, 'utf8')); } catch (e) { return null; }
}
function saveLoginState(st) {
  try { fs.writeFileSync(LOGIN_STATE_FILE, JSON.stringify(st, null, 1), 'utf8'); } catch (e) {}
}

let loginActive = null;   // { startedAt, total, done, current }
let loginResults = null;  // { compass:{key:res}, competitor:{...}, ts }

/** 给某个会话记一次登录态（登录成功后立刻标记为可用，不用等下次全量检查） */
function setLoginResult(key, res) {
  const cur = loadLoginState() || { ts: Date.now(), results: { compass: {}, competitor: null } };
  cur.results = cur.results || { compass: {}, competitor: null };
  cur.results.compass = cur.results.compass || {};
  cur.results.compass[key] = { ...(cur.results.compass[key] || {}), ...res, at: Date.now() };
  cur.ts = Date.now();
  saveLoginState(cur);
  loginResults = cur.results;
}

/**
 * 逐个探测：罗盘各会话 + 竞品站
 *
 * 串行跑（并发开多个无头浏览器会把 CPU 吃满，反而容易误判成登录失效），
 * 单个会话约 8~15 秒，6 个会话 1 分钟左右，全程后台跑，不挡界面。
 */
async function runLoginCheck(opts = {}) {
  if (loginActive) return { error: '正在检查中' };
  // 停用的会话不参与自动探测：仍会开无头浏览器，等于白挨一次风控
  const all = workerStatus().filter(w => w.hasProfile && !w.disabled);
  const keys = (Array.isArray(opts.keys) && opts.keys.length)
    ? opts.keys
    : all.map(w => w.key);
  if (!keys.length && !opts.includeCompetitor) return { error: '还没有登录过任何会话' };

  loginActive = { startedAt: Date.now(), total: keys.length + 1, done: 0, current: '' };
  // 只检查某个会话时，别把其他会话上次的结果清空
  const prev = loadLoginState();
  const out = {
    compass: { ...((prev && prev.results && prev.results.compass) || {}) },
    competitor: (prev && prev.results && prev.results.competitor) || null,
  };
  const auto = !!opts.auto;     // 启动时自动检查：保守，不拿无头浏览器的偶发滑块当结论
  const force = !!opts.force;   // 用户点「重新检查 / 立即检查」：强制重探所有启用会话

  (async () => {
    for (const key of keys) {
      const lastState = out.compass[key];
      if (auto && lastState && !force) {
        const stt = lastState.state;
        // probeCompass 旧结果可能没有 at：回退用状态文件 ts（上次写入时间），避免当成 1970 年而每次重探
        const ref = loadLoginState();
        const refTs = Number(lastState.at || (ref && ref.ts) || 0);
        // 会话已 ok 且 24 小时内确认过：自动检查不再重复开无头浏览器（避免无头指纹被误判成滑块）
        if (stt === 'ok' && refTs && Date.now() - refTs < 24 * 3600 * 1000) {
          loginActive.done++; continue;
        }
        // 「需验证」状态：10 分钟内不重复自动开无头复探，避免越探越频繁；
        // 超过 10 分钟允许复验一次（可能是之前误判/早已恢复，实际进去并不需要验证）
        if (stt === 'captcha' && refTs && Date.now() - refTs < 10 * 60 * 1000) {
          loginActive.done++; continue;
        }
      }
      loginActive.current = '罗盘 · ' + key;
      const r = await require('./lib/loginCheck').probeCompass(key);
      if (r && !r.at) r.at = Date.now();   // 记下检测时间，后续自动检查的节流/aging 都靠它
      // 自动检查时：原本 ok 的会话被无头浏览器偶发弹滑块/报错，不直接改成「需验证」；
      // 真正被滑块拦住会在抓取任务里经 noteCaptcha 记上，避免「实际进去不用验证却每次弹红条」。
      if (auto && !force && lastState && lastState.state === 'ok'
          && r && ['captcha', 'error', 'busy', 'unknown'].includes(r.state)) {
        console.log('[登录检查] 自动探测忽略不确定结果：' + key + ' -> ' + r.state + '（保留已登录）');
        loginActive.done++;
        continue;
      }
      out.compass[key] = r;
      loginActive.done++;
      loginResults = out;
      const st = loadLoginState() || {};
      st.ts = Date.now();
      st.results = out;
      saveLoginState(st);
    }

    loginActive.current = '竞品站';
    // 尊重「主动让出」：用户点了退出登录把共享账号让给别人后，自动探测不能再开浏览器
    // 把它改回「已登录」——那会重新占住账号，正是用户要避免的。只有主动登录/抓取才更新状态。
    if (out.competitor && out.competitor.state === 'released') {
      loginActive.done++;   // 保留 released，不开浏览器探测
    } else {
      try {
        const st = await competitor.status({ probe: true });
        out.competitor = {
          ok: !!st.loggedIn,
          state: st.loggedIn ? 'ok' : 'expired',
          account: st.account || null,
          readTrue: st.readTrue === undefined ? null : st.readTrue,
          hasKey: st.hasKey === undefined ? null : st.hasKey,
          reason: st.err || (st.loggedIn ? '登录态可用' : '未登录或登录态失效'),
          at: Date.now(),
        };
      } catch (e) {
        out.competitor = { ok: false, state: 'error', reason: e.message, at: Date.now() };
      }
      loginActive.done++;
    }

    const st = loadLoginState() || {};
    st.ts = Date.now();
    st.results = out;
    saveLoginState(st);
    loginResults = out;
    loginActive = null;
  })().catch(e => {
    loginActive = null;
    console.log('[登录检查] 失败：' + e.message);
  });

  return { started: true, total: keys.length + 1, keys };
}

app.get('/api/logins', (req, res) => {
  const st = loadLoginState() || {};
  const workers = workerStatus().map(w => ({
    key: w.key, label: w.label, browser: w.browser, hasProfile: w.hasProfile,
    primary: w.primary, disabled: w.disabled,
    loginOk: w.loginOk, loginReason: w.loginReason, loginAt: w.loginAt,
  }));
  res.json({
    auto: loadLoginCfg().auto,
    checking: !!loginActive,
    progress: loginActive,
    ts: st.ts || null,
    results: st.results || null,
    workers,
  });
});

app.post('/api/logins/check', (req, res) => {
  const body = req.body || {};
  const keys = Array.isArray(body.keys) ? body.keys : null;
  // 用户主动点检查：force 默认 true（真正重新探测，包括之前标成「需验证」的会话）；
  // 只有显式传 force:false 才按自动模式的保守规则处理
  const force = body.force !== false;
  runLoginCheck({ keys, includeCompetitor: true, force }).then(r => res.json(r)).catch(e => res.status(500).json({ error: e.message }));
});

app.post('/api/logins/config', (req, res) => {
  const auto = !!(req.body || {}).auto;
  res.json(saveLoginCfg({ auto }));
});

// 启动后延迟检查：等定时任务先决定跑不跑，避免两边抢 profile
let loginStartTries = 0;
function scheduleStartupLoginCheck() {
  if (process.env.LOGIN_AUTO === '0') return;   // 调试/多开时用：跳过启动自动探测
  setTimeout(async () => {
    if (!loadLoginCfg().auto) return;
    // 频率限制：上次检查全绿且不到 2 小时，就别再开一遍浏览器。
    // 每次启动都开 6 个无头窗口，很容易被罗盘风控弹滑块（实测踩过）
    const st = loadLoginState();
    if (st && st.ts && (Date.now() - st.ts) < 2 * 3600 * 1000) {
      // 只有「真的被踢回登录页(expired)」或竞品站异常未登录才急着复探；
      // 「需验证(captcha)」不算（无头复探会越探越勤）；竞品「已让出(released)」是用户主动操作，也不算异常。
      const c = (st.results && st.results.compass) || {};
      const comp = st.results && st.results.competitor;
      const compFine = !comp || comp.ok === true || comp.state === 'released';
      const expired = Object.values(c).some(r => r && r.state === 'expired') || !compFine;
      if (!expired) return;
    }
    if (schedActive) {   // 定时刷新正在跑，等它结束
      if (++loginStartTries <= 30) scheduleStartupLoginCheck();
      return;
    }
    await runLoginCheck({ includeCompetitor: true, auto: true });
  }, 18000);
}
scheduleStartupLoginCheck();

// ================= 关窗即退出 =================
// 页面打开时挂一条 SSE 长连接；窗口/标签关掉 → 连接断 → 没有页面了就把服务一起收掉，
// 不留一个 node 在后台继续跑定时任务 / 启动登录探测（那些都会碰罗盘，是风控来源之一）。
//
// 判定用「长连接断开」而不是心跳：后台标签页里定时器会被 Chrome 降频到 1 分钟一次，
// 用心跳容易把「窗口还在、只是最小化了」误判成已关闭。
// 可在界面里关掉（config/app.json 的 exitOnClose），启动时加 AUTO_EXIT=0 也能关。
const { loadAppCfg, saveAppCfg } = require('./lib/appCfg');
app.get('/api/app/config', (req, res) => res.json(loadAppCfg()));
app.post('/api/app/config', (req, res) => {
  const b = req.body || {};
  const patch = {};
  if (b.exitOnClose !== undefined) patch.exitOnClose = !!b.exitOnClose;
  if (b.headedFetch !== undefined) patch.headedFetch = !!b.headedFetch;
  if (b.keepRawFiles !== undefined) patch.keepRawFiles = !!b.keepRawFiles;
  if (b.captchaWaitMin !== undefined) {
    const n = Number(b.captchaWaitMin);
    patch.captchaWaitMin = Number.isFinite(n) ? Math.max(0, Math.min(30, Math.round(n))) : 5;
  }
  if (b.updateUrl !== undefined) patch.updateUrl = String(b.updateUrl || '').trim().slice(0, 600);
  res.json(saveAppCfg(patch));
});

// ================= 使用说明（应用内打开） =================
app.get('/api/help', (req, res) => {
  try {
    const f = path.join(ROOT, '使用说明.md');
    res.json({ ok: true, content: fs.readFileSync(f, 'utf8') });
  } catch (e) {
    res.json({ ok: false, error: e.message });
  }
});

// ================= 在线更新 =================
const updater = require('./lib/updater');
let updJob = null;   // {running, step, percent, message, error, done, locked, cancelled, latest, startedAt}
let updLast = null;  // 最近一次完成的更新结果（供页面刷新后查看）
app.get('/api/app/version', (req, res) => {
  res.json({ version: updater.currentVersion(), updateUrl: loadAppCfg().updateUrl });
});
app.get('/api/app/update/check', async (req, res) => {
  try {
    res.json(await updater.check(loadAppCfg().updateUrl));
  } catch (e) {
    res.json({ ok: false, current: updater.currentVersion(), error: e.message });
  }
});
app.get('/api/app/update/progress', (req, res) => {
  res.json(updJob || { running: false, step: 'idle', percent: 0 });
});
app.post('/api/app/update/cancel', (req, res) => {
  if (!updJob || !updJob.running) return res.json({ ok: true });
  if (updJob.locked) return res.json({ ok: false, error: '正在替换程序，无法取消' });
  updJob.cancelled = true;
  res.json({ ok: true });
});
app.post('/api/app/update/apply', (req, res) => {
  if (updJob && updJob.running) return res.status(409).json({ ok: false, error: '更新正在进行中' });
  updJob = {
    running: true, step: 'check', percent: 0, message: '正在连接更新服务…',
    error: '', done: false, locked: false, cancelled: false, startedAt: Date.now(),
  };
  res.json({ ok: true, started: true });
  updater.applyFrom(loadAppCfg().updateUrl, {
    onProgress: (p) => {
      if (!updJob) return;
      updJob.step = p.step;
      updJob.percent = p.percent;
      updJob.message = p.message || updJob.message;
      if (p.step === 'replace') updJob.locked = true;
    },
    shouldCancel: () => !!(updJob && updJob.cancelled),
  }).then((r) => {
    if (r.ok && r.alreadyLatest) {
      updJob = { running: false, step: 'latest', percent: 100, message: '已是最新版本', done: true, version: r.version };
      return;
    }
    const isElectron = !!process.versions.electron;
    updJob = {
      running: true, step: 'restart', percent: 100, message: isElectron ? '更新完成，正在启动新版…' : '更新完成，请关闭并重新打开软件',
      done: true, locked: true, latest: r.latest, updated: r.updated, needRestart: isElectron,
    };
    updLast = { version: r.latest, at: Date.now() };
    if (isElectron) {
      // 运行在 Electron 主进程里：更新完自动重启软件
      setTimeout(() => {
        try { require('electron').app.relaunch(); require('electron').app.exit(0); } catch (e) {}
      }, 1800);
    }
  }).catch((e) => {
    const msg = e && e.message ? e.message : String(e);
    const cancelled = msg === '已取消更新' || (updJob && updJob.cancelled);
    updJob = { running: false, step: cancelled ? 'cancelled' : 'error', percent: 0,
      error: cancelled ? '' : msg, message: cancelled ? '已取消更新' : ('更新失败：' + msg), done: false };
  });
});

let uiStreams = 0;
let uiSeenOnce = false;    // 有过页面才算数：纯命令行/无界面启动不该被自动收掉
let uiEmptySince = 0;      // 最后一条连接断开的时间
/**
 * 正在进行的导出请求数。「导出」是同步阻塞的大计算（生成 xlsx 几秒~几十秒），
 * 这期间 SSE 的 ping 发不出去；万一页面那边连接被判掉，exitOnClose 会把进程收走，
 * 用户看到的就是「点导出 → 程序退出」外加一份没写完的文件。导出期间一律不退出。
 */
let downloadsActive = 0;
app.use((req, res, next) => {
  if (/export|download/i.test(req.path)) {
    downloadsActive++;
    let done = false;
    const dec = () => { if (!done) { done = true; downloadsActive = Math.max(0, downloadsActive - 1); } };
    res.on('finish', dec);
    res.on('close', dec);
  }
  next();
});

app.get('/api/ui-stream', (req, res) => {
  res.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-cache, no-transform',
    Connection: 'keep-alive',
    'X-Accel-Buffering': 'no',
  });
  res.write(': ok\n\n');
  uiStreams++;
  uiSeenOnce = true;
  uiEmptySince = 0;
  const ping = setInterval(() => { try { res.write(': ping\n\n'); } catch (e) {} }, 25000);
  // close 与 aborted 可能对同一条连接各触发一次，减两次会把计数打成 0，
  // 于是「关掉一个标签页 / 自动化验证页面」会把还开着的窗口当成没关，服务跟着退出。
  let finished = false;
  const done = () => {
    if (finished) return;
    finished = true;
    clearInterval(ping);
    uiStreams = Math.max(0, uiStreams - 1);
    if (!uiStreams) uiEmptySince = Date.now();
  };
  req.on('close', done);
  req.on('aborted', done);
});

function runningJobCount() {
  let n = 0;
  for (const j of jobs.values()) if (j && j.status === 'running') n++;
  return n;
}

let uiExitLogged = false;
setInterval(() => {
  if (String(process.env.AUTO_EXIT || '') === '0') return;
  if (!loadAppCfg().exitOnClose) return;                            // 界面里关掉了这项
  if (!uiSeenOnce || uiStreams > 0 || !uiEmptySince) return;
  if (Date.now() - uiEmptySince < 8000) return;   // 刷新页面会短暂断开，给个宽限
  if (typeof schedActive !== 'undefined' && schedActive) return;   // 定时任务在跑
  if (runningJobCount()) return;                                   // 手动任务在跑，等它跑完
  if (downloadsActive > 0) return;                                 // 导出还在写文件，别把进程收掉
  if (!uiExitLogged) {
    uiExitLogged = true;
    console.log('\n  页面窗口已关闭，服务随之退出（不希望这样：启动时设 AUTO_EXIT=0）');
  }
  try { require('child_process').exec('taskkill /F /PID ' + process.pid); } catch (e) {}
  process.exit(0);
}, 4000);

// 监听所有网卡，局域网内其他设备也能访问（想只本机访问可设环境变量 HOST=127.0.0.1）
const HOST = process.env.HOST || '0.0.0.0';
// ================= 数据留存（按区间打包到 data/留存/）=================
const archiveLib = require('./lib/archiveSnapshot');
const zlib = require('zlib');
const ARCHIVE_DIR = path.join(ROOT, 'data', archiveLib.ARCHIVE_DIRNAME);

// 在线查看的解压缓存：只留最近 4 张表，避免几万行的大表常驻把内存吃满
const _arViewCache = new Map();
function loadArchiveView(id, key) {
  const ck = id + '/' + key;
  const hit = _arViewCache.get(ck);
  if (hit) return hit.sheets;
  const f = path.join(ARCHIVE_DIR, 'view', path.basename(id), path.basename(key) + '.json.gz');
  if (!fs.existsSync(f)) return null;
  let sheets;
  try { sheets = JSON.parse(zlib.gunzipSync(fs.readFileSync(f))); }
  catch (e) { return null; }
  // 原始下钻数组是按抓取顺序存的，网页里按日期排一遍更好读（ZIP 内 Excel 保持原序不动）
  for (const s of sheets) {
    if (!Array.isArray(s.rows) || !Array.isArray(s.cols)) continue;
    const k = s.cols.includes('日期') ? '日期' : (s.cols.includes('月份') ? '月份' : '');
    if (k) s.rows.sort((a, b) => String(a[k] || '').localeCompare(String(b[k] || '')));
  }
  _arViewCache.set(ck, { sheets, at: Date.now() });
  while (_arViewCache.size > 3) {
    let oldest = Infinity, drop = null;
    for (const [k, v] of _arViewCache) if (v.at < oldest) { oldest = v.at; drop = k; }
    _arViewCache.delete(drop);
  }
  return sheets;
}

app.get('/api/archive/list', (req, res) => {
  const items = archiveLib.readIndex(ARCHIVE_DIR)
    .map(x => ({ ...x, exists: fs.existsSync(path.join(ARCHIVE_DIR, path.basename(x.file || ''))) }))
    .sort((a, b) => String(b.createdAt || '').localeCompare(String(a.createdAt || '')));
  res.json({ items, dir: ARCHIVE_DIR });
});

/**
 * 独立报表（搜索概况 / 商品卡）在区间内的抓取覆盖情况。
 * 前端「生成留存」点下去先查这里：有缺口就把「补抓 → 生成」串成一步，
 * 避免用户点两次、也避免拿到只含渠道拆分的半成品留存。
 */
app.get('/api/archive/insight-coverage', (req, res) => {
  const start = String(req.query.start || '');
  const end = String(req.query.end || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start) || !/^\d{4}-\d{2}-\d{2}$/.test(end) || start > end)
    return res.status(400).json({ error: '日期区间无效' });
  const days = eachDate(start, end);
  const shops = (loadCfg().shops || []).map(s => s.name);
  const KINDS = [{ kind: 'search', label: '搜索概况' }, { kind: 'merchant', label: '商品卡' }];
  const out = {};
  for (const { kind, label } of KINDS) {
    let have = 0, total = 0;
    const missing = [];
    for (const n of shops) {
      let set = [];
      try { set = listDates(n, kind); } catch (e) { set = []; }
      const has = new Set(set);
      for (const d of days) {
        total++;
        if (has.has(d)) have++;
        else missing.push({ shop: n, date: d });
      }
    }
    out[kind] = {
      label, total, have, missing: missing.length,
      // 缺的日期按店归并，前端用来估时与展示
      byShop: shops.map(n => ({ shop: n, missing: missing.filter(m => m.shop === n).map(m => m.date) }))
        .filter(x => x.missing.length),
    };
  }
  res.json({ start, end, days: days.length, shops: shops.length, kinds: out });
});

// 抖音商城活动日历（用户提供的参考数据，单独留存，不写进定稿 ZIP）
const PROMO_FILE = path.join(ARCHIVE_DIR, '活动日历.json');
function readPromotions() {
  try { return JSON.parse(fs.readFileSync(PROMO_FILE, 'utf8')); }
  catch (e) { return { title: '抖音商城活动名称及时间', items: [] }; }
}
app.get('/api/archive/promotions', (req, res) => {
  const j = readPromotions();
  // 给每个活动标上「本地库里这段日期有几天成交数据」，前端据此决定能不能生成留存。
  // 只读 core 索引（每家 <3MB），不碰 100MB+ 主文件，点击成本可忽略。
  try {
    const daySet = new Set();
    for (const s of (loadCfg().shops || [])) {
      const f = cacheFile(s.name);
      if (!f || !fs.existsSync(f)) continue;
      const core = readCore(s.name, f);
      for (const d of Object.keys((core && core.daily) || {})) daySet.add(d);
    }
    const days = [...daySet].sort();
    j.dataRange = days.length ? [days[0], days[days.length - 1]] : null;
    for (const x of (j.items || [])) x.coverDays = days.filter(d => d >= x.start && d <= x.end).length;
  } catch (e) { /* 只影响提示文案，读失败照常返回活动列表 */ }
  res.json(j);
});
app.get('/api/archive/promotions/export', (req, res) => {
  const j = readPromotions();
  const aoa = [['时间（原表）', '活动名称', '开始日期', '结束日期', '原文区间', '说明']];
  for (const x of j.items || []) aoa.push([
    (x.months || []).join('、'), x.name, x.start, x.end, x.raw, j.note || '',
  ]);
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 22 }, { wch: 34 }, { wch: 13 }, { wch: 13 }, { wch: 18 }, { wch: 60 }];
  XLSX.utils.book_append_sheet(wb, ws, '活动日历');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Disposition', "attachment; filename*=UTF-8''" + encodeURIComponent('抖音商城活动日历.xlsx'));
  res.type('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet').send(buf);
});

// 「概览」快照：生成留存时把已在内存里的汇总行顺手压了一份，打开留存秒开
const _arOverviewCache = new Map();
function loadArchiveOverview(id) {
  const hit = _arOverviewCache.get(id);
  if (hit) return hit;
  const f = path.join(ARCHIVE_DIR, 'view', path.basename(id), 'overview.json.gz');
  if (!fs.existsSync(f)) return null;
  let o;
  try { o = JSON.parse(zlib.gunzipSync(fs.readFileSync(f))); }
  catch (e) { return null; }
  const byDate = (a, b) => String(a['日期'] || '').localeCompare(String(b['日期'] || ''));
  for (const k of ['sales', 'carrier', 'search', 'mall', 'account']) if (Array.isArray(o[k])) o[k].sort(byDate);
  for (const k of ['pay', 'rt']) if (o.refund && Array.isArray(o.refund[k])) o.refund[k].sort(byDate);
  for (const k of ['product', 'live']) if (o.extra && Array.isArray(o.extra[k])) o.extra[k].sort(byDate);
  _arOverviewCache.set(id, o);
  while (_arOverviewCache.size > 3) _arOverviewCache.delete(_arOverviewCache.keys().next().value);
  return o;
}

app.get('/api/archive/overview', (req, res) => {
  const id = String(req.query.id || '');
  const shop = String(req.query.shop || '');
  const it = archiveLib.readIndex(ARCHIVE_DIR).find(x => x.id === id);
  if (!it) return res.status(404).json({ error: '留存记录不存在' });
  const o = loadArchiveOverview(id);
  if (!o) return res.status(404).json({ error: '这份留存没有概览数据，请点「生成留存」重新生成一次' });
  const pick = arr => (shop && shop !== '全部店铺')
    ? (arr || []).filter(r => r['店铺'] === shop) : (arr || []);
  res.json({
    id, start: it.start, end: it.end, shop: shop || '全部店铺',
    title: it.title || '', note: it.note || '',
    shopNames: it.shopNames || [], dateList: it.dateList || [], tables: it.tables || [],
    sales: pick(o.sales), carrier: pick(o.carrier),
    search: pick(o.search), mall: pick(o.mall), account: pick(o.account),
    refund: { pay: pick(o.refund && o.refund.pay), rt: pick(o.refund && o.refund.rt) },
    extra: { product: pick(o.extra && o.extra.product), live: pick(o.extra && o.extra.live) },
  });
});

// 归档定稿开关：定稿后同区间不会被重新生成覆盖
app.post('/api/archive/freeze', (req, res) => {
  const id = String((req.body || {}).id || '');
  const on = !!(req.body || {}).frozen;
  const items = archiveLib.readIndex(ARCHIVE_DIR);
  const it = items.find(x => x.id === id);
  if (!it) return res.status(404).json({ error: '留存记录不存在' });
  it.frozen = on;
  it.frozenAt = on ? new Date().toISOString() : null;
  if (on) it.archiveNote = '定稿归档：只含罗盘数据，不再改写';
  else delete it.archiveNote;
  archiveLib.writeIndex(ARCHIVE_DIR, items);
  res.json({ ok: true, frozen: on });
});

// 给留存起名字 / 写备注，方便以后一眼找到
app.post('/api/archive/rename', (req, res) => {
  const id = String((req.body || {}).id || '');
  const title = String((req.body || {}).title || '').trim().slice(0, 60);
  const note = String((req.body || {}).note || '').trim().slice(0, 300);
  if (!title) return res.status(400).json({ error: '名称不能为空' });
  const items = archiveLib.readIndex(ARCHIVE_DIR);
  const it = items.find(x => x.id === id);
  if (!it) return res.status(404).json({ error: '留存记录不存在' });
  it.title = title; it.note = note; it.renamedAt = new Date().toISOString();
  archiveLib.writeIndex(ARCHIVE_DIR, items);
  res.json({ ok: true, title, note });
});

// 网页里直接翻留存表：读的是生成留存时落下的 gzip 快照，不是当前实时库
app.get('/api/archive/table', (req, res) => {
  const id = String(req.query.id || '');
  const key = String(req.query.table || '');
  const it = archiveLib.readIndex(ARCHIVE_DIR).find(x => x.id === id);
  if (!it) return res.status(404).json({ error: '留存记录不存在' });
  const t = (it.tables || []).find(x => x.key === key);
  if (!t) return res.status(404).json({ error: '这份留存没有在线查看数据，请点「生成留存」重新生成一次' });
  const sheets = loadArchiveView(id, key);
  if (!sheets || !sheets.length) return res.status(404).json({ error: '查看数据已丢失，请重新生成这份留存' });

  const want = String(req.query.sheet || '');
  const sh = sheets.find(s => s.name === want) || sheets[0];
  let rows = sh.rows || [];
  const q = String(req.query.q || '').trim().toLowerCase();
  const shop = String(req.query.shop || '').trim();
  const date = String(req.query.date || '').trim();
  const from = String(req.query.from || '').trim();
  const to = String(req.query.to || '').trim();
  if (q || shop || date || from || to) {
    rows = rows.filter(r => {
      if (shop && String(r['店铺'] || '') !== shop) return false;
      if (date && String(r['日期'] || '') !== date && String(r['月份'] || '') !== date) return false;
      if (from || to) {
        // 明细行是 YYYY-MM-DD，退款整月明细是 YYYY-MM；按该行自身的粒度截断比较
        const key = String(r['日期'] || r['月份'] || '');
        if (key) {
          if (from && key < from.slice(0, key.length)) return false;
          if (to && key > to.slice(0, key.length)) return false;
        }
      }
      if (q) {
        for (const v of Object.values(r)) {
          if (v !== null && v !== undefined && String(v).toLowerCase().includes(q)) return true;
        }
        return false;
      }
      return true;
    });
  }
  const page = Math.max(1, Number(req.query.page) || 1);
  const size = Math.min(200, Math.max(5, Number(req.query.size) || 50));
  res.json({
    table: t, sheet: sh.name, cols: sh.cols,
    sheets: sheets.map(s => ({ name: s.name, rows: (s.rows || []).length, cols: (s.cols || []).length })),
    total: rows.length, page, size,
    rows: rows.slice((page - 1) * size, page * size),
  });
});

app.post('/api/archive/generate', (req, res) => {
  const { start, end } = req.body || {};
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start || '') || !/^\d{4}-\d{2}-\d{2}$/.test(end || '') || start > end)
    return res.status(400).json({ error: '日期区间无效' });
  const days = Math.round((Date.parse(end) - Date.parse(start)) / 86400000) + 1;
  if (days > 400) return res.status(400).json({ error: '一次最多留存 400 天' });
  // 定稿归档的数据不再改动：同区间重新生成会覆盖 ZIP，必须先解除归档
  const locked = archiveLib.readIndex(ARCHIVE_DIR).find(x => x.start === start && x.end === end && x.frozen);
  if (locked) return res.status(409).json({
    error: `区间 ${start} ~ ${end} 已归档定稿，ZIP 不会再被覆盖。如需重做，请先在留存卡片上点「解除归档」。`,
  });
  const cfg = loadCfg();
  const shops = (cfg.shops || []).map(s => s.name);
  if (!shops.length) return res.status(400).json({ error: '未配置店铺' });
  // 生成要读几百 MB 缓存并压 ZIP，和抓取同时跑会互相拖慢，也可能读到写了一半的缓存
  const guard = beginHeavy(`生成留存 ${start}~${end}`);
  if (!guard.ok) return res.status(409).json({ error: guard.reason });

  const job = newJob();
  res.json({ jobId: job.id });
  (async () => {
    try {
      logTo(job, `开始生成留存：${start} ~ ${end}（${shops.length} 家店）`);
      fs.mkdirSync(ARCHIVE_DIR, { recursive: true });
      const rec = archiveLib.buildArchive({
        root: ROOT, start, end, shops, outDir: ARCHIVE_DIR,
        log: m => logTo(job, m),
      });
      // 文件名按区间固定，重新生成会覆盖 ZIP，索引也按区间去重
      const old = archiveLib.readIndex(ARCHIVE_DIR).find(x => x.start === rec.start && x.end === rec.end);
      // 同区间重新生成会换 id，用户起的名字和备注要带过去
      if (old) { rec.title = old.title || ''; rec.note = old.note || ''; }
      const items = [...archiveLib.readIndex(ARCHIVE_DIR).filter(x => !(x.start === rec.start && x.end === rec.end)), rec];
      archiveLib.writeIndex(ARCHIVE_DIR, items);
      if (old) { _arOverviewCache.delete(old.id); for (const k of [..._arViewCache.keys()]) if (k.startsWith(old.id + '/')) _arViewCache.delete(k); }
      // 同区间重生成会换 id，清掉上一版遗留的在线查看快照
      try {
        const keep = new Set(items.map(x => x.id));
        for (const d of fs.readdirSync(path.join(ARCHIVE_DIR, 'view')))
          if (!keep.has(d)) fs.rmSync(path.join(ARCHIVE_DIR, 'view', d), { recursive: true, force: true });
      } catch (e) {}
      job.status = 'done';
      job.result = rec;
      logTo(job, `留存完成：${rec.file}（${(rec.bytes / 1048576).toFixed(1)} MB）`);
    } catch (e) {
      job.status = 'error';
      job.error = e.message;
      logTo(job, '留存失败：' + (e.stack || e.message));
    } finally {
      endHeavy();
    }
  })();
});

app.get('/api/archive/download', (req, res) => {
  const items = archiveLib.readIndex(ARCHIVE_DIR);
  const it = items.find(x => x.id === String(req.query.id || '') || x.file === String(req.query.file || ''));
  if (!it) return res.status(404).json({ error: '留存记录不存在' });
  const f = path.join(ARCHIVE_DIR, path.basename(it.file || ''));
  if (!fs.existsSync(f)) return res.status(404).json({ error: '留存文件已不存在，请重新生成' });
  res.download(f, it.file);
});

app.post('/api/archive/delete', (req, res) => {
  const id = String((req.body || {}).id || '');
  const items = archiveLib.readIndex(ARCHIVE_DIR);
  const it = items.find(x => x.id === id);
  if (!it) return res.status(404).json({ error: '留存记录不存在' });
  const f = path.join(ARCHIVE_DIR, path.basename(it.file || ''));
  try { if (fs.existsSync(f)) fs.unlinkSync(f); }
  catch (e) { return res.status(500).json({ error: '删除失败：' + e.message }); }
  archiveLib.writeIndex(ARCHIVE_DIR, items.filter(x => x.id !== id));
  try { fs.rmSync(path.join(ARCHIVE_DIR, 'view', path.basename(id)), { recursive: true, force: true }); } catch (e) {}
  for (const k of [..._arViewCache.keys()]) if (k.startsWith(id + '/')) _arViewCache.delete(k);
  res.json({ ok: true });
});

// ==================== 飞瓜（第三方参考数据） ====================
// 定位：飞瓜只做参考，成交/退款仍以罗盘为准。这里只读写 data/feigua 下的快照，
// 不碰罗盘任何数据；飞瓜挂了也不影响罗盘抓取。

app.get('/api/feigua/status', (req, res) => {
  let rooms = 0, latest = null;
  try {
    // 摘要索引里已经带 fetchedAt，不用为了一个计数去读 300MB 快照
    const idx = feigua.listRooms({});
    rooms = idx.length;
    if (rooms) latest = idx.reduce((a, b) => ((a.fetchedAt || '') > (b.fetchedAt || '') ? a : b)).fetchedAt || null;
  } catch (e) {}
  res.json({ configured: feigua.isConfigured(), rooms, latestFetchedAt: latest });
});

app.get('/api/feigua/accounts', async (req, res) => {
  if (!feigua.isConfigured()) return res.status(400).json({ error: '未配置飞瓜：缺少 config/feigua.json' });
  try {
    const list = await feigua.getAccounts(req.query.force === '1');
    res.json({
      accounts: (list || []).map((a) => ({
        uid: String(a.uid), nickname: a.nickname || String(a.uid),
        fanCount: a.fan_count || 0, avatar: a.avatar || ''
      }))
    });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/feigua/rooms', (req, res) => {
  const { start, end } = req.query;
  const uids = req.query.uids ? String(req.query.uids).split(',').filter(Boolean) : [];
  try {
    const rooms = feigua.listRooms({ start, end, uids });
    const sum = { gmv: 0, payOrderNum: 0, watchUv: 0, showUv: 0, cost: 0, adGmv: 0, incrFans: 0, duration: 0, productCnt: 0 };
    for (const r of rooms) {
      sum.gmv += r.gmv || 0; sum.payOrderNum += r.payOrderNum || 0;
      sum.watchUv += r.watchUv || 0; sum.showUv += r.showUv || 0;
      sum.cost += r.cost || 0; sum.adGmv += r.adGmv || 0;
      sum.incrFans += r.incrFans || 0; sum.duration += r.duration || 0;
      sum.productCnt += r.productCnt || 0;
    }
    sum.roi = sum.cost > 0 ? sum.gmv / sum.cost : null;
    res.json({ rooms, sum });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/feigua/room/:roomId', (req, res) => {
  const r = feigua.readRoom(String(req.params.roomId));
  if (!r) return res.status(404).json({ error: '没有这一场的快照' });
  res.json(r);
});

// 飞瓜同步进度（内存对象，只给前端进度弹窗用）。
// 同步是「一个店铺一个请求、店铺之间串行」，所以一个全局对象就够，前端知道自己抓到第几个店。
let fgProgress = null;

app.get('/api/feigua/progress', (req, res) => {
  if (!fgProgress) return res.json({ running: false });
  res.json(Object.assign({}, fgProgress, { logs: fgProgress.logs.slice(-150) }));
});

// 按「一个店铺一段区间」抓，前端串行调用：单次 5~10 秒，不会撑到浏览器超时
app.post('/api/feigua/fetch', async (req, res) => {
  if (!feigua.isConfigured()) return res.status(400).json({ error: '未配置飞瓜：缺少 config/feigua.json' });
  const { uid, shopName, start, end, force } = req.body || {};
  if (!uid || !start || !end) return res.status(400).json({ error: '缺少 uid / start / end' });
  const logs = [];
  // 每开一个店铺就重置一次进度，进度弹窗据此显示这个店的场次进度
  fgProgress = {
    running: true, shop: shopName || String(uid), found: 0, total: 0, done: 0,
    ok: 0, skip: 0, fail: 0, stage: '正在读取开播记录…', logs: [],
    startedAt: Date.now(), endedAt: null, error: null
  };
  const push = (m) => {
    logs.push(m);
    if (!fgProgress) return;
    fgProgress.logs.push(m);
    if (fgProgress.logs.length > 400) fgProgress.logs.shift();
    fgProgress.stage = m;
  };
  try {
    const r = await feigua.fetchAccount(String(uid), shopName || '', String(start), String(end), {
      force: !!force,
      onFound: (found, total) => {
        if (!fgProgress) return;
        fgProgress.found = found; fgProgress.total = total;
        fgProgress.stage = `共 ${total} 场待处理`;
      },
      // 每处理完一场就累加，弹窗里的「新抓成功/缓存跳过/失败」才是实时跳动的
      onRoom: (o) => {
        if (!fgProgress) return;
        fgProgress.done = o.idx;
        if (o.skipped) fgProgress.skip = (fgProgress.skip || 0) + 1;
        else if (o.ok) fgProgress.ok = (fgProgress.ok || 0) + 1;
        else if (o.failed) fgProgress.fail = (fgProgress.fail || 0) + 1;
      }
    }, (m) => {
      push(m);
      console.log('[飞瓜] ' + m);
    });
    if (fgProgress){
      fgProgress.running = false; fgProgress.endedAt = Date.now();
      fgProgress.ok = r.fetched; fgProgress.skip = r.skipped; fgProgress.fail = r.failed;
      fgProgress.stage = '完成';
    }
    res.json(Object.assign({ ok: true }, r, { logs }));
  } catch (e) {
    if (fgProgress){
      fgProgress.running = false; fgProgress.endedAt = Date.now(); fgProgress.error = e.message;
      fgProgress.stage = '出错：' + e.message;
    }
    res.status(500).json({ error: e.message, logs });
  }
});

// 导出飞瓜场次列表（当前筛选 + 当前排序）
// 数值列遇到「飞瓜没采集到」的场次写「未抓到数据」，不写 0 —— 免得被当成真的 0 成交
// ==================== 飞瓜全量抓取（服务端后台任务） ====================
// 三家店从各自最早可查的日期一直抓到昨天。放在服务端进程里跑，不随前端关闭/对话结束中断；
// fetchAccount 自带跳过逻辑，中途重启后重新触发即可断点续跑。
const FG_ALL_SHOPS = [
  { uid: '2985913387583420', name: 'ASICS亚瑟士官方旗舰店', start: '2021-07-01' },
  { uid: '110376063602157', name: 'ASICS亚瑟士运动鞋服旗舰店', start: '2022-07-01' },
  { uid: '981181547677934', name: 'ASICS亚瑟士跑步旗舰店', start: '2023-01-01' }
];
let fgAllJob = { running: false };

function fgMonthChunks(start, end){
  const [sy, sm] = start.split('-').map(Number);
  const [ey, em] = end.split('-').map(Number);
  const out = [];
  let y = sy, m = sm;
  while (y < ey || (y === ey && m <= em)){
    const ym = `${y}-${String(m).padStart(2, '0')}`;
    const lastDay = new Date(y, m, 0).getDate();
    let last = `${ym}-${String(lastDay).padStart(2, '0')}`;
    if (last > end) last = end;
    out.push([`${ym}-01`, last]);
    m++; if (m > 12){ m = 1; y++; }
  }
  return out;
}

app.post('/api/feigua/fetch-all', (req, res) => {
  if (fgAllJob && fgAllJob.running) return res.json({ ok: false, error: '全量抓取已在运行' });
  const body = req.body || {};
  // 起点可传；默认从 2025 年开始（用户 2026-11-25 的要求）
  const from = /^\d{4}-\d{2}-\d{2}$/.test(String(body.start || '')) ? String(body.start) : '2025-01-01';
  const y = new Date(); y.setDate(y.getDate() - 1);
  const end = y.getFullYear() + '-' + String(y.getMonth() + 1).padStart(2, '0') + '-' + String(y.getDate()).padStart(2, '0');
  fgAllJob = {
    running: true, startedAt: Date.now(), endedAt: null,
    from, end,
    shop: '', month: '', monthIdx: 0, months: 0,
    found: 0, fetched: 0, skipped: 0, failed: 0,
    logs: [], error: null, quotaHit: false, quotaMsg: null
  };
  res.json({ ok: true, from, end });

  setImmediate(async () => {
    const note = (m) => {
      fgAllJob.logs.push(m);
      if (fgAllJob.logs.length > 600) fgAllJob.logs.shift();
      console.log('[飞瓜全量] ' + m);
    };
    try {
      for (const shop of FG_ALL_SHOPS){
        // 实际起点 = 店铺最早可查日 与 用户指定起点 取较晚的那个
        const start = shop.start > from ? shop.start : from;
        if (start > end) continue;
        fgAllJob.shop = shop.name;
        const chunks = fgMonthChunks(start, end);
        fgAllJob.months = chunks.length;
        note(`${shop.name}：从 ${start} 到 ${end}，共 ${chunks.length} 个月`);
        for (let i = 0; i < chunks.length; i++){
          if (!fgAllJob.running) break;   // 支持停止
          fgAllJob.monthIdx = i + 1;
          fgAllJob.month = chunks[i][0].slice(0, 7);
          const r = await feigua.fetchAccount(shop.uid, shop.name, chunks[i][0], chunks[i][1], {}, (m) => {
            if (/找到|成功|失败|错误/.test(m)) note('  ' + m);
          });
          fgAllJob.found += r.found || 0;
          fgAllJob.fetched += r.fetched || 0;
          fgAllJob.skipped += r.skipped || 0;
          fgAllJob.failed += r.failed || 0;
          note(`  ${shop.name} ${fgAllJob.month} 完成：找到 ${r.found}，新抓 ${r.fetched}，跳过 ${r.skipped}，失败 ${r.failed}`);
          // 配额触发：整批熔断，已抓到的快照不丢，等额度恢复后重新触发即可续跑
          if (r.quotaHit){
            fgAllJob.quotaHit = true;
            fgAllJob.quotaMsg = r.quotaMsg || '飞瓜调用配额已用完';
            note('⚠ 飞瓜配额触发，已自动停止。' + fgAllJob.quotaMsg + '。额度恢复后重新点抓取会跳过已抓场次。');
            fgAllJob.running = false;
            break;
          }
        }
        if (!fgAllJob.running) break;
      }
    } catch (e){
      fgAllJob.error = e.message;
      note('异常中断：' + e.message);
    }
    fgAllJob.running = false;
    fgAllJob.endedAt = Date.now();
    note(`全部结束：找到 ${fgAllJob.found} 场，新抓 ${fgAllJob.fetched} 场，跳过 ${fgAllJob.skipped}，失败 ${fgAllJob.failed}`);
  });
});

app.get('/api/feigua/fetch-all', (req, res) => {
  // 初始值是 { running:false }，没有 logs 字段；直接 slice 会在没跑过任务时 500（前端虽然吞掉，
  // 但控制台每次打开飞瓜页都报一条，2026-11-26 顺手修掉）
  if (!fgAllJob || !fgAllJob.running) return res.json({ running: false });
  res.json(Object.assign({}, fgAllJob, { logs: (fgAllJob.logs || []).slice(-80) }));
});

app.get('/api/feigua/export', (req, res) => {
  const { start, end } = req.query;
  const uids = req.query.uids ? String(req.query.uids).split(',').filter(Boolean) : [];
  const sort = String(req.query.sort || 'time');
  // 先查摘要索引拿 roomId，再只读这些文件：导出不必把 3 年 3600 场全加载进内存
  const hit = feigua.listRooms({
    start, end, uids,
    sort
  });
  if (!hit.length) return res.status(404).json({ error: '这段时间没有飞瓜快照可导出' });
  const rooms = hit.map((r) => feigua.readRoom(r.roomId)).filter(Boolean);
  if (!rooms.length) return res.status(404).json({ error: '快照文件读取失败' });
  const out = feiguaExport.build(rooms, { start, end, sort });
  const base = `飞瓜直播数据_全指标_${start || '全部'}_${end || '全部'}`.replace(/[\\/:*?"<>|]/g, '-');
  sendExport(res, {
    buf: out.buf, fname: base + '.xlsx', kind: 'feigua', label: '飞瓜全量指标',
    range: `${start || ''}~${end || ''}`, rows: out.rows
  });
});

// ================= 数据库备份（导出 / 导入） =================
let bkJob = null;       // 导出任务 { id, running, state, percent, filesDone, filesTotal, bytesDone, bytesTotal, file, fileName, size, error }
let bkImport = { running: false, stage: '', done: 0, total: 0, bytes: 0, totalBytes: 0, error: '' };
try { dataBackup.cleanupOldTmp(ROOT); } catch (e) {}

function bkFmtName(d) {
  const p = (n) => String(n).padStart(2, '0');
  return `抖店罗盘_数据备份_${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}.zip`;
}

app.get('/api/backup/info', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '仅允许本机操作' });
  try {
    const q = req.query || {};
    const opts = { start: q.start || '', end: q.end || '' };
    if (q.types !== undefined) {
      opts.types = String(q.types).split(',').map((s) => s.trim()).filter(Boolean);
    }
    const plan = dataBackup.collectPlan(ROOT, opts);
    res.json({
      ok: true,
      files: plan.files.length,
      bytes: plan.sourceBytes,
      byType: plan.byType,
      types: plan.types,
      typeDefs: dataBackup.TYPES,
      range: { start: plan.start, end: plan.end },
      dirs: plan.dataDirs,
      configFiles: plan.configFiles,
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/backup/export/start', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '仅允许本机操作' });
  if (bkImport.running) return res.status(409).json({ error: '正在导入数据，请等导入完成后再导出' });
  if (bkJob && bkJob.running) return res.json({ ok: true, jobId: bkJob.id, already: true });
  const body = req.body || {};
  let types;
  if (body.types !== undefined) {
    const arr = Array.isArray(body.types) ? body.types.map(String) : [];
    types = arr.filter((id) => dataBackup.TYPE_IDS.includes(id));
    if (!types.length) return res.status(400).json({ error: '请至少选择一种要导出的数据类型' });
  }
  const start = String(body.start || '').trim();
  const end = String(body.end || '').trim();
  const isDate = (s) => /^\d{4}-\d{2}-\d{2}$/.test(s);
  if (start && !isDate(start)) return res.status(400).json({ error: '开始日期格式应为 YYYY-MM-DD' });
  if (end && !isDate(end)) return res.status(400).json({ error: '结束日期格式应为 YYYY-MM-DD' });
  if (start && end && start > end) return res.status(400).json({ error: '时间范围无效：开始日期晚于结束日期' });
  const tmpDir = path.join(ROOT, 'data', '_backup_tmp');
  fs.mkdirSync(tmpDir, { recursive: true });
  try { dataBackup.cleanupOldTmp(ROOT); } catch (e) {}
  const started = new Date();
  const fileName = bkFmtName(started);
  const file = path.join(tmpDir, 'export_' + Date.now() + '.zip');
  const job = {
    id: String(Date.now()), running: true, state: 'running', percent: 0,
    filesDone: 0, filesTotal: 0, bytesDone: 0, bytesTotal: 0,
    file, fileName, size: 0, error: '', startedAt: Date.now(),
  };
  bkJob = job;
  res.json({ ok: true, jobId: job.id });
  (async () => {
    try {
      const man = await dataBackup.buildBackup(ROOT, file, (p) => {
        job.filesDone = p.filesDone;
        job.filesTotal = p.filesTotal;
        job.bytesDone = p.bytesDone;
        job.bytesTotal = p.bytesTotal;
        job.percent = p.bytesTotal ? Math.min(99, Math.floor(p.bytesDone / p.bytesTotal * 100)) : (p.filesTotal ? Math.floor(p.filesDone / p.filesTotal * 100) : 0);
      }, { types, start, end });
      job.size = fs.statSync(file).size;
      job.percent = 100;
      job.state = 'done';
      job.running = false;
      job.manifest = man;
    } catch (e) {
      job.state = 'error';
      job.running = false;
      job.error = e.message || String(e);
      try { fs.unlinkSync(file); } catch (_) {}
    }
  })();
});

app.get('/api/backup/export/progress', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '仅允许本机操作' });
  const j = bkJob;
  if (!j || (req.query.jobId && String(req.query.jobId) !== j.id)) {
    return res.json({ state: 'idle' });
  }
  res.json({
    ok: true, state: j.state, percent: j.percent,
    filesDone: j.filesDone, filesTotal: j.filesTotal,
    bytesDone: j.bytesDone, bytesTotal: j.bytesTotal,
    size: j.size, fileName: j.fileName, error: j.error || '',
  });
});

app.get('/api/backup/export/file', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '仅允许本机操作' });
  const j = bkJob;
  if (!j || j.state !== 'done' || !j.file || !fs.existsSync(j.file)) {
    return res.status(404).json({ error: '没有可下载的备份文件（可能已被清理，请重新导出）' });
  }
  let size = 0;
  try { size = fs.statSync(j.file).size; } catch (e) {}
  res.setHeader('Content-Type', 'application/zip');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(j.fileName)}`);
  if (size) res.setHeader('Content-Length', String(size));
  const rs = fs.createReadStream(j.file);
  rs.on('error', () => { try { res.end(); } catch (e) {} });
  rs.pipe(res);
  const cleanup = () => { setTimeout(() => { try { fs.unlinkSync(j.file); } catch (e) {} }, 3000); };
  res.on('close', cleanup);
});

app.get('/api/backup/import/progress', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '仅允许本机操作' });
  res.json(bkImport);
});

app.post('/api/backup/import', async (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '仅允许本机操作' });
  if (bkJob && bkJob.running) return res.status(409).json({ error: '正在导出数据，请等导出完成后再导入' });
  if (bkImport.running) return res.status(409).json({ error: '正在导入，请稍候' });
  const tmpDir = path.join(ROOT, 'data', '_backup_tmp');
  fs.mkdirSync(tmpDir, { recursive: true });
  const zipPath = path.join(tmpDir, 'import_' + Date.now() + '.zip');
  bkImport = { running: true, stage: 'upload', done: 0, total: 0, bytes: 0, totalBytes: 0, error: '' };
  try {
    const size = await new Promise((resolve, reject) => {
      let n = 0;
      const ws = fs.createWriteStream(zipPath);
      req.on('data', (c) => { n += c.length; });
      req.on('error', reject);
      ws.on('error', reject);
      ws.on('finish', () => resolve(n));
      req.pipe(ws);
    });
    if (!size) throw new Error('没有收到文件内容');
    const r = await dataBackup.importZip(ROOT, zipPath, {
      onProgress: (p) => {
        bkImport.stage = p.stage || 'apply';
        bkImport.done = p.done || 0;
        bkImport.total = p.total || 0;
        bkImport.bytes = p.bytes || 0;
        bkImport.totalBytes = p.totalBytes || 0;
      },
    });
    // 清掉内存里的数据缓存，避免导入后还读到旧数据
    try { _cacheMemo.clear(); } catch (e) {}
    try { bustExtraDailyCache(); } catch (e) {}
    try { _histSnap = null; _histScanAt = 0; _histDirs = ''; } catch (e) {}
    bkImport = { running: false, stage: 'done', done: r.files, total: r.files, bytes: r.bytes, totalBytes: r.bytes, error: '' };
    res.json(Object.assign({ ok: true }, r));
  } catch (e) {
    const msg = (e && e.message) || String(e);
    bkImport = { running: false, stage: 'error', done: 0, total: 0, bytes: 0, totalBytes: 0, error: msg };
    res.status(400).json({ error: msg });
  } finally {
    try { fs.unlinkSync(zipPath); } catch (e) {}
  }
});

// ---------------- NET 日报（独立新功能，不影响其它数据） ----------------
app.get('/api/net', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '仅允许本机操作' });
  try {
    let start = String(req.query.start || '').trim();
    let end = String(req.query.end || '').trim();
    // 兼容旧参数 month=YYYY-MM：转为该月 1 号 ~ 该月报表日期
    const month = String(req.query.month || '').trim();
    if (!start && !end && /^\d{4}-\d{2}$/.test(month)) {
      const hit = netReport.listMonths(ROOT).find((m) => m.month === month);
      if (hit) { start = `${month}-01`; end = hit.reportDate || `${month}-31`; }
    }
    const r = netReport.buildRange(ROOT, start, end);
    res.json({ ok: true, ...r });
  } catch (e) {
    res.status(500).json({ error: e.message || '读取 NET 数据失败' });
  }
});

app.get('/api/net/export', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).send('仅允许本机操作');
  try {
    const r = netReport.buildRange(ROOT, String(req.query.start || '').trim(), String(req.query.end || '').trim());
    if (!r.months.length || !r.stores.length) return res.status(404).send('还没有 NET 数据，先导入 AS Daily Report');
    const start = r.start, end = r.end;
    // 勾选店铺（按请求顺序）；不传则全部
    const wanted = String(req.query.shops || '').split('|').map((x) => x.trim()).filter(Boolean);
    let stores = r.stores.filter((x) => !wanted.length || wanted.includes(x.code));
    if (wanted.length) stores = stores.sort((a, b) => wanted.indexOf(a.code) - wanted.indexOf(b.code));
    if (!stores.length) return res.status(400).send('没有匹配的店铺');

    // 区间内每个自然日（含缺数据日），统一用 UTC 避免时区偏移
    const calDays = [];
    const [sy, sm, sd] = start.split('-').map(Number);
    const [ey, em, ed] = end.split('-').map(Number);
    const cur = new Date(Date.UTC(sy, sm - 1, sd));
    const lim = new Date(Date.UTC(ey, em - 1, ed));
    while (cur <= lim && calDays.length <= 4000) {
      calDays.push(`${cur.getUTCFullYear()}-${String(cur.getUTCMonth() + 1).padStart(2, '0')}-${String(cur.getUTCDate()).padStart(2, '0')}`);
      cur.setUTCDate(cur.getUTCDate() + 1);
    }
    if (cur <= lim) return res.status(400).send('日期范围过大（超过 4000 天）');
    const daySet = new Set(r.days || []);
    const missDays = calDays.filter((d) => !daySet.has(d));
    const rd2 = (v) => Math.round((Number(v) || 0) * 100) / 100;
    const now = new Date();
    const p2 = (n) => String(n).padStart(2, '0');
    const nowStr = `${now.getFullYear()}-${p2(now.getMonth() + 1)}-${p2(now.getDate())} ${p2(now.getHours())}:${p2(now.getMinutes())}`;

    // ---- Sheet1：每日明细 ----
    const aoa1 = [];
    aoa1.push(['NET 每日明细（按店铺 · 元）']);
    aoa1.push(['日期区间', `${start} 至 ${end}`, '数据截至', r.anchor || '', '导出时间', nowStr]);
    const head1 = ['店铺编号', '店铺（罗盘名）', 'EC 原店名', '区间合计', ...calDays];
    aoa1.push(head1);
    const dailyRowSums = {};
    for (const st of stores) {
      const row = [st.code, st.name, st.ecName || '', 0];
      let sum = 0;
      for (const d of calDays) {
        if (!daySet.has(d)) { row.push('无数据'); continue; }
        const has = Object.prototype.hasOwnProperty.call(st.daily || {}, d);
        const v = has ? rd2(st.daily[d]) : null;
        if (v === null) row.push('无数据');
        else { sum += v; row.push(v); }
      }
      row[3] = rd2(sum);
      aoa1.push(row);
      dailyRowSums[st.code] = rd2(sum);
    }
    const dayTotals = calDays.map((d) => {
      if (!daySet.has(d)) return '无数据';
      let t = 0;
      for (const st of stores) if (Object.prototype.hasOwnProperty.call(st.daily || {}, d)) t += rd2(st.daily[d]);
      return rd2(t);
    });
    const totalSum = rd2(stores.reduce((a, st) => a + (dailyRowSums[st.code] || 0), 0));
    aoa1.push(['合计', `所选店铺合计（${stores.length} 店）`, '', totalSum, ...dayTotals]);
    aoa1.push([]);
    if (missDays.length) {
      const txt = missDays.length <= 60 ? missDays.join('、') : `${missDays[0]} ~ ${missDays[missDays.length - 1]}（共 ${missDays.length} 天）`;
      aoa1.push(['缺数据日期（' + missDays.length + ' 天）', txt]);
    } else {
      aoa1.push(['缺数据日期', '无（区间内每天都有 NET 数据）']);
    }
    aoa1.push(['说明', `区间共 ${calDays.length} 天，有数据 ${r.days.length} 天；每日 NET = 当日 DAILY GROSS SALES ÷ ${Number(r.divisor) || 1.13}（逐日四舍五入到分）`]);
    aoa1.push(['说明', '“无数据”= 该日期没有对应的 AS Daily Report 数据（未导入该月份，或该月报表未覆盖到该日）']);
    aoa1.push(['说明', '月度 NET（_Total）见第二张表「月汇总」']);

    const ws1 = XLSX.utils.aoa_to_sheet(aoa1);
    const range1 = XLSX.utils.decode_range(ws1['!ref']);
    for (let R = 3; R <= 3 + stores.length + 1; R++) {
      for (let C = 3; C <= range1.e.c; C++) {
        const cell = ws1[XLSX.utils.encode_cell({ r: R, c: C })];
        if (cell && typeof cell.v === 'number') cell.z = '#,##0.00';
      }
    }
    ws1['!cols'] = [{ wch: 8 }, { wch: 28 }, { wch: 30 }, { wch: 14 }, ...calDays.map(() => ({ wch: 10 }))];

    // ---- Sheet2：月汇总（_Total + 区间每日合计） ----
    const touched = (r.months || []).filter((m) => {
      const ms = `${m.month}-01`, me = m.reportDate || `${m.month}-31`;
      return ms <= end && me >= start;
    }).sort((a, b) => String(a.month).localeCompare(String(b.month)));
    const aoa2 = [];
    aoa2.push(['NET 月汇总（EC 表 _Total · 元）']);
    aoa2.push(['日期区间', `${start} 至 ${end}`, '涉及月份',
      touched.length ? touched.map((m) => `${m.month}（截至 ${m.reportDate || '—'}）`).join('、') : '无', '导出时间', nowStr]);
    aoa2.push(['店铺编号', '店铺（罗盘名）', 'EC 原店名',
      ...touched.map((m) => `${m.month} NET（_Total）`), '所选月份 _Total 合计', '区间每日 NET 合计']);
    const mtdTotals = touched.map(() => 0);
    const dayTotalAll = rd2(stores.reduce((a, st) => a + (dailyRowSums[st.code] || 0), 0));
    for (const st of stores) {
      const mvals = touched.map((m, i) => {
        const v = rd2(((st.mtdByMonth || {})[m.month]));
        mtdTotals[i] += v;
        return v;
      });
      const msum = rd2(mvals.reduce((a, b) => a + b, 0));
      aoa2.push([st.code, st.name, st.ecName || '', ...mvals, msum, dailyRowSums[st.code] || 0]);
    }
    aoa2.push(['合计', `所选店铺合计（${stores.length} 店）`, '',
      ...mtdTotals.map(rd2), rd2(mtdTotals.reduce((a, b) => a + b, 0)), dayTotalAll]);
    aoa2.push([]);
    aoa2.push(['说明', '月 NET（_Total）直接取 EC 表 _Total 行 NET 列（只含已导入且有报表的月份）']);
    aoa2.push(['说明', '「所选月份 _Total 合计」= 区间涉及的各月 _Total 相加（跨月时不是区间累计，仅用于对账）；区间每日 NET 合计与第一张表一致']);

    const ws2 = XLSX.utils.aoa_to_sheet(aoa2);
    const range2 = XLSX.utils.decode_range(ws2['!ref']);
    for (let R = 3; R <= 3 + stores.length + 1; R++) {
      for (let C = 3; C <= range2.e.c; C++) {
        const cell = ws2[XLSX.utils.encode_cell({ r: R, c: C })];
        if (cell && typeof cell.v === 'number') cell.z = '#,##0.00';
      }
    }
    ws2['!cols'] = [{ wch: 8 }, { wch: 28 }, { wch: 30 }, ...touched.map(() => ({ wch: 18 })), { wch: 18 }, { wch: 18 }];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws1, '每日 NET');
    XLSX.utils.book_append_sheet(wb, ws2, '月汇总');
    const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    const shopLabel = stores.length === 1 ? stores[0].name : `${stores.length}店`;
    const fn = `NET_${shopLabel}_${start}_${end}.xlsx`.replace(/[\\/:*?"<>|]/g, '_');
    sendExport(res, { buf, fname: fn, kind: 'net', label: 'NET 日报', range: `${start}~${end}`, rows: stores.length });
  } catch (e) {
    res.status(500).send('导出 NET 失败：' + (e.message || e));
  }
});

app.post('/api/net/import', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '仅允许本机操作' });
  const limit = 20 * 1024 * 1024;
  const chunks = [];
  let total = 0, tooBig = false, done = false;
  const finish = (code, body) => { if (done) return; done = true; try { res.status(code).json(body); } catch (e) {} };
  req.on('data', (c) => {
    if (tooBig) return;
    total += c.length;
    if (total > limit) { tooBig = true; chunks.length = 0; return; }
    chunks.push(c);
  });
  req.on('error', (e) => finish(400, { error: '上传失败：' + (e.message || e) }));
  req.on('end', () => {
    if (tooBig) return finish(413, { error: '文件超过 20MB，不像是 AS Daily Report' });
    try {
      const buf = Buffer.concat(chunks);
      const name = String(req.query.name || 'AS Daily Report.xlsx').replace(/[\r\n]/g, ' ').slice(0, 180);
      const r = netReport.parseAndSave(ROOT, buf, name);
      res.json({
        ok: true, data: r.data, skipped: !!r.skipped, changed: r.changed !== false,
        overwritten: !!r.overwritten, prevReportDate: r.prevReportDate, month: r.month, months: r.months,
      });
    } catch (e) {
      finish(400, { error: e.message || '导入失败' });
    }
  });
});

/**
 * 罗盘各类构成（终端 / 品类 / 商品 / 价格带 / 人群）
 * 数据来源：成交分析导出中的对应 sheet，解析进 cache（terminal/category/priceBand/crowd/product）。
 * 单店明细页面下方「罗盘构成」面板 + 导出 Excel 共用。
 */
function compositionForReq(req, opts2 = {}) {
  const kindRaw = String(req.query.kind || 'terminal');
  const kind = ['terminal', 'category', 'product', 'priceBand', 'crowd'].includes(kindRaw) ? kindRaw : 'terminal';
  const shopsParam = req.query.shops ? String(req.query.shops).split('|').filter(Boolean) : null;
  const active = activeShop();
  const names = shopsParam && shopsParam.length ? shopsParam : (active ? [active.name] : []);
  if (!names.length) return { error: '未选择店铺', status: 404 };
  const { realNames, caches } = carrierCacheFor(names);
  if (!caches.length) return { error: '无数据', status: 404 };
  let s = String(req.query.start || '').trim();
  let e = String(req.query.end || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s) || !/^\d{4}-\d{2}-\d{2}$/.test(e)) {
    const starts = caches.map((c) => c.meta && c.meta.rangeStart).filter(Boolean).sort();
    const ends = caches.map((c) => c.meta && c.meta.rangeEnd).filter(Boolean).sort();
    s = starts[0] || ''; e = ends[ends.length - 1] || '';
  }
  if (!s || !e) return { error: '日期区间无效', status: 400 };
  if (s > e) { const t = s; s = e; e = t; }
  const field = kind;
  const rows = [];
  for (const c of caches) {
    const arr = c[field] || [];
    for (const r of arr) rows.push(r);
  }
  const opt = {
    start: s, end: e,
    sale: String(req.query.sale || '全部'),
    level: Number(req.query.level) || 1,
    carrier: String(req.query.carrier || '全部'),
    limit: Number(req.query.limit) || 300,
  };
  const out = compositionLib.buildComposition(kind, rows, opt);
  // 上期（紧邻的等长区间）用于「环比」：与罗盘一样在数值下方显示涨跌%
  if (!opts2.noPrev) {
    const dayMs = (t) => Date.UTC(+t.slice(0, 4), +t.slice(5, 7) - 1, +t.slice(8, 10));
    const fmtDay = (ms) => new Date(ms).toISOString().slice(0, 10);
    const span = Math.round((dayMs(e) - dayMs(s)) / 86400000) + 1;
    const pE = dayMs(s) - 86400000, pS = pE - (span - 1) * 86400000;
    const prevOpt = { ...opt, start: fmtDay(pS), end: fmtDay(pE) };
    const prevOut = compositionLib.buildComposition(kind, rows, prevOpt);
    if (prevOut.days > 0) {
      const strip = (r) => { if (!r) return r; const { trend, ...rest } = r; return rest; };
      out.prev = {
        start: prevOpt.start, end: prevOpt.end, days: prevOut.days,
        rows: (prevOut.rows || []).map(strip),
        total: prevOut.total ? strip(prevOut.total) : null,
      };
    } else out.prev = null;
  }
  const multi = realNames.length > 1;
  // 各店每日是否有数据（用于提示"有成交但无构成明细"，例如 2025-09 前老导出没有构成 sheet）
  let dailyDays = 0;
  const dset = new Set();
  for (const c of caches) for (const [d, row] of Object.entries(c.daily || {})) {
    if (d < s || d > e) continue;
    const hasAny = row && Object.keys(row).length && Object.values(row).some((v) => v && typeof v === 'object' && Object.values(v).some((x) => Number(x)));
    if (hasAny) dset.add(d);
  }
  dailyDays = dset.size;
  return {
    ok: true, kind, start: s, end: e,
    shopName: multi ? `${realNames.length} 店合计` : realNames[0],
    shopNames: realNames, multiShop: multi,
    dailyDays, ...out,
  };
}

app.get('/api/composition', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).json({ error: '仅允许本机操作' });
  try {
    const r = compositionForReq(req);
    if (r.error) return res.status(r.status || 400).json({ error: r.error });
    res.json(r);
  } catch (err) {
    res.status(500).json({ error: err.message || '读取构成数据失败' });
  }
});

const COMP_LABEL = { terminal: '终端构成', category: '品类构成', product: '商品构成', priceBand: '价格带构成', crowd: '人群构成' };
app.get('/api/composition-export', (req, res) => {
  if (!isLocalReq(req)) return res.status(403).send('仅允许本机操作');
  try {
    const r = compositionForReq(req, { noPrev: true });
    if (r.error) return res.status(r.status || 400).send(r.error);
    // 导出按界面「指标配置」所选列（cols=key|key…）；没传则导出全部指标
    const wantCols = req.query.cols ? String(req.query.cols).split(/[|,]/).map((x) => x.trim()).filter(Boolean) : null;
    const cols = (r.columns || []).filter((c) => c.key === 'name' || !wantCols || wantCols.includes(c.key));
    const aoa = [];
    aoa.push([`${COMP_LABEL[r.kind] || r.kind} · ${r.shopName}`]);
    aoa.push([`${r.start} ~ ${r.end} · ${r.days} 天有数据 · ${r.note || ''}`]);
    aoa.push([]);
    aoa.push(cols.map((c) => c.label));
    const headerRow = aoa.length - 1;
    const pushRow = (row) => aoa.push(cols.map((c) => {
      const v = row ? row[c.key] : '';
      return (v === null || v === undefined) ? '' : v;
    }));
    for (const row of (r.rows || [])) pushRow(row);
    if (r.total) pushRow(r.total);
    aoa.push([]);
    aoa.push(['说明', '数据来自抖店罗盘「成交分析」导出的构成明细；多日区间可加量相加，占比/比率/单价按区间重算（无分子分母的按金额加权/反推订单量近似）。']);
    aoa.push(['说明', `明细天数：${r.days} 天（区间内 ${r.dailyDays || 0} 天有成交数据；2025-09-07 前的老导出不含部分构成明细）`]);
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let R = headerRow + 1; R <= range.e.r; R++) {
      for (let C = 0; C < cols.length; C++) {
        const cell = ws[XLSX.utils.encode_cell({ r: R, c: C })];
        if (!cell || typeof cell.v !== 'number') continue;
        const tp = cols[C].type;
        cell.z = tp === 'pct' ? '0.00%' : (tp === 'int' ? '#,##0' : '#,##0.00');
      }
    }
    ws['!cols'] = cols.map((c) => ({ wch: c.type === 'text' ? (c.key === 'name' ? 30 : 22) : 16 }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, (COMP_LABEL[r.kind] || '构成').slice(0, 31));
    const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    const shopLabel = r.multiShop ? `${r.shopNames.length}店合计` : r.shopName;
    const fn = `${COMP_LABEL[r.kind] || r.kind}_${shopLabel}_${r.start}_${r.end}.xlsx`.replace(/[\\/:*?"<>|]/g, '_');
    sendExport(res, { buf, fname: fn, kind: 'composition', label: COMP_LABEL[r.kind] || '罗盘构成', range: `${r.start}~${r.end}`, rows: (r.rows || []).length });
  } catch (err) {
    res.status(500).send('导出构成失败：' + (err.message || err));
  }
});

app.listen(PORT, HOST, () => {
  console.log(`\n  抖店罗盘数据抓取工具已启动`);
  console.log(`  本机访问: http://127.0.0.1:${PORT}`);
  if (HOST === '0.0.0.0') {
    try {
      const nets = require('os').networkInterfaces();
      const lan = [];
      for (const name of Object.keys(nets)) {
        for (const n of nets[name] || []) {
          if (n.family === 'IPv4' && !n.internal) lan.push(`http://${n.address}:${PORT}  (${name})`);
        }
      }
      if (lan.length) console.log(`  局域网访问: ${lan.join('   ')}`);
    } catch (e) {}
  }
  console.log('');
});
