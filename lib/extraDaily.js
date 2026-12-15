/**
 * 商品 / 直播数据的「按天」存储
 *
 * 成交数据天生按天（一次导出 = 30 天每天一行），但商品/直播是「区间汇总」：
 * 一次 7d 导出得到的是 7 天累计，无法拆成单天。
 * 所以商品/直播要按天留存，必须每天用 1d 档位抓一次，各自存一份快照。
 *
 * 存储：data/extra-daily/{shopHash}.{kind}.{YYYY-MM-DD}.json
 * 日期取自导出内容本身（商品的「统计周期」列），不是抓取当天 —— 1d 拿到的其实是昨日数据。
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const { APP_ROOT: ROOT } = require('./paths');

const DAILY_DIR = path.join(ROOT, 'data', 'extra-daily');

function dir() {
  try { fs.mkdirSync(DAILY_DIR, { recursive: true }); } catch (e) {}
  return DAILY_DIR;
}

function shopHash(name) {
  return crypto.createHash('md5').update(String(name || 'default')).digest('hex').slice(0, 12);
}

// carrier 维度（2026-11-23）：直播/短视频/商品卡/图文等售卖类型的商品数据单独存，
// 文件名加 `.c_<encoded>` 后缀，绝不覆盖「全部」维度的按天快照。
// 未传 carrier 或「全部」→ 沿用原文件名（零迁移、老数据照常读）。
function carrierSuffix(carrier) {
  return (carrier && carrier !== '全部') ? '.c_' + encodeURIComponent(carrier) : '';
}
function dailyFile(shopName, kind, date, carrier) {
  return path.join(DAILY_DIR, `${shopHash(shopName)}.${kind}${carrierSuffix(carrier)}.${date}.json`);
}

/** 把「2026/10/27」或「2026/10/19-2026/10/25」规范化成 YYYY-MM-DD（区间返回起始日） */
function normDate(v) {
  if (!v) return null;
  const s = String(v).trim();
  let m = s.match(/(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (!m) return null;
  return `${m[1]}-${String(m[2]).padStart(2, '0')}-${String(m[3]).padStart(2, '0')}`;
}

/**
 * 从导出结果里推断「数据日期」
 * 1) 商品有「统计周期」列，直接用
 * 2) 没有则从文件名里找 20261027 / 1026 这类数字
 * 3) 再兜底：1d 是昨日数据，用抓取日 -1
 */
function inferDataDate(payload, fetchedAt) {
  const rows = (payload && payload.rows) || [];
  for (const r of rows) {
    const d = normDate(r['统计周期'] || r['日期'] || r['时间']);
    if (d) return { date: d, source: '统计周期列' };
  }
  const fn = String((payload && payload.fileName) || '');
  // 商品文件名形如 ..._20261027-20261027_...，区间起始日即数据日期
  const m = fn.match(/(20\d{2})(\d{2})(\d{2})/);
  if (m) return { date: `${m[1]}-${m[2]}-${m[3]}`, source: '文件名' };
  // 直播文件名形如 ..._1028_1045，那是「导出时刻」不是数据日期，不能用
  const base = fetchedAt ? new Date(fetchedAt) : new Date();
  base.setDate(base.getDate() - 1);
  const d = `${base.getFullYear()}-${String(base.getMonth() + 1).padStart(2, '0')}-${String(base.getDate()).padStart(2, '0')}`;
  return { date: d, source: '抓取日-1' };
}

/**
 * 商品导出文件名带数据区间（..._20261112-20261112_数据更新时间...）。
 * 区间不是「目标日的单日」，说明页面日期没设上、罗盘按默认导了 7 天/30 天，
 * 这时存进去就是把累计值当单日用。
 * 2026-11-12 踩过：运动鞋服店的七天累计 518,366.57 被存成单日，
 * 「11-12~11-16」区间汇总因此虚高约 49 万，用户拿去和罗盘对账时差出一个 50w。
 */
function assertSingleDay(kind, date, payload) {
  if (kind !== 'product') return;            // 直播导出文件名是导出时刻（1117_1333），没有区间
  const fn = String((payload && payload.meta && payload.meta.fileName) || '');
  const m = fn.match(/(20\d{6})\s*-\s*(20\d{6})/);
  if (!m) return;                            // 文件名里没有区间（老版本导出），不阻断
  const want = String(date || '').replace(/-/g, '');
  if (m[1] === want && m[2] === want) return;
  const fmt = (s) => `${s.slice(0, 4)}-${s.slice(4, 6)}-${s.slice(6, 8)}`;
  const e = new Error(`导出区间与目标日不符：导出 ${fmt(m[1])} ~ ${fmt(m[2])}，目标 ${date}（疑似日期没设上，已拒绝入库）`);
  e.code = 'RANGE_MISMATCH';
  throw e;
}

/**
 * 售卖类型校验（2026-11-26）。
 * 抓「直播 / 短视频 / 商品卡 / 图文」时，导出表的「载体」列必须整列都是该维度。
 * 页面筛选没点生效时表格还是「全部」的数据，存进 `.c_直播` 会与「全部」重复计入，
 * 而且从文件上完全看不出来 —— 宁可不入库。
 * 罗盘老模板没有「载体」列时不阻断（那几天本来就抓不到这个维度）。
 */
function assertCarrier(kind, carrier, payload) {
  if (kind !== 'product') return;
  if (!carrier || carrier === '全部') return;
  const rows = (payload && payload.rows) || [];
  const headers = (payload && payload.headers) || [];
  if (!rows.length || !headers.includes('载体')) return;
  const vals = [...new Set(rows.map(r => String(r['载体'] == null ? '' : r['载体']).trim()))].filter(Boolean);
  if (!vals.length) return;
  if (vals.every(v => v === carrier)) return;
  const e = new Error(`售卖类型筛选没生效：导出表「载体」= ${vals.slice(0, 3).join('/')}${vals.length > 3 ? ' 等' : ''}，`
    + `期望全是「${carrier}」（已拒绝入库，避免和「全部」重复计入）`);
  e.code = 'CARRIER_MISMATCH';
  throw e;
}

function saveDaily(shopName, kind, date, payload, carrier) {
  dir();
  assertSingleDay(kind, date, payload);
  assertCarrier(kind, carrier, payload);
  const f = dailyFile(shopName, kind, date, carrier);
  fs.writeFileSync(f, JSON.stringify({
    date,
    shopName,
    kind,
    headers: payload.headers || [],
    rows: payload.rows || [],
    meta: { ...(payload.meta || {}), date, dateSource: payload.dateSource || null },
  }, null, 0), 'utf8');
  _dailyCache.delete(f);      // 刚写完的文件必须失效，别让缓存返回旧内容
  return f;
}

/**
 * 单日快照读缓存（2026-12-10 加）。
 *
 * 实测「3 店 × 36 天商品」接口 4.9 秒里，**读文件 + JSON.parse 占 3.8 秒（72%）**，
 * 聚合只占 1.4 秒。快照文件只有抓取时才写，绝大多数请求都是重复读同一批文件。
 * 这里按 mtime 校验缓存，命中就直接返回对象。
 *
 * 契约：**返回的对象只读，调用方不得修改**（summarize 累加到自己的 map、
 * archiveSnapshot 用 {...r} 展开成新对象，都满足）。
 */
const _dailyCache = new Map();   // filePath -> { mtimeMs, data }
const DAILY_CACHE_MAX = 600;     // 约等于 20 店 × 30 天，够覆盖常用区间

function loadDaily(shopName, kind, date, carrier) {
  const f = dailyFile(shopName, kind, date, carrier);
  try {
    const st = fs.statSync(f);
    const c = _dailyCache.get(f);
    if (c && c.mtimeMs === st.mtimeMs) return c.data;
    const data = JSON.parse(fs.readFileSync(f, 'utf8'));
    _dailyCache.set(f, { mtimeMs: st.mtimeMs, data });
    if (_dailyCache.size > DAILY_CACHE_MAX) {
      // FIFO 淘汰最老的（Map 保持插入顺序），够用且不会有 LRU 的额外开销
      const oldest = _dailyCache.keys().next().value;
      if (oldest) _dailyCache.delete(oldest);
    }
    return data;
  } catch (e) { return null; }
}

/** 某店铺某类型已存了哪些天（carrier 为空=只列「全部」维度，不混入售卖类型文件） */
function listDates(shopName, kind, carrier) {
  const pre = `${shopHash(shopName)}.${kind}${carrierSuffix(carrier)}.`;
  try {
    return fs.readdirSync(DAILY_DIR)
      .filter(f => f.startsWith(pre) && f.endsWith('.json'))
      .map(f => f.slice(pre.length, -5))
      .filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d))   // c_直播 后缀的文件不会匹配日期正则，自动排除
      .sort();
  } catch (e) { return []; }
}

function loadRange(shopName, kind, start, end, carrier) {
  return listDates(shopName, kind, carrier)
    .filter(d => (!start || d >= start) && (!end || d <= end))
    .map(d => loadDaily(shopName, kind, d, carrier))
    .filter(Boolean);
}

// ---------------- 区间汇总 ----------------
// 加总类直接 SUM；比率 / 均价类必须按加总后的分子分母重算，直接相加是错的
// div 要能区分「缺失」和「0」：缺失（null/undefined/空串）算出来必须是 null，
// 否则 null/b 会被当成 0/b 算出假的 0 值，跨月汇总时老数据缺列就会污染结果
const div = (a, b) => {
  if (a === null || a === undefined || b === null || b === undefined) return null;
  const x = Number(a), y = Number(b);
  if (!isFinite(x) || !isFinite(y) || y === 0) return null;
  return x / y;
};
// 数值解析：无效返回 null（num 返回 0，适合累加但会把缺失当 0）
const numOrNull = (v) => {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (v === null || v === undefined || v === '') return null;
  const x = parseFloat(String(v).replace(/[,¥%\s]/g, ''));
  return Number.isFinite(x) ? x : null;
};
// 取第一个有效数值（用于「新列缺了就回退老列」）
const firstNum = (...vals) => {
  for (const v of vals) { const x = numOrNull(v); if (x !== null) return x; }
  return null;
};
const num = (v) => (typeof v === 'number' && isFinite(v) ? v : (parseFloat(String(v).replace(/[,¥%]/g, '')) || 0));

const SPEC = {
  product: {
    dims: ['商品名称', '商品编码', '载体', '品类', '自卖/合作'],
    // 罗盘商品导出列数会随月份变化（2025-10 是 18 列，2026-01 起是 32 列），
    // 这里按「最全的 32 列」纳管；老数据缺的列累加为 0，比率类会自动降级为 null（显示空）
    sums: [
      '成交金额', '用户支付金额', '退款后用户支付金额（支付时间）', '成交退款金额',
      '退款金额（退款时间）', '退款金额（支付时间）',
      '成交件数', '成交订单数', '成交人数',
      '退款订单数（退款时间）', '退款人数（退款时间）', '退款件数（退款时间）', '退款订单数（支付时间）',
      '商品曝光人数', '商品点击人数', '商品曝光次数', '商品点击次数',
      '电商平台补贴金额', '千川智能优惠券金额', '平台消费券补贴金额', '投放消耗（店铺被投）',
    ],
    rates: [
      // 以下公式均用真实单日数据反推验证（2026-01-20 样本 751 行全量吻合），不是猜的
      // 客单价 = 用户支付金额 / 成交人数 —— 注意不是「成交金额」，两者差几千到几万，
      // 用成交金额算出来的客单价会系统性偏高（如 389.05 vs 正确 374.26）
      ['成交客单价', r => div(firstNum(r['用户支付金额'], r['成交金额']), r['成交人数'])],
      ['曝光点击率（人数）', r => div(r['商品点击人数'], r['商品曝光人数'])],
      ['点击支付率（人数）', r => div(r['成交人数'], r['商品点击人数'])],
      ['曝光支付率（人数）', r => div(r['成交人数'], r['商品曝光人数'])],
      // 退款率（支付时间）= 退款金额（支付时间） / 用户支付金额
      // 验证：18292 / 35929.41 = 0.50911，与罗盘给的值完全一致
      ['退款率（支付时间）', r => div(r['退款金额（支付时间）'], firstNum(r['用户支付金额'], r['成交金额']))],
    ],
  },
  live: {
    dims: ['渠道名称'],
    sums: ['直播间曝光次数', '直播间观看次数', '直播间互动次数', '新增粉丝数', '商品曝光次数', '商品点击次数',
      '成交订单数', '成交人数', '用户支付金额', '成交件数', '投放消耗(店铺被投)'],
    rates: [
      ['直播间曝光-观看率(次数)', r => div(r['直播间观看次数'], r['直播间曝光次数'])],
      ['直播间观看-互动率(次数)', r => div(r['直播间互动次数'], r['直播间观看次数'])],
      ['商品曝光-点击率(次数)', r => div(r['商品点击次数'], r['商品曝光次数'])],
      ['商品点击-成交率(次数)', r => div(r['成交订单数'], r['商品点击次数'])],
      ['千次观看用户支付金额', r => div(r['用户支付金额'], r['直播间观看次数']) * 1000],
      ['客单价', r => div(r['用户支付金额'], r['成交人数'])],
    ],
  },
};

/** 直播时长字符串 → 秒：「5天17小时5分钟27秒」/「1小时20分钟」 */
function parseDuration(v) {
  if (typeof v === 'number') return v;
  const s = String(v || '');
  const g = (u) => { const m = s.match(new RegExp('(\\d+)\\s*' + u)); return m ? Number(m[1]) : 0; };
  const sec = g('天') * 86400 + g('小时') * 3600 + g('分钟') * 60 + g('秒');
  return sec || null;
}
function fmtDuration(sec) {
  if (!sec && sec !== 0) return null;
  const d = Math.floor(sec / 86400), h = Math.floor((sec % 86400) / 3600),
    m = Math.floor((sec % 3600) / 60), s = Math.floor(sec % 60);
  return [d ? d + '天' : '', h ? h + '小时' : '', m ? m + '分钟' : '', s ? s + '秒' : ''].filter(Boolean).join('') || '0秒';
}

/**
 * 把多天的快照汇总成一份（按维度分组）
 * @param opt.dims 覆盖默认维度；传 [] 表示「不分组」，把所有行压成一行（全店合计）
 * @returns {{headers:string[], rows:object[], days:number}}
 */
function summarize(snapshots, kind, opt) {
  const spec = SPEC[kind];
  if (!spec || !snapshots.length) return { headers: [], rows: [], days: 0 };
  const dims = (opt && Array.isArray(opt.dims)) ? opt.dims : spec.dims;

  const map = new Map();
  for (const snap of snapshots) {
    for (const r of snap.rows || []) {
      const key = dims.map(d => String(r[d] ?? '')).join('\u0001');
      let acc = map.get(key);
      if (!acc) {
        acc = {};
        dims.forEach(d => { acc[d] = r[d]; });
        // @h_ 标记该列是否在原始数据里真实出现过：
        // 罗盘不同月份导出列数不同（18 列 / 32 列），缺失列不能当成 0，
        // 否则「用户支付金额缺失」会被算成 0，客单价跟着变成 0（踩过）
        spec.sums.forEach(s => { acc['@' + s] = 0; acc['@h_' + s] = false; });
        acc['@_days'] = new Set();
        if (kind === 'live') acc['@_sec'] = 0;
        map.set(key, acc);
      }
      acc['@_days'].add(snap.date);
      spec.sums.forEach(s => {
        const v = numOrNull(r[s]);
        if (v !== null) { acc['@' + s] += v; acc['@h_' + s] = true; }
      });
      if (kind === 'live') acc['@_sec'] += (parseDuration(r['直播时长']) || 0);
    }
  }

  const rows = [...map.values()].map(acc => {
    const out = {};
    dims.forEach(d => { out[d] = acc[d]; });
    // 从没出现过的列输出 null（界面显示空），而不是误导性的 0
    spec.sums.forEach(s => { out[s] = acc['@h_' + s] ? acc['@' + s] : null; });
    for (const [name, fn] of spec.rates) {
      const v = fn(out);
      out[name] = v === null || v === undefined ? '' : v;
    }
    if (kind === 'live') out['直播时长'] = fmtDuration(acc['@_sec']);
    return out;
  });

  const headers = dims.concat(spec.sums, spec.rates.map(x => x[0]));
  if (kind === 'live') headers.push('直播时长');
  return { headers, rows, days: snapshots.length };
}

/**
 * 全店合计（不按商品拆分）：把一天里所有商品行压成一行。
 * 商品页的「按天明细」用它 —— 几百个商品 × 几十天会撑爆表格，
 * 用户要的是「这一天整店商品卖了多少」，不是「每个商品每天一行」。
 * 列的集合与区间汇总完全一致，方便逐列对比；比率由汇总后的分子分母重算，
 * 不是把各商品的比率平均（那样会被小商品拉偏）。
 */
function summarizeTotal(snapshots, kind) {
  const spec = SPEC[kind];
  if (!spec || !snapshots.length) return { headers: [], rows: [], days: 0 };
  return summarize(snapshots, kind, { dims: [] });
}

module.exports = {
  dir, dailyFile, shopHash, normDate, inferDataDate, assertCarrier,
  saveDaily, loadDaily, listDates, loadRange, summarize, summarizeTotal, parseDuration, fmtDuration, DAILY_DIR, SPEC,
};
