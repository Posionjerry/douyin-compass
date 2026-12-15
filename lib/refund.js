/**
 * 退款分析（罗盘「全店退款分析」）的解析与按天/按月存储。
 *
 * 导出文件有 4 个 sheet：
 *   本店数据    → 日期粒度（区间导出时：每个单日一组行 + 顶部一组「区间合计」行）
 *   退款商品    → 只有区间合计（日期列是 "2026/08/01——2026/08/31"）
 *   退款原因    → 同上
 *   退款载体    → 同上
 *
 * 所以：
 *   - 单日粒度（金额/订单/人数/阶段拆分）→ 按天存，一天一个文件；
 *   - 商品/原因/载体明细拆不出单天 → 按月存（导出区间正好是一个自然月时才有明细）。
 *
 * 两种口径分开存：
 *   scope='pay' → 订单支付时间口径（罗盘默认，退款率的分母是当天支付额）
 *   scope='rt'  → 订单退款时间口径（按退款发生日）
 */
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const crypto = require('crypto');
const { APP_ROOT: ROOT } = require('./paths');
const { normNum } = require('./genericExcel');

const DAILY_DIR = path.join(ROOT, 'data', 'extra-daily');
const DETAIL_DIR = path.join(ROOT, 'data', 'refund-detail');

const SHEET_MAIN = '本店数据';
const SHEET_PRODUCT = '退款商品';
const SHEET_REASON = '退款原因';
const SHEET_CARRIER = '退款载体';

/** scope → 按天文件用的 kind 后缀（listDates 会按这个前缀扫目录） */
const KIND = { pay: 'refund', rt: 'refundrt' };
/** 稳定顺序（前端/导出都用它） */
const STAGES = [
  { key: 'all', label: '全部', col: '全部退款阶段' },
  { key: 'pre', label: '发货前退款', col: '发货前退款阶段' },
  { key: 'unrecv', label: '未收货退款', col: '未收货退款阶段' },
  { key: 'recv', label: '已收货退款', col: '已收货退款阶段' },
  { key: 'return', label: '已收货退货退款', col: '已收货退货退款阶段' },
];

const DAY_RX = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/;
const pad2 = (n) => String(n).padStart(2, '0');

function dir(d) {
  try { fs.mkdirSync(d, { recursive: true }); } catch (e) {}
  return d;
}
function shopHash(name) {
  return crypto.createHash('md5').update(String(name || 'default')).digest('hex').slice(0, 12);
}
/** 只认单日格式；"2026/08/01——2026/08/31" 这种区间合计行返回 null */
function dayOf(v) {
  const m = String(v == null ? '' : v).trim().match(DAY_RX);
  if (!m) return null;
  return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
}

// ---------------- 解析 ----------------
function sheetRows(ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
  if (!aoa.length) return { headers: [], rows: [] };
  const headers = (aoa[0] || []).map((h, i) => (h === null || h === '' ? `列${i + 1}` : String(h).trim()));
  const rows = [];
  for (let i = 1; i < aoa.length; i++) {
    const line = aoa[i] || [];
    if (line.every(c => c === null || c === '')) continue;
    const obj = {};
    let any = false;
    for (let j = 0; j < headers.length; j++) {
      const v = normNum(line[j]);
      obj[headers[j]] = v;
      if (v !== null && v !== '') any = true;
    }
    if (any) rows.push(obj);
  }
  return { headers, rows };
}

/**
 * 解析退款分析导出文件。
 * @returns {{sheets:Object<string,object[]>, headers:Object<string,string[]>, fileName:string}}
 */
function parseFile(file) {
  const wb = XLSX.readFile(file);
  const out = { sheets: {}, headers: {}, fileName: path.basename(String(file)).replace(/^p[a-z]{8}__/, '') };
  for (const sn of wb.SheetNames) {
    const r = sheetRows(wb.Sheets[sn]);
    out.sheets[sn] = r.rows;
    out.headers[sn] = r.headers;
  }
  if (!out.sheets[SHEET_MAIN]) {
    // 表名可能被罗盘改过：退回到「第一个含日期列」的 sheet
    const alt = wb.SheetNames.find(n => (out.headers[n] || []).includes('日期'));
    if (!alt) throw new Error('导出文件里没有找到退款数据（缺「本店数据」）');
    out.sheets[SHEET_MAIN] = out.sheets[alt];
    out.headers[SHEET_MAIN] = out.headers[alt];
  }
  return out;
}

/** 本店数据按天拆开；区间合计行（日期是区间字符串）丢弃 */
function splitDays(rows) {
  const map = new Map();
  for (const r of rows || []) {
    const d = dayOf(r['日期']);
    if (!d) continue;
    if (!map.has(d)) map.set(d, []);
    map.get(d).push(r);
  }
  return map;
}

/** 区间明细（商品/原因/载体）是否有真实数据 */
function hasDetail(sheets) {
  const n = (sheets[SHEET_PRODUCT] || []).length + (sheets[SHEET_REASON] || []).length + (sheets[SHEET_CARRIER] || []).length;
  return n > 0;
}

function dailyFile(shopName, scope, date) {
  return path.join(DAILY_DIR, `${shopHash(shopName)}.${KIND[scope] || scope}.${date}.json`);
}

function saveDay(shopName, scope, date, rows, meta = {}) {
  dir(DAILY_DIR);
  const payload = {
    date, shopName, scope, kind: KIND[scope] || scope,
    rows: rows || [],
    meta: { ...meta, date, savedAt: new Date().toISOString(), empty: !(rows && rows.length) },
  };
  fs.writeFileSync(dailyFile(shopName, scope, date), JSON.stringify(payload), 'utf8');
  return dailyFile(shopName, scope, date);
}

function loadDay(shopName, scope, date) {
  try { return JSON.parse(fs.readFileSync(dailyFile(shopName, scope, date), 'utf8')); } catch (e) { return null; }
}

function listDays(shopName, scope) {
  const pre = `${shopHash(shopName)}.${KIND[scope] || scope}.`;
  try {
    return fs.readdirSync(DAILY_DIR)
      .filter(f => f.startsWith(pre) && f.endsWith('.json'))
      .map(f => f.slice(pre.length, -5))
      .filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d))
      .sort();
  } catch (e) { return []; }
}

function loadDays(shopName, scope, start, end) {
  return listDays(shopName, scope)
    .filter(d => (!start || d >= start) && (!end || d <= end))
    .map(d => loadDay(shopName, scope, d))
    .filter(Boolean);
}

function detailFile(shopName, scope, month) {
  return path.join(DETAIL_DIR, `${shopHash(shopName)}.${scope}.${month}.json`);
}
function saveDetail(shopName, scope, month, sheets, meta = {}) {
  dir(DETAIL_DIR);
  const payload = {
    shopName, scope, month,
    sheets: {
      [SHEET_PRODUCT]: sheets[SHEET_PRODUCT] || [],
      [SHEET_REASON]: sheets[SHEET_REASON] || [],
      [SHEET_CARRIER]: sheets[SHEET_CARRIER] || [],
    },
    meta: { ...meta, month, savedAt: new Date().toISOString() },
  };
  fs.writeFileSync(detailFile(shopName, scope, month), JSON.stringify(payload), 'utf8');
  return detailFile(shopName, scope, month);
}
function loadDetail(shopName, scope, month) {
  try { return JSON.parse(fs.readFileSync(detailFile(shopName, scope, month), 'utf8')); } catch (e) { return null; }
}
function listDetailMonths(shopName, scope) {
  const pre = `${shopHash(shopName)}.${scope}.`;
  try {
    return fs.readdirSync(DETAIL_DIR)
      .filter(f => f.startsWith(pre) && f.endsWith('.json'))
      .map(f => f.slice(pre.length, -5))
      .filter(m => /^\d{4}-\d{2}$/.test(m))
      .sort();
  } catch (e) { return []; }
}

// ---------------- 汇总 ----------------
const numOr0 = (v) => {
  if (typeof v === 'number' && isFinite(v)) return v;
  const n = parseFloat(String(v == null ? '' : v).replace(/[,¥%\s]/g, ''));
  return isFinite(n) ? n : 0;
};

/**
 * 一组行的阶段合计：金额/订单数/人数（人数按行相加，跨载体可能重复计）
 * @param {Array} rows 快照行
 * @param {string} [saleType] 只看某个售卖类型（'自营' / '合作'）；不传=全部
 */
function stageSums(rows, saleType) {
  const out = {};
  const want = saleType ? String(saleType).trim() : null;
  const src = want ? (rows || []).filter(r => String(r['售卖类型'] || '').trim() === want) : (rows || []);
  for (const st of STAGES) {
    const p = st.col + '-';
    out[st.key] = {
      amount: 0, orders: 0, people: 0,
    };
    for (const r of src) {
      out[st.key].amount += numOr0(r[p + '退款金额']);
      out[st.key].orders += numOr0(r[p + '退款订单数']);
      out[st.key].people += numOr0(r[p + '退款人数']);
    }
    out[st.key].amount = Math.round(out[st.key].amount * 1e6) / 1e6;
  }
  return out;
}

/** 单日快照 → 一行（给前端的按天表用） */
function dayRow(snap, cacheDay) {
  const rows = snap.rows || [];
  const stage = stageSums(rows);
  const carriers = {};
  for (const r of rows) {
    const c = String(r['载体'] || '其他').trim() || '其他';
    carriers[c] = (carriers[c] || 0) + numOr0(r['全部退款阶段-退款金额']);
  }
  // 售卖类型（自营 / 合作）拆分：原始导出每行都有「售卖类型」列，
  // 但原来只按载体加总，前端看不到自营/合作各退了多少。这里按类型单独累加。
  const saleTypes = {};
  for (const r of rows) {
    const t = String(r['售卖类型'] || '其他').trim() || '其他';
    if (!saleTypes[t]) saleTypes[t] = { amount: 0, orders: 0, people: 0 };
    saleTypes[t].amount += numOr0(r['全部退款阶段-退款金额']);
    saleTypes[t].orders += numOr0(r['全部退款阶段-退款订单数']);
    saleTypes[t].people += numOr0(r['全部退款阶段-退款人数']);
  }
  for (const t of Object.keys(saleTypes)) {
    saleTypes[t].amount = Math.round(saleTypes[t].amount * 1e6) / 1e6;
    // 每个售卖类型各自的阶段构成（发货前/未收货/已收货/退货退款），
    // 前端「阶段构成」按自营/合作分组展示；同一笔退款只落一个阶段，组内可相加。
    saleTypes[t].stage = stageSums(rows, t);
  }

  const userPay = cacheDay ? Number(cacheDay['用户支付金额']) : null;
  const out = {
    date: snap.date,
    stage,
    amount: stage.all.amount,
    orders: stage.all.orders,
    people: stage.all.people,
    carriers,
    saleTypes,
    userPay: Number.isFinite(userPay) ? userPay : null,
    rate: (Number.isFinite(userPay) && userPay > 0) ? stage.all.amount / userPay : null,
    empty: !!snap.meta && snap.meta.empty === true,
  };
  return out;
}

/** 明细行按维度合并（同一维度跨载体/售卖类型相加） */
function groupBy(rows, dims, opts = {}) {
  const carry = opts.carry || [];
  const map = new Map();
  for (const r of rows || []) {
    const key = dims.map(d => String(r[d] == null ? '' : r[d])).join('\u0001');
    let acc = map.get(key);
    if (!acc) {
      acc = {};
      dims.forEach(d => { acc[d] = r[d]; });
      carry.forEach(d => { acc[d] = r[d]; });   // 只带值，不参与分组（如商品名）
      for (const st of STAGES) acc['@' + st.key] = { amount: 0, orders: 0, people: 0 };
      acc['@userPay'] = 0; acc['@payOrders'] = 0;
      map.set(key, acc);
    }
    for (const st of STAGES) {
      const p = st.col + '-';
      acc['@' + st.key].amount += numOr0(r[p + '退款金额']);
      acc['@' + st.key].orders += numOr0(r[p + '退款订单数']);
      acc['@' + st.key].people += numOr0(r[p + '退款人数']);
    }
    acc['@userPay'] += numOr0(r['全部退款阶段-用户支付金额']);
    acc['@payOrders'] += numOr0(r['全部退款阶段-支付订单数']);
  }
  const list = [...map.values()].map(acc => {
    const o = {};
    dims.forEach(d => { o[d] = acc[d]; });
    carry.forEach(d => { o[d] = acc[d]; });
    for (const st of STAGES) {
      o[st.key + 'Amount'] = Math.round(acc['@' + st.key].amount * 1e6) / 1e6;
      o[st.key + 'Orders'] = acc['@' + st.key].orders;
      o[st.key + 'People'] = acc['@' + st.key].people;
    }
    o.userPay = acc['@userPay'] > 0 ? acc['@userPay'] : null;
    o.payOrders = acc['@payOrders'] > 0 ? acc['@payOrders'] : null;
    o.rate = (o.userPay && o.userPay > 0) ? o.allAmount / o.userPay : null;
    return o;
  });
  const sortKey = opts.sortBy || 'allAmount';
  list.sort((a, b) => (b[sortKey] || 0) - (a[sortKey] || 0));
  return list;
}

module.exports = {
  SHEET_MAIN, SHEET_PRODUCT, SHEET_REASON, SHEET_CARRIER, STAGES, KIND,
  parseFile, splitDays, hasDetail, dayOf,
  saveDay, loadDay, listDays, loadDays,
  saveDetail, loadDetail, listDetailMonths,
  stageSums, dayRow, groupBy, shopHash,
  DAILY_DIR, DETAIL_DIR,
};
