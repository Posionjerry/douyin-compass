/**
 * 罗盘「各类构成」聚合（单店明细 → 终端 / 品类 / 商品 / 价格带 / 人群）
 *
 * 数据来源（成交分析导出里的对应 sheet，由 lib/excel.js 解析进 cache）：
 *   terminal  ← 终端构成    日期 × 终端类型(6个) × 售卖类型(全部/自营/合作) × 25 个可累加指标
 *   category  ← 品类构成    日期 × 一级~四级类目（未到层为「全部」）× 5 指标
 *   priceBand ← 价格带构成  日期 × 价格带 × 3 指标
 *   crowd     ← 人群构成    日期 × 人群类型(首购/复购) × 载体类型 × 4 指标
 *   product   ← 商品构成    日期 × 商品 × 载体类型（含「全部」汇总行）× 9 指标
 *
 * 多日区间聚合原则：
 *   - 金额 / 件数 / 人数 / 订单 / 曝光点击等「可加量」直接相加；
 *   - 占比 = 该行金额 ÷ 同期同口径总额（重算，不是日占比平均）；
 *   - 客单价 = 用户支付金额 ÷ 成交人数；退款率 = 退款金额(支付时间) ÷ 用户支付金额；件单价 = 用户支付金额 ÷ 成交件数；
 *     曝光/点击/成交转化率用各自分子分母重算 —— 这些在单日也精确成立。
 *   - 导出里只给了比率/单价、没给分子分母的（品类/价格带/商品：成交笔单价、商品点击-成交转化率）：
 *       成交笔单价用「用户支付金额 ÷ 成交笔单价」反推订单量再加总重算（单日精确、多日近似）；
 *       点击-成交转化率按用户支付金额加权（单日精确、多日近似）。
 *     页面 hint 会注明这一点，避免把估算当精确值。
 */

const num = (v) => { const n = Number(v); return Number.isFinite(n) ? n : 0; };
const r2 = (v) => Math.round(num(v) * 100) / 100;
const r4 = (v) => Math.round(num(v) * 1e4) / 1e4;
const r6 = (v) => Math.round(num(v) * 1e6) / 1e6;
const ratio = (a, b) => (num(b) > 0 ? num(a) / num(b) : null);

const SALE_TYPES = ['全部', '自营', '合作'];
const TERMINAL_ORDER = ['抖音', '抖音极速版', '抖音商城APP', '红果短剧', '豆包', '其他'];
const BAND_ORDER = ['0-30', '30-60', '60-110', '110-170', '170-250', '250以上'];

/**
 * 终端构成展示列（全部可选指标；def:true 为默认显示列，页面「指标配置」可自行勾选）
 * 顺序按罗盘终端构成页：成交金额 → 结算 → 订单/件数 → 单价 → 用户/首购/复购 → 补贴 → 退款 → 流量转化 → 结算周期
 */
const TERMINAL_COLUMNS = [
  { key: 'name', label: '终端', type: 'text' },
  { key: '成交金额', label: '成交金额', type: 'money', def: true },
  { key: '成交金额占比', label: '成交金额占比', type: 'pct', def: true },
  { key: '结算金额', label: '结算金额', type: 'money', def: true },
  { key: '成交订单数', label: '成交订单数', type: 'int', def: true },
  { key: '成交件数', label: '成交件数', type: 'int', def: true },
  { key: '客单价', label: '客单价', type: 'money', def: true },
  { key: '件单价', label: '件单价', type: 'money' },
  { key: '用户支付金额', label: '用户支付金额', type: 'money', def: true },
  { key: '成交人数', label: '成交人数', type: 'int', def: true },
  { key: '首购用户支付金额', label: '首购用户支付金额', type: 'money' },
  { key: '首购用户数', label: '首购用户数', type: 'int' },
  { key: '复购用户支付金额', label: '复购用户支付金额', type: 'money' },
  { key: '复购用户数', label: '复购用户数', type: 'int' },
  { key: '首购用户占比', label: '首购用户占比', type: 'pct' },
  { key: '复购用户占比', label: '复购用户占比', type: 'pct' },
  { key: '首购用户支付金额占比', label: '首购用户支付金额占比', type: 'pct' },
  { key: '复购用户支付金额占比', label: '复购用户支付金额占比', type: 'pct' },
  { key: '复购用户数占成交人数', label: '复购用户数占成交人数', type: 'pct' },
  { key: '复购用户客单价', label: '复购用户客单价', type: 'money' },
  { key: '平台补贴金额', label: '平台补贴金额', type: 'money' },
  { key: '智能优惠券金额', label: '智能优惠券金额', type: 'money' },
  { key: '达人补贴金额', label: '达人补贴金额', type: 'money' },
  { key: '预售定金', label: '预售定金', type: 'money' },
  { key: '成交退款金额（支付时间）', label: '成交退款金额（支付时间）', type: 'money' },
  { key: '退款金额（支付时间）', label: '退款金额（支付时间）', type: 'money' },
  { key: '退款率（支付时间）', label: '退款率（支付时间）', type: 'pct', def: true },
  { key: '退款订单数（支付时间）', label: '退款订单数（支付时间）', type: 'int' },
  { key: '1小时成交退款金额（支付时间）', label: '1小时成交退款金额（支付时间）', type: 'money' },
  { key: '1小时退款订单数（支付时间）', label: '1小时退款订单数（支付时间）', type: 'int' },
  { key: '1小时成交退款率（支付时间）', label: '1小时成交退款率（支付时间）', type: 'pct' },
  { key: '退款金额（退款时间）', label: '退款金额（退款时间）', type: 'money' },
  { key: '退款订单数（退款时间）', label: '退款订单数（退款时间）', type: 'int' },
  { key: '成交退款金额（退款时间）', label: '成交退款金额（退款时间）', type: 'money' },
  { key: '结算金额（退款时间）', label: '结算金额（退款时间）', type: 'money' },
  { key: '退款后用户支付金额（支付时间）', label: '退款后用户支付金额（支付时间）', type: 'money' },
  { key: '退款后智能优惠券金额（支付时间）', label: '退款后智能优惠券金额（支付时间）', type: 'money' },
  { key: '退款后平台补贴金额（支付时间）', label: '退款后平台补贴金额（支付时间）', type: 'money' },
  { key: '退款后达人补贴金额（支付时间）', label: '退款后达人补贴金额（支付时间）', type: 'money' },
  { key: '商品曝光次数', label: '商品曝光次数', type: 'int' },
  { key: '商品点击次数', label: '商品点击次数', type: 'int' },
  { key: '商品曝光-点击转化率（次数）', label: '曝光-点击转化率（次数）', type: 'pct' },
  { key: '商品点击-成交转化率（次数）', label: '点击-成交转化率（次数）', type: 'pct' },
  { key: '商品曝光-成交转化率（次数）', label: '曝光-成交转化率（次数）', type: 'pct' },
  { key: '千次曝光用户支付金额', label: '千次曝光用户支付金额', type: 'money' },
  { key: '发货用户支付金额（发货时间）', label: '发货用户支付金额（发货时间）', type: 'money' },
  { key: '7日结算金额', label: '7日结算金额', type: 'money' },
  { key: '14日结算金额', label: '14日结算金额', type: 'money' },
];

/**
 * 终端构成：返回 整体 + 6 个终端。
 * 整体按天取数：优先用罗盘导出的「整体」行（成交人数/首购/复购用户数跨终端去重，不等于各终端相加，
 * 如 12-23 整体 1039 vs 各终端和 1053）；个别导出整体行的退款/结算块为 0（和明细矛盾）该日改用各终端相加；
 * 没有整体行的日期同样退回各终端相加。终端行始终是各自逐项相加。
 * @param {Array} rows cache.terminal
 * @param {{start:string,end:string,sale?:string}} opt
 */
function terminalView(rows, opt) {
  const start = opt.start, end = opt.end;
  const saleUse = SALE_TYPES.includes(opt.sale) ? opt.sale : '全部';
  const sums = new Map();        // 终端名 -> 区间指标合计
  const termDay = new Map();     // 日期 -> 各终端合计（整体行缺失/异常时兜底）
  const overallDay = new Map();  // 日期 -> 罗盘导出的「整体」行（去重人数）
  const dayGmv = new Map();      // 日期 -> 终端名 -> 当日成交金额（趋势迷你图用）
  const daySet = new Set();
  const addM = (tgt, m) => { for (const k of Object.keys(m)) tgt[k] = num(tgt[k]) + num(m[k]); };
  for (const r of rows || []) {
    if (!r || r.date < start || r.date > end) continue;
    if (r.sale !== saleUse) continue;
    const name = String(r.terminal || '').trim() || '其他';
    const m = r.metrics || {};
    daySet.add(r.date);
    let dm0 = dayGmv.get(r.date);
    if (!dm0) { dm0 = new Map(); dayGmv.set(r.date, dm0); }
    dm0.set(name, (dm0.get(name) || 0) + num(m['成交金额']));
    if (name === '整体') {
      let o = overallDay.get(r.date);
      if (!o) { o = {}; overallDay.set(r.date, o); }
      addM(o, m);
      continue;
    }
    let o = sums.get(name);
    if (!o) { o = {}; sums.set(name, o); }
    addM(o, m);
    let td = termDay.get(r.date);
    if (!td) { td = {}; termDay.set(r.date, td); }
    addM(td, m);
  }
  if (!daySet.size) {
    return { kind: 'terminal', sale: saleUse, days: 0, columns: TERMINAL_COLUMNS, rows: [], total: null,
      note: '该区间没有终端构成数据（2025-09-07 前的旧导出不含该 sheet，或该区间尚未抓到成交明细）' };
  }
  const total = {};
  // 退款/结算相关列：整体行个别导出（老格式/异常行）这组列是空值(0)或直接等于成交金额，与终端明细矛盾 → 用终端相加
  const REFUND_KEYS = ['结算金额', '成交退款金额（支付时间）', '退款金额（支付时间）', '退款订单数（支付时间）',
    '1小时成交退款金额（支付时间）', '1小时退款订单数（支付时间）',
    '结算金额（退款时间）', '成交退款金额（退款时间）', '退款金额（退款时间）', '退款订单数（退款时间）'];
  for (const d of daySet) {
    const td = termDay.get(d) || {};
    const ov = overallDay.get(d);
    const ovBadRefund = ov && num(ov['退款金额（支付时间）']) === 0 && num(td['退款金额（支付时间）']) > 0;
    if (ov && !ovBadRefund) addM(total, ov);
    else if (ov) {
      const merged = {};
      for (const k of Object.keys(ov)) if (!REFUND_KEYS.includes(k)) merged[k] = ov[k];
      for (const k of REFUND_KEYS) if (k in td) merged[k] = td[k];
      addM(total, merged);
    } else addM(total, td);
  }

  // 可累加金额指标（逐项相加后按分保留两位）
  const MONEY_KEYS = ['首购用户支付金额', '复购用户支付金额', '平台补贴金额', '智能优惠券金额', '达人补贴金额',
    '预售定金', '成交退款金额（支付时间）', '退款金额（支付时间）',
    '退款后用户支付金额（支付时间）', '退款后智能优惠券金额（支付时间）', '退款后平台补贴金额（支付时间）',
    '退款后达人补贴金额（支付时间）', '7日结算金额', '14日结算金额',
    '退款金额（退款时间）', '成交退款金额（退款时间）', '结算金额（退款时间）',
    '1小时成交退款金额（支付时间）', '发货用户支付金额（发货时间）'];
  const finalize = (name, o) => {
    const gmv = num(o['成交金额']), pay = num(o['用户支付金额']), people = num(o['成交人数']);
    const orders = num(o['成交订单数']), pieces = num(o['成交件数']);
    const exp = num(o['商品曝光次数']), clk = num(o['商品点击次数']);
    const refund = num(o['退款金额（支付时间）']);
    const out = {
      name,
      '成交金额': r2(gmv),
      '成交金额占比': ratio(gmv, total['成交金额']),
      '结算金额': r2(o['结算金额']),
      '成交订单数': Math.round(orders),
      '成交件数': Math.round(pieces),
      '客单价': ratio(pay, people) === null ? null : r2(pay / people),
      '件单价': ratio(pay, pieces) === null ? null : r2(pay / pieces),
      '用户支付金额': r2(pay),
      '成交人数': Math.round(people),
      '首购用户数': Math.round(num(o['首购用户数'])),
      '复购用户数': Math.round(num(o['复购用户数'])),
      // *占比 与罗盘一致：占全店（整体）的份额，不是本终端内部占比
      '首购用户占比': ratio(o['首购用户数'], total['首购用户数']),
      '复购用户占比': ratio(o['复购用户数'], total['复购用户数']),
      '首购用户支付金额占比': ratio(o['首购用户支付金额'], total['首购用户支付金额']),
      '复购用户支付金额占比': ratio(o['复购用户支付金额'], total['复购用户支付金额']),
      '复购用户数占成交人数': ratio(o['复购用户数'], people),
      '复购用户客单价': num(o['复购用户数']) > 0 ? r2(num(o['复购用户支付金额']) / num(o['复购用户数'])) : null,
      '退款率（支付时间）': ratio(refund, pay),
      '退款订单数（支付时间）': Math.round(num(o['退款订单数（支付时间）'])),
      '退款订单数（退款时间）': Math.round(num(o['退款订单数（退款时间）'])),
      '1小时退款订单数（支付时间）': Math.round(num(o['1小时退款订单数（支付时间）'])),
      '1小时成交退款率（支付时间）': ratio(o['1小时成交退款金额（支付时间）'], gmv),
      '商品曝光次数': Math.round(exp),
      '商品点击次数': Math.round(clk),
      '千次曝光用户支付金额': exp > 0 ? r2(pay / exp * 1000) : null,
      '商品曝光-点击转化率（次数）': ratio(clk, exp),
      '商品点击-成交转化率（次数）': ratio(orders, clk),
      '商品曝光-成交转化率（次数）': ratio(orders, exp),
    };
    for (const k of MONEY_KEYS) out[k] = r2(o[k]);
    return out;
  };

  const zero = {};
  const extraNames = [...sums.keys()].filter((n) => !TERMINAL_ORDER.includes(n));
  const names = TERMINAL_ORDER.concat(extraNames);
  const out = [finalize('整体', total)];
  for (const n of names) out.push(finalize(n, sums.get(n) || zero));
  // 按天成交金额序列（前端画罗盘风格的迷你趋势线）
  const trendDates = [...daySet].sort();
  const pickTrend = (name) => trendDates.map((d) => {
    const dm = dayGmv.get(d); if (!dm) return null;
    if (name === '整体') {
      if (dm.has('整体')) return r2(dm.get('整体'));
      let sm = 0, any = false;
      for (const [k, v] of dm) if (k !== '整体') { sm += v; any = true; }
      return any ? r2(sm) : null;
    }
    return dm.has(name) ? r2(dm.get(name)) : null;
  });
  out[0].trend = pickTrend('整体');
  for (let i = 1; i < out.length; i++) out[i].trend = pickTrend(out[i].name);
  let note = saleUse === '全部' ? '全部售卖类型（自营 + 合作）' : `售卖类型：${saleUse}`;
  if (daySet.size > 1) note += ' · 多日：金额/订单/件数/补贴/退款/曝光逐日相加（与罗盘一致）；成交人数、首购/复购按日相加，客单价按相加人数重算——罗盘页面按区间去重用户算，会略有差异';
  return {
    kind: 'terminal', sale: saleUse, days: daySet.size,
    columns: TERMINAL_COLUMNS, rows: out, total: out[0],
    trendDates, note,
  };
}

/** 品类构成展示列 */
const CATEGORY_COLUMNS = [
  { key: 'name', label: '类目', type: 'text' },
  { key: '用户支付金额', label: '用户支付金额', type: 'money', def: true },
  { key: '占比', label: '用户支付金额占比', type: 'pct', def: true },
  { key: '退款金额（支付时间）', label: '退款金额（支付时间）', type: 'money', def: true },
  { key: '退款率（支付时间）', label: '退款率（支付时间）', type: 'pct', def: true },
  { key: '成交笔单价', label: '成交笔单价', type: 'money', def: true },
  { key: '商品点击-成交转化率（次数）', label: '商品点击-成交转化率（次数）', type: 'pct' },
];

const isAll = (v) => !v || String(v).trim() === '全部';

/** 品类层级行匹配：level 1~4；如四级无明细（导出最多到三级）则自动退回最深层 */
function categoryLevelRows(rows, level) {
  const rel = rows.filter((r) => {
    const l2 = isAll(r.l2), l3 = isAll(r.l3), l4 = isAll(r.l4);
    if (level === 1) return l2 && l3 && l4;
    if (level === 2) return !l2 && l3 && l4;
    if (level === 3) return !l2 && !l3 && l4;
    return !l2 && !l3 && !l4;
  });
  return rel;
}

/**
 * 品类构成：按层级(1~4)聚合。占比分母 = 同期一级类目合计（罗盘口径）。
 */
function categoryView(rows, opt) {
  const start = opt.start, end = opt.end;
  let level = Math.min(4, Math.max(1, Number(opt.level) || 1));
  const inRange = (rows || []).filter((r) => r.date >= start && r.date <= end);
  let used = categoryLevelRows(inRange, level);
  let fallbackLevel = 0;
  // 四级/三级选不到内容时自动退回实际存在的层级（罗盘多数类目只到三级）
  if (!used.length) {
    for (let l = level - 1; l >= 1; l--) {
      const t = categoryLevelRows(inRange, l);
      if (t.length) { used = t; fallbackLevel = l; break; }
    }
  }
  // 分母：一级类目行合计（没有一级行时退回当前层级合计）
  let baseRows = categoryLevelRows(inRange, 1);
  if (!baseRows.length) baseRows = used;

  const namesOf = (r) => [r.l1, r.l2, r.l3, r.l4].filter((x) => !isAll(x)).map((x) => String(x || '').trim());
  const keyOf = (r) => namesOf(r).slice(0, level).join('\u0001');

  const agg = (list) => {
    const map = new Map();
    for (const r of list) {
      const parts = namesOf(r).slice(0, level);
      const key = parts.join('\u0001');
      if (!key) continue;
      let o = map.get(key);
      if (!o) { o = { key, parts, pay: 0, refund: 0, orders: 0, cvrW: 0, cvrBase: 0, rowN: 0 }; map.set(key, o); }
      const pay = num(r.userPay);
      o.pay += pay; o.refund += num(r.refund); o.rowN += 1;
      const price = Number(r.price);
      if (Number.isFinite(price) && price > 0) o.orders += pay / price;
      const cvr = Number(r.cvr);
      if (Number.isFinite(cvr) && pay > 0) { o.cvrW += pay * cvr; o.cvrBase += pay; }
    }
    return map;
  };

  if (!used.length) {
    return { kind: 'category', level, days: 0, columns: CATEGORY_COLUMNS, rows: [], total: null,
      note: '该区间没有品类构成数据（罗盘仅部分时段/类目有明细；2025-09 前的旧导出该 sheet 为空）' };
  }
  const map = agg(used);
  const basePay = baseRows.reduce((a, r) => a + num(r.userPay), 0);
  const baseRefund = baseRows.reduce((a, r) => a + num(r.refund), 0);
  const baseAgg = agg(baseRows);
  const baseSum = (baseAgg || new Map());
  let bPay = 0, bRefund = 0, bOrders = 0, bCvrW = 0, bCvrBase = 0;
  for (const o of baseSum.values()) { bPay += o.pay; bRefund += o.refund; bOrders += o.orders; bCvrW += o.cvrW; bCvrBase += o.cvrBase; }
  const denomPay = bPay || basePay || 0;

  const mk = (name, o, totalRow) => ({
    name,
    path: o.parts,
    '用户支付金额': r2(totalRow ? denomPay : o.pay),
    '占比': totalRow ? 1 : ratio(o.pay, denomPay),
    '退款金额（支付时间）': r2(totalRow ? baseRefund : o.refund),
    '退款率（支付时间）': ratio(totalRow ? baseRefund : o.refund, totalRow ? denomPay : o.pay),
    '成交笔单价': (o.orders > 0 ? r2(o.pay / o.orders) : null),
    '商品点击-成交转化率（次数）': (o.cvrBase > 0 ? r6(o.cvrW / o.cvrBase) : null),
  });

  const rowsOut = [...map.values()].sort((a, b) => b.pay - a.pay)
    .map((o) => mk(o.parts.join(' / '), o, false));
  const total = {
    name: '合计',
    '用户支付金额': r2(denomPay),
    '占比': 1,
    '退款金额（支付时间）': r2(baseRefund),
    '退款率（支付时间）': ratio(baseRefund, denomPay),
    '成交笔单价': (bOrders > 0 ? r2(bPay / bOrders) : null),
    '商品点击-成交转化率（次数）': (bCvrBase > 0 ? r6(bCvrW / bCvrBase) : null),
  };
  // 按天序列（迷你趋势线）：行按类目 key，合计按一级类目合计
  const trendDates = [...new Set(used.map((r) => r.date))].sort();
  const dayKey = new Map(), dayBase = new Map();
  for (const r of used) {
    const parts = namesOf(r).slice(0, level); const key = parts.join('\u0001');
    if (!key) continue;
    let dm = dayKey.get(r.date); if (!dm) { dm = new Map(); dayKey.set(r.date, dm); }
    dm.set(key, (dm.get(key) || 0) + num(r.userPay));
  }
  for (const r of baseRows) dayBase.set(r.date, (dayBase.get(r.date) || 0) + num(r.userPay));
  for (const o of map.values()) {
    const row = rowsOut.find((x) => x.name === o.parts.join(' / '));
    if (row) row.trend = trendDates.map((d) => { const dm = dayKey.get(d); return dm && dm.has(o.key) ? r2(dm.get(o.key)) : null; });
  }
  total.trend = trendDates.map((d) => dayBase.has(d) ? r2(dayBase.get(d)) : null);
  const days = new Set(used.map((r) => r.date)).size;
  let note = `类目层级 ${fallbackLevel ? `（所选 ${level} 级无数据，显示 ${fallbackLevel} 级）` : `${level} 级`} · 共 ${rowsOut.length} 条`;
  note += ' · 占比分母=同期一级类目合计；多日成交笔单价/转化率为近似重算（按金额还原订单量/加权）';
  return {
    kind: 'category', level: fallbackLevel || level, days,
    columns: CATEGORY_COLUMNS, rows: rowsOut, total, trendDates,
    note,
  };
}

/** 价格带构成 */
const PRICEBAND_COLUMNS = [
  { key: 'name', label: '价格带', type: 'text' },
  { key: '用户支付金额', label: '用户支付金额', type: 'money', def: true },
  { key: '占比', label: '用户支付金额占比', type: 'pct', def: true },
  { key: '成交笔单价', label: '成交笔单价', type: 'money', def: true },
  { key: '商品点击-成交转化率（次数）', label: '商品点击-成交转化率（次数）', type: 'pct', def: true },
];

function priceBandView(rows, opt) {
  const start = opt.start, end = opt.end;
  const inRange = (rows || []).filter((r) => r.date >= start && r.date <= end);
  const map = new Map();
  const dayBand = new Map(), dayTot = new Map();
  for (const r of inRange) {
    const band = String(r.band || '').trim() || '未知';
    let o = map.get(band);
    if (!o) { o = { pay: 0, orders: 0, cvrW: 0, cvrBase: 0 }; map.set(band, o); }
    const pay = num(r.userPay);
    o.pay += pay;
    const price = Number(r.price);
    if (Number.isFinite(price) && price > 0) o.orders += pay / price;
    const cvr = Number(r.cvr);
    if (Number.isFinite(cvr) && pay > 0) { o.cvrW += pay * cvr; o.cvrBase += pay; }
    let dm = dayBand.get(r.date); if (!dm) { dm = new Map(); dayBand.set(r.date, dm); }
    dm.set(band, (dm.get(band) || 0) + pay);
    dayTot.set(r.date, (dayTot.get(r.date) || 0) + pay);
  }
  if (!inRange.length) {
    return { kind: 'priceBand', days: 0, columns: PRICEBAND_COLUMNS, rows: [], total: null,
      note: '该区间没有价格带构成数据（2025-09 前的旧导出该 sheet 为空）' };
  }
  const extras = [...map.keys()].filter((b) => !BAND_ORDER.includes(b));
  const bands = BAND_ORDER.concat(extras);
  let totPay = 0, totOrders = 0, totCvrW = 0, totCvrBase = 0;
  for (const o of map.values()) { totPay += o.pay; totOrders += o.orders; totCvrW += o.cvrW; totCvrBase += o.cvrBase; }
  const mk = (band, o, totalRow) => ({
    name: band,
    '用户支付金额': r2(totalRow ? totPay : o.pay),
    '占比': totalRow ? 1 : ratio(o.pay, totPay),
    '成交笔单价': (o.orders > 0 ? r2(o.pay / o.orders) : null),
    '商品点击-成交转化率（次数）': (o.cvrBase > 0 ? r6(o.cvrW / o.cvrBase) : null),
  });
  const zero = { pay: 0, orders: 0, cvrW: 0, cvrBase: 0 };
  const trendDates = [...new Set(inRange.map((r) => r.date))].sort();
  const rowsOut = bands.map((b) => {
    const row = mk(b, map.get(b) || zero, false);
    row.trend = trendDates.map((d) => { const dm = dayBand.get(d); return dm && dm.has(b) ? r2(dm.get(b)) : null; });
    return row;
  });
  const total = mk('合计', { pay: totPay, orders: totOrders, cvrW: totCvrW, cvrBase: totCvrBase }, true);
  total.trend = trendDates.map((d) => dayTot.has(d) ? r2(dayTot.get(d)) : null);
  const days = new Set(inRange.map((r) => r.date)).size;
  return {
    kind: 'priceBand', days, columns: PRICEBAND_COLUMNS, rows: rowsOut, total, trendDates,
    note: `${inRange.length ? '' : '该区间没有价格带数据 · '}多日成交笔单价/转化率为近似重算（按金额还原订单量/加权）`,
  };
}

/** 人群构成 */
const CROWD_COLUMNS = [
  { key: 'name', label: '人群', type: 'text' },
  { key: '用户支付金额', label: '用户支付金额', type: 'money', def: true },
  { key: '占比', label: '用户支付金额占比', type: 'pct', def: true },
  { key: '成交人数', label: '成交人数', type: 'int', def: true },
  { key: '客单价', label: '客单价', type: 'money', def: true },
  { key: '成交订单数', label: '成交订单数', type: 'int', def: true },
  { key: '复购用户复购率', label: '复购用户复购率', type: 'pct', def: true },
];

function crowdView(rows, opt) {
  const start = opt.start, end = opt.end;
  const carrierUse = String(opt.carrier || '全部').trim() || '全部';
  const inRange = (rows || []).filter((r) => r.date >= start && r.date <= end);
  let list = inRange.filter((r) => String(r.carrier || '全部').trim() === carrierUse);
  // 切到某个载体但该区间没有该载体明细 → 不用别的载体冒充，如实空
  const map = new Map();
  const dayCrowd = new Map(), dayTot = new Map();
  for (const r of list) {
    const c = String(r.crowd || '').trim() || '未知';
    let o = map.get(c);
    if (!o) { o = { pay: 0, people: 0, orders: 0, rateW: 0, rateBase: 0 }; map.set(c, o); }
    const payC = num(r.userPay);
    o.pay += payC; o.people += num(r.people); o.orders += num(r.orders);
    const rr = Number(r.repurchaseRate);
    if (Number.isFinite(rr) && num(r.people) > 0) { o.rateW += rr * num(r.people); o.rateBase += num(r.people); }
    let dm = dayCrowd.get(r.date); if (!dm) { dm = new Map(); dayCrowd.set(r.date, dm); }
    dm.set(c, (dm.get(c) || 0) + payC);
    dayTot.set(r.date, (dayTot.get(r.date) || 0) + payC);
  }
  if (!list.length) {
    return { kind: 'crowd', carrier: carrierUse, days: 0, columns: CROWD_COLUMNS, rows: [], total: null, hasData: false,
      note: `载体「${carrierUse}」在该区间没有人群构成数据（罗盘导出只含当日有成交的首购/复购行）` };
  }
  let totPay = 0, totPeople = 0, totOrders = 0;
  for (const o of map.values()) { totPay += o.pay; totPeople += o.people; totOrders += o.orders; }
  const order = ['首购', '复购'];
  const extras = [...map.keys()].filter((k) => !order.includes(k));
  const names = order.concat(extras);
  const zero = { pay: 0, people: 0, orders: 0, rateW: 0, rateBase: 0 };
  const mk = (name, o, totalRow) => ({
    name,
    '用户支付金额': r2(totalRow ? totPay : o.pay),
    '占比': totalRow ? 1 : ratio(o.pay, totPay),
    '成交人数': Math.round(totalRow ? totPeople : o.people),
    '客单价': ratio(totalRow ? totPay : o.pay, totalRow ? totPeople : o.people) === null ? null : r2((totalRow ? totPay : o.pay) / (totalRow ? totPeople : o.people)),
    '成交订单数': Math.round(totalRow ? totOrders : o.orders),
    '复购用户复购率': name === '首购' ? null : (o.rateBase > 0 ? r6(o.rateW / o.rateBase) : null),
  });
  const trendDates = [...new Set(list.map((r) => r.date))].sort();
  const rowsOut = names.map((n) => {
    const row = mk(n, map.get(n) || zero, false);
    row.trend = trendDates.map((d) => { const dm = dayCrowd.get(d); return dm && dm.has(n) ? r2(dm.get(n)) : null; });
    return row;
  });
  const total = mk('合计', { pay: totPay, people: totPeople, orders: totOrders, rateW: 0, rateBase: 0 }, true);
  total.trend = trendDates.map((d) => dayTot.has(d) ? r2(dayTot.get(d)) : null);
  const days = new Set(list.map((r) => r.date)).size;
  let note = `载体：${carrierUse} · ${list.length ? `${days} 天有数据` : '该区间该载体没有人群构成数据（导出只有当日有成交的人群行）'}`;
  if (carrierUse === '全部') note += ' · 首购+复购=全部';
  return { kind: 'crowd', carrier: carrierUse, days, columns: CROWD_COLUMNS, rows: rowsOut, total, trendDates, note, hasData: list.length > 0 };
}

/** 商品构成 */
const PRODUCT_COLUMNS = [
  { key: 'name', label: '商品', type: 'text' },
  { key: 'productId', label: '商品编号', type: 'text' },
  { key: '用户支付金额', label: '用户支付金额', type: 'money', def: true },
  { key: '占比', label: '用户支付金额占比', type: 'pct', def: true },
  { key: '智能优惠券金额', label: '智能优惠券金额', type: 'money', def: true },
  { key: '电商平台补贴金额', label: '电商平台补贴金额', type: 'money', def: true },
  { key: '退款后智能优惠券金额（支付时间）', label: '退款后智能优惠券金额（支付时间）', type: 'money' },
  { key: '退款后电商平台补贴金额（支付时间）', label: '退款后电商平台补贴金额（支付时间）', type: 'money' },
  { key: '退款金额（支付时间）', label: '退款金额（支付时间）', type: 'money', def: true },
  { key: '退款率（支付时间）', label: '退款率（支付时间）', type: 'pct', def: true },
  { key: '成交笔单价', label: '成交笔单价', type: 'money', def: true },
  { key: '商品点击-成交转化率（次数）', label: '商品点击-成交转化率（次数）', type: 'pct' },
];

function productView(rows, opt) {
  const start = opt.start, end = opt.end;
  const carrierUse = String(opt.carrier || '全部').trim() || '全部';
  const limit = Math.min(500, Math.max(1, Number(opt.limit) || 300));
  const inRange = (rows || []).filter((r) => r.date >= start && r.date <= end && (String(r.carrier || '全部').trim() === carrierUse));
  const map = new Map();
  const dayTot = new Map();
  for (const r of inRange) {
    const id = String(r.productId || '').trim();
    const nm = String(r.name || '').trim() || '（未命名商品）';
    const key = id ? `id:${id}` : `nm:${nm}`;
    let o = map.get(key);
    if (!o) { o = { key, name: nm, productId: id, pay: 0, refund: 0, coupon: 0, plat: 0, couponAfter: 0, platAfter: 0, orders: 0, cvrW: 0, cvrBase: 0 }; map.set(key, o); }
    const m = r.metrics || {};
    const pay = num(m['用户支付金额']);
    o.pay += pay;
    dayTot.set(r.date, (dayTot.get(r.date) || 0) + pay);
    o.refund += num(m['退款金额（支付时间）']);
    o.coupon += num(m['智能优惠券金额']);
    o.plat += num(m['电商平台补贴金额']);
    o.couponAfter += num(m['退款后智能优惠券金额（支付时间）']);
    o.platAfter += num(m['退款后电商平台补贴金额（支付时间）']);
    const price = Number(m['成交笔单价']);
    if (Number.isFinite(price) && price > 0) o.orders += pay / price;
    const cvr = Number(m['商品点击-成交转化率（次数）']);
    if (Number.isFinite(cvr) && pay > 0) { o.cvrW += pay * cvr; o.cvrBase += pay; }
  }
  if (!inRange.length) {
    return { kind: 'product', carrier: carrierUse, days: 0, columns: PRODUCT_COLUMNS, rows: [], total: null, totalCount: 0, truncated: false,
      note: `载体「${carrierUse}」在该区间没有商品构成明细` + (carrierUse !== '全部' ? '（罗盘导出的部分载体商品行可能缺省，可切「全部」看完整商品清单）' : '') };
  }
  let totPay = 0, totRefund = 0, totCoupon = 0, totPlat = 0, totCouponAfter = 0, totPlatAfter = 0, totOrders = 0, totCvrW = 0, totCvrBase = 0;
  for (const o of map.values()) {
    totPay += o.pay; totRefund += o.refund; totCoupon += o.coupon; totPlat += o.plat;
    totCouponAfter += o.couponAfter; totPlatAfter += o.platAfter; totOrders += o.orders;
    totCvrW += o.cvrW; totCvrBase += o.cvrBase;
  }
  const mk = (o, totalRow) => ({
    name: totalRow ? `合计（全部 ${map.size} 个商品）` : o.name,
    productId: totalRow ? '' : o.productId,
    '用户支付金额': r2(o.pay),
    '占比': totalRow ? 1 : ratio(o.pay, totPay),
    '智能优惠券金额': r2(o.coupon),
    '电商平台补贴金额': r2(o.plat),
    '退款后智能优惠券金额（支付时间）': r2(o.couponAfter),
    '退款后电商平台补贴金额（支付时间）': r2(o.platAfter),
    '退款金额（支付时间）': r2(o.refund),
    '退款率（支付时间）': ratio(o.refund, o.pay),
    '成交笔单价': (o.orders > 0 ? r2(o.pay / o.orders) : null),
    '商品点击-成交转化率（次数）': (o.cvrBase > 0 ? r6(o.cvrW / o.cvrBase) : null),
  });
  // 「其他」/无商品编号的占位行（罗盘商品构成里未逐一列出的商品合计）排到最后，避免混在真实商品名次里
  const isOtherRow = (o) => !o.productId || o.name === '其他';
  const sorted = [...map.values()].sort((a, b) => {
    const ao = isOtherRow(a), bo = isOtherRow(b);
    if (ao !== bo) return ao ? 1 : -1;
    return b.pay - a.pay;
  });
  // 「其他」行一定保留并排在末尾（它代表未逐一列出的商品合计，砍掉会让明细与合计对不上）
  const others = sorted.filter(isOtherRow);
  const real = sorted.filter((o) => !isOtherRow(o));
  const picked = real.slice(0, Math.max(1, limit - others.length)).concat(others);
  const trendDates = [...new Set(inRange.map((r) => r.date))].sort();
  const idxOf = new Map(trendDates.map((d, i) => [d, i]));
  const pickedKeys = new Set(picked.map((o) => o.key));
  const trendMap = new Map();
  for (const r of inRange) {
    const id = String(r.productId || '').trim();
    const nm = String(r.name || '').trim() || '（未命名商品）';
    const key = id ? `id:${id}` : `nm:${nm}`;
    if (!pickedKeys.has(key)) continue;
    const m = r.metrics || {};
    let arr = trendMap.get(key);
    if (!arr) { arr = new Array(trendDates.length).fill(0); trendMap.set(key, arr); }
    arr[idxOf.get(r.date)] += num(m['用户支付金额']);
  }
  const rowsOut = picked.map((o) => {
    const row = mk(o, false);
    const arr = trendMap.get(o.key);
    row.trend = arr ? arr.map((v) => r2(v)) : [];
    return row;
  });
  const total = mk({
    pay: totPay, refund: totRefund, coupon: totCoupon, plat: totPlat,
    couponAfter: totCouponAfter, platAfter: totPlatAfter, orders: totOrders, cvrW: totCvrW, cvrBase: totCvrBase,
  }, true);
  total.trend = trendDates.map((d) => dayTot.has(d) ? r2(dayTot.get(d)) : null);
  const days = new Set(inRange.map((r) => r.date)).size;
  let note = `载体：${carrierUse} · ${days} 天有数据 · 共 ${map.size} 个商品`;
  if (map.size > limit) note += `（按用户支付金额取前 ${limit} 条）`;
  if (!inRange.length) note = `载体「${carrierUse}」在该区间没有商品构成明细` + (carrierUse !== '全部' ? '（罗盘导出的商品构成里部分载体行可能缺省，可切「全部」看完整商品清单）' : '');
  else if (carrierUse !== '全部') note += ' · 罗盘导出的分载体商品行可能不全，总额以「全部」为准';
  return {
    kind: 'product', carrier: carrierUse, days, columns: PRODUCT_COLUMNS,
    rows: rowsOut, total, trendDates, totalCount: map.size, truncated: map.size > rowsOut.length, note,
  };
}

/** 统一入口 */
function buildComposition(kind, rows, opt) {
  if (kind === 'terminal') return terminalView(rows, opt);
  if (kind === 'category') return categoryView(rows, opt);
  if (kind === 'product') return productView(rows, opt);
  if (kind === 'priceBand') return priceBandView(rows, opt);
  if (kind === 'crowd') return crowdView(rows, opt);
  throw new Error('未知构成类型：' + kind);
}

module.exports = { buildComposition, terminalView, categoryView, productView, priceBandView, crowdView, TERMINAL_ORDER, BAND_ORDER };
