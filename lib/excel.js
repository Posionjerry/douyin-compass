/**
 * 罗盘导出 Excel 解析
 */
const XLSX = require('xlsx');

// 三个口径对应的 sheet
const SCOPE_SHEETS = [
  { sheet: '成交概览', scope: '全店' },
  { sheet: '自营成交', scope: '自营' },
  { sheet: '合作成交', scope: '合作(达播)' },
];
// 成交概览里按载体类型拆分的行（投放时段=不限 是当天该载体的汇总）
const CARRIER_ROW_TYPES = ['全部', '直播', '短视频', '商品卡', '图文', '其他'];

/**
 * 终端构成：只存可累加的原始指标（客单价/退款率/转化率/占比等比率在读取时用分子÷分母重算）。
 * 「整体」行由 6 个终端逐项相加得到，不重复存储（省约 1/7 体积，且避免与终端之和对不上）。
 */
const TERMINAL_METRICS = [
  '成交金额', '用户支付金额', '结算金额', '成交订单数', '成交人数', '成交件数',
  '首购用户支付金额', '首购用户数', '复购用户数', '复购用户支付金额',
  '平台补贴金额', '智能优惠券金额', '达人补贴金额', '预售定金',
  '成交退款金额（支付时间）', '退款金额（支付时间）', '退款订单数（支付时间）',
  '商品曝光次数', '商品点击次数',
  '退款后用户支付金额（支付时间）', '退款后智能优惠券金额（支付时间）',
  '退款后平台补贴金额（支付时间）', '退款后达人补贴金额（支付时间）',
  '7日结算金额', '14日结算金额',
  '发货用户支付金额（发货时间）', '结算金额（退款时间）', '成交退款金额（退款时间）', '退款金额（退款时间）',
  '退款订单数（退款时间）', '1小时成交退款金额（支付时间）', '1小时退款订单数（支付时间）',
];
const PRODUCT_EXTRA_METRICS = ['退款后智能优惠券金额（支付时间）', '退款后电商平台补贴金额（支付时间）'];

// 界面/导出使用的核心指标（按罗盘原始列名）
const CORE_METRICS = [
  '成交金额',
  '成交退款金额（支付时间）',
  '成交退款金额（退款时间）',
  '用户支付金额',
  '净成交金额',
  '平台补贴金额',
  '智能优惠券金额',
  '成交订单数',
  '成交人数',
  '客单价',
  '成交件数',
  '件单价',
  '结算金额',
  '退款金额（支付时间）',
  '退款金额（退款时间）',
  '退款率（支付时间）',
  '退款订单数（支付时间）',
  '退款订单数（退款时间）',
  '商品曝光人数',
  '商品点击人数',
  '商品曝光-成交转化率（人数）',
  '千次曝光用户支付金额',
  '投放消耗（店铺被投）',
  '投放贡献成交金额',
  '投放费比（剔除退款、店铺绑定）',
  '综合费比（剔除退款、店铺绑定）',
];

function normDate(v) {
  if (v === null || v === undefined) return null;
  if (v instanceof Date) {
    const p = (n) => String(n).padStart(2, '0');
    return `${v.getFullYear()}-${p(v.getMonth() + 1)}-${p(v.getDate())}`;
  }
  const s = String(v).replace(/\D/g, '');
  if (s.length !== 8) return null;
  return `${s.slice(0, 4)}-${s.slice(4, 6)}-${s.slice(6, 8)}`;
}

function num(v) {
  if (v === null || v === undefined || v === '') return null;
  const n = typeof v === 'number' ? v : Number(String(v).replace(/[,¥%\s]/g, ''));
  return isFinite(n) ? n : null;
}

function toObjects(ws) {
  if (!ws) return [];
  return XLSX.utils.sheet_to_json(ws, { defval: null, raw: true });
}

/**
 * @param {string} file xlsx 路径
 * @returns {{meta, daily, carrier, account, product}}
 */
function parseExport(file) {
  const wb = XLSX.readFile(file);
  const daily = {};      // { 'YYYY-MM-DD': { '全店': {指标: 值} } }
  // 罗盘「成交概览 / 自营成交 / 合作成交」里按载体类型（全部/直播/短视频/商品卡/图文/其他）
  // 拆出的「成交金额」（投放时段=不限）。用途：载体构成导出明细偶尔缺商品卡的行，
  // 校准差额时用来判断「未归类差额」是否正好等于罗盘商品卡的缺口，是就补进商品卡。
  // 旧版导出没有载体类型/投放时段列，这里为空，校准退回「未归类差额」。
  const carrierGmv = {};  // { 'YYYY-MM-DD': { '全店'|'自营'|'合作(达播)': { 商品卡: 金额, ... } } }
  const allDates = new Set();

  for (const { sheet, scope } of SCOPE_SHEETS) {
    const ws = wb.Sheets[sheet];
    if (!ws) continue;
    const rows = toObjects(ws);
    for (const r of rows) {
      // 载体类型拆分：投放时段=不限 就是该载体当天的汇总行
      const carrierTp = String(r['载体类型'] || '').trim();
      const slot = String(r['投放时段'] || '').trim();
      const dAny = normDate(r['日期']);
      if (dAny && slot === '不限' && CARRIER_ROW_TYPES.includes(carrierTp)) {
        const g = num(r['成交金额']);
        if (g !== null) {
          carrierGmv[dAny] = carrierGmv[dAny] || {};
          carrierGmv[dAny][scope] = carrierGmv[dAny][scope] || {};
          carrierGmv[dAny][scope][carrierTp] = g;
        }
      }
      // 只取「整店当日」汇总行：载体类型=全部 且 投放时段=不限
      if (carrierTp !== '全部' || slot !== '不限') continue;
      const d = dAny;
      if (!d) continue;
      allDates.add(d);
      const metrics = {};
      for (const [k, v] of Object.entries(r)) {
        if (k === '日期' || k === '载体类型' || k === '投放时段') continue;
        const n = num(v);
        metrics[k] = n === null ? v : n;
      }
      daily[d] = daily[d] || {};
      daily[d][scope] = metrics;
    }
  }

  // 载体构成（按载体/账号的明细）
  const carrier = toObjects(wb.Sheets['载体构成']).map(r => ({
    date: normDate(r['日期']),
    scope: r['自营/合作'] || '',
    carrier: r['载体类型'] || '',
    account: r['账号/渠道'] || '',
    douyinId: r['抖音号'] || '',
    metrics: pickMetrics(r, ['成交金额', '用户支付金额', '结算金额', '成交退款金额（支付时间）', '退款金额（支付时间）', '退款率（支付时间）', '投放消耗（店铺被投）', '投放贡献成交金额']),
  })).filter(x => x.date);

  // 账号构成
  const account = toObjects(wb.Sheets['账号构成']).map(r => ({
    date: normDate(r['日期']),
    name: r['账号名称'] || '',
    type: r['账号类型'] || '',
    scope: r['自营/合作'] || '',
    douyinId: r['抖音号'] || '',
    metrics: pickMetrics(r, ['成交金额', '用户支付金额', '结算金额', '成交退款金额（支付时间）', '退款金额（支付时间）', '退款率（支付时间）', '投放消耗（店铺被投）', '投放贡献成交金额']),
  })).filter(x => x.date);

  // 商品构成
  const product = wb.Sheets['商品构成'] ? toObjects(wb.Sheets['商品构成']).map(r => ({
    date: normDate(r['日期']),
    name: r['商品名称'] || '',
    productId: r['商品编号'] || '',
    carrier: r['载体类型'] || '',
    metrics: pickMetrics(r, ['用户支付金额', '成交笔单价', '商品点击-成交转化率（次数）', '退款金额（支付时间）', '退款率（支付时间）', '智能优惠券金额', '电商平台补贴金额', ...PRODUCT_EXTRA_METRICS]),
  })).filter(x => x.date) : [];

  // 终端构成（2026-12-24 新增）：日期 + 终端类型(不含整体) + 售卖类型(全部/自营/合作) + 可累加指标
  const terminal = wb.Sheets['终端构成'] ? toObjects(wb.Sheets['终端构成']).map(r => {
    const date = normDate(r['日期']);
    const terminalName = String(r['终端类型'] || '').trim();
    const sale = String(r['售卖类型'] || '').trim();
    // 「整体」行也保留：成交人数/首购用户数/复购用户数 跨终端去重，不等于各终端相加（如 12-23 整体 1039 vs 各终端和 1053）
    if (!date || !terminalName || !['全部', '自营', '合作'].includes(sale)) return null;
    const metrics = {};
    for (const k of TERMINAL_METRICS) { const n = num(r[k]); metrics[k] = n === null ? 0 : n; }
    // 老版导出终端构成没有「成交人数」列（只有首购用户数/复购用户数）：成交人数 = 首购 + 复购
    if (r['成交人数'] === undefined || r['成交人数'] === null || r['成交人数'] === '') {
      metrics['成交人数'] = (num(r['首购用户数']) || 0) + (num(r['复购用户数']) || 0);
    }
    return { date, terminal: terminalName, sale, metrics };
  }).filter(Boolean) : [];

  // 品类构成：罗盘导出为层级行（一级~四级类目，未到该层写「全部」），每行 5 个指标
  const category = wb.Sheets['品类构成'] ? toObjects(wb.Sheets['品类构成']).map(r => {
    const date = normDate(r['日期']); if (!date) return null;
    const lv = ['一级类目', '二级类目', '三级类目', '四级类目'].map(k => String(r[k] || '').trim() || '全部');
    if (!lv[0] || lv[0] === '全部') return null;
    return {
      date, l1: lv[0], l2: lv[1], l3: lv[2], l4: lv[3],
      userPay: num(r['用户支付金额']) || 0,
      price: num(r['成交笔单价']),
      cvr: num(r['商品点击-成交转化率（次数）']),
      refund: num(r['退款金额（支付时间）']) || 0,
      refundRate: num(r['退款率（支付时间）']),
    };
  }).filter(Boolean) : [];

  // 价格带构成
  const priceBand = wb.Sheets['价格带构成'] ? toObjects(wb.Sheets['价格带构成']).map(r => {
    const date = normDate(r['日期']); const band = String(r['价格带'] || '').trim();
    if (!date || !band) return null;
    return {
      date, band,
      userPay: num(r['用户支付金额']) || 0,
      price: num(r['成交笔单价']),
      cvr: num(r['商品点击-成交转化率（次数）']),
    };
  }).filter(Boolean) : [];

  // 人群构成：人群类型(首购/复购) × 载体类型(全部/各载体)
  const crowd = wb.Sheets['人群构成'] ? toObjects(wb.Sheets['人群构成']).map(r => {
    const date = normDate(r['日期']);
    const crowdType = String(r['人群类型'] || '').trim();
    const carrierName = String(r['载体类型'] || '').trim() || '全部';
    if (!date || !crowdType) return null;
    return {
      date, crowd: crowdType, carrier: carrierName,
      userPay: num(r['用户支付金额']) || 0,
      people: num(r['成交人数']) || 0,
      orders: num(r['成交订单数']) || 0,
      repurchaseRate: num(r['复购用户复购率']),
    };
  }).filter(Boolean) : [];

  const dates = [...allDates].sort();
  return {
    meta: {
      file,
      fileName: require('path').basename(file).replace(/^p[a-z]{8}__/, ''),
      fetchedAt: new Date().toISOString(),
      rangeStart: dates[0] || null,
      rangeEnd: dates[dates.length - 1] || null,
      days: dates.length,
      dates,
      sheets: Object.keys(wb.Sheets),
    },
    daily,
    carrier,
    account,
    product,
    terminal,
    category,
    priceBand,
    crowd,
    carrierGmv,
  };
}

function pickMetrics(r, keys) {
  const out = {};
  for (const k of keys) if (r[k] !== undefined) out[k] = num(r[k]) ?? r[k];
  return out;
}

/** 区间汇总：把多天指标加总（比例类取加权/最后值） */
/**
 * 指标汇总口径总表（罗盘 58 个成交/退款/结算/曝光/投放指标全覆盖）
 *
 * 这张表是页面「选择列 / 卡片 / 对比」与 Excel 导出的唯一口径来源。
 * 三种聚合方式：
 *   sum   —— 可直接逐日相加的绝对量（金额、单数、件数、人数、次数）
 *   ratio —— 比率/单价，必须用「汇总后的分子 ÷ 汇总后的分母」重算；
 *            逐日相加会放大成 N 倍，绝不能加
 *   none  —— 不可汇总：滚动快照（7日/14日结算）或罗盘不给分子（发货前退款率等）。
 *            只有查单日时才直接取当天原值，多日区间一律留空显示「—」。
 *
 * ratio 的分子分母、以及 sum 名单，全部用罗盘导出逐日值反推验证过
 * （tools/probe-formula3.js，1012 个「店铺×天」样本，按罗盘自身精度全量吻合）。
 */
const METRIC_AGG = {
  // ---- 成交类（可累加）----
  成交金额: { agg: 'sum' },
  平台补贴金额: { agg: 'sum' },
  智能优惠券金额: { agg: 'sum' },
  用户支付金额: { agg: 'sum' },
  成交订单数: { agg: 'sum' },
  成交人数: { agg: 'sum', dedup: true },     // 逐日相加=人次，非区间去重人数
  净成交金额: { agg: 'sum' },
  净成交订单量: { agg: 'sum' },
  达人补贴金额: { agg: 'sum' },
  预售定金: { agg: 'sum' },
  '发货用户支付金额（发货时间）': { agg: 'sum' },
  成交件数: { agg: 'sum' },
  投放贡献成交金额: { agg: 'sum' },

  // ---- 成交类（需重算）----
  客单价: { agg: 'ratio', num: '用户支付金额', den: '成交人数' },
  件单价: { agg: 'ratio', num: '用户支付金额', den: '成交件数' },

  // ---- 退款类（可累加）----
  '退款后用户支付金额（支付时间）': { agg: 'sum' },
  '退款后智能优惠券金额（支付时间）': { agg: 'sum' },
  '退款后电商平台补贴金额（支付时间）': { agg: 'sum' },
  '退款后达人补贴金额（支付时间）': { agg: 'sum' },
  '退款金额（退款时间）': { agg: 'sum' },
  '退款金额（支付时间）': { agg: 'sum' },
  '成交退款金额（退款时间）': { agg: 'sum' },
  '成交退款金额（支付时间）': { agg: 'sum' },
  '退款订单数（退款时间）': { agg: 'sum' },
  '退款订单数（支付时间）': { agg: 'sum' },
  '1小时成交退款金额（支付时间）': { agg: 'sum' },
  '1小时退款订单数（支付时间）': { agg: 'sum' },

  // ---- 退款类（需重算）----
  '退款率（支付时间）': { agg: 'ratio', num: '退款金额（支付时间）', den: '用户支付金额' },
  '1小时成交退款率（支付时间）': { agg: 'ratio', num: '1小时成交退款金额（支付时间）', den: '成交金额' },

  // ---- 退款类（不可汇总：罗盘只给率，不给分子）----
  '两日内发货率': { agg: 'none' },
  '发货前退款率（支付时间）': { agg: 'none' },
  '未收货退款率（支付时间）': { agg: 'none' },
  '已收货退款率（支付时间）': { agg: 'none' },
  '已收货退货退款率（支付时间）': { agg: 'none' },

  // ---- 结算类 ----
  结算金额: { agg: 'sum' },
  '结算金额（退款时间）': { agg: 'sum' },
  // 7日/14日结算是滚动窗口快照，逐日相加会把同一笔结算重复计 7/14 次
  '7日结算金额': { agg: 'none', rolling: true },
  '14日结算金额': { agg: 'none', rolling: true },

  // ---- 流量与转化（可累加）----
  商品曝光人数: { agg: 'sum', dedup: true },
  商品点击人数: { agg: 'sum', dedup: true },
  商品曝光次数: { agg: 'sum' },
  商品点击次数: { agg: 'sum' },

  // ---- 流量与转化（需重算）----
  '商品曝光-点击转化率（人数）': { agg: 'ratio', num: '商品点击人数', den: '商品曝光人数' },
  '商品点击-成交转化率（人数）': { agg: 'ratio', num: '成交人数', den: '商品点击人数' },
  '商品曝光-成交转化率（人数）': { agg: 'ratio', num: '成交人数', den: '商品曝光人数' },
  '商品曝光-点击转化率（次数）': { agg: 'ratio', num: '商品点击次数', den: '商品曝光次数' },
  '商品点击-成交转化率（次数）': { agg: 'ratio', num: '成交订单数', den: '商品点击次数' },
  '商品曝光-成交转化率（次数）': { agg: 'ratio', num: '成交订单数', den: '商品曝光次数' },
  千次曝光用户支付金额: { agg: 'ratio', num: '用户支付金额', den: '商品曝光次数', mul: 1000 },

  // ---- 投放类 ----
  '投放消耗（店铺被投）': { agg: 'sum' },
  '投放消耗（店铺绑定）': { agg: 'sum' },
  投放贡献成交占比: { agg: 'ratio', num: '投放贡献成交金额', den: '成交金额' },
  '投放费比（剔除退款、店铺绑定）': { agg: 'ratio', num: '投放消耗（店铺绑定）', den: '结算金额' },
  '综合费比（剔除退款、店铺绑定）': { agg: 'none' },
  '投放效率（店铺被投）': { agg: 'none' },
  '投放效率（店铺绑定）': { agg: 'none' },
  '全店效率（店铺被投）': { agg: 'none' },
  '全店效率（店铺绑定）': { agg: 'none' },
};

// 派生出来给别处用的索引
const SUMMABLE_METRICS = new Set(
  Object.entries(METRIC_AGG).filter(([, m]) => m.agg === 'sum').map(([k]) => k)
);
const RATIO_METRICS = Object.entries(METRIC_AGG)
  .filter(([, m]) => m.agg === 'ratio')
  .map(([key, m]) => ({ key, ...m }));
const RAW_ONLY_METRICS = Object.entries(METRIC_AGG)
  .filter(([, m]) => m.agg === 'none')
  .map(([k]) => k);

function aggregate(daily, start, end, scope) {
  const dates = Object.keys(daily).filter(d => d >= start && d <= end).sort();
  const sums = {};
  for (const d of dates) {
    const m = (daily[d] || {})[scope];
    if (!m) continue;
    for (const [k, v] of Object.entries(m)) {
      if (typeof v !== 'number' || !isFinite(v)) continue;
      if (SUMMABLE_METRICS.has(k)) sums[k] = (sums[k] || 0) + v;
    }
  }
  const r2 = (n) => Math.round(n * 100) / 100;
  const r6 = (n) => Math.round(n * 1e6) / 1e6;
  const res = {};
  for (const [k, v] of Object.entries(sums)) res[k] = r2(v);

  // 比率/单价/占比类：一律「汇总后的分子 ÷ 汇总后的分母」重算。
  // 逐日相加会放大成 N 倍（N=天数），这是报表最容易出错的地方。
  // 公式见文件顶部 METRIC_AGG，已用 1012 个「店铺×天」样本按罗盘精度全量验证。
  for (const f of RATIO_METRICS) {
    const a = sums[f.num], b = sums[f.den];
    if (a === undefined || !(b > 0)) continue;
    const v = (a / b) * (f.mul || 1);
    if (!Number.isFinite(v)) continue;
    // 率/占比保留 6 位（罗盘自己只到 4 位），金额类单价保留 2 位
    res[f.key] = /率|占比|费比/.test(f.key) ? r6(v) : r2(v);
  }

  // 不可汇总的指标（滚动快照 / 罗盘不给分子）：只有查单日时才是精确值，直接取原值。
  // 多日区间一律不输出，页面会显示「—」并标注原因，绝不拿逐日相加的假值糊过去。
  if (dates.length === 1) {
    const m = (daily[dates[0]] || {})[scope] || {};
    for (const k of RAW_ONLY_METRICS) {
      if (typeof m[k] === 'number' && isFinite(m[k])) res[k] = m[k];
    }
  }

  res.__days = dates.length;
  res.__dates = dates;
  return res;
}

/**
 * 把新抓的数据合并进历史库（累积保存，不覆盖）
 *
 * 合并粒度：日期 → 口径 → 指标
 *   - 新值覆盖同名指标（罗盘会回溯更新退款/结算）
 *   - 但**绝不用新数据的缺失去删除旧数据已有的指标**
 *     （接口补历史只有 14~17 项，导出有 58 项，直接整块替换会丢掉 41 项）
 *
 * @param {object} oldC 旧缓存
 * @param {object} newC 新解析结果
 * @param {object} opt { maxDays }
 */
function mergeInto(oldC, newC, opt = {}) {
  const maxDays = opt.maxDays || 400;
  if (!oldC || !oldC.daily || !Object.keys(oldC.daily).length) return newC;

  // ---- 逐日期、逐口径、逐指标合并 ----
  const daily = {};
  const oldDaily = oldC.daily || {};
  const newDaily = newC.daily || {};
  const dateSet = new Set([...Object.keys(oldDaily), ...Object.keys(newDaily)]);

  for (const d of dateSet) {
    const o = oldDaily[d] || {};
    const n = newDaily[d] || {};
    const scopeSet = new Set([...Object.keys(o), ...Object.keys(n)]);
    const dayObj = {};
    for (const sc of scopeSet) {
      const ov = o[sc] || {};
      const nv = n[sc] || {};
      const mergedScope = { ...ov };
      for (const [k, v] of Object.entries(nv)) {
        // 新数据没值（null/undefined）时保留旧值，避免把明细抹掉
        if (v !== null && v !== undefined) mergedScope[k] = v;
      }
      dayObj[sc] = mergedScope;
    }
    daily[d] = dayObj;
  }

  /**
   * 明细类（载体/账号/商品）按「日期」整体替换，不做 key 级并集。
   *
   * 为什么：罗盘会改写某一天的明细——账号改名、载体归类调整、达人下线、把若干行并进「更多账号」。
   * 只按 key 合并时，新文件里"消失"的那些旧行会一直留在库里，越抓越虚高。
   * 实测（2026-11-04）：10-16 缓存里多出一行 `合作|短视频|更多账号|379`，
   * 而当天原始 xlsx 根本没有这行（原始文件 75 行、缓存 76 行），
   * 直接导致「载体构成合计」比「成交金额」多 379 —— 就是这个 bug。
   * 每天导出的明细本身就是该日的全量，所以重抓某天 = 用新文件的该日行整体覆盖。
   */
  const replaceByDate = (oldRows, newRows) => {
    const dates = new Set((newRows || []).map(r => r.date));
    const kept = (oldRows || []).filter(r => !dates.has(r.date));
    return kept.concat(newRows || []);
  };
  const carrier = replaceByDate(oldC.carrier, newC.carrier);
  const account = replaceByDate(oldC.account, newC.account);
  const product = replaceByDate(oldC.product, newC.product);
  const terminal = replaceByDate(oldC.terminal, newC.terminal);
  const category = replaceByDate(oldC.category, newC.category);
  const priceBand = replaceByDate(oldC.priceBand, newC.priceBand);
  const crowd = replaceByDate(oldC.crowd, newC.crowd);

  // 载体成交金额拆分（罗盘成交概览同源）：按天整体替换，重抓哪天就更新哪天
  const carrierGmv = { ...(oldC.carrierGmv || {}) };
  for (const [d, v] of Object.entries(newC.carrierGmv || {})) {
    if (v) carrierGmv[d] = v;
  }

  const allDates = Object.keys(daily).sort();
  const keep = allDates.slice(-maxDays);
  const keepSet = new Set(keep);
  const dailyK = {};
  for (const d of keep) dailyK[d] = daily[d];
  const byDate = (arr) => arr.filter(r => keepSet.has(r.date));

  return {
    meta: {
      ...newC.meta,
      rangeStart: keep[0] || null,
      rangeEnd: keep[keep.length - 1] || null,
      days: keep.length,
      dates: keep,
      lastFetch: {
        at: newC.meta.fetchedAt,
        rangeStart: newC.meta.rangeStart,
        rangeEnd: newC.meta.rangeEnd,
        fileName: newC.meta.fileName,
      },
      accumulated: true,
    },
    daily: dailyK,
    carrier: byDate(carrier),
    account: byDate(account),
    product: byDate(product),
    terminal: byDate(terminal),
    category: byDate(category),
    priceBand: byDate(priceBand),
    crowd: byDate(crowd),
    carrierGmv: filterGmvByDate(carrierGmv, d => keepSet.has(d)),
  };
}

/** 只保留指定日期区间的数据（用于「自定义抓取范围」） */
function sliceByDate(parsed, start, end) {
  if (!start || !end) return parsed;
  const inRange = (d) => d >= start && d <= end;
  const daily = {};
  for (const [d, v] of Object.entries(parsed.daily || {})) if (inRange(d)) daily[d] = v;
  const dates = Object.keys(daily).sort();
  return {
    ...parsed,
    meta: {
      ...parsed.meta,
      rangeStart: dates[0] || null,
      rangeEnd: dates[dates.length - 1] || null,
      days: dates.length,
      dates,
      slicedTo: { start, end },
    },
    daily,
    carrier: (parsed.carrier || []).filter(r => inRange(r.date)),
    account: (parsed.account || []).filter(r => inRange(r.date)),
    product: (parsed.product || []).filter(r => inRange(r.date)),
    terminal: (parsed.terminal || []).filter(r => inRange(r.date)),
    category: (parsed.category || []).filter(r => inRange(r.date)),
    priceBand: (parsed.priceBand || []).filter(r => inRange(r.date)),
    crowd: (parsed.crowd || []).filter(r => inRange(r.date)),
    carrierGmv: filterGmvByDate(parsed.carrierGmv, inRange),
  };
}
function filterGmvByDate(gmv, inRange) {
  const out = {};
  for (const [d, v] of Object.entries(gmv || {})) if (inRange(d)) out[d] = v;
  return out;
}

/**
 * 对比新旧数据，告诉调用方哪些日期被覆盖、哪些原样保留
 * @returns {{added:number, changed:number, unchanged:number, kept:number, details:Array}}
 */
function diffDates(oldC, newC) {
  const oldD = (oldC && oldC.daily) || {};
  const newD = (newC && newC.daily) || {};
  let added = 0, changed = 0, unchanged = 0;
  const details = [];
  for (const [d, v] of Object.entries(newD)) {
    if (!oldD[d]) {
      added++;
      details.push({ date: d, type: 'new' });
    } else if (JSON.stringify(oldD[d]) !== JSON.stringify(v)) {
      changed++;
      details.push({ date: d, type: 'changed' });
    } else {
      unchanged++;
    }
  }
  const kept = Object.keys(oldD).filter(d => !(d in newD)).length;
  return { added, changed, unchanged, kept, details };
}

// CORE_METRICS 原来只有 26 项，而罗盘导出实际有 58 项。
// 结果：单店明细页能把 58 个指标都勾出来，导出时却被过滤回 26 个，勾了等于没勾。
// 这里补齐到全部指标（保持原 26 项在前，导出列顺序不变，后面追加缺的）。
for (const _k of Object.keys(METRIC_AGG)) {
  if (!CORE_METRICS.includes(_k)) CORE_METRICS.push(_k);
}

module.exports = { parseExport, aggregate, mergeInto, sliceByDate, diffDates, CORE_METRICS, SCOPE_SHEETS, normDate,
  TERMINAL_METRICS, PRODUCT_EXTRA_METRICS,
  METRIC_AGG, SUMMABLE_METRICS, RATIO_METRICS, RAW_ONLY_METRICS };
