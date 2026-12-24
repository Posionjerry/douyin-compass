/**
 * 载体构成聚合（页面 / 按天 / 导出共用同一套口径）
 *
 * 为什么这里要「合并重复行」：
 * 罗盘导出「载体构成 / 账号构成」时，如果达人在数据周期内改过昵称，同一个抖音号会在改名
 * 当天按「旧昵称」和「新昵称」各出一行，且各项指标完全一样。实测 2026-10-03
 * ASICS亚瑟士运动鞋服旗舰店，抖音号 78727479804 同时以「阿飞的礼物」和「飞叔的薯」
 * 各记 464 元；而「成交概览 / 合作成交」按抖音号只算一次，于是载体合计比成交概览多 464。
 *
 * 处理：同一次查询里，若「日期 + 自营/达播 + 载体 + 抖音号 + 各项指标」完全相同，只保留第一条。
 * 只影响载体构成；成交概览、汇总、导出明细都不动。
 *
 * 为什么还要「对齐成交概览」：
 * 去重只能解决改名重复。实测库里还有两类源表差异，靠去重解决不了：
 *   1) 载体明细不完整 —— ASICS亚瑟士运动户外专卖店 2026-06-16 当天载体只有 4 行（正常几十行），
 *      合计 7,496，而成交概览自营 24,170，差 -16,674；2026-04-19 同样差 -709。
 *   2) 「更多账号」汇总行与具名达人重叠 —— ASICS亚瑟士跑步旗舰店 2026-10-04 达播多 379。
 * 这两类差额无法从载体表内部还原，只能以「成交概览」为准做校准：
 * 差额单列成「未归类差额」一行/一列（可为负），使合计恒等于罗盘成交金额。
 * 真实载体明细一律不改，校准量单独可见、可追溯。
 */

const CARRIERS = ['直播', '短视频', '商品卡', '图文', '其他'];
/**
 * 罗盘「商品卡载体口径升级」生效日（飞书公告 2026-12-22）：
 *   2027-01-01 00:00 起，原「其他」载体（抖音商城 App / 红果 / 豆包等终端的商品卡成交）并入「商品卡」，
 *   载体分类由 5 类变 4 类（直播 / 短视频 / 图文 / 商品卡）；历史数据不回溯，2026-12-31 及之前仍为旧口径。
 * 处理原则：2026 年（旧日期区间）沿用旧口径展示（「其他」单独列示，即使为 0）；
 *          2027-01-01 起的新口径数据不再显示「其他」行（导出里已并入商品卡）。
 */
const SCALE_START = '2027-01-01';
/** 校准行的名字。页面 / 导出都靠它识别，别随意改 */
const UNCLASSIFIED = '未归类差额';

/**
 * 载体明细里能切换的指标 —— 和罗盘「载体/账号构成 → 指标配置」里那 8 个完全一致，
 * 因为抓取时就是按这 8 列落库的（见 lib/excel.js 的 pickMetrics）。
 * 以后罗盘多给指标，先确认导出里真有这一列，再往这里加。
 */
const CARRIER_METRICS = [
  '成交金额', '用户支付金额', '结算金额',
  '成交退款金额（支付时间）', '退款金额（支付时间）', '退款率（支付时间）',
  '投放消耗（店铺被投）', '投放贡献成交金额',
];
/** 比率类不能逐行相加：先分别累加分子/分母，最后再除 */
const RATIO_PIVOT = { '退款率（支付时间）': ['退款金额（支付时间）', '用户支付金额'] };

/** 用来判「是不是同一行的重复」的指标；只比对金额类，避免浮点/空值干扰 */
const SIG_KEYS = ['成交金额', '用户支付金额', '结算金额', '成交退款金额（支付时间）'];

function metricSig(r) {
  const m = r.metrics || {};
  return SIG_KEYS.map(k => Number(m[k]) || 0).join(',');
}

const num = (v) => {
  const n = Number(v);
  return Number.isFinite(n) ? n : 0;
};
const r2 = (v) => Math.round(num(v) * 100) / 100;

/** 区间内是否真的存在「其他」载体数据（旧口径明细行或概览拆分任一非零） */
function hasOtherCarrier(cache, s, e) {
  for (const r of (cache && cache.carrier) || []) {
    if (r.carrier !== '其他' || r.date < s || r.date > e) continue;
    const m = r.metrics || {};
    for (const v of Object.values(m)) if (Number(v)) return true;
  }
  const g = (cache && cache.carrierGmv) || {};
  for (const [d, byScope] of Object.entries(g)) {
    if (d < s || d > e) continue;
    for (const sc of Object.values(byScope || {})) {
      if (sc && Number(sc['其他'])) return true;
    }
  }
  return false;
}

/** 日期范围落在哪个口径：old=2027-01-01 前旧口径；new=全在 2027-01-01 起新口径；mixed=跨切换日（date/month 键都接受） */
function carrierScaleOf(dates) {
  const ds = (dates || []).map(x => { const t = String(x || ''); return t.length === 7 ? t + '-01' : t; }).filter(Boolean).sort();
  if (!ds.length) return '';
  const hasOld = ds[0] < SCALE_START;
  const hasNew = ds[ds.length - 1] >= SCALE_START;
  return hasOld && hasNew ? 'mixed' : (hasNew ? 'new' : 'old');
}

/**
 * 实际展示的载体列表：
 *   旧口径（含跨口径区间）→ 5 类全显示（2026 年数据沿用旧口径，「其他」即使为 0 也保留原样）；
 *   纯新口径 → 4 类（不显示「其他」）；若新导出里意外还带「其他」数据则保留，避免把数据藏掉。
 */
function carriersListFor(cache, s, e, dates) {
  const scale = carrierScaleOf(dates);
  const keepOther = scale !== 'new' || hasOtherCarrier(cache, s, e);
  return CARRIERS.filter(c => c !== '其他' || keepOther);
}

/** 某天某口径下，所有真实载体的成交金额合计 */
function sumBucket(bucket) {
  let t = 0;
  for (const c of CARRIERS) t += num((bucket || {})[c]);
  return t;
}

/**
 * 把载体合计对齐到「成交概览」。
 *
 * 校准差额的归属规则（2026-12-18 用户要求，全量历史验证 1079/1079 天成立）：
 *   罗盘导出的「载体构成」源表偶尔缺掉商品卡的明细行，而同一份导出的
 *   「成交概览 / 自营成交 / 合作成交」sheet 里本来就按载体类型给了商品卡成交金额
 *   （投放时段=不限，解析进 cache.carrierGmv）。
 *   因此当某天差额正好等于「罗盘商品卡 − 本表商品卡」时，把差额直接补进「商品卡」；
 *   不等（或没有载体拆分可对照）时才单列「未归类差额」。
 * 两种处理都保证「自营 / 达播合计 = 罗盘成交概览」，载体明细本身不改。
 *
 * @returns {{days:Array<{date:string,自营:number,达播:number,自营入商品卡:number,达播入商品卡:number}>,
 *            total:{自营:number,达播:number}, card:{自营:number,达播:number},
 *            unclassified:{自营:number,达播:number}, amount:number}}
 */
function alignToOverview(cache, data, dates) {
  const daily = (cache && cache.daily) || {};
  const gmvAll = (cache && cache.carrierGmv) || {};
  const days = [];
  let totS = 0, totT = 0, cardS = 0, cardT = 0;

  for (const d of dates) {
    const row = daily[d] || {};
    const hasSelf = !!row['自营'];
    const hasTalent = !!row['合作(达播)'];
    const allV = num((row['全店'] || {})['成交金额']);
    const headS = hasSelf ? num((row['自营'] || {})['成交金额']) : allV;
    const headT = hasTalent ? num((row['合作(达播)'] || {})['成交金额']) : Math.max(allV - headS, 0);

    const o = data[d] || (data[d] = { 自营: {}, 达播: {} });
    o.自营 = o.自营 || {};
    o.达播 = o.达播 || {};
    const dS = r2(headS - sumBucket(o.自营));
    const dT = r2(headT - sumBucket(o.达播));
    if (Math.abs(dS) <= 0.005 && Math.abs(dT) <= 0.005) continue;

    const od = gmvAll[d] || {};
    /**
     * 把一天一个口径的差额落账：
     * - 罗盘概览的载体拆分与成交概览合计一致，且 商品卡拆分 − 本表商品卡 == 差额 → 补进商品卡
     * - 否则 → 补进「未归类差额」
     */
    const apply = (scopeKey, diff, bucket, head) => {
      if (Math.abs(diff) <= 0.005) return 0;
      let toCard = 0;
      const ov = od[scopeKey];
      if (ov && typeof ov['商品卡'] === 'number' && typeof ov['全部'] === 'number'
          && Math.abs(ov['全部'] - head) <= 0.05) {
        const cardGap = r2(ov['商品卡'] - (Number(bucket['商品卡']) || 0));
        if (Math.abs(cardGap - diff) <= 0.05) toCard = diff;
      }
      if (toCard) {
        bucket['商品卡'] = r2((Number(bucket['商品卡']) || 0) + toCard);
      } else {
        bucket[UNCLASSIFIED] = r2(num(bucket[UNCLASSIFIED]) + diff);
      }
      return toCard;
    };

    const cS = apply('自营', dS, o.自营, headS);
    const cT = apply('合作(达播)', dT, o.达播, headT);
    days.push({ date: d, 自营: dS, 达播: dT, 自营入商品卡: cS, 达播入商品卡: cT });
    totS += dS;
    totT += dT;
    cardS += cS;
    cardT += cT;
  }

  return {
    days,
    total: { 自营: r2(totS), 达播: r2(totT) },
    card: { 自营: r2(cardS), 达播: r2(cardT) },
    unclassified: { 自营: r2(totS - cardS), 达播: r2(totT - cardT) },
    amount: r2(Math.abs(totS) + Math.abs(totT)),
  };
}

/**
 * @param {object} cache 单店缓存（含 carrier / daily）
 * @param {string} s 起始日 YYYY-MM-DD
 * @param {string} e 结束日 YYYY-MM-DD
 * @param {{align?:boolean, metric?:string}} [opts]
 *        align=true 时把差额补成「未归类差额」，使合计 = 成交概览（只对「成交金额」有意义）；
 *        metric 决定摊开哪个指标，取值见 CARRIER_METRICS
 * @returns {{CARRIERS:string[], data:object, dates:string[], dupDropped:number, dupAmount:number,
 *            align:({days:Array,total:object,amount:number}|null), aligned:boolean, metric:string}}
 */
function carrierPivot(cache, s, e, opts) {
  const metric = (opts && opts.metric) || '成交金额';
  // 对齐成交概览只对「成交金额」成立：别的指标没有可对齐的基准，硬补会造出看不懂的数
  const align = !!(opts && opts.align) && metric === '成交金额';
  const ratio = RATIO_PIVOT[metric] || null;
  const data = {};   // { date: { 自营: {carrier:v}, 达播: {carrier:v} } }
  const den = {};    // 比率口径专用：分母（用户支付金额等）
  const seen = new Set();
  let dupDropped = 0;
  let dupAmount = 0;

  for (const r of (cache && cache.carrier) || []) {
    if (r.date < s || r.date > e) continue;
    if (!CARRIERS.includes(r.carrier)) continue;
    const m = r.metrics || {};
    // 比率口径先累加分子；普通指标直接取这一列
    const v = ratio ? (Number(m[ratio[0]]) || 0) : (Number(m[metric]) || 0);
    const dv = ratio ? (Number(m[ratio[1]]) || 0) : 0;
    if (!v && !dv) continue;

    // 同一抖音号在改名当天会被罗盘导出两次，指标完全一致 → 只算一次。
    // 注意：必须拿「去掉店名前缀后的真实抖音号」判断非空 —— 商品卡的渠道来源
    // （通用功能/顶tab聚合/分享/收藏…）本身没有抖音号，多店合并时若留下前缀，
    // 它们会被当成「同一个空号」误去重，丢掉一条真实的渠道金额（2026-12-07 实测）。
    const idRaw = String(r.douyinId || '').split('\u0001').pop().trim();
    if (idRaw) {
      const sig = [r.date, r.scope, r.carrier, r.douyinId, metricSig(r)].join('\u0001');
      if (seen.has(sig)) {
        dupDropped += 1;
        dupAmount += v;
        continue;
      }
      seen.add(sig);
    }

    data[r.date] = data[r.date] || { 自营: {}, 达播: {} };
    const bucket = r.scope === '自营' ? data[r.date].自营 : data[r.date].达播;
    bucket[r.carrier] = (bucket[r.carrier] || 0) + v;
    if (ratio) {
      den[r.date] = den[r.date] || { 自营: {}, 达播: {} };
      const db = r.scope === '自营' ? den[r.date].自营 : den[r.date].达播;
      db[r.carrier] = (db[r.carrier] || 0) + dv;
    }
  }

  // 比率口径收尾：分子 ÷ 分母，分母为 0 时给 null（页面显示「—」，不是 0%）
  if (ratio) {
    for (const d of Object.keys(data)) {
      for (const sc of ['自营', '达播']) {
        for (const c of Object.keys(data[d][sc] || {})) {
          const a = data[d][sc][c];
          const b = ((den[d] || {})[sc] || {})[c] || 0;
          data[d][sc][c] = b > 0 ? Math.round((a / b) * 1e6) / 1e6 : null;
        }
      }
    }
  }

  let dates = Object.keys(data).sort();
  let aligned = false;
  let info = null;
  if (align) {
    // 对齐日期网格 = 有载体明细的日期 ∪ 区间内成交概览有成交的日期。
    // 以前只用「有载体明细的日期」：某些天载体明细整行为空/全 0 会被成交金额过滤掉，
    // 这些天只在「罗盘成交金额」里出现 → 带货汇总比罗盘少（2026-12-23 实测：3 家小店少 9,678 元）。
    // 这些天如果有 carrierGmv（成交概览自带载体拆分），alignToOverview 会把差额归到对应载体；
    // 拆分正好等于商品卡缺口就并入商品卡；否则才单列未归类差额。
    const daily = (cache && cache.daily) || {};
    const gridSet = new Set(dates);
    // 只在「载体数据覆盖的日期范围」内补齐：不能把还没抓过载体构成的历史日期（如 2025-09 之前）
    // 也当成缺失日灌进载体表，否则会把旧成交全部算成未归类/商品卡。
    const carDates = ((cache && cache.carrier) || []).map((r) => String((r && r.date) || '')).filter(Boolean).sort();
    const minCar = carDates[0] || '';
    const maxCar = carDates[carDates.length - 1] || '';
    if (minCar && maxCar) {
      for (const [d, row] of Object.entries(daily)) {
        if (d < s || d > e) continue;
        if (d < minCar || d > maxCar) continue;
        const r0 = row || {};
        const allV = num((r0['全店'] || {})['成交金额']);
        const selfV = num((r0['自营'] || {})['成交金额']);
        const talV = num((r0['合作(达播)'] || {})['成交金额']);
        if (allV || selfV || talV) gridSet.add(d);
      }
    }
    if (gridSet.size) {
      info = alignToOverview(cache, data, [...gridSet].sort());
      dates = Object.keys(data).sort();
      aligned = true;
    }
  }

  // 只有还有真正的「未归类差额」时才把它加进载体列表：
  // 差额全部归进商品卡时，表里不应该凭空多一行空的「未归类差额」。
  // 「其他」按口径决定：新口径（2027-01-01 起）原其他已并入商品卡，不再单列。
  const scale = carrierScaleOf(dates);
  const carriers = carriersListFor(cache, s, e, dates);
  if (info) {
    let hasUn = false;
    for (const d of dates) {
      for (const sc of ['自营', '达播']) {
        if (Math.abs(num(((data[d] || {})[sc] || {})[UNCLASSIFIED])) > 0.005) hasUn = true;
      }
    }
    if (hasUn) carriers.push(UNCLASSIFIED);
  }

  return {
    CARRIERS: carriers,
    data,
    dates,
    scale,
    dupDropped,
    dupAmount: Math.round(dupAmount * 100) / 100,
    align: info,
    aligned,
    metric,
  };
}

/**
 * 按月汇总载体构成（导出「按月」用）
 *
 * 口径：
 * - 可加指标（成交金额 / 用户支付金额 / 投放消耗等）：先按天算好（沿用成交概览校准与商品卡归并），
 *   再把同月各天相加 —— 所以月合计 = 该月各天合计之和，和页面按天数据完全对得上。
 * - 比率指标（退款率）：必须用「当月分子合计 ÷ 当月分母合计」重算，不能把日比率相加或取平均。
 *
 * 返回结构与 carrierPivot 一致，只是 data/dates 的键从「日期」换成「YYYY-MM」。
 */
function carrierMonthlyPivot(cache, s, e, opts) {
  const metric = (opts && opts.metric) || '成交金额';
  const ratio = RATIO_PIVOT[metric] || null;

  if (ratio) {
    const acc = {};   // month -> 自营/达播 -> carrier -> { num, den }
    const seen = new Set();
    let dupDropped = 0;
    let dupAmount = 0;
    for (const r of (cache && cache.carrier) || []) {
      if (r.date < s || r.date > e) continue;
      if (!CARRIERS.includes(r.carrier)) continue;
      const m = r.metrics || {};
      const v = Number(m[ratio[0]]) || 0;
      const dv = Number(m[ratio[1]]) || 0;
      if (!v && !dv) continue;
      // 去重规则与 carrierPivot 保持一致：同抖音号改名重复行只留第一条
      const idRaw = String(r.douyinId || '').split('\u0001').pop().trim();
      if (idRaw) {
        const sig = [r.date, r.scope, r.carrier, r.douyinId, metricSig(r)].join('\u0001');
        if (seen.has(sig)) { dupDropped += 1; dupAmount += v; continue; }
        seen.add(sig);
      }
      const mo = r.date.slice(0, 7);
      const sc = r.scope === '自营' ? '自营' : '达播';
      acc[mo] = acc[mo] || { 自营: {}, 达播: {} };
      const cell = acc[mo][sc][r.carrier] = acc[mo][sc][r.carrier] || { num: 0, den: 0 };
      cell.num += v;
      cell.den += dv;
    }
    const months = Object.keys(acc).sort();
    const data = {};
    for (const mo of months) {
      const out = { 自营: {}, 达播: {} };
      for (const sc of ['自营', '达播']) {
        for (const c of Object.keys(acc[mo][sc] || {})) {
          const { num: n, den: d } = acc[mo][sc][c];
          out[sc][c] = d > 0 ? Math.round((n / d) * 1e6) / 1e6 : null;
        }
      }
      data[mo] = out;
    }
    return {
      CARRIERS: carriersListFor(cache, s, e, months), data, dates: months, months,
      scale: carrierScaleOf(months),
      dupDropped, dupAmount: Math.round(dupAmount * 100) / 100,
      align: null, aligned: false, metric,
    };
  }

  const p = carrierPivot(cache, s, e, { align: true, metric });
  const months = [...new Set(p.dates.map(d => d.slice(0, 7)))].sort();
  const data = {};
  for (const mo of months) data[mo] = { 自营: {}, 达播: {} };
  for (const d of p.dates) {
    const mo = d.slice(0, 7);
    const day = p.data[d] || {};
    for (const sc of ['自营', '达播']) {
      const src = day[sc] || {};
      const dst = data[mo][sc];
      for (const [k, v] of Object.entries(src)) {
        if (typeof v === 'number') dst[k] = r2((dst[k] || 0) + v);
      }
    }
  }
  return {
    CARRIERS: p.CARRIERS, data, dates: months, months,
    scale: carrierScaleOf(months),
    dupDropped: p.dupDropped, dupAmount: p.dupAmount,
    align: p.align, aligned: p.aligned, metric,
  };
}

module.exports = { CARRIERS, UNCLASSIFIED, CARRIER_METRICS, RATIO_PIVOT, SCALE_START, carrierScaleOf, carriersListFor, hasOtherCarrier, carrierPivot, carrierMonthlyPivot };
