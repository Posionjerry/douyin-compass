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

/** 某天某口径下，所有真实载体的成交金额合计 */
function sumBucket(bucket) {
  let t = 0;
  for (const c of CARRIERS) t += num((bucket || {})[c]);
  return t;
}

/**
 * 把载体合计对齐到「成交概览」：差额写进 data[date][自营|达播][未归类差额]。
 * 只处理 dates 里的日期（即有载体数据的日期）——没有载体数据的日子本来就不该出现在载体表里，
 * 若强行补一个巨大的负数校准，只会让页面出现看不懂的数。
 *
 * @returns {{days:Array<{date:string,自营:number,达播:number}>, total:{自营:number,达播:number}, amount:number}}
 */
function alignToOverview(cache, data, dates) {
  const daily = (cache && cache.daily) || {};
  const days = [];
  let totS = 0;
  let totT = 0;

  for (const d of dates) {
    const row = daily[d] || {};
    const hasSelf = !!row['自营'];
    const hasTalent = !!row['合作(达播)'];
    const allV = num((row['全店'] || {})['成交金额']);
    const headS = hasSelf ? num((row['自营'] || {})['成交金额']) : allV;
    const headT = hasTalent ? num((row['合作(达播)'] || {})['成交金额']) : Math.max(allV - headS, 0);

    const o = data[d] || (data[d] = { 自营: {}, 达播: {} });
    const dS = r2(headS - sumBucket(o.自营));
    const dT = r2(headT - sumBucket(o.达播));
    if (Math.abs(dS) <= 0.005 && Math.abs(dT) <= 0.005) continue;

    o.自营[UNCLASSIFIED] = r2(num(o.自营[UNCLASSIFIED]) + dS);
    o.达播[UNCLASSIFIED] = r2(num(o.达播[UNCLASSIFIED]) + dT);
    days.push({ date: d, 自营: dS, 达播: dT });
    totS += dS;
    totT += dT;
  }

  return {
    days,
    total: { 自营: r2(totS), 达播: r2(totT) },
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

  const dates = Object.keys(data).sort();
  const aligned = !!(align && dates.length);
  const info = aligned ? alignToOverview(cache, data, dates) : null;

  // 只有真的补过差额，才把「未归类差额」加进载体列表，避免正常区间凭空多一行
  const carriers = [...CARRIERS];
  if (info && info.days.length) carriers.push(UNCLASSIFIED);

  return {
    CARRIERS: carriers,
    data,
    dates,
    dupDropped,
    dupAmount: Math.round(dupAmount * 100) / 100,
    align: info,
    aligned,
    metric,
  };
}

module.exports = { CARRIERS, UNCLASSIFIED, CARRIER_METRICS, RATIO_PIVOT, carrierPivot };
