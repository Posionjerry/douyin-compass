/**
 * 载体构成表格构造（页面导出 / 离线导出共用）
 *
 * 布局：
 *   单日  → 载体 × 口径（自营 / 达播 / 合计 / 占比）
 *   多日  → 项目 × 日期（自营段 / 达播段 / 带货汇总）
 * 「未归类差额」行由 lib/carrier.js 的对齐逻辑自动带出，这里不做特殊处理。
 */

const { CARRIER_METRICS, RATIO_PIVOT, carrierPivot, carrierMonthlyPivot } = require('./carrier');

const sumOf = (arr) => (arr || []).reduce((a, b) => a + b, 0);
/** 金额统一两位小数，避免浮点累加出现 9948651.769999998 这种尾巴 */
const r2 = (v) => Math.round((Number(v) || 0) * 100) / 100;

/**
 * @param {object} cache 单店缓存
 * @param {string} s 起始日
 * @param {string} e 结束日
 * @param {string} shopName 店铺名（写进标题）
 * @param {string} [metric] 指标，取值见 CARRIER_METRICS，默认成交金额
 * @returns {{aoa:any[][], moneyFrom:number, isPctCol:boolean, dates:string[], empty:boolean,
 *            dupDropped:number, dupAmount:number, align:object|null, metric:string}}
 */
function buildCarrierAoa(cache, s, e, shopName, metric) {
  const mt = CARRIER_METRICS.includes(metric) ? metric : '成交金额';
  const isRatio = !!RATIO_PIVOT[mt];
  const { CARRIERS, data, dates, dupDropped, dupAmount, align } = carrierPivot(cache, s, e, { align: true, metric: mt });
  const aoa = [[`载体构成 · ${shopName}`], [`${s} ~ ${e} · ${dates.length} 天 · ${mt}${isRatio ? '' : ' · 单位：元'}`], []];
  let moneyFrom = 0;

  if (!dates.length) {
    return { aoa, moneyFrom: 0, isPctCol: false, dates, empty: true, dupDropped, dupAmount, align, metric: mt };
  }

  if (dates.length === 1) {
    // 单日：与页面「载体构成（单日）」一致
    const dt = dates[0];
    const o = data[dt] || { 自营: {}, 达播: {} };
    if (isRatio) {
      // 比率口径：每格是「该载体的分子 ÷ 分母」，不能相加，所以不给「合计/占比」两列
      aoa.push(['载体', '自营', '达播']);
      moneyFrom = aoa.length;
      CARRIERS.forEach(c => aoa.push([c,
        (o.自营 || {})[c] === null || (o.自营 || {})[c] === undefined ? null : Number(o.自营[c]),
        (o.达播 || {})[c] === null || (o.达播 || {})[c] === undefined ? null : Number(o.达播[c])]));
    } else {
      const rows = CARRIERS.map(c => {
        const a = r2((o.自营 || {})[c] || 0);
        const b = r2((o.达播 || {})[c] || 0);
        return { c, a, b, all: r2(a + b) };
      });
      const totS = r2(sumOf(rows.map(x => x.a)));
      const totT = r2(sumOf(rows.map(x => x.b)));
      const totAll = r2(totS + totT);
      aoa.push(['载体', '自营', '达播', '合计', '占比']);
      moneyFrom = aoa.length;
      rows.forEach(x => aoa.push([x.c, x.a, x.b, x.all, totAll ? Number((x.all / totAll).toFixed(4)) : 0]));
      aoa.push(['合计', totS, totT, totAll, 1]);
    }
  } else {
    // 多日：与页面「载体成交（按天）」一致（自营 / 达播 / 带货汇总 三段）
    // 合计列紧跟「项目」，和页面一样放最前 —— 几十天铺开后在最右边就得一直横滑
    const th = (ds) => { const p = ds.split('-'); return `${Number(p[1])}/${Number(p[2])}`; };
    aoa.push(isRatio ? ['项目', ...dates.map(th)] : ['项目', '合计', ...dates.map(th)]);
    moneyFrom = aoa.length;
    const line = (label, getter) => {
      const vals = dates.map(getter).map(v => (isRatio ? v : r2(v)));
      aoa.push(isRatio ? [label, ...vals] : [label, r2(sumOf(vals)), ...vals]);
    };
    aoa.push(['自营']);
    if (!isRatio) line('自营合计', dt => sumOf(CARRIERS.map(c => ((data[dt] || {}).自营 || {})[c] || 0)));
    CARRIERS.forEach(c => line('　' + c, dt => ((data[dt] || {}).自营 || {})[c] || 0));
    aoa.push(['达播']);
    if (!isRatio) line('达播合计', dt => sumOf(CARRIERS.map(c => ((data[dt] || {}).达播 || {})[c] || 0)));
    CARRIERS.forEach(c => line('　' + c, dt => ((data[dt] || {}).达播 || {})[c] || 0));
    if (isRatio) {
      aoa.push([]);
      aoa.push([`注：${mt} 是比率，每一格是「当天该载体的分子 ÷ 分母」；比率不能逐日相加，所以没有合计列。`]);
    } else {
      line('带货汇总', dt => {
        const o = data[dt] || {};
        return sumOf(CARRIERS.map(c => (o.自营 || {})[c] || 0)) + sumOf(CARRIERS.map(c => (o.达播 || {})[c] || 0));
      });
      // 罗盘成交概览同区间，放在最下面便于逐日对账（合计必然与「带货汇总」相等）
      aoa.push(['罗盘成交金额']);
      line('全店', dt => (((cache.daily || {})[dt] || {})['全店'] || {})['成交金额'] || 0);
      line('　自营', dt => (((cache.daily || {})[dt] || {})['自营'] || {})['成交金额'] || 0);
      line('　达播', dt => (((cache.daily || {})[dt] || {})['合作(达播)'] || {})['成交金额'] || 0);
    }
  }

  appendCarrierNotes(aoa, { align, dupDropped, dupAmount });

  return { aoa, moneyFrom, isPctCol: dates.length === 1, dates, empty: false, dupDropped, dupAmount, align, metric: mt, isRatio };
}

/**
 * 载体构成导出（按月汇总）：
 * 行 = 载体 × 口径（自营 / 达播 / 带货汇总 / 罗盘成交金额），列 = 月份（YYYY年M月）+ 合计列。
 * 与按天版共用同一套聚合/校准口径；比率指标按「当月分子 ÷ 当月分母」重算。
 */
function buildCarrierMonthlyAoa(cache, s, e, shopName, metric) {
  const mt = CARRIER_METRICS.includes(metric) ? metric : '成交金额';
  const isRatio = !!RATIO_PIVOT[mt];
  const { CARRIERS, data, months, dupDropped, dupAmount, align } = carrierMonthlyPivot(cache, s, e, { metric: mt });
  const aoa = [[`载体构成（按月） · ${shopName}`], [`${s} ~ ${e} · ${months.length} 个月 · ${mt}${isRatio ? '' : ' · 单位：元'}`], []];
  let moneyFrom = 0;
  if (!months.length) {
    return { aoa, moneyFrom: 0, isPctCol: false, dates: [], empty: true, dupDropped, dupAmount, align, metric: mt, isRatio };
  }
  const mh = (ym) => { const [y, m] = ym.split('-'); return `${y}年${Number(m)}月`; };
  aoa.push(isRatio ? ['项目', ...months.map(mh)] : ['项目', '合计', ...months.map(mh)]);
  moneyFrom = aoa.length;
  const line = (label, getter) => {
    const vals = months.map(getter).map(v => (isRatio ? v : r2(v)));
    aoa.push(isRatio ? [label, ...vals] : [label, r2(sumOf(vals)), ...vals]);
  };
  aoa.push(['自营']);
  if (!isRatio) line('自营合计', mo => sumOf(CARRIERS.map(c => ((data[mo] || {}).自营 || {})[c] || 0)));
  CARRIERS.forEach(c => line('　' + c, mo => ((data[mo] || {}).自营 || {})[c] || 0));
  aoa.push(['达播']);
  if (!isRatio) line('达播合计', mo => sumOf(CARRIERS.map(c => ((data[mo] || {}).达播 || {})[c] || 0)));
  CARRIERS.forEach(c => line('　' + c, mo => ((data[mo] || {}).达播 || {})[c] || 0));
  if (isRatio) {
    aoa.push([]);
    aoa.push([`注：${mt} 是比率，每一格是「当月该载体的分子合计 ÷ 分母合计」，不是日比率的平均；比率不加总，所以没有合计列。`]);
  } else {
    line('带货汇总', mo => {
      const o = data[mo] || {};
      return sumOf(CARRIERS.map(c => (o.自营 || {})[c] || 0)) + sumOf(CARRIERS.map(c => (o.达播 || {})[c] || 0));
    });
    // 罗盘成交概览按月同区间合计，方便逐月对账
    const monthSum = (scope, mo) => {
      let t = 0;
      for (const [d, row] of Object.entries(cache.daily || {})) {
        if (d < s || d > e || d.slice(0, 7) !== mo) continue;
        t += Number((((row || {})[scope] || {})['成交金额'])) || 0;
      }
      return t;
    };
    aoa.push(['罗盘成交金额']);
    line('全店', mo => monthSum('全店', mo));
    line('　自营', mo => monthSum('自营', mo));
    line('　达播', mo => monthSum('合作(达播)', mo));
  }

  appendCarrierNotes(aoa, { align, dupDropped, dupAmount });

  return { aoa, moneyFrom, isPctCol: false, dates: months, empty: false, dupDropped, dupAmount, align, metric: mt, isRatio };
}

/** 导出表尾注释：校准/并入商品卡说明 + 改名重复行合并说明（按天版与按月版共用） */
function appendCarrierNotes(aoa, { align, dupDropped, dupAmount }) {
  // 让 Excel 自己解释「为什么合计和罗盘页面完全一致 / 差额是怎么来的」
  if (align && align.days.length) {
    aoa.push([]);
    const t = align.total;
    const cd = align.card || { 自营: 0, 达播: 0 };
    const un = align.unclassified || { 自营: 0, 达播: 0 };
    const fmtD = (v) => (v > 0 ? '+' : '') + (Number(v) || 0).toFixed(2);
    const cardSum = (cd.自营 || 0) + (cd.达播 || 0);
    const unSum = (un.自营 || 0) + (un.达播 || 0);
    aoa.push(['注：本表合计已在有载体数据的日期上与罗盘成交概览对齐（差额 0），载体明细本身未经改动。']);
    aoa.push([`    本区间共 ${align.days.length} 天需要校准：自营 ${fmtD(t.自营)} / 达播 ${fmtD(t.达播)} 元。`]);
    if (Math.abs(cardSum) > 0.005) {
      aoa.push([`    其中 ${fmtD(cardSum)} 元与罗盘「商品卡」的缺口完全一致（同一导出「成交概览」的载体拆分口径），已并入「商品卡」。`]);
    }
    if (Math.abs(unSum) > 0.005) {
      aoa.push([`    其余 ${fmtD(unSum)} 元无法归属到单个载体（源表缺行 /「更多账号」汇总行重复等），单列为「未归类差额」。`]);
      const unDays = align.days.filter(x => Math.abs((x.自营 || 0) - (x.自营入商品卡 || 0)) + Math.abs((x.达播 || 0) - (x.达播入商品卡 || 0)) > 0.005);
      aoa.push(['    未归类差额涉及日期：' + unDays.slice(0, 12).map(x => x.date).join('、') +
        (unDays.length > 12 ? ` 等 ${unDays.length} 天` : '')]);
    }
  }
  if (dupDropped > 0) {
    aoa.push([]);
    aoa.push([`注：罗盘「载体构成」在达人改昵称当天会把同一抖音号按旧昵称+新昵称各导一行（指标完全相同），` +
      `本表已合并 ${dupDropped} 条、共 ${dupAmount.toFixed(2)} 元。`]);
  }
}

/** 给 aoa 套上数字格式（金额 2 位 / 单日占比列百分比 / 比率口径整列百分比） */
function styleCarrierSheet(ws, moneyFrom, isPctCol, dates, isRatio) {
  const XLSX = require('xlsx');
  const range = XLSX.utils.decode_range(ws['!ref']);
  for (let R = moneyFrom - 1; R <= range.e.r; R++) {
    for (let C = 1; C <= range.e.c; C++) {
      const cell = ws[XLSX.utils.encode_cell({ r: R, c: C })];
      if (!cell || typeof cell.v !== 'number') continue;
      cell.z = (isRatio || (isPctCol && C === range.e.c)) ? '0.00%' : '#,##0.00';
    }
  }
  ws['!cols'] = dates.length > 1
    ? [{ wch: 16 }, { wch: 14 }, ...dates.map(() => ({ wch: 12 }))]   // 多日：合计在第 2 列
    : [{ wch: 16 }, ...dates.map(() => ({ wch: 12 })), { wch: 14 }];  // 单日：占比在最后一列
}

module.exports = { buildCarrierAoa, buildCarrierMonthlyAoa, styleCarrierSheet };
