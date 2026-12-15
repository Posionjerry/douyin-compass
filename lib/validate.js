/**
 * 抓取入库前的自动校验。
 *
 * 原则：宁可不入库、报失败，也不要悄悄存一份错数。
 * 全部用「罗盘自己给的数」互相验证，不依赖外部接口：
 *   1) 必须有「全店 / 自营 / 合作(达播)」三口径
 *   2) 三口径可加性：全店 = 自营 + 达播（金额/件数；人数是去重指标，不参与）
 *   3) 核心字段存在、比率在合理范围
 *   4) 商品/直播：表头像正常导出、有数据行，且带的日期就是目标日期（防止抓串）
 */

// 可累加指标（成交人数/曝光人数/点击人数按人去重，不能相加）
const ADDITIVE = [
  '成交金额', '用户支付金额', '净成交金额', '结算金额',
  '平台补贴金额', '智能优惠券金额', '达人补贴金额', '成交订单数',
  '退款金额（支付时间）', '成交退款金额（支付时间）',
];

const money = (n) => (Math.round(n * 100) / 100).toFixed(2);

/** 成交数据（parseExport 的产物） */
function validateSales(parsed) {
  const errs = [];
  const daily = (parsed && parsed.daily) || {};
  const dates = Object.keys(daily);
  if (!dates.length) return { ok: false, errs: ['解析后没有任何日期'] };

  for (const d of dates) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) { errs.push(`日期格式异常：${d}`); continue; }
    const row = daily[d] || {};
    const all = row['全店'];
    if (!all) { errs.push(`${d} 缺「全店」口径`); continue; }
    if (typeof all['成交金额'] !== 'number') errs.push(`${d} 缺成交金额`);
    if (typeof all['用户支付金额'] !== 'number') errs.push(`${d} 缺用户支付金额`);

    const self = row['自营'], coop = row['合作(达播)'];
    if (!self || !coop) { errs.push(`${d} 缺自营/达播口径`); continue; }
    for (const k of ADDITIVE) {
      const a = all[k];
      if (typeof a !== 'number') continue;
      const sum = (self[k] || 0) + (coop[k] || 0);
      if (Math.abs(a - sum) > 0.02) {
        errs.push(`${d}「${k}」三口径对不上：全店 ${money(a)} ≠ 自营+达播 ${money(sum)}`);
      }
    }
    const rate = all['退款率（支付时间）'];
    if (typeof rate === 'number' && (rate < 0 || rate > 1.2)) errs.push(`${d} 退款率异常：${rate}`);
  }
  // 只报前几条，避免日志刷屏
  return { ok: errs.length === 0, errs: errs.slice(0, 5), total: errs.length };
}

/** 商品 / 直播（parseGeneric 的产物） */
function validateExtra(kind, parsed, targetDate) {
  const errs = [];
  const headers = (parsed && parsed.headers) || [];
  const rows = (parsed && parsed.rows) || [];
  if (!rows.length) return { ok: false, empty: true, errs: ['没有数据行'] };
  if (headers.length < 8) errs.push(`表头只有 ${headers.length} 列，不像正常导出`);

  if (kind === 'product' && !headers.some(h => /商品名称|商品编码|商品ID/.test(h))) {
    errs.push('缺少「商品名称/商品编码」列，可能抓到了别的页面');
  }
  if (kind === 'live' && !headers.some(h => /渠道|直播|成交金额|曝光/.test(h))) {
    errs.push('缺少直播相关列，可能抓到了别的页面');
  }

  // 日期归属：单日抓取时，文件自带的统计周期必须就是那一天（防止抓到别的天还存进去）
  if (targetDate) {
    const ci = headers.findIndex(h => /统计周期|日期/.test(h));
    if (ci >= 0) {
      const want = targetDate.replace(/-/g, '/');
      const bad = [...new Set(rows.map(r => String(r[ci] || '').trim()))]
        .filter(v => v && v !== targetDate && !v.startsWith(want) && !v.startsWith(targetDate));
      if (bad.length) errs.push(`文件日期不是 ${targetDate}，而是「${bad.slice(0, 2).join('、')}」`);
    }
  }
  return { ok: errs.length === 0, errs: errs.slice(0, 5), total: errs.length };
}

/** 抛错用：把校验结果变成一句话 */
function describe(res) {
  if (!res || res.ok) return '';
  const more = res.total && res.total > res.errs.length ? `（共 ${res.total} 条）` : '';
  return res.errs.join('；') + more;
}

module.exports = { validateSales, validateExtra, describe, ADDITIVE };
