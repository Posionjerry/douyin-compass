/**
 * 飞瓜导出：完整指标版
 *
 * 逐场明细，一行一场，把飞瓜快照里的全部指标都导出来：
 * 交易(16) / 流量互动(16) / 千川投放(9) / 商品汇总(4) / 基础信息(9)。
 * 金额原始单位是「分」→ 导出时 /100 变元；比率原始是放大 100 倍的整数 → /100 变百分比。
 * 没采集到的场次：数值列写「未抓到数据」，不写 0。
 */
const XLSX = require('xlsx');

const ND = '未抓到数据';
const p2 = (n) => String(n).padStart(2, '0');

function fmtDT(ts){
  if (!ts) return '';
  const d = new Date(ts);
  return d.getFullYear() + '-' + p2(d.getMonth() + 1) + '-' + p2(d.getDate())
    + ' ' + p2(d.getHours()) + ':' + p2(d.getMinutes());
}
const yuan = (v) => Math.round(Number(v || 0)) / 100;
const pct = (v) => Number(v || 0) / 100;   // 飞瓜比率字段是 2558 = 25.58%

// [表头, 来源, 原始字段, 类型]  类型：money / pct / num / text / dt / hours / bool
const COLS = [
  // ---- 基础 ----
  ['店铺',          'meta',      'shopName',               'text'],
  ['日期(开播日)',  'meta',      'day',                    'text'],
  ['开播时间',      'meta',      'startTime',              'dt'],
  ['下播时间',      'meta',      'endTime',                'dt'],
  ['时长(小时)',    'meta',      'duration',               'hours'],
  ['直播间ID',      'meta',      'roomId',                 'text'],
  ['直播标题',      'meta',      'title',                  'text'],
  ['直播状态',      'meta',      'status',                 'text'],
  ['快照抓取时间',  'meta',      'fetchedAt',              'text'],

  // ---- 交易（business 全字段）----
  ['GMV(元)',              'business', 'total_pay_order_gmv',       'money'],
  ['创建订单数',            'business', 'total_create_order_num',    'num'],
  ['支付订单数',            'business', 'total_pay_order_num',       'num'],
  ['支付人数',              'business', 'pay_ucnt',                  'num'],
  ['客单价(元)',            'business', 'atv',                       'money'],
  ['千次展现交易额GPM(元)', 'business', 'gpm',                       'money'],
  ['每订单花费CPO(元)',     'business', 'cpo',                       'money'],
  ['每客户几单OPC',         'business', 'opc',                       'num'],
  ['发货前退款(元)',        'business', 'before_product_refund_amount', 'money'],
  ['发货后退款(元)',        'business', 'after_product_refund_amount',  'money'],
  ['商品曝光人数',          'business', 'total_product_show_uv',     'num'],
  ['商品曝光次数',          'business', 'total_product_show_num',    'num'],
  ['商品点击人数',          'business', 'total_product_click_uv',    'num'],
  ['商品点击次数',          'business', 'total_product_click_num',   'num'],
  ['商品支付人数',          'business', 'total_product_pay_uv',      'num'],
  ['商品销量',              'business', 'total_product_sales_num',   'num'],

  // ---- 流量与互动（baseinfo 全字段）----
  ['直播间曝光次数',        'baseinfo', 'room_show_pv',              'num'],
  ['直播间曝光人数',        'baseinfo', 'room_show_uv',              'num'],
  ['观看人次',              'baseinfo', 'room_watch_pv',             'num'],
  ['观看人数',              'baseinfo', 'room_watch_uv',             'num'],
  ['平均在线人数',          'baseinfo', 'avg_online_uv',             'num'],
  ['最高在线人数',          'baseinfo', 'max_online_uv',             'num'],
  ['平均观看时长(秒)',      'baseinfo', 'avg_watch_duration',        'num'],
  ['新增粉丝',              'baseinfo', 'incr_fans_num',             'num'],
  ['新增粉丝团',            'baseinfo', 'incr_fans_club_num',        'num'],
  ['新增点赞',              'baseinfo', 'incr_like_num',             'num'],
  ['新增弹幕',              'baseinfo', 'incr_comment_num',          'num'],
  ['分享次数',              'baseinfo', 'share_num',                 'num'],
  ['打赏次数',              'baseinfo', 'send_gift_num',             'num'],
  ['离场人数',              'baseinfo', 'leave_live_num',            'num'],
  ['老粉丝成交占比(%)',     'baseinfo', 'old_fans_pay_ucnt_ratio',   'pct'],
  ['观看互动率(%)',         'baseinfo', 'watch_interact_ucnt_ratio', 'pct'],

  // ---- 千川投放（ad 全字段）----
  ['广告主ID',              'ad', 'advertiser_id',                   'text'],
  ['千川消耗(元)',          'ad', 'stat_cost',                       'money'],
  ['千川成交GMV(元)',       'ad', 'total_pay_order_gmv_for_roi2',    'money'],
  ['千川成交订单数',        'ad', 'total_pay_order_count_for_roi2',  'num'],
  ['千川ROI',               'ad', '__roi',                          'roi'],
  ['预支付订单数',          'ad', 'total_prepay_order_count_for_roi2', 'num'],
  ['预支付GMV(元)',         'ad', 'total_prepay_order_gmv_for_roi2', 'money'],
  ['未完成订单GMV(元)',     'ad', 'total_unfinished_estimate_order_gmv_for_roi2', 'money'],
  ['支付订单优惠券(元)',    'ad', 'total_pay_order_coupon_amount_for_roi2', 'money'],
  ['含券支付GMV(元)',       'ad', 'total_pay_order_gmv_include_coupon_for_roi2', 'money'],

  // ---- 商品汇总 ----
  ['商品总数',              'products', 'count',                     'num'],
  ['有成交商品数',          'products', 'sold',                      'num'],
  ['商品明细GMV合计(元)',   'products', 'gmv',                       'money'],
  ['数据说明',              'meta',     'note',                      'text']
];

function isEmptyRoom(r){
  const b = r.business || {}, i = r.baseinfo || {}, a = r.ad || {};
  // 不能只看 GMV/观看人数/商品：这些为 0 但在线、观看人次、点赞等有值时仍是真实数据
  const biz = ['total_pay_order_gmv', 'total_pay_order_num', 'pay_ucnt', 'gpm', 'total_product_show_uv',
    'total_product_show_num', 'total_product_click_uv', 'total_product_click_num', 'total_product_pay_uv', 'total_product_sales_num'];
  const flow = ['room_watch_uv', 'room_watch_pv', 'room_show_uv', 'room_show_pv', 'avg_online_uv',
    'max_online_uv', 'avg_watch_duration', 'incr_fans_num', 'incr_like_num', 'incr_comment_num',
    'leave_live_num', 'share_num', 'send_gift_num'];
  const has = (o, keys) => !!o && keys.some((k) => (o[k] || 0) > 0);
  return !has(b, biz) && !has(i, flow) && !has(a, ['stat_cost', 'total_pay_order_gmv_for_roi2'])
    && !(Array.isArray(r.products) && r.products.length);
}

function cellValue(r, col, empty){
  const [name, src, field, type] = col;
  if (empty){
    // 基础信息/状态照常给；指标类一律写「未抓到数据」
    if (src === 'meta' && ['shopName', 'day', 'startTime', 'endTime', 'duration', 'roomId', 'title', 'status', 'fetchedAt'].includes(field)){
      // 下面统一处理
    } else {
      return ND;
    }
  }
  if (src === 'meta'){
    if (field === 'startTime' || field === 'endTime') return fmtDT(r[field]);
    if (field === 'duration') return r.duration ? Math.round(r.duration / 3600 * 100) / 100 : '';
    if (field === 'fetchedAt') return r.fetchedAt ? new Date(r.fetchedAt).toLocaleString('zh-CN') : '';
    if (field === 'note') return empty ? '飞瓜未采集到本场数据（重抓仍为空），不代表该场没有成交' : '';
    return r[field] == null ? '' : r[field];
  }
  if (src === 'products'){
    const p = Array.isArray(r.products) ? r.products : [];
    if (field === 'count') return p.length;
    if (field === 'sold') return p.filter((x) => (x.pay_order_gmv || 0) > 0).length;
    if (field === 'gmv') return yuan(p.reduce((s, x) => s + (x.pay_order_gmv || 0), 0));
    return '';
  }
  const o = r[src] || {};
  if (field === '__roi'){
    const cost = o.stat_cost || 0;
    return cost ? Math.round(o.total_pay_order_gmv_for_roi2 / cost * 100) / 100 : '';
  }
  if (o[field] === undefined || o[field] === null) return '';
  if (type === 'money') return yuan(o[field]);
  if (type === 'pct') return pct(o[field]);
  if (type === 'roi') return o[field];
  return o[field];
}

// 区间汇总口径：与页面「按天汇总 / 按店铺汇总」完全一致
// 金额仍以「分」累加，导出时再 /100；平均在线按各场时长加权；客单价、ROI 用合计重算。
function aggRooms(rooms){
  const m = { cnt: 0, nd: 0, durSec: 0, gmv: 0, order: 0, payUcnt: 0, watch: 0, cost: 0,
    adGmv: 0, _wOnline: 0, _wDur: 0, allNd: true };
  for (const r of rooms){
    const b = r.business || {}, i = r.baseinfo || {}, a = r.ad || {};
    m.cnt++;
    m.durSec += r.duration || 0;
    if (!isEmptyRoom(r)) m.allNd = false;
    m.gmv += b.total_pay_order_gmv || 0;
    m.order += b.total_pay_order_num || 0;
    m.payUcnt += b.pay_ucnt || 0;
    m.watch += i.room_watch_uv || 0;
    m.cost += a.stat_cost || 0;
    m.adGmv += a.total_pay_order_gmv_for_roi2 || 0;
    m._wOnline += (i.avg_online_uv || 0) * (r.duration || 0);
    m._wDur += r.duration || 0;
  }
  m.hours = Math.round(m.durSec / 36) / 100;   // 秒 → 小时，保留 2 位
  m.avgOnline = m._wDur ? Math.round(m._wOnline / m._wDur) : 0;
  m.atv = m.order ? m.gmv / m.order : null;
  m.roi = m.cost ? m.gmv / m.cost : null;
  return m;
}

// 汇总表：一天一行 或 一店一行，末尾带合计行
function buildAggSheet(list, sort){
  const byShop = sort === 'shopTotal';
  const keyOf = byShop ? ((r) => r.shopName || '—') : ((r) => r.day || '—');
  const map = new Map();
  for (const r of list){
    const k = keyOf(r);
    if (!map.has(k)) map.set(k, []);
    map.get(k).push(r);
  }
  const rows = [...map.entries()].map(([k, arr]) => ({ k, a: aggRooms(arr) }));
  rows.sort((x, y) => byShop
    ? x.k.localeCompare(y.k, 'zh-CN')
    : (x.k < y.k ? 1 : x.k > y.k ? -1 : 0));

  const head = [byShop ? '店铺' : '日期', '场次', '时长(小时)', 'GMV(元)', '支付订单数', '支付人数',
    '客单价(元)', '观看人数', '平均在线人数', '千川消耗(元)', 'ROI'];
  const aoa = [head];
  const push = (label, a) => {
    const nd = a.allNd;
    aoa.push([
      label,
      a.cnt,
      a.hours,
      nd ? ND : yuan(a.gmv),
      nd ? ND : a.order,
      nd ? ND : a.payUcnt,
      nd ? ND : (a.atv == null ? '' : Math.round(a.atv) / 100),
      nd ? ND : a.watch,
      nd ? ND : a.avgOnline,
      nd ? ND : yuan(a.cost),
      a.roi == null ? '' : Math.round(a.roi * 100) / 100
    ]);
  };
  for (const x of rows) push(x.k, x.a);
  const tot = aggRooms(list);
  aoa.push(['合计', tot.cnt, tot.hours, yuan(tot.gmv), tot.order, tot.payUcnt,
    tot.atv == null ? '' : Math.round(tot.atv) / 100, tot.watch, tot.avgOnline, yuan(tot.cost),
    tot.roi == null ? '' : Math.round(tot.roi * 100) / 100]);

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = head.map((h, idx) => ({ wch: idx === 0 ? 28 : Math.max(12, Math.min(20, h.length * 2 + 2)) }));
  ws['!freeze'] = { xSplit: 0, ySplit: 1 };
  return { ws, tot, head };
}

/**
 * @param rooms 原始快照数组（lib/feigua.js 的 allRooms()）
 * @param opt {start,end,sort}
 */
function build(rooms, opt){
  opt = opt || {};
  const list = rooms.slice();
  if (opt.sort === 'shop' || opt.sort === 'shopTotal'){
    list.sort((a, b) => {
      const an = a.shopName || '', bn = b.shopName || '';
      return an === bn ? b.startTime - a.startTime : an.localeCompare(bn, 'zh-CN');
    });
  } else {
    list.sort((a, b) => b.startTime - a.startTime);
  }

  const head = COLS.map((c) => c[0]);
  const aoa = [head];
  const tot = { cnt: 0, nd: 0, gmv: 0, order: 0, payUcnt: 0, cost: 0, watch: 0, adGmv: 0 };
  const sums = {};

  for (const r of list){
    const empty = isEmptyRoom(r);
    const row = COLS.map((c) => cellValue(r, c, empty));
    aoa.push(row);
    tot.cnt++;
    if (empty){ tot.nd++; continue; }
    const b = r.business || {}, i = r.baseinfo || {}, a = r.ad || {};
    tot.gmv += b.total_pay_order_gmv || 0;
    tot.order += b.total_pay_order_num || 0;
    tot.payUcnt += b.pay_ucnt || 0;
    tot.cost += a.stat_cost || 0;
    tot.watch += i.room_watch_uv || 0;
    tot.adGmv += a.total_pay_order_gmv_for_roi2 || 0;
    COLS.forEach((c, idx) => {
      // 可累加：金额、计数、小时数；比率/ROI/客单价/在线均值不参与合计
      if (!['money', 'num', 'hours'].includes(c[3])) return;
      const v = row[idx];
      if (typeof v === 'number') sums[idx] = (sums[idx] || 0) + v;
    });
  }

  // 合计行：只累加有数据场次；比率/均值类不求和（会误导）
  const totalRow = head.map((h, idx) => {
    if (idx === 0) return `合计（不含未抓到数据的场次）`;
    if (idx === head.length - 1) return `${tot.cnt} 场，其中 ${tot.nd} 场无数据`;
    const col = COLS[idx];
    if (['money', 'num', 'hours'].includes(col[3]) && sums[idx] != null){
      // 消除浮点累加噪声（703626654.4100004 → 703626654.41）
      return Math.round(sums[idx] * 100) / 100;
    }
    return '';
  });
  aoa.push(totalRow);

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = head.map((h, idx) => {
    if (idx === 0 || h === '直播标题') return { wch: 28 };
    if (h === '数据说明') return { wch: 36 };
    if (h === '快照抓取时间' || h === '开播时间' || h === '下播时间') return { wch: 20 };
    if (h === '直播间ID' || h === '广告主ID') return { wch: 21 };
    return { wch: Math.max(12, Math.min(22, h.length * 2 + 2)) };
  });
  ws['!freeze'] = { xSplit: 0, ySplit: 1 };

  // 当前视图是「按天汇总 / 按店铺汇总」时，第一张表就出汇总表（与页面看到的完全一致），
  // 逐场明细保留为第二张表，想看原始场次照样有。
  const aggMode = opt.sort === 'dayTotal' || opt.sort === 'shopTotal';
  const agg = aggMode ? buildAggSheet(list, opt.sort) : null;

  const noteRows = [
    ['飞瓜直播数据 · 全量指标版 · 说明'],
    ['数据来源', '飞瓜智投（第三方），不是抖店罗盘官方数据'],
    ['统计口径', '按「单场直播」统计；同一天同一家店开播多场会各占一行。罗盘按「自然日」统计，两者对不上是正常的。'],
    ['使用建议', '成交、退款、结算以抖店罗盘为准；飞瓜只用于看曝光/观看/在线/千川投放/单场商品结构。'],
    ['金额单位', '所有金额列为「元」，已将飞瓜原始的「分」除以 100。'],
    ['比率单位', '列名带 (%) 的字段是百分比；飞瓜原始值放大 100 倍（2558 = 25.58%），已换算。'],
    ['时长单位', '「时长(小时)」是小数小时（5.68 = 5 小时 41 分），可直接计算。'],
    ['商品明细GMV', '「商品明细GMV合计」是本场所有商品的 pay_order_gmv 加总，可与「GMV(元)」核对，两者应一致。'],
    ['未抓到的场次', '指标列显示「未抓到数据」的是飞瓜自己没采集到（重抓仍为空），不代表该场没有成交。'],
    ['合计行', '合计只累加有数据的场次；比率、客单价、ROI、在线人数等均值类指标不求和，合计行留空。'],
    ['汇总表', aggMode
      ? `第一张表「${opt.sort === 'shopTotal' ? '按店铺汇总' : '按天汇总'}」与页面当前视图同口径：${opt.sort === 'shopTotal' ? '整段区间每家店一行' : '整段区间每天一行'}，末尾带合计；平均在线按各场时长加权，客单价/ROI 用合计重算。`
      : '本次导出为逐场明细，没有生成汇总表（页面视图切到「按天汇总 / 按店铺汇总」时才会带汇总表）。'],
    ['区间', `${opt.start || ''} 至 ${opt.end || ''}`],
    ['导出时间', new Date().toLocaleString('zh-CN')],
    ['场次数', String(tot.cnt)],
    ['指标列数', String(head.length)]
  ];
  const note = XLSX.utils.aoa_to_sheet(noteRows);
  note['!cols'] = [{ wch: 18 }, { wch: 100 }];

  const wb = XLSX.utils.book_new();
  if (agg) XLSX.utils.book_append_sheet(wb, agg.ws, opt.sort === 'shopTotal' ? '按店铺汇总' : '按天汇总');
  XLSX.utils.book_append_sheet(wb, ws, '场次明细·全指标');
  XLSX.utils.book_append_sheet(wb, note, '说明');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  return { buf, rows: tot.cnt, nd: tot.nd, cols: head.length, total: tot };
}

module.exports = { build, COLS, ND };
