/**
 * 罗盘指标字典 + 取值解析
 * unit: 1=字符串 3=分 4=比例 5=计数 6=空
 */

const CORE = {
  income_amt: ['成交金额', 'money'],
  refund_amt_pay_time: ['成交退款金额(支付时间)', 'money'],
  pay_amt: ['用户支付金额', 'money'],
  refund_amt: ['成交退款金额(退款时间)', 'money'],
  per_usr_pay_amt: ['客单价', 'money'],
  product_show_ucnt: ['商品曝光人数', 'count'],
  product_click_ucnt: ['商品点击人数', 'count'],
  pay_ucnt: ['成交人数', 'count'],
  rfndsuc_amt_pay_time: ['退款金额(支付时间)', 'money'],
  rfndsuc_amt: ['退款金额(退款时间)', 'money'],
  pay_cnt: ['成交订单数', 'count'],
  settlement_amt_pay_time: ['结算金额', 'money'],
  refund_amt_rate: ['退款率(支付时间)', 'percent'],
  refund_order_cnt: ['退款订单数(退款时间)', 'count'],
  refund_order_cnt_pay_time: ['退款订单数(支付时间)', 'count'],
  product_show_click_ucnt_ratio: ['商品曝光-点击转化率', 'percent'],
  product_click_pay_ucnt_ratio: ['商品点击-成交转化率', 'percent'],
};

const SUMMARY = {
  income_amt: ['收支-成交金额', 'money'],
  pay_amt: ['收支-用户支付金额', 'money'],
  pay_qc_plat_coupon_amt: ['智能优惠券金额', 'money'],
  pay_plat_cost_amt: ['平台补贴金额', 'money'],
  homepage_other_pay_amt: ['其他金额', 'money'],
  cost_amt: ['支出金额', 'money'],
  ad_costed_amt: ['投放消耗(店铺被投)', 'money'],
  real_commission: ['达人佣金(预估)', 'money'],
  shop_serv_amt: ['平台佣金(预估)', 'money'],
  ad_costed_expense_ratio_without_refund: ['投放费比', 'percent'],
  overall_ad_costed_expense_ratio_without_refund: ['综合费比', 'percent'],
  refund_amt_rate: ['收支-退款率(支付时间)', 'percent'],
  refund_amt_pay_time: ['收支-成交退款金额', 'money'],
  settlement_amt_pay_time: ['收支-结算金额', 'money'],
};

const CARRIER = {
  product_card: '商品卡',
  live: '直播',
  video: '短视频',
  artc_video: '图文',
  other_content: '其他',
};

const FLOW_MODULE = {
  shop_all: '全店流量',
  self_employed_live_room: '自营直播间',
  self_employed_video: '自营短视频',
  self_employed_product_card: '自营商品卡',
  self_employed_artc_video: '自营图文',
  cooperate_talent: '合作达人',
  self_employed_other: '其他',
};

const FLOW_METRIC = {
  show_cnt: ['商品曝光次数', 'count'],
  show_ucnt: ['曝光人数', 'count'],
  gpm: ['千次曝光用户支付金额', 'money'],
  show_pay_ucnt_rate: ['曝光成交转化率', 'percent'],
  refund_rate: ['退款率(支付时间)', 'percent'],
  pay_amt: ['支付金额', 'money'],
};

/** 单值解码：{unit, value} -> number */
function decode(v) {
  if (!v || typeof v !== 'object') return null;
  if (typeof v.value_str === 'string') return v.value_str;
  const n = v.value;
  if (typeof n !== 'number' || !isFinite(n)) return null;
  const unit = v.unit;
  if (unit === 3) return round(n / 100, 2);      // 分 -> 元
  if (unit === 4) return round(n * 100, 4);      // 比例 -> %
  if (unit === 5) return round(n, 4);            // 计数
  return round(n, 4);
}

function round(n, d) {
  const p = Math.pow(10, d);
  return Math.round(n * p) / p;
}

/**
 * 从 index_value / index_values 节点解析成 {cur, prev, wow, bench}
 * cur  = 当前周期值
 * prev = 上一周期值
 * wow  = 环比变化率(%)
 * bench= 同行对比值
 */
function pack(iv) {
  if (!iv || typeof iv !== 'object') return null;
  return {
    cur: decode(iv.value),
    prev: decode(iv.last_value),
    wow: decode(iv.out_period_ratio),
    bench: decode(iv.benchmark),
    change: decode(iv.last_period_change),
  };
}

/** 通用卡片解析：data[0] 下每个 key 形如 {index_value:{...}} */
function parseCard(card, dict) {
  const out = {};
  const row = (card && card.data && card.data[0]) || {};
  for (const [key, [label, kind]] of Object.entries(dict)) {
    const node = row[key];
    let iv = null;
    if (node && node.index_value) iv = node.index_value;
    else if (node && node.extension) {
      // 部分字段主值藏在 extension 里，取第一个带 value 的
      for (const sub of Object.values(node.extension)) {
        if (sub && sub.index_values) { iv = sub.index_values; break; }
      }
    }
    const p = pack(iv);
    if (p && p.cur !== null) out[label] = { ...p, kind };
  }
  return out;
}

/** 取 module_data 里某个 card */
function getCard(body, moduleKey, cardKey) {
  try {
    return body.data.module_data[moduleKey][cardKey];
  } catch (e) { return null; }
}

/** 解析经营概况（core_index_v3） */
function parseCoreIndex(body) {
  return parseCard(getCard(body, 'homepage_core_index', 'compass_general_multi_index_card_value'), CORE);
}

/** 解析收支概况（summary_core_index_v3） */
function parseSummary(body) {
  return parseCard(getCard(body, 'homepage_core_index', 'compass_general_multi_index_card_value'), SUMMARY);
}

/** 解析载体分布（content_detail_v3） */
function parseCarrier(body) {
  const card = getCard(body, 'homepage_core_index', 'compass_general_multi_index_card_value');
  const row = (card && card.data && card.data[0]) || {};
  const out = [];
  for (const [key, label] of Object.entries(CARRIER)) {
    const p = pack(row[key] && row[key].index_value);
    if (p && p.cur !== null) {
      out.push({ name: label, pay_amt: p.cur, prev: p.prev, share: decode(row[key].index_value.value_ratio) });
    }
  }
  return out;
}

/** 解析流量载体总览（flow/overview） */
function parseFlow(body) {
  const md = (body.data || {}).module_data || {};
  const out = [];
  for (const [mod, label] of Object.entries(FLOW_MODULE)) {
    const card = (md[mod] || {}).compass_general_multi_index_card_value;
    if (!card) continue;
    const row = (card.data && card.data[0]) || {};
    const item = { name: label };
    for (const [key, [mlabel]] of Object.entries(FLOW_METRIC)) {
      const p = pack(row[key] && row[key].index_value);
      item[mlabel] = p ? p.cur : null;
      if (p) item[mlabel + '_环比'] = p.wow;
    }
    if (item['商品曝光次数'] !== null || item['曝光人数'] !== null || item['支付金额'] !== null) out.push(item);
  }
  return out;
}

/** 深度查找节点里的 index_values（兼容各种包装层级与前缀） */
function findIndexValues(node, depth = 0) {
  if (!node || typeof node !== 'object' || depth > 6) return null;
  if (Array.isArray(node)) {
    for (const it of node) {
      const r = findIndexValues(it, depth + 1);
      if (r) return r;
    }
    return null;
  }
  if (node.index_values && typeof node.index_values === 'object') return node.index_values;
  if (node.value && typeof node.value === 'object' && 'unit' in node.value) return node;
  for (const v of Object.values(node)) {
    const r = findIndexValues(v, depth + 1);
    if (r) return r;
  }
  return null;
}

/** 按基础名取单元格，允许前缀（如 product_card_pay_amt） */
function pickCell(ci, base) {
  let node = ci[base];
  if (!node) {
    const hit = Object.keys(ci).find(k => k === base || k.endsWith('_' + base));
    if (hit) node = ci[hit];
  }
  return node ? findIndexValues(node) : null;
}

/** 解析商品 TOP（product_list） */
function parseProducts(body) {
  const rows = (body.data || []);
  if (!Array.isArray(rows)) return [];
  const out = [];
  for (const r of rows) {
    const ci = (r || {}).cell_info || {};
    const nameNode = ((((ci.product_info || {}).product_info_children || {}).children || [])[0] || {}).cell_info || {};
    const name = ((((nameNode.name || {}).name_value || {}).value) || {}).value_str || '';
    const id = ((((nameNode.id || {}).id_value || {}).value) || {}).value_str || '';
    const tagNode = (((nameNode.product_tag || {}).product_tag_value || {}).value) || {};
    const ratioNode = (((nameNode.content_gmv_ratio_tag || {}).content_gmv_ratio_tag_value || {}).value) || {};
    if (!name) continue;

    const pay = pack(pickCell(ci, 'pay_amt'));
    const refund = pack(pickCell(ci, 'refund_amt'));
    const show = pack(pickCell(ci, 'product_show_ucnt') || pickCell(ci, 'show_ucnt'));
    const buyers = pack(pickCell(ci, 'pay_ucnt'));
    const aov = pack(pickCell(ci, 'per_customer_transaction'));
    const stock = pack(pickCell(ci, 'stock_cnt'));
    const conv = pack(pickCell(ci, 'show_pay_ucnt_ratio'));

    out.push({
      商品: name,
      商品ID: id,
      类目: tagNode.value_str || '',
      成交载体: ratioNode.value_str || '',
      用户支付金额: pay ? pay.cur : null,
      退款金额: refund ? refund.cur : null,
      曝光人数: show ? show.cur : null,
      成交人数: buyers ? buyers.cur : null,
      客单价: aov ? aov.cur : null,
      可售库存: stock ? stock.cur : null,
      曝光成交转化率: conv ? conv.cur : null,
      支付金额环比: pay ? pay.wow : null,
    });
  }
  return out;
}

/** 把实时口径的响应整体平移：value <- last_value（即取昨日） */
function shiftToPrev(node) {
  if (Array.isArray(node)) return node.map(shiftToPrev);
  if (!node || typeof node !== 'object') return node;
  const o = {};
  for (const [k, v] of Object.entries(node)) o[k] = shiftToPrev(v);
  if (o.value && typeof o.value === 'object' && 'unit' in o.value && o.last_value && typeof o.last_value === 'object') {
    o.value = o.last_value;
    o.last_value = null;
    o.out_period_ratio = null;
    o.last_period_change = null;
  }
  return o;
}

module.exports = {
  CORE, SUMMARY, CARRIER, FLOW_MODULE, FLOW_METRIC,
  decode, pack, parseCoreIndex, parseSummary, parseCarrier, parseFlow, parseProducts,
  findIndexValues, pickCell, shiftToPrev,
};
