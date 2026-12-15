/**
 * 飞瓜智投（第三方数据源）
 *
 * 定位：只做「参考口径」，成交/退款仍以抖店罗盘为准。
 * 飞瓜能提供罗盘没有的「单场直播」维度：曝光/观看/平均在线/观看时长、
 * 千川投放消耗与 ROI、单场逐商品明细。罗盘只能按自然日，且没有流量指标。
 *
 * 接入方式：飞瓜官方 MCP（HTTP JSON-RPC，Bearer 鉴权）。
 * 这里不用 fetch —— 打包成 exe 后 undici 的可用性不稳，直接用 http/https 模块发请求。
 *
 * 抓取节奏：飞瓜单次查询跨度 ≤ 7 天，所以按 7 天分块；
 * 单场要 4 次调用（交易/互动/投放/商品），串行 + 轻延时，避免触发第三方限流。
 */
const fs = require('fs');
const path = require('path');
const http = require('http');
const https = require('https');
const { APP_ROOT } = require('./paths');

const CFG_PATH = path.join(APP_ROOT, 'config', 'feigua.json');
const DATA_DIR = path.join(APP_ROOT, 'data', 'feigua');
const ROOM_DIR = path.join(DATA_DIR, 'rooms');
const ACC_FILE = path.join(DATA_DIR, 'accounts.json');
// 摘要索引：3600+ 个快照、300MB+，列表页每次全读要 3 秒。
// 索引只存每场的汇总字段（不含商品明细），读它只要几十毫秒。
const IDX_FILE = path.join(DATA_DIR, 'index.json');
let _idxCache = null;

const SESSION_TTL = 5 * 60 * 1000;   // 握手 5 分钟内复用，过期重来
const CALL_TIMEOUT = 60000;

// ---------- 基础 ----------
function ymd(d){
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}
function parseYmd(s){ const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); }

function readCfg(){
  try{
    const c = JSON.parse(fs.readFileSync(CFG_PATH, 'utf8'));
    if (c && c.url && c.token){
      return {
        url: c.url,
        token: c.token,
        // 老配置项 ttlMinutes 保留兼容：它就是「未定型场次的最小复检间隔」
        ttlMinutes: Number(c.ttlMinutes) > 0 ? Number(c.ttlMinutes) : 60,
        // 数据定型时长（小时）：直播结束后这么久才抓到的快照视为「不会再变」，
        // 以后再同步直接跳过。想更保守（多复查几次）就调大。
        settleHours: Number(c.settleHours) > 0 ? Number(c.settleHours) : 8,
        // 未定型场次的最小复检间隔（分钟）：避免连点同步把同几场反复抓
        recheckMinutes: Number(c.recheckMinutes) > 0 ? Number(c.recheckMinutes)
          : (Number(c.ttlMinutes) > 0 ? Number(c.ttlMinutes) : 60)
      };
    }
  } catch (e) { /* 没配置就是没配置 */ }
  return null;
}
function isConfigured(){ return !!readCfg(); }

function ensureDirs(){
  if (!fs.existsSync(ROOM_DIR)) fs.mkdirSync(ROOM_DIR, { recursive: true });
}

function postJson(url, headers, body){
  return new Promise((resolve, reject) => {
    let u;
    try { u = new URL(url); } catch (e) { return reject(new Error('飞瓜地址无效：' + url)); }
    const lib = u.protocol === 'https:' ? https : http;
    const req = lib.request({
      hostname: u.hostname,
      port: u.port || (u.protocol === 'https:' ? 443 : 80),
      path: (u.pathname || '/') + (u.search || ''),
      method: 'POST',
      headers
    }, (res) => {
      let buf = '';
      res.setEncoding('utf8');
      res.on('data', (d) => { buf += d; });
      res.on('end', () => resolve({ status: res.statusCode, headers: res.headers, body: buf }));
    });
    req.on('error', reject);
    req.setTimeout(CALL_TIMEOUT, () => req.destroy(new Error('飞瓜请求超时（' + CALL_TIMEOUT / 1000 + 's）')));
    req.write(body);
    req.end();
  });
}

// MCP 的响应有两种：纯 JSON，或 text/event-stream（一行行 data: {...}）
function parseRpc(text){
  if (!text) return null;
  const t = text.trim();
  if (t.startsWith('{')) { try { return JSON.parse(t); } catch (e) { return null; } }
  for (const line of t.split('\n')){
    if (!line.startsWith('data:')) continue;
    const payload = line.slice(5).trim();
    if (!payload || payload === '[DONE]') continue;
    try {
      const j = JSON.parse(payload);
      if (j && j.jsonrpc) return j;
    } catch (e) { /* 跳过非 JSON 行 */ }
  }
  return null;
}

// tools/call 的结果在 result.content[0].text 里（字符串化的 JSON）
function unwrap(res){
  if (res == null) return null;
  if (res.structuredContent) return res.structuredContent;
  if (Array.isArray(res.content)){
    const t = res.content.find((c) => c && c.type === 'text');
    if (t){
      try { return JSON.parse(t.text); } catch (e) { return t.text; }
    }
    return res.content;
  }
  return res;
}

// ---------- MCP 会话 ----------
let _sess = { id: null, at: 0 };
let _rpcId = 0;

async function rpc(body, sid){
  const cfg = readCfg();
  if (!cfg) throw new Error('飞瓜未配置：缺少 config/feigua.json');
  const h = {
    'Content-Type': 'application/json',
    'Accept': 'application/json, text/event-stream',
    'Authorization': 'Bearer ' + cfg.token
  };
  if (sid) h['mcp-session-id'] = sid;
  const r = await postJson(cfg.url, h, JSON.stringify(body));
  const sidOut = r.headers['mcp-session-id'] || null;
  return { status: r.status, sid: sidOut, text: r.body, parsed: parseRpc(r.body) };
}

async function handshake(){
  const cfg = readCfg();
  if (!cfg) throw new Error('飞瓜未配置：缺少 config/feigua.json');
  const r = await rpc({
    jsonrpc: '2.0', id: ++_rpcId, method: 'initialize',
    params: { protocolVersion: '2024-11-05', capabilities: {}, clientInfo: { name: 'douyin-compass', version: '1.0' } }
  });
  if (!r.sid) throw new Error('飞瓜握手失败：未返回 mcp-session-id（' + r.status + '）');
  if (r.parsed && r.parsed.error) throw new Error('飞瓜握手失败：' + (r.parsed.error.message || ''));
  // 规范要求握手后发一次 initialized 通知（服务端可能回 202 空体，失败不阻塞）
  await rpc({ jsonrpc: '2.0', method: 'notifications/initialized' }, r.sid).catch(() => {});
  _sess = { id: r.sid, at: Date.now() };
  return _sess.id;
}

async function ensureSession(force){
  if (!force && _sess.id && Date.now() - _sess.at < SESSION_TTL) return _sess.id;
  return handshake();
}

// 飞瓜限制 QPS 5。按 220ms 间隔发（≈4.5 QPS）留一点余量，
// 否则会在毫秒级连发多个接口时被判定「请求过于频繁」。
let _lastCallAt = 0;
const MIN_GAP = 220;
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function throttle(){
  const wait = MIN_GAP - (Date.now() - _lastCallAt);
  if (wait > 0) await sleep(wait);
  _lastCallAt = Date.now();
}

// 限流时飞瓜不是返回 jsonrpc error，而是把提示当成正常文本塞回来，
// 所以必须按文本识别，否则这段提示会被当成「数据」落盘（已踩过）。
const RATE_LIMIT_RE = /请求过于频繁|QPS|稍后重试|系统繁忙|限流/i;
const NO_PERM_RE = /没有当前\s*Tools?\s*的访问权限|无权限|未开通/i;
// 配额/调用次数上限：飞瓜也可能把它当正常文本返回，必须识别成硬错误立刻熔断
const QUOTA_RE = /调用次数.*上限|次数.*(用完|已达|上限)|配额|额度.*(不足|用完|上限)|超出.*限制|超过.*次/i;
// 熔断标记：抛出的 error.message 带这个前缀，上层据此立刻停掉整批任务
const QUOTA_MARK = '__FG_QUOTA_HIT__';

async function callTool(name, args){
  let lastErr = null;
  for (let attempt = 0; attempt < 4; attempt++){
    await throttle();
    let sid = await ensureSession();
    const doCall = async (s) => rpc({
      jsonrpc: '2.0', id: ++_rpcId, method: 'tools/call',
      params: { name, arguments: args || {} }
    }, s);

    let r = await doCall(sid);
    let j = r.parsed;
    // session 过期（服务端报「无效或缺少 MCP Session ID」）→ 重握手再试一次
    if (!j || (j.error && /session|会话/i.test(String(j.error.message || '')))){
      sid = await ensureSession(true);
      r = await doCall(sid);
      j = r.parsed;
    }
    if (!j) throw new Error('飞瓜响应无法解析（HTTP ' + r.status + '）');
    if (j.error){
      const msg = String(j.error.message || JSON.stringify(j.error));
      if (NO_PERM_RE.test(msg)) throw new Error('飞瓜无权限：' + msg + '（该接口需在飞瓜后台开通）');
      if (QUOTA_RE.test(msg)) throw new Error(QUOTA_MARK + '：' + msg);
      if (RATE_LIMIT_RE.test(msg)){ lastErr = new Error(msg); await sleep(500 * (attempt + 1)); continue; }
      throw new Error('飞瓜报错：' + msg);
    }
    const out = unwrap(j.result);
    // 限流提示混在正常返回里
    if (typeof out === 'string' && RATE_LIMIT_RE.test(out)){
      lastErr = new Error(out);
      await sleep(600 * (attempt + 1));   // 600 / 1200 / 1800 / 2400ms
      continue;
    }
    if (typeof out === 'string' && QUOTA_RE.test(out)) throw new Error(QUOTA_MARK + '：' + out);
    if (typeof out === 'string' && NO_PERM_RE.test(out)) throw new Error('飞瓜无权限：' + out);
    return out;
  }
  throw new Error('飞瓜限流重试仍失败：' + (lastErr ? lastErr.message : '未知'));
}

// ---------- 业务 ----------
async function getAccounts(force){
  if (!force){
    try {
      const c = JSON.parse(fs.readFileSync(ACC_FILE, 'utf8'));
      if (c && c.at && Date.now() - c.at < 10 * 60 * 1000 && Array.isArray(c.list)) return c.list;
    } catch (e) { /* 缓存没有就拉 */ }
  }
  const list = await callTool('get_account', {});
  const arr = Array.isArray(list) ? list : [];
  ensureDirs();
  fs.writeFileSync(ACC_FILE, JSON.stringify({ at: Date.now(), list: arr }, null, 2), 'utf8');
  return arr;
}

// 飞瓜单次跨度 ≤ 7 天：按 7 天切块
function split7(startYmd, endYmd){
  const out = [];
  let cur = parseYmd(startYmd);
  const end = parseYmd(endYmd);
  while (cur <= end){
    const next = new Date(cur);
    next.setDate(next.getDate() + 6);
    const chunkEnd = next > end ? end : next;
    out.push([ymd(cur), ymd(chunkEnd)]);
    cur = new Date(chunkEnd);
    cur.setDate(cur.getDate() + 1);
  }
  return out;
}

async function getLiveRecords(uid, startYmd, endYmd){
  const out = [];
  for (const [s, e] of split7(startYmd, endYmd)){
    const r = await callTool('get_live_record', {
      uid,
      start_time: s + ' 00:00:00',
      end_time: e + ' 23:59:59'
    });
    if (Array.isArray(r)) out.push(...r);
  }
  // 同一场可能落在两个分块边界被返回两次，按 room_id 去重
  const seen = new Set();
  return out.filter((x) => {
    if (!x || !x.room_id || seen.has(x.room_id)) return false;
    seen.add(x.room_id);
    return true;
  });
}

// ---------- 「这场有没有采到数据」的统一判定 ----------
// 三处（落盘防覆盖、列表 noData 标记、增量跳过）必须用同一套字段，
// 以前各写各的，字段少了会把「有流量没成交」的场次误判成空。
const BIZ_DATA_KEYS = ['total_pay_order_gmv', 'total_pay_order_num', 'pay_ucnt', 'gpm',
  'total_product_show_uv', 'total_product_show_num', 'total_product_click_uv', 'total_product_click_num',
  'total_product_pay_uv', 'total_product_sales_num'];
const BASE_DATA_KEYS = ['room_watch_uv', 'room_watch_pv', 'room_show_uv', 'room_show_pv',
  'avg_online_uv', 'max_online_uv', 'avg_watch_duration', 'incr_fans_num', 'incr_like_num',
  'incr_comment_num', 'leave_live_num', 'share_num', 'send_gift_num'];
const AD_DATA_KEYS = ['stat_cost', 'total_pay_order_gmv_for_roi2'];

const isObj = (v) => !!v && typeof v === 'object';
function hasBiz(o, keys){ return !!o && keys.some((k) => (o[k] || 0) > 0); }
/** 一份快照里是否有任何真实业务数据（总览三块 + 商品明细） */
function snapHasData(snap){
  if (!snap) return false;
  return hasBiz(snap.business, BIZ_DATA_KEYS)
    || hasBiz(snap.baseinfo, BASE_DATA_KEYS)
    || hasBiz(snap.ad, AD_DATA_KEYS)
    || (Array.isArray(snap.products) && snap.products.length > 0);
}
/** 快照结构是否有效（老版本可能把限流提示字符串也存进去过） */
function snapValid(snap){
  return !!snap && (isObj(snap.business) || isObj(snap.baseinfo) || isObj(snap.ad)
    || (Array.isArray(snap.products) && snap.products.length > 0));
}
const snapAt = (snap) => (snap && snap.fetchedAt ? new Date(snap.fetchedAt).getTime() : 0);

/**
 * 判断一场直播要不要重抓（纯计算，不发请求；便于单测和预演）
 *
 * 规则（按优先级）：
 *   1. force                       → 抓（用户按住 Shift 强制全量）
 *   2. 没有快照 / 快照无效          → 抓（新增场次）
 *   3. 场次结束时间或时长变了        → 抓（有变动：飞瓜修正了场次信息）
 *   4. 空快照：7 天内按间隔重试      → 飞瓜 RPA 会事后回填；超过 7 天认为永久没数据
 *   5. 快照是「结束满 settleHours 小时后抓的」→ 数据已定型，永久跳过
 *   6. 快照还没定型（刚结束就抓的）   → 距上次抓取 ≥ recheckMinutes 才复查一次
 *
 * @returns {{skip:boolean, kind:string, reason:string}}
 */
function roomDecision(room, exist, opt, nowMs){
  const o = opt || {};
  const now = nowMs || Date.now();
  if (o.force) return { skip: false, kind: 'force', reason: '强制重抓' };

  const endedAt = Number(room.end_time || 0) || Number(room.start_time || 0) || 0;
  const days = (h) => h / 86400000;
  const settleH = Number(o.settleHours) > 0 ? Number(o.settleHours) : 8;
  const gapMin = Number(o.recheckMinutes) > 0 ? Number(o.recheckMinutes) : 60;
  const emptyRetryMin = Number(o.emptyRetryMinutes) > 0 ? Number(o.emptyRetryMinutes) : 30;
  const emptyMaxDays = Number(o.emptyMaxDays) > 0 ? Number(o.emptyMaxDays) : 7;

  if (!snapValid(exist)) return { skip: false, kind: 'new', reason: exist ? '快照无效，重抓' : '新增场次' };

  // 飞瓜改了场次信息（补时长 / 修正结束时间）→ 数据很可能也变了，重抓
  const metaChanged = Number(exist.endTime || 0) !== Number(room.end_time || 0)
    || Number(exist.duration || 0) !== Number(room.live_duration || 0);
  if (metaChanged) return { skip: false, kind: 'changed', reason: '场次信息有变，重抓' };

  const lastAt = Math.max(snapAt(exist),
    exist.checkedAt ? new Date(exist.checkedAt).getTime() || 0 : 0);
  const gapMs = now - lastAt;

  if (!snapHasData(exist)){
    // 空快照：飞瓜 RPA 事后回填，短期内重试；太久就是真没数据（重抓实测还是空）
    if (endedAt && days(now - endedAt) > emptyMaxDays){
      return { skip: true, kind: 'empty-old', reason: '飞瓜没采集到数据（超过 ' + emptyMaxDays + ' 天，不再重试）' };
    }
    if (gapMs < emptyRetryMin * 60000){
      return { skip: true, kind: 'empty-gap', reason: '空数据，' + emptyRetryMin + ' 分钟内重试过' };
    }
    return { skip: false, kind: 'empty-retry', reason: '空数据重试' };
  }

  // 定型判定：这次快照是在「结束 + settleHours」之后抓的 → 数据已稳定，以后不用再抓
  if (endedAt && lastAt >= endedAt + settleH * 3600000){
    return { skip: true, kind: 'settled', reason: '已有数据已定型' };
  }
  // 还没定型：刚抓过就再等等，避免连点同步反复抓同几场
  if (gapMs < gapMin * 60000){
    return { skip: true, kind: 'gap', reason: Math.round(gapMs / 60000) + ' 分钟前抓过（' + gapMin + ' 分钟内不重复）' };
  }
  return { skip: false, kind: 'unsettled', reason: '近期场次复检' };
}

// 抓单场全量：交易 / 互动 / 千川投放 / 商品明细
async function fetchRoom(room, uid, shopName, log){
  const rid = room.room_id;
  const one = async (tool, extra) => {
    try {
      const r = await callTool(tool, Object.assign({ room_id: rid }, extra || {}));
      const v = Array.isArray(r) ? (r[0] || null) : (r || null);
      // 只认对象：限流提示/错误文案是字符串，一旦当数据落盘就会冒充成指标
      return (v && typeof v === 'object') ? v : null;
    } catch (e){
      // 配额触发必须向上传播，不能当成「这一场没数据」继续抓下面几千场
      if (String(e.message || '').includes(QUOTA_MARK)) throw e;
      if (log) log('  ' + tool + ' 失败：' + e.message);
      return null;
    }
  };
  const business = await one('get_roomoverview_business');
  const baseinfo = await one('get_roomoverview_baseinfo');
  const ad = await one('get_roomoverview_uniadvertiserlian');
  // 商品明细要开播时间（毫秒），直接取开播记录里的 start_time
  const products = await (async () => {
    try {
      const r = await callTool('get_product', { room_id: rid, start_time: room.start_time });
      return Array.isArray(r) ? r.filter((x) => x && typeof x === 'object') : [];
    } catch (e){
      if (String(e.message || '').includes(QUOTA_MARK)) throw e;
      if (log) log('  get_product 失败：' + e.message);
      return [];
    }
  })();

  // 三个总览全空 = 这场彻底没抓到，不能拿空壳覆盖掉原有好数据
  if (!business && !baseinfo && !ad){
    if (log) log('  三张总览全为空，跳过落盘');
    return null;
  }

  // 飞瓜 RPA 掉线时会返回「有对象但全 0」，这跟「真的 0 成交」分不清。
  // 判定：新数据全 0 且已有快照有有效值 → 认为这次采集失败，保留原快照，
  // 否则 RPA 一掉，点一次同步就会把历史好数据洗成 0。
  // 判定必须覆盖所有业务指标：GMV 为 0 但在线/观看人次有值的场次是真实数据，不能被当成空。
  const newEmpty = !snapHasData({ business, baseinfo, ad, products });
  if (newEmpty){
    const old = readRoom(rid);
    const oldGood = old && old.business
      && ((old.business.total_pay_order_gmv || 0) > 0 || (old.business.total_pay_order_num || 0) > 0);
    if (oldGood){
      if (log) log('  新数据为空但已有有效快照，保留原数据（不覆盖）');
      // 记一次「复查过」的时间，避免增量同步对着同一场反复发 4 个请求
      try {
        old.checkedAt = new Date().toISOString();
        fs.writeFileSync(path.join(ROOM_DIR, rid + '.json'), JSON.stringify(old, null, 2), 'utf8');
      } catch (e) { /* 只是记录，失败不影响数据 */ }
      return old;
    }
  }

  const obj = {
    roomId: rid,
    uid: String(uid),
    shopName: shopName || '',
    title: room.title || '',
    startTime: room.start_time,
    endTime: room.end_time,
    duration: room.live_duration || 0,
    status: room.status,
    day: ymd(new Date(room.start_time)),   // 归属日 = 开播日（跨天直播算开播那天）
    fetchedAt: new Date().toISOString(),
    business, baseinfo, ad, products
  };
  ensureDirs();
  fs.writeFileSync(path.join(ROOM_DIR, rid + '.json'), JSON.stringify(obj, null, 2), 'utf8');
  updateIndexOne(obj);
  return obj;
}

// ---------- 摘要索引：列表/状态不再全盘扫 300MB ----------
function roomFileCount(){
  try { return fs.readdirSync(ROOM_DIR).filter((f) => f.endsWith('.json')).length; }
  catch (e) { return 0; }
}

function buildIndex(){
  ensureDirs();
  const list = allRooms();                 // 只在文件数变化时全扫一次
  const idx = { builtAt: Date.now(), count: list.length, rooms: list.map(summarize) };
  fs.writeFileSync(IDX_FILE, JSON.stringify(idx));
  _idxCache = idx;
  return idx;
}

function loadIndex(force){
  if (!force && _idxCache) return _idxCache;
  try {
    const j = JSON.parse(fs.readFileSync(IDX_FILE, 'utf8'));
    if (j && Array.isArray(j.rooms) && j.count === roomFileCount()){
      _idxCache = j;
      return j;
    }
  } catch (e) { /* 没索引或不同步就重建 */ }
  return buildIndex();
}

function updateIndexOne(obj){
  // 抓取过程中每落一场就增量更新，避免下一场查询又全扫一遍
  try {
    const idx = loadIndex();
    const s = summarize(obj);
    const i = idx.rooms.findIndex((x) => x.roomId === obj.roomId);
    if (i >= 0) idx.rooms[i] = s; else idx.rooms.push(s);
    idx.count = idx.rooms.length;
    idx.builtAt = Date.now();
    fs.writeFileSync(IDX_FILE, JSON.stringify(idx));
  } catch (e) { /* 索引写失败不影响抓取本身 */ }
}

function readRoom(roomId){
  try {
    return JSON.parse(fs.readFileSync(path.join(ROOM_DIR, roomId + '.json'), 'utf8'));
  } catch (e) { return null; }
}

function allRooms(){
  ensureDirs();
  const out = [];
  for (const f of fs.readdirSync(ROOM_DIR)){
    if (!f.endsWith('.json')) continue;
    try { out.push(JSON.parse(fs.readFileSync(path.join(ROOM_DIR, f), 'utf8'))); } catch (e) { /* 坏文件跳过 */ }
  }
  return out;
}

// 列表用摘要：不把 242 个商品塞进列表响应
function summarize(r){
  const b = r.business || {};
  const i = r.baseinfo || {};
  const a = r.ad || {};
  const gmv = b.total_pay_order_gmv || 0;
  const cost = a.stat_cost || 0;
  const watchUv = i.room_watch_uv || 0;
  // 飞瓜对部分场次会返回「全 0 + 无商品」，这是它没采到数据，不是真的 0 成交。
  // 标记出来让前端显示「—」，避免被当成「这场没卖出去」（重抓实测仍然是空）。
  // 判定必须覆盖所有业务字段，只看 GMV/观看人数/商品会把有流量数据的场次误标成空。
  const noData = !snapHasData(r);
  return {
    roomId: r.roomId,
    uid: r.uid,
    shopName: r.shopName,
    title: r.title,
    startTime: r.startTime,
    endTime: r.endTime,
    duration: r.duration,
    day: r.day,
    gmv,
    payOrderNum: b.total_pay_order_num || 0,
    createOrderNum: b.total_create_order_num || 0,
    payUcnt: b.pay_ucnt || 0,
    atv: b.atv || 0,
    gpm: b.gpm || 0,
    cpo: b.cpo || 0,
    opc: b.opc || 0,
    beforeRefund: b.before_product_refund_amount || 0,
    afterRefund: b.after_product_refund_amount || 0,
    prodShowUv: b.total_product_show_uv || 0,
    prodClickUv: b.total_product_click_uv || 0,
    prodPayUv: b.total_product_pay_uv || 0,
    prodSalesNum: b.total_product_sales_num || 0,
    watchUv,
    watchPv: i.room_watch_pv || 0,
    showUv: i.room_show_uv || 0,
    showPv: i.room_show_pv || 0,
    avgOnline: i.avg_online_uv || 0,
    maxOnline: i.max_online_uv || 0,
    avgWatch: i.avg_watch_duration || 0,
    incrFans: i.incr_fans_num || 0,
    incrFansClub: i.incr_fans_club_num || 0,
    incrLike: i.incr_like_num || 0,
    incrComment: i.incr_comment_num || 0,
    share: i.share_num || 0,
    gift: i.send_gift_num || 0,
    leaveUv: i.leave_live_num || 0,
    oldFansRatio: i.old_fans_pay_ucnt_ratio || 0,
    watchInteractRatio: i.watch_interact_ucnt_ratio || 0,
    adGmv: a.total_pay_order_gmv_for_roi2 || 0,
    adPayOrders: a.total_pay_order_count_for_roi2 || 0,
    adCoupon: a.total_pay_order_coupon_amount_for_roi2 || 0,
    cost,
    roi: cost > 0 ? gmv / cost : null,   // 按飞瓜千川 GMV 口径粗算，前端标「参考」
    productCnt: Array.isArray(r.products) ? r.products.length : 0,
    soldProductCnt: Array.isArray(r.products) ? r.products.filter((p) => (p.pay_order_gmv || 0) > 0).length : 0,
    noData,
    fetchedAt: r.fetchedAt
  };
}

function listRooms(opt){
  opt = opt || {};
  const uids = (opt.uids || []).map(String).filter(Boolean);
  // 只从摘要索引读，不再全盘加载商品明细（这一步是页面卡「读取中」的根因）
  let list = loadIndex().rooms.slice();
  if (uids.length) list = list.filter((r) => uids.includes(String(r.uid)));
  if (opt.start) list = list.filter((r) => (r.day || '') >= opt.start);
  if (opt.end) list = list.filter((r) => (r.day || '') <= opt.end);
  return list.sort((a, b) => b.startTime - a.startTime);
}

/**
 * 抓一个账号在区间内的场次
 * 只抓已结束的场（status=4）——进行中的场数据还在变，抓了也不准
 */
async function fetchAccount(uid, shopName, startYmd, endYmd, opt, log){
  opt = opt || {};
  const rooms = await getLiveRecords(uid, startYmd, endYmd);
  const done = rooms.filter((r) => r.status === 4);
  const result = {
    uid, shopName, found: rooms.length, fetched: 0, skipped: 0, failed: 0,
    settleHours: 0, recheckMinutes: 0,
    skipReasons: {}, quotaHit: false, rooms: []
  };
  const cfg = readCfg() || {};
  const settleH = Number(opt.settleHours) > 0 ? Number(opt.settleHours) : (cfg.settleHours || 8);
  const recheckMin = Number(opt.recheckMinutes) > 0 ? Number(opt.recheckMinutes) : (cfg.recheckMinutes || 60);
  const decideOpt = { force: !!opt.force, settleHours: settleH, recheckMinutes: recheckMin };
  result.settleHours = settleH;
  result.recheckMinutes = recheckMin;
  if (log) log(shopName + '：' + startYmd + '~' + endYmd + ' 找到 ' + rooms.length + ' 场（已结束 ' + done.length
    + ' 场；增量模式：新场次必抓，已有数据且已定型（结束满 ' + settleH + ' 小时后的快照）跳过，'
    + '未定型的 ' + recheckMin + ' 分钟内不重复）');
  // 进度回调：让上层（前端进度弹窗）知道「这一批一共几场」
  if (opt && opt.onFound){ try { opt.onFound(rooms.length, done.length); } catch (e) {} }
  let _proc = 0;   // 已处理场次数，用于进度回调
  for (const room of done){
    _proc++;
    let _roomOk = false;   // 这一场是否抓成功，用于实时进度统计
    let _roomSkip = false; // 复查后没有新数据，按跳过统计
    const exist = readRoom(room.room_id);
    // 该不该抓，交给统一的判定函数（新增 / 有变动 / 已定型 / 刚抓过）
    const d = roomDecision(room, exist, decideOpt);
    if (d.skip){
      result.skipped++;
      result.skipReasons[d.kind] = (result.skipReasons[d.kind] || 0) + 1;
      if (log) log('  跳过（' + d.reason + '）' + ymd(new Date(room.start_time)));
      if (opt && opt.onRoom){ try { opt.onRoom({ idx: _proc, total: done.length, skipped: true }); } catch (e) {} }
      continue;
    }
    try {
      const obj = await fetchRoom(room, uid, shopName, log);
      const ok = !!(obj && (obj.business || obj.baseinfo || obj.ad));
      // fetchRoom 在「新数据为空但原快照有值」时会原样返回旧快照（fetchedAt 没变），
      // 这种情况不算新抓，记成跳过，别让弹窗把复查当成新增
      const changed = ok && (!exist || obj.fetchedAt !== exist.fetchedAt);
      if (changed){
        result.fetched++; _roomOk = true; result.rooms.push(summarize(obj));
        const g = ((obj.business && obj.business.total_pay_order_gmv) || 0) / 100;
        if (log) log('  抓取 ' + ymd(new Date(room.start_time)) + ' 成功 GMV ' + g.toFixed(2) + ' 元');
      } else if (ok){
        result.skipped++;
        result.skipReasons['no-change'] = (result.skipReasons['no-change'] || 0) + 1;
        _roomSkip = true;
        if (log) log('  ' + ymd(new Date(room.start_time)) + ' 复查仍未取到新数据，保留原快照');
      } else {
        result.failed++;
        if (log) log('  抓取 ' + ymd(new Date(room.start_time)) + ' 失败');
      }
    } catch (e){
      // 配额触发：立刻停这一批，不要再把剩下几千场空跑一遍
      if (String(e.message || '').includes(QUOTA_MARK)){
        result.quotaHit = true;
        result.quotaMsg = e.message;
        if (log) log('  ⚠ 飞瓜配额触发，立即停止：' + e.message);
        break;
      }
      result.failed++;
      if (log) log('  抓取失败：' + e.message);
    }
    if (opt && opt.onRoom){
      try { opt.onRoom({ idx: _proc, total: done.length, ok: _roomOk, skipped: _roomSkip, failed: !_roomOk && !_roomSkip }); } catch (e) {}
    }
  }
  return result;
}

module.exports = {
  isConfigured, getAccounts, getLiveRecords, fetchRoom, fetchAccount,
  readRoom, listRooms, allRooms, summarize, ymd,
  roomDecision, snapValid, snapHasData
};
