/**
 * 历史回填：用 data/downloads 里的原始「成交分析」xlsx，把罗盘各类构成补进 6 家店的 cache
 *
 *   terminal  ← 终端构成   （日期 × 终端 × 售卖类型 全部/自营/合作）
 *   category  ← 品类构成   （日期 × 一~四级类目层级行）
 *   priceBand ← 价格带构成 （日期 × 价格带）
 *   crowd     ← 人群构成   （日期 × 首购/复购 × 载体）
 *   product   ← 商品构成   （日期 × 商品 × 载体，含「全部」行；同时补齐新增的退款后补贴两列）
 *
 * 规则：
 *   - 按文件 mtime 从旧到新处理，同一天以最新文件为准（覆盖该日全部构成行，日级整体替换，和 mergeInto 一致）
 *   - 通过「成交概览 全店 成交金额」与 cache 每日数据匹配文件属于哪家店（文件名是随机的，没有店名）
 *   - 只补构成数组，不改 daily / carrier / account / carrierGmv
 *   - 可重复执行（幂等）
 *
 * 用法：node scripts/backfill-composition.js [--workers=4]
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { fork } = require('child_process');
const XLSX = require('xlsx');
const ROOT = path.join(__dirname, '..');
const WORKER = process.argv.includes('--worker');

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
const PRODUCT_METRICS = ['用户支付金额', '成交笔单价', '商品点击-成交转化率（次数）', '退款金额（支付时间）', '退款率（支付时间）', '智能优惠券金额', '电商平台补贴金额', '退款后智能优惠券金额（支付时间）', '退款后电商平台补贴金额（支付时间）'];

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
  return Number.isFinite(n) ? n : null;
}
function readSheet(wb, name) {
  const ws = wb.Sheets[name];
  if (!ws) return [];
  return XLSX.utils.sheet_to_json(ws, { defval: '' });
}

// ============ worker：解析单个 xlsx ============
if (WORKER) {
  process.on('message', (msg) => {
    if (!msg || !msg.file) return;
    const f = msg.file;
    const out = { file: f, ok: false, head: {}, byDate: {}, err: '' };
    try {
      const wb = XLSX.readFile(f);
      // 1) 成交概览：全店 成交金额（用于匹配店铺）
      for (const r of readSheet(wb, '成交概览')) {
        if (String(r['载体类型'] || '').trim() !== '全部') continue;
        if (String(r['投放时段'] || '').trim() !== '不限') continue;
        const d = normDate(r['日期']);
        if (!d) continue;
        out.head[d] = num(r['成交金额']) || 0;
      }
      const put = (d) => (out.byDate[d] = out.byDate[d] || { terminal: [], category: [], priceBand: [], crowd: [], product: [] });
      // 2) 终端构成
      for (const r of readSheet(wb, '终端构成')) {
        const d = normDate(r['日期']); const term = String(r['终端类型'] || '').trim(); const sale = String(r['售卖类型'] || '').trim();
        if (!d || !term || !['全部', '自营', '合作'].includes(sale)) continue;  // 含「整体」行（人数跨终端去重，不可用各终端相加替代）
        const metrics = {};
        for (const k of TERMINAL_METRICS) { const n = num(r[k]); metrics[k] = n === null ? 0 : n; }
        if (r['成交人数'] === undefined || r['成交人数'] === null || r['成交人数'] === '') {
          metrics['成交人数'] = (num(r['首购用户数']) || 0) + (num(r['复购用户数']) || 0);
        }
        put(d).terminal.push({ date: d, terminal: term, sale, metrics });
      }
      // 3) 品类构成
      for (const r of readSheet(wb, '品类构成')) {
        const d = normDate(r['日期']); if (!d) continue;
        const lv = ['一级类目', '二级类目', '三级类目', '四级类目'].map((k) => String(r[k] || '').trim() || '全部');
        if (!lv[0] || lv[0] === '全部') continue;
        put(d).category.push({
          date: d, l1: lv[0], l2: lv[1], l3: lv[2], l4: lv[3],
          userPay: num(r['用户支付金额']) || 0, price: num(r['成交笔单价']), cvr: num(r['商品点击-成交转化率（次数）']),
          refund: num(r['退款金额（支付时间）']) || 0, refundRate: num(r['退款率（支付时间）']),
        });
      }
      // 4) 价格带
      for (const r of readSheet(wb, '价格带构成')) {
        const d = normDate(r['日期']); const band = String(r['价格带'] || '').trim();
        if (!d || !band) continue;
        put(d).priceBand.push({ date: d, band, userPay: num(r['用户支付金额']) || 0, price: num(r['成交笔单价']), cvr: num(r['商品点击-成交转化率（次数）']) });
      }
      // 5) 人群
      for (const r of readSheet(wb, '人群构成')) {
        const d = normDate(r['日期']); const crowd = String(r['人群类型'] || '').trim(); const carrier = String(r['载体类型'] || '').trim() || '全部';
        if (!d || !crowd) continue;
        put(d).crowd.push({ date: d, crowd, carrier, userPay: num(r['用户支付金额']) || 0, people: num(r['成交人数']) || 0, orders: num(r['成交订单数']) || 0, repurchaseRate: num(r['复购用户复购率']) });
      }
      // 6) 商品构成
      for (const r of readSheet(wb, '商品构成')) {
        const d = normDate(r['日期']); if (!d) continue;
        const metrics = {};
        for (const k of PRODUCT_METRICS) if (r[k] !== undefined && r[k] !== '') metrics[k] = num(r[k]);
        put(d).product.push({ date: d, name: String(r['商品名称'] || ''), productId: String(r['商品编号'] || ''), carrier: String(r['载体类型'] || ''), metrics });
      }
      // 清理空日期桶
      for (const d of Object.keys(out.byDate)) {
        const b = out.byDate[d];
        if (!b.terminal.length && !b.category.length && !b.priceBand.length && !b.crowd.length && !b.product.length) delete out.byDate[d];
      }
      out.ok = true;
    } catch (e) { out.err = e.message; }
    process.send(out);
  });
  return;
}

// ============ parent ============
function hash(n) { return crypto.createHash('md5').update(n).digest('hex').slice(0, 12); }
function cacheFile(name) { return path.join(ROOT, 'data', 'cache', hash(name) + '.json'); }
function coreFile(name) { return path.join(ROOT, 'data', 'cache', hash(name) + '.core.json'); }

function main() {
  const cfg = JSON.parse(fs.readFileSync(path.join(ROOT, 'config', 'shops.json'), 'utf8'));
  const names = cfg.shops.map((s) => s.name);
  const cores = {};
  for (const n of names) {
    let daily = null;
    try { daily = JSON.parse(fs.readFileSync(coreFile(n), 'utf8')).daily; } catch (e) {}
    if (!daily) {
      try { daily = JSON.parse(fs.readFileSync(cacheFile(n), 'utf8')).daily; } catch (e) { daily = {}; }
    }
    cores[n] = { daily: daily || {}, days: Object.keys(daily || {}).length };
  }
  console.log('店铺缓存每日天数：', names.map((n) => `${n} ${cores[n].days}`).join(' | '));

  const dir = path.join(ROOT, 'data', 'downloads');
  let files = [];
  for (const f of fs.readdirSync(dir)) {
    if (!/成交分析/.test(f) || !/\.xlsx$/i.test(f)) continue;
    const p = path.join(dir, f);
    try { files.push({ p, f, mtime: fs.statSync(p).mtimeMs }); } catch (e) {}
  }
  files.sort((a, b) => a.mtime - b.mtime);   // 旧→新，新的覆盖旧日期
  console.log('原始成交分析文件：', files.length, '份');

  // 匹配店铺：用 成交概览 全店金额 对 cache daily 的 全店 成交金额
  const matchShop = (head) => {
    const dates = Object.keys(head || {});
    if (!dates.length) return { shop: null };
    let best = null;
    for (const n of names) {
      const D = cores[n].daily;
      let m = 0, tot = 0, diff = 0;
      for (const d of dates) {
        const v = D[d] && D[d]['全店'] && D[d]['全店']['成交金额'];
        if (v === undefined || v === null) continue;
        tot++;
        const dv = Math.abs(Number(v) - Number(head[d]));
        if (dv <= 0.05) m++; else diff += dv;
      }
      if (m > 0 && (!best || m > best.m || (m === best.m && diff < best.diff))) best = { shop: n, m, tot, diff };
    }
    return best || { shop: null };
  };

  const shopMap = {};
  for (const n of names) shopMap[n] = { terminal: {}, category: {}, priceBand: {}, crowd: {}, product: {} };
  const stats = { ok: 0, fail: 0, unmatched: 0, failedFiles: [], unmatchedFiles: [] };

  const N = Math.max(1, Math.min(6, Number((process.argv.find((x) => x.startsWith('--workers=')) || '').split('=')[1]) || 4));
  const workers = [];
  let idx = 0, done = 0;
  const t0 = Date.now();
  let resolveAll;
  const allDone = new Promise((r) => { resolveAll = r; });

  function assign(w) {
    if (idx >= files.length) return false;
    const item = files[idx++];
    w.current = item;
    w.send({ file: item.p });
    return true;
  }
  function onResult(w, res) {
    done++;
    if (res && res.ok) {
      stats.ok++;
      const hit = matchShop(res.head);
      if (!hit.shop) {
        stats.unmatched++;
        if (stats.unmatchedFiles.length < 10) stats.unmatchedFiles.push(res.file);
      } else {
        const M = shopMap[hit.shop];
        // 按日期整体替换，但新文件里该日某类为空时保留旧值（罗盘偶发某天某 sheet 空行，不能把它抹掉）
        for (const [d, b] of Object.entries(res.byDate || {})) {
          if (b.terminal && b.terminal.length) M.terminal[d] = b.terminal;
          if (b.category && b.category.length) M.category[d] = b.category;
          if (b.priceBand && b.priceBand.length) M.priceBand[d] = b.priceBand;
          if (b.crowd && b.crowd.length) M.crowd[d] = b.crowd;
          if (b.product && b.product.length) M.product[d] = b.product;
        }
      }
    } else {
      stats.fail++;
      if (stats.failedFiles.length < 10) stats.failedFiles.push(`${path.basename(res && res.file || '?')}: ${res && res.err}`);
    }
    if (done % 50 === 0 || done === files.length) {
      console.log(`进度 ${done}/${files.length}（${Math.round((Date.now() - t0) / 1000)}s）`);
    }
    if (!assign(w)) {
      w.removeAllListeners();
      w.kill();
      if (workers.every((x) => !x.current)) resolveAll();
    }
  }
  if (!files.length) { stats.unmatched = 0; resolveAll(); }
  else {
    for (let i = 0; i < Math.min(N, files.length); i++) {
      const w = fork(__filename, ['--worker'], { stdio: ['ignore', 'inherit', 'inherit', 'ipc'] });
      w.on('message', (res) => { w.current = null; onResult(w, res); });
      w.on('exit', () => { if (w.current) { onResult(w, { ok: false, file: w.current.p, err: 'worker 退出' }); } });
      workers.push(w);
      assign(w);
    }
  }
  allDone.then(() => {
    console.log(`解析完成：成功 ${stats.ok}、失败 ${stats.fail}、未匹配 ${stats.unmatched}，用时 ${Math.round((Date.now() - t0) / 1000)}s`);
    if (stats.failedFiles.length) console.log('失败样例：', stats.failedFiles);
    if (stats.unmatchedFiles.length) console.log('未匹配样例：', stats.unmatchedFiles.map((x) => path.basename(x)));

    // 写回缓存
    for (const n of names) {
      const f = cacheFile(n);
      let cache;
      try { cache = JSON.parse(fs.readFileSync(f, 'utf8')); } catch (e) { console.log(`❌ ${n} 读取缓存失败：${e.message}`); continue; }
      const M = shopMap[n];
      const flat = (obj, order) => order.flatMap((d) => obj[d] || []);
      // 新数组按日期整组替换（原缓存没有这些字段 → 直接赋值）
      cache.terminal = flat(M.terminal, Object.keys(M.terminal).sort());
      cache.category = flat(M.category, Object.keys(M.category).sort());
      cache.priceBand = flat(M.priceBand, Object.keys(M.priceBand).sort());
      cache.crowd = flat(M.crowd, Object.keys(M.crowd).sort());
      // 商品：原始导出覆盖到的日期整体替换（补齐新列），未覆盖到的老日期保留旧 product
      const prodDates = new Set(Object.keys(M.product));
      const oldProd = (cache.product || []).filter((r) => !prodDates.has(r.date));
      cache.product = oldProd.concat(flat(M.product, Object.keys(M.product).sort()));
      // 写盘
      const tmp = f + '.tmp';
      fs.writeFileSync(tmp, JSON.stringify(cache), 'utf8');
      try { fs.renameSync(tmp, f); } catch (e) { try { fs.unlinkSync(f); } catch (_) {} fs.renameSync(tmp, f); }
      console.log(`${n}: terminal ${cache.terminal.length} 行/${Object.keys(M.terminal).length} 天 | 品类 ${cache.category.length} 行/${Object.keys(M.category).length} 天 | 价格带 ${cache.priceBand.length} 行/${Object.keys(M.priceBand).length} 天 | 人群 ${cache.crowd.length} 行/${Object.keys(M.crowd).length} 天 | 商品 ${cache.product.length} 行/${Object.keys(M.product).length} 天(新) + 保留旧 ${oldProd.length} 行`);
    }
    console.log('完成（写入完成后服务端会按 mtime 自动重读缓存）');
  });
}

if (!WORKER) {
  try { main(); } catch (e) { console.error('回填失败：', e); process.exit(1); }
}
