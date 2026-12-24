/**
 * 校验 2027-01-01 起「罗盘商品卡载体口径升级」首份新口径抓取数据
 * （飞书公告：2027-01-01 00:00 起原「其他」载体并入「商品卡」，历史不回溯）
 *
 * 用法：
 *   node scripts/check-scale.js                 # 默认从 2027-01-01 起检查到各自最新数据
 *   node scripts/check-scale.js 2027-01-01
 *
 * 退出码：0 全部通过；1 有失败项；2 还没有新口径数据（定时任务未抓到）
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const ROOT = (process.argv.find((x) => x.startsWith('--root=')) || '').slice(7) || path.join(__dirname, '..');
const carrier = require(path.join(__dirname, '..', 'lib', 'carrier'));
const { carrierPivot } = carrier;

const FROM = (process.argv.find((x) => /^\d{4}-\d{2}-\d{2}$/.test(x))) || '2027-01-01';
const hash = (n) => crypto.createHash('md5').update(n).digest('hex').slice(0, 12);
const r2 = (v) => Math.round((Number(v) || 0) * 100) / 100;
const anyVal = (m) => Object.values(m || {}).some((v) => Number(v));

let cfg;
try { cfg = JSON.parse(fs.readFileSync(path.join(ROOT, 'config', 'shops.json'), 'utf8')); } catch (e) {
  console.error('读取 config/shops.json 失败：' + e.message);
  process.exit(1);
}

let pass = 0, fail = 0, pending = 0;
console.log(`== 商品卡新口径校验（${FROM} 起）==\n`);

for (const s of cfg.shops || []) {
  const f = path.join(ROOT, 'data', 'cache', hash(s.name) + '.json');
  if (!fs.existsSync(f)) { console.log(`⏳ ${s.name}：无缓存文件`); pending++; continue; }
  let cache;
  try { cache = JSON.parse(fs.readFileSync(f, 'utf8')); } catch (e) { console.log(`❌ ${s.name}：缓存 JSON 损坏（${e.message}）`); fail++; continue; }

  const dates = Object.keys(cache.daily || {}).filter((d) => d >= FROM).sort();
  if (!dates.length) {
    console.log(`⏳ ${s.name}：尚无 ${FROM} 及以后的成交数据（等定时任务抓取完成后重跑）`);
    pending++;
    continue;
  }
  const d0 = dates[0], d1 = dates[dates.length - 1];
  const problems = [];

  // 1) 载体明细：新口径日期不应再有「其他」；商品卡必须有行
  const rows = (cache.carrier || []).filter((r) => r.date >= FROM && r.date <= d1);
  const otherRows = rows.filter((r) => r.carrier === '其他' && anyVal(r.metrics));
  const cardRows = rows.filter((r) => r.carrier === '商品卡');
  if (otherRows.length) problems.push(`载体明细仍有「其他」行 ${otherRows.length} 条（${[...new Set(otherRows.map((r) => r.date))].slice(0, 5).join('、')}）`);
  if (!cardRows.length) problems.push('载体明细没有任何「商品卡」行');

  // 2) 成交概览载体拆分（carrierGmv）：不应再有「其他」；商品卡必须有拆分
  let gmvOther = 0, gmvCard = 0;
  for (const [d, byScope] of Object.entries(cache.carrierGmv || {})) {
    if (d < FROM || d > d1) continue;
    for (const sc of Object.values(byScope || {})) {
      if (Number(sc && sc['其他'])) gmvOther++;
      if (sc && Number(sc['商品卡'])) gmvCard++;
    }
  }
  if (gmvOther) problems.push(`成交概览载体拆分仍有「其他」非零 ${gmvOther} 处`);
  if (!gmvCard) problems.push('成交概览载体拆分缺「商品卡」');

  // 3) 载体聚合 + 对齐：载体列表不含「其他」，合计与罗盘成交金额差 0
  let pivot = null;
  try { pivot = carrierPivot(cache, FROM, d1, { align: true, metric: '成交金额' }); } catch (e) { problems.push('carrierPivot 计算异常：' + e.message); }
  if (pivot) {
    if (pivot.scale !== 'new') problems.push(`scale 应为 new，实际 ${pivot.scale || '(空)'}`);
    if ((pivot.CARRIERS || []).includes('其他')) problems.push('页面载体列表仍包含「其他」（新口径应隐藏）');
    let carrSum = 0, headSum = 0;
    for (const dt of pivot.dates) {
      const o = pivot.data[dt] || {};
      for (const sc of ['自营', '达播']) {
        const b = o[sc] || {};
        for (const c of pivot.CARRIERS) if (c !== '未归类差额') carrSum += Number(b[c]) || 0;
        if (b['未归类差额']) carrSum += Number(b['未归类差额']) || 0;
      }
      headSum += Number((((cache.daily || {})[dt] || {})['全店'] || {})['成交金额']) || 0;
    }
    const diff = r2(carrSum - headSum);
    if (Math.abs(diff) > 0.05) problems.push(`载体合计与罗盘成交金额差 ${diff} 元`);
    const un = pivot.align && pivot.align.unclassified || {};
    const unSum = r2((un.自营 || 0) + (un.达播 || 0));
    console.log(`${problems.length ? '❌' : '✅'} ${s.name}：${d0} ~ ${d1}（${dates.length} 天）| 载体行 ${rows.length}，商品卡行 ${cardRows.length}，其他行 ${otherRows.length} | 页面载体 ${pivot.CARRIERS.join('/')} | 差额 ${diff.toFixed(2)}${Math.abs(unSum) > 0.005 ? ` | 未归类差额 ${unSum.toFixed(2)}` : ''}`);
  } else {
    console.log(`❌ ${s.name}：${d0} ~ ${d1} 计算失败`);
  }
  if (problems.length) {
    fail++;
    for (const p of problems) console.log(`    - ${p}`);
  } else {
    pass++;
  }
}

console.log(`\n汇总：通过 ${pass} 家，失败 ${fail} 家，待抓取 ${pending} 家`);
if (fail) process.exit(1);
if (pending) process.exit(2);
process.exit(0);
