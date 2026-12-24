/**
 * 「留存」：把指定区间内的罗盘数据按天导出成一份可长期归档的 ZIP。
 *
 * 数据全部来自本地已入库的快照，不联网、不抓新数据：
 *   交易（全店/自营/达播）· 载体构成 · 搜索 · 商城 · 商品 · 直播 · 退款（两个口径 + 整月明细）
 * 搜索 / 商城不是罗盘的独立报表，而是「载体·账号构成」里 account 为
 * 「搜索」「商城工具区」「商城其他」的到日渠道明细 —— 说明文件里会写清这个口径边界。
 *
 * 同时保留区间切片的原始 JSON，便于以后用别的口径重算。
 * ZIP 写入用纯 Node 实现（zlib + 手写结构），不引入新依赖，分发包也能跑。
 */
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const XLSX = require('xlsx');

const extraDaily = require('./extraDaily');
const refundLib = require('./refund');

const MISS = '未抓到数据';
const ARCHIVE_DIRNAME = '留存';

// ---------------- 极简 ZIP writer（deflate + UTF-8 文件名） ----------------
let CRC_TABLE = null;
function crcTable() {
  if (CRC_TABLE) return CRC_TABLE;
  CRC_TABLE = new Int32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    CRC_TABLE[i] = c;
  }
  return CRC_TABLE;
}
function crc32(buf) {
  const t = crcTable();
  let c = -1;
  for (let i = 0; i < buf.length; i++) c = t[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ -1) >>> 0;
}
function dosTime(d) {
  return {
    time: (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1),
    date: ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate(),
  };
}
class ZipWriter {
  constructor(file) {
    this.fd = fs.openSync(file, 'w');
    this.offset = 0;
    this.entries = [];
    this.now = dosTime(new Date());
  }
  _w(buf) { fs.writeSync(this.fd, buf); this.offset += buf.length; }
  add(name, bytes) {
    const buf = Buffer.isBuffer(bytes) ? bytes : Buffer.from(String(bytes), 'utf8');
    const nm = Buffer.from(name.replace(/\\/g, '/'), 'utf8');
    const crc = crc32(buf);
    const packed = zlib.deflateRawSync(buf, { level: 6 });
    const off = this.offset;
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4); lh.writeUInt16LE(0x0800, 6); lh.writeUInt16LE(8, 8);
    lh.writeUInt16LE(this.now.time, 10); lh.writeUInt16LE(this.now.date, 12);
    lh.writeUInt32LE(crc, 14); lh.writeUInt32LE(packed.length, 18);
    lh.writeUInt32LE(buf.length, 22);
    lh.writeUInt16LE(nm.length, 26); lh.writeUInt16LE(0, 28);
    this._w(lh); this._w(nm); this._w(packed);
    this.entries.push({ nm, crc, csize: packed.length, usize: buf.length, off });
  }
  addFile(name, file) { this.add(name, fs.readFileSync(file)); }
  finish() {
    const cdStart = this.offset;
    for (const e of this.entries) {
      const ch = Buffer.alloc(46);
      ch.writeUInt32LE(0x02014b50, 0);
      ch.writeUInt16LE(20, 4); ch.writeUInt16LE(20, 6);
      ch.writeUInt16LE(0x0800, 8); ch.writeUInt16LE(8, 10);
      ch.writeUInt16LE(this.now.time, 12); ch.writeUInt16LE(this.now.date, 14);
      ch.writeUInt32LE(e.crc, 16); ch.writeUInt32LE(e.csize, 20); ch.writeUInt32LE(e.usize, 24);
      ch.writeUInt16LE(e.nm.length, 28);
      ch.writeUInt32LE(e.off, 42);
      this._w(ch); this._w(e.nm);
    }
    const cdSize = this.offset - cdStart;
    const end = Buffer.alloc(22);
    end.writeUInt32LE(0x06054b50, 0);
    end.writeUInt16LE(this.entries.length, 8);
    end.writeUInt16LE(this.entries.length, 10);
    end.writeUInt32LE(cdSize, 12);
    end.writeUInt32LE(cdStart, 16);
    this._w(end);
    fs.closeSync(this.fd);
    return this.entries.length;
  }
}

// ---------------- Excel ----------------
function colFmt(header) {
  const h = String(header || '');
  if (/率|占比|转化率|ROI|费比/.test(h)) return '0.0000%';
  if (/金额|单价|消耗|客单|退款|券|补贴|GMV|成交/.test(h)) return '#,##0.00';
  if (/人数|订单|件数|次数|笔数|量|数$/.test(h)) return '#,##0';
  return '#,##0.00';
}
/** rows: 对象数组；cols: 列顺序。返回 xlsx buffer */
function xlsxBuf(sheets, log) {
  const wb = XLSX.utils.book_new();
  for (const sh of sheets) {
    const cols = sh.cols || [];
    const aoa = [cols];
    for (const r of sh.rows || []) aoa.push(cols.map(c => {
      const v = r[c];
      return (v === undefined || v === null) ? '' : v;
    }));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    if (ws['!ref']) {
      ws['!cols'] = cols.map(c => ({ wch: Math.min(28, Math.max(10, String(c).length * 2 + 2)) }));
      ws['!freeze'] = { xSplit: 0, ySplit: 1 };
      const range = XLSX.utils.decode_range(ws['!ref']);
      for (let c = 0; c <= range.e.c; c++) {
        const z = colFmt(cols[c]);
        for (let r = 1; r <= range.e.r; r++) {
          const cell = ws[XLSX.utils.encode_cell({ r, c })];
          if (cell && typeof cell.v === 'number' && z) cell.z = z;
        }
      }
    }
    XLSX.utils.book_append_sheet(wb, ws, String(sh.name).slice(0, 31));
  }
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx', compression: true });
  if (log) log(`  生成 ${sheets.map(s => s.name + '(' + (s.rows || []).length + '行)').join('、')} → ${(buf.length / 1048576).toFixed(1)}MB`);
  return buf;
}

function datesBetween(start, end) {
  const out = [];
  const d = new Date(start + 'T12:00:00');
  const last = new Date(end + 'T12:00:00');
  while (d <= last && out.length < 500) {
    out.push(d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'));
    d.setDate(d.getDate() + 1);
  }
  return out;
}
function ymd(d) { return d.toISOString().slice(0, 10); }

// ---------------- 主流程 ----------------
/**
 * @param {object} o { root, start, end, shops, outDir, log }
 * @returns {object} 留存记录
 */
function buildArchive(o) {
  const { root, start, end, shops, outDir, log = () => {} } = o;
  const dates = datesBetween(start, end);
  const dateSet = new Set(dates);
  const dirName = `抖店罗盘_留存_${start}_${end}`;
  const now = new Date();
  const p2 = n => String(n).padStart(2, '0');
  const stamp = `${now.getFullYear()}${p2(now.getMonth() + 1)}${p2(now.getDate())}-${p2(now.getHours())}${p2(now.getMinutes())}`;
  const id = `${start.replace(/-/g, '')}-${end.replace(/-/g, '')}_${stamp}`;
  const zipName = `${dirName}.zip`;
  const zipPath = path.join(outDir, zipName);
  const tmp = path.join(outDir, '.tmp_' + id);
  fs.mkdirSync(tmp, { recursive: true });

  const coverage = [];
  const notes = [];
  const zw = new ZipWriter(zipPath);
  const put = (rel, bytes) => zw.add(`${dirName}/${rel}`, Buffer.isBuffer(bytes) ? bytes : Buffer.from(String(bytes), 'utf8'));

  // 网页在线查看用：每写一份 Excel，同时把同一批行数据留成 gzip JSON。
  // 这样网站里看到的就是「留存那一刻」的快照，而不是当前实时库（罗盘数据会回溯更新）。
  const viewDir = path.join(outDir, 'view', id);
  fs.mkdirSync(viewDir, { recursive: true });
  const viewTables = [];
  const emit = (rel, sheets, label, logFn) => {
    const buf = xlsxBuf(sheets, logFn);
    put(rel, buf);
    const key = rel.replace(/[\\/]/g, '_').replace(/\.xlsx$/, '');
    const data = sheets.map(s => ({ name: s.name, cols: s.cols, rows: s.rows }));
    fs.writeFileSync(path.join(viewDir, key + '.json.gz'),
      zlib.gzipSync(Buffer.from(JSON.stringify(data)), { level: 6 }));
    viewTables.push({
      key, label, file: rel,
      sheets: data.map(s => ({ name: s.name, rows: s.rows.length, cols: s.cols.length })),
      big: data.reduce((a, s) => a + s.rows.length, 0) > 20000,
    });
    return buf;
  };

  const cacheDir = path.join(root, 'data', 'cache');
  const hashOf = n => require('crypto').createHash('md5').update(String(n)).digest('hex').slice(0, 12);

  // ===== 1. 交易按天 + 载体构成 / 搜索 / 商城 =====
  const salesRows = [];
  const carrierRows = [];
  const searchRows = [];
  const mallRows = [];
  const accountRows = [];
  const productDetailRows = [];
  // 网页「概览」用的轻量快照：这些数组在生成时本来就在内存里，顺手写一份，
  // 打开留存时不必再解压十几张 gz 表去现算。
  const overview = {
    sales: salesRows, carrier: carrierRows, search: searchRows,
    mall: mallRows, account: accountRows, refund: {}, extra: {},
  };
  const metricKeys = new Set();
  const METRICS = ['成交金额', '用户支付金额', '结算金额', '成交退款金额（支付时间）',
    '退款金额（支付时间）', '退款率（支付时间）', '投放消耗（店铺被投）', '投放贡献成交金额'];

  for (const shop of shops) {
    const file = path.join(cacheDir, hashOf(shop) + '.json');
    let cache = null;
    try { cache = JSON.parse(fs.readFileSync(file, 'utf8')); } catch (e) { log(`  ⚠ ${shop} 主缓存读不到：${e.message}`); }
    if (!cache) { coverage.push({ shop, kind: '交易', days: 0, rows: 0 }); continue; }

    // 区间切片原始数据（只保留区间内的 daily 与下钻行，体积可控）
    const slice = {
      shopName: shop, start, end, meta: cache.meta,
      daily: {}, carrier: [], account: [], product: [],
    };
    for (const d of dates) {
      const day = (cache.daily || {})[d];
      if (!day) continue;
      slice.daily[d] = day;
      for (const [scope, obj] of Object.entries(day)) {
        for (const k of Object.keys(obj || {})) metricKeys.add(k);
        salesRows.push({ 店铺: shop, 日期: d, 口径: scope, ...obj });
      }
    }
    for (const r of (cache.carrier || [])) {
      if (!dateSet.has(String(r.date))) continue;
      const m = r.metrics || {};
      const row = {
        店铺: shop, 日期: r.date, 口径: r.scope || '', 载体: r.carrier || '',
        账号: r.account || '', 抖音号: r.douyinId || '',
      };
      for (const k of METRICS) row[k] = m[k] === undefined ? '' : m[k];
      carrierRows.push(row);
      if (/搜索/.test(String(r.account))) searchRows.push(row);
      if (/商城/.test(String(r.account))) mallRows.push(row);
      slice.carrier.push(r);
    }
    for (const r of (cache.account || [])) {
      if (!dateSet.has(String(r.date))) continue;
      const row = { 店铺: shop, 日期: r.date, 账号: r.name || '', 类型: r.type || '', 口径: r.scope || '', 抖音号: r.douyinId || '' };
      for (const k of METRICS) row[k] = (r.metrics || {})[k] === undefined ? '' : (r.metrics || {})[k];
      accountRows.push(row);
      slice.account.push(r);
    }
    for (const r of (cache.product || [])) {
      if (!dateSet.has(String(r.date))) continue;
      const row = { 店铺: shop, 日期: r.date, 商品名称: r.name || '', 商品ID: r.productId || '', 载体: r.carrier || '' };
      for (const [k, v] of Object.entries(r.metrics || {})) row[k] = v === undefined ? '' : v;
      productDetailRows.push(row);
      slice.product.push(r);
    }
    put(`原始数据/成交_${shop}.json`, JSON.stringify(slice));
    coverage.push({ shop, kind: '交易', days: Object.keys(slice.daily).length, rows: slice.carrier.length });
    log(`  ${shop}：交易 ${Object.keys(slice.daily).length} 天，载体 ${slice.carrier.length} 行`);
  }

  const salesCols = ['店铺', '日期', '口径', ...[...metricKeys].sort()];
  emit('01_交易_按天明细.xlsx', [{ name: '交易按天', cols: salesCols, rows: salesRows }], '交易 · 按天明细', log);

  const carrierCols = ['店铺', '日期', '口径', '载体', '账号', '抖音号', ...METRICS];
  emit('03_载体构成_按天.xlsx', [{ name: '载体账号构成', cols: carrierCols, rows: carrierRows }], '载体构成 · 按天', log);
  emit('04_搜索_按天.xlsx', [{ name: '搜索渠道', cols: carrierCols, rows: searchRows }], '搜索渠道 · 按天', log);
  emit('05_商城_按天.xlsx', [{ name: '商城渠道', cols: carrierCols, rows: mallRows }], '商城渠道 · 按天', log);
  emit('03b_账号构成_按天.xlsx', [{ name: '账号构成', cols: ['店铺', '日期', '账号', '类型', '口径', '抖音号', ...METRICS], rows: accountRows }], '账号构成 · 按天', log);
  emit('03c_商品构成_按天.xlsx', [{
    name: '商品构成',
    cols: ['店铺', '日期', '商品名称', '商品ID', '载体', ...[...new Set(productDetailRows.flatMap(r => Object.keys(r)))].filter(c => !['店铺', '日期', '商品名称', '商品ID', '载体'].includes(c))],
    rows: productDetailRows,
  }], '商品构成（交易下钻）· 按天', log);

  // ===== 1b. 独立报表：搜索概况 / 商品卡（罗盘独立页面的下载明细，不是成交口径的渠道拆分）=====
  // 与「载体·账号构成」里按账号名筛出的搜索/商城渠道完全不同：这里才是罗盘
  // 「搜索分析」「商品卡」独立报表的曝光人数、点击率、搜索词流量等指标。
  const insightRows = { search: [], merchant: [] };
  for (const [kind, label, file] of [
    ['search', '搜索概况', '04_搜索概况_独立报表.xlsx'],
    ['merchant', '商品卡', '05_商品卡_独立报表.xlsx'],
  ]) {
    const rows = [];
    const colsSet = new Set();
    let days = 0;
    for (const shop of shops) {
      for (const snap of extraDaily.loadRange(shop, kind, start, end)) {
        const hs = snap.headers || [];
        hs.forEach(c => colsSet.add(c));
        for (const r of (snap.rows || [])) {
          rows.push({ 店铺: shop, 日期: snap.date, ...r });
        }
        days++;
      }
    }
    insightRows[kind] = rows;
    coverage.push({ shop: `${shops.length} 店`, kind: label, days, rows: rows.length });
    const cols = ['店铺', '日期', ...[...colsSet]];
    emit(file, [{ name: label, cols, rows }], `${label} · 独立报表（按天）`, log);
    log(`${label}：${days} 个店·天，${rows.length} 行`);
  }

  // ===== 2. 商品 / 直播 按天快照 =====
  for (const [kind, label, prefix] of [['product', '商品', '02_商品_按天'], ['live', '直播', '06_直播_按天']]) {
    overview.extra[kind] = [];
    const allCols = new Set();
    const perShop = [];
    let totalRows = 0, snapCount = 0, missingCols = 0;
    for (const shop of shops) {
      const snaps = extraDaily.loadRange(shop, kind, start, end);
      // 列模板按店铺各自算：罗盘的「指标配置」是每店独立保存的，
      // 拿全店并集当表头会给每家店凭空造出几十万个「未抓到数据」单元格。
      const shopCols = new Set();
      const rows = [];
      for (const snap of snaps) {
        const hs = snap.headers || [];
        hs.forEach(c => { shopCols.add(c); allCols.add(c); });
        for (const r of snap.rows || []) {
          const row = { 店铺: shop, 日期: snap.date };
          for (const c of hs) row[c] = r[c] === undefined ? '' : r[c];
          rows.push(row);
        }
        // 原始快照一并留存（用源文件复制，避免重新序列化）
        const src = extraDaily.dailyFile(shop, kind, snap.date);
        if (fs.existsSync(src)) zw.addFile(`${dirName}/原始数据/${kind}按天/${path.basename(src)}`, src);
        snapCount++;
      }
      perShop.push({ shop, rows, cols: ['店铺', '日期', ...[...shopCols].sort((a, b) => a.localeCompare(b, 'zh'))] });
      totalRows += rows.length;
      coverage.push({ shop, kind: label, days: snaps.length, rows: rows.length, cols: shopCols.size });
    }
    for (const s of perShop) {
      const cols = s.cols;
      // 只有「这家店自己的模板里本来有、但那天快照没给」的列才写「未抓到数据」
      for (const row of s.rows) for (const c of cols) if (!(c in row)) { row[c] = MISS; missingCols++; }
      const sumCols = cols.filter(c => /金额|订单|件数|人数|次数|补贴|券|消耗/.test(c)
        && !/率|占比|单价|转化|效率/.test(c)).slice(0, 40);
      const byDay = new Map();
      for (const r of s.rows) {
        const d = r['日期'];
        if (!byDay.has(d)) byDay.set(d, { 店铺: s.shop, 日期: d, 行数: 0 });
        const acc = byDay.get(d);
        acc['行数']++;
        for (const c of sumCols) {
          const v = r[c];
          if (typeof v === 'number' && isFinite(v)) acc[c] = (acc[c] || 0) + v;
        }
      }
      emit(`${prefix}/${s.shop}.xlsx`, [
        { name: '按天明细', cols, rows: s.rows },
        { name: '按日汇总', cols: ['店铺', '日期', '行数', ...sumCols], rows: [...byDay.values()] },
      ], `${label} · ${s.shop}`, (m) => log(`  ${label}·${s.shop} ${m}`));
      overview.extra[kind].push(...byDay.values());
    }
    log(`  ${label}：${snapCount} 个快照 / ${totalRows} 行，缺列单元格 ${missingCols} 个`);
  }

  // ===== 3. 退款：两口径按天 + 整月明细 =====
  const months = [...new Set(dates.map(d => d.slice(0, 7)))];
  for (const [scope, label, prefix] of [['pay', '支付时间', '07_退款_支付时间'], ['rt', '退款时间', '08_退款_退款时间']]) {
    const dayRows = [];
    overview.refund[scope] = dayRows;
    const detailSheets = { 退款商品: [], 退款原因: [], 退款载体: [] };
    for (const shop of shops) {
      const snaps = refundLib.loadDays(shop, scope, start, end);
      for (const snap of snaps) {
        const sums = refundLib.stageSums(snap.rows || []);
        dayRows.push({
          店铺: shop, 日期: snap.date, 口径: label,
          退款金额: sums.all.amount, 退款订单数: sums.all.orders, 退款人数: sums.all.people,
          发货前退款金额: sums.pre.amount, 未收货退款金额: sums.unrecv.amount,
          已收货退款金额: sums.recv.amount, 已收货退货退款金额: sums.return.amount,
        });
        const src = path.join(refundLib.DAILY_DIR, `${refundLib.shopHash(shop)}.${scope}.${snap.date}.json`);
        if (fs.existsSync(src)) zw.addFile(`${dirName}/原始数据/退款按天/${path.basename(src)}`, src);
      }
      for (const m of months) {
        const d = refundLib.loadDetail(shop, scope, m);
        if (!d) continue;
        for (const [k, arr] of Object.entries(d.sheets || {})) {
          if (!detailSheets[k]) detailSheets[k] = [];
          for (const r of arr || []) detailSheets[k].push({ 店铺: shop, 月份: m, ...r });
        }
        const src = path.join(refundLib.DETAIL_DIR, `${refundLib.shopHash(shop)}.${scope}.${m}.json`);
        if (fs.existsSync(src)) zw.addFile(`${dirName}/原始数据/退款明细/${path.basename(src)}`, src);
      }
      coverage.push({ shop, kind: '退款·' + label, days: snaps.length, rows: (snaps || []).reduce((a, s) => a + (s.rows || []).length, 0) });
    }
    const cols = ['店铺', '日期', '口径', '退款金额', '退款订单数', '退款人数', '发货前退款金额', '未收货退款金额', '已收货退款金额', '已收货退货退款金额'];
    const sheets = [{ name: '按天汇总', cols, rows: dayRows }];
    for (const [k, rows] of Object.entries(detailSheets)) {
      if (!rows.length) continue;
      const dc = [...new Set(rows.flatMap(r => Object.keys(r)))];
      sheets.push({ name: k, cols: ['店铺', '月份', ...dc.filter(c => c !== '店铺' && c !== '月份')], rows });
    }
    emit(`${prefix}.xlsx`, sheets, `退款 · ${label}`, log);
  }

  // ===== 4. 说明 + 完整度 =====
  const kinds = ['交易', '商品', '直播', '退款·支付时间', '退款·退款时间'];
  const zeroLive = coverage.filter(x => x.kind === '直播' && !x.rows).map(x => x.shop);
  const prodCov = coverage.filter(x => x.kind === '商品');
  const prodCols = prodCov.filter(x => x.rows > 0 && x.cols).map(x => x.cols);
  if (zeroLive.length) notes.push(`直播：${zeroLive.join('、')} 在该区间没有直播数据（罗盘未给行，不是抓丢）`);
  if (prodCols.length) notes.push(`商品列数按店铺不同：${Math.min(...prodCols)}~${Math.max(...prodCols)} 列，缺列已标「${MISS}」`);
  const prodEmpty = prodCov.filter(x => !x.rows).map(x => x.shop);
  if (prodEmpty.length) notes.push(`商品：${prodEmpty.join('、')} 在该区间没有商品数据（0 行，未计入列数统计）`);
  const insSearchDays = new Set(insightRows.search.map(r => r.日期)).size;
  const insMerDays = new Set(insightRows.merchant.map(r => r.日期)).size;
  notes.push(`独立报表：搜索概况已抓到 ${insSearchDays} 天、商品卡 ${insMerDays} 天`
    + (insSearchDays + insMerDays ? '' : '（该区间没抓到，先用「抓取这个区间」补抓）'));
  // 2027-01-01 罗盘商品卡载体口径升级：区间跨到新口径时在说明里写明（历史不回溯）
  const scaleNotes = [];
  if (String(end) >= '2027-01-01') {
    if (String(start) < '2027-01-01') {
      scaleNotes.push('  6. ⚠ 本区间跨 2027-01-01 罗盘载体口径切换：此前「其他」单独列示（旧口径），');
      scaleNotes.push('     此后原「其他」（抖音商城 App / 红果 / 豆包等）并入「商品卡」（新口径），前后不可直接环比。');
    } else {
      scaleNotes.push('  6. 罗盘 2027-01-01 起新口径：原「其他」载体已并入「商品卡」，');
      scaleNotes.push('     载体为 直播 / 短视频 / 商品卡 / 图文 四类（直播、短视频、图文口径不变）。');
    }
  }
  const coverLines = kinds.map(k => {
    const g = coverage.filter(x => x.kind === k);
    return `  ${k.padEnd(16)} ${g.length} 家店，共 ${g.reduce((a, x) => a + x.days, 0)} 个店·天，${g.reduce((a, x) => a + x.rows, 0)} 行`;
  });
  const explain = [
    '抖店罗盘 · 数据留存',
    '========================================================',
    `区间：${start} ~ ${end}（${dates.length} 天）`,
    `店铺：${shops.length} 家 —— ${shops.join('、')}`,
    `生成时间：${new Date().toLocaleString('zh-CN', { hour12: false })}`,
    '',
    '【包含的数据，全部到日】',
    ...coverLines,
    `  搜索渠道          来自「载体·账号构成」中账号=搜索 的到日明细（${searchRows.length} 行）`,
    `  商城渠道          来自账号含「商城」的到日明细（${mallRows.length} 行）`,
    `  04_搜索概况_独立报表  罗盘搜索分析页的曝光/点击/转化/流量（${insightRows.search.length} 行，${insSearchDays} 天）`,
    `  05_商品卡_独立报表    罗盘商品卡页的商品流量明细（${insightRows.merchant.length} 行，${insMerDays} 天）`,
    '',
    '【文件说明】',
    '  01_交易_按天明细.xlsx    全店 / 自营 / 合作(达播) 三口径，每行=店铺+日期+口径',
    '  02_商品_按天/           每店一个 xlsx：按天明细 + 按日汇总两个 sheet',
    '  03_载体构成_按天.xlsx    载体 × 账号 × 口径 × 8 指标',
    '  03b_账号构成 / 03c_商品构成   交易页导出的下钻明细，按天',
    '  04_搜索_按天 / 05_商城_按天    成交口径的渠道拆分（账号=搜索/商城），不是独立报表',
    '  04_搜索概况_独立报表 / 05_商品卡_独立报表',
    '                            罗盘「搜索分析」「商品卡」独立报表：曝光人数、点击率、转化率、流量',
    '  06_直播_按天/            每店一个 xlsx',
    '  07 / 08_退款_*          支付时间、退款时间两口径；含按天汇总与整月明细',
    '  原始数据/               区间切片的原始 JSON，可用别的口径重算',
    '',
    '【口径与边界，重要】',
    '  1. 搜索/商城有两类，别混用：',
    '     · 04_搜索_按天 / 05_商城_按天 —— 成交口径的渠道拆分（载体·账号构成里账号=搜索/商城），',
    '       只有成交金额等成交指标；',
    '     · 04_搜索概况_独立报表 / 05_商品卡_独立报表 —— 罗盘独立页面的下载明细，',
    '       才是搜索词、曝光人数、点击率、流量等运营指标。后者需先用「抓取这个区间」补抓，',
    '       没抓到的日期在表里以空行体现，不会拿渠道拆分的数据冒充。',
    '  2. 退款两口径不要混：支付时间=归到原订单下单日（看当天卖得好不好）；',
    '     退款时间=按退款发生日（对账 / 现金流）。罗盘退款数据最早只到 2026-08-01。',
    '  3. 商品导出列由罗盘「指标配置」决定且每店各存一套，每店用自己的列模板建表。',
    `     本次区间内有缺列：单元格写「${MISS}」表示那天罗盘模板没给这一列；`,
    '     列存在但罗盘给空值时才留空。补抓那一天可补全。',
    '  4. 数字保留原始值未取整；金额两位小数、比率四位百分比、人数/订单整数（Excel 显示格式）。',
    '  5. 罗盘数据会回溯更新，跨天重抓同一天数值略有差异属正常。',
    ...scaleNotes,
    '',
    '【本次实际缺口】',
    ...notes.map(n => '  · ' + n),
    '',
    '【完整度明细】见 完整度.json',
  ].join('\r\n');
  put('00_说明.txt', '\uFEFF' + explain);
  put('完整度.json', JSON.stringify({ start, end, shops, coverage, notes, generatedAt: new Date().toISOString() }, null, 2));

  fs.writeFileSync(path.join(viewDir, 'overview.json.gz'),
    zlib.gzipSync(Buffer.from(JSON.stringify(overview)), { level: 6 }));
  fs.writeFileSync(path.join(viewDir, 'index.json'),
    JSON.stringify({ id, start, end, tables: viewTables }, null, 2));
  const count = zw.finish();
  fs.rmSync(tmp, { recursive: true, force: true });
  const bytes = fs.statSync(zipPath).size;
  log(`  ZIP 完成：${count} 个条目，${(bytes / 1048576).toFixed(1)} MB；在线查看表 ${viewTables.length} 张`);

  return {
    id, name: dirName, start, end, file: zipName, bytes,
    createdAt: new Date().toISOString(),
    shops: shops.length, days: dates.length, entries: count,
    shopNames: shops, dateList: dates, tables: viewTables,
    rows: {
      交易: salesRows.length, 商品构成: productDetailRows.length, 载体: carrierRows.length,
      搜索: searchRows.length, 商城: mallRows.length,
      搜索概况: insightRows.search.length, 商品卡: insightRows.merchant.length,
      退款: coverage.filter(x => x.kind.startsWith('退款')).reduce((a, x) => a + x.days, 0),
    },
    coverage, notes,
  };
}

function indexPath(outDir) { return path.join(outDir, 'index.json'); }
function readIndex(outDir) {
  try { const j = JSON.parse(fs.readFileSync(indexPath(outDir), 'utf8')); return Array.isArray(j.items) ? j.items : []; }
  catch (e) { return []; }
}
function writeIndex(outDir, items) {
  fs.mkdirSync(outDir, { recursive: true });
  fs.writeFileSync(indexPath(outDir), JSON.stringify({ items }, null, 2), 'utf8');
}

module.exports = { buildArchive, readIndex, writeIndex, ARCHIVE_DIRNAME, MISS };
