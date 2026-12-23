/**
 * 数据库备份（导出 / 导入）
 *
 * 支持按「数据类型 + 时间范围」导出：
 *   sales       成交数据（data/cache 按天筛选 + data/daily）
 *   net         NET 日报（data/net/months/YYYY-MM.json，按报表月份筛选；导入同月覆盖、跨月保留）
 *   extra       商品 / 直播明细（data/extra-daily，按文件名日期筛选）
 *   refund      退款明细（data/refund-detail，按月份筛选）
 *   competitor  竞品数据（data/competitor，不含 exports）
 *   feigua      飞瓜数据（data/feigua，按直播日筛选 rooms）
 *   archive     归档数据（data/archive）
 *   retention   留存包（data/留存）
 *   config      系统配置（config/*.json，排除登录探测缓存）
 *
 * 不含 data/profiles（浏览器登录环境）、data/downloads、data/exports。
 * 打包格式是标准 zip，自己实现读写，不依赖第三方库。
 *
 * 导入采用「逐文件合并覆盖」：
 *   备份里有的文件写入/覆盖本机，备份里没有的本机数据保留；
 *   成交缓存按天合并、飞瓜索引按 roomId 合并、留存索引按日期区间合并。
 */
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');

const DATA_DIRS = ['cache', 'extra-daily', 'competitor', 'feigua', 'refund-detail', 'archive', 'daily', '留存', 'net'];
const EXCLUDE_DATA_PREFIXES = ['data/competitor/exports/'];
const CONFIG_SKIP = new Set(['login-state.json', 'pending.json']);
const TMP_DIRNAME = '_backup_tmp';
const MANIFEST_NAME = '_backup_manifest.json';

const TYPES = [
  { id: 'sales', label: '成交数据', desc: '成交汇总与交易 / 商品构成 / 载体账号下钻' },
  { id: 'net', label: 'NET 日报', desc: 'AS Daily Report 的 NET 月份数据（_Total 与每日 NET）' },
  { id: 'extra', label: '商品 / 直播明细', desc: '商品・直播按天明细（数据量较大）' },
  { id: 'refund', label: '退款明细', desc: '退款整月商品 / 原因 / 载体明细' },
  { id: 'competitor', label: '竞品数据', desc: '竞品品牌 / 商品 / 店铺数据（不含导出历史）' },
  { id: 'feigua', label: '飞瓜数据', desc: '飞瓜直播房间明细' },
  { id: 'archive', label: '归档数据', desc: '历史归档表与快照' },
  { id: 'retention', label: '留存包', desc: '留存 ZIP、在线查看快照与索引' },
  { id: 'config', label: '系统配置', desc: '店铺 / 定时 / 账号等配置（含账号信息）' },
];
const TYPE_IDS = TYPES.map((t) => t.id);

// ---------------- CRC32 ----------------
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    t[i] = c >>> 0;
  }
  return t;
})();
function crc32(buf) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

function dosTime(ms) {
  const t = new Date(ms || Date.now());
  const year = Math.max(1980, t.getFullYear());
  return {
    time: ((t.getHours() & 31) << 11) | ((t.getMinutes() & 63) << 5) | ((Math.floor(t.getSeconds() / 2)) & 31),
    date: (((year - 1980) & 127) << 9) | (((t.getMonth() + 1) & 15) << 5) | (t.getDate() & 31),
  };
}

const sleepTick = () => new Promise((r) => setImmediate(r));

function isExcludedRel(rel) {
  return EXCLUDE_DATA_PREFIXES.some((p) => rel === p.slice(0, -1) || rel.startsWith(p));
}

// ---------------- 时间范围 ----------------
function normRange(opts) {
  let start = String((opts && opts.start) || '').trim();
  let end = String((opts && opts.end) || '').trim();
  const re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(start)) start = '';
  if (!re.test(end)) end = '';
  if (start && end && start > end) { const t = start; start = end; end = t; }
  return { start, end, ranged: !!(start || end) };
}

function inRange(date, start, end) {
  const d = String(date || '');
  if (!d) return false;
  if (start && d < start) return false;
  if (end && d > end) return false;
  return true;
}

// ---------------- 遍历 / 收集 ----------------
function walkFiles(absDir, zipBase, cb, opts) {
  const o = opts || {};
  let ents;
  try { ents = fs.readdirSync(absDir, { withFileTypes: true }); } catch (e) { return; }
  ents.sort((a, b) => a.name.localeCompare(b.name));
  for (const e of ents) {
    const abs = path.join(absDir, e.name);
    const rel = zipBase ? (zipBase + '/' + e.name) : e.name;
    if (e.isDirectory()) {
      if (o.skipDir && o.skipDir(rel)) continue;
      walkFiles(abs, rel, cb, o);
    } else if (e.isFile()) {
      if (o.skipFile && o.skipFile(rel, e.name)) continue;
      let st;
      try { st = fs.statSync(abs); } catch (_) { continue; }
      cb({ abs, rel, size: st.size, mtimeMs: st.mtimeMs, name: e.name });
    }
  }
}

function collectPlan(root, opts) {
  const o = opts || {};
  const { start, end, ranged } = normRange(o);
  let sel;
  if (Array.isArray(o.types)) sel = new Set(o.types.filter((id) => TYPE_IDS.includes(id)));
  else sel = new Set(TYPE_IDS);

  const files = [];
  const configFiles = [];
  const byType = {};
  for (const id of TYPE_IDS) byType[id] = { files: 0, bytes: 0 };
  let sourceBytes = 0;

  const add = (item, typeId) => {
    item.type = typeId;
    files.push(item);
    const sz = item.size || 0;
    sourceBytes += sz;
    byType[typeId].files++;
    byType[typeId].bytes += sz;
  };

  // 1) 成交数据：cache（按天筛选 daily 主缓存）+ daily
  if (sel.has('sales')) {
    walkFiles(path.join(root, 'data', 'cache'), 'data/cache', (f) => {
      const isDailyMain = /^[0-9a-f]{12}\.json$/.test(f.name);
      add(Object.assign({}, f, { mode: (ranged && isDailyMain) ? 'cache-filter' : 'raw' }), 'sales');
    });
    walkFiles(path.join(root, 'data', 'daily'), 'data/daily', (f) => {
      add(Object.assign({}, f, { mode: 'raw' }), 'sales');
    });
  }

  // 1.5) NET 日报：data/net/months/YYYY-MM.json（按报表月份，时间范围按月筛选）
  if (sel.has('net')) {
    try { require('./netReport').listMonths(root); } catch (e) {}   // 旧版 latest.json 自动迁移成月份文件
    const loM = start ? start.slice(0, 7) : '';
    const hiM = end ? end.slice(0, 7) : '';
    walkFiles(path.join(root, 'data', 'net', 'months'), 'data/net/months', (f) => {
      const m = f.name.match(/^(\d{4}-\d{2})\.json$/);
      if (!m) return;
      if (ranged) {
        if (loM && m[1] < loM) return;
        if (hiM && m[1] > hiM) return;
      }
      add(Object.assign({}, f, { mode: 'raw' }), 'net');
    });
  }

  // 2) 商品 / 直播明细：文件名里带日期 YYYY-MM-DD
  if (sel.has('extra')) {
    walkFiles(path.join(root, 'data', 'extra-daily'), 'data/extra-daily', (f) => {
      if (ranged) {
        const m = f.name.match(/\.(\d{4}-\d{2}-\d{2})\.json$/);
        if (!m || !inRange(m[1], start, end)) return;
      }
      add(Object.assign({}, f, { mode: 'raw' }), 'extra');
    });
  }

  // 3) 退款明细：文件名里带月份 YYYY-MM，时间范围按整月筛选
  if (sel.has('refund')) {
    const loM = start ? start.slice(0, 7) : '';
    const hiM = end ? end.slice(0, 7) : '';
    walkFiles(path.join(root, 'data', 'refund-detail'), 'data/refund-detail', (f) => {
      if (ranged) {
        const m = f.name.match(/\.(\d{4}-\d{2})\.json$/);
        if (m) {
          if (loM && m[1] < loM) return;
          if (hiM && m[1] > hiM) return;
        }
      }
      add(Object.assign({}, f, { mode: 'raw' }), 'refund');
    });
  }

  // 4) 竞品数据（不含导出历史；按整份导出，不做时间筛选）
  if (sel.has('competitor')) {
    walkFiles(path.join(root, 'data', 'competitor'), 'data/competitor', (f) => {
      if (isExcludedRel(f.rel)) return;
      add(Object.assign({}, f, { mode: 'raw' }), 'competitor');
    }, { skipDir: (rel) => isExcludedRel(rel) });
  }

  // 5) 飞瓜数据：按 rooms[].day 筛选
  if (sel.has('feigua')) {
    const fgDir = path.join(root, 'data', 'feigua');
    if (!ranged) {
      walkFiles(fgDir, 'data/feigua', (f) => add(Object.assign({}, f, { mode: 'raw' }), 'feigua'));
    } else {
      const acc = path.join(fgDir, 'accounts.json');
      if (fs.existsSync(acc)) {
        let st; try { st = fs.statSync(acc); } catch (_) {}
        if (st) add({ abs: acc, rel: 'data/feigua/accounts.json', size: st.size, mtimeMs: st.mtimeMs, name: 'accounts.json', mode: 'raw' }, 'feigua');
      }
      walkFiles(path.join(fgDir, 'export'), 'data/feigua/export', (f) => add(Object.assign({}, f, { mode: 'raw' }), 'feigua'));
      const idxPath = path.join(fgDir, 'index.json');
      if (fs.existsSync(idxPath)) {
        let idx = null;
        try { idx = JSON.parse(fs.readFileSync(idxPath, 'utf8')); } catch (e) {}
        const rooms = (idx && Array.isArray(idx.rooms)) ? idx.rooms : [];
        const kept = rooms.filter((r) => r && inRange(r.day, start, end));
        let st; try { st = fs.statSync(idxPath); } catch (_) {}
        if (st) add({ abs: idxPath, rel: 'data/feigua/index.json', size: st.size, mtimeMs: st.mtimeMs, name: 'index.json', mode: 'feigua-index' }, 'feigua');
        for (const r of kept) {
          const rid = String(r.roomId || '');
          if (!rid) continue;
          const p = path.join(fgDir, 'rooms', rid + '.json');
          if (!fs.existsSync(p)) continue;
          let ps; try { ps = fs.statSync(p); } catch (_) { continue; }
          add({ abs: p, rel: 'data/feigua/rooms/' + rid + '.json', size: ps.size, mtimeMs: ps.mtimeMs, name: rid + '.json', mode: 'raw' }, 'feigua');
        }
      } else {
        walkFiles(fgDir, 'data/feigua', (f) => add(Object.assign({}, f, { mode: 'raw' }), 'feigua'));
      }
    }
  }

  // 6) 归档数据
  if (sel.has('archive')) {
    walkFiles(path.join(root, 'data', 'archive'), 'data/archive', (f) => add(Object.assign({}, f, { mode: 'raw' }), 'archive'));
  }

  // 7) 留存包
  if (sel.has('retention')) {
    walkFiles(path.join(root, 'data', '留存'), 'data/留存', (f) => add(Object.assign({}, f, { mode: 'raw' }), 'retention'));
  }

  // 8) 系统配置
  if (sel.has('config')) {
    const cfgDir = path.join(root, 'config');
    let names = [];
    try { names = fs.readdirSync(cfgDir); } catch (e) {}
    names.filter((n) => n.endsWith('.json') && !CONFIG_SKIP.has(n)).sort().forEach((n) => {
      const abs = path.join(cfgDir, n);
      let st; try { st = fs.statSync(abs); } catch (_) { return; }
      if (!st.isFile()) return;
      configFiles.push(n);
      add({ abs, rel: 'config/' + n, size: st.size, mtimeMs: st.mtimeMs, name: n, mode: 'raw' }, 'config');
    });
  }

  const types = TYPE_IDS.filter((id) => sel.has(id));
  const dataDirs = [...new Set(files.map((f) => {
    const m = f.rel.match(/^data\/([^/]+)\//);
    return m ? m[1] : '';
  }).filter(Boolean))];
  return { files, byType, configFiles, sourceBytes, types, dataDirs, start, end, ranged };
}

// ---------------- 写 zip ----------------
class ZipWriter {
  constructor(file) {
    this.fd = fs.openSync(file, 'w');
    this.offset = 0;
    this.central = [];
    this.count = 0;
  }
  _write(buf) {
    let off = 0;
    while (off < buf.length) off += fs.writeSync(this.fd, buf, off, buf.length - off);
    this.offset += buf.length;
  }
  addFile(name, data, mtimeMs) {
    if (this.count >= 0xFFFE || this.offset >= 0xFFFFFFFF) throw new Error('数据量超出 zip 格式上限');
    const nameBuf = Buffer.from(name, 'utf8');
    const crc = crc32(data);
    let method = 8;
    let comp = zlib.deflateRawSync(data, { level: 1 });
    if (comp.length >= data.length) { method = 0; comp = data; }
    const { time, date } = dosTime(mtimeMs);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(0x0800, 6);
    lh.writeUInt16LE(method, 8);
    lh.writeUInt16LE(time, 10);
    lh.writeUInt16LE(date, 12);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(comp.length, 18);
    lh.writeUInt32LE(data.length, 22);
    lh.writeUInt16LE(nameBuf.length, 26);
    lh.writeUInt16LE(0, 28);
    const localOff = this.offset;
    this._write(lh);
    this._write(nameBuf);
    if (comp.length) this._write(comp);
    this.central.push({ nameBuf, method, time, date, crc, compSize: comp.length, size: data.length, localOff });
    this.count++;
  }
  close() {
    const start = this.offset;
    for (const c of this.central) {
      const h = Buffer.alloc(46);
      h.writeUInt32LE(0x02014b50, 0);
      h.writeUInt16LE(20, 4);
      h.writeUInt16LE(20, 6);
      h.writeUInt16LE(0x0800, 8);
      h.writeUInt16LE(c.method, 10);
      h.writeUInt16LE(c.time, 12);
      h.writeUInt16LE(c.date, 14);
      h.writeUInt32LE(c.crc, 16);
      h.writeUInt32LE(c.compSize, 20);
      h.writeUInt32LE(c.size, 24);
      h.writeUInt16LE(c.nameBuf.length, 28);
      h.writeUInt16LE(0, 30);
      h.writeUInt16LE(0, 32);
      h.writeUInt16LE(0, 34);
      h.writeUInt16LE(0, 36);
      h.writeUInt32LE(0, 38);
      h.writeUInt32LE(c.localOff, 42);
      this._write(h);
      this._write(c.nameBuf);
    }
    const cdSize = this.offset - start;
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(0, 4);
    eocd.writeUInt16LE(0, 6);
    eocd.writeUInt16LE(this.count, 8);
    eocd.writeUInt16LE(this.count, 10);
    eocd.writeUInt32LE(cdSize, 12);
    eocd.writeUInt32LE(start, 16);
    eocd.writeUInt16LE(0, 20);
    this._write(eocd);
    fs.closeSync(this.fd);
  }
}

// ---------------- 导出时的数据筛选 ----------------
function filterCacheObj(j, start, end) {
  if (!j || !j.daily || typeof j.daily !== 'object' || Array.isArray(j.daily)) return j;
  const daily = {};
  for (const [d, v] of Object.entries(j.daily)) if (inRange(d, start, end)) daily[d] = v;
  const out = Object.assign({}, j, { daily });
  let any = Object.keys(daily).length > 0;
  for (const k of ['carrier', 'account', 'product']) {
    if (Array.isArray(j[k])) {
      out[k] = j[k].filter((r) => r && inRange(String(r.date || ''), start, end));
      if (out[k].length) any = true;
    }
  }
  if (!any) return null;
  out.meta = Object.assign({}, j.meta || {}, { filteredRange: { start: start || '', end: end || '' } });
  return out;
}

async function buildBackup(root, outPath, onProgress, opts) {
  const plan = collectPlan(root, opts);
  let pkgVer = '';
  try { pkgVer = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8')).version || ''; } catch (e) {}
  const w = new ZipWriter(outPath);
  try {
    let filesDone = 0, bytesDone = 0, skipped = 0, added = 0;
    for (const item of plan.files) {
      let buf = null;
      try {
        if (item.mode === 'cache-filter') {
          const j = JSON.parse(fs.readFileSync(item.abs, 'utf8'));
          const f = filterCacheObj(j, plan.start, plan.end);
          if (f) buf = Buffer.from(JSON.stringify(f), 'utf8');
        } else if (item.mode === 'feigua-index') {
          const j = JSON.parse(fs.readFileSync(item.abs, 'utf8'));
          const rooms = (Array.isArray(j.rooms) ? j.rooms : []).filter((r) => r && inRange(r.day, plan.start, plan.end));
          const f = Object.assign({}, j, { rooms, count: rooms.length, filteredRange: { start: plan.start || '', end: plan.end || '' } });
          buf = Buffer.from(JSON.stringify(f), 'utf8');
        } else {
          buf = fs.readFileSync(item.abs);
        }
      } catch (e) { buf = null; }
      filesDone++;
      if (!buf) { skipped++; }
      else {
        w.addFile(item.rel, buf, item.mtimeMs);
        added++;
        bytesDone += buf.length;
      }
      if (onProgress && (filesDone % 2 === 0 || filesDone === plan.files.length)) {
        onProgress({ filesDone, filesTotal: plan.files.length, bytesDone, bytesTotal: plan.sourceBytes, skipped });
      }
      if (filesDone % 2 === 0) await sleepTick();
    }
    const manifest = {
      app: 'douyin-compass',
      kind: 'data-backup',
      format: 2,
      version: pkgVer,
      exportedAt: new Date().toISOString(),
      types: plan.types,
      range: { start: plan.start, end: plan.end },
      ranged: plan.ranged,
      dirs: plan.dataDirs,
      configFiles: plan.configFiles,
      files: added,
      sourceBytes: plan.sourceBytes,
      skipped,
    };
    w.addFile(MANIFEST_NAME, Buffer.from(JSON.stringify(manifest, null, 2), 'utf8'), Date.now());
    w.close();
    return manifest;
  } catch (e) {
    try { fs.closeSync(w.fd); } catch (_) {}
    throw e;
  }
}

// ---------------- 读 zip ----------------
function readExact(fd, buf, position) {
  let off = 0;
  while (off < buf.length) {
    const n = fs.readSync(fd, buf, off, buf.length - off, position + off);
    if (n <= 0) throw new Error('备份文件不完整');
    off += n;
  }
}

function openZip(zipPath) {
  const fd = fs.openSync(zipPath, 'r');
  try {
    const size = fs.fstatSync(fd).size;
    if (size < 22) throw new Error('文件太小，不是有效的 zip 备份包');
    const tailLen = Math.min(size, 65557);
    const tail = Buffer.alloc(tailLen);
    readExact(fd, tail, size - tailLen);
    let eocd = -1;
    for (let i = tail.length - 22; i >= 0; i--) {
      if (tail.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('不是有效的 zip 文件');
    const total = tail.readUInt16LE(eocd + 10);
    const cdSize = tail.readUInt32LE(eocd + 12);
    const cdOff = tail.readUInt32LE(eocd + 16);
    if (total === 0xFFFF || cdSize === 0xFFFFFFFF || cdOff === 0xFFFFFFFF) {
      throw new Error('备份包超过 4GB，暂不支持 zip64 格式');
    }
    const cd = Buffer.alloc(cdSize);
    readExact(fd, cd, cdOff);
    const entries = [];
    let p = 0;
    for (let i = 0; i < total; i++) {
      if (cd.readUInt32LE(p) !== 0x02014b50) throw new Error('zip 目录损坏');
      const flags = cd.readUInt16LE(p + 8);
      const method = cd.readUInt16LE(p + 10);
      const crc = cd.readUInt32LE(p + 16);
      const compSize = cd.readUInt32LE(p + 20);
      const uncompSize = cd.readUInt32LE(p + 24);
      const nameLen = cd.readUInt16LE(p + 28);
      const extraLen = cd.readUInt16LE(p + 30);
      const cmtLen = cd.readUInt16LE(p + 32);
      const localOff = cd.readUInt32LE(p + 42);
      const name = cd.slice(p + 46, p + 46 + nameLen).toString('utf8');
      entries.push({ name, flags, method, crc, compSize, uncompSize, localOff, isDir: name.endsWith('/') });
      p += 46 + nameLen + extraLen + cmtLen;
    }
    return {
      entries,
      read(entry) {
        const h = Buffer.alloc(30);
        readExact(fd, h, entry.localOff);
        if (h.readUInt32LE(0) !== 0x04034b50) throw new Error('zip 文件损坏（条目头错误）');
        const nameLen = h.readUInt16LE(26);
        const extraLen = h.readUInt16LE(28);
        const start = entry.localOff + 30 + nameLen + extraLen;
        let data;
        if (entry.method === 0) {
          data = Buffer.alloc(entry.compSize);
          if (entry.compSize) readExact(fd, data, start);
        } else if (entry.method === 8) {
          const comp = Buffer.alloc(entry.compSize);
          if (entry.compSize) readExact(fd, comp, start);
          data = zlib.inflateRawSync(comp);
        } else {
          throw new Error('不支持的压缩方式：' + entry.method);
        }
        if (entry.crc && crc32(data) !== entry.crc) throw new Error('文件校验失败（备份可能损坏）：' + entry.name);
        return data;
      },
      close() { try { fs.closeSync(fd); } catch (_) {} },
    };
  } catch (e) {
    try { fs.closeSync(fd); } catch (_) {}
    throw e;
  }
}

// ---------------- 导入合并逻辑 ----------------
function mergeCacheJson(oldObj, newObj) {
  if (!oldObj || !newObj || !newObj.daily || typeof newObj.daily !== 'object' || Array.isArray(newObj.daily)) return newObj;
  const out = Object.assign({}, oldObj, newObj);
  out.meta = newObj.meta || oldObj.meta;
  out.daily = Object.assign({}, oldObj.daily || {}, newObj.daily);
  const dates = new Set(Object.keys(newObj.daily));
  for (const k of ['carrier', 'account', 'product']) {
    for (const r of (newObj[k] || [])) if (r && r.date) dates.add(String(r.date));
  }
  for (const k of ['carrier', 'account', 'product']) {
    if (Array.isArray(newObj[k]) || Array.isArray(oldObj[k])) {
      const kept = (Array.isArray(oldObj[k]) ? oldObj[k] : []).filter((r) => !(r && dates.has(String(r.date || ''))));
      out[k] = kept.concat(Array.isArray(newObj[k]) ? newObj[k] : []);
    }
  }
  return out;
}

function mergeFeiguaIndex(oldObj, newObj) {
  if (!oldObj || !Array.isArray(oldObj.rooms)) return newObj;
  if (!newObj || !Array.isArray(newObj.rooms)) return newObj;
  const map = new Map();
  const order = [];
  for (const r of oldObj.rooms) {
    const id = String((r && r.roomId) || '');
    if (!id) continue;
    if (!map.has(id)) order.push(id);
    map.set(id, r);
  }
  for (const r of newObj.rooms) {
    const id = String((r && r.roomId) || '');
    if (!id) continue;
    if (!map.has(id)) order.push(id);
    map.set(id, r);
  }
  const merged = order.map((id) => map.get(id)).filter(Boolean);
  return Object.assign({}, oldObj, newObj, { rooms: merged, count: merged.length });
}

function mergeArchiveIndex(oldObj, newObj) {
  if (!oldObj || !Array.isArray(oldObj.items)) return newObj;
  if (!newObj || !Array.isArray(newObj.items)) return newObj;
  const keyOf = (it) => `${it.start || ''}~${it.end || ''}`;
  const map = new Map();
  for (const it of oldObj.items) map.set(keyOf(it), it);
  for (const it of newObj.items) map.set(keyOf(it), it);
  return Object.assign({}, oldObj, newObj, { items: [...map.values()] });
}

// ---------------- 导入（逐文件合并覆盖 + 失败回滚） ----------------
function cleanupOldTmp(root) {
  const tmpDir = path.join(root, 'data', TMP_DIRNAME);
  let names;
  try { names = fs.readdirSync(tmpDir); } catch (e) { return; }
  const cutoff = Date.now() - 2 * 86400000;
  for (const n of names) {
    try {
      const p = path.join(tmpDir, n);
      if (fs.statSync(p).mtimeMs < cutoff) fs.rmSync(p, { recursive: true, force: true });
    } catch (_) {}
  }
}

async function importZip(root, zipPath, opts) {
  const onProgress = (opts && opts.onProgress) || (() => {});
  const zip = openZip(zipPath);
  let rollbackDir = '';
  const applied = [];
  try {
    const mEntry = zip.entries.find((e) => e.name === MANIFEST_NAME);
    if (!mEntry) throw new Error('不是抖店罗盘导出的数据备份包（缺少清单文件）');
    let manifest;
    try { manifest = JSON.parse(zip.read(mEntry).toString('utf8')); } catch (e) { throw new Error('备份清单损坏：' + e.message); }
    if (!manifest || manifest.app !== 'douyin-compass' || manifest.kind !== 'data-backup') {
      throw new Error('不是有效的抖店罗盘数据备份包');
    }

    const allowed = new Set(DATA_DIRS);
    const files = [];
    for (const e of zip.entries) {
      if (e.isDir || e.name === MANIFEST_NAME) continue;
      const name = e.name;
      if (name.includes('\\') || name.startsWith('/') || name.split('/').includes('..') || /^[A-Za-z]:/.test(name)) {
        throw new Error('备份包包含非法路径：' + name);
      }
      if (name.startsWith('config/')) {
        const base = name.slice(7);
        if (base.includes('/') || !base.endsWith('.json') || CONFIG_SKIP.has(base)) continue;
        files.push({ entry: e, rel: name });
      } else if (name.startsWith('data/')) {
        const rest = name.slice(5);
        const top = rest.split('/')[0];
        if (!allowed.has(top) || top === TMP_DIRNAME) continue;
        if (top === 'competitor' && (rest === 'competitor/exports' || rest.startsWith('competitor/exports/'))) continue;
        files.push({ entry: e, rel: name });
      }
    }
    if (!files.length) throw new Error('备份包里没有可导入的数据');

    const tmpBase = path.join(root, 'data', TMP_DIRNAME);
    fs.mkdirSync(tmpBase, { recursive: true });
    rollbackDir = path.join(tmpBase, 'rollback_' + Date.now());
    fs.mkdirSync(rollbackDir, { recursive: true });

    let done = 0, bytes = 0, totalBytes = 0, updated = 0, skipped = 0;
    for (const f of files) totalBytes += f.entry.uncompSize || 0;
    onProgress({ stage: 'apply', done: 0, total: files.length, bytes: 0, totalBytes });

    const rootRes = path.resolve(root) + path.sep;
    for (const f of files) {
      const target = path.resolve(root, f.rel.split('/').join(path.sep));
      if (!target.startsWith(rootRes)) throw new Error('非法路径：' + f.rel);
      let data = zip.read(f.entry);
      // 特殊 JSON 合并（失败则按原内容直接覆盖）
      try {
        if (/^data\/cache\/[0-9a-f]{12}\.json$/.test(f.rel)) {
          const newObj = JSON.parse(data.toString('utf8'));
          if (newObj && newObj.daily && fs.existsSync(target)) {
            let oldObj = null;
            try { oldObj = JSON.parse(fs.readFileSync(target, 'utf8')); } catch (_) {}
            if (oldObj && oldObj.daily) data = Buffer.from(JSON.stringify(mergeCacheJson(oldObj, newObj)), 'utf8');
          }
        } else if (f.rel === 'data/feigua/index.json') {
          const newObj = JSON.parse(data.toString('utf8'));
          if (fs.existsSync(target)) {
            let oldObj = null;
            try { oldObj = JSON.parse(fs.readFileSync(target, 'utf8')); } catch (_) {}
            if (oldObj) data = Buffer.from(JSON.stringify(mergeFeiguaIndex(oldObj, newObj)), 'utf8');
          }
        } else if (f.rel === 'data/留存/index.json') {
          const newObj = JSON.parse(data.toString('utf8'));
          if (fs.existsSync(target)) {
            let oldObj = null;
            try { oldObj = JSON.parse(fs.readFileSync(target, 'utf8')); } catch (_) {}
            if (oldObj) data = Buffer.from(JSON.stringify(mergeArchiveIndex(oldObj, newObj)), 'utf8');
          }
        }
      } catch (e) { /* 保持原内容 */ }

      // 没变动不覆盖：与磁盘现有文件逐字节一致就跳过（不写盘、不改 mtime、不进回滚）
      if (fs.existsSync(target)) {
        try {
          const st = fs.statSync(target);
          if (st.isFile() && st.size === data.length) {
            const cur = fs.readFileSync(target);
            if (cur.equals(data)) {
              skipped++;
              done++;
              bytes += data.length;
              onProgress({ stage: 'apply', done, total: files.length, bytes, totalBytes });
              if (done % 4 === 0) await sleepTick();
              continue;
            }
          }
        } catch (_) {}
      }

      fs.mkdirSync(path.dirname(target), { recursive: true });
      let backupPath = null;
      if (fs.existsSync(target)) {
        backupPath = path.join(rollbackDir, f.rel.split('/').join(path.sep));
        fs.mkdirSync(path.dirname(backupPath), { recursive: true });
        try { fs.renameSync(target, backupPath); }
        catch (e) {
          fs.copyFileSync(target, backupPath);
          try { fs.unlinkSync(target); } catch (_) {}
        }
      }
      applied.push({ target, backupPath });
      fs.writeFileSync(target, data);
      updated++;
      done++;
      bytes += data.length;
      onProgress({ stage: 'apply', done, total: files.length, bytes, totalBytes });
      if (done % 4 === 0) await sleepTick();
    }

    try { fs.rmSync(rollbackDir, { recursive: true, force: true }); } catch (e) {}
    rollbackDir = '';
    return {
      files: files.length,
      updated,
      skipped,
      bytes,
      types: Array.isArray(manifest.types) ? manifest.types : [],
      range: manifest.range || null,
      exportedAt: manifest.exportedAt || null,
      sourceVersion: manifest.version || null,
    };
  } catch (e) {
    for (const a of applied.reverse()) {
      try { if (fs.existsSync(a.target)) fs.unlinkSync(a.target); } catch (_) {}
      try { if (a.backupPath && fs.existsSync(a.backupPath)) fs.renameSync(a.backupPath, a.target); } catch (_) {}
    }
    throw new Error('导入失败（已回滚）：' + ((e && e.message) || e));
  } finally {
    zip.close();
    if (rollbackDir) { try { fs.rmSync(rollbackDir, { recursive: true, force: true }); } catch (_) {} }
  }
}

module.exports = {
  DATA_DIRS,
  CONFIG_SKIP,
  TYPES,
  TYPE_IDS,
  TMP_DIRNAME,
  collectPlan,
  buildBackup,
  importZip,
  cleanupOldTmp,
};
