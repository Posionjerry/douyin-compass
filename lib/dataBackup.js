/**
 * 数据库备份（导出 / 导入）
 *
 * 备份范围（"业务数据库"）：
 *   - config/*.json（店铺清单、定时设置、账号配置等，不含登录探测缓存）
 *   - data/ 下的业务数据目录：cache / extra-daily / competitor / feigua /
 *     refund-detail / archive / daily / 留存
 * 明确不包含：
 *   - data/profiles（浏览器登录环境，体积大且跟机器绑定，导入方重新扫码登录）
 *   - data/downloads（抓取时临时下载的 xlsx）
 *   - data/exports、data/competitor/exports（导出历史，可再生成）
 *
 * 打包格式是标准 zip（deflate/store），自己实现读写，不依赖第三方库。
 */
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');

const DATA_DIRS = ['cache', 'extra-daily', 'competitor', 'feigua', 'refund-detail', 'archive', 'daily', '留存'];
const EXCLUDE_DATA_PREFIXES = ['data/competitor/exports/'];
const CONFIG_SKIP = new Set(['login-state.json', 'pending.json']);
const TMP_DIRNAME = '_backup_tmp';
const MANIFEST_NAME = '_backup_manifest.json';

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

// ---------------- 收集要备份的文件 ----------------
function walkDir(absDir, zipBase, out, filter) {
  let ents;
  try { ents = fs.readdirSync(absDir, { withFileTypes: true }); } catch (e) { return; }
  ents.sort((a, b) => a.name.localeCompare(b.name));
  for (const e of ents) {
    const abs = path.join(absDir, e.name);
    const rel = zipBase ? (zipBase + '/' + e.name) : e.name;
    if (e.isDirectory()) {
      if (filter && filter(rel, true)) continue;
      walkDir(abs, rel, out, filter);
    } else if (e.isFile()) {
      if (filter && filter(rel, false)) continue;
      let st;
      try { st = fs.statSync(abs); } catch (_) { continue; }
      out.push({ abs, rel, size: st.size, mtimeMs: st.mtimeMs });
    }
  }
}

function isExcludedRel(rel) {
  return EXCLUDE_DATA_PREFIXES.some((p) => rel === p.slice(0, -1) || rel.startsWith(p));
}

function collectPlan(root) {
  const files = [];
  const configFiles = [];
  const dataDirs = [];

  const cfgDir = path.join(root, 'config');
  try {
    const names = fs.readdirSync(cfgDir).filter((n) => n.endsWith('.json') && !CONFIG_SKIP.has(n)).sort();
    for (const n of names) {
      const abs = path.join(cfgDir, n);
      let st;
      try { st = fs.statSync(abs); } catch (_) { continue; }
      if (!st.isFile()) continue;
      files.push({ abs, rel: 'config/' + n, size: st.size, mtimeMs: st.mtimeMs });
      configFiles.push(n);
    }
  } catch (e) {}

  for (const d of DATA_DIRS) {
    const absDir = path.join(root, 'data', d);
    if (!fs.existsSync(absDir)) continue;
    try { if (!fs.statSync(absDir).isDirectory()) continue; } catch (_) { continue; }
    dataDirs.push(d);
    const tmp = [];
    walkDir(absDir, 'data/' + d, tmp, (rel) => isExcludedRel(rel));
    for (const f of tmp) files.push(f);
  }

  let totalBytes = 0;
  for (const f of files) totalBytes += f.size || 0;
  return { files, dataDirs, configFiles, sourceBytes: totalBytes };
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
    if (comp.length >= data.length) { method = 0; comp = data; }   // 已压缩文件（xlsx/zip）直接存
    const { time, date } = dosTime(mtimeMs);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(0x0800, 6);      // UTF-8 文件名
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

async function buildBackup(root, outPath, onProgress) {
  const plan = collectPlan(root);
  let pkgVer = '';
  try { pkgVer = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8')).version || ''; } catch (e) {}
  const w = new ZipWriter(outPath);
  try {
    const manifest = {
      app: 'douyin-compass',
      kind: 'data-backup',
      format: 1,
      version: pkgVer,
      exportedAt: new Date().toISOString(),
      dirs: plan.dataDirs,
      configFiles: plan.configFiles,
      files: plan.files.length,
      sourceBytes: plan.sourceBytes,
    };
    w.addFile(MANIFEST_NAME, Buffer.from(JSON.stringify(manifest, null, 2), 'utf8'), Date.now());
    let filesDone = 0, bytesDone = 0, skipped = 0;
    for (const item of plan.files) {
      let buf;
      try { buf = fs.readFileSync(item.abs); } catch (e) { skipped++; filesDone++; continue; }
      w.addFile(item.rel, buf, item.mtimeMs);
      filesDone++;
      bytesDone += buf.length;
      if (onProgress && (filesDone % 2 === 0 || filesDone === plan.files.length)) {
        onProgress({ filesDone, filesTotal: plan.files.length, bytesDone, bytesTotal: plan.sourceBytes, skipped });
      }
      if (filesDone % 2 === 0) await sleepTick();
    }
    w.close();
    return Object.assign({}, manifest, { skipped });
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

// ---------------- 导入 ----------------
function safeRelTarget(tmpDir, name) {
  const target = path.resolve(tmpDir, name.split('/').join(path.sep));
  const rootResolved = path.resolve(tmpDir) + path.sep;
  if (!target.startsWith(rootResolved)) throw new Error('备份包包含非法路径：' + name);
  return target;
}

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
  let tmpDir = '';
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
    let totalBytes = 0;
    for (const e of zip.entries) {
      if (e.isDir || e.name === MANIFEST_NAME) continue;
      const name = e.name;
      if (name.includes('\\') || name.startsWith('/') || name.split('/').includes('..') || /^[A-Za-z]:/.test(name)) {
        throw new Error('备份包包含非法路径：' + name);
      }
      if (name.startsWith('config/')) {
        const base = name.slice(7);
        if (base.includes('/') || !base.endsWith('.json') || CONFIG_SKIP.has(base)) continue;
        files.push({ entry: e, rel: name, group: 'config' });
        totalBytes += e.uncompSize || 0;
      } else if (name.startsWith('data/')) {
        const rest = name.slice(5);
        const top = rest.split('/')[0];
        if (!allowed.has(top)) continue;
        if (top === 'competitor' && (rest === 'competitor/exports' || rest.startsWith('competitor/exports/'))) continue;
        files.push({ entry: e, rel: name, group: 'data/' + top });
        totalBytes += e.uncompSize || 0;
      }
    }
    if (!files.length) throw new Error('备份包里没有可导入的数据');

    const dataDir = path.join(root, 'data');
    const tmpBase = path.join(dataDir, TMP_DIRNAME);
    fs.mkdirSync(tmpBase, { recursive: true });
    tmpDir = path.join(tmpBase, 'import_' + Date.now());
    fs.mkdirSync(tmpDir, { recursive: true });

    let done = 0, bytes = 0;
    onProgress({ stage: 'extract', done: 0, total: files.length, bytes: 0, totalBytes });
    for (const f of files) {
      const out = safeRelTarget(tmpDir, f.rel);
      fs.mkdirSync(path.dirname(out), { recursive: true });
      const data = zip.read(f.entry);
      fs.writeFileSync(out, data);
      done++;
      bytes += data.length;
      onProgress({ stage: 'extract', done, total: files.length, bytes, totalBytes });
      if (done % 3 === 0) await sleepTick();
    }

    // 解压完成 → 替换现有数据（先换到临时目录，失败可回滚）
    onProgress({ stage: 'swap', done: files.length, total: files.length, bytes, totalBytes });
    const ts = Date.now();
    const oldRoot = path.join(tmpBase, 'old_' + ts);
    fs.mkdirSync(oldRoot, { recursive: true });
    const swapped = [];
    const preserved = [];
    try {
      // 1) config 文件逐个覆盖（其他文件如 login-state.json 保持不动）
      const tmpCfg = path.join(tmpDir, 'config');
      if (fs.existsSync(tmpCfg)) {
        for (const f of fs.readdirSync(tmpCfg)) {
          if (!f.endsWith('.json') || CONFIG_SKIP.has(f)) continue;
          const dest = path.join(root, 'config', f);
          const old = path.join(oldRoot, 'config_' + f);
          const hadOld = fs.existsSync(dest);
          if (hadOld) fs.renameSync(dest, old);
          fs.copyFileSync(path.join(tmpCfg, f), dest);
          swapped.push({ kind: 'config', dest, old: hadOld ? old : null });
        }
      }
      // 2) data 目录整体替换
      const tmpData = path.join(tmpDir, 'data');
      if (fs.existsSync(tmpData)) {
        for (const name of fs.readdirSync(tmpData)) {
          if (!allowed.has(name)) continue;
          const src = path.join(tmpData, name);
          let st;
          try { st = fs.statSync(src); } catch (_) { continue; }
          if (!st.isDirectory()) continue;
          const dest = path.join(dataDir, name);
          const old = path.join(oldRoot, name);
          const hadOld = fs.existsSync(dest);
          if (hadOld) fs.renameSync(dest, old);
          fs.renameSync(src, dest);
          swapped.push({ kind: 'dir', dest, old: hadOld ? old : null });
          // 竞品导出历史不在备份里：保留本机原有的
          if (name === 'competitor' && hadOld) {
            const oldExp = path.join(old, 'exports');
            if (fs.existsSync(oldExp) && !fs.existsSync(path.join(dest, 'exports'))) {
              preserved.push({ from: oldExp, to: path.join(dest, 'exports') });
            }
          }
        }
      }
      // 3) 全部替换成功后，把保留的竞品导出历史移回新目录
      for (const p of preserved) {
        try { fs.renameSync(p.from, p.to); } catch (_) {}
      }
    } catch (e) {
      // 回滚
      for (const s of swapped.reverse()) {
        try {
          if (s.kind === 'dir') {
            if (fs.existsSync(s.dest)) fs.rmSync(s.dest, { recursive: true, force: true });
            if (s.old && fs.existsSync(s.old)) fs.renameSync(s.old, s.dest);
          } else {
            try { if (fs.existsSync(s.dest)) fs.unlinkSync(s.dest); } catch (_) {}
            if (s.old && fs.existsSync(s.old)) fs.renameSync(s.old, s.dest);
          }
        } catch (_) {}
      }
      throw new Error('写入数据失败（已回滚）：' + e.message);
    }

    // 清理临时目录
    try { fs.rmSync(oldRoot, { recursive: true, force: true }); } catch (e) {}
    try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch (e) {}
    tmpDir = '';

    return {
      files: files.length,
      bytes,
      dirs: [...new Set(files.filter((f) => f.group.startsWith('data/')).map((f) => f.group.slice(5)))],
      configFiles: files.filter((f) => f.group === 'config').map((f) => f.rel.slice(7)),
      exportedAt: manifest.exportedAt || null,
      sourceVersion: manifest.version || null,
    };
  } finally {
    zip.close();
    if (tmpDir) { try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch (_) {} }
  }
}

module.exports = {
  DATA_DIRS,
  CONFIG_SKIP,
  collectPlan,
  buildBackup,
  importZip,
  cleanupOldTmp,
};
