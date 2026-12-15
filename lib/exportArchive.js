/**
 * 导出文件留档
 *
 * 每次「导出 Excel」都在本地留一份，用户可以在「导出文件」里翻历史、重新下载、删掉。
 * 不依赖浏览器下载目录（那个用户根本找不到，也删不干净）。
 *
 * 目录：<APP_ROOT>/data/exports/
 *   files/      实际文件（文件名带生成时间前缀，避免重名覆盖）
 *   index.json  索引（列表页读这个，不扫目录）
 */
const fs = require('fs');
const path = require('path');

const KEEP_MAX = 300;              // 最多留 300 个文件
const KEEP_DAYS = 60;              // 超过 60 天的自动清掉
const KEEP_BYTES = 800 * 1024 * 1024;   // 总量上限 800MB，超了从最旧的删

let DIR = '', FILES = '', INDEX = '';

function init(root) {
  DIR = path.join(root, 'data', 'exports');
  FILES = path.join(DIR, 'files');
  INDEX = path.join(DIR, 'index.json');
  try { fs.mkdirSync(FILES, { recursive: true }); } catch (e) {}
}

function ready() {
  if (!DIR) throw new Error('exportArchive 未初始化（先调用 init）');
}

function loadIndex() {
  ready();
  try {
    const j = JSON.parse(fs.readFileSync(INDEX, 'utf8'));
    return Array.isArray(j) ? j : [];
  } catch (e) { return []; }
}

function saveIndex(list) {
  try {
    fs.mkdirSync(DIR, { recursive: true });
    fs.writeFileSync(INDEX, JSON.stringify(list, null, 1), 'utf8');
  } catch (e) {}
}

function stamp(d = new Date()) {
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
}

function safeName(s) {
  return String(s || 'export.xlsx').replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
}

/** 收编一个即将发给浏览器的文件 */
function record({ buf, fname, kind, label, range, rows, meta }) {
  ready();
  if (!buf || !buf.length) return null;

  let base = safeName(fname);
  const file = `${stamp()}_${base}`;
  const full = path.join(FILES, file);
  try {
    fs.writeFileSync(full, buf);
  } catch (e) {
    return null;   // 写盘失败不影响用户下载
  }

  const rec = {
    id: file,
    file,
    name: base,
    kind: kind || 'other',
    label: label || '',
    range: range || '',
    rows: typeof rows === 'number' ? rows : null,
    bytes: buf.length,
    at: Date.now(),
    ...(meta || {}),
  };

  const list = loadIndex();
  list.push(rec);
  prune(list);
  saveIndex(list);
  return rec;
}

/** 清理：数量 / 天数 / 总量 三条线，先删最旧的 */
function prune(list) {
  let changed = false;
  const now = Date.now();
  const keep = [];
  for (const r of list) {
    const tooOld = r.at && (now - r.at) > KEEP_DAYS * 86400000;
    if (tooOld) {
      try { fs.unlinkSync(path.join(FILES, r.file)); } catch (e) {}
      changed = true;
    } else {
      keep.push(r);
    }
  }
  keep.sort((a, b) => (a.at || 0) - (b.at || 0));

  while (keep.length > KEEP_MAX) {
    const r = keep.shift();
    try { fs.unlinkSync(path.join(FILES, r.file)); } catch (e) {}
    changed = true;
  }
  let total = keep.reduce((a, r) => a + (r.bytes || 0), 0);
  while (total > KEEP_BYTES && keep.length > 1) {
    const r = keep.shift();
    try { fs.unlinkSync(path.join(FILES, r.file)); } catch (e) {}
    total -= (r.bytes || 0);
    changed = true;
  }
  list.length = 0;
  keep.forEach(r => list.push(r));
  return changed;
}

function list({ kind, q, limit } = {}) {
  let items = loadIndex().slice();
  if (kind && kind !== 'all') items = items.filter(r => r.kind === kind);
  if (q) {
    const k = String(q).toLowerCase();
    items = items.filter(r => `${r.name} ${r.label} ${r.range}`.toLowerCase().includes(k));
  }
  items.sort((a, b) => (b.at || 0) - (a.at || 0));
  const total = items.length;
  const totalBytes = items.reduce((a, r) => a + (r.bytes || 0), 0);
  if (limit) items = items.slice(0, Number(limit));
  return { items, total, totalBytes, dir: FILES };
}

/** 按 id 找记录（必须是索引里存在的，避免路径穿越） */
function find(id) {
  const r = loadIndex().find(x => x.id === id || x.file === id);
  if (!r) return null;
  const full = path.join(FILES, r.file);
  if (!fs.existsSync(full)) return null;
  return { ...r, path: full };
}

function remove(ids) {
  const set = new Set((ids || []).map(String));
  const list = loadIndex();
  const keep = [];
  let n = 0;
  for (const r of list) {
    if (set.has(r.id) || set.has(r.file)) {
      try { fs.unlinkSync(path.join(FILES, r.file)); } catch (e) {}
      n++;
    } else keep.push(r);
  }
  saveIndex(keep);
  return n;
}

function clear() {
  const list = loadIndex();
  let n = 0;
  for (const r of list) {
    try { fs.unlinkSync(path.join(FILES, r.file)); n++; } catch (e) {}
  }
  saveIndex([]);
  return n;
}

function filesDir() {
  ready();
  return FILES;
}

module.exports = { init, record, list, find, remove, clear, filesDir, KEEP_MAX, KEEP_DAYS };
