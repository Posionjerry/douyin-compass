/**
 * 按天数据存档
 *
 * 把各店铺缓存里的「每天 × 每口径」指标导出成 xlsx 留存：
 *   一本工作簿，每个店铺一个 sheet
 *   行 = 日期 × 口径（全店 / 自营 / 合作(达播)），列 = 26 个核心指标
 *   每个 sheet 末尾附三行合计
 *
 * 结构跟 /api/export 的 CSV 保持一致（长表），方便直接做透视表。
 */
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const { APP_ROOT: ROOT } = require('./paths');
const { CORE_METRICS, aggregate } = require('./excel');

const ARCHIVE_DIR = path.join(ROOT, 'data', 'archive');
const SCOPES = ['全店', '自营', '合作(达播)'];

function archiveDir() {
  try { fs.mkdirSync(ARCHIVE_DIR, { recursive: true }); } catch (e) {}
  return ARCHIVE_DIR;
}

/** Excel sheet 名：31 字符上限，且不能含 \ / ? * [ ] : */
function safeSheetName(name, used) {
  let s = String(name || 'sheet').replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'sheet';
  if (used.has(s)) {
    let i = 2;
    while (used.has(s.slice(0, 28) + '_' + i)) i++;
    s = s.slice(0, 28) + '_' + i;
  }
  used.add(s);
  return s;
}

/**
 * 生成工作簿二进制
 * @param {Array<{name:string, daily:object}>} shopsData 各店铺的日数据
 * @param {string} start 起始日期（含）
 * @param {string} end 结束日期（含）
 */
function buildDailyWorkbook(shopsData, start, end) {
  const wb = XLSX.utils.book_new();
  const used = new Set();
  let totalRows = 0;

  for (const sd of shopsData) {
    const daily = sd.daily || {};
    const dates = Object.keys(daily).filter(d => d >= start && d <= end).sort();
    const rows = [];

    for (const d of dates) {
      for (const sc of SCOPES) {
        const m = (daily[d] || {})[sc];
        if (!m) continue;
        const row = { 日期: d, 口径: sc };
        for (const k of CORE_METRICS) row[k] = m[k] !== undefined ? m[k] : '';
        rows.push(row);
      }
    }
    for (const sc of SCOPES) {
      const agg = aggregate(daily, start, end, sc) || {};
      const row = { 日期: '合计', 口径: sc };
      for (const k of CORE_METRICS) row[k] = agg[k] !== undefined ? agg[k] : '';
      rows.push(row);
    }

    const ws = XLSX.utils.json_to_sheet(rows);
    // 日期 / 口径 两列收窄，指标列统一 14
    ws['!cols'] = [{ wch: 12 }, { wch: 12 }].concat(CORE_METRICS.map(() => ({ wch: 14 })));
    if (ws['!ref']) ws['!freeze'] = { xSplit: 2, ySplit: 1 };
    XLSX.utils.book_append_sheet(wb, ws, safeSheetName(sd.name, used));
    totalRows += rows.length;
  }

  return { buf: XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }), rows: totalRows };
}

/**
 * 导出并存盘
 * @param {object} opts
 * @param {Array<{name:string, daily:object}>} opts.shopsData
 * @param {string} opts.start
 * @param {string} opts.end
 * @param {string} [opts.tag] 文件名前缀，默认「按天数据」
 * @param {string} [opts.subdir] 子目录名，默认按结束月份（如 2026-11）；年度存档传「2025年度」
 * @returns {{file:string, rows:number, sheets:number, bytes:number}}
 */
function saveDailyArchive(opts = {}) {
  const { shopsData = [], start, end, tag = '按天数据' } = opts;
  const { buf, rows } = buildDailyWorkbook(shopsData, start, end);

  // 按月分目录，避免一年几百个文件堆在一起；年度存档由调用方指定子目录
  const sub = opts.subdir || String(end || '').slice(0, 7) || 'unknown';
  const monthDir = path.join(archiveDir(), sub);
  try { fs.mkdirSync(monthDir, { recursive: true }); } catch (e) {}

  const safe = (s) => String(s).replace(/[\\/:*?"<>|]/g, '-');
  const file = path.join(monthDir, `${safe(tag)}_${safe(start)}_${safe(end)}.xlsx`);
  fs.writeFileSync(file, buf);
  return { file, rows, sheets: shopsData.length, bytes: buf.length };
}

/** 今年 1 月 1 日（定时归档用，跨年自动滚动） */
function yearStart(d = new Date()) {
  return `${d.getFullYear()}-01-01`;
}

function todayStr(d = new Date()) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

module.exports = {
  archiveDir, buildDailyWorkbook, saveDailyArchive, yearStart, todayStr,
  ARCHIVE_DIR, SCOPES,
};
