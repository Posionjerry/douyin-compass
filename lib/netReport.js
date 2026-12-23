/**
 * NET 日报导入 / 解析（来自 AS Daily Report 的 EC 表）
 *
 * 数据来源（2026-12-22 实测模板）：
 *   - EC 表 6 家抖音店的 `_Total` 行：
 *     · NET 列 = 本月累计 NET（原值取用，不重算）
 *     · DAILY GROSS SALES 行（1~31 日列）= 每天的 Gross Sales，每天 ÷ 1.13 = 每日 NET
 *   - 报表日期取 EC 表「Updated to:」右侧日期（Excel 序列号，如 46377 = 2026-12-21）
 *
 * 存储改按「报表月份」分文件（data/net/months/YYYY-MM.json，2026-12-22 用户要求）：
 *   - 同一月份重复导入 → 整份覆盖该月（文件里每日数据会更新，以最新导入为准）
 *   - 不同月份 → 各自保留，互不覆盖（导入 12 月不会覆盖 11 月）
 * 旧版单文件 data/net/latest.json 会在读取时自动迁移到对应月份文件。
 */
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const NET_DIVISOR = 1.13;
/** 用户确认的 6 家店（顺序即页面展示顺序） */
const REQUIRED_STORES = [
  { code: 'EC19', name: 'EC-AS抖音旗舰店', alias: 'ASICS亚瑟士官方旗舰店' },
  { code: 'EC22', name: 'EC-AS抖音女子旗舰店', alias: 'ASICS亚瑟士运动鞋服旗舰店' },
  { code: 'EC23', name: 'EC-AS抖音跑步旗舰店', alias: 'ASICS亚瑟士跑步旗舰店' },
  { code: 'EC32', name: 'EC-AS抖音亚瑟士运动户外专卖店', alias: 'ASICS亚瑟士运动户外专卖店' },
  { code: 'EC33', name: 'EC-AS抖音亚瑟士运动专卖店', alias: 'ASICS亚瑟士运动专卖店' },
  { code: 'EC34', name: 'EC-AS抖音亚瑟士鞋类专卖店', alias: 'ASICS亚瑟士鞋类专卖店' },
];
/** EC 报表店名 ↔ 罗盘店名 对照（2026-12-22 用户确认） */
const ALIAS_BY_CODE = Object.fromEntries(REQUIRED_STORES.map((x) => [x.code, x.alias]));

const num = (v) => {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (v === null || v === undefined || v === '') return null;
  const n = Number(String(v).replace(/[,¥￥\s]/g, ''));
  return Number.isFinite(n) ? n : null;
};
const r2 = (v) => Math.round((Number(v) || 0) * 100) / 100;
const pad2 = (n) => String(n).padStart(2, '0');
const normText = (v) => String(v === null || v === undefined ? '' : v).trim();
const normName = (v) => normText(v).replace(/\s+/g, '');

/** Excel 日期序列号 / 日期字符串 → YYYY-MM-DD */
function toYmd(v) {
  if (v === null || v === undefined || v === '') return null;
  if (v instanceof Date) {
    return `${v.getFullYear()}-${pad2(v.getMonth() + 1)}-${pad2(v.getDate())}`;
  }
  if (typeof v === 'number' || /^\d{5}(\.\d+)?$/.test(String(v).trim())) {
    const n = Number(v);
    if (Number.isFinite(n) && n > 20000 && n < 80000) {
      const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
      return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`;
    }
  }
  const m = String(v).trim().match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
  if (m) return `${m[1]}-${pad2(Number(m[2]))}-${pad2(Number(m[3]))}`;
  return null;
}

/** 在 sheet 前若干行找「Updated to:」并取右侧日期；找不到返回 null */
function findReportDate(rows, maxRow) {
  const lim = Math.min(rows.length, maxRow == null ? 20 : maxRow);
  for (let i = 0; i < lim; i++) {
    const row = rows[i] || [];
    for (let j = 0; j < row.length; j++) {
      if (/updated\s*to/i.test(normText(row[j]))) {
        for (let k = j + 1; k < Math.min(row.length, j + 5); k++) {
          const ymd = toYmd(row[k]);
          if (ymd) return ymd;
        }
      }
    }
  }
  return null;
}

/**
 * 解析 AS Daily Report Excel。
 * @param {Buffer} buf
 * @param {string} [fileName]
 * @returns {object} 可直接落盘的 NET 数据
 */
function parseBuffer(buf, fileName) {
  if (!buf || !buf.length) throw new Error('没有收到文件内容');
  let wb;
  try {
    wb = XLSX.read(buf, { type: 'buffer', cellDates: false });
  } catch (e) {
    throw new Error('无法解析这个 Excel 文件，请确认是 AS Daily Report 的 .xlsx 原文件');
  }
  const sheetNames = wb.SheetNames || [];
  const ecName = sheetNames.find((n) => String(n).trim().toUpperCase() === 'EC')
    || sheetNames.find((n) => /^ec$/i.test(String(n).trim()));
  if (!ecName) throw new Error('文件里找不到 EC 工作表（当前工作表：' + (sheetNames.join('、') || '无') + '）');
  const ws = wb.Sheets[ecName];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true, blankrows: true });

  // 1) 定位表头行：同时含 Name / Type / Code
  let hdrRow = -1, nameCol = -1, typeCol = -1, codeCol = -1;
  for (let i = 0; i < Math.min(rows.length, 80); i++) {
    const row = rows[i] || [];
    let nc = -1, tc = -1, cc = -1;
    for (let j = 0; j < row.length; j++) {
      const t = normText(row[j]).toLowerCase();
      if (t === 'name' && nc < 0) nc = j;
      else if (t === 'type' && tc < 0) tc = j;
      else if (t === 'code' && cc < 0) cc = j;
    }
    if (nc >= 0 && tc >= 0 && cc >= 0) { hdrRow = i; nameCol = nc; typeCol = tc; codeCol = cc; break; }
  }
  if (hdrRow < 0) throw new Error('EC 表结构不符合预期：找不到 Name / Type / Code 表头行');

  // 2) NET 列：从表头行往上找最近的 «NET» 标题
  let netCol = -1;
  for (let i = hdrRow; i >= 0 && netCol < 0; i--) {
    const row = rows[i] || [];
    for (let j = 0; j < row.length; j++) {
      if (normText(row[j]).toUpperCase() === 'NET') { netCol = j; break; }
    }
  }
  if (netCol < 0) throw new Error('EC 表找不到 NET 列（本月累计 NET）');

  // 3) 每日列：表头行里 1~31 的整数列（DAILY GROSS SALES 的日期序号）
  const dayCol = new Map();
  const hr = rows[hdrRow] || [];
  for (let j = 0; j < hr.length; j++) {
    const v = hr[j];
    let d = null;
    if (typeof v === 'number' && Number.isInteger(v)) d = v;
    else if (typeof v === 'string' && /^\d{1,2}$/.test(v.trim())) d = Number(v.trim());
    if (d !== null && d >= 1 && d <= 31) dayCol.set(d, j);
  }
  // 只保留 1..31（双月历等不会出现，但防表头其他数值）
  for (const d of [...dayCol.keys()]) if (d > 31) dayCol.delete(d);
  if (dayCol.size < 28) throw new Error('EC 表找不到每日 Gross Sales 列（1~31 日）');
  const daysCount = Math.max(...dayCol.keys());

  // 4) 报表日期（Updated to:）——EC 表找不到时再用 Summary 表兜底
  let reportDate = findReportDate(rows, Math.max(hdrRow + 2, 20));
  if (!reportDate) {
    const sumName = sheetNames.find((n) => String(n).trim().toLowerCase() === 'summary');
    if (sumName) {
      const srows = XLSX.utils.sheet_to_json(wb.Sheets[sumName], { header: 1, defval: null, raw: true, blankrows: true });
      reportDate = findReportDate(srows, 20);
    }
  }
  if (!reportDate) throw new Error('找不到报表日期（EC 表「Updated to:」右侧日期为空）');

  // 5) 抓取 6 家店的 _Total 行
  const want = REQUIRED_STORES.map((s) => ({ ...s, keyName: normName(s.name), keyCode: normText(s.code).toUpperCase() }));
  const found = new Map();
  for (let i = hdrRow + 1; i < rows.length; i++) {
    const row = rows[i] || [];
    if (normText(row[typeCol]).toLowerCase() !== '_total') continue;
    const nm = normText(row[nameCol]);
    const nmKey = normName(nm);
    const code = normText(row[codeCol]).toUpperCase();
    const def = want.find((w) => w.keyName === nmKey || (w.keyCode && code === w.keyCode));
    if (!def || found.has(def.keyCode)) continue;
    const mtdNet = num(row[netCol]);
    if (mtdNet === null) throw new Error(`${def.name} 的 _Total 行 NET 列为空`);
    const dailyGross = [];
    const dailyNet = [];
    for (let d = 1; d <= daysCount; d++) {
      const col = dayCol.get(d);
      const g = col == null ? 0 : (num(row[col]) || 0);
      dailyGross.push(r2(g));
      dailyNet.push(r2(g / NET_DIVISOR));
    }
    found.set(def.keyCode, {
      code: def.code,
      name: def.name,
      alias: def.alias,
      sourceName: nm || def.name,
      mtdNet: r2(mtdNet),
      dailyGross,
      dailyNet,
    });
  }
  const missing = REQUIRED_STORES.filter((s) => !found.has(s.code));
  if (missing.length) {
    throw new Error('EC 表里没找到这些店铺的 _Total 行：' + missing.map((s) => s.name).join('、'));
  }
  const stores = REQUIRED_STORES.map((s) => found.get(s.code));

  // 6) 汇总（6 店合计）
  const dailyNet = Array.from({ length: daysCount }, (_, i) => r2(stores.reduce((a, s) => a + (s.dailyNet[i] || 0), 0)));
  const mtdNet = r2(stores.reduce((a, s) => a + s.mtdNet, 0));
  const dailyNetSum = r2(dailyNet.reduce((a, b) => a + b, 0));
  const repDay = Number(reportDate.slice(8, 10)) || daysCount;

  return {
    version: 1,
    month: reportDate.slice(0, 7),
    fileName: fileName || 'AS Daily Report.xlsx',
    importedAt: new Date().toISOString(),
    reportDate,
    reportDay: Math.min(Math.max(repDay, 1), daysCount),
    daysCount,
    divisor: NET_DIVISOR,
    stores,
    totals: { mtdNet, dailyNet, dailyNetSum },
    note: '月度 NET 取 EC 表 _Total 行 NET 列；每日 NET = 当日 DAILY GROSS SALES ÷ 1.13（逐日四舍五入到分，逐日相加与月度可能差几分钱）',
  };
}

function legacyFile(root) {
  return path.join(root, 'data', 'net', 'latest.json');
}

function monthsDir(root) {
  return path.join(root, 'data', 'net', 'months');
}

function monthFile(root, month) {
  return path.join(monthsDir(root), String(month).replace(/[^0-9-]/g, '') + '.json');
}

function monthOf(data) {
  const m = normText(data && (data.month || String(data.reportDate || '').slice(0, 7))).slice(0, 7);
  return /^\d{4}-\d{2}$/.test(m) ? m : '';
}

function readJson(f) {
  try {
    if (!fs.existsSync(f)) return null;
    const j = JSON.parse(fs.readFileSync(f, 'utf8'));
    return j && Array.isArray(j.stores) ? j : null;
  } catch (e) {
    return null;
  }
}

function writeJsonAtomic(f, data) {
  fs.mkdirSync(path.dirname(f), { recursive: true });
  const tmp = f + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(data, null, 2), 'utf8');
  try {
    fs.renameSync(tmp, f);
  } catch (e) {
    // Windows 上目标已存在时 rename 偶尔会失败：退回直接覆盖
    try { fs.unlinkSync(f); } catch (_) {}
    fs.renameSync(tmp, f);
  }
  return f;
}

/** 旧版单文件 latest.json → months/<月>.json 迁移（不覆盖已存在的月份文件） */
function migrateLegacy(root) {
  const legacy = readJson(legacyFile(root));
  if (!legacy) return;
  const m = monthOf(legacy);
  if (!m) return;
  const f = monthFile(root, m);
  if (fs.existsSync(f)) return;
  legacy.month = m;
  writeJsonAtomic(f, legacy);
}

function summaryOf(data) {
  return {
    month: monthOf(data),
    reportDate: data.reportDate || '',
    reportDay: data.reportDay || 0,
    fileName: data.fileName || '',
    importedAt: data.importedAt || '',
    mtdNet: data.totals ? data.totals.mtdNet : null,
    stores: Array.isArray(data.stores) ? data.stores.length : 0,
  };
}

/** 所有已保存月份（按月份倒序 + 各自摘要） */
function listMonths(root) {
  migrateLegacy(root);
  const dir = monthsDir(root);
  const out = [];
  let files = [];
  try { files = fs.readdirSync(dir); } catch (e) {}
  for (const f of files) {
    if (!/^\d{4}-\d{2}\.json$/.test(f)) continue;
    const j = readJson(path.join(dir, f));
    if (j) out.push(summaryOf(j));
  }
  out.sort((a, b) => String(b.month).localeCompare(String(a.month)));
  return out;
}

/** 读取指定月份；不传 month 则取最新月份 */
function load(root, month) {
  migrateLegacy(root);
  const want = month && /^\d{4}-\d{2}$/.test(String(month)) ? String(month) : '';
  if (want) {
    const j = readJson(monthFile(root, want));
    if (j) return j;
  }
  const months = listMonths(root);
  if (!months.length) return null;
  return readJson(monthFile(root, months[0].month));
}

/** 覆盖写入指定月份文件（只覆盖同月，不动其他月份） */
function save(root, data) {
  const m = monthOf(data);
  if (!m) throw new Error('报表日期缺失，无法确定所属月份');
  data.month = m;
  const f = writeJsonAtomic(monthFile(root, m), data);
  return f;
}

/** 只比较业务数据（不含 importedAt / fileName），用于判断重复导入是否有变动 */
function netDataPayload(data) {
  const r = (v) => r2(Number(v) || 0);
  const arr = (a) => (Array.isArray(a) ? a : []).map(r);
  return {
    month: monthOf(data),
    reportDate: String((data && data.reportDate) || ''),
    reportDay: Number((data && data.reportDay) || 0),
    daysCount: Number((data && data.daysCount) || 0),
    divisor: Number((data && data.divisor) || NET_DIVISOR),
    stores: ((data && data.stores) || []).map((s) => ({
      code: s.code || '',
      mtdNet: r(s.mtdNet),
      dailyGross: arr(s.dailyGross),
      dailyNet: arr(s.dailyNet),
    })),
    totals: {
      mtdNet: r(data && data.totals && data.totals.mtdNet),
      dailyNet: arr(data && data.totals && data.totals.dailyNet),
      dailyNetSum: r(data && data.totals && data.totals.dailyNetSum),
    },
  };
}
function sameNetData(a, b) {
  try { return JSON.stringify(netDataPayload(a)) === JSON.stringify(netDataPayload(b)); }
  catch (e) { return false; }
}

/**
 * 导入单个月份：与已存数据比对，只有「有变动」才写盘覆盖；
 * 内容完全一致时直接跳过（不改文件、不改 importedAt，节省时间）。
 */
function parseAndSave(root, buf, fileName) {
  const data = parseBuffer(buf, fileName);
  const m = monthOf(data);
  const existing = readJson(monthFile(root, m));
  if (existing && sameNetData(existing, data)) {
    return {
      data: existing, skipped: true, changed: false, overwritten: false,
      prevReportDate: existing.reportDate || '', month: m, months: listMonths(root),
    };
  }
  const had = !!existing;
  const prevReportDate = had ? (existing.reportDate || '') : '';
  save(root, data);
  return {
    data, skipped: false, changed: true, overwritten: had, prevReportDate,
    month: m, months: listMonths(root),
  };
}

/** 读取所有已保存月份（按月份升序），含旧版 latest.json 自动迁移 */
function allMonthsData(root) {
  migrateLegacy(root);
  const dir = monthsDir(root);
  const out = [];
  let files = [];
  try { files = fs.readdirSync(dir); } catch (e) {}
  for (const f of files) {
    if (!/^\d{4}-\d{2}\.json$/.test(f)) continue;
    const j = readJson(path.join(dir, f));
    if (!j) continue;
    if (!j.month) j.month = f.slice(0, 7);
    out.push(j);
  }
  out.sort((a, b) => String(a.month).localeCompare(String(b.month)));
  return out;
}

/**
 * 区间查询：把所有月份文件的每日 NET 按真实日期拼起来，取 [qStart, qEnd]。
 * 不传区间时默认最新月份的 1 号 ~ 该月报表日期。
 * 返回 months 摘要 + stores（code/罗盘别名/EC 原店名/mtdByMonth/daily[date]）。
 */
function buildRange(root, qStart, qEnd) {
  const all = allMonthsData(root);
  const months = all.map(summaryOf).sort((a, b) => String(b.month).localeCompare(String(a.month)));
  if (!all.length) {
    return { months: [], anchor: '', minDate: '', maxDate: '', start: '', end: '', days: [], stores: [], avail: [] };
  }
  const dateMap = new Map();          // 'YYYY-MM-DD' -> { code: net }
  const mtdByStore = {};              // code -> { 'YYYY-MM': mtdNet }
  const metaByCode = new Map();
  for (const m of all) {
    const reportDate = String(m.reportDate || '');
    const reportDay = Math.min(31, Math.max(1, Number(m.reportDay) || Number(reportDate.slice(8, 10)) || 31));
    for (const s of (m.stores || [])) {
      const code = s.code;
      if (!code) continue;
      if (!metaByCode.has(code)) {
        metaByCode.set(code, {
          code,
          name: s.alias || ALIAS_BY_CODE[code] || s.name || code,
          ecName: s.sourceName || s.name || '',
        });
      }
      mtdByStore[code] = mtdByStore[code] || {};
      mtdByStore[code][m.month] = r2(Number(s.mtdNet) || 0);
      for (let i = 0; i < reportDay; i++) {
        const d = `${m.month}-${pad2(i + 1)}`;
        if (reportDate && d > reportDate) continue;
        if (!dateMap.has(d)) dateMap.set(d, {});
        dateMap.get(d)[code] = r2(Number((s.dailyNet || [])[i]) || 0);
      }
    }
  }
  const order = REQUIRED_STORES.map((x) => x.code);
  const metas = [...metaByCode.values()].sort((a, b) => {
    const ia = order.indexOf(a.code), ib = order.indexOf(b.code);
    return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib);
  });
  const allDates = [...dateMap.keys()].sort();
  const anchor = allDates[allDates.length - 1] || '';
  const minDate = allDates[0] || '';
  const ymdOk = (x) => /^\d{4}-\d{2}-\d{2}$/.test(String(x || ''));
  let start = ymdOk(qStart) ? String(qStart) : '';
  let end = ymdOk(qEnd) ? String(qEnd) : '';
  if (!start || !end) {
    const latestMonth = months[0].month;
    const lmData = all.find((x) => x.month === latestMonth);
    start = `${latestMonth}-01`;
    end = (lmData && lmData.reportDate) || anchor;
  }
  if (start > end) { const t = start; start = end; end = t; }
  const days = allDates.filter((d) => d >= start && d <= end);
  const stores = metas.map((meta) => {
    const daily = {};
    for (const d of days) {
      const row = dateMap.get(d);
      if (row && Object.prototype.hasOwnProperty.call(row, meta.code)) daily[d] = row[meta.code];
    }
    return { ...meta, mtdByMonth: mtdByStore[meta.code] || {}, daily };
  });
  return { months, anchor, minDate, maxDate: anchor, start, end, days, stores, avail: allDates, divisor: Number(all[all.length - 1].divisor) || NET_DIVISOR };
}

module.exports = { NET_DIVISOR, REQUIRED_STORES, ALIAS_BY_CODE, parseBuffer, load, save, parseAndSave, listMonths, monthOf, allMonthsData, buildRange };
