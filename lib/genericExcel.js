/**
 * 通用 Excel 解析：把任意 sheet 转成 { headers, rows }
 * 用于商品列表、直播渠道分析这类「列不固定」的导出
 */
const XLSX = require('xlsx');
const path = require('path');

/** 归一化数值：百分比字符串 / 千分位 / 带单位 */
function normNum(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return v;
  const s = String(v).trim();
  if (!s || s === '-' || s === '--') return null;
  if (/%$/.test(s)) {
    const n = Number(s.replace(/[,%\s]/g, ''));
    return isFinite(n) ? n / 100 : null;   // 统一成小数，前端按需显示成 %
  }
  if (/天|小时|分钟|秒/.test(s)) return s;  // 时长保留字符串
  // 超长纯数字（商品编码/订单号等）必须保留字符串，否则 Number 会丢精度
  if (/^\d{16,}$/.test(s)) return s;
  const n = Number(s.replace(/[,¥\s]/g, ''));
  return isFinite(n) ? n : s;
}

/**
 * @param {string} file xlsx 路径
 * @param {object} opt { skipRows: 需要跳过的行判定函数 }
 */
function parseGeneric(file, opt = {}) {
  const wb = XLSX.readFile(file);
  const sheetName = opt.sheet || wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  if (!ws) throw new Error('找不到工作表');

  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
  if (!aoa.length) return { headers: [], rows: [], sheet: sheetName };

  const headers = (aoa[0] || []).map((h, i) => (h === null || h === '' ? `列${i + 1}` : String(h).trim()));
  const rows = [];
  for (let i = 1; i < aoa.length; i++) {
    const line = aoa[i] || [];
    if (line.every(c => c === null || c === '')) continue;
    const obj = {};
    let any = false;
    for (let j = 0; j < headers.length; j++) {
      const v = normNum(line[j]);
      obj[headers[j]] = v;
      if (v !== null) any = true;
    }
    if (!any) continue;
    // 跳过「较上周期」这类对比行
    const first = String(line[0] || '');
    if (/^较上周期$|^较上周$|^环比$/.test(first.trim())) continue;
    rows.push(obj);
  }

  return {
    headers,
    rows,
    sheet: sheetName,
    fileName: path.basename(file).replace(/^p[a-z]{8}__/, ''),
  };
}

module.exports = { parseGeneric, normNum };
