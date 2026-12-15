/**
 * 独立报表抓取：搜索概况 / 商品卡
 *
 * 与「成交/商品/直播」不同，这两个是罗盘的独立报表页面：
 *   - 搜索概况  /shop/search/traffic-analysis
 *   - 商品卡    /shop/merchandise-traffic
 * 都通过页面「下载明细」导出官方 Excel（不逆向接口）。
 *
 * 日期选择器是 ecom-dorami（td.ecom-picker-cell[title]，前缀 ecom- 而非 aurora-），
 * 入口藏在「更多」下拉里（先点更多 → 自然日），所以这里自己实现日期设置。
 *
 * 落盘：
 *   data/extra-daily/{hash}.search.{date}.json     搜索概况（一次导出含多天，按行拆）
 *   data/extra-daily/{hash}.merchant.{date}.json   商品卡（区间汇总，逐天抓）
 */
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const { launch } = require('./browser');
const { until, waitNetIdle } = require('./wait');
const lock = require('./profileLock');
const extraDaily = require('./extraDaily');
const { APP_ROOT: ROOT } = require('./paths');

const DL_DIR = path.join(ROOT, 'data', 'downloads');
const sleep = ms => new Promise(r => setTimeout(r, ms));

const PAGES = {
  search: {
    url: 'https://compass.jinritemai.com/shop/search/traffic-analysis',
    label: '搜索概况',
    ready: '搜索概览数据',
  },
  merchant: {
    url: 'https://compass.jinritemai.com/shop/merchandise-traffic',
    label: '商品卡',
    ready: '商品卡',
  },
};

/** 点可见文本（可扩展限定在顶部 y<250，避开正文里的同名文字） */
async function clickText(page, text, topOnly) {
  const p = await page.evaluate(({ text, topOnly }) => {
    const cand = [...document.querySelectorAll('button,span,div')]
      .filter(el => el.children.length === 0 && (el.textContent || '').trim() === text);
    const el = topOnly
      ? cand.find(x => { const r = x.getBoundingClientRect(); return r.y < 250 && r.width > 0; })
      : cand[0];
    if (!el) return null;
    const r = el.getBoundingClientRect();
    if (!(r.width > 0)) return null;
    return { x: r.x + r.width / 2, y: r.y + r.height / 2 };
  }, { text, topOnly });
  if (!p) return false;
  await page.mouse.click(p.x, p.y);
  return true;
}

/** 打开日期：更多 → 自然日，返回日历是否出现 */
async function openCalendar(page) {
  await page.keyboard.press('Escape').catch(() => {});
  await sleep(200);
  for (let attempt = 0; attempt < 3; attempt++) {
    // 商品卡页「自然日」直接可见；搜索概况藏在「更多」下拉里。两种都试。
    const direct = await page.evaluate(() => [...document.querySelectorAll('div,span')]
      .some(el => el.children.length === 0 && (el.textContent || '').trim() === '自然日'
        && el.getBoundingClientRect().width > 0 && el.getBoundingClientRect().y < 500));
    if (!direct) { await clickText(page, '更多', true); await sleep(600); }
    const hasEntry = await page.evaluate(() => [...document.querySelectorAll('div,span')]
      .some(el => el.children.length === 0 && (el.textContent || '').trim() === '自然日'
        && el.getBoundingClientRect().width > 0 && el.getBoundingClientRect().y < 500));
    if (!hasEntry) { await sleep(700); continue; }
    await clickText(page, '自然日');
    await sleep(1200);
    const open = await page.evaluate(() => document.querySelectorAll('td.ecom-picker-cell[title],td.aurora-picker-cell[title]').length > 0);
    if (open) return true;
  }
  return false;
}

/** 日历里目标日期格子是否存在；同时返回当前面板首末日期 */
async function calInfo(page, target) {
  return page.evaluate((t) => {
    const cells = [...document.querySelectorAll('td.ecom-picker-cell[title],td.aurora-picker-cell[title]')];
    const titles = cells.map(c => c.getAttribute('title'));
    const cell = cells.find(c => c.getAttribute('title') === t);
    const panel = cells[0] && cells[0].closest('[class*=dropdown],[class*=picker-container]');
    const prev = panel && panel.querySelector('.ecom-picker-header-super-prev-btn,.aurora-picker-header-super-prev-btn');
    const next = panel && panel.querySelector('.ecom-picker-header-super-next-btn,.aurora-picker-header-super-next-btn');
    return {
      has: !!cell,
      disabled: cell ? /disabled/i.test(String(cell.className)) : false,
      first: titles[0] || '', last: titles[titles.length - 1] || '',
      canPrev: !!prev, canNext: !!next,
    };
  }, target);
}

/** 翻月直到目标日出现在面板（最多 40 次，总超时 25 秒） */
async function flipTo(page, target) {
  const deadline = Date.now() + 25000;
  let info = await calInfo(page, target);
  let stuck = 0;
  for (let i = 0; i < 40 && !info.has; i++) {
    if (Date.now() > deadline) return { ...info, msg: '翻月超时（25 秒）' };
    const dir = info.first && target < info.first ? 'prev' : 'next';
    // 优先「普通月翻」：super-prev 一次跳一年（实测 2026-11 → 2025-12），近距离会跳过头。
    const sel = dir === 'prev'
      ? '.ecom-picker-header-prev-btn,.aurora-picker-header-prev-btn'
      : '.ecom-picker-header-next-btn,.aurora-picker-header-next-btn';
    // 用坐标点：locator.click 偶尔被面板动画吞掉，坐标点更稳（实测 2026-12-07）
    const clickSel = async (selectors) => {
      const p = await page.evaluate((sels) => {
        for (const s of sels) {
          const e = document.querySelector(s);
          if (!e) continue;
          const r = e.getBoundingClientRect();
          if (r.width > 0 && r.height > 0) return { x: r.x + r.width / 2, y: r.y + r.height / 2 };
        }
        return null;
      }, selectors);
      if (!p) return false;
      await page.mouse.click(p.x, p.y);
      return true;
    };
    const sels = sel.split(',');
    if (!await clickSel(sels)) return { ok: false, msg: '找不到翻月按钮' };
    await sleep(300);
    const next = await calInfo(page, target);
    if (next.first === info.first && next.last === info.last) {
      // 普通月翻没反应，试 super（跨年用）
      const msel = dir === 'prev'
        ? '.ecom-picker-header-super-prev-btn,.aurora-picker-header-super-prev-btn'
        : '.ecom-picker-header-super-next-btn,.aurora-picker-header-super-next-btn';
      await clickSel(msel.split(','));
      await sleep(300);
      const after = await calInfo(page, target);
      if (after.first === info.first && after.last === info.last) stuck++;
      else stuck = 0;
      if (stuck >= 3) return { ...after, msg: '日历翻不动（可能已到罗盘可选边界）' };
    } else stuck = 0;
    info = await calInfo(page, target);
  }
  return info;
}

/** 设置日期（自然日单日）。返回 {ok, msg, disabled} */
async function setDay(page, date) {
  for (let attempt = 0; attempt < 3; attempt++) {
    // 第二轮起重载页面：连续抓取时罗盘页面的日历状态会残留（面板停在默认月、
    // 翻月点击被吞），重载能彻底复位。实测 2026-12-07 补抓多天时必需。
    if (attempt > 0) {
      await page.goto(page.url(), { waitUntil: 'domcontentloaded', timeout: 60000 }).catch(() => {});
      await sleep(4000);
    }
    if (!await openCalendar(page)) continue;
    const st = await flipTo(page, date);
    if (!st.has) {
      if (attempt < 2) { await sleep(600); continue; }
      return { ok: false, msg: `日历找不到 ${date}（面板 ${st.first}~${st.last}）` };
    }
    if (st.disabled) return { ok: false, disabled: true, msg: `${date} 在罗盘不可选` };
    const cell = page.locator(`td[title="${date}"].ecom-picker-cell, td[title="${date}"].aurora-picker-cell`).first();
    await cell.click({ timeout: 4000 }).catch(() => {});
    await sleep(900);
    // 校验：页面显示的日期包含目标（形如 2026/11/15）
    const d = String(date).replace(/-/g, '/');
    const shown = await page.evaluate((dd) => document.body.innerText.includes(dd), d).catch(() => false);
    // 关掉残留面板
    await page.keyboard.press('Escape').catch(() => {});
    await sleep(400);
    return { ok: true, msg: `日期已设为 ${date}`, shown };
  }
  return { ok: false, msg: '日期设置失败（日历打不开）' };
}

/** 点「下载明细」并等待文件落盘，返回 {file,fileName} */
async function downloadDetail(page, log) {
  let resolveDownload = null;
  const done = new Promise(res => { resolveDownload = res; });
  let got = null;
  const onDownload = async (d) => {
    if (got) return;
    const r = { fileName: d.suggestedFilename() };
    const safe = r.fileName.replace(/[\\/:*?"<>|]/g, '_');
    r.file = path.join(DL_DIR, `insight_${Date.now()}_${safe}`);
    try { await d.saveAs(r.file); } catch (e) { r.err = e.message; }
    got = r;
    resolveDownload();
  };
  page.on('download', onDownload);
  try {
    let clicked = false;
    for (let i = 0; i < 5 && !clicked; i++) {
      clicked = await clickText(page, '下载明细', true);
      if (!clicked) clicked = await clickText(page, '下载明细', false);
      if (!clicked) { log('    下载按钮还没渲染，重试 ' + (i + 1)); await sleep(1200); continue; }
    }
    if (!clicked) throw new Error('找不到「下载明细」按钮');
    log('  已点击下载明细，等待文件…');
    await Promise.race([done, sleep(30000).then(() => { throw new Error('等待下载文件超时'); })]);
    if (!got) throw new Error('等待下载文件超时');
    if (got.err) throw new Error('保存下载文件失败：' + got.err);
    return got;
  } finally {
    page.off('download', onDownload);
  }
}

/** 解析导出的 xlsx → {headers, rows}（sheet_to_json） */
function parseXlsx(file) {
  const wb = XLSX.readFile(file);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { defval: null });
  const headers = rows.length ? Object.keys(rows[0]) : [];
  return { headers, rows, sheet: wb.SheetNames[0] };
}

/** 搜索概况：导出含「日期」列（YYYYMMDD 单日 或 YYYYMMDD-YYYYMMDD 周汇总），按行拆成单日 */
function splitSearchDays(parsed) {
  const out = new Map();
  const numDate = (v) => {
    const s = String(v == null ? '' : v).trim();
    // 单日：20261205；周汇总：20261129 - 20261205（含空格短横）
    const single = s.match(/^(20\d{2})(\d{2})(\d{2})$/);
    if (single) return { date: `${single[1]}-${single[2]}-${single[3]}`, sum: false };
    const range = s.match(/^(20\d{2})(\d{2})(\d{2})\s*-\s*(20\d{2})(\d{2})(\d{2})$/);
    if (range) return { date: `${range[1]}-${range[2]}-${range[3]}`, sum: true };
    return null;
  };
  for (const r of parsed.rows) {
    const d = numDate(r['日期']);
    if (!d) continue;
    if (d.sum) continue;                       // 周汇总行不入库（日行已够）
    const row = { ...r };
    delete row['日期'];
    if (!out.has(d.date)) out.set(d.date, []);
    out.get(d.date).push(row);
  }
  return out;
}

/**
 * 抓一次（单店单日）
 * @param {object} opt {kind:'search'|'merchant', shop, start, end, log, headless}
 * @returns {{ok, days, msg}}
 */
async function fetchOnce(opt) {
  const kind = opt.kind;
  const cfg = PAGES[kind];
  if (!cfg) throw new Error(`未知报表类型：${kind}`);
  const log = opt.log || (() => {});
  const start = opt.start;
  const end = opt.end || opt.start;
  const release = await lock.acquire(`insight-${kind}`, 180000, 'default');
  let ctx;
  try {
    ctx = await launch({ headless: opt.headless !== false, shopKey: 'default' });
    const page = ctx.pages()[0] || await ctx.newPage();
    log(`打开${cfg.label}（${cfg.url}）`);
    await page.goto(cfg.url, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    let ready = false;
    for (let i = 0; i < 12; i++) {
      await sleep(i === 0 ? 4000 : 2000);
      const txt = await page.evaluate(() => document.body ? document.body.innerText.slice(0, 3000) : '').catch(() => '');
      if (txt.includes(cfg.ready) || txt.includes('下载明细')) { ready = true; break; }
      if (i >= 4) await page.reload({ waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    }
    if (!ready) throw new Error(`${cfg.label}页面加载失败`);

    const dr = await setDay(page, start);
    if (!dr.ok) throw new Error(dr.msg);
    log(`  ✓ ${dr.msg}`);
    await waitNetIdle(page, { quiet: 400, max: 3000, min: 800 });

    const dl = await downloadDetail(page, log);
    log(`  已下载：${dl.fileName}`);
    const parsed = parseXlsx(dl.file);
    if (!parsed.rows.length) throw new Error('导出文件没有数据行（罗盘当天无数据）');

    let written = 0;
    if (kind === 'search') {
      const byDay = splitSearchDays(parsed);
      for (const [date, rows] of byDay) {
        // 只写目标日（一次导出含两周，其他天交给它们自己的任务）
        if (date !== start) continue;
        extraDaily.saveDaily(opt.shop, 'search', date, {
          headers: parsed.headers, rows,
          meta: { source: 'insight-search', fileName: dl.fileName, fetchedAt: new Date().toISOString(), sheet: parsed.sheet },
        });
        written++;
      }
      if (!written) throw new Error(`导出里没有 ${start} 的单日行（日期没设上？）`);
    } else {
      // 商品卡：导出是区间汇总，文件名带区间；按目标日存（assertSingleDay 对 merchant 不生效）
      extraDaily.saveDaily(opt.shop, 'merchant', start, {
        headers: parsed.headers, rows: parsed.rows,
        meta: { source: 'insight-merchant', fileName: dl.fileName, fetchedAt: new Date().toISOString(), sheet: parsed.sheet, range: end !== start ? `${start}~${end}` : start },
      });
      written = 1;
    }
    return { ok: true, days: written, msg: `成功：${written} 天（${parsed.rows.length} 行）` };
  } finally {
    if (ctx) await ctx.close().catch(() => {});
    await release();
  }
}

module.exports = { fetchOnce, setDay, splitSearchDays, parseXlsx, PAGES };
