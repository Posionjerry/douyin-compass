/**
 * 罗盘日期选择器（aurora-dorami-date-picker）的程序化操作。
 *
 * 实测结论（2026-10-28）：罗盘**支持**自定义日期，不需要逆向接口。
 * 入口分两类：
 *   - 商品列表页：点「自然日」下拉 → 单月日历
 *   - 交易分析页 / 直播复盘页：点「自定义」tab → 双月区间日历
 * 两者共用同一套 aurora-picker DOM：
 *   td.aurora-picker-cell[title="2026-09-15"]   ← 日期格，title 是完整日期
 *   .aurora-picker-header-prev-btn / -next-btn  ← 翻月
 *   .aurora-picker-header-super-prev-btn / -super-next-btn ← 翻年
 * 点完日期格会自动生效并关闭面板，无「确定」按钮。
 */
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const { until } = require('./wait');

/** 面板里是否已有「被选中」的格子。单日选择器（商品页）点完就关面板，直接视为已生效 */
async function cellSelected(page) {
  return page.evaluate(() => {
    const list = [...document.querySelectorAll('.aurora-picker-date-panel, .aurora-picker-panel-container, .aurora-picker-dropdown')];
    let panel = null;
    for (const p of list) {
      const r = p.getBoundingClientRect();
      if (r.width > 10 && r.height > 10) { panel = p; break; }
    }
    if (!panel) return true;
    return [...panel.querySelectorAll('td')]
      .some(td => /selected|active|in-range/i.test(String(td.className || '')));
  }).catch(() => true);
}

// 各页面的默认入口（页面结构不同，入口不一样）
const DEFAULT_ENTRIES = {
  product: ['自然日'],
  sales: ['自定义'],
  live: ['自定义'],
};

const PANEL_SEL = '.aurora-picker-date-panel, .aurora-picker-panel-container, .aurora-picker-dropdown';

/**
 * 读取日期控件当前显示的日期。
 * 注意：不能直接用 `[class*="date-picker"]` 取第一个匹配——交易页上那是整个容器，
 * innerText 里混着「实时/近1天/自定义」等 tab 文案，会把校验带偏。
 * 正确做法：只扫叶子节点，收集形如 YYYY/MM/DD 的日期。
 */
async function readDisplay(page) {
  return page.evaluate(() => {
    const rx = /\d{4}[-\/]\d{1,2}[-\/]\d{1,2}/g;
    const toDates = (t) => (t.match(rx) || []).map(d => d.replace(/-/g, '/'));

    // 1) 优先读 input.value：交易页、直播页的日期都放在 input 里。
    //    直播页同时混着「直播场次 2026/10/27 07:02 - 2026/10/28 01:00」这类文本，
    //    先扫文本会读到场次时间，导致校验永远判失败（踩过）
    const inputs = [];
    for (const el of document.querySelectorAll('input')) {
      const v = (el.value || '').trim();
      if (!v || v.length > 40) continue;
      const ds = toDates(v);
      if (ds.length) inputs.push({ text: v, dates: ds });
    }
    if (inputs.length) {
      const all = [...new Set(inputs.flatMap(x => x.dates))];
      return { text: inputs.map(x => x.text).join(' - '), dates: all, src: 'input' };
    }

    const scan = (root) => {
      const out = [];
      for (const el of root.querySelectorAll('*')) {
        if (el.children.length > 0) continue;      // 只要叶子，避免读到整块容器文本
        const t = (el.innerText || '').trim();
        if (!t || t.length > 60) continue;
        const ds = toDates(t);
        if (ds.length) out.push({ text: t, dates: ds });
      }
      return out;
    };
    let hits = [];
    for (const r of document.querySelectorAll('[class*="dorami-date-picker"], [class*="date-picker"]')) {
      hits = hits.concat(scan(r));
    }
    if (!hits.length) hits = scan(document.body);
    hits.sort((a, b) => b.dates.length - a.dates.length);
    const all = [...new Set(hits.flatMap(h => h.dates))];
    return { text: (hits[0] && hits[0].text) || '', dates: all, src: 'text' };
  });
}

/** 日历面板当前状态：月份、所有日期格 title、是否已含目标 */
async function calState(page, targets) {
  return page.evaluate((tg) => {
    const list = [...document.querySelectorAll('.aurora-picker-date-panel, .aurora-picker-panel-container, .aurora-picker-dropdown')];
    let panel = null;
    for (const p of list) {
      const r = p.getBoundingClientRect();
      if (r.width > 10 && r.height > 10) { panel = p; break; }
    }
    if (!panel) return { open: false, has: false, month: '', cells: 0 };
    const cells = [...panel.querySelectorAll('td.aurora-picker-cell')].map(td => td.getAttribute('title') || '');
    const view = panel.querySelector('.aurora-picker-header-view');
    return {
      open: true,
      month: view ? view.innerText.trim() : '',
      cells: cells.length,
      first: cells[0] || '', last: cells[cells.length - 1] || '',
      has: tg.every(d => cells.includes(d)),
      all: cells,
    };
  }, targets);
}

/** 关闭日历弹层。交易页的「自定义」是区间选择器，选完不自动关，必须显式收掉 */
async function closePanel(page) {
  const stillOpen = () => page.evaluate(() => {
    const el = document.querySelector('.aurora-picker-dropdown, .aurora-picker-panel-container');
    if (!el) return false;
    const r = el.getBoundingClientRect();
    return r.height > 10 && r.width > 10;
  }).catch(() => false);

  for (let i = 0; i < 3; i++) {
    await page.keyboard.press('Escape').catch(() => {});
    // 以前固定等 400ms，面板通常 100ms 内就收掉了
    const closed = await until(async () => !(await stillOpen()), { timeout: 500, interval: 100 });
    if (closed >= 0) return true;
  }
  // Escape 不管用就点页面顶部空白处（避开弹层本身）
  await page.evaluate(() => {
    const w = document.body.clientWidth;
    for (const x of [Math.round(w * 0.2), Math.round(w * 0.5), 8]) {
      const el = document.elementFromPoint(x, 55);
      if (el && !el.closest('.aurora-picker-dropdown, .aurora-picker-panel-container')) { el.click(); return; }
    }
  }).catch(() => {});
  // 点空白处后等它真的收起来（原来固定 900ms）
  await until(async () => !(await stillOpen()), { timeout: 900, interval: 100 });
  return !(await stillOpen());
}

/**
 * 翻到目标日期所在的月份。
 * 注意：必须用「目标日期是否出现在格子里」判断，不能用月份前缀——
 * 双月日历会渲染上个月的尾巴（10月面板里含 2026-09-28），前缀判断会误判为已到位。
 */
/** 取当前可见的日历面板（页面上可能同时存在多个隐藏实例，取第一个会踩坑） */
const VISIBLE_PANEL_JS = `
  (() => {
    const list = [...document.querySelectorAll('.aurora-picker-date-panel, .aurora-picker-panel-container, .aurora-picker-dropdown')];
    for (const p of list) {
      const r = p.getBoundingClientRect();
      if (r.width > 10 && r.height > 10) return p;
    }
    return null;
  })()
`;

async function flipMonths(page, targetDate, max = 40, log = () => {}) {
  let flipped = 0;
  for (let i = 0; i < max; i++) {
    const st = await page.evaluate((d) => {
      const list = [...document.querySelectorAll('.aurora-picker-date-panel, .aurora-picker-panel-container, .aurora-picker-dropdown')];
      let panel = null;
      for (const p of list) {
        const r = p.getBoundingClientRect();
        if (r.width > 10 && r.height > 10) { panel = p; break; }
      }
      if (!panel) return { month: '', cur: null, hit: false };
      const view = panel.querySelector('.aurora-picker-header-view');
      const m = view ? view.innerText.trim() : '';
      const mm = m.match(/(\d{4})\D+(\d{1,2})/);
      const cur = mm ? { y: +mm[1], m: +mm[2] } : null;
      const cells = [...panel.querySelectorAll('td.aurora-picker-cell')].map(td => td.getAttribute('title') || '');
      return { month: m, cur, hit: cells.includes(d) };
    }, targetDate);

    if (st.hit) break;

    let sel = null;
    let byYear = false;
    if (st.cur) {
      const [ty, tm] = targetDate.split('-').map(Number);
      const diff = (ty - st.cur.y) * 12 + (tm - st.cur.m);
      // 差距超过一年时先用「上/下一年」跳，能省掉大量单月翻页
      byYear = Math.abs(diff) >= 12;
      const back = diff < 0;
      sel = byYear
        ? (back ? '.aurora-picker-header-super-prev-btn' : '.aurora-picker-header-super-next-btn')
        : (back ? '.aurora-picker-header-prev-btn' : '.aurora-picker-header-next-btn');
    }
    if (!sel) break;

    // 关键：只在「可见面板」里直接派发 DOM click。
    // 直播页会同时挂着多个隐藏的 picker 实例，page.$() 取到的是隐藏那份，
    // Playwright 的可见性检查会一直等到 30 秒超时，翻页永远不生效（踩过）
    const r = await page.evaluate(({ s, allowFallback }) => {
      const list = [...document.querySelectorAll('.aurora-picker-date-panel, .aurora-picker-panel-container, .aurora-picker-dropdown')];
      let panel = null;
      for (const p of list) {
        const rc = p.getBoundingClientRect();
        if (rc.width > 10 && rc.height > 10) { panel = p; break; }
      }
      if (!panel) return { ok: false, reason: 'no-visible-panel' };
      const clickIt = (psel) => {
        const b = panel.querySelector(psel);
        if (!b) return false;
        if (b.disabled || /disabled/.test(b.className || '')) return false;
        b.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, view: window }));
        b.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, cancelable: true, view: window }));
        b.click();
        return true;
      };
      if (clickIt(s)) return { ok: true, used: s };
      if (allowFallback) {
        const fb = s.includes('super')
          ? s.replace('super-prev-btn', 'prev-btn').replace('super-next-btn', 'next-btn')
          : null;
        if (fb && clickIt(fb)) return { ok: true, used: fb };
      }
      return { ok: false, reason: 'btn-missing-or-disabled' };
    }, { s: sel, allowFallback: byYear });

    if (!r.ok) break;
    flipped++;
    // 等日历「重渲染」而不是固定歇 600ms。翻页后格子是异步替换的，
    // 没等到位就进下一轮会读到旧月份、重复点翻页按钮，直接翻过头。
    // 判据：可见面板的月份 header 变了就走（实测通常 50~150ms，省 400~550ms/次）。
    const beforeKey = st.cur ? st.cur.y * 12 + st.cur.m : null;
    const changed = beforeKey === null ? -1 : await until(async () => {
      const now = await page.evaluate(() => {
        const list = [...document.querySelectorAll('.aurora-picker-date-panel, .aurora-picker-panel-container, .aurora-picker-dropdown')];
        let panel = null;
        for (const p of list) {
          const r = p.getBoundingClientRect();
          if (r.width > 10 && r.height > 10) { panel = p; break; }
        }
        if (!panel) return null;
        const view = panel.querySelector('.aurora-picker-header-view');
        const m = view ? view.innerText.trim() : '';
        const mm = m.match(/(\d{4})\D+(\d{1,2})/);
        return mm ? +mm[1] * 12 + +mm[2] : null;
      }).catch(() => null);
      return now !== null && now !== beforeKey;
    }, { timeout: byYear ? 450 : 600, interval: 50 });
    // 注意：超时时**不要再补一个满额 sleep**。until 已经等满了 timeout，
    // 等价于原来的固定等待；叠加会变成 1200ms，比优化前还慢一倍（A/B 实测踩过）。
  }
  return flipped;
}

/** 点日期格 */
/**
 * 点日历格子。
 * 返回 { ok, reason } —— reason='disabled' 表示这天在罗盘上不可选（数据还没出到这天，
 * 格子带 aurora-picker-cell-disabled，点了会被静默吞掉，校验永远是起点值）。
 */
async function clickCell(page, date) {
  // 先给「可见面板」里目标格子打唯一标记。
  // 页面上可能同时存在多个隐藏的 picker 实例，同一个 title 会命中好几个，
  // 用标记能保证点到的是真正显示出来的那个。
  const marked = await page.evaluate((d) => {
    document.querySelectorAll('td[data-wb-target]').forEach(td => td.removeAttribute('data-wb-target'));
    const list = [...document.querySelectorAll('.aurora-picker-date-panel, .aurora-picker-panel-container, .aurora-picker-dropdown')];
    let panel = null;
    for (const p of list) {
      const r = p.getBoundingClientRect();
      if (r.width > 10 && r.height > 10) { panel = p; break; }
    }
    const root = panel || document;
    const td = [...root.querySelectorAll('td.aurora-picker-cell')].find(e => (e.getAttribute('title') || '') === d);
    if (!td) return { found: false };
    td.setAttribute('data-wb-target', '1');
    return { found: true, disabled: /aurora-picker-cell-disabled/.test(td.className || '') };
  }, date);

  if (!marked.found) return { ok: false, reason: 'notfound' };
  if (marked.disabled) return { ok: false, reason: 'disabled' };

  // 用 Playwright 的 locator 点击：它会自动滚动到可见位置并检查是否被遮挡，
  // 比按坐标点 page.mouse.click 可靠（跨月翻页后格子常被面板头部挡住）
  const cell = page.locator('td[data-wb-target="1"]').first();
  try {
    await cell.click({ timeout: 6000 });
    return { ok: true };
  } catch (e) {
    // 被遮挡时退一步：点格子内部元素
    try {
      await cell.locator('.aurora-picker-cell-inner').first().click({ timeout: 4000, force: true });
      return { ok: true };
    } catch (e2) { return { ok: false, reason: 'clickfail' }; }
  }
}

/**
 * 可见面板里「不大于 limit 的最大可选日期」。
 * 罗盘各页数据出数速度不同（退款页早上常常还停在 T-2），结束日不可选时用它把区间收回来。
 */
async function maxSelectable(page, limit) {
  return page.evaluate((lim) => {
    const list = [...document.querySelectorAll('.aurora-picker-date-panel, .aurora-picker-panel-container, .aurora-picker-dropdown')];
    let panel = null;
    for (const p of list) {
      const r = p.getBoundingClientRect();
      if (r.width > 10 && r.height > 10) { panel = p; break; }
    }
    if (!panel) return null;
    const ds = [...panel.querySelectorAll('td.aurora-picker-cell')]
      .filter(td => !/aurora-picker-cell-disabled/.test(td.className || ''))
      .map(td => td.getAttribute('title') || '')
      .filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d))
      .filter(d => !lim || d <= lim)
      .sort();
    return ds.length ? ds[ds.length - 1] : null;
  }, limit);
}

/**
 * 设置罗盘日期区间。
 * @param {Page} page
 * @param {object} opt
 *   start  'YYYY-MM-DD' 开始日（必填）
 *   end    'YYYY-MM-DD' 结束日（默认等于 start，即单日）
 *   kind   'product'|'sales'|'live' —— 决定用哪个入口
 *   entries 自定义入口名数组（覆盖 kind 默认值）
 *   log    日志函数
 * @returns {Promise<{ok:boolean, display:string, dates:string[], msg:string}>}
 */
async function setDateRange(page, opt = {}) {
  const start = opt.start;
  const end = opt.end || opt.start;
  if (!start) return { ok: false, msg: '缺少 start 日期' };
  const log = opt.log || (() => {});
  const targets = [start];
  if (end !== start) targets.push(end);
  const norm = (d) => d.replace(/-/g, '/');

  const entries = opt.entries || DEFAULT_ENTRIES[opt.kind] || ['自定义', '自然日'];
  // 「自定义」是区间选择器（双月），「自然日」是单日选择器，行为不同
  const isRangePicker = entries.includes('自定义');

  // 先关掉可能已打开的面板
  await page.keyboard.press('Escape').catch(() => {});
  await sleep(150);

  // 一次完整尝试：点入口 → 翻页 → 点日期 → 关弹层 → 读回校验。
  // 罗盘的日历时序不稳（点下去偶尔被吞、或读到上一次的值），所以整体重试一次。
  const tryOnce = async () => {
    let actualEnd = end;   // clampEnd 生效后可能被收到「最大可选日」
    await closePanel(page);

    // 某些页面的日期入口藏在二级菜单里（搜索概况：先点「更多」才出现「自然日」）。
    // closePanel 会把这个二级菜单一起关掉，所以要在关面板之后、找入口之前重新展开。
    // 重试时也会执行，正好覆盖「展开被吞」的情况。
    if (typeof opt.preOpen === 'function') {
      try { await opt.preOpen(page); await sleep(250); } catch (e) { log('preOpen 失败：' + e.message); }
    }

    // 1) 点入口。工具栏是懒渲染的，首次可能还没出来，多试几轮
    let opened = false;
    for (let attempt = 0; attempt < 4 && !opened; attempt++) {
      if (attempt > 0) {
        log(`日期入口还没出现，等待重试（${attempt}/3）`);
        await sleep(1200);
      }
      for (const name of entries) {
        // 等入口真正渲染出来再点：以前是「点一下 → 盲等 1.5 秒 → 没开就歇 2.5 秒重试」，
        // 首屏慢的时候会连歇两三轮（白耗 5~8 秒）。现在按 150ms 轮询，出现即点。
        const loc = page.locator(`text="${name}"`).first();
        const shown = await until(async () => {
          const n = await loc.count().catch(() => 0);
          if (!n) return false;
          return await loc.isVisible().catch(() => false);
        }, { timeout: 12000, interval: 150 });
        if (shown < 0) continue;

        await loc.click({ timeout: 5000 }).catch(() => {});
        await until(async () => (await calState(page, targets)).open, { timeout: 2500, interval: 120 });
        const st = await calState(page, targets);
        if (st.open) { log(`日期入口「${name}」已展开（${st.month || '日历'}）`); opened = true; break; }
      }
    }
    if (!opened) return { ok: false, msg: `未找到日期入口（尝试过：${entries.join('/')}）` };

    // 2) 翻到起始月
    const flipped = await flipMonths(page, start, 40, log);
    if (flipped) log(`日历翻页 ${flipped} 次`);
    // 翻页后格子是异步重渲染的：等目标日期出现就继续（原来固定 1.2 秒 + 最多 3 秒轮询）
    let ready = await calState(page, targets);
    if (!ready.has) {
      await until(async () => (await calState(page, targets)).has, { timeout: 2500, interval: 150 });
      ready = await calState(page, targets);
    }
    if (!ready.has) log(`目标日期还不在面板里（当前 ${ready.first} ~ ${ready.last}），仍尝试点击`);
    const cs = await clickCell(page, start);
    if (!cs.ok) {
      return {
        ok: false,
        disabled: cs.reason === 'disabled',
        msg: cs.reason === 'disabled'
          ? `开始日 ${start} 在罗盘上不可选（数据还没出到这天）`
          : `日历里找不到 ${start}（可能超出可选范围）`,
      };
    }
    // 等「选中高亮」出现再点结束日（原来盲等 1.2 秒）
    await until(() => cellSelected(page), { timeout: 1500, interval: 100 });

    // 4) 点结束日。
    // 「自定义」是区间选择器（双月），只点一次区间没闭合、不会生效，
    // 所以即使 start === end 也要再点一次同一个格子（把区间收成单日）。
    if (end !== start || isRangePicker) {
      const st = await calState(page, targets);
      if (!st.has) { await flipMonths(page, end, 40, log); await sleep(400); }
      let ce = await clickCell(page, end);
      // 结束日「不可选」= 罗盘这天的数据还没出（退款页早上常见，格子带 disabled，点了会被静默吞掉）。
      // 传了 clampEnd 就自动把区间收到「最大可选日」，别整批任务白跑。
      if (!ce.ok && ce.reason === 'disabled' && opt.clampEnd) {
        const maxD = await maxSelectable(page, end);
        if (maxD && maxD >= start && maxD < end) {
          log(`${end} 在罗盘上还不可选（数据未出到这天），区间终点自动收到 ${maxD}`);
          actualEnd = maxD;
          ce = await clickCell(page, maxD);
        }
      }
      if (!ce.ok) {
        return {
          ok: false,
          disabled: ce.reason === 'disabled',
          msg: `${ce.reason === 'disabled' ? '该日期不可选（罗盘数据还没出到这天）' : '日历里找不到结束日'}：${end}`,
        };
      }
      // 等日期框回填成结束日（原来盲等 1.2 秒）
      await until(async () => (await readDisplay(page)).dates.includes(norm(actualEnd)), { timeout: 2000, interval: 150 });
    }

    // 5) 收尾（关弹层）+ 校验
    await closePanel(page);
    // 等日期框真正回填（原来固定 1.8 秒）
    await until(async () => {
      const dd = await readDisplay(page);
      return dd.dates.includes(norm(start)) && (actualEnd === start || dd.dates.includes(norm(actualEnd)));
    }, { timeout: 2200, interval: 150 });
    const d = await readDisplay(page);
    const ok = d.dates.includes(norm(start)) && (actualEnd === start || d.dates.includes(norm(actualEnd)));
    return { ok, display: d.text, dates: d.dates, actualEnd, clamped: actualEnd !== end };
  };

  let r = await tryOnce();
  if (!r.ok && !r.msg) {
    log(`首次设置未生效（当前显示「${r.display || '空'}」），重试一次`);
    await sleep(800);
    r = await tryOnce();
  }

  return {
    ok: r.ok,
    display: r.display || '',
    dates: r.dates || [],
    actualEnd: r.actualEnd || end,
    clamped: !!r.clamped,
    disabled: !!r.disabled,
    msg: r.ok
      ? `日期已设为 ${start}${(r.actualEnd || end) !== start ? ' ~ ' + (r.actualEnd || end) : ''}${r.clamped ? '（原定结束日数据未出，已自动收回）' : ''}`
      : (r.msg || `设置失败，当前显示「${r.display || '空'}」`),
  };
}

module.exports = { setDateRange, readDisplay, DEFAULT_ENTRIES };
