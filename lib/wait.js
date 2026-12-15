/**
 * 抓取用的「条件等待」工具。
 *
 * 背景：原来抓一次要空等 15 秒以上（选日期后固定 6 秒、点完日期固定 1.2 秒、
 * 下载每秒轮询…），这些时间加起来占单次抓取的一半。这里把它们换成
 * 「等到条件成立就立刻返回」，请求次数和会话数完全不变，只是不再傻等。
 */

/** 轮询直到 fn() 返回真值，返回耗时毫秒；超时返回 -1 */
async function until(fn, { timeout = 3000, interval = 120 } = {}) {
  const t0 = Date.now();
  while (Date.now() - t0 < timeout) {
    let v = false;
    try { v = await fn(); } catch (e) { v = false; }
    if (v) return Date.now() - t0;
    await new Promise(r => setTimeout(r, interval));
  }
  return -1;
}

/**
 * 等页面网络静默：既没有在途请求，也有 quiet 毫秒没有新请求。
 *
 * 用于「刚改完日期/cookie 状态，等页面把新数据拉回来」这类场景。
 * max 是硬上限（网络一直不静默时按上限返回，不会比以前写死的等待更慢）。
 */
async function waitNetIdle(page, { quiet = 400, max = 3000, min = 0 } = {}) {
  const st = { inflight: 0, last: Date.now() };
  const onReq = () => { st.inflight++; st.last = Date.now(); };
  const onDone = () => { st.inflight = Math.max(0, st.inflight - 1); st.last = Date.now(); };
  page.on('request', onReq);
  page.on('requestfinished', onDone);
  page.on('requestfailed', onDone);
  const t0 = Date.now();
  try {
    for (;;) {
      const now = Date.now();
      const elapsed = now - t0;
      if (elapsed >= max) break;
      if (elapsed >= min && st.inflight === 0 && (now - st.last) >= quiet) break;
      await page.waitForTimeout(100);
    }
  } finally {
    page.off('request', onReq);
    page.off('requestfinished', onDone);
    page.off('requestfailed', onDone);
  }
  return Date.now() - t0;
}

/** 等下载落盘：每 250ms 查一次（原来是 1 秒，平均每次白等半秒） */
async function waitFile(getFile, timeout = 45000) {
  const t0 = Date.now();
  while (Date.now() - t0 < timeout) {
    if (getFile()) return true;
    await new Promise(r => setTimeout(r, 250));
  }
  return false;
}

/**
 * 点下拉菜单项（「下载当前明细」这类），专门对付展开动画期的点击竞态。
 *
 * 真实故障（2026-11-10，鞋类专卖店）：菜单刚渲染出来还在播展开动画，
 * Playwright 的 click 一直卡在「element is not stable」重试；动画期间菜单又被
 * 重渲染收起 → 变成「element is not visible」→ 8 秒超时 → 整个店铺判失败。
 * 故拆成四级，任一成功即返回：
 *   ① 等可见（100ms 轮询，不盲等）
 *   ② 给 150ms 让位移停下，走普通 click（最真实）
 *   ③ 仍不稳定就 force click（跳过稳定性/遮挡检查）
 *   ④ 还不行用 DOM el.click() 兜底（React 合成事件能收到）
 * 返回 true = 已点下去；false = 这次没点中，由调用方重开菜单再试。
 *
 * 2026-11-18 修复（批量补抓 41 天全败）：同一个文本在页面上会有多个同名节点——
 * 复用会话时残留的隐藏下拉（祖先 opacity≈0，Playwright 的 .first() 永远命中它）
 * 和当前真正展开的可点菜单并存。原来固定 .first()，重开几次菜单点的都是同一个
 * 僵尸节点（日志：98x20 op=1 chain=祖先opacity≈0），永远点不中。
 * 现在改为遍历所有匹配节点，挑当前真正可点（尺寸/可见/opacity/pointer-events +
 * 祖先链都干净）的那个来点；全部不可点才交回上层重开菜单。
 */
async function clickMenuItem(page, text, { timeout = 6000, log } = {}) {
  const say = typeof log === 'function' ? log : () => {};
  const all = page.getByText(text, { exact: true });

  // 单个节点此刻是否真的“点得着”：尺寸、可见性、透明度、指针事件（含祖先链）
  const nodeClickable = (loc) => loc.evaluate((el) => {
    const r = el.getBoundingClientRect();
    const s = getComputedStyle(el);
    if (r.width <= 0 || r.height <= 0) return false;
    if (s.visibility === 'hidden' || s.display === 'none') return false;
    if (s.pointerEvents === 'none') return false;
    if (Number(s.opacity || 1) < 0.05) return false;
    let p = el.parentElement;
    while (p && p !== document.body) {
      const ps = getComputedStyle(p);
      if (ps.display === 'none' || ps.visibility === 'hidden') return false;
      if (Number(ps.opacity || 1) < 0.05) return false;
      p = p.parentElement;
    }
    return true;
  }).catch(() => false);

  // 挑当前真正可点的同名节点，记到 item；找不到则 item 落到 first() 并返回 false
  let item = null;
  const refresh = async () => {
    const n = await all.count().catch(() => 0);
    for (let i = 0; i < n; i++) {
      const loc = all.nth(i);
      if (await nodeClickable(loc)) { item = loc; return true; }
    }
    item = n > 0 ? all.first() : null;
    return false;
  };

  // 失败时把「为什么不点」打出来：菜单项明明在 DOM 里却点不着，是最难猜的一类故障
  const why = async () => {
    try {
      return await page.evaluate((t) => {
        const all = [...document.querySelectorAll('*')].filter(
          (e) => e.children.length === 0 && (e.textContent || '').trim() === t,
        );
        if (!all.length) return 'DOM 里没有这个文本节点';
        return all.slice(0, 3).map((e) => {
          const r = e.getBoundingClientRect();
          const s = getComputedStyle(e);
          let p = e.parentElement; let chain = 'ok';
          while (p && p !== document.body) {
            const ps = getComputedStyle(p);
            const tag = (p.tagName || '').toLowerCase();
            const cls = (typeof p.className === 'string' ? p.className : '').slice(0, 80);
            if (ps.display === 'none') { chain = `祖先display:none <${tag} class="${cls}">`; break; }
            if (ps.visibility === 'hidden') { chain = `祖先visibility:hidden <${tag} class="${cls}">`; break; }
            if (Number(ps.opacity || 1) < 0.05) { chain = `祖先opacity≈0 <${tag} class="${cls}"> opacity=${ps.opacity}`; break; }
            p = p.parentElement;
          }
          return `${Math.round(r.width)}x${Math.round(r.height)} op=${s.opacity} pe=${s.pointerEvents} chain=${chain}`;
        }).join(' ｜ ');
      }, text);
    } catch (e) { return '诊断异常'; }
  };

  const seen = await until(async () => {
    const n = await all.count().catch(() => 0);
    for (let i = 0; i < n; i++) {
      if (await all.nth(i).isVisible().catch(() => false)) return true;
    }
    return false;
  }, { timeout: Math.min(3500, timeout), interval: 100 });
  if (seen < 0) {
    say(`  菜单项「${text}」没出现（${await why()}）`);
    return false;
  }

  // 动画期点击会“不稳定”，先等 150ms 让位移停下（比原来盲等 1.2 秒省 1 秒）
  await new Promise(r => setTimeout(r, 150));

  // 关键：菜单可能在动画期间被重渲染收起。此时直接点会一路等到超时，
  // force 更糟——它跳过命中检查，会点在空气上却报告成功。
  // 但也别一次判死：淡入过程 opacity 从 0 涨到 1 可能超过 150ms，
  // 所以给 1.5 秒轮询窗口，真收起了才交给上层重开菜单。
  let ready = await refresh();
  if (!ready) {
    let waited = await until(refresh, { timeout: 1500, interval: 120 });
    if (waited < 0) {
      // 仍不可点：多半是下拉菜单的入场动画卡在起始帧（祖先 opacity=0）。
      // 2026-11-23 实测：连续跑 1 小时左右必现，容器带着 aurora-slide-up-appear-start
      // 却一直停在 opacity:0，重开菜单 4 次也救不回来（11-09~11-12、10-20~10-31 两次踩到）。
      // 动画不推进是 Chromium 对后台标签页节流所致，等多久都没用 —— 直接把祖先链拉回终态。
      const fixed = await page.evaluate((t) => {
        const nodes = [...document.querySelectorAll('*')].filter(
          (e) => e.children.length === 0 && (e.textContent || '').trim() === t,
        );
        let n = 0;
        for (const node of nodes) {
          let p = node.parentElement;
          while (p && p !== document.body) {
            const s = getComputedStyle(p);
            if (Number(s.opacity || 1) < 0.05) {
              p.style.setProperty('opacity', '1', 'important');
              p.style.setProperty('animation', 'none', 'important');
              p.style.setProperty('transform', 'none', 'important');
              n++;
            }
            p = p.parentElement;
          }
        }
        return n;
      }, text).catch(() => 0);
      if (fixed) {
        say(`  菜单下拉动画卡死（祖先 opacity=0），已强制展开 ${fixed} 层`);
        waited = await until(refresh, { timeout: 1500, interval: 120 });
      }
      if (waited < 0) {
        say(`  菜单项「${text}」不可点击（${await why()}），重开菜单再试`);
        return false;
      }
    }
  }

  try {
    await item.click({ timeout: 1200 });
    return true;
  } catch (e) {
    if (!(await nodeClickable(item))) {   // 已经收起，交给上层重开菜单
      say(`  菜单项「${text}」点击途中被收起（${await why()}）`);
      return false;
    }
    const msg = String((e && e.message) || e).split('\n')[0].slice(0, 70);
    say(`  菜单项点击未生效（${msg}），改用强制点击`);
  }

  try {
    await item.click({ timeout: 1200, force: true });
    return true;
  } catch (e) { /* 继续走 DOM 兜底 */ }

  if (!(await nodeClickable(item))) {
    say(`  菜单项「${text}」force 后仍不可点（${await why()}）`);
    return false;
  }

  // 最后兜底：直接派发 DOM click（React 合成事件能收到）
  // 同样要挑祖先链干净的，不能只判自身（否则又点中 opacity≈0 的僵尸节点）
  try {
    const ok = await page.evaluate((t) => {
      const cands = [...document.querySelectorAll('*')].filter(
        (e) => e.children.length === 0 && (e.textContent || '').trim() === t,
      );
      const clean = (el) => {
        const r = el.getBoundingClientRect();
        const s = getComputedStyle(el);
        if (r.width <= 0 || r.height <= 0) return false;
        if (s.visibility === 'hidden' || s.display === 'none' || s.pointerEvents === 'none') return false;
        if (Number(s.opacity || 1) < 0.05) return false;
        let p = el.parentElement;
        while (p && p !== document.body) {
          const ps = getComputedStyle(p);
          if (ps.display === 'none' || ps.visibility === 'hidden' || Number(ps.opacity || 1) < 0.05) return false;
          p = p.parentElement;
        }
        return true;
      };
      const el = cands.find(clean);
      if (!el) return false;
      el.click();
      return true;
    }, text);
    if (ok) return true;
  } catch (e) { /* 都失败，交给上层重试 */ }

  return false;
}

/**
 * 把卡在 opacity:0 的弹层/下拉/日历容器拉回可见（2026-11-23）
 *
 * 罗盘所有弹层都用 aurora-*-appear 入场动画（opacity 0→1）。页面连续跑一小时后，
 * Chromium 会节流后台标签页的动画推进，动画永久停在 opacity:0 的起始帧：
 * 元素在 DOM 里、文字查得到，但 getBoundingClientRect 是 0x0、祖先链 opacity=0，
 * 于是「点日期格子没反应」「点下载明细没反应」，导致整段日期连续失败。
 * 实测踩到两次：2026-11-09~11-12（4 天）、2026-10-20~10-31（12 天）。
 *
 * 刻意只处理「已经卡住」的容器，不碰正常播放的动画：
 * 全局 CSS 关动画会让罗盘弹层内容不挂载（日历格子直接不渲染），已验证更糟。
 * @returns {Promise<number>} 修复的容器数
 */
async function forceReveal(page) {
  return page.evaluate(() => {
    const sel = '[class*="dropdown"],[class*="picker"],[class*="popup"],'
      + '[class*="modal"],[class*="overlay"],[class*="appear"]';
    let n = 0;
    for (const el of document.querySelectorAll(sel)) {
      const s = getComputedStyle(el);
      if (Number(s.opacity || 1) >= 0.05) continue;
      el.style.setProperty('opacity', '1', 'important');
      el.style.setProperty('pointer-events', 'auto', 'important');
      n++;
    }
    return n;
  }).catch(() => 0);
}

module.exports = { until, waitNetIdle, waitFile, clickMenuItem, forceReveal };
