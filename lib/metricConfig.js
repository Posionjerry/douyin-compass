/**
 * 商品列表「指标配置」自动勾全
 *
 * 背景（2026-11-12 实测）：
 *   罗盘商品列表导出的列 = 页面右上角「指标配置」里勾选的指标。
 *   这个配置是**按店铺各自保存**的，于是同一天不同店铺导出的列数完全不同：
 *     官方旗舰店 66 列（含电商平台补贴、千川智能优惠券、平台消费券补贴）
 *     鞋类/运动户外/运动专卖店 20~21 列（这三个补贴指标一个都没有）
 *   用户看到的「商品导出的补贴金额整列空白」就是后者——不是程序丢了数据，
 *   而是罗盘压根没把这几个指标放进导出文件。
 *
 *   实测：把「指标配置」里各分组全选后，同一家店同一天从 18 列变成 83 列，
 *   三个补贴指标全部出现。所以抓取前先做一次「勾全」，导出列就统一了。
 *
 * 设计要点：
 *   1. 幂等：先读页头（thead），已经包含目标指标就直接跳过，不碰用户配置；
 *   2. 分组标题优先：点分组前的勾选框一次能勾一整组，比逐个点快得多；
 *   3. 兜底补点：个别分组标题定位不到（如「投放指标」在部分版本没有独立标题），
 *      再逐个遍历未勾选的叶子指标补一遍；
 *   4. 点完确定后重新读页头校验，没变成目标列就返回失败让上层记日志，
 *      绝不静默——宁可日志里说「指标没勾全」，也不要悄悄导出少列的数据。
 */
const TARGETS = ['电商平台补贴金额', '千川智能优惠券金额', '平台消费券补贴金额', '投放贡献成交金额'];
// 只判断「几个关键指标在不在」还不够：官方旗舰店 66 列时这几个都有，
// 但别的店勾全是 81~84 列，跨店合并会缺一大截列。所以再加一条列数下限，
// 让六家店的导出结构尽量对齐（达不到下限就每次抓都尝试勾一次，代价约 40 秒）。
const MIN_COLS = 78;
const GROUPS = ['交易指标', '退款指标', '流量指标', '投放指标', '收藏加购', '售后指标', '营销'];

const sleep = (ms) => new Promise(r => setTimeout(r, ms));

/** 读商品列表表头（页面真实显示的列） */
async function readHeaders(page) {
  return await page.evaluate(() => {
    const ths = [...document.querySelectorAll('thead th')];
    return ths.map(t => (t.innerText || '').split('\n')[0].trim()).filter(Boolean);
  }).catch(() => []);
}

/** 页头是否已包含全部目标指标，且列数达标 */
async function hasTargets(page) {
  const h = await readHeaders(page);
  return { ok: TARGETS.every(t => h.includes(t)) && h.length >= MIN_COLS, headers: h };
}

/** 弹层是否已打开 */
async function cfgOpen(page) {
  return await page.evaluate(() => {
    const vis = (el) => {
      const r = el.getBoundingClientRect();
      const s = getComputedStyle(el);
      return r.width > 4 && r.height > 4 && s.display !== 'none' && s.visibility !== 'hidden';
    };
    return [...document.querySelectorAll('*')]
      .some(e => e.children.length === 0 && vis(e) && ['交易指标', '流量指标'].includes((e.innerText || '').trim()));
  }).catch(() => false);
}

/** 点分组标题前的勾选框（该组未全选时） */
async function checkGroups(page) {
  return await page.evaluate((groups) => {
    const vis = (el) => {
      const r = el.getBoundingClientRect();
      const s = getComputedStyle(el);
      return r.width > 2 && r.height > 2 && s.display !== 'none' && s.visibility !== 'hidden';
    };
    const hit = [];
    for (const g of groups) {
      // 分组标题不一定是最底层节点：有的版本带问号图标 / 计数角标，
      // 用 children.length===0 过滤会整组漏掉（「投放指标」就踩过），
      // 所以改成「文本正好等于组名 + 高度像一行标题」。
      const leaf = [...document.querySelectorAll('*')]
        .filter(e => vis(e) && (e.innerText || '').trim() === g && e.getBoundingClientRect().height < 44)
        .sort((a, b) => b.getBoundingClientRect().x - a.getBoundingClientRect().x)[0];
      if (!leaf) { hit.push({ g, found: false }); continue; }
      const r0 = leaf.getBoundingClientRect();
      const cand = [...document.querySelectorAll('input, .aurora-checkbox-wrapper, [role="checkbox"]')]
        .filter(el => vis(el))
        .map(el => ({ el, r: el.getBoundingClientRect() }))
        .filter(({ r }) => Math.abs(r.y + r.height / 2 - (r0.y + r0.height / 2)) < 14 && r.x < r0.x && r0.x - r.x < 42)
        .sort((a, b) => a.r.x - b.r.x)[0];
      if (!cand) { hit.push({ g, found: true, box: false }); continue; }
      const cls = String(cand.el.className || '');
      const input = cand.el.querySelector && cand.el.querySelector('input');
      const isChecked = /aurora-checkbox-checked/.test(cls) || (input && input.checked);
      if (!isChecked) cand.el.click();
      hit.push({ g, found: true, box: true, already: !!isChecked });
    }
    return hit;
  }, GROUPS).catch(() => []);
}

/** 兜底：逐个把没勾的指标勾上；指标面板是滚动容器，滚到底才能看到后面的分组 */
async function checkLeaves(page, max = 160) {
  let n = 0;
  let idle = 0;
  for (let i = 0; i < max; i++) {
    const r = await page.evaluate(() => {
      const vis = (el) => {
        const r = el.getBoundingClientRect();
        const s = getComputedStyle(el);
        return r.width > 2 && r.height > 2 && s.display !== 'none' && s.visibility !== 'hidden';
      };
      const boxes = [...document.querySelectorAll('.aurora-checkbox-wrapper')].filter(vis);
      for (const b of boxes) {
        const cls = String(b.className || '');
        if (/aurora-checkbox-checked(?!-)/.test(cls)) continue;
        // 禁用态不点，避免点了没反应死循环
        if (/disabled/.test(cls)) continue;
        const input = b.querySelector('input');
        if (input && input.disabled) continue;
        b.click();
        return (b.innerText || '').trim().split('\n')[0].slice(0, 20) || '?';
      }
      // 没有可点的：把面板往下滚一屏，看还有没有没渲染出来的指标
      const panel = [...document.querySelectorAll('*')]
        .filter(e => {
          if (!vis(e)) return false;
          if (e.scrollHeight <= e.clientHeight + 20) return false;
          const t = e.innerText || '';
          return t.includes('交易指标') && t.includes('流量指标');
        })
        .sort((a, b) => b.clientHeight - a.clientHeight)[0];
      if (!panel) return null;
      if (panel.scrollTop + panel.clientHeight >= panel.scrollHeight - 4) return null;  // 到底了
      panel.scrollTop = panel.scrollTop + Math.max(160, panel.clientHeight * 0.8);
      return '__scroll__';
    }).catch(() => null);
    if (!r) break;
    if (r === '__scroll__') { idle++; if (idle > 12) break; await sleep(220); continue; }
    idle = 0;
    n++;
    await sleep(90);
  }
  return n;
}

/**
 * 确保商品页「指标配置」已勾全（幂等）
 * @returns {{ok:boolean, skipped?:boolean, before?:string[], after?:string[], clicked?:number}}
 */
async function ensureAllMetrics(page, log = () => {}) {
  const pre = await hasTargets(page);
  if (pre.ok) return { ok: true, skipped: true, after: pre.headers };

  const btn = page.getByText('指标配置', { exact: true }).first();
  if (!(await btn.count().catch(() => 0))) {
    log('  ⚠ 没找到「指标配置」按钮，按页面现有列导出');
    return { ok: false, after: pre.headers, reason: 'no-button' };
  }
  await btn.click({ timeout: 8000 }).catch(() => {});
  for (let i = 0; i < 20 && !(await cfgOpen(page)); i++) await sleep(200);
  if (!(await cfgOpen(page))) {
    log('  ⚠ 「指标配置」弹层没打开，按页面现有列导出');
    return { ok: false, after: pre.headers, reason: 'no-panel' };
  }

  const g = await checkGroups(page);
  const missGroup = g.filter(x => !x.found).map(x => x.g);
  await sleep(400);
  const clicked = await checkLeaves(page);

  // 确定
  const ok = page.getByText('确定', { exact: true }).last();
  if (!(await ok.count().catch(() => 0))) {
    log('  ⚠ 指标配置弹层没有「确定」按钮');
    await page.keyboard.press('Escape').catch(() => {});
    return { ok: false, after: pre.headers, reason: 'no-ok' };
  }
  await ok.click({ timeout: 8000 }).catch(() => {});

  // 等表格按新配置重排
  const okOf = (h) => TARGETS.every(t => h.includes(t)) && h.length >= MIN_COLS;
  let after = [];
  for (let i = 0; i < 25; i++) {
    await sleep(400);
    after = await readHeaders(page);
    if (okOf(after)) break;
  }
  const good = okOf(after);
  if (good) {
    log(`  ✓ 指标配置已勾全：${pre.headers.length} 列 → ${after.length} 列` +
      (clicked ? `（补勾 ${clicked} 个指标）` : '') +
      (missGroup.length ? `，分组未定位：${missGroup.join('/')}` : ''));
  } else {
    log(`  ⚠ 指标配置未能勾全（当前 ${after.length} 列，仍缺 ${TARGETS.filter(t => !after.includes(t)).join('/')}）`);
  }
  return { ok: good, before: pre.headers, after, clicked };
}

module.exports = { ensureAllMetrics, hasTargets, readHeaders, TARGETS, GROUPS };
