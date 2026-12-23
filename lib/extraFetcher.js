/**
 * 通用导出抓取：商品数据 / 直播复盘渠道分析
 *
 * 两类页面的下载入口形态不同：
 *   商品列表  → 「下载明细」是下拉，菜单里选「下载当前明细」
 *   直播复盘  → 「下载明细」是普通按钮，点了直接下载
 */
const fs = require('fs');
const path = require('path');
const { launch, hasCaptcha, waitCaptcha, installLiteMode, isLoginPage } = require('./browser');
const { loadAppCfg } = require('./appCfg');
const { APP_ROOT } = require('./paths');
const lock = require('./profileLock');
const shopSwitch = require('./shopSwitch');
const { setDateRange } = require('./datePicker');
const { waitNetIdle, waitFile, clickMenuItem, until, forceReveal } = require('./wait');
const { ensureAllMetrics, readHeaders } = require('./metricConfig');

const DL_DIR = path.join(APP_ROOT, 'data', 'downloads');
fs.mkdirSync(DL_DIR, { recursive: true });

// 页面复用计数：连续复用超过 REUSE_LIMIT 天就强制重载一次（2026-11-23）
// 实测连续抓 89 天后页面状态劣化，三种表现依次出现：
//   ①「下载当前明细」下拉的入场动画卡在 opacity:0 点不动；
//   ②日期能设（输入框跟着变）但数据请求不刷新，导出的还是前一天；
//   ③日历弹层里干脆找不到目标日期的格子。
// 同一批日期换新会话立刻正常，所以是页面内状态累积，不是罗盘的问题。
// 每 20 天重载一次，开销约 6s/20 天，可忽略。
let _reuseStreak = 0;
const REUSE_LIMIT = 20;

const HOME_URL = 'https://compass.jinritemai.com/shop';

const PAGES = {
  product: {
    url: 'https://compass.jinritemai.com/shop/commodity/product-list',
    ready: /商品列表|成交金额|商品名称/,
    mode: 'dropdown',
    label: '商品列表',
  },
  live: {
    url: 'https://compass.jinritemai.com/shop/live-review',
    ready: /直播复盘|直播时长|用户支付金额/,
    mode: 'button',
    label: '直播复盘-渠道分析',
  },
  // 交易 → 全店退款分析。支持自定义区间（≤31 天），导出含 4 个 sheet：
  // 本店数据（按天）/ 退款商品 / 退款原因 / 退款载体（后三个只有区间合计）
  refund: {
    url: 'https://compass.jinritemai.com/shop/refund-analysis',
    ready: /实时成功退款金额|退款率|退款订单数/,
    mode: 'button',
    label: '全店退款分析',
    scopeSelect: true,
  },
};

/**
 * 切「退款口径」：页面右上角是个 aurora-select，默认「按支付时间口径」。
 * 必须切完再设日期——口径变了表格会整体重算。
 */
async function setRefundScope(page, wantLabel) {
  const read = () => page.evaluate(() => {
    const el = document.querySelector('[class*="refundTimeSelect"] .aurora-select-content-value');
    return el ? (el.innerText || '').trim() : '';
  }).catch(() => '');
  const cur = await read();
  if (cur === wantLabel) return { ok: true, cur, switched: false };
  const trigger = page.locator('[class*="refundTimeSelect"] .aurora-select-content').first();
  if (!(await trigger.count().catch(() => 0))) return { ok: false, cur, msg: '没找到口径选择器' };
  await trigger.click({ timeout: 6000 }).catch(() => {});
  await page.waitForTimeout(600);
  const opt = page.getByText(wantLabel, { exact: true }).first();
  if (!(await opt.count().catch(() => 0))) return { ok: false, cur, msg: `下拉里没有「${wantLabel}」` };
  await opt.click({ timeout: 6000 }).catch(() => {});
  const hit = await until(async () => (await read()) === wantLabel, { timeout: 6000, interval: 200 });
  const now = await read();
  if (hit < 0 || now !== wantLabel) return { ok: false, cur: now || cur, msg: `切换没生效（当前「${now || cur}」）` };
  return { ok: true, cur: now, switched: true };
}

const RANGE_DT = { 'today': 1, '1d': 2, '3d': 3, '7d': 21, '30d': 23 };

/** CDP 模式下下载事件可能不触发，按目录找最新文件兜底 */
function newestDownload(dir, since) {
  let best = null;
  try {
    for (const f of fs.readdirSync(dir)) {
      if (!/\.(xlsx|xls)$/i.test(f)) continue;
      const p = path.join(dir, f);
      let st;
      try { st = fs.statSync(p); } catch (e) { continue; }
      if (st.mtimeMs >= since && (!best || st.mtimeMs > best.mtimeMs)) {
        best = { file: p, name: f, mtimeMs: st.mtimeMs };
      }
    }
  } catch (e) {}
  return best;
}

async function pageReady(page, re) {
  try {
    const t = await page.evaluate(() => document.body ? document.body.innerText.slice(0, 8000) : '');
    if (!t) return false;
    if (/获取菜单失败|请登录|扫码登录/.test(t)) return false;
    return re.test(t);
  } catch (e) { return false; }
}

/**
 * @param {object} opt { kind:'product'|'live', range:'7d'|'30d', shopName, shopKey, log, headless }
 */
async function fetchExtra(opt = {}) {
  const kind = opt.kind;
  const cfg = PAGES[kind];
  if (!cfg) throw new Error('未知数据类型: ' + kind);

  const log = opt.log || (() => {});
  const shopKey = opt.shopKey || 'default';
  const wantShop = opt.shopName || null;
  const dt = RANGE_DT[opt.range || '7d'] || 21;
  // 菜单重试总预算（2026-11-20）：历史日期偶发「下载当前明细」打不开，
  // 原来固定重试 4 次、每次内部再多次尝试，能卡 2~3 分钟。主抓取用短预算快速跳过，
  // 疑难日期交给最后的补漏守护（传 menuBudgetMs=480000，8分钟）慢慢啃。
  // 默认 45 秒；补漏守护显式传大值覆盖。
  const menuBudgetMs = Number(opt.menuBudgetMs) > 0 ? Number(opt.menuBudgetMs) : 45000;

  // 支持复用外部会话（opt.page），批量补抓时省掉反复启动浏览器
  const reuse = !!opt.page;
  let release = null;
  if (!reuse) release = await lock.acquire(`${cfg.label}:${shopKey}`, 180000, shopKey);
  let ctx = null;
  let downloaded = null;
  // 点击下载的时间戳：只认这一刻之后落地的文件（上一家/上一天的迟到文件要丢掉，见 dlHandler）
  let clickAt = 0;
  // 单日抓取时用文件名里的日期区间做硬校验：区间不匹配的文件一律忽略
  const dayToken = (opt.start && opt.end && opt.start === opt.end)
    ? String(opt.start).replace(/-/g, '') : null;

  try {
    let page = opt.page;
    if (!reuse) {
      ctx = await launch({ headless: (opt.headless === undefined) ? !loadAppCfg().headedFetch : (opt.headless !== false), shopKey });
      page = ctx.pages()[0] || await ctx.newPage();
    }

    // 拦掉图片/字体/媒体省渲染开销；验证码图片例外（见 browser.js 的 installLiteMode）
    await installLiteMode(page);

    // 复用会话时必须先摘掉上一轮挂的监听器，否则会重复触发、重复存盘、日志刷屏
    if (page.__dlHandler) { try { page.off('download', page.__dlHandler); } catch (e) {} }
    const dlHandler = async (d) => {
      try {
        const name = d.suggestedFilename() || `${kind}_${Date.now()}.xlsx`;
        // 2026-11-30：上一轮点下载后罗盘 10~20 秒才出文件，中途切店/切日期会被下一轮捡走。
        // 只认本轮点击之后到的文件；单日抓取再核一遍文件名里的日期区间。
        if (!clickAt || Date.now() < clickAt) return;
        if (dayToken){
          const m = name.match(/(\d{8})-(\d{8})/);
          if (m && (m[1] !== dayToken || m[2] !== dayToken)){
            log(`  忽略非目标日期的残留文件 ${name}`);
            return;
          }
        }
        // 同 fetcher.js：罗盘导出名不含店铺，并发时会同名冲突，加唯一前缀（纯字母避免干扰日期推断）
        const uniq = 'p' + Array.from({ length: 8 }, () => String.fromCharCode(97 + Math.floor(Math.random() * 26))).join('');
        const p = path.join(DL_DIR, `${uniq}__${name}`);
        await d.saveAs(p);
        downloaded = { file: p, filename: name };
        log(`已下载 ${name}`);
      } catch (e) { log('保存失败: ' + e.message); }
    };
    page.on('download', dlHandler);
    page.__dlHandler = dlHandler;

    // 1. 确认登录 + 切店铺。
    //    批量补抓时同一会话会连续抓同一店铺的多个日期，此时没必要每次回首页——
    //    首页那趟光是 goto + 等「成交金额」就要 6~10 秒，单天抓取一共才 30 秒。
    // 2026-11-25：复用会话时先用强校验核对店名唯一且等于目标，
    // 页面若残留上一家店名（顶部/正文出现两个），不能当成「已在本店」直接抓。
    let vShop = (reuse && wantShop) ? await shopSwitch.verifyShop(page, wantShop, undefined, log).catch(() => null) : null;
    let actualShop = reuse ? (vShop ? (vShop.current || await shopSwitch.currentShop(page).catch(() => null)) : await shopSwitch.currentShop(page).catch(() => null)) : null;
    const alreadyHere = !!(vShop && vShop.ok) || (!vShop && shopSwitch.sameName(actualShop, wantShop));

    // 复用会话但要换店铺：顶层「切换数据视角」是全局导航，商品/直播页上一样点得开，
    // 直接在当前页切，不再回首页。当前页面板打不开时才回落到下面的首页流程
    // （那里仍保留登录 / 滑块检查，行为与以前一致）。
    let switchedInPlace = false;
    if (reuse && wantShop && actualShop && !alreadyHere) {
      log(`切换店铺：${actualShop} → ${wantShop}（当前页直接切）`);
      try {
        const r = await shopSwitch.switchTo(page, wantShop, undefined, log);
        if (r.ok) {
          await page.waitForTimeout(1000);   // 等视角状态同步到服务端
          // 切后复核：店名必须唯一且等于目标，残留旧店名不算切换成功
          const after = await shopSwitch.verifyShop(page, wantShop, undefined, log);
          if (!after.ok) throw new Error(`就地切店后复核未通过：${after.reason}`);
          actualShop = after.current || r.current;
          switchedInPlace = true;
          log(`已切换至 ${actualShop}`);
        } else {
          log('当前页没能切换，回首页再试一次');
        }
      } catch (e) {
        if (e.code === 'CAPTCHA_REQUIRED') throw e;
        log(`当前页切换失败（${e.message}），回首页再试一次`);
      }
    }

    if (reuse && alreadyHere) {
      log(`复用会话，已在「${actualShop}」，跳过首页`);
    } else if (!switchedInPlace) {
      log('打开罗盘首页');
      await page.goto(HOME_URL, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
      let ok = false;
      for (let i = 0; i < 10; i++) {
        // 首页数据要等接口返回，别一上来就 reload（reload 会把加载计时清零）
        await page.waitForTimeout(i === 0 ? 5000 : 2500);
        // 登录页 / 身份选择页：立即报登录失效，别空等 10 轮
        if (await isLoginPage(page)) {
          const err = new Error('登录态失效，需要重新扫码登录');
          err.code = 'LOGIN_REQUIRED';
          throw err;
        }
        if (await pageReady(page, /成交金额|经营概况/)) { ok = true; break; }
        // 每一轮先判滑块：被挡住时数字永远出不来，闷等 10 轮还反复 reload，
        // 界面看着就是「卡死不动」（2026-11-02 踩过，白耗十分钟）
        if (await hasCaptcha(page)) {
          // 弹窗口等人工拖完，通过后继续（不中断整批任务）
          if (!(await waitCaptcha(page, log))) {
            const err = new Error('罗盘弹出了滑块验证，需要人工拖一下（该会话已暂停）');
            err.code = 'CAPTCHA_REQUIRED';
            throw err;
          }
          continue;
        }
        log(`首页还没出数（第 ${i + 1}/10 次）${i >= 2 ? '，重新加载一次' : ''}`);
        if (i >= 2) await page.reload({ waitUntil: 'domcontentloaded', timeout: 45000 }).catch(() => {});
      }
      if (!ok) {
        // 先看是不是被滑块挡住（它会让页面永远"没出数"，误报成登录失效）
        if (await hasCaptcha(page)) {
          const err = new Error('罗盘弹出了滑块验证，需要人工拖一下（该会话已暂停）');
          err.code = 'CAPTCHA_REQUIRED';
          throw err;
        }
        const err = new Error(await isLoginPage(page) ? '登录态失效（停在登录页），需要重新扫码登录' : '登录态失效，需要重新扫码登录');
        err.code = 'LOGIN_REQUIRED';
        throw err;
      }

      // 首页读到的店铺也走强校验：多个店名残留时不认，强制切店
      let vHome = wantShop ? await shopSwitch.verifyShop(page, wantShop, undefined, log) : null;
      actualShop = await shopSwitch.currentShop(page);
      if (wantShop && (!vHome || !vHome.ok)) {
        log(`切换店铺：${actualShop || '未知'} → ${wantShop}${vHome && vHome.reason ? '（' + vHome.reason + '）' : ''}`);
        const r = await shopSwitch.switchTo(page, wantShop, undefined, log);
        if (!r.ok) throw new Error(`切换店铺失败/店名不符，当前仍是「${r.current || '未知'}」`);
        const after = await shopSwitch.verifyShop(page, wantShop, undefined, log);
        if (!after.ok) throw new Error(`切后复核未通过：${after.reason}`);
        actualShop = after.current || r.current;
        log(`已切换至 ${actualShop}`);
      }
    }

    // 2. 进目标页。已经在目标页上就只改日期，不必重新加载——
    //    商品列表一次要渲染上千行，重新 goto 是这个链路里最贵的操作
    const url = `${cfg.url}?date_type=${dt}`;
    // 刚切过店铺时，页面上可能还渲染着上一个店铺的数据，必须重新进目标页取数，
    // 不能因为「已经在目标页」就只改日期（那会抓错店铺）。
    const onTargetPage = reuse && !switchedInPlace && page.url().includes(cfg.url.replace('https://compass.jinritemai.com', ''));
    let needReload = true;
    if (onTargetPage) {
      const alive = await pageReady(page, cfg.ready).catch(() => false);
      if (alive && _reuseStreak < REUSE_LIMIT) {
        _reuseStreak++;
        log(`已在${cfg.label}页，直接改日期`);
        needReload = false;
      } else if (alive) {
        // 用满额度就重载一次，把累积的弹层/动画/事件状态清干净
        log(`连续复用 ${_reuseStreak} 天，重载${cfg.label}页清理状态`);
        _reuseStreak = 0;
      }
    }
    if (needReload) {
      log(`打开${cfg.label}（${opt.range || '7d'}）`);
      await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
      let ready2 = false;
      for (let i = 0; i < 14; i++) {
        await page.waitForTimeout(i === 0 ? 4000 : 2500);
        if (await pageReady(page, cfg.ready)) { ready2 = true; break; }
        if (i >= 4) await page.reload({ waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
      }
      if (!ready2) throw new Error(`${cfg.label}页面加载失败`);
      await page.waitForTimeout(1200);
    }

    // 2.15 退款口径（仅退款分析页）：支付时间 / 退款时间。
    //      必须在设日期之前切，切完页面会整体重算（表格 + KPI 都换一套数）
    if (kind === 'refund' && opt.scope) {
      const want = opt.scope === 'rt' ? '按退款时间口径' : '按支付时间口径';
      log(`切换退款口径：${want}`);
      const sr = await setRefundScope(page, want);
      if (!sr.ok) throw new Error(`退款口径切换失败：${sr.msg || sr.cur}`);
      if (sr.switched) await waitNetIdle(page, { quiet: 400, max: 4000, min: 800 });
      log(`  ✓ 当前口径：${sr.cur}`);
    }

    // 2.2 自定义日期（可选）。不传 start 就沿用页面默认档位（近7/近30天）
    //     这是回溯历史数据的关键：罗盘的「自然日/自定义」日历可以选任意一天
    if (opt.start) {
      const label = opt.end && opt.end !== opt.start ? `${opt.start} ~ ${opt.end}` : opt.start;
      log(`设置日期：${label}`);
      const dr = await setDateRange(page, {
        start: opt.start, end: opt.end, kind,
        // 2026-11-23：商品页「自然日」单日日历 + 载体=直播时下载按钮不渲染；
        // 但页面其实有「自定义」区间日历（用户截图证实）。直播等 carrier 维度改走自定义区间。
        entries: opt.dateEntries,
        // 退款页出数最慢（早上常常只到 T-2），结束日不可选时自动把区间收到最大可选日。
        // 不这样处理的话，整批退款任务会因为「终点点不上」全部失败（2026-11-17 定时 12 项全挂）。
        clampEnd: kind === 'refund',
        log: (m) => log('  ' + m),
      });
      if (!dr.ok) throw new Error(`日期设置失败：${dr.msg}`);
      log(`  ✓ ${dr.msg}`);
      if (dr.clamped) log(`  ! 实际抓取区间：${opt.start} ~ ${dr.actualEnd}（${opt.end} 罗盘还没出数）`);
      // 导出是罗盘服务端按「页面当前日期」生成文件，不依赖前端表格渲染完，
      // 所以只要等页面把改日期后的请求发完即可（原来写死 2.5 秒）
      await waitNetIdle(page, { quiet: 300, max: 2500, min: 500 });
    }

    // 2.5 商品页可按「售卖类型」筛选（全部/直播/短视频/商品卡/图文）
    //     罗盘用的是 aurora-radio-group，需要先定位到这组单选再点。
    //     2026-11-26：抓「全部」时也必须主动点一次 —— 同一会话刚抓过「直播」时页面会留着筛选，
    //     不切回来就会把直播那份当成「全部」写进按天库（列还在，数字全错，而且覆盖不掉）。
    if (kind === 'product') {
      const wantCarrier = opt.carrier || '全部';
      log(`设置售卖类型：${wantCarrier}`);
      const done = await page.evaluate((carrier) => {
        const target = ['全部', '直播', '短视频', '商品卡', '图文'];
        const groups = [...document.querySelectorAll('.aurora-radio-group')];
        const g = groups.find(el => {
          const texts = [...el.querySelectorAll('*')]
            .filter(e => e.children.length === 0)
            .map(e => (e.innerText || '').trim());
          return target.filter(t => texts.includes(t)).length >= 4;
        });
        if (!g) return false;

        const leaf = [...g.querySelectorAll('*')]
          .filter(e => e.children.length === 0 && (e.innerText || '').trim() === carrier)
          .sort((a, b) => a.getBoundingClientRect().width - b.getBoundingClientRect().width)[0];
        if (!leaf) return false;

        let el = leaf;
        for (let i = 0; i < 4 && el; i++) {
          const cls = String(el.className || '');
          if (el.tagName === 'LABEL' || /radio|btn|item/i.test(cls)) { el.click(); return true; }
          el = el.parentElement;
        }
        leaf.click();
        return true;
      }, wantCarrier).catch(() => false);

      if (!done) {
        // 抓「全部」时找不到选项不影响（页面默认就是全部）；抓具体维度必须报错，
        // 否则会把「全部」的数据挂到「直播」名下，重复入库且无法分辨
        if (wantCarrier === '全部') log('  ⚠ 未找到售卖类型选项（页面默认即「全部」），按全部继续');
        else throw new Error(`页面没找到「售卖类型」选项，无法抓「${wantCarrier}」`);
      } else {
        await waitNetIdle(page, { quiet: 400, max: 3000, min: 800 });
        // 2026-11-23：切售卖类型会触发表格重新请求+重渲染，指标配置必须在表头出来后再读。
        // 原来只等网络空闲就直奔指标配置，读到 0 列 → 误判「勾不全」反复重试。
        let h = await readHeaders(page);
        for (let i = 0; i < 30 && h.length < 12; i++) {  // 最多等 15 秒
          await page.waitForTimeout(500);
          h = await readHeaders(page);
        }
        log(`  售卖类型切换后表头 ${h.length} 列`);
      }
    }

    // 2.7 商品页「指标配置」勾全（仅在缺列时才动，幂等）
    //     罗盘导出的列 = 页面指标配置里勾的指标，而且按店铺各自保存：
    //     官方旗舰店 66 列，鞋类/运动户外/运动专卖店只有 20~21 列，
    //     后三家连「电商平台补贴金额」都没有，导出的 Excel 里那几列自然整列空。
    //     不勾全 → 不同店铺的导出表结构都不一样，跨店合并时列全乱。
    // 严格勾全只针对「全部」维度：售卖类型(直播/短视频/商品卡/图文)导出的表本来就只有
    // 7~27 列（罗盘不给那些补贴指标），强行要求 78 列会导致这些维度永远抓不到。
    const strictMetrics = kind === 'product' && (!opt.carrier || opt.carrier === '全部');
    if (kind === 'product' && strictMetrics) {
      // 2026-11-23：用户要求「每天手动抓的商品都必须是完整数据」。
      // 原来 ensureAllMetrics 只勾一次、失败也继续导出 → 落盘简版(20~32列)。
      // 现在最多重试 3 次（每次重新开弹层补勾漏掉的指标），仍不达标就抛错跳过这天，
      // 绝不落盘简版。ensureAllMetrics 幂等（已达标直接跳过），重试安全。
      let mc = null, metricsGood = false;
      for (let attempt = 0; attempt < 3 && !metricsGood; attempt++) {
        try {
          mc = await ensureAllMetrics(page, log);
          metricsGood = !!(mc && (mc.ok || mc.skipped));
        } catch (e) {
          log('  ⚠ 指标配置处理异常（第 ' + (attempt + 1) + ' 次）：' + e.message);
        }
        // 2026-11-18：只要弹层被打开过（没跳过），无论勾全成功与否都要等它彻底关闭。
        // 原来只有 mc.ok 时才等 → 勾全失败的店不等待就点下载，弹层遮罩 opacity≈0 还没消失，
        // 把「下载当前明细」挡死，表现为批量补抓全失败（祖先opacity≈0）。
        if (mc && !mc.skipped) {
          await waitNetIdle(page, { quiet: 500, max: 6000, min: 1000 });
          // 保险：弹层关掉后表头若还没恢复（读到 0~7 列），再等一轮，
          // 避免导出到只有几列的坏表（曾出现「当前 7 列」）。
          let h = await readHeaders(page);
          for (let i = 0; i < 8 && h.length < 12; i++) {
            await page.waitForTimeout(400);
            h = await readHeaders(page);
          }
        }
        if (!metricsGood && attempt < 2) {
          log('  指标未勾全，重试（' + (attempt + 2) + '/3）...');
          await page.waitForTimeout(600);
        }
      }
      if (!metricsGood) {
        throw new Error('指标配置勾全失败（3 次），跳过这天以保证不落盘简版');
      }
    }

    // 3. 触发下载
    // 工具栏是懒渲染的：切店铺 / 改日期后整块会重新挂载，这时立刻找按钮会扑空
    // （报「未找到下载明细按钮」）。所以先等待重试，再宽松匹配兜底。
    const findBtn = async () => {
      if (cfg.mode === 'dropdown') {
        const t = page.locator('.aurora-dropdown-trigger').filter({ hasText: '下载' }).first();
        if (await t.count().catch(() => 0)) return t;
      } else {
        const b = page.getByText('下载明细', { exact: true }).first();
        if (await b.count().catch(() => 0)) return b;
      }
      return null;
    };

    let entry = null;
    for (let i = 0; i < 24; i++) {   // 最多等 12 秒
      entry = await findBtn();
      if (entry) break;
      if (i === 6) log('  等待「下载」按钮出现 ...');
      await page.waitForTimeout(500);
    }
    if (!entry) {
      const lb = cfg.mode === 'dropdown'
        ? page.locator('.aurora-dropdown-trigger').filter({ hasText: '下载' }).first()
        : page.locator('button, [role="button"]').filter({ hasText: '下载' }).first();
      if (await lb.count().catch(() => 0)) { entry = lb; log('  ⚠ 按钮文案不完全匹配，改用宽松匹配'); }
    }
    if (!entry) {
      // 2026-11-23 直播维度：切日期+售卖类型后工具栏偶发不渲染（表头7列但下载按钮不出现）。
      // 先滚动到顶部、再等一轮（比原来的 12 秒多给 8 秒），并宽松匹配任何含「下载/导出」的可点元素。
      await page.evaluate(() => window.scrollTo(0, 0)).catch(() => {});
      for (let i = 0; i < 16 && !entry; i++) {
        await page.waitForTimeout(500);
        const cands = [
          page.locator('.aurora-dropdown-trigger').filter({ hasText: /下载|导出/ }).first(),
          page.locator('button, [role="button"]').filter({ hasText: /下载|导出/ }).first(),
          page.getByText('下载明细', { exact: false }).first(),
        ];
        for (const c of cands) {
          if (await c.count().catch(() => 0)) { entry = c; break; }
        }
      }
    }
    if (!entry) {
      const info = await page.evaluate(() => ({
        url: location.href,
        text: (document.body.innerText || '').replace(/\s+/g, ' ').slice(0, 160),
      })).catch(() => ({}));
      throw new Error(`未找到「下载明细」按钮（${info.url || '未知页面'}｜${info.text || '页面无内容'}）`);
    }

    if (cfg.mode === 'dropdown') {
      // 菜单展开有动画：点击时机不对会卡在「element is not stable」→ 超时整店失败，
      // 所以这里重开菜单最多 4 次（见 lib/wait.js 的 clickMenuItem）。
      // menuBudgetMs：超过总预算就立刻放弃这天（主抓取短预算快速跳过）。
      const menuDeadline = menuBudgetMs ? Date.now() + menuBudgetMs : 0;
      let clicked = false;
      for (let attempt = 0; attempt < 4 && !clicked; attempt++) {
        if (menuDeadline && Date.now() > menuDeadline) {
          log(`  菜单重试超过 ${Math.round(menuBudgetMs / 1000)}s 预算，跳过这天交给补漏`);
          break;
        }
        if (attempt > 0) {
          await page.keyboard.press('Escape').catch(() => {});
          await page.waitForTimeout(200);
          // 弹层没关干净会让下拉点不开（2026-11-17 踩过：菜单项在 DOM 里但 pointer-events:none、
          // 祖先 opacity≈0，连点 3 次都失败）。先点一下空白处把残留弹层收掉。
          await page.mouse.click(5, 5).catch(() => {});
          await page.waitForTimeout(150);
        }
        // 表格滚动后按钮可能被表头盖住：先滚进可视区、hover 触发下拉的展开态
        await entry.scrollIntoViewIfNeeded({ timeout: 2000 }).catch(() => {});
        await entry.hover({ timeout: 2000 }).catch(() => {});
        await page.waitForTimeout(120);
        clickAt = Date.now();
        await entry.click({ timeout: 6000, force: attempt > 0 }).catch(() => {});
        clicked = await clickMenuItem(page, '下载当前明细', { timeout: 5000, log });
      }
      if (!clicked) throw new Error('未找到「下载当前明细」（下拉菜单未展开）');
    } else {
      clickAt = Date.now();
      await entry.click({ timeout: 8000 });
    }
    log('已点击下载，等待文件 ...');

    // 导出等待：原来写死 50 秒，31 天大店（官方旗舰）实测会超 60 秒，
    // 结果「文件其实在生成、这边已经判超时」，补抓日志里表现为偶发 ✗ 导出超时。
    // 和 lib/fetcher.js 保持一致，默认 180 秒；waitFile 一有文件就立即返回，不会拖慢正常情况。
    await waitFile(() => downloaded, Number(process.env.EXPORT_TIMEOUT_MS || 180000));
    if (!downloaded) {
      const found = newestDownload(DL_DIR, clickAt);
      if (found) {
        downloaded = { file: found.file, filename: found.name };
        log(`已下载 ${found.name}`);
      }
    }
    if (!downloaded) throw new Error('导出超时，未收到文件');
    return {
      ...downloaded, shop: actualShop, kind,
      carrier: opt.carrier || '全部',
    };
  } finally {
    if (ctx) await ctx.close().catch(() => {});
    if (release) release();
  }
}

module.exports = { fetchExtra, PAGES, setRefundScope };
