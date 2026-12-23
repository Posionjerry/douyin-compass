/**
 * 罗盘登录态探测
 *
 * 为什么不能只看 profile 目录：cookie 过期后目录还在，程序会以为「已登录」，
 * 直到批量抓取时每个会话各报一次「登录态失效，需要重新扫码」，
 * 一次刷 83 个店铺能刷出 5 条废日志（实测 2026-10-30 09:10）。
 *
 * 所以这里真的开一次无头浏览器进罗盘首页：
 *  - 被踢到 fxg 登录页 → 未登录
 *  - 页面自己发出 homepage/core_index_v3 请求 → 登录态可用
 *  - 页面开了但没接口、也没跳登录 → unknown（多为加载慢/网络问题，不当成失效）
 *
 * 探测要占用 profile 独占锁，遇到正在跑任务的会话直接跳过（busy），
 * 绝不能把用户正在用的窗口顶掉。
 */
const { launch, hasCaptcha, detectLoginPage } = require('./browser');
const lock = require('./profileLock');

const COMPASS_URL = 'https://compass.jinritemai.com/shop';
const sleep = (ms) => new Promise(r => setTimeout(r, ms));

function withTimeout(p, ms, msg) {
  let timer = null;
  const t = new Promise((_, reject) => {
    timer = setTimeout(() => reject(new Error(msg || '超时')), ms);
    if (timer.unref) timer.unref();
  });
  return Promise.race([p, t]).finally(() => { if (timer) clearTimeout(timer); });
}

function isLoginUrl(u) {
  const s = String(u || '');
  return /fxg\.jinritemai\.com\/login|\/login(\b|\/|\?)/i.test(s);
}

/**
 * 探测某个会话的罗盘登录态
 * @returns {{key, ok:boolean|null, state:'ok'|'expired'|'captcha'|'busy'|'unknown'|'error', reason, shop, url, ms}}
 */
async function probeCompass(key, opts = {}) {
  const t0 = Date.now();
  const busy = lock.current(key);
  if (busy) {
    return { key, ok: null, state: 'busy', reason: `会话正被「${busy}」占用，本次跳过`, ms: 0 };
  }

  let release = null;
  try {
    release = await lock.acquire('登录检查:' + key, opts.lockMs || 20000, key);
  } catch (e) {
    return { key, ok: null, state: 'busy', reason: '会话被占用，本次跳过', ms: Date.now() - t0 };
  }

  let ctx = null;
  try {
    ctx = await withTimeout(launch({ headless: true, shopKey: key }), 45000, '打开浏览器超时（profile 可能被占用）');
    const page = ctx.pages()[0] || await ctx.newPage();

    let sawApi = false;
    page.on('request', (r) => {
      const u = r.url();
      // 首页指标接口只有登录后才会发；用它当「真的能取数」的证据。
      // 注意别写成 host/homepage/...：实际路径前面还有 /api/，用 includes 更稳
      if (/compass\.jinritemai\.com/.test(u)
        && /homepage\/core_index|trade\/core_index|content\/|author\//.test(u)) sawApi = true;
    });

    await page.goto(COMPASS_URL, { waitUntil: 'domcontentloaded', timeout: 45000 }).catch(() => {});

    for (let i = 0; i < 25; i++) {
      const u = page.url();
      // 未登录会被重定向到 compass.jinritemai.com/login（不是 fxg，两种都要认）
      if (isLoginUrl(u)) {
        return { key, ok: false, state: 'expired', reason: '被踢回登录页，需要重新扫码', url: u, ms: Date.now() - t0 };
      }
      // 罗盘身份选择登录页（「请选择您的身份 达人/商家/机构」）：URL 可能没有 /login，必须按内容判
      if (i >= 1) {
        const lp = await detectLoginPage(page);
        if (lp.hit) {
          return {
            key, ok: false, state: 'expired',
            reason: lp.by === 'role-page' ? '停在登录页（请选择您的身份），登录态已失效，需要重新登录' : '停在登录页，登录态已失效，需要重新扫码登录',
            url: lp.url || u, ms: Date.now() - t0,
          };
        }
      }
      // 风控验证会盖在首页上，店铺名照样读得到，必须单独判
      if (i >= 1 && await hasCaptcha(page)) {
        return {
          key, ok: false, state: 'captcha',
          reason: '罗盘弹出了滑块验证，需要人工拖一下（点「打开窗口」处理）',
          url: u, ms: Date.now() - t0,
        };
      }
      // 只看标题会误判：未登录时标题同样是「核心数据-抖音电商罗盘」，
      // 要等重定向发生才知道。真正可靠的信号是页面上有没有店铺名。
      if (i >= 5) {
        let cur = null;
        // 只读探测：允许通用发现店名（新装用户 config/shops.json 为空时也能认出已登录），
        // 不写任何数据，不会串店。strict 校验只在抓取/切店路径保留。
        try { cur = await withTimeout(require('./shopSwitch').currentShop(page, null, true), 6000); } catch (e) {}
        if (sawApi || cur) {
          // 验证弹层有可能比页面晚几秒才弹（实测：首页数据都出来了才盖上来），
          // 所以下结论前再等 1.5 秒复看一次
          await sleep(1500);
          if (await hasCaptcha(page)) {
            return {
              key, ok: false, state: 'captcha',
              reason: '罗盘弹出了滑块验证，需要人工拖一下（点「打开窗口」处理）',
              url: page.url(), shop: cur || null, ms: Date.now() - t0,
            };
          }
          return {
            key, ok: true, state: 'ok',
            reason: sawApi ? '登录态可用' : '已登录（读到当前店铺）',
            shop: cur || null, url: page.url(), ms: Date.now() - t0,
          };
        }
      }
      await sleep(1000);
    }

    const u = page.url();
    if (isLoginUrl(u)) {
      return { key, ok: false, state: 'expired', reason: '被踢回登录页，需要重新扫码', url: u, ms: Date.now() - t0 };
    }
    const lpEnd = await detectLoginPage(page);
    if (lpEnd.hit) {
      return {
        key, ok: false, state: 'expired',
        reason: lpEnd.by === 'role-page' ? '停在登录页（请选择您的身份），登录态已失效，需要重新登录' : '停在登录页，登录态已失效，需要重新扫码登录',
        url: lpEnd.url || u, ms: Date.now() - t0,
      };
    }
    let title = '';
    try { title = await withTimeout(page.title(), 4000); } catch (e) {}
    if (/登录|扫码/.test(title || '')) {
      return { key, ok: false, state: 'expired', reason: `页面停在登录（${title}）`, url: u, ms: Date.now() - t0 };
    }
    return { key, ok: null, state: 'unknown', reason: '页面已打开但没捕获到数据接口（可能加载慢）', title, url: u, ms: Date.now() - t0 };
  } catch (e) {
    const msg = String(e && e.message || e);
    // 浏览器启动后立刻被关 / profile 被占用：通常是外部 Chrome 或抓取任务占着同一 profile，
    // 不是「登录失效」，归为 busy 更准确，避免误导用户去重新扫码。
    const busyHit = /超时|timeout|占用|ProcessSingleton|Target page, context or browser has been closed|browserType\.launchPersistentContext|SingletonLock/i.test(msg);
    const state = busyHit ? 'busy' : 'error';
    const reason = busyHit
      ? '这个会话的浏览器正被占用（可能有抓取任务或你开着罗盘窗口），本次跳过检测；登录态没变'
      : msg;
    return { key, ok: state === 'busy' ? null : false, state, reason, detail: msg, ms: Date.now() - t0 };
  } finally {
    if (ctx) { try { await ctx.close(); } catch (e) {} }
    if (release) { try { release(); } catch (e) {} }
  }
}

module.exports = { probeCompass, COMPASS_URL };
