/**
 * 竞品数据（bigdatavoice.com / 电商数据系统）
 *
 * 与罗盘完全独立的一套登录态与数据源：
 *  - 独立 profile（data/profiles/competitor），不会被罗盘的店铺切换影响
 *  - 账号密码自动登录（无验证码）
 *  - 数据走站点自己的明文接口，用 Playwright 的 request 复用 cookie，不做页面点击
 *
 * 金额精度依赖加密狗（WebHID U 盘）：
 *  - 未授权时接口只返回区间值（"1000w+"），占比仍然精确
 *  - 授权后返回近似精确值（"1138.4w" = 1138.4 万），占比不变
 *  - 授权是服务端用户级状态，插一次 U 盘点一次「更新 → 连接」即可，
 *    之后即使重启浏览器依然有效（实测），失效时再连一次
 */
const fs = require('fs');
const path = require('path');
const { launch, profilePath } = require('./browser');
const { APP_ROOT: ROOT } = require('./paths');

const BASE = 'https://www.bigdatavoice.com';
const DIR = path.join(ROOT, 'data', 'competitor');
const CFG_FILE = path.join(ROOT, 'config', 'competitor.json');
const SHOPS_FILE = path.join(DIR, 'shops.json');
const ROWS_FILE = path.join(DIR, 'rows.json');
const USB_FILE = path.join(DIR, 'usb_state.json');

fs.mkdirSync(DIR, { recursive: true });

const sleep = (ms) => new Promise(r => setTimeout(r, ms));

// ---------------- 配置 ----------------

function loadCfg() {
  try {
    const c = JSON.parse(fs.readFileSync(CFG_FILE, 'utf8'));
    return {
      // 不写死任何账号：没配置就是空，由使用者在 config/competitor.json 里填自己的
      account: c.account || '',
      password: c.password || '',
      browser: c.browser || 'chrome',
      browserPath: c.browserPath || '',
      periodType: c.periodType || 10000,
      ...c,
    };
  } catch (e) {
    return { account: '', password: '', browser: 'chrome', browserPath: '', periodType: 10000 };
  }
}

function saveCfg(patch) {
  const c = { ...loadCfg(), ...patch };
  fs.mkdirSync(path.dirname(CFG_FILE), { recursive: true });
  fs.writeFileSync(CFG_FILE, JSON.stringify(c, null, 2), 'utf8');
  return c;
}

// ---------------- 浏览器会话（单例） ----------------

let _ctx = null;
let _ctxHeadless = null;     // 当前会话是不是无头模式
let _ensuring = null;        // 启动中的互斥锁（profile 独占，不能并发 launch）
let _idleTimer = null;
let _idleMs = 0;                 // 当前这次会话的空闲关闭时长（0 = 未设定）

/**
 * 空闲自动收掉浏览器 —— 竞品站是共享账号，浏览器开着就等于「占着这个号」。
 *
 * 两个场景要分开：
 *  - 抓取 / 探测这类程序自己开的会话：空闲 3 分钟就关（config 的 idleCloseSec 可改）
 *  - 用户手动点「登录竞品站 / 连接加密狗」开的窗口：给足 15 分钟，
 *    因为人可能在窗口里点设备框、扫码、翻数据，程序感知不到鼠标动作。
 */
function idleMsFor(kind) {
  let sec = 0;
  try { sec = Number(loadCfg().idleCloseSec) || 0; } catch (e) {}
  const base = sec > 0 ? sec * 1000 : 3 * 60 * 1000;
  return kind === 'user' ? Math.max(base, 15 * 60 * 1000) : base;
}

/** 续期空闲计时；不传参就沿用当前会话已设定的时长 */
function touch(ms) {
  if (_idleTimer) clearTimeout(_idleTimer);
  if (ms) _idleMs = ms;
  if (!_idleMs) _idleMs = idleMsFor('job');
  _idleTimer = setTimeout(() => { close().catch(() => {}); }, _idleMs);
  if (_idleTimer.unref) _idleTimer.unref();
}

/**
 * 会话是否还活着
 *
 * 浏览器崩溃、窗口被关、被别的实例顶掉，_ctx 都会变成已关闭的壳子，
 * 这时再调 ctx.newPage() 就是 `Target page, context or browser has been closed`。
 */
function isCtxAlive(ctx) {
  if (!ctx) return false;
  try {
    const b = typeof ctx.browser === 'function' ? ctx.browser() : null;
    if (b && typeof b.isConnected === 'function' && !b.isConnected()) return false;
    ctx.pages();
    return true;
  } catch (e) {
    return false;
  }
}

/**
 * 启动浏览器，撞上 profile 占用时重试
 *
 * Chrome 的 user-data-dir 同一时刻只能一个实例。上一个实例刚退出、锁文件还没释放时，
 * launchPersistentContext 会报 browser has been closed / ProcessSingleton 之类。
 */
async function launchWithRetry(opts, tries = 3) {
  let lastErr;
  for (let i = 0; i < tries; i++) {
    try {
      return await launch(opts);
    } catch (e) {
      lastErr = e;
      const msg = String(e && e.message || '');
      if (!/has been closed|ProcessSingleton|already running|profile|EBUSY|EPERM/i.test(msg)) throw e;
      await sleep(1500 + i * 1500);
    }
  }
  throw new Error('浏览器启动失败（用户数据目录被占用）：' + (lastErr && lastErr.message || ''));
}

async function close() {
  const c = _ctx;
  _ctx = null;
  _ctxHeadless = null;
  if (_idleTimer) { clearTimeout(_idleTimer); _idleTimer = null; }
  _idleMs = 0;
  if (!c) return;
  try { await c.close(); } catch (e) {}
}

/**
 * 让竞品站窗口「显示得全」：最大化 + 清掉 Chrome 记住的页面缩放 + 按内容宽度自适应。
 *
 * 竞品站后台是固定最小宽度布局。小屏 / Windows 125%~150% 显示缩放的笔记本上，
 * 视口常只有 1000 出头，右上角（用户头像、「更新」/ USBKey 入口）会落在窗口外面，
 * 人点不到就连不上加密狗。以前只能让人自己按 Ctrl+- 试，而 Chrome 还会把那个
 * 缩放比例记进 profile，下次开窗口依旧显示不全（截图里的 75% 就是这么来的）。
 */
const FIT_PAGE_SCRIPT = () => {
  try {
    let base = 0;
    // 必须先清掉 zoom 再量：zoom 会把 scrollWidth 一起变小，拿缩放后的宽度
    // 再去算比例会「缩小 → 弹回 100% → 再缩小」，每 3 秒抖一次。
    const measure = () => {
      if (!document.body) return 0;
      document.body.style.zoom = '';
      base = Math.max(document.documentElement.scrollWidth || 0, document.body.scrollWidth || 0);
      window.__wbFitBase = base;
      return base;
    };
    const apply = () => {
      if (!document.body) return 1;
      const vw = window.innerWidth || 0;
      if (!vw || !base) return 1;
      // 只在真的放不下时缩；大屏保持 100%，不做任何改动
      const s = base > vw + 8 ? Math.max(0.6, Math.round((vw - 8) / base * 100) / 100) : 1;
      const z = s < 0.99 ? String(s) : '';
      if (document.body.style.zoom !== z) document.body.style.zoom = z;
      return s;
    };
    const refit = () => { measure(); apply(); };
    window.__wbFitMeasure = measure;
    window.__wbFitApply = apply;
    window.__wbFitRefit = refit;
    // addInitScript 跑得太早（body 还没解析完，量出来只有视口宽），
    // 必须挂 DOM 就绪 / load 再量一次，否则窗口刚打开那几秒右上角还是点不到。
    document.addEventListener('DOMContentLoaded', refit);
    window.addEventListener('load', refit);
    window.addEventListener('resize', refit);
    refit();
    setTimeout(refit, 300);
    setTimeout(refit, 1200);
    setTimeout(refit, 2500);
    setInterval(refit, 3000);   // SPA 换页不触发 load，定时兜一次
  } catch (e) {}
};

async function fitWindow(page) {
  const out = { maximized: false, zoomReset: false, scale: 1, innerWidth: 0, contentWidth: 0 };
  if (!page || page.isClosed()) return out;

  // 1) 窗口最大化：拿到屏幕能给的整个宽度
  try {
    const cdp = await page.context().newCDPSession(page);
    const { windowId } = await cdp.send('Browser.getWindowForTarget');
    await cdp.send('Browser.setWindowBounds', { windowId, bounds: { windowState: 'maximized' } });
    await cdp.detach().catch(() => {});
    out.maximized = true;
  } catch (e) { /* 无头 / 浏览器不支持就跳过 */ }

  // 2) Ctrl+0 清掉上次残留的页面缩放（Chrome 会把它记在 profile 里）
  try {
    await page.bringToFront();
    await page.keyboard.press('Control+0');
    out.zoomReset = true;
  } catch (e) {}

  // 3) 每次导航都自动适配；当前页也立即跑一次
  try {
    if (!page.__wbFitAdded) {
      await page.addInitScript(FIT_PAGE_SCRIPT);
      page.__wbFitAdded = true;
    }
    await page.waitForTimeout(500);
    const r = await page.evaluate(() => {
      if (window.__wbFitRefit) window.__wbFitRefit();
      return {
        scale: window.__wbFitApply ? window.__wbFitApply() : 1,
        iw: window.innerWidth || 0,
        cw: window.__wbFitBase || 0,
      };
    });
    out.scale = r.scale; out.innerWidth = r.iw; out.contentWidth = r.cw;
  } catch (e) {}
  return out;
}

/**
 * 竞品窗口里的常驻状态条。
 *
 * 「右边没有头像、点不了更新」有一大半根本不是窗口尺寸问题：竞品站账号被别的设备
 * 挤下线 / 没配账号密码时，页面右上角本来就不会有头像和「更新」按钮，
 * 窗口再怎么最大化、缩放也没用（2026-11-05 实测：页面直接弹「账号已在其他浏览器
 * 或其他设备登录,你已被踢出」，user/info 返回未登录）。
 * 所以把登录态直接显示在窗口里，并给一组永远看得见、永远点得到的按钮，
 * 不再依赖右上角那个可能被裁掉的区域。
 */
const CP_BAR_SCRIPT = () => {
  const init = () => {
   try {
    if (!document.body || document.getElementById('__wbCpBar')) return;
    const bar = document.createElement('div');
    bar.id = '__wbCpBar';
    bar.style.cssText = 'position:fixed;left:8px;bottom:8px;z-index:2147483647;max-width:calc(100vw - 16px);'
      + 'background:#fff;border:1px solid #d0d7de;border-radius:10px;box-shadow:0 6px 24px rgba(16,24,40,.18);'
      + 'padding:8px 10px;font:12.5px/1.5 -apple-system,"Microsoft YaHei",sans-serif;color:#1a1d21;'
      + 'display:flex;align-items:center;gap:8px;flex-wrap:wrap';
    bar.innerHTML = '<b style="color:#1f6feb;white-space:nowrap">抖店罗盘</b>'
      + '<span id="__wbCpState">正在检查竞品站登录态…</span>'
      + '<span id="__wbCpBtns" style="display:flex;gap:6px;flex-wrap:wrap"></span>'
      + '<span id="__wbCpMsg" style="color:#5b6470"></span>';
    document.body.appendChild(bar);

    const state = bar.querySelector('#__wbCpState');
    const msg = bar.querySelector('#__wbCpMsg');
    const btns = bar.querySelector('#__wbCpBtns');
    const mk = (label, act, primary) => {
      const b = document.createElement('button');
      b.textContent = label;
      b.style.cssText = 'font:inherit;padding:3px 9px;border-radius:6px;cursor:pointer;border:1px solid '
        + (primary ? '#1f6feb;background:#1f6feb;color:#fff' : '#d0d7de;background:#fff;color:#1a1d21');
      b.onclick = async () => {
        b.disabled = true; msg.textContent = '处理中…';
        try {
          const r = window.__wbCpAction
            ? await window.__wbCpAction(act)
            : { ok: false, msg: '当前浏览器不支持自动操作，请回程序界面点「登录竞品站」' };
          msg.textContent = r && (r.msg || (r.ok ? '完成' : '失败')) || '';
        } catch (e) { msg.textContent = '出错：' + e.message; }
        b.disabled = false;
        setTimeout(check, 1500);
      };
      btns.appendChild(b);
    };
    mk('重新登录', 'relogin', true);
    mk('连接加密狗', 'connect', false);
    mk('显示右侧', 'scrollRight', false);
    mk('修复窗口', 'fit', false);

    const check = async () => {
      let logged = false;
      try {
        const r = await fetch('/api/v1/user/info', { credentials: 'include' });
        const j = await r.json();
        logged = !!(j && j.Data && j.Data.UserId);
      } catch (e) {}
      const t = (document.body && document.body.innerText) || '';
      const kicked = /已被踢出|已在其他浏览器|登录已失效|请重新登录/.test(t);
      state.innerHTML = logged
        ? '<span style="color:#079455;font-weight:600">✓ 已登录竞品站</span> · 右上角应有头像 /「更新」'
        : '<span style="color:#d92d20;font-weight:600">✗ 未登录' + (kicked ? '（被其它设备挤下线）' : '')
          + '</span> · 未登录时右上角不会有头像和更新按钮，先点「重新登录」';
    };
    check();
    setInterval(check, 5000);
  } catch (e) {}
  };
  // addInitScript 跑在 DOM 解析前，body 还不存在 —— 等 DOMContentLoaded 再挂，
  // 否则状态条根本不会出现（2026-11-05 实测踩过）
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  init();
  setTimeout(init, 600);
  setTimeout(init, 2000);
  // 人在窗口里点鼠标 / 敲键盘 = 正在用，上报续期，别刚操作完就被空闲计时关掉
  //（只挂点击和按键，不挂 mousemove，避免无谓的跨进程调用）
  ['mousedown', 'keydown'].forEach((ev) => window.addEventListener(ev, () => {
    try { window.__wbCpAction && window.__wbCpAction('keepalive'); } catch (e) {}
  }, true));
};

async function cpBarAction(page, ctx, cfg, action) {
  // 状态条上的按钮都是人在操作（连加密狗、重新登录），按「用户窗口」给足空闲，
  // 否则刚弹完设备框，浏览器就被空闲计时收掉了
  touch(idleMsFor('user'));
  if (action === 'keepalive') return { ok: true };
  if (action === 'relogin') {
    if (!cfg.account || !cfg.password) {
      return { ok: false, msg: '还没填竞品站账号密码：请在 config/competitor.json 里填 account / password' };
    }
    await doLogin(ctx, page, cfg);
    await page.reload({ waitUntil: 'domcontentloaded', timeout: 60000 }).catch(() => {});
    return { ok: true, msg: '已重新登录，右上角头像 /「更新」应该回来了' };
  }
  if (action === 'connect') {
    const hit = await page.evaluate(() => {
      const list = [...document.querySelectorAll('a,button,span,div')].filter(e => {
        const t = (e.innerText || '').trim();
        return (t === '更新' || /USBKey|加密狗|连接设备/.test(t)) && e.offsetParent && !e.children.length;
      });
      const e = list[0];
      if (!e) return null;
      e.scrollIntoView({ block: 'center', inline: 'center' });   // 先滚进视口，坐标才点得到
      const r = e.getBoundingClientRect();
      return { x: Math.round(r.x + r.width / 2), y: Math.round(r.y + r.height / 2), vw: window.innerWidth, vh: window.innerHeight };
    }).catch(() => null);
    if (!hit) return { ok: false, msg: '没找到「更新」按钮：多半是竞品站未登录，先点「重新登录」' };
    if (hit.x <= 0 || hit.x >= hit.vw || hit.y <= 0 || hit.y >= hit.vh) {
      return { ok: false, msg: '「更新」还在窗口外：先点「显示右侧」或「修复窗口」' };
    }
    // 必须走 CDP 的 trusted 点击，element.click() 触发不了 WebHID 设备选择框
    await page.mouse.click(hit.x, hit.y);
    return { ok: true, msg: '已点「更新」，请在弹出的设备框里选 USBKey → 连接' };
  }
  if (action === 'scrollRight') {
    await page.evaluate(() => {
      const w = document.documentElement.scrollWidth || document.body.scrollWidth;
      window.scrollTo(w, 0);
      document.documentElement.scrollLeft = w;
      document.body.scrollLeft = w;
    }).catch(() => {});
    return { ok: true, msg: '已滚到最右侧，找一下头像 /「更新」' };
  }
  if (action === 'fit') { await fitWindow(page); return { ok: true, msg: '窗口已重新最大化并适配' }; }
  return { ok: false, msg: '未知操作' };
}

async function installCpBar(page, ctx, cfg) {
  if (!page || page.isClosed() || page.__wbCpBarAdded) return;
  try {
    await page.exposeFunction('__wbCpAction', async (action) => {
      try { return await cpBarAction(page, ctx, cfg, action); }
      catch (e) { return { ok: false, msg: e.message }; }
    });
    page.__wbCpBarAdded = true;
  } catch (e) { /* 个别 CDP 浏览器不支持 exposeFunction：状态条仍显示，按钮给兜底提示 */ }
  try {
    await page.addInitScript(CP_BAR_SCRIPT);
    await page.evaluate(CP_BAR_SCRIPT);
  } catch (e) {}
}

/** 拿一个已登录的会话；headed=true 时会显示窗口（连加密狗时需要） */
async function ensureCtx(opts = {}) {
  const cfg = loadCfg();
  const needHeaded = opts.headed === true;

  // 缓存的会话已失效（窗口被关 / 浏览器崩了）→ 丢掉重建，不要拿死壳子去 newPage
  if (_ctx && !isCtxAlive(_ctx)) {
    _ctx = null;
    _ctxHeadless = null;
  }

  // 需要窗口但当前是无头的 → 用户看不到窗口，连不了加密狗，必须重开。
  // 反过来（要无头但当前有窗口）直接复用：探测不该把用户正开着的窗口关掉。
  if (_ctx && needHeaded && _ctxHeadless === true) {
    await close();
  }
  if (_ctx) { if (opts.keepAlive) touch(idleMsFor('user')); else touch(); return _ctx; }

  // 同一个 profile 只能有一个 Chrome 实例，并发 launch 会互相顶掉
  if (_ensuring) return await _ensuring;

  const p = (async () => {
    const ctx = await launchWithRetry({
      shopKey: 'competitor',
      profileDir: profilePath('competitor'),
      browser: cfg.browser,
      exePath: cfg.browserPath || undefined,
      headless: !needHeaded,
      // 竞品站的表格很宽（十几列）。有头时如果沿用抓取用的那个小窗，
      // 页面会按 1600 排版却被窗口裁掉一半，左边的店铺名/品牌列根本看不到。
      // 所以有头一律用大窗 + 让 viewport 跟随窗口。
      big: needHeaded,
      viewport: needHeaded ? 'auto' : undefined,
    });
    const page = (ctx.pages() || []).find(x => !x.isClosed()) || await ctx.newPage();
    await page.goto(BASE + '/app/#/shop-search/index', { waitUntil: 'domcontentloaded', timeout: 60000 });
    await sleep(2500);

    _ctx = ctx;
    _ctxHeadless = !needHeaded;
    touch(opts.keepAlive ? idleMsFor('user') : idleMsFor('job'));
    // 有头窗口是给人操作的：先保证显示得全，再挂上常驻状态条
    //（未登录 / 被踢下线时右上角根本不会有头像，得在窗口里直接告诉人）
    if (needHeaded) {
      await fitWindow(page).catch(() => {});
      await installCpBar(page, ctx, cfg).catch(() => {});
    }
    const ok = await isLoggedIn(ctx, page);
    if (!ok) {
      await doLogin(ctx, page, cfg);
    }
    return _ctx;
  })();

  _ensuring = p;
  const clear = () => { if (_ensuring === p) _ensuring = null; };
  p.then(clear, clear);
  return await p;
}

async function isLoggedIn(ctx, page) {
  try {
    const r = await ctx.request.get(BASE + '/api/v1/user/info', { headers: { referer: BASE + '/app/' } });
    const j = await r.json();
    return !!(j && j.Data && j.Data.UserId);
  } catch (e) { return false; }
}

async function doLogin(ctx, page, cfg) {
  if (!cfg.password) throw new Error('未配置竞品站密码，请在 config/competitor.json 里填 password');
  await page.goto(BASE + '/app/login/', { waitUntil: 'domcontentloaded' });
  await sleep(1500);
  await page.fill('input[placeholder="请输入账号/手机号"]', cfg.account);
  await page.fill('input[placeholder="请输入登录密码"]', cfg.password);
  await sleep(200);
  await page.click('button:has-text("登录")');
  await page.waitForTimeout(5000);
  // 记住账号，减少下次表单干扰
  await page.evaluate(() => { try { localStorage.setItem('rememberAccountFlag', 'true'); } catch (e) {} }).catch(() => {});
  const ok = await isLoggedIn(ctx, page);
  if (!ok) throw new Error('竞品站登录失败，请检查账号密码');
  return true;
}

/** 统一接口调用 */
async function api(ctx, apiPath, opts = {}) {
  const url = BASE + apiPath;
  const headers = { referer: BASE + '/app/', ...(opts.headers || {}) };
  let r;
  if (opts.method === 'POST') {
    r = await ctx.request.post(url, { headers: { ...headers, 'content-type': 'application/json' }, data: opts.data, timeout: 60000 });
  } else {
    r = await ctx.request.get(url, { headers, timeout: 60000 });
  }
  const txt = await r.text();
  let j = null;
  try { j = JSON.parse(txt); } catch (e) {}
  if (!j) throw new Error('接口返回非 JSON：' + txt.slice(0, 120));
  if (j.Code === 402) throw new Error('竞品站登录态失效（402 请重新登录）');
  if (j.Status === false && j.Code !== 200) throw new Error(j.Msg || ('接口错误 ' + j.Code));
  return j;
}

// ---------------- 业务接口 ----------------

/** 加密狗 / 真实数据读取状态 */
async function getUsbState(ctx) {
  const j = await api(ctx, '/api/v3/other/GetApplyForSalesDataReadTrueState?_=' + Date.now());
  const d = j.Data || {};
  return {
    hasKey: !!d.HasUsbKey,
    readTrue: !!d.ReadTrueData,
    readTrueV2: !!d.ReadTrueDataV2,
    applyState: d.ApplyForState,
    raw: d,
  };
}

/** 搜索小店 */
async function searchShops(ctx, keyword, pageSize = 20) {
  const j = await api(ctx, '/api/v1/shopsearch/list?pageType=1&_=' + Date.now(), {
    method: 'POST',
    data: { period: 30, sort: 0, page: 1, pageSize, pageType: 1, keyword: String(keyword || '') },
  });
  return ((j.Data || {}).ShopDatas || []).map(s => ({
    shopId: s.ShopId,
    name: s.ShopName,
    detail: s.DetailUrl,
    cate: (s.CateNames || []).join('/'),
    score: s.ExprScore,
  }));
}

/** 搜索竞品站店铺（给页面「新增店铺」用，自己开/复用会话） */
async function searchShopList(keyword, pageSize = 20) {
  const kw = String(keyword || '').trim();
  if (!kw) throw new Error('请输入店铺名关键字');
  const ctx = await ensureCtx({ headless: true });
  return await searchShops(ctx, kw, pageSize);
}

/** 店铺概览统计（含带货方式拆分） */
async function getStat(ctx, shopId, fromDateCode, toDateCode) {
  const cfg = loadCfg();
  const p = `/api/v3/shop/overview/stat?shopId=${encodeURIComponent(shopId)}`
    + `&fromDateCode=${fromDateCode}&toDateCode=${toDateCode}`
    + `&PeriodType=${cfg.periodType}&_=${Date.now()}`;
  const j = await api(ctx, p);
  return j.Data || null;
}

// ---------------- 数值解析 ----------------

/** "1138.4w" → 11384000；区间值 "1000w+" / "500w-1000w" → null */
function parseAmount(str) {
  if (str === null || str === undefined) return null;
  const t = String(str).trim().replace(/,/g, '');
  if (!t || t === '--' || t === '-' || t === '0') return t === '0' ? 0 : null;
  if (/[+\-~]/.test(t)) return null;              // 区间或 "1000w+"
  const m = t.match(/^([\d.]+)\s*(万|w|W|亿)?$/);
  if (!m) return null;
  let n = parseFloat(m[1]);
  if (!isFinite(n)) return null;
  const u = m[2];
  if (u === '万' || u === 'w' || u === 'W') n *= 1e4;
  else if (u === '亿') n *= 1e8;
  return Math.round(n);
}

/** 仅判断是否精确数值（不含 + / 区间） */
function isExactAmount(str) {
  if (str === null || str === undefined) return false;
  const t = String(str).trim();
  if (!t || t === '--' || t === '-') return false;
  if (/[+\-~]/.test(t)) return false;
  return /^[\d.]+(万|w|W|亿)?$/.test(t);
}

/**
 * 区间值也给出一个估算数，用于「没插加密狗时仍能看汇总」
 * "500w-1000w" → 750 万（取中值）；"1000w+" → 1000 万（取下限）
 * 精确值直接返回自身。估算值一律通过 est 标记，不与精确值混为一谈。
 */
function parseAmountEst(str) {
  if (str === null || str === undefined) return null;
  const t = String(str).trim().replace(/,/g, '');
  if (!t || t === '--' || t === '-') return null;
  if (t === '0') return 0;
  if (isExactAmount(t)) return parseAmount(t);

  const mulOf = (u) => (u === '亿' ? 1e8 : (u ? 1e4 : 1));
  const rng = t.match(/^([\d.]+)\s*(万|w|W|亿)?\s*[-~]\s*([\d.]+)\s*(万|w|W|亿)?$/);
  if (rng) {
    const mul1 = mulOf(rng[2] || rng[4]);
    const mul2 = mulOf(rng[4] || rng[2]);
    return Math.round((parseFloat(rng[1]) * mul1 + parseFloat(rng[3]) * mul2) / 2);
  }
  const plus = t.match(/^([\d.]+)\s*(万|w|W|亿)?\+$/);
  if (plus) return Math.round(parseFloat(plus[1]) * mulOf(plus[2]));
  return null;
}

function pick(list, channel) {
  const hit = (list || []).find(x => x && x.Channel === channel);
  if (!hit) return null;
  return {
    gmv: parseAmount(hit.Value),
    est: parseAmountEst(hit.Value),
    gmvRaw: hit.Value,
    ratio: typeof hit.Ratio === 'number' ? hit.Ratio : null,
    ratioStr: hit.RatioStr || null,
    items: (hit.Items || []).map(it => ({
      channel: it.Channel,
      gmv: parseAmount(it.Value),
      est: parseAmountEst(it.Value),
      gmvRaw: it.Value,
      ratio: typeof it.Ratio === 'number' ? it.Ratio : null,
    })),
  };
}

/** 把 stat 的返回整理成一行数据 */
function shapeStat(d, shop, month) {
  const mode = d.SaleGmvDeliveryMode || [];
  const chan = d.SaleGmvChannel || [];
  const self = pick(mode, '品牌自营');
  const blogger = pick(mode, '达人推广');
  const card = pick(mode, '商品卡');
  const video = pick(chan, '视频');
  const live = pick(chan, '直播');
  const exact = isExactAmount(d.SaleGmvStr);

  const sub = (node, name) => {
    const it = (node && node.items || []).find(x => x.channel === name);
    return it ? { gmv: it.gmv, gmvRaw: it.gmvRaw, ratio: it.ratio } : null;
  };

  return {
    shop: shop.shop, brand: shop.brand, shopId: shop.shopId, month,
    exact,
    gmv: parseAmount(d.SaleGmvStr), gmvRaw: d.SaleGmvStr || null,
    // est：区间值的中值/下限估算，只在没有精确值时用于汇总
    gmvEst: parseAmountEst(d.SaleGmvStr),
    selfEst: self ? self.est : null,
    blogEst: blogger ? blogger.est : null,
    cardEst: card ? card.est : null,
    videoEst: video ? video.est : null,
    liveEst: live ? live.est : null,
    saleCount: parseAmount(d.SaleCountStr), saleCountRaw: d.SaleCountStr || null,
    price: parseAmount(d.CustomerUnitPriceStr), priceRaw: d.CustomerUnitPriceStr || null,
    goodsCount: parseAmount(d.GoodsCountStr), awemeCount: parseAmount(d.AwemeCountStr),
    liveCount: parseAmount(d.LiveCountStr), bloggerCount: parseAmount(d.BloggerCountStr),
    self: self ? { gmv: self.gmv, gmvRaw: self.gmvRaw, ratio: self.ratio, ratioStr: self.ratioStr, video: sub(self, '视频'), live: sub(self, '直播') } : null,
    blogger: blogger ? { gmv: blogger.gmv, gmvRaw: blogger.gmvRaw, ratio: blogger.ratio, ratioStr: blogger.ratioStr, video: sub(blogger, '视频'), live: sub(blogger, '直播') } : null,
    card: card ? { gmv: card.gmv, gmvRaw: card.gmvRaw, ratio: card.ratio, ratioStr: card.ratioStr } : null,
    video: video ? { gmv: video.gmv, gmvRaw: video.gmvRaw, ratio: video.ratio, ratioStr: video.ratioStr, self: sub(video, '品牌自营'), blogger: sub(video, '达人推广') } : null,
    live: live ? { gmv: live.gmv, gmvRaw: live.gmvRaw, ratio: live.ratio, ratioStr: live.ratioStr, self: sub(live, '品牌自营'), blogger: sub(live, '达人推广') } : null,
    at: Date.now(),
  };
}

// ---------------- 导出（元位精度） ----------------

/**
 * 走店铺详情页的「导出」拿 xls
 *
 * 接口只给到万位小数（1138.4w），要 11,384,283 这种元位精度只能导出。
 * 链路（实测）：GetChannelExport 先 pattern=1 预检（只返回将生成的文件名 + 消耗次数），
 * 再 pattern=0 真正建任务（返回 HistoryExportId）→ downloadv2 换 OSS 直链 → 下载。
 * 每次导出消耗 1 次额度（账号每月 7000）。
 */
// ---------------- 原始导出文件归档 ----------------
//
// 每次从竞品站下载的 xls 原样存一份，方便以后复查。
// 命名：{店铺名}_{起}-{止}.xls，放在 exports/{起}-{止}/ 下。

const EXPORT_DIR = path.join(DIR, 'exports');
const EXPORT_INDEX = path.join(EXPORT_DIR, 'index.json');

function safeFileName(s) {
  return String(s || '未命名')
    .replace(/[\\/:*?"<>|\r\n\t]/g, '_')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 90) || '未命名';
}

function loadExportIndex() {
  try {
    const j = JSON.parse(fs.readFileSync(EXPORT_INDEX, 'utf8'));
    return Array.isArray(j) ? j : (j.files || []);
  } catch (e) { return []; }
}

function saveExportIndex(list) {
  fs.mkdirSync(EXPORT_DIR, { recursive: true });
  fs.writeFileSync(EXPORT_INDEX, JSON.stringify(list.slice(-5000), null, 1), 'utf8');
  return list;
}

/**
 * 把下载到的原始 xls 落盘
 * kind: shop（店铺带货方式）/ brandGoods（品牌商品）/ brandShops（品牌旗下店铺）
 */
function saveExportFile(kind, name, from, to, buf, meta = {}) {
  try {
    const sub = `${from}-${to}`;
    const dir = path.join(EXPORT_DIR, sub);
    fs.mkdirSync(dir, { recursive: true });
    const suffix = kind === 'brandGoods' ? '_带货商品' : (kind === 'brandShops' ? '_旗下店铺' : '');
    const fn = `${safeFileName(name)}${suffix}_${from}-${to}.xls`;
    const full = path.join(dir, fn);
    fs.writeFileSync(full, buf);

    const rel = path.posix.join('exports', sub, fn);
    const list = loadExportIndex();
    const key = rel;
    const rec = {
      key, kind, name: String(name || ''), from, to,
      file: fn, rel, size: buf.length, at: Date.now(),
      exact: meta.exact === undefined ? null : !!meta.exact,
      note: meta.note || null,
    };
    const i = list.findIndex(x => x.key === key);
    if (i >= 0) list[i] = rec; else list.push(rec);
    saveExportIndex(list);
    return rec;
  } catch (e) {
    return null;   // 归档失败不影响抓取
  }
}

/** 列出归档文件（按区间倒序） */
function listExports(filter = {}) {
  let list = loadExportIndex();
  if (filter.from && filter.to) list = list.filter(x => x.from === filter.from && x.to === filter.to);
  if (filter.rangeKey) list = list.filter(x => `${x.from}-${x.to}` === filter.rangeKey);
  if (filter.kind) list = list.filter(x => x.kind === filter.kind);
  if (filter.q) {
    const q = String(filter.q).toLowerCase();
    list = list.filter(x => String(x.name).toLowerCase().includes(q));
  }
  return list.slice().sort((a, b) => (b.at || 0) - (a.at || 0));
}

/** 归档目录统计 */
function exportStats() {
  const list = loadExportIndex();
  const byRange = {};
  list.forEach(x => {
    const k = `${x.from}-${x.to}`;
    byRange[k] = byRange[k] || { rangeKey: k, files: 0, bytes: 0, at: 0 };
    byRange[k].files++;
    byRange[k].bytes += x.size || 0;
    byRange[k].at = Math.max(byRange[k].at, x.at || 0);
  });
  return {
    dir: EXPORT_DIR,
    total: list.length,
    bytes: list.reduce((a, b) => a + (b.size || 0), 0),
    ranges: Object.values(byRange).sort((a, b) => b.at - a.at),
  };
}

async function exportOne(ctx, shop, from, to, opts = {}) {
  if (!from || !to) throw new Error('导出需要明确起止日期（YYYYMMDD）');

  // 必须先建立店铺上下文，否则 GetChannelExport 会返回 603「加载异常，请刷新重试！」
  // （和 overview/stat 一样的要求；之前 stat 流程里有 warmup，纯导出流程漏了）
  try { await warmup(ctx, shop); } catch (e) { /* 预热失败也往下试，可能已预热过 */ }

  const base = `shopId=${encodeURIComponent(shop.shopId)}&fromDateCode=${from}&toDateCode=${to}`
    + `&PeriodType=10000&sortTypeGoods=0&sortTypeSales=0`;

  // 1) 预检
  await api(ctx, `/api/v3/shop/overview/GetChannelExport?${base}&pattern=1&repeatExport=true&_=${Date.now()}`);

  // 2) 执行（pattern=0 才真的建任务；repeatExport=true 才会重新生成，
  //    否则同区间已存在时会直接返回旧文件——那可能是未授权时生成的区间值）
  let exportId = 0, name = '';
  for (let i = 0; i < 3; i++) {
    const r = await api(ctx, `/api/v3/shop/overview/GetChannelExport?${base}&pattern=0&repeatExport=true&_=${Date.now()}`);
    const d = r.Data || {};
    if (d.HistoryExportId) { exportId = d.HistoryExportId; name = d.HistoryExportName || ''; break; }
    await sleep(900);
  }
  if (!exportId) throw new Error('导出任务未创建');

  // 3) 等文件生成（未生成时接口返回「文件未生成」，api() 会抛错，这里重试）
  // 最多等 75 秒。超时要报清楚原因：起止同一天（单日）竞品站多半不生成文件，
  // 以前在这里死等 82 秒、失败还整批重试一遍，就是用户看到的「卡住好久」。
  const deadline = Date.now() + (Number(opts && opts.timeoutMs) || 75000);
  let ossUrl = '';
  let waited = 0;
  for (let i = 0; Date.now() < deadline; i++) {
    const step = i < 10 ? 1200 : 2000;
    await sleep(step);
    waited += step;
    if (Date.now() >= deadline) break;
    try {
      const r = await api(ctx, `/api/v3/export/downloadv2?id=${exportId}&_=${Date.now()}`);
      if (r.Data && /^https?:/.test(r.Data)) { ossUrl = r.Data; break; }
    } catch (e) { /* 还没生成，继续等 */ }
  }
  if (!ossUrl) {
    const same = String(from) === String(to);
    throw new Error(`导出文件生成超时（${Math.round(waited / 1000)} 秒）`
      + (same ? '：单日区间这次没生成文件（偶发），重试通常能过' : '：竞品站没生成文件，请稍后重试'));
  }

  // 4) 下载（OSS 签名直链，不带 cookie）
  const res = await fetch(ossUrl, { signal: AbortSignal.timeout(60000) });
  if (!res.ok) throw new Error('下载失败 HTTP ' + res.status);
  const buf = Buffer.from(await res.arrayBuffer());

  // 原始文件归档（店铺名 + 日期）
  const saved = saveExportFile('shop', shop.shop, from, to, buf, { note: name });
  return { buf, name, exportId, from, to, saved };
}

/**
 * 店铺绑定的直播账号（对应页面上的「店铺账号」）
 * infoOtherPart 里的 BindBloggerList，长度就是「店铺数量」
 */
async function getShopAccounts(ctx, shop) {
  const { sign, ts } = parseDetail(shop.detail);
  const p = `/api/v1/shop/detail/infoOtherPart?shopid=${encodeURIComponent(shop.shopId)}`
    + `&sign=${sign || ''}&ts=${ts || ''}&_=${Date.now()}`;
  const j = await api(ctx, p);
  const list = ((j.Data || {}).BindBloggerList) || [];
  // raw 原样带出（含可能的直播时长/粉丝等字段），供「直播时长 = 绑定直播号相加 ÷ 24」计算
  return list.map(x => ({ id: String(x.BindId), name: x.BindName, raw: x }));
}

/** 直播时长字段名候选（竞品站 BindBloggerList 里的时长字段，兼容多种命名） */
const LIVE_DURATION_KEYS = [
  'LiveTime', 'LiveDuration', 'LiveHours', 'LiveHour', 'LiveTimeStr', 'DurationStr',
  'BroadcastTime', 'TotalLiveTime', 'LiveTotalTime', 'LiveTimeSec', 'LiveTimeSecond',
  'LiveCntTime', '直播时长', '直播总时长', '累计直播时长', '时长',
];

/**
 * 把单个直播号的「直播时长」值解析成小时。
 * 兼容：数字（小时或秒，>100000 判为秒）、"22天19小时25分39秒"、纯数字字符串。
 */
function parseLiveHours(v) {
  if (v == null || v === '') return null;
  if (typeof v === 'number') return v > 100000 ? v / 3600 : v;
  const t = String(v).trim().replace(/,/g, '');
  if (!t || t === '--' || t === '-') return null;
  if (t === '0') return 0;
  const d = (t.match(/([\d.]+)\s*天/) || [])[1];
  const h = (t.match(/([\d.]+)\s*小时/) || [])[1];
  const m = (t.match(/([\d.]+)\s*分/) || [])[1];
  const s = (t.match(/([\d.]+)\s*秒/) || [])[1];
  if (d || h || m || s) {
    return (d ? parseFloat(d) * 24 : 0) + (h ? parseFloat(h) : 0) + (m ? parseFloat(m) / 60 : 0) + (s ? parseFloat(s) / 3600 : 0);
  }
  if (/^-?[\d.]+$/.test(t)) { const n = parseFloat(t); return n > 100000 ? n / 3600 : n; }
  return null;
}

/** 店铺直播总时长（小时）= 各绑定直播号的直播时长相加；返回 {hours, days}（days = hours / 24） */
function sumLiveDuration(accounts) {
  let hours = null;
  for (const it of (accounts || [])) {
    const raw = it.raw || it;
    let v = null;
    for (const k of LIVE_DURATION_KEYS) {
      if (raw && raw[k] != null && raw[k] !== '') { v = parseLiveHours(raw[k]); if (v != null) break; }
    }
    if (v != null) hours = (hours == null ? 0 : hours) + v;
  }
  return hours == null ? null : { hours, days: Math.round(hours / 24 * 100) / 100 };
}

/** 解析「数据概览 · 带货方式」导出的 xls（36 列单行，金额精确到元） */
function parseExportBuf(buf) {
  const XLSX = require('xlsx');
  const wb = XLSX.read(buf, { type: 'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
  if (rows.length < 2) throw new Error('导出文件没有数据行');
  const head = rows[0].map(x => String(x == null ? '' : x).trim());
  const data = rows[1];

  const num = (v) => {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'number') return v;
    // 导出文件在未授权时也会给 "1000w+" 这类区间，绝不能 parseFloat 成 1000
    const t = String(v).trim().replace(/,/g, '');
    if (!/^-?\d+(\.\d+)?$/.test(t)) return null;
    const n = parseFloat(t);
    return isFinite(n) ? n : null;
  };
  /** 按列名取值；占比列是 "57.56%" 这种字符串，转成 0.5756 */
  const get = (name, isRatio) => {
    const i = head.indexOf(name);
    if (i < 0) return null;
    const raw = data[i];
    if (isRatio) {
      if (typeof raw === 'number') return raw;
      const t = String(raw == null ? '' : raw).replace('%', '');
      const n = parseFloat(t);
      return isFinite(n) ? n / 100 : null;
    }
    return num(raw);
  };

  return {
    self: {
      gmv: get('品牌自营销售额'), ratio: get('品牌自营销售额占比', true),
      count: get('品牌自营销量'), countRatio: get('品牌自营销量占比', true),
    },
    blogger: {
      gmv: get('达人推广销售额'), ratio: get('达人推广销售额占比', true),
      count: get('达人推广销量'), countRatio: get('达人推广销量占比', true),
    },
    card: {
      gmv: get('商品卡销售额'), ratio: get('商品卡销售额占比', true),
      count: get('商品卡销量'), countRatio: get('商品卡销量占比', true),
    },
    video: { gmv: get('视频销售额'), ratio: get('视频销售额占比', true), count: get('视频销量') },
    live: { gmv: get('直播销售额'), ratio: get('直播销售额占比', true), count: get('直播销量') },
    // 交叉口径：品牌自营/达人推广 × 视频/直播（36 列里本来就有，之前漏解析）
    selfVideo: { gmv: get('品牌自营视频销售额'), ratio: get('品牌自营视频销售额占比', true), count: get('品牌自营视频销量') },
    selfLive: { gmv: get('品牌自营直播销售额'), ratio: get('品牌自营直播销售额占比', true), count: get('品牌自营直播销量') },
    blogVideo: { gmv: get('达人推广视频销售额'), ratio: get('达人推广视频销售额占比', true), count: get('达人推广视频销量') },
    blogLive: { gmv: get('达人推广直播销售额'), ratio: get('达人推广直播销售额占比', true), count: get('达人推广直播销量') },
    headers: head,
  };
}

/** 把导出的解析结果变成一行数据（与接口版结构一致，但金额精确到元） */
function shapeExport(p, shop, from, to) {
  const self = p.self, blogger = p.blogger, card = p.card;
  // 总额 = 自营 + 达人推广 + 商品卡（三者互斥，加总即全店）
  const total = [self.gmv, blogger.gmv, card.gmv].every(v => typeof v === 'number')
    ? self.gmv + blogger.gmv + card.gmv
    : null;
  const share = (v) => (total && typeof v === 'number') ? v / total : null;
  const countOf = (a, b, c) => ([a, b, c].every(v => typeof v === 'number') ? a + b + c : null);

  return {
    shop: shop.shop, brand: shop.brand, shopId: shop.shopId,
    from, to, rangeKey: from + '-' + to,
    // 整月时保留 month 字段，方便按月视图直接查
    month: (from.endsWith('01') && to === lastDayOf(from)) ? from.slice(0, 6).replace(/(\d{4})(\d{2})/, '$1-$2') : null,
    // 只有算出总额才算精确：未授权时导出文件里也是 "1000w+"，此时 exact=false
    exact: total != null,
    source: 'export',
    gmv: total, gmvRaw: total == null ? null : String(total),
    // 销量：导出文件里各渠道都有「销量」列，之前漏存了；客单价/直播场次导出文件里没有，只能留空
    saleCount: countOf(self.count, blogger.count, card.count),
    selfCount: self.count, blogCount: blogger.count, cardCount: card.count,
    videoCount: p.video.count, liveCount: p.live.count,
    price: null, priceRaw: null,
    self: { gmv: self.gmv, gmvRaw: String(self.gmv), ratio: total ? self.gmv / total : self.ratio, count: self.count },
    blogger: { gmv: blogger.gmv, gmvRaw: String(blogger.gmv), ratio: total ? blogger.gmv / total : blogger.ratio, count: blogger.count },
    card: { gmv: card.gmv, gmvRaw: String(card.gmv), ratio: total ? card.gmv / total : card.ratio, count: card.count },
    video: {
      gmv: p.video.gmv, gmvRaw: String(p.video.gmv), ratio: share(p.video.gmv),
      self: { gmv: p.selfVideo.gmv, ratio: share(p.selfVideo.gmv) },
      blogger: { gmv: p.blogVideo.gmv, ratio: share(p.blogVideo.gmv) },
    },
    live: {
      gmv: p.live.gmv, gmvRaw: String(p.live.gmv), ratio: share(p.live.gmv),
      self: { gmv: p.selfLive.gmv, ratio: share(p.selfLive.gmv) },
      blogger: { gmv: p.blogLive.gmv, ratio: share(p.blogLive.gmv) },
    },
    at: Date.now(),
  };
}

/**
 * 批量导出抓取（元位精度）
 * 支持两种口径：ranges=[{from,to,label}]（自定义区间）或 months=['2026-09']（整月）
 */
async function syncExport(opts = {}) {
  let ctx = await ensureCtx({ headless: true });
  const shops = loadShops().filter(s => s.shopId && (!opts.shops || !opts.shops.length || opts.shops.includes(s.shop)));
  if (!shops.length) throw new Error('没有可抓的店铺（尚未匹配 shopId）');

  // 统一成区间列表
  let ranges = [];
  if (Array.isArray(opts.ranges) && opts.ranges.length) {
    ranges = opts.ranges
      .filter(r => r && r.from && r.to)
      .map(r => ({ from: String(r.from), to: String(r.to), label: r.label || `${r.from}-${r.to}` }));
  } else {
    const months = (opts.months && opts.months.length) ? opts.months : [currentMonth()];
    ranges = months.map(m => { const x = monthRange(m); return { from: x.from, to: x.to, label: m }; });
  }
  if (!ranges.length) throw new Error('没有可抓的时间区间');

  // 同比：把「去年同一区间」也排进队列，抓回来打上 isCompare 标记
  if (opts.compare) {
    const base = ranges.filter(r => !r.isCompare);
    const extra = base.map(r => {
      const p = prevYearRange(r.from, r.to);
      return { from: p.from, to: p.to, label: `${r.from}-${r.to} 去年同期`, isCompare: true, compareFor: `${r.from}-${r.to}` };
    });
    ranges = base.concat(extra);
  }

  const rows = [];
  const fails = [];

  // 断点续抓：已经有精确数据的（店铺 × 区间）直接跳过。
  // 按日补抓动辄几千个组合，中途断了重跑不该再花时间重抓。
  const skipSet = new Set();
  if (opts.skipExisting) {
    for (const row of loadRows()) {
      if (row && row.shop && row.rangeKey && row.exact !== false) skipSet.add(row.shop + '|' + row.rangeKey);
    }
  }
  let skipped = 0;
  const queue = [];
  for (const s of shops) for (const r of ranges) {
    if (r.isCompare) { queue.push({ s, r }); continue; }
    if (opts.skipExisting && skipSet.has(s.shop + '|' + (r.from + '-' + r.to))) { skipped++; continue; }
    queue.push({ s, r });
  }

  const total = queue.length;
  let done = 0;
  let qi = 0;   // 并发 worker 共用的队列游标（JS 单线程，qi++ 是原子的）
  // 竞品站对同一账号的导出会排队限流：并发 3~5 时每家从 2~5 秒一路涨到 20~30 秒，
  // 最后干脆 75 秒不出文件（2026-11-05 实测 13/83 就被拖垮）。默认单会话串行，
  // 最多放开到 2 —— 稳比快重要。
  const conc = Math.max(1, Math.min(Number(opts.conc) || 1, 2));

  // 全都被跳过（重跑已抓完的区间）：直接返回，不用开浏览器白等
  if (!total) {
    return { requested: 0, ok: 0, failed: 0, fails: [], skipped,
      ranges: ranges.map(r => r.label), compare: !!opts.compare,
      exact: true, partial: 0, mode: 'export', at: Date.now() };
  }

  // 授权失效检测：导出金额是区间值（"1000w+"）说明加密狗授权中途失效了。
  // 之前会静默存下来，用户只看到金额一列全是「—」。现在重新等一次授权再重导。
  let authDead = false;   // 本轮已判定授权失效，后续店铺不再重复白等
  const waitAuth = async (label) => {
    if (authDead) return false;
    let st = await getUsbState(ctx).catch(() => ({}));
    if (st.readTrue) return true;
    if (opts.onNeedUsb) opts.onNeedUsb(label);
    const waitMs = (Number(opts.waitAuthSec) || 300) * 1000;
    const t0 = Date.now();
    while (Date.now() - t0 < waitMs) {
      await sleep(4000);
      touch();   // 人工连加密狗可能要等几分钟，别让空闲计时把窗口关掉
      st = await getUsbState(ctx).catch(() => ({}));
      if (st.readTrue) return true;
      if (opts.onWait) opts.onWait(Math.round((Date.now() - t0) / 1000));
    }
    authDead = true;
    return false;
  };

  // 店铺账号数 / 直播时长：同一店铺在一次任务里只查一次。
  // 这是店铺维度的静态信息（绑定哪些直播号），不会因为日期变；
  // 按日补抓时几千个组合，每个组合都查一次会把耗时翻倍。
  const accCache = new Map();
  const getAcc = async (s) => {
    if (accCache.has(s.shop)) return accCache.get(s.shop);
    let v = null;
    try {
      const acc = await getShopAccounts(ctx, s);
      const live = sumLiveDuration(acc);
      v = {
        accounts: acc.length,
        accountNames: acc.map(x => x.name),
        liveHours: live ? live.hours : null,
        liveDays: live ? live.days : null,
      };
    } catch (e) { v = null; }
    accCache.set(s.shop, v);
    return v;
  };

  // 一次完整的抓取（导出 → 解析 → 补店铺账号数 + 接口经营指标）
  const attempt = async (s, r) => {
    let out = await exportOne(ctx, s, r.from, r.to);
    let parsed = parseExportBuf(out.buf);
    let row = shapeExport(parsed, s, r.from, r.to);
    if (!row.exact) {
      const ok = await waitAuth('同步过程中加密狗授权失效：请在窗口右上角点头像 /「更新」→ 选 USBKey → 连接（看不到就点界面上的「修复窗口」）');
      if (ok) {
        out = await exportOne(ctx, s, r.from, r.to);
        parsed = parseExportBuf(out.buf);
        row = shapeExport(parsed, s, r.from, r.to);
      }
      if (!row.exact) row.partial = true;   // 仍不精确 → 标记，汇总时单独报
    }
    if (r.isCompare) { row.isCompare = true; row.compareFor = r.compareFor; }
    if (!r.isCompare) {
      // 店铺账号数（「店铺数量」列）+ 直播时长（绑定直播号相加 ÷ 24）
      const acc = await getAcc(s);
      if (acc) {
        row.accounts = acc.accounts;
        row.accountNames = acc.accountNames;
        if (acc.liveHours) { row.liveHours = acc.liveHours; row.liveDays = acc.liveDays; }
      } else { row.accounts = null; }
      // 接口才有的经营指标：客单价 / 商品数 / 视频数 / 直播场次 / 达人数（导出 xls 里没有这些列）
      if (!opts.light) {
        try {
          const st = await getStat(ctx, s.shopId, r.from, r.to);
          if (st) {
            row.price = parseAmount(st.CustomerUnitPriceStr);
            row.priceRaw = st.CustomerUnitPriceStr || null;
            row.goodsCount = parseAmount(st.GoodsCountStr);
            row.awemeCount = parseAmount(st.AwemeCountStr);
            row.liveCount = parseAmount(st.LiveCountStr);
            row.bloggerCount = parseAmount(st.BloggerCountStr);
          }
        } catch (e) { /* 拿不到就留空，不影响金额主数据 */ }
      }
    }
    return row;
  };

  // 超时不代表这家店没数据，多半是站点在排队限流。绝不整批中止：
  // 记下来，整批跑完后串行补抓一次；连续超时就自动退避，给站点缓一缓。
  const timeoutQueue = [];
  let slowStreak = 0;
  const note = (m) => { try { if (opts.onNote) opts.onNote(m); } catch (e) {} };

  const worker = async () => {
    while (qi < queue.length) {
      const { s, r } = queue[qi++];
      let errMsg = null;
      try {
        touch();   // 抓取期间续期：单批动辄十几分钟，不能让它在中途被空闲计时关掉
        rows.push(await attempt(s, r));
        slowStreak = 0;
      } catch (e) {
        if (/402|重新登录/.test(e.message)) throw e;
        if (/导出文件生成超时/.test(e.message)) {
          slowStreak++;
          timeoutQueue.push({ s, r });
          errMsg = '导出超时，末尾自动补抓';
          if (slowStreak === 2) note('竞品站响应变慢（连续导出超时）：已自动降速，不会中断整批');
          await sleep(Math.min(15000, 2000 * slowStreak));
        } else {
          try {
            if (!isCtxAlive(ctx)) ctx = await ensureCtx({ headless: true });
            await sleep(900);
            rows.push(await attempt(s, r));
          } catch (e2) {
            errMsg = (e2 && e2.message) || e.message;
            fails.push({ shop: s.shop, range: r.label, err: errMsg });
          }
        }
      } finally {
        done++;
        if (opts.onItem) { try { opts.onItem(done, total, s.shop, errMsg); } catch (e) {} }
        if (opts.onProgress) opts.onProgress(done, total);
      }
    }
  };

  try {
    await Promise.all(Array.from({ length: conc }, worker));
  } finally {
    // 中途抛错也要把已抓到的写库：以前 throw 发生在写库前，13 家全白跑
    if (rows.length) upsertRows(rows);
  }

  // 超时的店在整批跑完后串行补一次（间隔 8 秒，不再并发压站点），不用手动重跑
  if (timeoutQueue.length) {
    note(`${timeoutQueue.length} 家导出超时，正在串行补抓一次 ...`);
    for (const { s, r } of timeoutQueue) {
      await sleep(8000);
      touch();
      try {
        rows.push(await attempt(s, r));
      } catch (e) {
        fails.push({ shop: s.shop, range: r.label, err: e.message });
      }
    }
    if (rows.length) upsertRows(rows);
  }
  const partialCount = rows.filter(r => r.partial).length;
  return {
    requested: total, ok: rows.length, failed: fails.length, fails: fails.slice(0, 30), skipped,
    ranges: ranges.map(r => r.label), compare: !!opts.compare,
    exact: rows.length > 0 && partialCount === 0,
    partial: partialCount,
    mode: 'export', at: Date.now(),
  };
}

/** 去年同一区间（用于同比） */
function prevYearRange(from, to) {
  const f = String(from), t = String(to);
  const py = (c) => String(Number(c.slice(0, 4)) - 1) + c.slice(4);
  return { from: py(f), to: py(t) };
}

/** 某个月的最后一天（YYYYMMDD） */
function lastDayOf(fromCode) {
  const y = Number(fromCode.slice(0, 4)), m = Number(fromCode.slice(4, 6));
  const d = new Date(y, m, 0).getDate();
  return `${y}${String(m).padStart(2, '0')}${String(d).padStart(2, '0')}`;
}

function monthRange(month) {
  const [y, m] = String(month).split('-').map(Number);
  if (!y || !m) throw new Error('月份格式应为 YYYY-MM：' + month);
  const last = new Date(y, m, 0).getDate();
  return {
    from: `${y}${String(m).padStart(2, '0')}01`,
    to: `${y}${String(m).padStart(2, '0')}${String(last).padStart(2, '0')}`,
  };
}

// ---------------- 品牌维度 ----------------

const BRANDS_FILE = path.join(DIR, 'brands.json');
const BRAND_GOODS_FILE = path.join(DIR, 'brand-goods.json');

function loadBrands() {
  try {
    const j = JSON.parse(fs.readFileSync(BRANDS_FILE, 'utf8'));
    return Array.isArray(j) ? j : (j.rows || []);
  } catch (e) { return []; }
}

function saveBrands(list) {
  fs.mkdirSync(DIR, { recursive: true });
  fs.writeFileSync(BRANDS_FILE, JSON.stringify(list, null, 1), 'utf8');
  return list;
}

function loadBrandGoods() {
  try {
    const j = JSON.parse(fs.readFileSync(BRAND_GOODS_FILE, 'utf8'));
    return Array.isArray(j) ? j : (j.rows || []);
  } catch (e) { return []; }
}

function saveBrandGoods(list) {
  fs.mkdirSync(DIR, { recursive: true });
  fs.writeFileSync(BRAND_GOODS_FILE, JSON.stringify(list, null, 1), 'utf8');
  return list;
}

// ---------------- 吊牌价库（导入外部吊牌价，按货号/商品ID 匹配） ----------------
//
// 抖音/京东/得物/识货的价格都拿不到（打码或要登录），所以吊牌价改由用户导入
// 一份「货号 或 商品ID → 吊牌价」的清单，存在本地，导出时按货号/商品ID 匹配回填。
// 吊牌价一年基本不变，建一次库可长期复用。

const PRICE_FILE = path.join(DIR, 'price-list.json');

function loadPriceList() {
  try {
    const j = JSON.parse(fs.readFileSync(PRICE_FILE, 'utf8'));
    return Array.isArray(j) ? j : (j.items || []);
  } catch (e) { return []; }
}

function savePriceList(list) {
  fs.mkdirSync(DIR, { recursive: true });
  fs.writeFileSync(PRICE_FILE, JSON.stringify({ items: list, at: Date.now() }, null, 1), 'utf8');
  return list;
}

/** 归一化货号：大写、去空格 */
function normKey(s) {
  return String(s || '').toUpperCase().replace(/[\s\u3000]/g, '').trim();
}

/** 一个货号字段可能含多个货号（如 874119319851/874118319851、88888250&8790091），拆开 */
function splitCodes(s) {
  return String(s || '').toUpperCase().split(/[/&,，、;；|]+/).map(x => x.trim()).filter(Boolean);
}

/**
 * 解析吊牌价清单
 * 支持：
 *  - 纯文本：每行「货号,吊牌价」/「货号<TAB>吊牌价」/「货号 吊牌价」/「货号,吊牌价,商品名」
 *  - xlsx/xls/csv：自动找「货号/款号/商品ID」列 + 「吊牌价/牌价/原价/市场价」列
 * @returns {Array<{code:string|null, gid:string|null, price:number, name:string|null}>}
 */
function parsePriceInput(input = {}) {
  const out = [];
  const push = (code, gid, price, name) => {
    const p = Number(String(price == null ? '' : price).replace(/[^\d.]/g, ''));
    if (!isFinite(p) || p <= 0 || p > 999999) return;
    const c = String(code == null ? '' : code).trim();
    const g = String(gid == null ? '' : gid).replace(/\.0+$/, '').trim();
    if (!c && !g) return;
    out.push({ code: c || null, gid: g || null, price: Math.round(p), name: String(name || '').trim() || null });
  };

  // 1) 纯文本
  const text = input.text;
  if (text) {
    String(text).split(/\r?\n/).forEach(line => {
      const t = line.trim();
      if (!t) return;
      const parts = t.split(/[,，\t]+|\s{2,}/).map(x => x.trim()).filter(Boolean);
      if (parts.length < 2) {
        const m = t.match(/^(.+?)\s+(\d+(?:\.\d+)?)$/);   // 「货号 吊牌价」单空格
        if (m) push(m[1].split(/\s+/)[0], null, m[2]);
        return;
      }
      // 从右往左找价格列（纯数字，10~99999）
      let price = null, priceIdx = -1;
      for (let i = parts.length - 1; i >= 0; i--) {
        const p = parts[i].replace(/[¥￥元,]/g, '');
        if (/^\d+(\.\d+)?$/.test(p)) {
          const n = Number(p);
          if (n >= 10 && n <= 99999) { price = n; priceIdx = i; break; }
        }
      }
      if (price == null) return;
      const cands = parts.filter((p, i) => i !== priceIdx && p.length >= 3);
      const rawCode = cands.find(p => /^[A-Za-z0-9\-/&.]+$/.test(p)) || cands[0] || null;
      const name = cands.find(p => p !== rawCode) || null;
      // 纯数字且 ≥12 位 → 当商品ID；否则当货号
      const isGid = !!rawCode && /^\d{12,}$/.test(rawCode);
      push(isGid ? null : rawCode, isGid ? rawCode : null, price, name);
    });
  }

  // 2) Excel / CSV
  if (input.buf) {
    const XLSX = require('xlsx');
    const wb = XLSX.read(input.buf, { type: 'buffer' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
    if (rows.length >= 2) {
      let headRow = -1, codeCol = -1, gidCol = -1, priceCol = -1, nameCol = -1;
      for (let r = 0; r < Math.min(rows.length, 6); r++) {
        const h = (rows[r] || []).map(x => String(x == null ? '' : x).trim());
        const ci = h.findIndex(x => /^(货号|款号|商品货号|编码|sku|商家编码|规格编码)$/i.test(x));
        const gi = h.findIndex(x => /^(商品id|商品编号|id)$/i.test(x));
        const pi = h.findIndex(x => /^(吊牌价|牌价|官方价|原价|市场价|参考价|价格)/.test(x));
        const ni = h.findIndex(x => /^(商品名称|商品名|名称|商品标题)/.test(x));
        if ((ci >= 0 || gi >= 0) && pi >= 0) { headRow = r; codeCol = ci; gidCol = gi; priceCol = pi; nameCol = ni; break; }
      }
      if (headRow >= 0) {
        for (let r = headRow + 1; r < rows.length; r++) {
          const row = rows[r] || [];
          push(codeCol >= 0 ? row[codeCol] : null, gidCol >= 0 ? row[gidCol] : null, row[priceCol], nameCol >= 0 ? row[nameCol] : null);
        }
      }
    }
  }

  // 去重：同 code/gid 取最后一条
  const map = new Map();
  for (const x of out) {
    const k = x.gid ? 'g:' + x.gid : 'c:' + normKey(x.code);
    map.set(k, x);
  }
  return [...map.values()];
}

/**
 * 用吊牌价清单匹配 brand-goods 里的商品
 * 优先级：商品ID(gid) 精确 → 货号(code)（支持一个商品多货号）
 */
function matchPriceList(priceItems, goods) {
  const byGid = new Map();
  const byCode = new Map();
  for (const p of priceItems) {
    if (p.gid) byGid.set(String(p.gid), p);
    if (p.code) for (const c of splitCodes(p.code)) if (!byCode.has(c)) byCode.set(c, p);
  }
  const matched = [];
  const misses = [];
  for (const g of (goods || [])) {
    let hit = null;
    if (g.gid && byGid.has(String(g.gid))) hit = byGid.get(String(g.gid));
    if (!hit && g.code) {
      for (const c of splitCodes(g.code)) { if (byCode.has(c)) { hit = byCode.get(c); break; } }
    }
    if (hit) {
      matched.push({
        brand: g.brandKey || g.brand || '', title: g.title || '', gid: g.gid || null, code: g.code || null,
        price: hit.price, hitBy: hit.gid ? 'gid' : 'code',
      });
    } else {
      misses.push({ brand: g.brandKey || g.brand || '', title: g.title || '', gid: g.gid || null, code: g.code || null });
    }
  }
  return { total: (goods || []).length, hit: matched.length, miss: misses.length, matched, misses: misses.slice(0, 50) };
}

/** 给一批商品补上吊牌价（导出/前端展示共用） */
function attachPrices(goods) {
  const items = loadPriceList();
  if (!items.length) return goods.map(g => ({ ...g, priceList: null }));
  const byGid = new Map();
  const byCode = new Map();
  for (const p of items) {
    if (p.gid) byGid.set(String(p.gid), p.price);
    if (p.code) for (const c of splitCodes(p.code)) if (!byCode.has(c)) byCode.set(c, p.price);
  }
  return (goods || []).map(g => {
    let price = null;
    if (g.gid && byGid.has(String(g.gid))) price = byGid.get(String(g.gid));
    if (price == null && g.code) {
      for (const c of splitCodes(g.code)) { if (byCode.has(c)) { price = byCode.get(c); break; } }
    }
    return { ...g, priceList: price == null ? null : price };
  });
}

/** 搜品牌（品牌库） */
async function searchBrands(ctx, keyword, pageSize = 10) {
  const p = `/api/v1/brandsearch/list?q.viewPattern=30&q.sortKey=TotalSale`
    + `&pageIndex=1&pageSize=${pageSize}&pageType=1`
    + `&q.keyword=${encodeURIComponent(keyword || '')}&_=${Date.now()}`;
  const j = await api(ctx, p);
  return ((j.Data || {}).Items || []).map(x => ({
    brandId: String(x.BrandId),
    name: x.Name,
    logo: x.Logo || null,
    cate: x.DyCname || null,
    url: x.Url || null,
    totalSale: x.TotalSale || null,
    avgPrice: x.AvgGuestPrice || null,
    shopCount: x.ShopCount || x.ShopCountStr || null,
    goodsCount: x.GoodsCount || null,
  }));
}

/**
 * 预热品牌
 *
 * 和店铺一样：没访问过 brandDetailsMainPart 就直接调 overview/stat、GetBrandShopList，
 * 会返回 603「加载异常，请刷新重试！」。sign/ts 来自品牌搜索结果的 Url。
 */
async function warmBrand(ctx, brandId, url) {
  const { sign, ts } = parseDetail(url);
  const p = `/api/v1/brand/brandDetailsMainPart?brandId=${encodeURIComponent(brandId)}`
    + `&sign=${sign || ''}&ts=${ts || ''}&_=${Date.now()}`;
  const j = await api(ctx, p);
  if (!j || !j.Data) throw new Error('品牌预热失败');
  return true;
}

/**
 * 品牌别名覆盖
 *
 * 品牌库里的主品牌名字不一定是用户输入的那个：
 * - 「NEW BALANCE」搜出来第一名是 3 家店的野品牌，真主品牌叫「新百伦」(371 家)
 * - 「On」搜出来第一名是 OnePlus/一加(795 家)，真主品牌叫「On/昂跑」
 * 这类情况在这里显式指定 brandId + 用来搜详情页签名的关键词。
 */
const BRAND_ALIAS = {
  'new balance': { id: '3773', q: '新百伦' },
  'nb': { id: '3773', q: '新百伦' },
  '新百伦': { id: '3773', q: '新百伦' },
  'on': { id: '1338462', q: '昂跑' },
  '昂跑': { id: '1338462', q: '昂跑' },
};

/** 品牌概览（自营/达人/商品卡 + 视频/直播） */
async function getBrandStat(ctx, brandId, from, to) {
  const p = `/api/v3/brand/overview/stat?brandId=${encodeURIComponent(brandId)}`
    + `&fromDateCode=${from}&toDateCode=${to}&PeriodType=10000&_=${Date.now()}`;
  const d = (await api(ctx, p)).Data || {};
  const pick = (list, ch) => {
    const hit = (list || []).find(x => x && x.Channel === ch);
    if (!hit) return null;
    return { gmv: parseAmount(hit.Value), gmvRaw: hit.Value || null, ratio: typeof hit.Ratio === 'number' ? hit.Ratio : null, ratioStr: hit.RatioStr || null };
  };
  const mode = d.SaleGmvDeliveryMode || [];
  const chan = d.SaleGmvChannel || [];
  return {
    brandId: String(brandId), from, to,
    gmv: parseAmount(d.SaleGmvStr), gmvRaw: d.SaleGmvStr || null,
    count: parseAmount(d.SaleCountStr), countRaw: d.SaleCountStr || null,
    avgPrice: parseAmount(d.CustomerUnitPriceStr), avgPriceRaw: d.CustomerUnitPriceStr || null,
    shopCount: parseAmount(d.ShopCountStr), shopCountRaw: d.ShopCountStr || null,
    goodsCount: parseAmount(d.GoodsCountStr), goodsCountRaw: d.GoodsCountStr || null,
    self: pick(mode, '品牌自营'), blogger: pick(mode, '达人推广'), card: pick(mode, '商品卡'),
    video: pick(chan, '视频'), live: pick(chan, '直播'),
    exact: parseAmount(d.SaleGmvStr) != null,
  };
}

/**
 * 品牌下的带货小店（这是「给定品牌自动发现店铺」的来源）
 *
 * 一次能拿全，不用逐家搜。默认只取前 N 页，避免 NIKE 这种 343 家的品牌拖太久。
 */
async function getBrandShops(ctx, brandId, from, to, opts = {}) {
  const maxPages = Math.min(Number(opts.maxPages) || 8, 40);
  const pageSize = Math.min(Number(opts.pageSize) || 50, 50);
  const out = [];
  let total = null;
  for (let page = 1; page <= maxPages; page++) {
    const p = `/api/v3/brand/shop/GetBrandShopList?brandId=${encodeURIComponent(brandId)}`
      + `&sort=1&order=1&fromDateCode=${from}&toDateCode=${to}&PeriodType=10000`
      + `&page=${page}&pageSize=${pageSize}&_=${Date.now()}`;
    const d = (await api(ctx, p)).Data || {};
    if (total === null) total = d.Total || 0;
    const items = d.Items || [];
    if (!items.length) break;
    items.forEach(x => {
      const si = x.ShopInfo || {};
      out.push({
        shopId: si.ShopId,
        shop: si.ShopName,
        shopType: si.ShopTypeName || null,
        detail: si.DetailUrl || null,
        score: si.ExprScore || null,
        isBrandShop: !!si.IsDyBrandFlag,
        gmv: parseAmount(x.SaleGmvStr), gmvRaw: x.SaleGmvStr || null,
        count: parseAmount(x.SaleCountStr), countRaw: x.SaleCountStr || null,
        liveGmv: parseAmount(x.LiveSaleGmvStr), liveGmvRaw: x.LiveSaleGmvStr || null,
        awemeGmv: parseAmount(x.AwemeSaleGmvStr), awemeGmvRaw: x.AwemeSaleGmvStr || null,
        cardGmv: parseAmount(x.OtherSaleGmvStr), cardGmvRaw: x.OtherSaleGmvStr || null,
      });
    });
    if (out.length >= (total || 0)) break;
    await sleep(300);
  }
  return { total: total || out.length, shops: out };
}

/** 解析「品牌详情-带货商品」导出的 xls（53 列，按销售额降序） */
function parseBrandGoods(buf) {
  const XLSX = require('xlsx');
  const wb = XLSX.read(buf, { type: 'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
  if (rows.length < 2) return [];
  const head = rows[0].map(x => String(x == null ? '' : x).trim());
  const idx = (name) => head.indexOf(name);

  const raw = (r, name) => { const i = idx(name); return i < 0 ? null : r[i]; };
  const num = (v) => {
    if (typeof v === 'number') return v;
    const t = String(v == null ? '' : v).trim().replace(/,/g, '');
    return /^-?\d+(\.\d+)?$/.test(t) ? parseFloat(t) : null;
  };
  const pct = (v) => {
    if (typeof v === 'number') return v;
    const t = String(v == null ? '' : v).replace('%', '').trim();
    const n = parseFloat(t);
    return isFinite(n) ? n / 100 : null;
  };

  return rows.slice(1).map((r, i) => {
    const title = String(raw(r, '商品名称') || '').trim();
    if (!title) return null;
    const gmvRaw = raw(r, '销售额');
    const gmv = num(gmvRaw);
    return {
      rank: i + 1,
      title,
      link: raw(r, '商品链接') || null,
      detailUrl: raw(r, '商品详情页链接') || null,
      image: raw(r, '商品图片链接') || null,
      cate: raw(r, '商品分类') || null,
      cateLeaf: raw(r, '末级类目') || null,
      code: raw(r, '商品货号') || null,
      brand: raw(r, '商品品牌') || null,
      gid: raw(r, '商品ID') || null,
      gmv, gmvRaw: gmvRaw == null ? null : String(gmvRaw),
      gmvRatio: pct(raw(r, '销售额占比')),
      cardRatio: pct(raw(r, '商品卡销售额占比')),
      selfRatio: pct(raw(r, '品牌自营销售额占比')),
      blogRatio: pct(raw(r, '达人推广销售额占比')),
      count: num(raw(r, '销量')), countRaw: raw(r, '销量') == null ? null : String(raw(r, '销量')),
      liveGmv: num(raw(r, '直播销售额')), cardGmv: num(raw(r, '商品卡销售额')),
      selfGmv: num(raw(r, '品牌自营销售额')), blogGmv: num(raw(r, '达人推广销售额')),
      orders: num(raw(r, '订单量')), views: num(raw(r, '浏览量')),
      conv: pct_from(raw(r, '转化率')),
      videos: num(raw(r, '带货视频')), lives: num(raw(r, '带货直播')), bloggers: num(raw(r, '带货达人')),
      onlineAt: raw(r, '上架时间') || null,
      shop: raw(r, '关联店铺') || null,
      shopLink: raw(r, '店铺链接') || null,
      exact: gmv != null,
    };
  }).filter(Boolean);
}

/** "0-5%" 这种区间返回 null，"3.2%" 返回 0.032 */
function pct_from(v) {
  const t = String(v == null ? '' : v).replace('%', '').trim();
  if (!t || /[-~]/.test(t)) return null;
  const n = parseFloat(t);
  return isFinite(n) ? n / 100 : null;
}

/**
 * 导出某品牌的带货商品（一次拿全量，按销售额降序，2000 行上限）
 * 参数是从页面导出的真实请求里抓的：POST + currentName/_goodList + sort:103
 */
async function exportBrandGoods(ctx, brandId, from, to, meta = {}) {
  const body = {
    brandId: Number(brandId),
    fromDateCode: from, toDateCode: to, PeriodType: 10000,
    sort: 103, order: 1, currentName: '_goodList',
    salesType: '0', bloggerType: '', avgGuestPrice: '',
  };
  const post = async (pattern, repeat) => {
    const r = await ctx.request.post(BASE + '/api/v3/brand/goods/brandPromotionListExport?_=' + Date.now(), {
      headers: { referer: BASE + '/app/', 'content-type': 'application/json' },
      data: { ...body, pattern, repeatExport: !!repeat },
    });
    return await r.json();
  };

  await post(1, false);                    // 预检
  await sleep(1200);
  let d = (await post(0, false)).Data || {};
  if (!d.HistoryExportId) {                // 已导出过 → 强制重导
    await sleep(1200);
    d = (await post(0, true)).Data || {};
  }
  if (!d.HistoryExportId) throw new Error('品牌商品导出任务未创建');
  const exportId = d.HistoryExportId;
  const name = d.HistoryExportName || '';

  let ossUrl = '';
  for (let i = 0; i < 25; i++) {
    await sleep(1800);
    const r = await ctx.request.get(`${BASE}/api/v3/export/downloadv2?id=${exportId}&_=${Date.now()}`, {
      headers: { referer: BASE + '/app/' },
    });
    const j = await r.json();
    if (j.Data && /^https?:/.test(j.Data)) { ossUrl = j.Data; break; }
  }
  if (!ossUrl) throw new Error('品牌商品导出文件生成超时');

  const res = await fetch(ossUrl, { signal: AbortSignal.timeout(120000) });
  if (!res.ok) throw new Error('下载失败 HTTP ' + res.status);
  const buf = Buffer.from(await res.arrayBuffer());

  const saved = saveExportFile('brandGoods', meta.brandName || brandId, from, to, buf, { note: name });
  return { buf, name, exportId, from, to, saved };
}

/**
 * 品牌名匹配打分（单抓 / 批量导入共用一套规则）
 *
 * - 完全同名 100 分；「单词边界」命中 85 分；没有边界命中直接排除
 *   （只做 includes 会出事：搜 On 命中 OnePlus/一加，搜 李宁 命中 李宁1990）
 * - 【】包着的名字多半是店铺自建品牌，扣 45
 * - 店铺数越多越像主品牌，log10(店数+1)*20，最多加 50
 */
function scoreBrandName(keyword, cand) {
  const raw = String(keyword || '').trim().toLowerCase();
  if (!raw) return 0;
  const nm = String(cand && cand.name || '').trim();
  const n = nm.toLowerCase();
  let v = 0;
  if (n === raw) v = 100;
  else {
    const esc = raw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const boundaryRe = new RegExp('(^|[/\\s\\-·_])' + esc + '($|[/\\s\\-·_])', 'i');
    if (!boundaryRe.test(n)) return 0;
    v = 85;
  }
  if (/[【\[]/.test(nm)) v -= 45;
  const sc = Number(String(cand.shopCount || '').replace(/[^\d]/g, '')) || 0;
  v += Math.min(50, Math.log10(sc + 1) * 20);
  return v;
}

/** 从搜索结果里挑一个最像主品牌的（没有边界命中时退回第一条，和旧行为一致） */
function pickBrand(keyword, list) {
  const arr = list || [];
  const ranked = arr
    .map(x => ({ x, v: scoreBrandName(keyword, x) }))
    .filter(o => o.v > 0)
    .sort((a, b) => b.v - a.v);
  return (ranked[0] && ranked[0].x) || arr[0] || null;
}

// ---------------- 品牌清单导入 ----------------

/** 这些词不是品牌名（表头 / 指标名），解析时直接丢掉 */
const NOT_BRAND_RE = /^(品牌|品牌名|品牌名称|brand|brandname|序号|排名|编号|备注|销售额|销售额占比|gmv|店铺数|店铺数量|商品数|商品数量|占比|分类|类目|行业|指标|合计|总计|小计|数据来源)$/i;

function looksNotBrand(s) {
  const t = String(s || '').trim();
  if (!t || t.length > 40) return true;
  if (/^[\d,.\s%+\-~]+$/.test(t)) return true;                 // 纯数字 / 金额 / 区间
  if (/^[\d,.]+\s*(万|亿|w|W)$/.test(t)) return true;
  if (NOT_BRAND_RE.test(t)) return true;
  if (/[（(]\s*\d{4}[.\-/]/.test(t)) return true;               // 含日期区间的标题行
  return false;
}

/**
 * 解析品牌清单
 *
 * 支持：
 *  - 粘贴文本：每行一个品牌，也支持「NIKE,耐克」「特步 XTEP」这种带别名，
 *    以及「NIKE=12345」直接锁定 brandId
 *  - xlsx / xls / csv：优先找「品牌」表头那一列，找不到就取每行第一段文本
 *
 * @returns {Array<{name:string, brandId:string|null, aliases:string[]}>}
 */
function parseBrandInput(input = {}) {
  const text = String(input.text || '');
  const fileBase64 = input.fileBase64 || '';
  const fileName = String(input.fileName || '');
  const rows = [];

  const push = (value, aliases) => {
    let raw = String(value == null ? '' : value).trim()
      .replace(/^["'“”]|["'“”]$/g, '')
      .replace(/^\s*\d+\s*[.、)．]\s*/, '')      // 去掉「1. 」「2、」这类序号
      .trim();
    if (!raw) return;
    let brandId = null;
    // 品牌=品牌ID / 品牌:12345
    const m = raw.match(/^(.+?)\s*[=:：]\s*(\d{3,})$/);
    if (m) { raw = m[1].trim(); brandId = m[2]; }
    if (looksNotBrand(raw)) return;
    const al = (aliases || []).map(x => String(x || '').trim()).filter(x => x && !looksNotBrand(x) && !/^\d+$/.test(x));
    rows.push({ name: raw, brandId, aliases: al });
  };

  const isXlsx = /\.(xlsx?|xlsm)$/i.test(fileName) || (!fileName && fileBase64 && fileBase64.slice(0, 8) === 'UEsDBBQA');

  if (fileBase64 && isXlsx) {
    const XLSX = require('xlsx');
    const wb = XLSX.read(Buffer.from(fileBase64, 'base64'), { type: 'buffer' });
    for (const sn of wb.SheetNames) {
      const grid = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: null, raw: false });
      if (!grid.length) continue;

      // 前 5 行里找「品牌」表头
      let col = -1, headRow = -1;
      for (let r = 0; r < Math.min(5, grid.length) && col < 0; r++) {
        const line = grid[r] || [];
        for (let c = 0; c < line.length; c++) {
          const h = String(line[c] == null ? '' : line[c]).trim();
          if (!h) continue;
          if (/^品牌(名称|名)?$/i.test(h) || /^brand(name)?$/i.test(h)) { col = c; headRow = r; break; }
        }
      }

      if (col >= 0) {
        for (let r = headRow + 1; r < grid.length; r++) {
          const line = grid[r] || [];
          const v = line[col];
          if (typeof v !== 'string') continue;
          // 同一行右侧的「英文名 / 别名」一起带上，搜不到中文名时可以再试一次
          const extra = line.filter((x, i) => i !== col && typeof x === 'string' && x.trim());
          push(v, extra.slice(0, 2));
        }
      } else {
        // 没有表头：这类表通常就是一列品牌名，取每行第一段文本
        for (const line of grid) {
          const v = (line || []).find(x => typeof x === 'string' && x.trim());
          if (v) push(v);
        }
      }
    }
  } else {
    text.split(/\r?\n/).forEach((raw) => {
      const line = raw.trim();
      if (!line) return;
      const parts = line.split(/[\t,，;；|]/).map(x => x.trim()).filter(Boolean);
      if (!parts.length) return;
      push(parts[0], parts.slice(1, 3));
    });
  }

  // 去重（归一化名）
  const seen = new Map();
  rows.forEach(r => {
    const k = shopNorm(r.name);
    if (!seen.has(k)) seen.set(k, r);
  });
  return [...seen.values()].slice(0, 300);
}

/**
 * 批量匹配品牌
 *
 * 品牌比店铺更容易错配（同名子品牌、店铺自建品牌），所以这一步只负责「给出候选」，
 * 由前端展示候选下拉让人确认后再抓，不直接写库。
 *
 * @returns {Array<{name, brandId, hit, matched, candidates, exists, err}>}
 *  hit: exact 完全同名 / near 边界命中 / fuzzy 只有模糊结果 / manual 指定了品牌ID / miss 搜不到
 */
async function matchBrands(items, opts = {}) {
  const list = (items || [])
    .map(x => (typeof x === 'string' ? { name: x } : x))
    .filter(x => x && x.name);
  if (!list.length) return [];
  const ctx = await ensureCtx({ headless: true });
  const existing = loadBrands();
  const out = new Array(list.length);
  let i = 0;
  const conc = Math.min(Number(opts.conc) || 4, 6);

  const worker = async () => {
    while (i < list.length) {
      const idx = i++;
      const row = list[idx];
      const keys = [row.name].concat(row.aliases || []).filter(Boolean);
      let cands = [];
      let usedKey = keys[0];
      try {
        for (const k of keys) {
          const r = await searchBrands(ctx, k, 12);
          if (r && r.length) { cands = r; usedKey = k; break; }
          await sleep(200);
        }
      } catch (e) {
        out[idx] = { ...row, hit: 'error', err: e.message, matched: null, candidates: [], exists: null };
        continue;
      }

      // 输入名和别名都参与打分，取最高分
      const scored = cands
        .map(c => ({ c, v: Math.max(...keys.map(k => scoreBrandName(k, c))) }))
        .sort((a, b) => b.v - a.v);

      let matched = null;
      let hit = 'miss';
      if (row.brandId) {
        matched = cands.find(c => String(c.brandId) === String(row.brandId)) || null;
        if (matched) hit = 'manual';
        else if (cands[0]) { matched = cands[0]; hit = 'fuzzy'; }
      } else if (scored.length && scored[0].v > 0) {
        matched = scored[0].c;
        hit = shopNorm(matched.name) === shopNorm(row.name) ? 'exact' : 'near';
      } else if (cands.length) {
        matched = cands[0];
        hit = 'fuzzy';
      }

      const prev = matched ? existing.find(b => String(b.brandId) === String(matched.brandId)) : null;

      out[idx] = {
        name: row.name,
        brandId: row.brandId || null,
        usedKey,
        hit,
        matched: matched ? {
          brandId: matched.brandId, name: matched.name, logo: matched.logo || null,
          shopCount: matched.shopCount, totalSale: matched.totalSale, cate: matched.cate, url: matched.url || null,
        } : null,
        candidates: cands.slice(0, 8).map(c => ({
          brandId: c.brandId, name: c.name, shopCount: c.shopCount,
          totalSale: c.totalSale, avgPrice: c.avgPrice, cate: c.cate, url: c.url,
        })),
        exists: prev ? { rangeKey: prev.rangeKey || null, goodsCount: prev.goodsCount || 0, at: prev.at || null } : null,
        err: null,
      };
    }
  };

  await Promise.all(Array.from({ length: conc }, worker));
  return out;
}

/** 抓一个品牌：概览 + 店铺 + TOP N 商品 */
async function syncBrand(opts = {}) {
  const ctx = await ensureCtx({ headless: true });
  const { from, to } = opts.from && opts.to
    ? { from: String(opts.from), to: String(opts.to) }
    : monthRange(opts.month || currentMonth());
  const topN = Math.min(Number(opts.topN) || 10, 100);
  const label = opts.brand || '';

  // 1) 搜品牌：拿 brandId，同时拿详情页的 sign/ts（后面预热要用）
  let brandId = opts.brandId ? String(opts.brandId) : null;
  let brandName = label;
  let logo = null;
  let brandUrl = null;

  if (label) {
    const aliasCfg = BRAND_ALIAS[String(label).trim().toLowerCase()];
    const list = await searchBrands(ctx, aliasCfg ? aliasCfg.q : label, 20);
    if (list.length) {
      if (aliasCfg) {
        const forced = list.find(x => x.brandId === aliasCfg.id) || list[0];
        if (!brandId) { brandId = forced.brandId; brandName = forced.name; }
        logo = forced.logo; brandUrl = forced.url;
      }
      // 品牌名匹配要打分：搜「李宁」时品牌库里既有「李宁/LINING」也有「【李宁】」这种店铺自建品牌，
      // 直接 includes 会挑中后者（店数只有 2 家，数据完全不对）。
      // 打分规则统一放在 scoreBrandName / pickBrand 里，批量导入走同一套，避免两处规则漂移。
      if (!aliasCfg) {
        const sameId = brandId ? list.find(x => String(x.brandId) === String(brandId)) : null;
        if (sameId) {
          // 指定了 brandId 且品牌库里能对上 → 用库里的正式名与签名
          if (sameId.name) brandName = sameId.name;
          logo = sameId.logo; brandUrl = sameId.url;
        } else {
          const hit = pickBrand(label, list) || list[0];
          if (!brandId) {
            brandId = hit.brandId;
            if (hit.name) brandName = hit.name;
            logo = hit.logo; brandUrl = hit.url;
          }
          // 指定了 brandId 但搜不到同 ID → 名字/签名都不动，宁可报错也不去抓别的品牌
        }
      }
    }
  }
  if (!brandId) throw new Error(`品牌库里搜不到「${label}」`);

  // 2) 预热（不做的话 stat / 店铺列表会 603「加载异常」）
  if (brandUrl) {
    try { await warmBrand(ctx, brandId, brandUrl); await sleep(400); } catch (e) { /* 继续试 */ }
  }

  // 3) 概览
  const stat = await getBrandStat(ctx, brandId, from, to);

  // 3) 旗下店铺
  const shopRes = await getBrandShops(ctx, brandId, from, to, { maxPages: opts.maxPages || 8 });

  // 4) TOP 商品
  let goods = [];
  let goodsErr = null;
  if (opts.withGoods !== false) {
    try {
      const out = await exportBrandGoods(ctx, brandId, from, to, { brandName: brandName || brandId });
      goods = parseBrandGoods(out.buf).slice(0, topN).map(g => ({
        ...g, brandKey: brandName, brandId, from, to, rangeKey: from + '-' + to, at: Date.now(),
      }));
    } catch (e) { goodsErr = e.message; }
  }

  // 5) 落盘
  const key = shopNorm(brandName);
  const brands = loadBrands();
  // 按「品牌 + 区间」定位，不能只按品牌名——否则 8 月和 9 月会互相覆盖，
  // 跑完两个月只剩一条（踩过：27 品牌 × 2 月最后只留了 27 条）
  const prev = brands.find(b => shopNorm(b.brand) === key && b.rangeKey === `${from}-${to}`);
  const rec = {
    brand: brandName,
    brandId,
    logo: logo || (prev && prev.logo) || null,
    from, to, rangeKey: from + '-' + to,
    stat,
    shopTotal: shopRes.total,
    shops: shopRes.shops.slice(0, 300),
    goodsCount: goods.length,
    goodsErr,
    at: Date.now(),
  };
  if (prev) Object.assign(prev, rec); else brands.push(rec);
  saveBrands(brands);

  if (goods.length) {
    const all = loadBrandGoods().filter(x => !(shopNorm(x.brandKey) === key && x.rangeKey === rec.rangeKey));
    saveBrandGoods(all.concat(goods));
  }

  return {
    brand: brandName, brandId, from, to,
    stat, shopTotal: shopRes.total, shops: shopRes.shops.length,
    goods: goods.length, goodsErr, exact: !!stat.exact,
  };
}

// ---------------- 店铺清单 ----------------

function loadShops() {
  try { return JSON.parse(fs.readFileSync(SHOPS_FILE, 'utf8')); } catch (e) { return []; }
}

function saveShops(list) {
  fs.mkdirSync(DIR, { recursive: true });
  fs.writeFileSync(SHOPS_FILE, JSON.stringify(list, null, 1), 'utf8');
  return list;
}

// ---------------- 导入店铺 / 品牌 ----------------

/** 名字归一化：去空格、括号、全角，统一小写，便于同名判定 */
function shopNorm(s) {
  return String(s || '')
    .replace(/[\s\u3000]/g, '')
    .replace(/[（）()【】\[\]]/g, '')
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .toLowerCase();
}

/** 宽松归一化：再抹掉「官方/正品/旗舰店」这类通用后缀 */
function shopLoose(s) {
  return shopNorm(s).replace(/官方|正品|旗舰店|专卖店|专营店|店$/g, '');
}

/**
 * 解析导入内容
 *
 * 支持三种来源：
 *  - 纯文本：每行「店铺名」或「品牌<Tab>店铺名」或「品牌,店铺名」
 *  - xlsx/xls：自动找「店铺」列和「品牌」列；没有表头就取前两列
 *  - csv：按文本处理
 */
function parseImportInput(input = {}) {
  const text = String(input.text || '');
  const fileBase64 = input.fileBase64 || '';
  const fileName = String(input.fileName || '');
  const rows = [];

  const pushRow = (brand, shop) => {
    const s = String(shop || '').trim();
    if (!s) return;
    if (looksNotShop(s)) return;
    const b = String(brand || '').trim();
    rows.push({ brand: (b && !looksNotShop(b) && b.length <= 20) ? b : null, shop: s });
  };

  const isXlsx = /\.(xlsx?|xlsm)$/i.test(fileName) || (!fileName && fileBase64 && fileBase64.slice(0, 8) === 'UEsDBBQA');

  if (fileBase64 && isXlsx) {
    const XLSX = require('xlsx');
    const buf = Buffer.from(fileBase64, 'base64');
    const wb = XLSX.read(buf, { type: 'buffer' });
    const seen = new Set();
    for (const sn of wb.SheetNames) {
      const ws = wb.Sheets[sn];
      const grid = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: false });
      if (!grid.length) continue;

      // 在前 5 行里找表头：哪一列像店铺、哪一列像品牌
      let shopCol = -1, brandCol = -1, headRow = -1;
      for (let r = 0; r < Math.min(5, grid.length); r++) {
        const line = grid[r] || [];
        for (let c = 0; c < line.length; c++) {
          const h = String(line[c] || '').trim();
          if (!h) continue;
          if (shopCol < 0 && /^店铺(名称|名)?$|^小店(名称|名)?$|^店铺名称$/i.test(h)) shopCol = c;
          if (brandCol < 0 && /品牌/i.test(h) && !/排名|序号|名次|编号|数$|个数/i.test(h)) brandCol = c;
        }
        if (shopCol >= 0) { headRow = r; break; }
      }

      if (shopCol >= 0) {
        // 品牌在表格里通常是合并单元格，只有每组首行有值 → 向下继承
        let lastBrand = null;
        for (let r = headRow + 1; r < grid.length; r++) {
          const line = grid[r] || [];
          const shop = line[shopCol];
          const rawBrand = brandCol >= 0 ? line[brandCol] : null;
          const bt = (rawBrand === null || rawBrand === undefined) ? '' : String(rawBrand).trim();
          if (bt) lastBrand = bt;
          const brand = bt || lastBrand;
          if (typeof shop === 'string' && shop.trim()) {
            const key = shopNorm(shop);
            if (!seen.has(key)) { seen.add(key); pushRow(brand, shop); }
          }
        }
      } else {
        // 没表头：只认名字里带「店」的，绝不退化成取某一列
        // （踩过：退化成 cs[1] 会把品牌名、金额、表头文字全当成店铺）
        let lastBrand2 = null;
        for (const line of grid) {
          if (!line) continue;
          const cs = line.map(x => (typeof x === 'string' ? x.trim() : ''));
          const shop = cs.find(x => /旗舰店|专卖店|专营店|官方店|店铺$/.test(x) && !looksNotShop(x));
          if (!shop) continue;
          const idx = cs.indexOf(shop);
          const own = idx > 0
            ? (cs.slice(0, idx).find(x => x && !looksNotShop(x) && !/[\d,]/.test(x)) || null)
            : null;
          if (own) lastBrand2 = own;
          const key = shopNorm(shop);
          if (seen.has(key)) continue;
          seen.add(key);
          pushRow(own || lastBrand2, shop);
        }
      }
    }
  } else {
    // 文本 / csv
    text.split(/\r?\n/).forEach((raw) => {
      const line = raw.trim();
      if (!line) return;
      let brand = null, shop = line;
      const parts = line.split(/[\t,，;；|]/).map(x => x.trim()).filter(Boolean);
      if (parts.length >= 2) {
        // 两段：哪段像店铺名就用哪段
        const shopIdx = parts.findIndex(x => /旗舰店|专卖店|专营店|官方店|店$/.test(x));
        if (shopIdx >= 0) {
          shop = parts[shopIdx];
          brand = parts.find((x, i) => i !== shopIdx) || null;
        } else { brand = parts[0]; shop = parts[1]; }
      }
      pushRow(brand, shop);
    });
  }

  // 去重（按归一化名）
  const seen = new Map();
  rows.forEach(r => {
    const k = shopNorm(r.shop);
    if (!seen.has(k)) seen.set(k, r);
  });
  return [...seen.values()];
}

function looksNotShop(s) {
  const t = String(s || '').trim();
  if (!t || t.length < 2 || t.length > 40) return true;
  // 纯数字 / 带千分位金额 / 百分比 / 区间
  if (/^[\d,.\s%+-]+$/.test(t)) return true;
  if (/^[\d,.]+\s*(万|亿|w|W)$/.test(t)) return true;
  if (/^(合计|总计|小计|汇总|品牌|店铺|序号|排名|占比|销售额|总交易|关联店铺|数据来源)/.test(t)) return true;
  if (/[（(]\s*\d{4}[.\-/]/.test(t)) return true;      // 含日期区间的标题行
  return false;
}

/**
 * 批量匹配：把名字逐个丢到竞品站搜索，判断命中情况
 *
 * hit: exact（完全同名）/ near（差「官方」之类的通用词）/ fuzzy（有结果但名字不像）/ miss（搜不到）
 */
async function matchImport(names, opts = {}) {
  const ctx = await ensureCtx({ headless: true });
  const list = (names || []).filter(x => x && x.shop);
  const cur = loadShops();
  const byNorm = new Map();
  cur.forEach(s => {
    if (s.shop) byNorm.set(shopNorm(s.shop), s);
    if (s.matchedName) byNorm.set(shopNorm(s.matchedName), s);
  });
  const idUsed = new Map();
  cur.forEach(s => { if (s.shopId) idUsed.set(s.shopId, s.shop); });

  const out = new Array(list.length);
  let i = 0, done = 0;
  const conc = Math.min(Number(opts.conc) || 8, 8);
  const tick = () => {
    done++;
    if (opts.onProgress && (done % 10 === 0 || done === list.length)) opts.onProgress(done, list.length);
  };
  const worker = async () => {
    while (i < list.length) {
      const idx = i++;
      const row = list[idx];
      const existing = byNorm.get(shopNorm(row.shop));
      if (existing && existing.shopId) {
        out[idx] = {
          ...row, hit: 'exists',
          matched: { shopId: existing.shopId, name: existing.matchedName || existing.shop, detail: existing.detail },
          candidates: [],
        };
        tick();
        continue;
      }
      try {
        const found = await searchShops(ctx, row.shop, 10);
        const exact = found.find(x => shopNorm(x.name) === shopNorm(row.shop));
        const near = found.find(x => shopLoose(x.name) === shopLoose(row.shop));
        const best = exact || near || found[0] || null;
        let hit = 'miss';
        if (exact) hit = 'exact';
        else if (near) hit = 'near';
        else if (found.length) hit = 'fuzzy';
        out[idx] = {
          ...row, hit,
          matched: best ? { shopId: best.shopId, name: best.name, detail: best.detail } : null,
          candidates: found.slice(0, 5).map(x => ({ shopId: x.shopId, name: x.name, detail: x.detail })),
          conflict: !!(best && idUsed.has(best.shopId) && idUsed.get(best.shopId) !== row.shop),
          conflictWith: best ? (idUsed.get(best.shopId) || null) : null,
        };
      } catch (e) {
        out[idx] = { ...row, hit: 'error', err: e.message, matched: null, candidates: [] };
      }
      tick();
    }
  };
  await Promise.all(Array.from({ length: conc }, worker));
  return out;
}

/** 把用户确认后的行写进店铺清单（按归一化名合并，不整表覆盖） */
function commitImport(rows) {
  const cur = loadShops();
  const byNorm = new Map(cur.map(s => [shopNorm(s.shop), s]));
  const usedIds = new Map();
  cur.forEach(s => { if (s.shopId) usedIds.set(s.shopId, s.shop); });
  let added = 0, updated = 0, skipped = 0, conflicts = 0;

  (rows || []).forEach(r => {
    if (!r || !r.shop) return;
    const k = shopNorm(r.shop);
    const prev = byNorm.get(k);

    // 没有新匹配时保留原绑定，别把已有 shopId / detail 抹掉（踩过：matchHow 被写成 unmatched）
    const m = r.matched || null;
    let keepId = m ? m.shopId : (prev ? prev.shopId : null);
    let conflictWith = null;
    // 同一个竞品店铺不能被两家绑走，否则抓取时会重复计额（安踏旗舰店 vs 安踏官方旗舰店踩过）
    if (m && m.shopId) {
      const owner = usedIds.get(m.shopId);
      if (owner && shopNorm(owner) !== k) {
        conflictWith = owner;
        keepId = null;
      }
    }
    const keepDetail = (m && m.detail) ? m.detail : (prev ? prev.detail : null);
    const keepName = (m && m.name) ? m.name : (prev ? prev.matchedName : null);
    let how;
    if (conflictWith) how = 'conflict';
    else if (m) how = (r.hit === 'exists') ? (prev && prev.matchHow ? prev.matchHow : 'kept') : r.hit;
    else how = keepId ? (prev && prev.matchHow ? prev.matchHow : 'kept') : 'unmatched';

    if (keepId) usedIds.set(keepId, String(r.shop).trim());

    const item = {
      brand: r.brand || (prev && prev.brand) || null,
      shop: String(r.shop).trim(),
      shopId: keepId || null,
      matchedName: keepName || null,
      detail: keepDetail || null,
      matchHow: how,
      importedAt: Date.now(),
    };

    if (prev) {
      // 只动导入带来的字段，其余（历史标记等）保留
      Object.assign(prev, item);
      updated++;
    } else {
      cur.push(item);
      byNorm.set(k, item);
      added++;
    }
  });

  conflicts = cur.filter(s => s.matchHow === 'conflict').length;
  saveShops(cur);
  return { total: cur.length, added, updated, skipped, conflicts, matched: cur.filter(s => s.shopId).length };
}

function loadRows() {
  let arr = [];
  try {
    const j = JSON.parse(fs.readFileSync(ROWS_FILE, 'utf8'));
    arr = Array.isArray(j) ? j : (j.rows || []);
  } catch (e) { return []; }
  // 老数据只有 month，补出 from/to/rangeKey，保证按区间查询也能命中
  arr.forEach(r => {
    if (!r) return;
    if (!r.rangeKey && r.month) {
      try {
        const x = monthRange(r.month);
        r.from = x.from; r.to = x.to; r.rangeKey = x.from + '-' + x.to;
      } catch (e) {}
    }
  });
  return arr;
}

function saveRows(rows) {
  fs.writeFileSync(ROWS_FILE, JSON.stringify(rows), 'utf8');
  return rows;
}

/** 合并写入：同 shopId+month 覆盖 */
function upsertRows(list) {
  const rows = loadRows();
  const key = (r) => r.shopId + '|' + (r.rangeKey || r.month || '');
  const map = new Map(rows.map(r => [key(r), r]));
  for (const r of list) map.set(key(r), r);
  return saveRows([...map.values()]);
}

// ---------------- 店铺名归一化 ----------------

const norm = (s) => String(s || '')
  .replace(/\s+/g, '')
  .replace(/（|）/g, m => m === '（' ? '(' : ')')
  .toUpperCase();

/** 去掉常见后缀差异，用于「官方」二字缺失的容错 */
const loose = (s) => norm(s).replace(/官方/g, '').replace(/旗舰店$/, '').replace(/专营店$/, '');

/** 给一家店找最匹配的结果 */
function bestMatch(list, want) {
  const w = norm(want);
  let hit = list.find(x => norm(x.name) === w);
  if (hit) return { hit, how: 'exact' };
  const lw = loose(want);
  hit = list.find(x => loose(x.name) === lw);
  if (hit) return { hit, how: 'loose' };
  hit = list.find(x => norm(x.name).includes(w) || w.includes(norm(x.name)));
  if (hit) return { hit, how: 'fuzzy' };
  hit = list.find(x => loose(x.name).includes(lw));
  if (hit) return { hit, how: 'loose-fuzzy' };
  return { hit: null, how: 'none' };
}

/** 批量匹配：把清单里的每行填上 shopId */
async function matchShops(opts = {}) {
  const ctx = await ensureCtx({ headless: true });
  const shops = loadShops();
  if (!shops.length) return { total: 0, matched: 0, shops };
  const conc = Math.min(Number(opts.conc) || 6, 8);

  let idx = 0;
  const run = async () => {
    while (idx < shops.length) {
      const i = idx++;
      const s = shops[i];
      if (!opts.force && s.shopId) continue;
      try {
        let list = await searchShops(ctx, s.shop, 20);
        let m = bestMatch(list, s.shop);
        // 第一次没找到，用去后缀/去「官方」的短词再试一次
        if (!m.hit) {
          const kw = String(s.shop).replace(/官方|旗舰店|专卖店|专营店/g, '').trim();
          if (kw && norm(kw) !== norm(s.shop)) {
            list = await searchShops(ctx, kw, 20);
            m = bestMatch(list, s.shop);
          }
        }
        s.matchHow = m.how;
        s.matchAt = Date.now();
        if (m.hit) { s.shopId = m.hit.shopId; s.matchedName = m.hit.name; s.detail = m.hit.detail; }
        else { s.shopId = null; s.matchedName = null; }
        if (opts.onProgress) opts.onProgress(i + 1, shops.length);
      } catch (e) {
        s.matchErr = e.message;
      }
    }
  };
  await Promise.all(Array.from({ length: conc }, run));
  saveShops(shops);
  const matched = shops.filter(s => s.shopId).length;
  return { total: shops.length, matched, missing: shops.filter(s => !s.shopId).map(s => `${s.brand}/${s.shop}`), shops };
}

// ---------------- 抓取 ----------------

/** 从详情链接里取 sign / ts */
function parseDetail(detail) {
  try {
    const q = new URLSearchParams(String(detail || '').split('?')[1] || '');
    return { sign: q.get('sign'), ts: q.get('ts') };
  } catch (e) { return {}; }
}

/** 只更新清单里的某一家（避免整体覆盖时把没参与本轮的店弄丢） */
function patchShop(shopId, patch) {
  const all = loadShops();
  const it = all.find(s => s.shopId === shopId);
  if (it) Object.assign(it, patch);
  saveShops(all);
  return it;
}

/**
 * 「预热」店铺：调详情页的 infoMainPart 建立取数上下文
 *
 * 服务端要求先访问过该店，才会下发 overview/stat（否则 603 加载异常）。
 * 整页导航约 9 秒，而这两个接口只要 0.6 秒，所以走接口预热。
 * sign 过期/失效时重新搜索一次拿新签名。
 */
async function warmup(ctx, shop) {
  const call = async (sign, ts) => {
    const p = `/api/v1/shop/detail/infoMainPart?shopid=${encodeURIComponent(shop.shopId)}&sign=${sign}&ts=${ts}&_=${Date.now()}`;
    const j = await api(ctx, p);
    if (!j || !j.Data) throw new Error('预热失败');
    return true;
  };
  const { sign, ts } = parseDetail(shop.detail);
  if (sign && ts) {
    try { return await call(sign, ts); } catch (e) { /* 签名过期，重搜 */ }
  }
  const list = await searchShops(ctx, shop.shop, 10);
  const hit = list.find(x => x.shopId === shop.shopId) || list[0];
  if (!hit) throw new Error('该店已无法搜到（可能改名或下架）');
  shop.detail = hit.detail;
  patchShop(shop.shopId, { detail: hit.detail });
  const p2 = parseDetail(hit.detail);
  return await call(p2.sign, p2.ts);
}

/**
 * 抓一批店铺 × 月份
 * shops 为空则抓清单里所有已匹配店铺
 */
async function sync(opts = {}) {
  const ctx = await ensureCtx({ headless: true });
  const usb = await getUsbState(ctx);
  const shops = loadShops().filter(s => s.shopId && (!opts.shops || !opts.shops.length || opts.shops.includes(s.shop)));
  if (!shops.length) throw new Error('没有可抓的店铺（尚未匹配 shopId）');

  const months = (opts.months && opts.months.length) ? opts.months : [currentMonth()];
  const rows = [];
  const fails = [];
  const total = shops.length * months.length;
  let done = 0;
  const conc = Math.min(Number(opts.conc) || 4, 6);

  let si = 0;
  const worker = async () => {
    while (si < shops.length) {
      const s = shops[si++];
      let warmed = false;
      try { warmed = await warmup(ctx, s); } catch (e) {
        fails.push({ shop: s.shop, month: '*', err: '预热失败: ' + e.message });
        done += months.length;
        continue;
      }
      for (const m of months) {
        const { from, to } = monthRange(m);
        try {
          const d = await getStat(ctx, s.shopId, from, to);
          if (!d) { fails.push({ shop: s.shop, month: m, err: '空数据' }); continue; }
          rows.push(shapeStat(d, s, m));
        } catch (e) {
          fails.push({ shop: s.shop, month: m, err: e.message });
          if (/402|重新登录/.test(e.message)) throw e;
        } finally {
          done++;
          if (opts.onProgress) opts.onProgress(done, total);
        }
      }
    }
  };
  await Promise.all(Array.from({ length: conc }, worker));

  if (rows.length) upsertRows(rows);
  // 注意：这里不能 saveShops(shops) —— shops 是本轮筛选后的子集，
  // 整体写回会把清单里没参与本轮的店铺全删掉（踩过）。warmup 刷新 detail 走 patchShop。
  return {
    requested: total, ok: rows.length, failed: fails.length, fails: fails.slice(0, 30),
    usb, months, exact: rows.some(r => r.exact),
    at: Date.now(),
  };
}

function currentMonth() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
}

function prevMonth(n = 1) {
  const d = new Date();
  d.setDate(1);
  d.setMonth(d.getMonth() - n);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
}

/**
 * 带授权的抓取：打开可见窗口 → 等用户连加密狗 → 同一会话里跑完全量导出
 *
 * 加密狗授权只对当前浏览器会话有效（实测关掉重开 ReadTrueData 就回 false），
 * 所以「连狗」和「抓取」必须在同一个窗口里完成，中间不能重启浏览器。
 */
async function syncWithAuth(opts = {}) {
  const ctx = await ensureCtx({ headed: true });
  let page = (ctx.pages() || []).find(p => !p.isClosed());
  if (!page) page = await ctx.newPage();
  await page.bringToFront().catch(() => {});

  const all = loadShops().filter(s => s.shopId);
  if (!all.length) throw new Error('店铺清单还没匹配，请先点「匹配店铺」');
  const probe = (opts.shops && opts.shops.length)
    ? (all.find(s => opts.shops.includes(s.shop)) || all[0])
    : all[0];

  if (!page.url().includes(probe.shopId)) {
    await page.goto(BASE + '/app/' + probe.detail, { waitUntil: 'domcontentloaded' }).catch(() => {});
    await sleep(6000);
  }

  let st = await getUsbState(ctx).catch(() => ({}));
  if (!st.readTrue) {
    if (opts.onNeedUsb) opts.onNeedUsb();
    const waitMs = (Number(opts.waitAuthSec) || 300) * 1000;
    const t0 = Date.now();
    while (Date.now() - t0 < waitMs) {
      await sleep(4000);
      touch();   // 同上：等人工授权期间保持窗口活着
      st = await getUsbState(ctx).catch(() => ({}));
      if (st.readTrue) break;
      if (opts.onWait) opts.onWait(Math.round((Date.now() - t0) / 1000));
    }
  }
  if (!st.readTrue) {
    throw new Error('未检测到加密狗授权：请在窗口右上角点头像 /「更新」→ 选 USBKey → 连接，再重试；看不到右上角就先点界面上的「修复窗口」');
  }
  if (opts.onAuthed) opts.onAuthed();
  return await syncExport(opts);
}

/** 汇总状态
 * 默认只读本地（毫秒级，不启动浏览器）；probe=1 时才真正去站点探测登录态与加密狗
 */
async function status(opts = {}) {
  const cfg = loadCfg();
  const shops = loadShops();
  const rows = loadRows();
  const out = {
    configured: !!cfg.password,
    account: cfg.account,
    shops: shops.length,
    matched: shops.filter(s => s.shopId).length,
    rows: rows.length,
    months: [...new Set(rows.map(r => r.month).filter(Boolean))].sort(),
    ranges: [...new Set(rows.map(r => r.rangeKey).filter(Boolean))].sort(),
    readTrue: null, hasKey: null, loggedIn: null,
    usbHint: '',
  };
  // 上次探测结果兜底（超过 2 小时视为过期，避免误报「已授权」）
  try {
    const c = JSON.parse(fs.readFileSync(USB_FILE, 'utf8'));
    const fresh = c && c.ts && (Date.now() - c.ts) < 2 * 3600 * 1000;
    if (fresh && typeof c.readTrue === 'boolean') out.readTrue = c.readTrue;
    if (fresh && typeof c.hasKey === 'boolean') out.hasKey = c.hasKey;
    out.usbState = c;
  } catch (e) {}
  // 最近一次抓到的数据只能说明「上次是否精确」，不代表当前浏览器会话已授权，
  // 所以单独给一个 lastExact 字段，不要拿来当 readTrue（会误报「已授权」）
  const latest = rows.reduce((a, b) => (!a || (b.at || 0) > (a.at || 0) ? b : a), null);
  if (latest && typeof latest.exact === 'boolean') {
    out.lastExact = latest.exact;
    out.lastAt = latest.at || null;
  }

  if (opts.probe) {
    try {
      const ctx = await ensureCtx({ headless: true });
      out.loggedIn = true;
      const usb = await getUsbState(ctx);
      out.readTrue = usb.readTrue;
      out.hasKey = usb.hasKey;
      fs.writeFileSync(USB_FILE, JSON.stringify({
        stage: usb.readTrue ? 'ok' : 'waiting', readTrue: usb.readTrue,
        hasKey: usb.hasKey, ts: Date.now(),
      }, null, 1));
    } catch (e) {
      out.loggedIn = false;
      out.err = e.message;
    }
  } else {
    // 不探测时，profile 目录存在就认为曾登录过
    try { out.loggedIn = fs.existsSync(path.join(ROOT, 'data', 'profiles', 'competitor')) } catch (e) {}
  }
  if (out.readTrue === false) {
    out.usbHint = '未连接加密狗：金额只能取到区间值（如 1000w+），占比仍精确。插上 U 盘后点「连接加密狗」一次即可。';
  }
  return out;
}

/**
 * 把已抓的竞品数据导出成 xlsx（对齐用户手里的「竞品交易汇总/复盘」模板字段）。
 * rows: 已筛选的店铺行（可带 .cmp 去年同期行）
 * opts: { month, from, to, brand, goods: boolean }
 * 返回 xlsx Buffer。
 *
 * 金额单位：元（整数）；占比：小数（0.1404 = 14.04%），和模板一致，可直接粘贴。
 */
function buildCompetitorExport(rows, opts = {}) {
  const XLSX = require('xlsx');
  const wb = XLSX.utils.book_new();

  const money = (v) => (typeof v === 'number' && isFinite(v) ? Math.round(v) : '');
  const pct = (v) => (typeof v === 'number' && isFinite(v) ? Math.round(v * 10000) / 10000 : '');
  const num = (v) => (typeof v === 'number' && isFinite(v) ? v : '');
  const yoy = (cur, prev) => {
    if (typeof cur !== 'number' || typeof prev !== 'number' || !prev) return '';
    return Math.round((cur / prev - 1) * 10000) / 10000;
  };

  // ---- Sheet 1：店铺明细（对齐模板「品牌→店铺」主维度，含经营指标 + 空列占位） ----
  const hasCmp = rows.some(r => r.cmp);
  // 空列：直播时长/自播单小时产出（方法待补）、备注（人工），先留表头占位，等数据齐了直接填
  const shopHeader = ['品牌', '店铺明细', '期间', '总交易金额', '自营', '达播', '达播占比',
    '商品卡', '商品卡占比', '视频', '视频占比', '直播', '直播占比',
    '销量', '客单价', '商品数', '视频数', '直播场次', '达人数', '店铺数',
    '每日直播时长', '自播单小时产出', '直播时长', '备注'];
  if (hasCmp) shopHeader.splice(4, 0, '去年同期', '同比');
  const shopBody = rows.map(r => {
    const base = [r.brand || '', r.shop || '', (r.month || r.rangeKey || ''), money(r.gmv)];
    if (hasCmp) base.push(money(r.cmp && r.cmp.gmv), yoy(r.gmv, r.cmp && r.cmp.gmv));
    base.push(
      money(r.self && r.self.gmv),
      money(r.blogger && r.blogger.gmv),
      pct(r.blogger && r.blogger.ratio),
      money(r.card && r.card.gmv),
      pct(r.card && r.card.ratio),
      money(r.video && r.video.gmv),
      pct(r.video && r.video.ratio),
      money(r.live && r.live.gmv),
      pct(r.live && r.live.ratio),
      money(r.saleCount),
      money(r.price),                 // 客单价
      num(r.goodsCount),              // 商品数
      num(r.awemeCount),              // 视频数
      num(r.liveCount),               // 直播场次
      num(r.bloggerCount),            // 达人数
      num(r.accounts),                // 店铺数（绑定的直播账号数）
      num(r.liveHours),               // 每日直播时长（小时，各绑定直播号相加）
      '',                             // 自播单小时产出（待补口径）
      num(r.liveDays),                // 直播时长（天，= 绑定直播号相加 ÷ 24）
      '',                             // 备注（手填）
    );
    return base;
  });

  // ---- Sheet 2：品牌汇总（纯金额聚合，对应模板「品牌旗舰店汇总」） ----
  const agg = new Map();
  for (const r of rows) {
    const k = (r.brand || '未分类') + '\u0000' + (r.month || r.rangeKey || '');
    let a = agg.get(k);
    if (!a) {
      a = { brand: r.brand || '未分类', period: r.month || r.rangeKey || '', shops: new Set(),
        exact: true, countOk: true, gmv: 0, self: 0, blogger: 0, card: 0, video: 0, live: 0, saleCount: 0 };
      agg.set(k, a);
    }
    a.shops.add(r.shop);
    // 金额：只要有一个是区间值（非数字），该品牌汇总就整体留空，绝不给出「看起来对其实错」的数
    const addMoney = (key, v) => {
      if (typeof v !== 'number') { a.exact = false; a[key] = null; }
      else if (a[key] !== null) a[key] += v;
    };
    addMoney('gmv', r.gmv);
    addMoney('self', r.self && r.self.gmv);
    addMoney('blogger', r.blogger && r.blogger.gmv);
    addMoney('card', r.card && r.card.gmv);
    addMoney('video', r.video && r.video.gmv);
    addMoney('live', r.live && r.live.gmv);
    // 销量独立累加，不参与「金额精确」判定：老数据没存销量，缺一个就整组留空，避免少算
    if (typeof r.saleCount !== 'number') a.countOk = false;
    else a.saleCount += r.saleCount;
  }
  const brandHeader = ['品牌', '期间', '店铺数', '总交易金额', '自营', '达播', '达播占比',
    '商品卡', '商品卡占比', '视频', '视频占比', '直播', '直播占比', '销量', '金额精度'];
  const brandBody = [...agg.values()].map(a => [
    a.brand, a.period, a.shops.size,
    money(a.gmv), money(a.self), money(a.blogger),
    pct(typeof a.gmv === 'number' && a.gmv ? a.blogger / a.gmv : null),
    money(a.card), pct(typeof a.gmv === 'number' && a.gmv ? a.card / a.gmv : null),
    money(a.video), pct(typeof a.gmv === 'number' && a.gmv ? a.video / a.gmv : null),
    money(a.live), pct(typeof a.gmv === 'number' && a.gmv ? a.live / a.gmv : null),
    money(a.countOk ? a.saleCount : null),
    a.exact ? '精确' : '含区间值(未授权)',
  ]);

  // ---- Sheet 3：TOP 商品（对齐模板「top商品」表；吊牌价按导入的吊牌价库匹配回填） ----
  let goods = [];
  if (opts.goods !== false) {
    const all = loadBrandGoods();
    const rangeKey = (opts.from && opts.to) ? opts.from + '-' + opts.to : null;
    goods = all.filter(g => {
      if (rangeKey) return g.rangeKey === rangeKey;
      if (opts.month) { const rg = monthRange(opts.month); return g.rangeKey === rg.from + '-' + rg.to; }
      return true;
    });
    if (opts.brand) {
      const bkey = shopNorm(opts.brand);
      goods = goods.filter(g => shopNorm(g.brandKey) === bkey || shopNorm(g.brand) === bkey);
    }
    goods = attachPrices(goods);   // 按导入的吊牌价库补 priceList
  }

  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([shopHeader, ...shopBody]), '店铺明细');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([brandHeader, ...brandBody]), '品牌汇总');
  if (goods.length) {
    const gHeader = ['品牌', '序号', '商品名称', '吊牌价', '商品价格', '折扣', '销售额', '销量',
      '商品卡销售额占比', '品牌自营销售额占比', '达人推广销售额占比', '关联店铺', '商品链接'];
    const withTag = new Set();   // 有吊牌价的行 → 折扣直接算数值
    const gBody = goods.slice(0, 2000).map((g, i) => {
      // 商品价格（成交均价）= 销售额 ÷ 销量
      const avg = (typeof g.gmv === 'number' && typeof g.count === 'number' && g.count > 0)
        ? Math.round(g.gmv / g.count * 100) / 100 : '';
      const tag = (typeof g.priceList === 'number' && g.priceList > 0) ? g.priceList : null;
      if (tag && avg) withTag.add(i + 2);   // Excel 行号 = 索引 + 2
      return [
        g.brandKey || g.brand || '', i + 1, g.title || '',
        tag == null ? '' : tag, avg, tag && avg ? Math.round(avg / tag * 10000) / 10000 : '',
        money(g.gmv), money(g.count),
        pct(g.cardRatio), pct(g.selfRatio), pct(g.blogRatio),
        g.shop || '', g.link || '',
      ];
    });
    const wsG = XLSX.utils.aoa_to_sheet([gHeader, ...gBody]);
    // 没匹配到吊牌价的行：折扣列写公式，你在 D 列补了价就自动 = E/D
    for (let r = 2; r <= gBody.length + 1; r++) {
      if (withTag.has(r)) continue;
      wsG['F' + r] = { t: 's', f: `IF(D${r}>0,E${r}/D${r},"")`, v: '' };
    }
    XLSX.utils.book_append_sheet(wb, wsG, 'TOP商品');
  }

  // 追加外部 sheet（如按日汇总/按日明细）：主导出「看到汇总 + 也按天」共用一份文件
  if (Array.isArray(opts.extraSheets)) {
    for (const s of opts.extraSheets) {
      if (s && s.ws) XLSX.utils.book_append_sheet(wb, s.ws, s.name);
    }
  }

  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

module.exports = {
  loadCfg, saveCfg, ensureCtx, fitWindow, close, getUsbState, searchShops, searchShopList, getStat,
  parseAmount, isExactAmount, parseAmountEst, shapeStat, monthRange, currentMonth, prevMonth,
  loadShops, saveShops, loadRows, saveRows, upsertRows, matchShops, sync, status,
  parseImportInput, matchImport, commitImport, shopNorm, shopLoose,
  searchBrands, warmBrand, getBrandStat, getBrandShops, exportBrandGoods, parseBrandGoods,
  parseBrandInput, matchBrands, scoreBrandName, pickBrand,
  saveExportFile, listExports, exportStats, EXPORT_DIR, EXPORT_INDEX,
  syncBrand, loadBrands, saveBrands, loadBrandGoods, saveBrandGoods,
  loadPriceList, savePriceList, parsePriceInput, matchPriceList, attachPrices, PRICE_FILE,
  BRANDS_FILE, BRAND_GOODS_FILE,
  exportOne, parseExportBuf, shapeExport, syncExport, syncWithAuth, prevYearRange, getShopAccounts,
  sumLiveDuration, parseLiveHours,
  buildCompetitorExport,
  DIR, SHOPS_FILE, ROWS_FILE, USB_FILE, CFG_FILE, BASE,
};
