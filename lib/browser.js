/**
 * 浏览器启动封装：每个店铺一个独立持久化 profile，登录态互不干扰
 */
const path = require('path');
const fs = require('fs');
const { chromium } = require('playwright');
const { spawn } = require('child_process');

const { APP_ROOT: ROOT } = require('./paths');
const PROFILE_ROOT = path.join(ROOT, 'data', 'profiles');

function profilePath(key = 'default') {
  const p = path.join(PROFILE_ROOT, key);
  fs.mkdirSync(p, { recursive: true });
  return p;
}

/**
 * 浏览器候选表：Chromium 内核 + 常见国产浏览器
 * 有 channel 的用 Playwright 官方渠道（最稳），否则用 executablePath 直接启动
 */
function candidates() {
  const U = process.env.USERPROFILE || '';
  const L = process.env.LOCALAPPDATA || '';
  const A = process.env.APPDATA || '';
  const PF = 'C:////Program Files';
  const PF86 = 'C:////Program Files (x86)';

  return [
    { id: 'msedge', name: 'Microsoft Edge', channel: 'msedge',
      paths: [`${PF86}\\Microsoft\\Edge\\Application\\msedge.exe`, `${PF}\\Microsoft\\Edge\\Application\\msedge.exe`] },
    { id: 'chrome', name: 'Google Chrome', channel: 'chrome',
      paths: [`${PF}\\Google\\Chrome\\Application\\chrome.exe`, `${PF86}\\Google\\Chrome\\Application\\chrome.exe`, `${L}\\Google\\Chrome\\Application\\chrome.exe`] },
    { id: 'chrome_beta', name: 'Chrome Beta', channel: 'chrome-beta',
      paths: [`${L}\\Google\\Chrome Beta\\Application\\chrome.exe`] },
    { id: 'brave', name: 'Brave', channel: 'brave',
      paths: [`${PF}\\BraveSoftware\\Brave-Browser\\Application\\brave.exe`, `${PF86}\\BraveSoftware\\Brave-Browser\\Application\\brave.exe`] },
    { id: '360se', name: '360 安全浏览器',
      paths: [`${A}\\360se6\\Application\\360se.exe`, `${PF86}\\360\\360se\\Application\\360se.exe`] },
    { id: '360chrome', name: '360 极速浏览器',
      paths: [`${L}\\360Chrome\\Chrome\\Application\\360chrome.exe`, `${PF86}\\360\\360Chrome\\Chrome\\Application\\360chrome.exe`] },
    { id: 'qqbrowser', name: 'QQ 浏览器',
      paths: [`${PF86}\\Tencent\\QQBrowser\\QQBrowser.exe`, `${PF}\\Tencent\\QQBrowser\\QQBrowser.exe`, `${L}\\Tencent\\QQBrowser\\Application\\QQBrowser.exe`] },
    { id: 'sogou', name: '搜狗浏览器',
      paths: [`${PF86}\\SogouExplorer\\SogouExplorer.exe`, `${L}\\SogouExplorer\\SogouExplorer.exe`] },
    { id: 'vivaldi', name: 'Vivaldi',
      paths: [`${L}\\Vivaldi\\Application\\vivaldi.exe`, `${PF}\\Vivaldi\\Application\\vivaldi.exe`] },
    { id: 'opera', name: 'Opera',
      paths: [`${L}\\Programs\\Opera\\opera.exe`, `${L}\\Programs\\Opera\\launcher.exe`] },
    { id: 'arc', name: 'Arc',
      paths: [`${L}\\Programs\\Arc\\Arc.exe`] },
  ];
}

/**
 * 检测本机实际安装的浏览器。只返回真实存在的，不写死名单。
 */
function detectBrowsers() {
  const isWin = process.platform === 'win32';
  const out = [];

  // 只有这些能被 Playwright 稳定驱动（官方渠道或标准 Chromium）
  // 360 / QQ / 搜狗等国产浏览器虽然是 Chromium 内核，但深度定制且内核偏旧，
  // 不支持 --remote-debugging-pipe，启动会直接失败。
  // 这些用 Playwright 原生方式启动（最稳）
  const NATIVE = ['msedge', 'chrome', 'chrome-beta', 'brave', 'chromium'];

  if (isWin) {
    for (const c of candidates()) {
      const hit = (c.paths || []).find(p => { try { return fs.existsSync(p); } catch (e) { return false; } });
      if (hit) {
        const native = NATIVE.includes(c.id);
        out.push({
          id: c.id, name: c.name, path: hit,
          useChannel: !!c.channel,
          native,
          supported: true,
          viaCdp: !native,
          reason: native ? '' : '通过 CDP 端口连接',
        });
      }
    }
  } else {
    // macOS
    const mac = [
      { id: 'chrome', name: 'Google Chrome', p: '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' },
      { id: 'msedge', name: 'Microsoft Edge', p: '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge' },
      { id: 'brave', name: 'Brave', p: '/Applications/Brave Browser.app/Contents/MacOS/Brave Browser' },
    ];
    for (const m of mac) {
      try {
        if (fs.existsSync(m.p)) {
          out.push({ id: m.id, name: m.name, path: m.p, useChannel: true, native: true, supported: true, viaCdp: false, reason: '' });
        }
      } catch (e) {}
    }
  }

  // Playwright 自带 chromium（下载过才有）
  let bundled = null;
  try { bundled = chromium.executablePath(); } catch (e) { bundled = null; }
  if (bundled && fs.existsSync(bundled)) {
    out.push({ id: 'chromium', name: 'Chromium（内置）', path: bundled, useChannel: false, native: true, supported: true, viaCdp: false, reason: '' });
  }

  return out;
}

/** 解析某个 browser id 的启动方式 */
function resolveBrowser(id) {
  const list = detectBrowsers();
  return list.find(b => b.id === id) || list[0] || null;
}

/** 读取某个会话配置的浏览器（chrome / msedge / chromium） */
function browserForProfile(key = 'default') {
  try {
    const f = path.join(ROOT, 'config', 'workers.json');
    const arr = JSON.parse(fs.readFileSync(f, 'utf8'));
    const w = Array.isArray(arr) ? arr.find(x => x.key === key) : null;
    return (w && w.browser) ? w.browser : 'chrome';
  } catch (e) {
    return 'chrome';
  }
}

const sleep = (ms) => new Promise(r => setTimeout(r, ms));

/**
 * 轻量模式：拦掉图片 / 字体 / 媒体，首屏能快几秒。
 *
 * ⚠️ 坑（2026-11-11）：风控验证码的拼图**也是 image**。全部拦掉之后，
 * 弹层会显示「图片加载失败，请刷新重试」，用户根本没有滑块可拖，
 * 只能干等到 5 分钟超时——看起来像「浏览器网很差」，其实是自己把图拦了。
 * 所以留两条活路：
 *   1) URL 带验证码特征的请求一律放行；
 *   2) 挂一个开关，waitCaptcha() 发现弹层时把它关掉并刷新验证码。
 */
// 验证码图片/脚本常挂在字节 CDN 上，URL 里未必带 captcha 字样。
// 这些域名一律放行，否则滑块拼图只渲染出半张图、滑块按钮不出现，用户「点哪里都没反应」。
const CAPTCHA_URL_RE = /captcha|verify|seccaptcha|puzzle|jigsaw|risk|security|sufei|no-?captcha|geetest|byteimg\.com|bytecdn\.com|toutiaocdn|snssdk|aweme|zijieapi|bdxigua|ucdn\.com|ixigua/i;

async function installLiteMode(page) {
  if (page.__liteMode) return;
  const state = { on: true };
  page.__liteState = state;
  await page.route('**/*', (route) => {
    const req = route.request();
    if (!state.on || CAPTCHA_URL_RE.test(req.url())) return route.continue().catch(() => {});
    const t = req.resourceType();
    if (t === 'image' || t === 'font' || t === 'media') return route.abort().catch(() => {});
    return route.continue().catch(() => {});
  }).catch(() => {});
  page.__liteMode = true;
}

/** 滑块已弹出：解除图片拦截，并让拼图/滑块控件重新加载完整 */
async function unblockCaptcha(page, log = () => {}) {
  // 第一步永远是彻底关掉图片拦截：拦截一开，滑块拼图只出半张、按钮不渲染，
  // 用户表现为「点哪里都没反应」（2026-12-18 实测）。必须先放行再重建。
  if (page.__liteState) page.__liteState.on = false;
  // 已经拦掉的资源不会自动补回来：把验证码相关请求就地重放一次。
  try {
    await page.route('**/*', (route) => {
      const u = route.request().url();
      if (CAPTCHA_URL_RE.test(u) || /\.(png|jpe?g|gif|webp|svg)(\?|$)/i.test(u)) {
        return route.continue().catch(() => {});
      }
      return route.fallback().catch(() => {});
    }).catch(() => {});
  } catch (e) {}

  let clicked = false;
  // 验证码常挂在 iframe 里，遍历所有 frame 找刷新控件：
  // 文字可能是「刷新 / 换一张 / 重新加载 / 换一个」，也可能是无字图标。
  const REFRESH_RE = /^\s*(刷新|换一张|换一个|重新加载|重试|重新获取)\s*$/;
  for (const frame of page.frames()) {
    try {
      const hit = await frame.evaluate((reSrc) => {
        const re = new RegExp(reSrc);
        const nodes = [...document.querySelectorAll('*')];
        // 1) 文字刷新按钮
        const byText = nodes.find(x => x.children.length === 0 && re.test(x.textContent || ''));
        if (byText) { byText.click(); return 'text'; }
        // 2) 常见刷新 class（含图标按钮）
        const byCls = nodes.find(x => {
          const c = String(x.className || '');
          return /(^|\s)(refresh|reload|retry)([\s_-]|$)/i.test(c)
            || /captcha[^\s]*refresh/i.test(String(x.outerHTML || '').slice(0, 300));
        });
        if (byCls) { byCls.click(); return 'class'; }
        return false;
      }, REFRESH_RE.source);
      if (hit) { clicked = true; break; }
    } catch (e) {}
  }
  // 3) 还不行就用 Playwright 选择器点容器里的刷新图标
  if (!clicked) {
    try {
      await page.locator('#captcha_container [class*="refresh"], [class*="captcha"] [class*="refresh"], [class*="reload"]')
        .first().click({ timeout: 1500 }).catch(() => {});
    } catch (e) {}
  }
  log(clicked
    ? '已解除图片拦截并刷新验证码，现在可以拖动了'
    : '已解除图片拦截（若拼图仍不完整，点弹层里的「刷新/换一张」再拖一次）');
}

/**
 * 页面上是否弹了风控验证（滑块拼图 / 安全验证）
 *
 * 罗盘的验证弹层是浮在首页上的：店铺名、数据卡片照样渲染，
 * 所以「页面看起来正常」不能说明没被拦。点击会被它吃掉（pointer events），
 * 表现成「下载明细点不动 / 导出超时」，很容易被误判成页面慢。
 */
async function hasCaptcha(page) {
  try {
    return await page.evaluate(() => {
      const el = document.querySelector('#captcha_container');
      let visible = false;
      if (el) {
        const st = getComputedStyle(el);
        visible = st.display !== 'none' && st.visibility !== 'hidden' && (el.offsetWidth > 0 || el.offsetHeight > 0);
      }
      const t = document.body ? document.body.innerText : '';
      return visible || /请完成下列验证|按住左边按钮拖动|拖动.*完成拼图|安全验证/.test(t);
    });
  } catch (e) { return false; }
}

/** 把窗口从最小化恢复、摆到屏幕中间并置顶 —— 滑块弹出来时得让人看得见 */
async function focusWindow(page) {
  try {
    const cdp = await page.context().newCDPSession(page);
    try {
      const { windowId } = await cdp.send('Browser.getWindowForTarget');
      let state = 'normal';
      try {
        const b = await cdp.send('Browser.getWindowBounds', { windowId });
        state = b.bounds && b.bounds.windowState;
      } catch (e) {}
      if (state !== 'normal') {
        try { await cdp.send('Browser.setWindowBounds', { windowId, bounds: { windowState: 'normal' } }); } catch (e) {}
      }
      try {
        const scr = await page.evaluate(() => ({ w: screen.availWidth || 1280, h: screen.availHeight || 800 }));
        const W = Math.min(1280, Math.round(scr.w * 0.86));
        const H = Math.min(880, Math.round(scr.h * 0.82));
        await cdp.send('Browser.setWindowBounds', {
          windowId,
          bounds: {
            left: Math.max(0, Math.round((scr.w - W) / 2)),
            top: Math.max(0, Math.round((scr.h - H) / 3)),
            width: W, height: H, windowState: 'normal',
          },
        });
      } catch (e) {}
    } finally { await cdp.detach().catch(() => {}); }
    await page.bringToFront().catch(() => {});
  } catch (e) { /* 窗口挪不动不影响验证本身 */ }
}

/**
 * 遇到滑块：把窗口推到前台，等人工拖完，再自动继续（不关浏览器、不放弃任务）。
 * 等待时长由 config/app.json 的 captchaWaitMin 控制（默认 5 分钟，0 = 不等直接跳过）。
 * @returns {Promise<boolean>} true = 已验证通过，调用方可以继续往下走
 */
async function waitCaptcha(page, log = () => {}, maxMs) {
  const mins = Number(require('./appCfg').loadAppCfg().captchaWaitMin);
  const budget = maxMs || (Number.isFinite(mins) ? mins : 5) * 60000;
  if (budget <= 0) return false;

  // 关键：先解除图片拦截并刷新验证码，否则拼图加载不出来，用户根本拖不动。
  await focusWindow(page);
  await unblockCaptcha(page, log);
  log(`⚠️ 检测到滑块验证：已把验证窗口切到前台，请在窗口里拖一下滑块`
    + `（最多等 ${Math.round(budget / 60000)} 分钟，通过后自动继续，不用管它）`);
  const t0 = Date.now();
  let lastLog = 0;
  while (Date.now() - t0 < budget) {
    await page.waitForTimeout(2500);
    if (!(await hasCaptcha(page))) {
      log('✓ 滑块已验证通过，继续抓取');
      return true;
    }
    if (Date.now() - lastLog > 30000) {
      lastLog = Date.now();
      log(`   仍在等待人工验证…（已等 ${Math.round((Date.now() - t0) / 1000)} 秒）`);
    }
  }
  log('✗ 等待滑块超时，这次先跳过；验证完点顶部「继续未完成」只补没抓到的店');
  return false;
}

/**
 * 按会话派生窗口尺寸
 *
 * 同一浏览器多开（比如两个会话都是 Chrome）时，UA / WebGL / 字体等指纹完全一致，
 * 只能靠窗口尺寸这类"软指纹"做区分，降低被判定为同一批自动化窗口的概率。
 * 用 key 做稳定哈希 —— 同一个会话每次启动尺寸一致，不会因随机变化显得异常。
 * 尺寸都落在 1600~1744 × 940~1052 之间，不影响罗盘页面布局与元素点击。
 */
function viewportFor(key) {
  let h = 0;
  for (let i = 0; i < String(key).length; i++) h = (h * 31 + String(key).charCodeAt(i)) >>> 0;
  return {
    width: 1600 + (h % 7) * 24,   // 1600 / 1624 / ... / 1744
    height: 940 + ((h >> 3) % 5) * 28, // 940 / 968 / ... / 1052
  };
}

/**
 * 用 CDP 端口连接第三方 Chromium 内核浏览器（360 / QQ / 搜狗 等）
 *
 * 这些浏览器不支持 Playwright 的 --remote-debugging-pipe，但**支持 --remote-debugging-port**。
 * 所以我们自己把浏览器拉起来，再用 connectOverCDP 接管。
 * 下载统一落到 data/downloads，由调用方按目录兜底识别。
 */
async function launchViaCdp(opts = {}) {
  const exe = opts.exe;
  const dir = opts.profileDir || profilePath(opts.shopKey || 'default');
  const headless = opts.headless === true;
  const dlDir = path.join(ROOT, 'data', 'downloads');
  try { fs.mkdirSync(dlDir, { recursive: true }); } catch (e) {}

  if (!exe || !fs.existsSync(exe)) throw new Error('浏览器路径不存在：' + exe);

  const port = 9200 + Math.floor(Math.random() * 700);
  const vp = viewportFor(opts.shopKey || 'default');
  const args = [
    `--remote-debugging-port=${port}`,
    `--user-data-dir=${dir}`,
    `--window-size=${vp.width},${vp.height}`,
    '--no-first-run',
    '--no-default-browser-check',
    '--disable-features=Translate',
    'about:blank',
  ];
  if (headless) args.unshift('--headless=new');
  else args.push('--window-position=80,80');   // 有头模式：给个可见位置，别挪到屏幕外（点不回来）

  const proc = spawn(exe, args, { stdio: 'ignore', windowsHide: false });

  let ready = false;
  for (let i = 0; i < 60; i++) {
    await sleep(500);
    try {
      const r = await fetch(`http://127.0.0.1:${port}/json/version`, { signal: AbortSignal.timeout(1500) });
      if (r.ok) { ready = true; break; }
    } catch (e) { /* 继续等 */ }
  }
  if (!ready) {
    try { proc.kill(); } catch (e) {}
    throw new Error('浏览器调试端口未就绪（可能被安全软件拦截）');
  }

  const browser = await chromium.connectOverCDP(`http://127.0.0.1:${port}`, { timeout: 30000 });
  const ctx = browser.contexts()[0] || await browser.newContext();

  // 国产浏览器有时会自己把标签页换掉/关掉，收敛成单页并做自愈
  let mainPage = ctx.pages()[0] || await ctx.newPage();
  for (const p of ctx.pages()) {
    if (p !== mainPage) await p.close().catch(() => {});
  }
  const ensurePage = async () => {
    if (mainPage && !mainPage.isClosed()) return mainPage;
    mainPage = await ctx.newPage();
    return mainPage;
  };

  // 让下载直接落到 downloads 目录
  try {
    for (const p of ctx.pages()) {
      const s = await ctx.newCDPSession(p).catch(() => null);
      if (s) await s.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: dlDir }).catch(() => {});
    }
  } catch (e) {}

  return {
    __cdp: true,
    _browser: browser,
    _proc: proc,
    _downloadDir: dlDir,
    pages() { return mainPage && !mainPage.isClosed() ? [mainPage] : ctx.pages(); },
    firstPage: ensurePage,
    async newPage() { return await ctx.newPage(); },
    async close() {
      try { await browser.close(); } catch (e) {}
      await sleep(400);
      try { proc.kill(); } catch (e) {}
    },
  };
}

async function launch(opts = {}) {
  const headless = opts.headless === true;
  const wantBig = opts.big === true;   // 有头时给大窗（竞品站表格宽），否则缩在右下角不挡事
  const key = opts.shopKey || 'default';
  const dir = opts.profileDir || profilePath(key);
  // 每个会话可以用不同浏览器，避免同一浏览器多开被识别
  const browserId = opts.browser || browserForProfile(key);
  // 允许在配置里直接指定 exe 路径：对方浏览器装在非标准目录、或没被自动检测到时能用。
  // 标准 Chrome / Edge 走 Playwright 原生管道；其它内核（360/QQ/搜狗等）走 CDP 端口。
  const custom = opts.exePath && fs.existsSync(opts.exePath) ? opts.exePath : null;
  let target;
  if (custom) {
    const std = /chrome\.exe|msedge\.exe|brave\.exe|chromium\.exe/i.test(custom);
    target = { id: 'custom', name: '自定义浏览器', path: custom,
      useChannel: false, native: std, supported: true, viaCdp: !std, reason: '' };
  } else {
    target = resolveBrowser(browserId);
  }
  if (!target) {
    throw new Error('本机没有可用的浏览器，请先安装 Chrome 或 Edge，或在竞品页「浏览器」里指定 exe 路径');
  }
  // 第三方内核（360/QQ/搜狗等）：走 CDP 端口方式
  if (!target.native) {
    return await launchViaCdp({ exe: target.path, profileDir: dir, headless, shopKey: key });
  }
  const launchOpts = { headless };
  if (target.useChannel && ['chrome', 'msedge', 'brave', 'chrome-beta'].includes(target.id)) {
    launchOpts.channel = target.id;
  } else if (target.path) {
    launchOpts.executablePath = target.path;
  }

  // 有头模式（headedFetch）：真窗口能显著降低被判定为自动化的概率。
  // 位置不能放到屏幕外 —— 那样任务栏里能看到、点它却没反应，用户会以为卡死（踩过）。
  // 这里先给个可见的兜底位置，起完再按真实屏幕尺寸挪到右下角（见下面的 setWindowBounds）。
  const args = [
    '--disable-blink-features=AutomationControlled',
    '--no-first-run',
    '--no-default-browser-check',
  ];
  if (!headless) args.push('--window-position=80,80', wantBig ? '--window-size=1440,900' : '--window-size=980,680');

  const ctx = await chromium.launchPersistentContext(dir, {
    ...launchOpts,
    // 有头模式（弹出窗口给人扫码/拖滑块）一律用真实窗口视口：
    // 固定 1600 视口 + 1000px 小窗会被浏览器整页等比缩小，验证码弹窗/滑块/关闭键都变得又小又难点，
    // 用户表现为「页面像张图片、点叉点不掉、滑不动」（2026-12-18 实测）。无头模式才用固定视口。
    viewport: headless ? (opts.viewport === 'auto' ? null : (opts.viewport || viewportFor(key))) : null,
    locale: 'zh-CN',
    timezoneId: 'Asia/Shanghai',
    acceptDownloads: true,
    ignoreDefaultArgs: ['--enable-automation'],
    args,
  });

  // 有头模式：把窗口挪到「屏幕右下角」，尺寸缩小，既能点开查看又不挡主界面。
  // 用 CDP 拿真实可用区域，避免硬编码坐标在不同分辨率上跑到屏幕外。
  if (!headless) {
    try {
      const p0 = ctx.pages()[0] || await ctx.newPage();
      const scr = await p0.evaluate(() => ({
        w: Math.max(screen.availWidth || 0, 800),
        h: Math.max(screen.availHeight || 0, 600),
      }));
      const W = wantBig ? Math.min(1560, Math.round(scr.w * 0.92)) : Math.min(1280, Math.round(scr.w * 0.85));
      const H = wantBig ? Math.min(960, Math.round(scr.h * 0.9)) : Math.min(860, Math.round(scr.h * 0.82));
      const cdp = await ctx.newCDPSession(p0);
      const { windowId } = await cdp.send('Browser.getWindowForTarget');
      if (wantBig) {
        // 竞品站后台是固定最小宽度布局：小屏 / Windows 125%~150% 显示缩放的笔记本上，
        // 按屏宽 92% 开的窗口会把右上角裁掉（用户头像、「更新」/ USBKey 入口点不到，
        // 人就没法连加密狗）。直接最大化，拿到屏幕能给的整个视口；
        // 页面若仍比视口宽，competitor.fitWindow() 会再补一次自适应缩放。
        try {
          await cdp.send('Browser.setWindowBounds', { windowId, bounds: { windowState: 'maximized' } });
        } catch (e) {
          // 个别浏览器不接受 maximized：回落到贴左上的大窗，比居中好一点
          await cdp.send('Browser.setWindowBounds', {
            windowId,
            bounds: { left: 0, top: 0, width: W, height: H, windowState: 'normal' },
          }).catch(() => {});
        }
      } else {
        // 小窗（抓取用）：缩在右下角，不挡主界面
        await cdp.send('Browser.setWindowBounds', {
          windowId,
          bounds: {
            left: Math.max(0, scr.w - W - 16),
            top: Math.max(0, scr.h - H - 16),
            width: W, height: H, windowState: 'normal',
          },
        });
      }
      await cdp.detach().catch(() => {});
    } catch (e) { /* 挪不动就算了，兜底位置也是可见的 */ }
  }

  await ctx.addInitScript(() => {
    try { Object.defineProperty(navigator, 'webdriver', { get: () => undefined }); } catch (e) {}
  });

  return ctx;
}

/**
 * 是否停在登录页 / 身份选择页（登录态失效时罗盘会先弹「请选择您的身份：达人/商家/机构」）
 * 这种页面标题仍像正常罗盘、没有店铺名，也没有 /login 路径，必须按内容识别，不能只看 URL。
 * @returns {{hit:boolean, by:string, url:string, title:string}}
 */
async function detectLoginPage(page) {
  try {
    const r = await page.evaluate(() => {
      const u = location.href || '';
      const t = (document.body && document.body.innerText) || '';
      const byUrl = /fxg\.jinritemai\.com\/login|\/login(\b|\/|\?)/i.test(u);
      // 身份选择登录页：有「请选择您的身份」以及 达人 / 商家 / 机构 三个入口
      const rolePage = /请选择您的身份/.test(t) && /达人/.test(t) && /商家/.test(t) && /机构/.test(t);
      // 兜底：扫码登录/手机登录表单（但不是首页数据页）
      const formPage = /扫码登录|手机号登录|验证码登录/.test(t) && !/成交概览|经营概况|成交金额|店铺排行/.test(t);
      const hit = byUrl || rolePage || formPage;
      return { hit, by: byUrl ? 'url' : (rolePage ? 'role-page' : (formPage ? 'login-form' : '')), url: u, title: document.title || '' };
    });
    return r || { hit: false, by: '', url: '', title: '' };
  } catch (e) { return { hit: false, by: '', url: '', title: '' }; }
}
async function isLoginPage(page) {
  const r = await detectLoginPage(page);
  return !!r.hit;
}

module.exports = { launch, launchViaCdp, profilePath, browserForProfile, detectBrowsers, resolveBrowser, hasCaptcha, waitCaptcha, focusWindow, installLiteMode, unblockCaptcha, detectLoginPage, isLoginPage, ROOT, PROFILE_ROOT };
