/**
 * 罗盘导出抓取引擎
 * 通过页面「下载明细 → 下载当前明细」获取官方 Excel，避免接口风控
 */
const fs = require('fs');
const path = require('path');
const { launch, hasCaptcha, waitCaptcha, installLiteMode, isLoginPage, detectLoginPage } = require('./browser');
const { loadAppCfg } = require('./appCfg');
const { APP_ROOT: ROOT } = require('./paths');
const lock = require('./profileLock');
const shopSwitch = require('./shopSwitch');
const { setDateRange } = require('./datePicker');
const { waitNetIdle, waitFile, clickMenuItem } = require('./wait');

const SALES_URL = 'https://compass.jinritemai.com/shop/business-part';
const HOME_URL = 'https://compass.jinritemai.com/shop';
const DL_DIR = path.join(ROOT, 'data', 'downloads');
// 2026-11-24：原来用 includes 互相包含判断「是不是同一家店」。店铺名有公共前缀
// （ASICS亚瑟士…）时只要一家的名字是另一家的子串就会误判成同一家，跳过切店直接抓上家数据。
// 实测事故：鞋服店 2026-10-25~11-23 共 30 天成交数据全部等于官方旗舰店。
// 改成归一化（去空格/括号、转小写）后严格相等。
const normShop = (s) => String(s || '').replace(/\s+/g, '').replace(/[（）()]/g, '').toLowerCase();
const sameShop = (a, b) => { const x = normShop(a), y = normShop(b); return !!x && !!y && x === y; };

// 日期档位（罗盘固定档，不支持任意区间，故用近7/近30天覆盖后在本地过滤）
const RANGE_DT = { '7d': 21, '30d': 23, '1d': 2 };

fs.mkdirSync(DL_DIR, { recursive: true });

async function pageReady(page, keyword) {
  try {
    const t = await page.evaluate(() => document.body ? document.body.innerText.slice(0, 8000) : '');
    if (!t) return false;
    if (/获取菜单失败|请登录|扫码登录/.test(t)) return false;
    // 罗盘首页会灰度换版：老版是「成交概览 / 成交金额」，新版叫「经营概况」。
    // 只认老文案会导致新版账号永远判「首页没出数」，6 个会话全部建立失败（2026-10-30 踩过）
    return keyword ? t.includes(keyword) : /成交概览|全店成交分析|成交金额|经营概况|店铺排行/.test(t);
  } catch (e) { return false; }
}

/**
 * 抓取一次导出
 * @param {object} opt { range: '7d'|'30d', shopName?: 目标店铺, log: fn }
 * @returns {{file, filename, shop}}
 */
// ---- 下载接收器（同一个 page 复用，避免重复监听造成重复保存）----
const sinks = new WeakMap();
function getSink(page) {
  if (sinks.has(page)) return sinks.get(page);
  const st = { file: null, filename: null, active: false, waiters: [], epoch: 0, saved: 0, clickAt: 0 };
  page.on('download', async (d) => {
    if (!st.active) return;
    // 2026-11-30 事故：上一家店点「下载」后罗盘要 20 秒才出文件，这期间已经切到下一家，
    // 迟到的文件被下一家当成自己的（官方旗舰拿到运动专卖的数据，后面五家全部错位一位）。
    // 判定：只认「本轮点过下载之后」落地的文件；clickAt 之前到达的一律是上一家的残留。
    if (!st.clickAt || Date.now() < st.clickAt) return;
    // 2026-11-25 事故：一次抓取里点「下载当前明细」因菜单动画重试会触发多次下载，
    // 这些 download 事件异步排队；下一家店 fetch 开始后，上一家的迟到事件仍会写 st.file，
    // 导致「运动专卖店拿到跑步旗舰的文件」。用 epoch 锁定：每次 fetch 领一个递增号，
    // 只有本轮 epoch 且尚未收到过文件（saved）的事件才算数，锁死后后续事件一律丢弃。
    const mine = st.epoch;
    if (st.saved === mine) return;
    try {
      const name = d.suggestedFilename() || `export_${Date.now()}.xlsx`;
      // 罗盘导出的文件名不含店铺名（如「抖音电商罗盘-成交分析-20260929-20261028.xlsx」），
      // 多个会话并发抓不同店铺但相同区间时会取到同一个名字，互相覆盖 + 互相删，
      // 表现为 ENOENT，更糟的情况是解析到别人店铺的数据。落盘时加唯一前缀规避。
      // 前缀刻意只用小写字母：文件名会被用来推断数据日期，混进数字可能被误认成 20xx 年份。
      const uniq = 'p' + Array.from({ length: 8 }, () => String.fromCharCode(97 + Math.floor(Math.random() * 26))).join('');
      const p = path.join(DL_DIR, `${uniq}__${name}`);
      await d.saveAs(p);
      // saveAs 是异步的：期间可能已进入下一轮。只有仍是本轮才写入，绝不覆盖下一家的文件。
      if (st.active && st.epoch === mine && st.saved !== mine) {
        st.file = p;
        st.filename = name;
        st.saved = mine;   // 本轮已收到，锁死
      }
    } catch (e) { /* ignore */ }
    if (st.epoch === mine) {
      const ws = st.waiters; st.waiters = [];
      ws.forEach((fn) => fn());
    }
  });
  sinks.set(page, st);
  return st;
}

/**
 * 打开一个可复用的导出会话。
 * 整批店铺共用一个浏览器，省掉每个店铺重新启动 + 重新进首页的开销（约 15~20 秒/店）。
 */
async function openExportSession(shopKey = 'default', log = () => {}) {
  const release = await lock.acquire('抓取:' + shopKey, 900000, shopKey);
  let ctx = null;
  try {
    ctx = await launch({ headless: !loadAppCfg().headedFetch, shopKey });
    const page = ctx.firstPage ? await ctx.firstPage() : (ctx.pages()[0] || await ctx.newPage());
    getSink(page);   // 先挂上接收器

    // 拦掉图片/字体/媒体省首屏时间；验证码图片例外（见 browser.js 的 installLiteMode）
    await installLiteMode(page);

    log('打开罗盘首页');
    await page.goto(HOME_URL, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    let ok = false;
    for (let i = 0; i < 10; i++) {
      // 首页的「成交金额」要等接口返回，头几秒是骨架屏。
      // 别一上来就 reload —— reload 会把加载计时清零，越 reload 越等不到，
      // 最后被误判成「登录态失效」（实测踩过：48 秒后报需要重新扫码，其实登录正常）
      await page.waitForTimeout(i === 0 ? 3500 : 1800);
      // 停在登录页 / 身份选择页（「请选择您的身份」）立刻判登录失效，别白等 10 轮再误报超时
      if (await isLoginPage(page)) {
        const err = new Error('登录态失效，需要重新扫码登录');
        err.code = 'LOGIN_REQUIRED';
        throw err;
      }
      if (await pageReady(page)) { ok = true; break; }
      // 每一轮都先判滑块：被挡住时数字永远出不来，闷等 10 轮 + 反复 reload
      // 会白耗十几分钟，界面上看起来就是「卡死不动」（2026-11-02 踩过）
      if (await hasCaptcha(page)) {
        // 不再直接判死：把窗口推到前台等人工拖，通过后接着等出数（整批任务不中断）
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
      // 风控滑块优先报：它会让点击全部被吃掉，表现成「页面一直没出数」
      if (await hasCaptcha(page)) {
        const err = new Error('罗盘弹出了滑块验证，需要人工拖一下（该会话已暂停）');
        err.code = 'CAPTCHA_REQUIRED';
        throw err;
      }
      // 别把「加载超时」一律说成「登录失效」：多开会话时首页经常 40 秒都出不了数，
      // 之前 6 个会话里 5 个报「需要重新扫码」，其实登录都是好的（2026-10-30 实测）
      const url = page.url() || '';
      const lp = await detectLoginPage(page);
      const loginStuck = lp.hit || /\/login/i.test(url);
      const err = new Error(loginStuck
        ? (lp.by === 'role-page' ? '登录态失效（停在请选择身份的登录页），需要重新扫码登录' : '登录态失效，需要重新扫码登录')
        : '罗盘首页加载超时（40 秒没出数），不是登录失效；多为同时开的会话太多或网络慢');
      err.code = loginStuck ? 'LOGIN_REQUIRED' : 'LOAD_TIMEOUT';
      throw err;
    }
    await page.waitForTimeout(1200);   // 等顶部店铺切换入口渲染完（多开时更慢）
    const curShop = await shopSwitch.currentShop(page).catch(() => null);
    return {
      page,
      currentShop: curShop,
      close: async () => {
        if (ctx) await ctx.close().catch(() => {});
        release();
      },
    };
  } catch (e) {
    if (ctx) await ctx.close().catch(() => {});
    release();
    throw e;
  }
}

/** 在下载目录里找 since 之后最新生成的 Excel（CDP 模式下下载事件可能不触发） */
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

/**
 * 等「下载明细」入口出现。
 * 交易页 toolbar 是懒渲染的，不同浏览器/机器快慢差异很大，
 * 不能一次查询就判定「没有」。
 */
async function waitDownloadEntry(page, timeoutMs = 25000, log = () => {}) {
  const deadline = Date.now() + timeoutMs;
  let round = 0;
  while (Date.now() < deadline) {
    round++;
    let loc = page.locator('.aurora-dropdown-trigger').filter({ hasText: '下载' }).first();
    if (await loc.count().catch(() => 0)) return loc;

    loc = page.getByText('下载明细', { exact: true }).first();
    if (await loc.count().catch(() => 0)) return loc;

    loc = page.getByText('下载明细', { exact: false }).first();
    if (await loc.count().catch(() => 0)) return loc;

    if (round === 4) log('  等待「下载明细」入口渲染 ...');
    await page.waitForTimeout(400);
  }
  throw new Error(`等了 ${Math.round(timeoutMs / 1000)} 秒仍未出现「下载明细」入口`);
}

/**
 * 确保当前会话处在目标店铺。
 *
 * 顶部的「切换数据视角」是全局导航，首页 / 交易页 / 商品页 / 直播页都点得开
 * （shopSwitch 用文本定位，不再依赖早期那套不稳定的 class）。
 * openExportSession() 本来就是从首页建会话，以前切换前又无条件 goto 一次首页，
 * 等于刚进首页再进一次；批量抓 15 个店时每店白耗 5~10 秒。
 *
 * 现在一律先在当前页直接切，成功就完事；只有当前页确实打不开切换面板，
 * 才回首页重试一次（兼容老版罗盘「交易页面板打不开」的情况），不影响可靠性。
 */
async function ensureShop(page, wantShop, log) {
  if (!wantShop) return await shopSwitch.currentShop(page);
  // 2026-11-25：用强校验判断「是否已在目标店」——页面上若同时残留两个店名，
  // 旧的 currentShop 只取第一个会误判成已在本店、跳过切店，把上家数据写进本家。
  let v = await shopSwitch.verifyShop(page, wantShop, undefined, log);
  if (v.ok) return v.current || wantShop;
  let cur = v.current || await shopSwitch.currentShop(page);
  if (v.reason) log(`  店铺核对未通过（${v.reason}），执行切店`);

  for (let attempt = 0; attempt < 2; attempt++) {
    log(`切换店铺：${cur || '未知'} → ${wantShop}${attempt ? '（回首页重试）' : ''}`);
    try {
      const r = await shopSwitch.switchTo(page, wantShop, undefined, log);
      // switchTo 内部已用 verifyShop 强校验；这里再兜一道，双重确认
      if (r.ok) {
        const after = await shopSwitch.verifyShop(page, wantShop, undefined, log);
        if (after.ok) { log(`已切换至 ${after.current || r.current}`); return after.current || r.current; }
        cur = after.current || r.current;
        log(`  切后复核未通过（${after.reason}），继续重试`);
      } else {
        cur = r.current || cur;
      }
    } catch (e) {
      // 滑块验证挡着：重试多少次都点不动，直接抛给上层去提示「打开窗口验证」
      if (e.code === 'CAPTCHA_REQUIRED') throw e;
      log('切换出错：' + e.message);
    }
    if (attempt === 0) {
      log('当前页没能切换，回首页再试一次');
      await page.goto(HOME_URL, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
      for (let i = 0; i < 10; i++) {
        await page.waitForTimeout(1200);
        v = await shopSwitch.verifyShop(page, wantShop, undefined, log);
        if (v.ok) return v.current || wantShop;
        cur = await shopSwitch.currentShop(page) || cur;
        if (cur) break;
      }
    }
  }
  throw new Error(`切换店铺失败或店名不符，当前仍是「${cur || '未知'}」`);
}

/**
 * 导出单个店铺的成交明细
 * @param {object} opt { range, shopName, shopKey, log, page }  —— 传 page 表示复用已有会话
 */
async function fetchExport(opt = {}) {
  const range = opt.range || '30d';
  const log = opt.log || (() => {});
  const wantShop = opt.shopName || null;
  const dt = RANGE_DT[range] || 23;
  const reuse = !!opt.page;

  let owned = null;
  let page = opt.page;
  let sink = null;

  try {
    if (!reuse) {
      owned = await openExportSession(opt.shopKey || 'default', log);
      page = owned.page;
    }
    sink = getSink(page);
    sink.epoch = (sink.epoch || 0) + 1;   // 领本轮唯一号，只有本轮的下载事件算数
    sink.clickAt = 0;                      // 还没点下载：这期间到的文件都是上家残留，一律丢弃
    sink.saved = 0;                        // 本轮尚未收到文件
    sink.active = true;
    sink.file = null;
    sink.filename = null;

    // 1) 切到目标店铺视角
    const actualShop = await ensureShop(page, wantShop, log);
    if (sameShop(actualShop, wantShop)) log(`当前已是目标店铺：${actualShop || wantShop}`);

    // 2) 进交易分析页
    const url = `${SALES_URL}?date_type=${dt}`;
    log(`打开交易分析页（${range}，date_type=${dt}）`);
    await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});

    let ready2 = false;
    for (let i = 0; i < 10; i++) {
      await page.waitForTimeout(i === 0 ? 1500 : 1800);
      if (await pageReady(page, '成交概览') || await pageReady(page)) { ready2 = true; break; }
      // 别每轮都 reload：reload 会把加载计时清零，慢的时候越刷越等不到（和首页同一个坑）
      if (i >= 2) await page.reload({ waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    }
    if (!ready2) {
      if (await hasCaptcha(page)) {
        const err = new Error('罗盘弹出了滑块验证，需要人工拖一下（该会话已暂停）');
        err.code = 'CAPTCHA_REQUIRED';
        throw err;
      }
      throw new Error('交易分析页加载失败');
    }

    // 2.5 自定义日期（可选）。不传 start 就沿用近7/近30天档位
    //     交易页的「自定义」tab 可弹双月区间日历，选同一天即单日
    if (opt.start) {
      const label = opt.end && opt.end !== opt.start ? `${opt.start} ~ ${opt.end}` : opt.start;
      log(`设置日期：${label}`);
      const dr = await setDateRange(page, {
        start: opt.start, end: opt.end, kind: 'sales',
        // 结束日不可选 = 罗盘这天还没出数，自动把区间收到最大可选日，别让整批任务全挂
        clampEnd: true,
        log: (m) => log('  ' + m),
      });
      if (!dr.ok) throw new Error(`日期设置失败：${dr.msg}`);
      log(`  ✓ ${dr.msg}`);
      // 导出是罗盘服务端按「页面当前日期」生成文件，只要日期已提交、KPI 请求回来即可，
      // 不必等表格画完（原来写死 6 秒，是单次抓取里最大的一笔空等）
      await waitNetIdle(page, { quiet: 350, max: 3000, min: 600 });
    }

    log('页面就绪，定位下载入口');
    // 原来这里再盲等 2 秒；waitDownloadEntry 本身就会轮询等入口渲染

    // 3) 展开「下载明细」下拉（等它渲染出来，不同浏览器快慢差异很大）
    const trigger = await waitDownloadEntry(page, 25000, log);

    // 点下载前打时间戳：只有这一刻之后落地的文件才算本店导出。
    // 之前到的是上一家店还没生成完的文件（罗盘导出要 10~20 秒），必须丢掉。
    sink.clickAt = Date.now();
    const clickAt = sink.clickAt;
    let opened = false;
    for (let attempt = 0; attempt < 4 && !opened; attempt++) {
      await page.keyboard.press('Escape').catch(() => {});
      await page.waitForTimeout(200);
      await page.evaluate(() => window.focus()).catch(() => {});
      await trigger.scrollIntoViewIfNeeded().catch(() => {});
      // 重试时用 force：入口被面板/遮罩压住时普通点击会一路等到超时
      await trigger.click({ timeout: 6000, force: attempt > 0 }).catch(() => {});
      // 等可见 → 等动画落定 → 普通点 / 强制点 / DOM 兜底（见 lib/wait.js 的 clickMenuItem）
      opened = await clickMenuItem(page, '下载当前明细', { timeout: 6000, log });
      if (!opened && attempt < 3) log(`  菜单未展开或点击未生效，重试（${attempt + 1}/4）`);
    }
    if (!opened) {
      // 兜底：有些页面「下载明细」本身就是按钮
      const alt = page.getByText('下载明细', { exact: true }).last();
      await alt.click({ timeout: 8000, force: true }).catch(() => {});
    }
    log('已点击下载，等待导出文件 ...');

    // 4) 等下载完成（250ms 轮询，原来是 1 秒一次，平均每次白等半秒）
    // 30 天区间的历史导出，罗盘要现算，实测常超过 45 秒（2026-11-12：连续 4 块全超时）。
    // 单日导出 5 秒就有文件，加长不会拖慢正常情况（waitFile 一到文件立即返回）。
    const exportWaitMs = Number(process.env.EXPORT_TIMEOUT_MS || 180000);
    await waitFile(() => sink.file, exportWaitMs);

    // CDP 模式（360/QQ 等）下下载事件可能不触发，改为扫目录兜底
    if (!sink.file) {
      // 兜底只认「点击下载之后新落盘」的文件；提前量去掉，避免捞到上一家店刚下的残留
      // （2026-11-25：运动专卖店误用跑步旗舰的文件，就是兜底捞到了 clickAt 前的旧文件）
      const found = newestDownload(DL_DIR, clickAt);
      if (found && found.mtimeMs >= clickAt) {
        sink.file = found.file;
        sink.filename = found.name;
        sink.saved = sink.epoch;   // 锁死，后续迟到事件不得覆盖
        log(`已下载 ${found.name}`);
      }
    }
    if (!sink.file) {
      // 点了下载但没文件，先看是不是被滑块挡住了
      if (await hasCaptcha(page)) {
        const err = new Error('罗盘弹出了滑块验证，需要人工拖一下（该会话已暂停）');
        err.code = 'CAPTCHA_REQUIRED';
        throw err;
      }
      throw new Error('导出超时，未收到文件（可能罗盘在生成中，请稍后重试）');
    }
    log(`已下载 ${sink.filename}`);
    return { file: sink.file, filename: sink.filename, shop: actualShop };
  } finally {
    if (sink) sink.active = false;
    if (owned) await owned.close().catch(() => {});
  }
}

/** 读取当前账号可切换的店铺列表 */
async function listShops(shopKey = 'default', log) {
  const say = log || (() => {});
  const release = await lock.acquire('列店铺:' + shopKey, 180000, shopKey);
  let ctx = null;
  try {
    ctx = await launch({ headless: !loadAppCfg().headedFetch, shopKey });
    const page = ctx.firstPage ? await ctx.firstPage() : (ctx.pages()[0] || await ctx.newPage());
    await page.goto(HOME_URL, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    await page.waitForTimeout(9000);
    if (await isLoginPage(page)) {
      const err = new Error('登录态失效，需要重新扫码登录');
      err.code = 'LOGIN_REQUIRED';
      throw err;
    }
    if (!(await pageReady(page))) {
      const err = new Error('登录态失效');
      err.code = 'LOGIN_REQUIRED';
      throw err;
    }
    const res = await shopSwitch.listShops(page, null, say);
    const cur = await shopSwitch.currentShop(page, null, true);
    return { ...res, current: cur };
  } finally {
    if (ctx) await ctx.close().catch(() => {});
    release();
  }
}

module.exports = { fetchExport, openExportSession, listShops, SALES_URL, HOME_URL, DL_DIR };
