/**
 * 半自动模式：手动在罗盘选日期，程序负责下载解析
 *
 * 为什么需要它：罗盘的日期选择器（aurora-dorami-date-picker）
 * 对程序化点击完全无响应（JS click / 真实鼠标 / mousedown / dblclick / locator 全试过），
 * 且接口不接受任意 begin_date/end_date。所以 30 天以前的历史数据只能人工选日期。
 */
const fs = require('fs');
const path = require('path');
const { launch, isLoginPage } = require('./browser');
const { APP_ROOT } = require('./paths');
const lock = require('./profileLock');
const { clickMenuItem } = require('./wait');
const shopSwitch = require('./shopSwitch');

const SALES_URL = 'https://compass.jinritemai.com/shop/business-part';
const HOME_URL = 'https://compass.jinritemai.com/shop';
const DL_DIR = path.join(APP_ROOT, 'data', 'downloads');
fs.mkdirSync(DL_DIR, { recursive: true });

let pendingConfirm = null;   // 等待用户确认的 resolve

/** 由接口调用：用户说「我选好了」 */
function confirmManual() {
  if (pendingConfirm) {
    const r = pendingConfirm;
    pendingConfirm = null;
    r();
    return true;
  }
  return false;
}
function isWaiting() { return !!pendingConfirm; }

async function pageReady(page) {
  try {
    const t = await page.evaluate(() => document.body ? document.body.innerText.slice(0, 8000) : '');
    if (!t) return false;
    if (/获取菜单失败|请登录|扫码登录/.test(t)) return false;
    return /成交概览|全店成交分析|成交金额/.test(t);
  } catch (e) { return false; }
}

/**
 * @param {object} opt { shopKey, shopName, log }
 * @returns {{file, filename, shop}}
 */
async function manualFetch(opt = {}) {
  const log = opt.log || (() => {});
  const shopKey = opt.shopKey || 'default';
  const wantShop = opt.shopName || null;

  const release = await lock.acquire('手动选日期:' + shopKey, 900000, shopKey);
  let ctx = null;
  let downloaded = null;

  try {
    log('打开浏览器窗口（请勿关闭）');
    ctx = await launch({ headless: false, shopKey });
    const page = ctx.pages()[0] || await ctx.newPage();
    await page.bringToFront().catch(() => {});

    page.on('download', async (d) => {
      try {
        const name = d.suggestedFilename() || `manual_${Date.now()}.xlsx`;
        // 同 fetcher.js：导出名不含店铺，并发时同名会互相覆盖/删除，加唯一前缀（纯字母）
        const uniq = 'p' + Array.from({ length: 8 }, () => String.fromCharCode(97 + Math.floor(Math.random() * 26))).join('');
        const p = path.join(DL_DIR, `${uniq}__${name}`);
        await d.saveAs(p);
        downloaded = { file: p, filename: name };
        log(`已下载 ${name}`);
      } catch (e) { log('保存失败: ' + e.message); }
    });

    await page.goto(HOME_URL, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    let ok = false;
    for (let i = 0; i < 10; i++) {
      await page.waitForTimeout(2500);
      if (await isLoginPage(page)) {
        const err = new Error('登录态失效（停在登录页），需要重新扫码登录');
        err.code = 'LOGIN_REQUIRED';
        throw err;
      }
      if (await pageReady(page)) { ok = true; break; }
      await page.reload({ waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    }
    if (!ok) {
      const err = new Error(await isLoginPage(page) ? '登录态失效（停在登录页），需要重新扫码登录' : '登录态失效，需要重新扫码登录');
      err.code = 'LOGIN_REQUIRED';
      throw err;
    }

    let actualShop = await shopSwitch.currentShop(page);
    if (wantShop && actualShop && !shopSwitch.sameName(actualShop, wantShop)) {
      log(`切换店铺：${actualShop} → ${wantShop}`);
      const r = await shopSwitch.switchTo(page, wantShop);
      if (!r.ok) throw new Error(`切换店铺失败，当前仍是「${r.current || '未知'}」`);
      actualShop = r.current;
    }
    log(`当前店铺：${actualShop || wantShop || '未知'}`);

    await page.goto(SALES_URL, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    await page.waitForTimeout(6000);

    log('────────────────────────────');
    log('👉 请在弹出的浏览器里操作：');
    log('   1. 点右上角日期区间，选好你要的起止日期');
    log('   2. 选好后回到本窗口点「我选好了，开始下载」');
    log('   （等 10 分钟没操作会自动取消）');
    log('────────────────────────────');

    await new Promise((resolve, reject) => {
      pendingConfirm = resolve;
      setTimeout(() => {
        if (pendingConfirm === resolve) {
          pendingConfirm = null;
          reject(new Error('等待手动选择超时（10 分钟）'));
        }
      }, 10 * 60 * 1000);
    });

    log('已确认，开始下载 ...');
    await page.bringToFront().catch(() => {});

    // 读一下页面上的日期显示，作为记录
    const shown = await page.evaluate(() => {
      const el = document.querySelector('.aurora-dorami-date-picker-picker-display');
      return el ? (el.innerText || '').replace(/\s+/g, ' ').trim() : null;
    }).catch(() => null);
    if (shown) log(`页面日期：${shown}`);

    // 展开「下载明细」菜单：菜单常已存在于 DOM 但不可见，必须确认真的展开
    const trig = page.locator('.aurora-dropdown-trigger').filter({ hasText: '下载' }).first();
    if (!(await trig.count())) throw new Error('未找到「下载明细」入口');

    let opened = false;
    for (let attempt = 0; attempt < 4 && !opened; attempt++) {
      await page.keyboard.press('Escape').catch(() => {});
      await page.waitForTimeout(300);
      await page.evaluate(() => window.focus()).catch(() => {});
      await trig.scrollIntoViewIfNeeded().catch(() => {});
      await trig.click({ timeout: 6000, force: attempt > 0 }).catch(() => {});
      // 等可见 + 等动画落定 + 普通点/强制点/DOM 兜底（原来盲等 1.6 秒仍会撞上展开动画）
      opened = await clickMenuItem(page, '下载当前明细', { timeout: 6000, log });
      if (!opened) log(`  菜单未展开，重试 ${attempt + 1}/4`);
    }
    if (!opened) throw new Error('「下载明细」菜单未能展开，请稍后重试');

    for (let i = 0; i < 60 && !downloaded; i++) await page.waitForTimeout(1000);
    if (!downloaded) throw new Error('导出超时，未收到文件');

    return { ...downloaded, shop: actualShop || wantShop };
  } finally {
    if (ctx) await ctx.close().catch(() => {});
    pendingConfirm = null;
    release();
  }
}

module.exports = { manualFetch, confirmManual, isWaiting };
