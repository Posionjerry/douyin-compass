/**
 * 通过首页指标接口逐日补历史
 *
 * 为什么可行：homepage/core_index_v3 是罗盘唯一允许在页面内重放并改参数的接口，
 * 且 date_type=2 + begin=end=任意日期 能取到该日数据。实测可回溯约 360 天。
 *
 * 局限：约 2026-06 之前的历史缺「支付时间口径」的退款 3 项（罗盘后来才上线该口径），
 *       其余核心指标（成交金额、退款金额(退款时间)、用户支付金额、客单价、订单数等）都有。
 *
 * 速度：每天 3 个请求（全店/自营/达播），约 4 秒/天。
 */
const { launch, hasCaptcha, isLoginPage } = require('./browser');
const lock = require('./profileLock');
const shopSwitch = require('./shopSwitch');
const M = require('./metrics');

const SHOP_URL = 'https://compass.jinritemai.com/shop';
const SCOPES = { '0': '全店', '1': '自营', '2': '合作(达播)' };

// 指标名统一成与导出 Excel 一致（全角括号），方便和导出数据合并
const RENAME = {
  '成交退款金额(支付时间)': '成交退款金额（支付时间）',
  '成交退款金额(退款时间)': '成交退款金额（退款时间）',
  '退款金额(支付时间)': '退款金额（支付时间）',
  '退款金额(退款时间)': '退款金额（退款时间）',
  '退款率(支付时间)': '退款率（支付时间）',
  '退款订单数(支付时间)': '退款订单数（支付时间）',
  '退款订单数(退款时间)': '退款订单数（退款时间）',
  '商品曝光-点击转化率': '商品曝光-点击转化率（人数）',
  '商品点击-成交转化率': '商品点击-成交转化率（人数）',
};

function ymdList(start, end, cap = 400) {
  const out = [];
  const s = new Date(start + 'T00:00:00');
  const e = new Date(end + 'T00:00:00');
  if (isNaN(s) || isNaN(e) || s > e) return out;
  const d = new Date(s);
  while (d <= e && out.length < cap) {
    out.push(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`);
    d.setDate(d.getDate() + 1);
  }
  return out;
}

/**
 * @param {object} opt { shopKey, shopName, start, end, log, onProgress, delay }
 * @returns {{daily: object, okDays: number, failDays: number, failList: Array}}
 */
async function fetchHistoryByApi(opt = {}) {
  const log = opt.log || (() => {});
  const shopKey = opt.shopKey || 'default';
  const wantShop = opt.shopName || null;
  const delay = opt.delay || 1100;

  const days = ymdList(opt.start, opt.end);
  if (!days.length) throw new Error('日期范围不合法');

  const release = await lock.acquire('补历史:' + shopKey, 30 * 60 * 1000, shopKey);
  let ctx = null;

  try {
    ctx = await launch({ headless: true, shopKey });
    const page = ctx.pages()[0] || await ctx.newPage();

    let signed = null;
    page.on('request', (r) => {
      const u = r.url();
      if (u.includes('homepage/core_index_v3')) signed = u;
    });

    await page.goto(SHOP_URL, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    for (let i = 0; i < 30 && !signed; i++) await page.waitForTimeout(1000);
    if (!signed) {
      if (await isLoginPage(page)) {
        const err = new Error('登录态失效（停在登录页），需要重新扫码登录');
        err.code = 'LOGIN_REQUIRED';
        throw err;
      }
      if (await hasCaptcha(page)) {
        const err = new Error('罗盘弹出了滑块验证，需要人工拖一下（该会话已暂停）');
        err.code = 'CAPTCHA_REQUIRED';
        throw err;
      }
      const err = new Error('未能获取接口签名，登录态可能失效');
      err.code = 'LOGIN_REQUIRED';
      throw err;
    }

    // 切到目标店铺
    const cur = await shopSwitch.currentShop(page);
    if (wantShop && cur && !shopSwitch.sameName(cur, wantShop)) {
      log(`切换店铺：${cur} → ${wantShop}`);
      const r = await shopSwitch.switchTo(page, wantShop);
      if (!r.ok) throw new Error(`切换店铺失败，当前仍是「${r.current || '未知'}」`);
      log(`已切换至 ${r.current}`);
      await page.waitForTimeout(3000);
    }

    const daily = {};
    let okDays = 0;
    const failList = [];
    let lastMsg = '';          // 最近一次拿到的接口错误文案（罗盘现在只回「当前环境存在风险」）

    for (let i = 0; i < days.length; i++) {
      const day = days[i];
      const res = await page.evaluate(async ({ signed, day, delay }) => {
        const sleep = (ms) => new Promise(r => setTimeout(r, ms));
        const out = {};
        for (const ot of ['0', '1', '2']) {
          const u = new URL(signed);
          u.searchParams.set('begin_date', day + ' 00:00:00');
          u.searchParams.set('end_date', day + ' 00:00:00');
          u.searchParams.set('date_type', '2');
          u.searchParams.set('operate_type', ot);
          try {
            const r = await fetch(u.toString(), { credentials: 'include' });
            const j = await r.json();
            out[ot] = (j.st === 0 && j.data) ? { ok: true, body: j } : { ok: false, msg: j.msg || ('st=' + j.st) };
          } catch (e) { out[ot] = { ok: false, msg: e.message }; }
          await sleep(delay);
        }
        return out;
      }, { signed, day, delay });

      const dayObj = {};
      let any = false;
      for (const [ot, scope] of Object.entries(SCOPES)) {
        const r = res[ot];
        if (!r || !r.ok) continue;
        const parsed = M.parseCoreIndex(r.body);
        const metrics = {};
        let hasValue = false;
        for (const [label, v] of Object.entries(parsed)) {
          const name = RENAME[label] || label;
          const isPct = v.kind === 'percent';
          const fix = (x) => (isPct && typeof x === 'number') ? x / 100 : x;
          if (v.cur !== null && v.cur !== undefined) {
            metrics[name] = fix(v.cur);
            hasValue = true;
          }
        }
        if (hasValue) { dayObj[scope] = metrics; any = true; }
      }

      if (any) { daily[day] = dayObj; okDays++; }
      else {
        failList.push(day);
        const m = Object.values(res || {}).map(x => (x && x.msg) || '').find(Boolean);
        if (m) lastMsg = String(m);
      }

      /**
       * 风控/登录这类问题是「一天都取不到」，不是「这一天没数据」。
       * 2026-11-12 实测：core_index_v3 连原样重放（一个参数都不改、a_bogus 都不动）
       * 都回「当前环境存在风险，请稍后重试」——接口回放这条路已经走不通。
       * 以前遇到这种情况会老老实实把 152 天跑完、报一句「没有任何一天取到数据」，
       * 用户等了 9 分钟还是不知道发生了什么。现在第 1 天就停，把原话甩出来。
       */
      if (!any && i < 3 && /风险|验证|登录|频繁|失效|拒绝/.test(lastMsg)) {
        const err = new Error(`接口取数被拦：${lastMsg}（罗盘已封掉接口回放，改用「补抓历史成交」的导出通道）`);
        err.code = 'API_BLOCKED';
        throw err;
      }

      if (opt.onProgress) {
        try { opt.onProgress({ index: i + 1, total: days.length, day, ok: any }); } catch (e) {}
      }
      if ((i + 1) % 10 === 0 || i === days.length - 1) {
        log(`  进度 ${i + 1}/${days.length}（成功 ${okDays}）`);
      }
    }

    if (!okDays) {
      throw new Error(`没有任何一天取到数据${lastMsg ? `（接口返回：${lastMsg}）` : '（接口返回空数据）'}`);
    }

    return { daily, okDays, failDays: failList.length, failList };
  } finally {
    if (ctx) await ctx.close().catch(() => {});
    release();
  }
}

module.exports = { fetchHistoryByApi, ymdList };
