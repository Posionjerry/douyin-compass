/**
 * 店铺（数据视角）切换
 *
 * 罗盘右上角「店铺名 → 切换数据视角」可切换当前账号能访问的所有店铺。
 * 切换是账号级状态，同一时刻只有一个「当前店铺」。
 */
const fs = require('fs');
const path = require('path');

const { APP_ROOT: ROOT } = require('./paths');
const { hasCaptcha, waitCaptcha } = require('./browser');
const CFG = path.join(ROOT, 'config', 'shops.json');

const SHOP_RE = /子账号\s*(.+?)\s+(官方旗舰店|旗舰店|专卖店|专营店|企业店|店铺)\s*(正常营业|停业整顿|暂停营业|已关闭)?/g;
const NAME_RE = /([\u4e00-\u9fa5A-Za-z0-9（）()·\-]+?(?:官方旗舰店|旗舰店|专卖店|专营店|企业店))/g;
// 新装用户 config/shops.json 是空的，不能有店名才知道店名 —— 用通用后缀从页面顶部发现
const TOP_SHOP_SUFFIX_RE = /(?:官方旗舰店|旗舰店|专卖店|专营店|企业店|店铺|店)$/;
const TOP_NOISE_RE = /店铺管理|切换数据视角|切换店铺|我的店铺|全部店铺|店铺列表|数据视角/;
// 非 global：用于 .test() 检测，不污染 SHOP_RE/NAME_RE 的 lastIndex
const SHOP_HINT_RE = /子账号|旗舰店|专卖店|专营店|企业店/;

/** 滑块验证挡住了页面：抛出带 code 的错误，上层据此提示人工验证、不再重试 */
function captchaErr() {
  const e = new Error('需要人工完成滑块验证（切换店铺被验证弹层挡住）');
  e.code = 'CAPTCHA_REQUIRED';
  return e;
}

function knownNames() {
  try {
    const j = JSON.parse(fs.readFileSync(CFG, 'utf8'));
    return (j.shops || []).map(s => s.name).filter(Boolean);
  } catch (e) { return []; }
}

/** 店名比较：归一化后严格相等。子串包含会把「官方旗舰店」这类公共后缀误判成同一家店 */
const normName = (s) => String(s || '').replace(/\s+/g, '').replace(/[（）()]/g, '').toLowerCase();
const sameName = (a, b) => { const x = normName(a), y = normName(b); return !!x && !!y && x === y; };

/**
 * 无已知店名清单时（新装用户 config/shops.json 为空），从页面顶部右半区通用地发现当前店名。
 * 只用于「列店铺」这种只读场景；切店(switchTo) 仍走严格清单校验，绝不靠这里猜店名写数据。
 */
async function discoverTopShop(page) {
  return page.evaluate(({ suffixSrc, noiseSrc }) => {
    const suffix = new RegExp(suffixSrc), noise = new RegExp(noiseSrc);
    const vw = window.innerWidth;
    const cands = [];
    for (const el of document.querySelectorAll('*')) {
      const r = el.getBoundingClientRect();
      if (r.width <= 0 || r.height <= 0) continue;
      if (r.bottom <= 0 || r.top > 160) continue;      // 顶部条
      if (r.left < vw * 0.35) continue;                 // 右半区
      if (r.height > 60) continue;
      const txt = (el.innerText || '').trim();
      if (!txt || txt.length > 40) continue;
      if (!suffix.test(txt) || noise.test(txt)) continue;
      cands.push({ n: txt, top: r.top, left: r.left, len: txt.length });
    }
    // 优先最靠上、文本最短的（避开把整块导航当店名）
    cands.sort((a, b) => a.top - b.top || a.len - b.len || b.left - a.left);
    return cands.length ? cands[0].n : null;
  }, { suffixSrc: TOP_SHOP_SUFFIX_RE.source, noiseSrc: TOP_NOISE_RE.source }).catch(() => null);
}

/**
 * 读当前店铺名。
 *
 * 2026-11-24 修正：原来读 document.body.innerText 前 2500 字，取「第一个出现的已知店名」。
 * 页面上同时出现多个店名时（切换面板残留、推荐位、对比模块）必然误判成别的店，
 * 而 ensureShop / switchTo 的「切成功了吗」校验也调这个函数，误判会被一路放行 ——
 * 后果是「以为已经在鞋服店，其实还停在官方旗舰」，把上家的数据写进下家缓存。
 * 实测：鞋服店 2026-10-25~11-23 整整 30 天成交数据全部等于官方旗舰店。
 *
 * 现在只认页面顶部条（y < 160）右侧的店铺名，那是罗盘固定的「当前店铺」位置。
 * 顶部找不到时退回全文搜索，但必须「只命中唯一一个店名」才认，否则返回 null
 * 交给上层去切店（切店是幂等的，多切一次比抓错店安全得多）。
 */
async function currentShop(page, names, discover = false) {
  let list = names || knownNames();
  // 新装用户没有已知店名：只读场景允许从页面通用发现，避免「没店名→读不到店名」死锁。
  // 切店/强校验不传 discover，保持严格，绝不靠猜店名写数据。
  if (!list.length && discover) {
    const found = await discoverTopShop(page);
    if (found) return found;   // discoverTopShop 本身就是顶部右半区扫描，找到直接用，不重复扫
  }
  if (!list.length) return null;

  const top = await page.evaluate((list) => {
    const vw = window.innerWidth, vh = window.innerHeight;
    const hits = [];
    for (const el of document.querySelectorAll('*')) {
      const r = el.getBoundingClientRect();
      if (r.width <= 0 || r.height <= 0) continue;
      if (r.bottom <= 0 || r.top > 160) continue;        // 只看顶部条
      if (r.left < vw * 0.35) continue;                   // 只看右半区
      if (r.height > 60) continue;                        // 店铺名是单行小元素
      const txt = (el.innerText || '').trim();
      if (!txt || txt.length > 40) continue;
      for (const n of list) {
        if (txt.includes(n)) hits.push({ n, top: r.top, left: r.left });
      }
    }
    if (!hits.length) return null;
    hits.sort((a, b) => a.top - b.top || b.left - a.left);
    return hits[0].n;
  }, list).catch(() => null);
  if (top) return top;

  // 兜底：全文搜索，但只有「唯一命中」才算数
  const t = await page.evaluate(() => (document.body.innerText || '').slice(0, 2500)).catch(() => '');
  if (!t) return null;
  const found = list.filter(n => t.includes(n));
  if (found.length === 1) return found[0];
  if (found.length > 1) return null;   // 出现多个店名 = 判断不了，交给上层切店
  const m = [...t.matchAll(NAME_RE)].map(x => x[1]);
  return m[0] || null;
}

/**
 * 切店后强校验：确认页面上「当前店铺」唯一且就是目标店，杜绝串店。
 *
 * 2026-11-25 串店事故复盘：切店后只看顶部第一条命中就放行，若切换面板/对比模块
 * 残留了上一家店名，顶部同时挂着两个名字时会误判「已在目标店」，把上一家的数据
 * 写进下一家缓存（跑步→运动专卖→鞋类一路串了 30 天）。
 *
 * 校验规则（任一条不满足即判失败，交给上层重切/报错，绝不带着可疑身份继续抓）：
 *   1. 顶部条（y<160、右半区）出现的店名集合 —— 必须只有一个，且等于目标；
 *   2. 顶部读不到时退回全文，同样要求「只有一个不同店名」且等于目标；
 *   3. 归一化后严格相等（sameName），不接受子串模糊匹配。
 */
async function verifyShop(page, wantShop, names, log) {
  if (!wantShop) return { ok: true, current: null, reason: '' };
  const list = names || knownNames();
  const say = log || (() => {});

  const info = await page.evaluate((list) => {
    const vw = window.innerWidth, vh = window.innerHeight;
    const visible = (r) => r.width > 0 && r.height > 0 && r.bottom > 0 && r.top < vh && r.left < vw && r.right > 0;
    // 顶部条出现的店名（去重、保留各自出现的元素，取最小 top 那个作为展示值）
    const topHits = [];
    for (const el of document.querySelectorAll('*')) {
      const r = el.getBoundingClientRect();
      if (!visible(r)) continue;
      if (r.bottom <= 0 || r.top > 160) continue;
      if (r.left < vw * 0.35) continue;
      if (r.height > 60) continue;
      const txt = (el.innerText || '').trim();
      if (!txt || txt.length > 40) continue;
      for (const n of list) if (txt.includes(n)) topHits.push({ n, top: r.top, left: r.left });
    }
    // 全文出现的不同店名（前 3000 字，避开页脚广告位的边缘噪声）
    const body = (document.body.innerText || '').slice(0, 3000);
    const bodyNames = list.filter(n => body.includes(n));
    return { topHits, bodyNames };
  }, list).catch(() => null);

  if (!info) return { ok: false, current: null, reason: '读取店铺名失败（页面无响应）' };

  // 顶部若有多个「不同」店名 = 残留/重复，直接判失败
  const topNames = [...new Set(info.topHits.map(h => h.n))];
  if (topNames.length > 1) {
    say(`  ⚠ 顶部出现多个店名（${topNames.join(' / ')}），判定切换未稳定`);
    return { ok: false, current: null, reason: `顶部店名重复：${topNames.join(' / ')}` };
  }
  if (topNames.length === 1) {
    const cur = topNames[0];
    if (!sameName(cur, wantShop)) {
      say(`  ⚠ 顶部店铺是「${cur}」，目标「${wantShop}」`);
      return { ok: false, current: cur, reason: `当前是「${cur}」不是「${wantShop}」` };
    }
    return { ok: true, current: cur, reason: '' };
  }

  // 顶部读不到 → 全文：同样要求唯一
  const bodyNames = [...new Set(info.bodyNames)];
  if (bodyNames.length > 1) {
    say(`  ⚠ 页面出现多个店名（${bodyNames.join(' / ')}），判定切换未稳定`);
    return { ok: false, current: null, reason: `页面店名重复：${bodyNames.join(' / ')}` };
  }
  if (bodyNames.length === 1) {
    const cur = bodyNames[0];
    if (!sameName(cur, wantShop)) {
      return { ok: false, current: cur, reason: `当前是「${cur}」不是「${wantShop}」` };
    }
    return { ok: true, current: cur, reason: '' };
  }
  return { ok: false, current: null, reason: '页面读不到店铺名' };
}

/** 打开店铺下拉 + 切换面板 */
async function openPanel(page, names, log, discover = false) {
  const say = log || (() => {});
  await page.keyboard.press('Escape').catch(() => {});
  await page.waitForTimeout(500);

  // 滑块弹层浮在首页上：店铺名照样读得到，但点击会被它吃掉（pointer events），
  // 表现就是「面板打不开」。先判一次，别白等重试。
  // 判到了不再直接判死：弹窗等人工拖完，然后继续往下走（用户去干别的活也能接上）。
  if (await hasCaptcha(page)) {
    if (!(await waitCaptcha(page, say))) throw captchaErr();
  }

  const cur = await currentShop(page, names, discover);
  if (!cur) return null;

  // 点顶部店铺名（用文本定位，不用 class——店铺名那个下拉没有稳定 class）
  const trigger = page.getByText(cur, { exact: false }).first();
  if (!(await trigger.count().catch(() => 0))) return null;
  await trigger.click({ timeout: 8000 }).catch(() => {});
  await page.waitForTimeout(2200);

  const sw = page.getByText('切换数据视角', { exact: true }).first();
  if (!(await sw.count().catch(() => 0))) {
    // 点击可能刚被滑块拦截，重试前再判一次
    if (await hasCaptcha(page)) {
      if (!(await waitCaptcha(page, say))) throw captchaErr();
    }
    await trigger.click({ timeout: 6000 }).catch(() => {});
    await page.waitForTimeout(2200);
    if (await hasCaptcha(page)) {
      if (!(await waitCaptcha(page, say))) throw captchaErr();
    }
    if (!(await sw.count().catch(() => 0))) return null;
  }
  await sw.click({ timeout: 8000 }).catch(() => {});
  await page.waitForTimeout(3200);
  return cur;
}

/**
 * 读取弹层文本：轮询等待店铺真正渲染出来。
 * 用户实测：弹层打开了（右下角白框）但还在转圈，固定等 3.2s 后读到的是空 → 误报「没有读到店铺列表」。
 * 2026-12-16 再修：慢网络下弹层先渲染出「当前店铺」1 家，完整列表要几十秒才出来。
 * 原来一读到店名就 return，导致只拿到 1 家。现在改为「稳定后才返回」：
 *   读到店铺后继续轮询，直到店铺数量连续 3 轮（约 6 秒）不再增加，才认为列表渲染完成。
 *   总超时提高到 90 秒以适配慢网络；真只有 1 家时也能稳定后提前返回，不会白等。
 */
async function readPanelText(page, say) {
  const log = say || (() => {});
  const deadline = Date.now() + 90000;
  let last = '', tried = 0, stable = 0, lastCount = 0;
  const countShops = (t) => {
    SHOP_RE.lastIndex = 0; NAME_RE.lastIndex = 0;
    const a = [...t.matchAll(SHOP_RE)].map(m => (m[1]||'').trim()).filter(Boolean);
    if (a.length) return new Set(a).size;
    return new Set([...t.matchAll(NAME_RE)].map(m => (m[1]||'').trim()).filter(Boolean)).size;
  };
  while (Date.now() < deadline) {
    const raw = await page.evaluate(() => {
      const ds = [...document.querySelectorAll('[class*=modal],[class*=dialog],[class*=drawer],[class*=popover],[class*=dropdown],[class*=panel]')];
      const texts = ds.map(d => (d.innerText || '').replace(/\s+/g, ' ').trim())
        .filter(t => t && t.length < 6000);
      // 2026-12-16：不能只取「最短」容器——弹层套娃时最短那个往往只含顶部当前店铺（1 家），
      // 真正列全部店铺的是更长的容器。改为：所有含店名的文本合并去重，一次拿到全部。
      const named = texts.filter(t => /旗舰店|专卖店|专营店|企业店|子账号/.test(t));
      if (!named.length) return '';
      // 若某个容器的文本已包含其它容器的内容（套娃），只留最长的那个 + 其它不重复的补充
      named.sort((a, b) => b.length - a.length);
      const picked = [named[0]];
      for (const t of named.slice(1)) {
        if (!picked.some(p => p.includes(t))) picked.push(t);
      }
      return picked.join(' ').slice(0, 12000);
    }).catch(() => '');
    if (raw) last = raw;
    tried++;
    if (SHOP_HINT_RE.test(raw)) {
      const n = countShops(raw);
      // 店铺数还在增长 = 列表没渲染完，继续等；连续 3 轮不变 = 稳定
      if (n > lastCount) { lastCount = n; stable = 0; }
      else stable++;
      // 只有 1 家时不能轻易说「稳定」——慢网络下完整列表要几十秒才出，
      // 当前店铺那 1 家会先渲染。要求至少 20 轮（30 秒）才接受单店结果。
      const needStable = n <= 1 ? 20 : 3;
      if (stable >= needStable) {
        if (tried > 1) log(`  弹层加载等待 ${tried} 次（约 ${Math.round(tried * 1.5)}s）后读到 ${n} 家店铺`);
        return raw;
      }
    } else {
      stable = 0; lastCount = 0;
    }
    await page.waitForTimeout(1500);
  }
  log(`  弹层读取超时（试了 ${tried} 次）${last ? '，最后内容：' + last.slice(0, 100) : '，内容一直为空'}`);
  return last;
}

/** 读取可选店铺列表 */
async function listShops(page, names, log) {
  const say = log || (() => {});
  let opened;
  try {
    opened = await openPanel(page, names, say, true);   // 列店铺是新装用户的第一站，允许通用发现店名
  } catch (e) {
    // 滑块验证：告诉上层「不是没店铺，是需要人工验证」，别当成登录失效
    if (e.code === 'CAPTCHA_REQUIRED') return { ok: false, reason: e.message, captcha: true, shops: [] };
    throw e;
  }
  if (!opened) return { ok: false, reason: '未能打开店铺切换面板', shops: [] };

  const raw = await readPanelText(page, say);

  const shops = [];
  const seen = new Set();
  SHOP_RE.lastIndex = 0;
  let m;
  while ((m = SHOP_RE.exec(raw)) !== null) {
    const name = (m[1] || '').trim();
    if (!name || seen.has(name)) continue;
    seen.add(name);
    shops.push({ name, type: m[2] || '', status: m[3] || '正常营业' });
  }
  // 兜底：罗盘弹层文案变了（没有「子账号」前缀），或 SHOP_RE 只匹配到 1 家（很可能漏了）
  // 时，用通用店名正则在全文再扫一遍补充。
  // 2026-12-16：用户实测弹层里有 6 家却只读到 1 家，就是这里过早跳过兜底导致的。
  if (shops.length < 2 && raw) {
    NAME_RE.lastIndex = 0;
    while ((m = NAME_RE.exec(raw)) !== null) {
      const name = (m[1] || '').trim();
      if (!name || seen.has(name) || TOP_NOISE_RE.test(name)) continue;
      seen.add(name);
      shops.push({ name, type: '', status: '正常营业' });
    }
  }

  await page.keyboard.press('Escape').catch(() => {});
  await page.waitForTimeout(600);

  return { ok: shops.length > 0, shops, current: opened };
}

/** 切换到指定店铺 */
async function switchTo(page, name, names, log) {
  const opened = await openPanel(page, names, log);
  if (!opened) throw new Error('未能打开店铺切换面板');

  let clicked = false;
  for (const mode of ['first', 'last']) {
    const loc = page.getByText(name, { exact: true })[mode]();
    let cnt = await loc.count().catch(() => 0);
    if (!cnt) {
      const loose = page.getByText(name, { exact: false })[mode]();
      cnt = await loose.count().catch(() => 0);
      if (!cnt) continue;
      await loose.click({ timeout: 8000 }).catch(() => {});
    } else {
      await loc.click({ timeout: 8000 }).catch(() => {});
    }
    clicked = true;
    // 自适应等待：一旦「强校验」通过立刻返回，最多等 6.4 秒（原来死等 6 秒）。
    // 用 verifyShop 而非 currentShop：必须页面只有一个店名且等于目标，残留旧店名不算切成功。
    let cur = null;
    for (let i = 0; i < 8; i++) {
      await page.waitForTimeout(800);
      const v = await verifyShop(page, name, names, log);
      if (v.ok) return { ok: true, current: v.current };
      cur = v.current || cur;
    }
    // 没生效，重新打开面板再试另一种点法
    const reopened = await openPanel(page, names, log);
    if (!reopened) break;
  }

  if (!clicked) throw new Error(`切换面板中找不到店铺「${name}」`);

  // 兜底：刷新后判断（刷新会清掉残留的切换面板，此时强校验最可靠）
  await page.reload({ waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
  let cur2 = null, v2 = null;
  for (let i = 0; i < 10; i++) {
    await page.waitForTimeout(900);
    v2 = await verifyShop(page, name, names, log);
    if (v2.ok) return { ok: true, current: v2.current };
    cur2 = v2.current || cur2;
  }
  return { ok: false, current: cur2, reason: v2 && v2.reason };
}

module.exports = { listShops, switchTo, currentShop, verifyShop, openPanel, knownNames, sameName };
