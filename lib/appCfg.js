/**
 * 应用级配置（config/app.json）
 *
 * exitOnClose : 关掉页面窗口时，node 是否跟着退出（默认 true）
 * headedFetch : 抓取时用「有头」浏览器（真有窗口），而不是 headless（默认 true）
 *               抖音对 headless 的识别率很高，有头模式能明显降低滑块概率；
 *               窗口会被放到屏幕外，不抢焦点。
 */
const fs = require('fs');
const path = require('path');
const { APP_ROOT } = require('./paths');

const FILE = path.join(APP_ROOT, 'config', 'app.json');
const DEFAULT_UPDATE_URL = 'https://cdn.jsdelivr.net/gh/Posionjerry/douyin-compass@main/update.json';
const DEFAULTS = {
  exitOnClose: true, headedFetch: true, captchaWaitMin: 5, keepRawFiles: false,
  updateUrl: DEFAULT_UPDATE_URL,
};

function loadAppCfg() {
  try {
    return { ...DEFAULTS, ...JSON.parse(fs.readFileSync(FILE, 'utf8')) };
  } catch (e) {
    return { ...DEFAULTS };
  }
}

function saveAppCfg(patch) {
  const c = { ...loadAppCfg(), ...(patch || {}) };
  try {
    fs.mkdirSync(path.dirname(FILE), { recursive: true });
    fs.writeFileSync(FILE, JSON.stringify(c, null, 1), 'utf8');
  } catch (e) {}
  return c;
}

module.exports = { loadAppCfg, saveAppCfg, FILE, DEFAULTS, DEFAULT_UPDATE_URL };
