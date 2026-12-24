/**
 * 抖店罗盘 · 完全独立的本地桌面软件
 *
 * 单个 Electron 进程同时承担：
 *   1. Node 服务（直接 require server.js，Express 跑在本进程内，不再有独立 node.exe）
 *   2. 原生窗口 + 中文菜单栏
 * 抓取仍由 Playwright 启动独立 Chrome 访问罗盘——数据源是网页，这一步无法去掉。
 * 关窗 → 页面 SSE 断开 → server.js 自己的退出逻辑结束本进程，不留后台进程。
 */
const { app, BrowserWindow, shell, Menu, dialog, ipcMain, session, Notification } = require('electron');
const path = require('path');
const fs = require('fs');
const { spawn } = require('child_process');

const BASE = path.join(__dirname, '..');
const PORT = process.env.DC_PORT || '5178';
const LOG = path.join(__dirname, 'boot.log');
let win;

function log(m) {
  try { fs.appendFileSync(LOG, new Date().toISOString() + ' ' + m + '\n'); } catch (e) {}
}

log('loading server.js ...');
try {
  require(path.join(BASE, 'server.js'));
  log('server.js loaded');
} catch (e) {
  log('server.js FAILED: ' + e.message + '\n' + e.stack);
}

const isMac = process.platform === 'darwin';

/**
 * 菜单动作统一走「主进程 → 页面」：只有页面知道 state（当前页签/当前店铺/当前区间），
 * 主进程不知道用户正在看什么。页面还没加载完时先排队，等页面回报 ready 再补发。
 */
const pendingMenu = [];
function sendMenu(action) {
  if (win && win.webContents && !win.webContents.isDestroyed()) {
    win.webContents.send('dc-menu', action);
    return true;
  }
  return false;
}
const menuAction = (action) => () => { if (!sendMenu(action)) pendingMenu.push(action); };
ipcMain.on('dc-menu-ready', () => { while (pendingMenu.length) sendMenu(pendingMenu.shift()); });

/** 打开一个目录；不存在时明确告诉用户，而不是静默失败 */
function openDir(dir, label) {
  try {
    if (fs.existsSync(dir)) { shell.openPath(dir); return; }
    dialog.showMessageBox(win, { type: 'info', title: label, message: `${label}不存在`, detail: dir, buttons: ['知道了'] });
  } catch (e) { log('openDir failed: ' + e.message); }
}
const dirAction = (dir, label) => () => openDir(dir, label);

/** 视图菜单里的页签（顺序与页面 #mainTabs 一致，快捷键 Ctrl+1..8） */
const TABS = [
  ['summary', '多店汇总'], ['product', '商品数据'], ['live', '直播复盘'], ['refund', '退款分析'],
  ['single', '单店明细'], ['competitor', '竞品'], ['feigua', '飞瓜'], ['archive', '留存'],
];

function buildMenu() {
  const sendToPage = (ch) => () => { if (win) win.webContents.send(ch); };
  const template = [
    ...(isMac ? [{ role: 'appMenu', label: '抖店罗盘', submenu: [
      { label: '关于抖店罗盘', click: showAbout },
      { type: 'separator' },
      { role: 'quit', label: '退出' },
    ] }] : []),
    { label: '设置', submenu: [
      { label: '打开设置…', accelerator: 'CmdOrCtrl+,', click: sendToPage('dc-open-settings') },
      { type: 'separator' },
      { label: '定时自动抓取设置…', click: menuAction('open-settings') },
      { label: '立即补跑一次', click: menuAction('schedule-run') },
      { label: '今天跳过自动抓取', click: menuAction('schedule-skip') },
      { label: '查看上次自动抓取结果', click: menuAction('schedule-last') },
      { type: 'separator' },
      { label: '重新登录（扫码）', click: menuAction('login') },
      { label: '重新读取店铺列表', click: menuAction('refresh-shops') },
      { type: 'separator' },
      { label: '切换表格居中 / 右对齐', click: menuAction('toggle-table-align') },
    ] },
    { label: '视图', submenu: [
      { label: '刷新页面', accelerator: 'CmdOrCtrl+R', click: () => { if (win) win.webContents.reload(); } },
      { type: 'separator' },
      ...TABS.map(([v, label], i) => ({
        label, accelerator: `CmdOrCtrl+${i + 1}`, click: menuAction('tab:' + v),
      })),
      { type: 'separator' },
      { role: 'zoomIn', label: '放大' },
      { role: 'zoomOut', label: '缩小' },
      { role: 'resetZoom', label: '实际大小' },
      { type: 'separator' },
      { role: 'togglefullscreen', label: '全屏' },
    ] },
    { label: '帮助', submenu: [
      { label: '检查更新…', click: menuAction('check-update') },
      { type: 'separator' },
      { label: '使用说明', click: openHelp },
      { label: '关于抖店罗盘', click: showAbout },
      { type: 'separator' },
      { label: '运行日志', click: menuAction('logs') },
      { label: '打开日志文件夹', click: dirAction(path.join(BASE, 'logs'), '日志文件夹') },
      { label: '定位启动日志 boot.log', click: () => {
        if (fs.existsSync(LOG)) shell.showItemInFolder(LOG);
        else openDir(path.join(BASE, 'logs'), '日志文件夹');
      } },
      { type: 'separator' },
      { label: '打开数据文件夹', click: dirAction(path.join(BASE, 'data'), '数据文件夹') },
      { label: '打开下载文件夹', click: dirAction(app.getPath('downloads'), '下载文件夹') },
    ] },
    ...(isMac ? [] : [{ label: '文件', submenu: [
      { label: '导出当前页数据（Excel）', accelerator: 'CmdOrCtrl+E', click: menuAction('export') },
      { label: '数据备份（导出 / 导入）…', click: menuAction('backup') },
      { label: '历史导出文件…', click: menuAction('exports') },
      { type: 'separator' },
      { label: '打开下载文件夹', click: dirAction(app.getPath('downloads'), '下载文件夹') },
      { label: '打开导出文件夹', click: dirAction(path.join(BASE, 'data', 'exports'), '导出文件夹') },
      { label: '打开数据文件夹', click: dirAction(path.join(BASE, 'data'), '数据文件夹') },
      { type: 'separator' },
      { label: '退出', accelerator: 'Alt+F4', role: 'quit' },
    ] }]),
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function showAbout() {
  const pkg = require(path.join(BASE, 'package.json'));
  dialog.showMessageBox(win, {
    type: 'info',
    title: '关于抖店罗盘',
    message: '抖店罗盘 · 成交数据',
    detail: `版本 ${pkg.version}\n作者：${pkg.author || 'lcx吃宵夜'}\n\n本地桌面应用 · 数据全部保存在本机\n抓取基于罗盘官方「下载明细」导出`,
    buttons: ['知道了'],
  });
}

function openHelp() {
  // 优先在软件窗口内打开「使用说明」弹窗；窗口不可用时才回退系统默认程序
  if (win && win.webContents && !win.webContents.isDestroyed()) {
    win.webContents.send('dc-menu', 'open-help');
    return;
  }
  const f = path.join(BASE, '使用说明.md');
  if (fs.existsSync(f)) shell.openPath(f);
  else dialog.showMessageBox(win, { type: 'info', title: '使用说明', message: '找不到使用说明.md', buttons: ['知道了'] });
}

ipcMain.on('dc-open-settings', () => { if (win) win.webContents.send('dc-open-settings'); });
ipcMain.on('dc-open-download', (e, arg) => {
  // arg 可以是完整路径（新版页面）或文件名（老页面）：同名文件会被自动编号成 xxx (1).xlsx，
  // 只按文件名拼会找不到实际落盘的那个文件，只能退回「打开下载目录」。
  const target = arg && path.isAbsolute(String(arg))
    ? String(arg)
    : path.join(app.getPath('downloads'), String(arg || ''));
  if (fs.existsSync(target)) shell.showItemInFolder(target);
  else shell.openPath(app.getPath('downloads'));
});
/**
 * shell.openPath 有时会返回成功（错误串为空），但 WPS/Excel 只在后台新建标签、没把窗口带到前台，
 * 或者 WPS 没真正载入文件——用户表现为「点了打开文件但没打开」。
 * 这里在打开后异步用 PowerShell 等一下窗口出现并激活到前台；若几秒内窗口仍没出现，再用
 * Explorer 打开一次兜底。整个过程不阻塞页面、结果写 boot.log 方便排查。
 */
function activateOpenedFile(filePath) {
  if (process.platform !== 'win32') return;
  const q = (s) => "'" + String(s).replace(/'/g, "''") + "'";
  const ps = `
$name = ${q(path.basename(filePath))};
$file = ${q(filePath)};
function Find-Win {
  Get-Process -ErrorAction SilentlyContinue | Where-Object {
    $_.MainWindowTitle -and $_.MainWindowTitle.Contains($name)
  } | Select-Object -First 1
}
$p = $null;
for ($i = 0; $i -lt 16; $i++) { $p = Find-Win; if ($p) { break }; Start-Sleep -Milliseconds 250 }
if (-not $p) {
  Start-Process -FilePath $file -ErrorAction SilentlyContinue
  for ($i = 0; $i -lt 24; $i++) { Start-Sleep -Milliseconds 250; $p = Find-Win; if ($p) { break } }
}
if ($p) {
  try { (New-Object -ComObject WScript.Shell).AppActivate($p.Id) | Out-Null } catch {}
  Write-Output ("activated:" + $p.ProcessName + ":" + $p.Id)
} else { Write-Output "not-found" }
`;
  try {
    const b64 = Buffer.from(ps, 'utf16le').toString('base64');
    // 用绝对路径调 PowerShell：从资源管理器/PyInstaller 启动器拉起时，PATH 偶发不完整会 ENOENT 或直接返回 5
    const psExe = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
    const child = spawn(fs.existsSync(psExe) ? psExe : 'powershell.exe', ['-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-EncodedCommand', b64],
      { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
    let out = '', err = '';
    child.stdout.on('data', d => { out += String(d); });
    child.stderr.on('data', d => { err += String(d); });
    child.on('close', code => log('open file activate -> ' + out.trim() + ' code=' + code + (code !== 0 && err.trim() ? ' err=' + err.trim().slice(0, 200) : '')));
    child.on('error', err => log('open file activate error: ' + err.message));
  } catch (e) { log('open file activate spawn failed: ' + e.message); }
}

ipcMain.handle('dc-open-file', async (e, target) => {
  const raw = String(target || '').trim();
  // 完整路径直接用；只传了文件名时按「下载」目录拼接（与打开文件夹的兼容逻辑一致）
  const p = raw && path.isAbsolute(raw) ? raw : path.join(app.getPath('downloads'), raw);
  log('open file request -> ' + p);
  if (raw && fs.existsSync(p)) {
    try {
      const err = await shell.openPath(p);
      log('open file result -> ' + (err ? 'ERR ' + err : 'ok'));
      if (!err) {
        activateOpenedFile(p);
        return { ok: true, path: p };
      }
      // 系统没有默认程序 / 打开失败：至少定位到文件，并返回原因给页面提示
      shell.showItemInFolder(p);
      return { ok: false, error: err, path: p };
    } catch (ex) {
      log('open file exception: ' + ex.message);
      shell.showItemInFolder(p);
      return { ok: false, error: ex.message || '打开失败', path: p };
    }
  }
  log('open file missing -> ' + p);
  shell.openPath(app.getPath('downloads'));
  return { ok: false, error: '文件不存在，已打开下载文件夹', path: p };
});

/**
 * 导出直接落到系统「下载」目录，不再弹「另存为」。
 * 所有导出接口都用 Content-Disposition: attachment，Electron 默认会弹保存框；
 * 这里在 will-download 拦截并 setSavePath 即可静默保存。同名自动加 (1)(2)…，
 * 不会覆盖之前的导出（用户截图里下载目录已有一堆同名 xlsx）。
 */
function setupAutoDownload() {
  session.defaultSession.on('will-download', (event, item) => {
    const downloads = app.getPath('downloads');
    try { fs.mkdirSync(downloads, { recursive: true }); } catch (e) {}
    const name = item.getFilename() || 'download';
    const ext = path.extname(name);
    const base = path.basename(name, ext);
    let target = path.join(downloads, name);
    if (fs.existsSync(target)) {
      for (let i = 1; i < 1000; i++) {
        const cand = path.join(downloads, `${base} (${i})${ext}`);
        if (!fs.existsSync(cand)) { target = cand; break; }
      }
    }
    item.setSavePath(target);
    log('download -> ' + target);
    item.once('done', () => {
      if (item.getState() !== 'completed') {
        log('download FAILED: ' + item.getState() + ' ' + target);
        return;
      }
      // 同名会自动编号，实际落盘名可能带「 (1)」——提示与通知必须用落盘名，
      // 否则「打开文件夹」按名字找不到文件，只能退回打开整个下载目录。
      const finalName = path.basename(target);
      log('download done: ' + target);
      // 界面内提示条（可点「打开文件夹」）
      if (win) win.webContents.send('dc-download-done', { name: finalName, path: target });
      // 系统通知：点一下直接定位到文件（Windows 通知中心）
      try {
        if (Notification.isSupported()) {
          const n = new Notification({ title: '导出完成', body: finalName + '\n已保存到下载目录', silent: true });
          n.on('click', () => { shell.showItemInFolder(target); if (win) win.focus(); });
          n.show();
        }
      } catch (e) { log('notification skipped: ' + e.message); }
    });
  });
}

function createWindow() {
  log('createWindow');
  win = new BrowserWindow({
    width: 1540, height: 990, minWidth: 1100, minHeight: 700,
    icon: path.join(BASE, 'icon.ico'),
    title: '抖店罗盘',
    show: true,
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true,
      webSecurity: false,
      preload: path.join(__dirname, 'preload.js'),
    },
  });
  buildMenu();
  win.loadURL('http://127.0.0.1:' + PORT + '/');
  win.on('closed', () => { win = null; });

  /**
   * 导出必须拦在这里，不能让主页面导航。
   *
   * 界面上所有导出都是 `window.location = '/api/xxx-export?...'`（旧版在浏览器里没问题：
   * attachment 响应不改变页面）。但在 Electron 里这句会**先发起主 frame 导航**，
   * 页面一卸载，SSE 长连接立刻断开 → server.js 的 exitOnClose 判定「页面没了」，
   * 8 秒后 app.quit() —— 表现就是「点导出 → 转一下 → 程序自己退出了」
   *（2026-12-10 用户实测）。
   * 拦成 preventDefault + downloadURL：页面原地不动、SSE 不断，下载照常走 will-download 静默保存。
   */
  win.webContents.on('will-navigate', (e, url) => {
    if (/^https?:\/\/127\.0\.0\.1:\d+\/api\/.*(export|download)/i.test(url)) {
      e.preventDefault();
      log('download (blocked nav) -> ' + url);
      win.webContents.downloadURL(url);
    }
  });

  win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:/.test(url) && !url.includes('127.0.0.1')) { shell.openExternal(url); return { action: 'deny' }; }
    return { action: 'allow' };
  });
}

app.whenReady().then(() => {
  log('ready');
  setupAutoDownload();
  createWindow();
  app.on('activate', () => { if (!win) createWindow(); });
});
app.on('window-all-closed', () => app.quit());
