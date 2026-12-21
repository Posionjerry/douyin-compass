// 只暴露必要的方法给页面，不开放 Node 能力（contextIsolation 保持开启）
const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('dcDesktop', {
  isDesktop: true,
  // 主进程菜单触发时，回调页面里的 openSettings
  onOpenSettings: (cb) => ipcRenderer.on('dc-open-settings', () => cb()),
  // 菜单栏（设置/视图/帮助/文件）统一走这一个通道：页面按 action 分发
  onMenuCommand: (cb) => ipcRenderer.on('dc-menu', (e, action) => cb(action)),
  // 页面注册好监听后回报一次，主进程把加载期间排队的菜单动作补发过来
  menuReady: () => ipcRenderer.send('dc-menu-ready'),
  // 导出文件静默保存完成后，主进程通知页面显示「已下载 + 打开文件夹」
  onDownloadDone: (cb) => ipcRenderer.on('dc-download-done', (e, info) => cb(info)),
  // 让主进程在资源管理器里定位并选中刚下载的导出文件
  openDownload: (name) => ipcRenderer.send('dc-open-download', name),
  // 让主进程用系统默认程序直接打开刚下载的导出文件（Excel/WPS），返回 { ok, error } 供页面提示
  openFile: (path) => ipcRenderer.invoke('dc-open-file', path),
});
