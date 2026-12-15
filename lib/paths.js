/**
 * 运行路径
 *
 * 开发时：项目根目录
 * 打包成 exe 后：exe 所在目录（快照内是只读的，配置/数据必须写到外面）
 */
const path = require('path');

const IS_PACKAGED = !!process.pkg;
const APP_ROOT = IS_PACKAGED
  ? path.dirname(process.execPath)
  : path.resolve(__dirname, '..');

module.exports = { APP_ROOT, IS_PACKAGED };
