#!/usr/bin/env node
/**
 * 生成/更新根目录的 update.json（在线更新清单）。
 * 用法： node scripts/make-update.js "更新说明文字"
 * 发布新版本步骤：
 *   1) 修改 package.json 的 version（如 1.0.2）
 *   2) node scripts/make-update.js "这次改了什么"
 *   3) git add -A && git commit -m "v1.0.2" && git push
 * 客户端在「设置 → 在线更新 → 检查更新」即可看到新版本。
 */
const fs = require('fs');
const path = require('path');
const ROOT = path.join(__dirname, '..');
const pkg = JSON.parse(fs.readFileSync(path.join(ROOT, 'package.json'), 'utf8'));

const ALLOW_FILES = ['server.js', 'package.json', 'launcher.py', '使用说明.md'];
const ALLOW_DIRS = ['lib', 'public', 'shell'];
const SKIP_RE = /\.bak|\.pyc$|\.log$|__pycache__/;

const files = [];
for (const f of ALLOW_FILES) {
  if (fs.existsSync(path.join(ROOT, f))) files.push(f);
}
function walk(relDir) {
  for (const name of fs.readdirSync(path.join(ROOT, relDir)).sort()) {
    const rel = relDir + '/' + name;
    const full = path.join(ROOT, rel);
    const st = fs.statSync(full);
    if (st.isDirectory()) { if (name !== '__pycache__') walk(rel); }
    else if (!SKIP_RE.test(rel)) files.push(rel);
  }
}
for (const d of ALLOW_DIRS) if (fs.existsSync(path.join(ROOT, d))) walk(d);

let prev = {};
try { prev = JSON.parse(fs.readFileSync(path.join(ROOT, 'update.json'), 'utf8')); } catch (e) {}
const notes = process.argv.slice(2).join(' ').trim() || prev.notes || '';

// jsDelivr 对 @main 这类分支标签做 12 小时解析缓存，会长期指向旧提交（实测客户端一直看到旧版本）。
// 用完整 commit sha 作为不可变引用：jsDelivr 对 sha 即时可读、不会滞后。
let commit = '';
try {
  commit = require('child_process').execFileSync('git', ['rev-parse', 'HEAD'], { cwd: ROOT, encoding: 'utf8' }).trim();
} catch (e) {}
const ref = commit || 'main';
const manifest = {
  version: pkg.version,
  notes,
  commit,
  files,
  bases: [
    'https://cdn.jsdelivr.net/gh/Posionjerry/douyin-compass@' + ref,
    'https://raw.githubusercontent.com/Posionjerry/douyin-compass/' + commit,
  ],
  builtAt: new Date().toISOString().slice(0, 10),
};
fs.writeFileSync(path.join(ROOT, 'update.json'), JSON.stringify(manifest, null, 2) + '\n', 'utf8');
console.log(`update.json 已生成：版本 ${manifest.version}，${files.length} 个文件`);
