/**
 * profile 独占锁（按 profile 分别加锁）
 *
 * Chrome 的 --user-data-dir 同一时刻只能被一个实例占用。
 * 同一个 profile 内的实时会话和抓取任务必须串行，否则报
 * "Target page, context or browser has been closed"。
 *
 * 但不同 profile 之间完全独立 —— 多个 profile 可以同时跑，
 * 这正是「多开浏览器并行抓不同店铺」的基础，所以锁必须按 key 分开。
 */
const tails = new Map();     // key -> Promise（该 key 的排队尾）
const holders = new Map();   // key -> 当前持有者名

/**
 * 申请某个 profile 的独占权，返回 release 函数
 * @param {string} name 申请者标识（日志用）
 * @param {number} timeoutMs 最长等待时间
 * @param {string} key profile 标识，默认 default
 */
function acquire(name = 'unknown', timeoutMs = 180000, key = 'default') {
  let releaseGate;
  const gate = new Promise((r) => { releaseGate = r; });

  const prev = tails.get(key) || Promise.resolve();
  tails.set(key, prev.then(() => gate).catch(() => gate));

  let timer = null;
  const timeout = new Promise((_, reject) => {
    timer = setTimeout(() => {
      reject(new Error(`浏览器占用等待超时（profile: ${key}，当前持有者: ${holders.get(key) || '未知'}）`));
    }, timeoutMs);
  });

  return Promise.race([prev, timeout])
    .then(() => {
      if (timer) clearTimeout(timer);
      holders.set(key, name);
      let released = false;
      return () => {
        if (released) return;
        released = true;
        if (holders.get(key) === name) holders.delete(key);
        releaseGate();
      };
    })
    .catch((e) => {
      if (timer) clearTimeout(timer);
      releaseGate();
      throw e;
    });
}

function current(key = 'default') { return holders.get(key) || null; }

/** 当前正在使用的 profile 列表（调试用） */
function activeKeys() { return [...holders.keys()]; }

module.exports = { acquire, current, activeKeys };
