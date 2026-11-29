// 这一批发票存在手机浏览器的本地数据库（IndexedDB）里，刷新或关掉页面也不会丢。
const DB = 'fapiao', VER = 1;
let dbp = null;

export let available = true;      // 本地数据库能不能用（不能用时页面照常工作，只是不保存）
let failedAt = 0;

function open() {
  if (dbp) return dbp;
  // 刚打不开过：半分钟内别再等，直接当作不可用
  if (!available && Date.now() - failedAt < 30000) return Promise.reject(new Error('indexedDB unavailable'));
  dbp = new Promise((resolve, reject) => {
    if (!('indexedDB' in globalThis)) { available = false; reject(new Error('no indexedDB')); return; }
    // 打开数据库可能被别的标签页卡住：最多等 4 秒，不让整个页面卡死
    const timer = setTimeout(() => { available = false; failedAt = Date.now(); reject(new Error('indexedDB open timeout')); }, 4000);
    let req;
    try { req = indexedDB.open(DB, VER); } catch (e) { clearTimeout(timer); available = false; reject(e); return; }
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains('records')) db.createObjectStore('records', { keyPath: 'id' });
      if (!db.objectStoreNames.contains('meta')) db.createObjectStore('meta');
    };
    req.onsuccess = () => {
      clearTimeout(timer);
      const db = req.result;
      // 别的标签页要升级/删除数据库时，主动让出连接，免得双方互相等着
      db.onversionchange = () => { db.close(); dbp = null; };
      available = true;
      resolve(db);
    };
    req.onerror = () => { clearTimeout(timer); available = false; failedAt = Date.now(); reject(req.error); };
  });
  dbp.catch(() => { dbp = null; });
  return dbp;
}

async function tx(store, mode, fn) {
  const db = await open();
  return new Promise((resolve, reject) => {
    const t = db.transaction(store, mode);
    const s = t.objectStore(store);
    let out;
    Promise.resolve(fn(s)).then(v => { out = v; });
    t.oncomplete = () => resolve(out);
    t.onerror = () => reject(t.error);
    t.onabort = () => reject(t.error || new Error('aborted'));
  });
}
const req2p = r => new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });

export async function loadAll() {
  try { return await tx('records', 'readonly', s => req2p(s.getAll())); } catch { return []; }
}
export async function put(rec) {
  try { await tx('records', 'readwrite', s => { s.put(rec); }); return true; } catch (e) { console.warn('保存失败', e); return false; }
}
export async function remove(id) {
  try { await tx('records', 'readwrite', s => { s.delete(id); }); } catch { /* ignore */ }
}
export async function clearAll() {
  try { await tx('records', 'readwrite', s => { s.clear(); }); } catch { /* ignore */ }
}
export async function getMeta(key) {
  try { return await tx('meta', 'readonly', s => req2p(s.get(key))); } catch { return undefined; }
}
export async function setMeta(key, value) {
  try { await tx('meta', 'readwrite', s => { s.put(value, key); }); } catch { /* ignore */ }
}
