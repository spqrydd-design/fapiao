// 这一批发票存在手机浏览器的本地数据库（IndexedDB）里，刷新或关掉页面也不会丢。
const DB = 'fapiao', VER = 1;
let dbp = null;

function open() {
  if (dbp) return dbp;
  dbp = new Promise((resolve, reject) => {
    if (!('indexedDB' in globalThis)) { reject(new Error('no indexedDB')); return; }
    const req = indexedDB.open(DB, VER);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains('records')) db.createObjectStore('records', { keyPath: 'id' });
      if (!db.objectStoreNames.contains('meta')) db.createObjectStore('meta');
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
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
