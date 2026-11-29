// 认字 / 读二维码的调用入口：优先放到后台线程；浏览器不支持时退回主线程。
let worker = null, broken = false, seq = 0, workerFails = 0;
const pending = new Map();

function workerOk() {
  return !broken && typeof Worker !== 'undefined' && typeof OffscreenCanvas !== 'undefined';
}

function getWorker() {
  if (worker) return worker;
  worker = new Worker(new URL('./ocr-worker.js', import.meta.url), { type: 'module' });
  worker.onmessage = (e) => {
    const { id, progress, done, result, error, ready } = e.data || {};
    if (ready) { workerFails = 0; return; }
    const p = pending.get(id);
    if (!p) return;
    if (progress) p.onProgress?.(progress.got, progress.total);
    if (done) { pending.delete(id); error ? p.reject(new Error(error)) : p.resolve(result); }
  };
  worker.onerror = (e) => {
    e.preventDefault?.();
    // 后台线程起不来（老浏览器，或者网络抖了一下没加载完）：这次在主线程重做；
    // 连续失败两次才认定这个浏览器不支持，之后都用主线程
    workerFails++;
    if (workerFails >= 2) broken = true;
    const list = [...pending.values()];
    pending.clear();
    try { worker?.terminate(); } catch { /* ignore */ }
    worker = null;
    for (const p of list) p.retry().then(p.resolve, p.reject);
  };
  return worker;
}

let mainEngine = null;
async function main() {
  if (!mainEngine) {
    mainEngine = Promise.all([import('./ocr-engine.js'), import('./qr.js')]).then(([eng, qr]) => {
      if (typeof OffscreenCanvas === 'undefined') eng.useDomCanvas();
      return { ...eng, ...qr };
    });
    // 加载失败（比如网络抖动）不要记住，下次再试
    mainEngine.catch(() => { mainEngine = null; });
  }
  return mainEngine;
}

function run(type, payload, onProgress, mainFn) {
  if (!workerOk()) return mainFn();
  return new Promise((resolve, reject) => {
    const id = ++seq;
    pending.set(id, { resolve, reject, onProgress, retry: mainFn });
    try { getWorker().postMessage({ id, type, ...payload }); }
    catch (err) { pending.delete(id); broken = true; mainFn().then(resolve, reject); }
  });
}

/** 认字。model: 'tiny'（默认，约 6MB）或 'small'（高精度，约 31MB） */
export function ocrImage(imageData, model = 'tiny', onProgress) {
  return run('ocr', { image: imageData, model }, onProgress, async () => (await main()).recognize(imageData, model, onProgress));
}

export function readQr(imageData) {
  return run('qr', { image: imageData }, null, async () => (await main()).decodeQr(imageData));
}

/** 提前下载并准备好模型（显示下载进度用） */
export function warmModel(model = 'tiny', onProgress) {
  return run('warm', { model }, onProgress, async () => { await (await main()).getEngine(model, onProgress); return true; });
}

export function modelCached(model) {
  return run('cached', { model }, null, async () => (await main()).isModelCached(model));
}
