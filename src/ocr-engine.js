// 手机本地认字（PaddleOCR 模型 + onnxruntime-web）。可以在后台线程或主线程里用。
import * as ort from '../vendor/ort/ort.wasm.min.mjs';
import * as esearch from '../vendor/esearch/esearch-ocr.js';

ort.env.wasm.wasmPaths = new URL('../vendor/ort/', import.meta.url).href;
ort.env.wasm.numThreads = (globalThis.crossOriginIsolated && navigator.hardwareConcurrency > 2) ? Math.min(4, navigator.hardwareConcurrency - 1) : 1;

export const MODELS = {
  tiny: { label: '标准', files: ['det.onnx', 'rec.onnx', 'dict.txt'], approxMB: 6.3 },
  small: { label: '高精度', files: ['det.onnx', 'rec.onnx', 'dict.txt'], approxMB: 31 },
};
const CACHE = 'fapiao-models-v1';
const engines = new Map();

/** 下载模型文件（存进浏览器缓存，第二次起不用再下），onProgress(已下载字节, 总字节) */
async function fetchCached(url, onProgress) {
  let cache = null;
  try { cache = await caches.open(CACHE); } catch { /* 有的浏览器（如部分 App 内置浏览器）没有缓存 */ }
  if (cache) {
    const hit = await cache.match(url);
    if (hit) { const buf = await hit.arrayBuffer(); onProgress?.(buf.byteLength, buf.byteLength); return buf; }
  }
  const res = await fetch(url);
  if (!res.ok) throw new Error(`下载失败（${res.status}）`);
  // 服务器压缩传输时 content-length 是压缩后的大小，和解压后的字节数对不上，就不用它
  const total = res.headers.get('content-encoding') ? 0 : (Number(res.headers.get('content-length')) || 0);
  let buf;
  if (res.body && res.body.getReader) {
    const reader = res.body.getReader();
    const chunks = []; let got = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      chunks.push(value); got += value.byteLength;
      onProgress?.(got, total);
    }
    const all = new Uint8Array(got); let off = 0;
    for (const c of chunks) { all.set(c, off); off += c.byteLength; }
    buf = all.buffer;
  } else {
    buf = await res.arrayBuffer();
    onProgress?.(buf.byteLength, buf.byteLength);
  }
  if (cache) { try { await cache.put(url, new Response(buf.slice(0), { headers: { 'Content-Type': 'application/octet-stream' } })); } catch { /* 空间不够就算了 */ } }
  return buf;
}

export async function isModelCached(model) {
  try {
    const cache = await caches.open(CACHE);
    const base = new URL(`../models/${model}/`, import.meta.url).href;
    for (const f of MODELS[model].files) if (!(await cache.match(base + f))) return false;
    return true;
  } catch { return false; }
}

export async function getEngine(model = 'tiny', onProgress) {
  if (engines.has(model)) return engines.get(model);
  const p = (async () => {
    const base = new URL(`../models/${model}/`, import.meta.url).href;
    const files = MODELS[model].files;
    const done = new Array(files.length).fill(0), totals = new Array(files.length).fill(0);
    // 总大小未知（压缩传输）时用模型的大概大小；已下载超过它时只报已下载多少
    const report = () => {
      const got = done.reduce((a, b) => a + b, 0);
      const known = totals.every(t => t > 0) ? totals.reduce((a, b) => a + b, 0) : MODELS[model].approxMB * 1e6;
      onProgress?.(got, got <= known ? known : 0);
    };
    const bufs = await Promise.all(files.map((f, i) => fetchCached(base + f, (g, t) => { done[i] = g; totals[i] = t; report(); })));
    const dict = new TextDecoder().decode(bufs[2]);
    return esearch.init({
      ort,
      // 注意要传 ArrayBuffer 本身（传 Uint8Array 会在没有 SharedArrayBuffer 的浏览器里报错）
      det: { input: bufs[0] },
      rec: { input: bufs[1], decodeDic: dict, optimize: { space: false } },
    });
  })();
  engines.set(model, p);
  p.catch(() => engines.delete(model));
  return p;
}

/** 认字：imageData → [{text, mean, box}]。只用"找字 + 认字"两步，排版由 layout.js 处理。 */
export async function recognize(imageData, model = 'tiny', onProgress) {
  const eng = await getEngine(model, onProgress);
  const det = await eng.det(imageData);
  const res = await eng.rec(det);
  return res.map(r => ({ text: r.text, mean: r.mean, box: r.box }));
}

/** 主线程里用时（没有 OffscreenCanvas 的旧浏览器），让认字库改用普通 canvas */
export function useDomCanvas() {
  esearch.setOCREnv({
    canvas: (w, h) => { const c = document.createElement('canvas'); c.width = w; c.height = h; return c; },
  });
}
