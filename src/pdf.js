// 打开 PDF：每页取文字（准确），并画成图片（放进 Word、读二维码、扫描件认字用）。
import './polyfills.js';
import * as pdfjsLib from '../vendor/pdfjs/pdf.min.mjs';
import { pageTextItems } from './pdftext.js';

const base = new URL('../vendor/pdfjs/', import.meta.url).href;
pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('./pdf-worker.js', import.meta.url).href;

export const MAX_PAGES = 30;

/**
 * 一页一页地读（处理完一页再读下一页，手机内存不会被几十页画布撑爆）。
 * 用法：for await (const pg of pdfPages(buf)) { … }
 * pg = { pageNo, totalPages, items, width, height, canvas }；canvas 长边约 targetPx 像素，
 * 用完后由调用方释放（release(pg.canvas)）。
 */
export async function* pdfPages(arrayBuffer, { targetPx = 2000 } = {}) {
  const task = pdfjsLib.getDocument({
    data: new Uint8Array(arrayBuffer),
    cMapUrl: base + 'cmaps/', cMapPacked: true,
    standardFontDataUrl: base + 'standard_fonts/',
    wasmUrl: base + 'wasm/', iccUrl: base + 'iccs/',
    isEvalSupported: false, enableScripting: false, useSystemFonts: true,
  });
  try {
    const doc = await task.promise;
    const totalPages = doc.numPages;
    const n = Math.min(totalPages, MAX_PAGES);
    for (let i = 1; i <= n; i++) {
      const page = await doc.getPage(i);
      const { items, width, height } = await pageTextItems(page, 1);
      const scale = Math.min(4, targetPx / Math.max(width, height));
      const vp = page.getViewport({ scale });
      const canvas = document.createElement('canvas');
      canvas.width = Math.ceil(vp.width); canvas.height = Math.ceil(vp.height);
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport: vp, canvas }).promise;
      page.cleanup();
      yield { pageNo: i, totalPages, items, width, height, canvas };
    }
  } finally {
    task.destroy().catch(() => {});
  }
}

/** 立刻释放画布占的内存（iPhone 上画布总内存有上限） */
export function release(canvas) {
  if (canvas) { canvas.width = 0; canvas.height = 0; }
}
