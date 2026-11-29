// 打开 PDF：每页取文字（准确），并画成图片（放进 Word、读二维码、扫描件认字用）。
import * as pdfjsLib from '../vendor/pdfjs/pdf.min.mjs';
import { pageTextItems } from './pdftext.js';

const base = new URL('../vendor/pdfjs/', import.meta.url).href;
pdfjsLib.GlobalWorkerOptions.workerSrc = base + 'pdf.worker.min.mjs';

export const MAX_PAGES = 30;

/**
 * 逐页读取。返回 [{ pageNo, items, width, height, canvas }]
 * canvas 的长边约 targetPx 像素。
 */
export async function readPdf(arrayBuffer, { targetPx = 2000, onPage } = {}) {
  const task = pdfjsLib.getDocument({
    data: new Uint8Array(arrayBuffer),
    cMapUrl: base + 'cmaps/', cMapPacked: true,
    standardFontDataUrl: base + 'standard_fonts/',
    wasmUrl: base + 'wasm/', iccUrl: base + 'iccs/',
    isEvalSupported: false, enableScripting: false, useSystemFonts: true,
  });
  const doc = await task.promise;
  const totalPages = doc.numPages;
  const pages = [];
  const n = Math.min(doc.numPages, MAX_PAGES);
  try {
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
      pages.push({ pageNo: i, items, width, height, canvas, scale });
      onPage?.(i, n);
    }
  } finally {
    task.destroy().catch(() => {});
  }
  return { pages, totalPages };
}
