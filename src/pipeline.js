// 一个文件（截图/照片/PDF）→ 一张或几张发票记录
import { boxesFromOcr, boxesFromPdfItems } from './layout.js';
import { extractFields } from './fields.js';
import { runChecks, pruneUncertain } from './checks.js';
import { categorize } from './categories.js';
import { findPaperRect, edgeWhiteRatio } from './crop.js';
import { ocrImage, readQr } from './ocr.js';

const IMG_MAX = 2000;      // 放进 Word 的图片长边
const OCR_MAX = 1600;      // 认字用的图片长边（再大手机内存吃紧，准确率也不再提高）
const OCR_MIN = 1300;      // 太小的截图放大到这个尺寸再认

export const isPdf = f => /pdf/i.test(f.type) || /\.pdf$/i.test(f.name || '');
export const isWord = f => /wordprocessingml|msword|ms-word|rtf/i.test(f.type || '') || /\.(docx|doc|wps|rtf)$/i.test(f.name || '');
export const isImage = f => /^image\//i.test(f.type) || /\.(jpe?g|png|webp|gif|bmp|heic|heif)$/i.test(f.name || '');

function canvasOf(w, h) {
  const c = document.createElement('canvas');
  c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(h));
  return c;
}
function scaled(src, sx, sy, sw, sh, maxSide, minSide = 0) {
  let s = Math.min(1, maxSide / Math.max(sw, sh));
  if (minSide && Math.max(sw, sh) * s < minSide) s = minSide / Math.max(sw, sh);
  const c = canvasOf(sw * s, sh * s);
  const g = c.getContext('2d');
  g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
  g.imageSmoothingQuality = 'high';
  g.drawImage(src, sx, sy, sw, sh, 0, 0, c.width, c.height);
  return c;
}
function rotated(src, quarterTurns) {
  const q = ((quarterTurns % 4) + 4) % 4;
  if (!q) return src;
  const c = q % 2 ? canvasOf(src.height, src.width) : canvasOf(src.width, src.height);
  const g = c.getContext('2d');
  g.translate(c.width / 2, c.height / 2);
  g.rotate(q * Math.PI / 2);
  g.drawImage(src, -src.width / 2, -src.height / 2);
  return c;
}
const dataOf = c => c.getContext('2d').getImageData(0, 0, c.width, c.height);
const toBlob = (c, q = 0.88) => new Promise((res, rej) => c.toBlob(b => (b ? res(b) : rej(new Error('图片导出失败'))), 'image/jpeg', q));

async function decodeImage(file) {
  if (typeof createImageBitmap === 'function') {
    try { return await createImageBitmap(file, { imageOrientation: 'from-image' }); } catch { /* 退回 <img> */ }
  }
  const url = URL.createObjectURL(file);
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    return img;
  } catch {
    throw new Error('这个图片打不开。如果是 iPhone 的 HEIC 照片，请改成截图或 JPG 再上传。');
  } finally {
    URL.revokeObjectURL(url);
  }
}

async function makeImage(canvas) {
  const big = scaled(canvas, 0, 0, canvas.width, canvas.height, IMG_MAX);
  const thumb = scaled(canvas, 0, 0, canvas.width, canvas.height, 520);
  const out = { blob: await toBlob(big, 0.88), width: big.width, height: big.height, thumb: await toBlob(thumb, 0.75) };
  for (const c of [big, thumb]) { c.width = 0; c.height = 0; }
  return out;
}

function finish(fields, qr) {
  pruneUncertain(fields, qr);
  const checks = runChecks(fields, { qr });
  return { fields, qr, checks, category: categorize(fields) };
}

const failCount = r => r.checks.filter(c => c.ok === false).length + (r.fields.uncertain || []).length;
export const needsBetterOcr = r => r.source === 'ocr' && failCount(r) > 0;

/** 认字 + 找字段（给定图片 canvas）。返回字段，以及认出的文字框（换算回 canvas 坐标）和倾斜角 */
async function ocrCanvasFull(canvas, model, qr, onStatus) {
  const c = scaled(canvas, 0, 0, canvas.width, canvas.height, OCR_MAX, OCR_MIN);
  const k = canvas.width / c.width;
  const img = dataOf(c);
  c.width = 0; c.height = 0;
  const lines = await ocrImage(img, model, (got, total) => onStatus?.({ phase: 'download', got, total, model }));
  const { boxes, angle } = boxesFromOcr(lines);
  const quads = lines.map(l => l.box.map(([x, y]) => [x * k, y * k]));
  return { fields: extractFields(boxes, { source: 'ocr', qr }), quads, angle };
}
async function ocrCanvas(canvas, model, qr, onStatus) {
  return (await ocrCanvasFull(canvas, model, qr, onStatus)).fields;
}

/**
 * 手机拍的纸质发票：按认出的文字范围（加二维码位置）裁掉桌面背景，并把拍歪的角度摆正。
 * 没把握就原样返回。
 */
function framePhoto(full, quads, angleDeg, qrBox) {
  if (quads.length < 8) return full;
  const a = -angleDeg * Math.PI / 180;
  const cx0 = full.width / 2, cy0 = full.height / 2;
  const rot = ([x, y]) => [(x - cx0) * Math.cos(a) - (y - cy0) * Math.sin(a) + cx0, (x - cx0) * Math.sin(a) + (y - cy0) * Math.cos(a) + cy0];
  const pts = quads.flat().map(rot);
  if (qrBox) {
    const k = full.width / qrBox.imgW;
    for (const p of [[qrBox.x * k, qrBox.y * k], [qrBox.x2 * k, qrBox.y2 * k], [qrBox.x * k, qrBox.y2 * k], [qrBox.x2 * k, qrBox.y * k]]) pts.push(rot(p));
  }
  let minX = Math.min(...pts.map(p => p[0])), maxX = Math.max(...pts.map(p => p[0]));
  let minY = Math.min(...pts.map(p => p[1])), maxY = Math.max(...pts.map(p => p[1]));
  const w = maxX - minX, h = maxY - minY;
  const area = (w * h) / (full.width * full.height);
  if (area < 0.12 || (area > 0.9 && Math.abs(angleDeg) < 0.8)) return full;
  const pad = Math.max(w, h) * 0.03;
  minX = Math.max(-pad, minX - pad); minY = Math.max(-pad, minY - pad);
  maxX = Math.min(full.width + pad, maxX + pad); maxY = Math.min(full.height + pad, maxY + pad);
  const out = canvasOf(maxX - minX, maxY - minY);
  const g = out.getContext('2d');
  g.fillStyle = '#fff'; g.fillRect(0, 0, out.width, out.height);
  g.imageSmoothingQuality = 'high';
  g.translate(-minX, -minY);
  g.translate(cx0, cy0);
  g.rotate(a);
  g.drawImage(full, -cx0, -cy0);
  return out;
}

/** 处理图片：裁边 → 二维码 → 认字 → 字段 */
async function processImage(file, { model, onStatus }) {
  onStatus?.({ phase: 'open' });
  const bmp = await decodeImage(file);
  const W = bmp.width || bmp.naturalWidth, H = bmp.height || bmp.naturalHeight;
  let full = scaled(bmp, 0, 0, W, H, 3200);
  bmp.close?.();
  const small = scaled(full, 0, 0, full.width, full.height, 900);
  const rect = findPaperRect(dataOf(small));
  if (rect) {
    const k = full.width / small.width;
    full = scaled(full, rect.x * k, rect.y * k, rect.w * k, rect.h * k, 3200);
  }
  onStatus?.({ phase: 'qr' });
  let qr = await readQr(dataOf(scaled(full, 0, 0, full.width, full.height, 2000))).catch(() => null);
  // 照片拍横了/倒了：按二维码方向转正
  if (qr && Math.abs(qr.angle) > 45) {
    const turns = -Math.round(qr.angle / 90);
    full = rotated(full, turns);
  }
  const rotatedByQr = qr && Math.abs(qr.angle) > 45;
  onStatus?.({ phase: 'ocr', model });
  const { fields, quads, angle } = await ocrCanvasFull(full, model, qr, onStatus);
  // 照片（四周不是白纸、也不是看 PDF 的灰边截图）：放进 Word 前裁掉背景、摆正
  let pic = full;
  if (!rect && edgeWhiteRatio(dataOf(small)) < 0.5) {
    try { pic = framePhoto(full, quads, angle, rotatedByQr ? null : qr?.box); } catch { pic = full; }
  }
  const image = await makeImage(pic);
  const cropped = !!rect || pic !== full;
  for (const c of new Set([pic, full, small])) { c.width = 0; c.height = 0; }
  return [{ ...finish(fields, qr), image, source: 'ocr', model, cropped, ocrLines: quads.length }];
}

/** 处理 PDF：每页取文字；扫描件（没有文字）才认字；"销货清单"之类的附页跟在前一张发票后面 */
async function processPdf(file, { model, onStatus }) {
  onStatus?.({ phase: 'open' });
  const { pdfPages, release, MAX_PAGES } = await import('./pdf.js');
  const out = [];
  let totalPages = 0;
  for await (const pg of pdfPages(await file.arrayBuffer())) {
    totalPages = pg.totalPages;
    onStatus?.({ phase: 'pdf', page: pg.pageNo, pages: Math.min(pg.totalPages, MAX_PAGES) });
    try {
      const qr = await readQr(dataOf(scaled(pg.canvas, 0, 0, pg.canvas.width, pg.canvas.height, 2000))).catch(() => null);
      const boxes = boxesFromPdfItems(pg.items);
      const pageText = boxes.map(b => b.text).join('');
      const textLen = pageText.replace(/\s/g, '').length;
      // 有字但没有一个汉字：通常是字体没嵌进 PDF、读出来是乱码，改用认字
      const garbled = textLen >= 30 && !/[\u4e00-\u9fa5]/.test(pageText);
      let fields, source = 'pdf';
      if (textLen >= 30 && !garbled) fields = extractFields(boxes, { pageW: pg.width, pageH: pg.height, source: 'pdf', qr });
      else { onStatus?.({ phase: 'ocr', model }); fields = await ocrCanvas(pg.canvas, model, qr, onStatus); source = 'ocr'; }
      const image = await makeImage(pg.canvas);
      const head = pageText.slice(0, 200);
      // 销货清单 / 附页：上面也印着发票号码，但不是一张新发票
      const isList = /清单/.test(head) && !/价税合计/.test(pageText);
      const isInvoice = !isList && (fields.invoice_number || fields.total || qr);
      if (out.length && !isInvoice) {
        const prev = out[out.length - 1];
        prev.extraImages = [...(prev.extraImages || []), image];
        if (isList && fields.items?.length && /详见|清单/.test(prev.fields.items.map(i => i.name).join(''))) {
          prev.fields.items = fields.items;
          Object.assign(prev, finish(prev.fields, prev.qr));
        }
        continue;
      }
      if ((pageText.match(/发票号码/g) || []).length >= 2) {
        fields.notes.push({ field: 'invoice_number', text: '这一页好像有两张发票，只认出了第一张；第二张请单独截图再传' });
      }
      out.push({ ...finish(fields, qr), image, source, model: source === 'ocr' ? model : null, page: pg.pageNo, pages: pg.totalPages });
    } finally {
      release(pg.canvas);
    }
  }
  if (!out.length) throw new Error('这个 PDF 里没找到发票内容');
  if (totalPages > MAX_PAGES) out[out.length - 1].fields.notes.push({ field: 'invoice_number', text: `这个 PDF 有 ${totalPages} 页，只处理了前 ${MAX_PAGES} 页` });
  return out;
}

/**
 * 处理 Word：取出里面贴的图片，按先后顺序每张当截图来认。
 * 不像发票的图（logo、签名之类：没有发票号码、没有金额、也没有发票二维码）跳过。
 */
async function processWord(file, { model, onStatus }) {
  onStatus?.({ phase: 'open' });
  const { docxImages } = await import('./docxin.js');
  const { images, skipped, hasText } = docxImages(new Uint8Array(await file.arrayBuffer()));
  if (!images.length) {
    if (skipped.length) throw new Error(`这个 Word 里的 ${skipped.length} 张图片都打不开（${skipped[0].reason}）。请把发票截图后再上传。`);
    throw new Error(hasText ? '这个 Word 里没有图片，发票是文字形式的。请把发票截图后再上传。' : '这个 Word 里没有找到发票图片。');
  }
  const out = [];
  let notInvoice = 0;
  for (let i = 0; i < images.length; i++) {
    onStatus?.({ phase: 'word', page: i + 1, pages: images.length });
    const img = images[i];
    const blob = new File([img.data], img.name, { type: img.type });
    let recs;
    try { recs = await processImage(blob, { model, onStatus }); }
    catch { notInvoice++; continue; }
    for (const r of recs) {
      const f = r.fields;
      // 像发票：认出了号码/金额/二维码/明细/标题；或者图上文字很多（可能是模糊的发票，留着让人核对）。
      // 几乎没字的图（logo、签名、印章）才跳过
      const looksLikeInvoice = f.invoice_number || f.total || r.qr || (f.items && f.items.length) || /发票|客票|行程单/.test(f.title || '') || (r.ocrLines || 0) >= 15;
      if (!looksLikeInvoice) { notInvoice++; continue; }
      out.push({ ...r, page: i + 1, pages: images.length, pageLabel: `第 ${i + 1} 张图` });
    }
  }
  if (!out.length) throw new Error(`这个 Word 里的 ${images.length} 张图片都不像发票。如果确实是发票，请截图后再上传。`);
  const notes = [];
  if (notInvoice) notes.push(`这个 Word 里还有 ${notInvoice} 张图片不像发票（比如 logo、签名），已经跳过`);
  if (skipped.length) notes.push(`另有 ${skipped.length} 张图片打不开（${skipped[0].reason}），已经跳过`);
  for (const t of notes) out[0].fields.notes.push({ field: 'invoice_number', text: t });
  return out;
}

/** 文件类型不明（安卓微信下载的文件常常没有类型、甚至没有扩展名）时，看文件开头几个字节 */
export const isUnknownType = f => (!f.type || f.type === 'application/octet-stream') && !isPdf(f) && !isWord(f) && !isImage(f);
async function sniffKind(file) {
  const b = new Uint8Array(await file.slice(0, 16).arrayBuffer());
  const s = String.fromCharCode(...b);
  if (s.startsWith('%PDF')) return 'pdf';
  if (b[0] === 0x50 && b[1] === 0x4b) return 'word';
  if (b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) return 'word';
  if ((b[0] === 0x89 && b[1] === 0x50) || (b[0] === 0xff && b[1] === 0xd8) || s.startsWith('GIF8') || (s.startsWith('RIFF') && s.slice(8, 12) === 'WEBP') || s.startsWith('BM') || s.slice(4, 12).includes('ftyphei') || s.slice(4, 12).includes('ftypmif')) return 'image';
  return null;
}

export async function processFile(file, opts = {}) {
  const o = { model: 'tiny', ...opts };
  if (isPdf(file)) return processPdf(file, o);
  if (isWord(file)) return processWord(file, o);
  if (isImage(file)) return processImage(file, o);
  const kind = await sniffKind(file);
  if (kind === 'pdf') return processPdf(file, o);
  if (kind === 'word') return processWord(file, o);
  if (kind === 'image') return processImage(file, o);
  throw new Error('只支持图片（截图、照片）、PDF 和 Word 文件');
}

/** 用高精度模型重认一张（图片记录） */
export async function reOcr(rec, model, onStatus) {
  const bmp = await decodeImage(rec.image.blob);
  const c = scaled(bmp, 0, 0, bmp.width || bmp.naturalWidth, bmp.height || bmp.naturalHeight, 3200);
  bmp.close?.();
  const fields = await ocrCanvas(c, model, rec.qr, onStatus);
  c.width = 0; c.height = 0;
  return { ...finish(fields, rec.qr), model };
}
