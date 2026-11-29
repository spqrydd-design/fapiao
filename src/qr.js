// 读发票上的二维码。二维码里的发票号码、开票日期、金额是机器写的，比认字可靠。
import { prepareZXingModule, readBarcodes } from '../vendor/zxing/reader/index.js';

let prepared = false;
function prepare() {
  if (prepared) return;
  const base = new URL('../vendor/zxing/reader/', import.meta.url).href;
  prepareZXingModule({ overrides: { locateFile: (path, prefix) => (path.endsWith('.wasm') ? base + path : prefix + path) } });
  prepared = true;
}

/** 发票种类代码（二维码第 2 段）。真实样本里见过 01/04/10/31/32，其余来自查验接口的代码表 */
export const QR_TYPES = {
  '01': '增值税专用发票', '04': '增值税普通发票', '10': '增值税电子普通发票', '08': '增值税电子专用发票', '20': '增值税电子专用发票',
  '11': '增值税普通发票（卷式）', '14': '增值税电子普通发票（通行费）', '03': '机动车销售统一发票', '15': '二手车销售统一发票',
  '31': '电子发票（增值税专用发票）', '32': '电子发票（普通发票）',
};
/** 二维码里的金额是什么：数电票（31/32）是价税合计；老版增值税发票是不含税金额 */
const TOTAL_KINDS = new Set(['31', '32', '33', '34', '51', '61', '83', '84']);
const EXCL_KINDS = new Set(['01', '04', '10', '08', '20', '11', '14', '03', '85']);

/** 解析二维码文字："01,32,,26337200000002347598,103.47,20260624,,XXXX" */
export function parseFapiaoQr(text) {
  const parts = String(text || '').trim().split(/[,，]/).map(s => s.trim());
  if (parts.length < 6 || !/^\d{2}$/.test(parts[0])) return null;
  const [version, typeCode, code, number, amount, date, check] = parts;
  if (!/^\d{8,20}$/.test(number) || !/^\d{8}$/.test(date)) return null;
  const y = +date.slice(0, 4), m = +date.slice(4, 6), d = +date.slice(6, 8);
  if (y < 1990 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return null;
  return {
    raw: String(text).trim(), version, typeCode, typeName: QR_TYPES[typeCode] || null,
    code: /^\d{10,12}$/.test(code) ? code : null,
    number,
    amount: /^-?\d+(\.\d+)?$/.test(amount) ? amount : null,
    amountKind: TOTAL_KINDS.has(typeCode) ? 'total' : EXCL_KINDS.has(typeCode) ? 'excl_tax' : 'unknown',
    date: `${date.slice(0, 4)}-${date.slice(4, 6)}-${date.slice(6, 8)}`,
    checkCode: check && /^\d{20}$/.test(check) ? check : null,
  };
}

/**
 * 在图片里找发票二维码。imageData: ImageData（或 {data,width,height}）
 * 返回 {…解析结果, angle}，angle 是二维码的旋转角（度），可用来判断照片拍横了。
 */
export async function decodeQr(imageData) {
  prepare();
  let results = [];
  try {
    results = await readBarcodes(imageData, { formats: ['QRCode'], tryHarder: true, tryRotate: true, maxNumberOfSymbols: 4 });
  } catch (e) {
    console.warn('二维码读取失败', e);
    prepared = false;          // 可能是读码组件没加载成功（网络抖动），下次重新准备
    return null;
  }
  for (const r of results) {
    const p = parseFapiaoQr(r.text);
    if (!p) continue;
    const pos = r.position;
    const angle = pos ? Math.atan2(pos.topRight.y - pos.topLeft.y, pos.topRight.x - pos.topLeft.x) * 180 / Math.PI : 0;
    const pts = pos ? [pos.topLeft, pos.topRight, pos.bottomRight, pos.bottomLeft] : [];
    const box = pts.length ? { x: Math.min(...pts.map(q => q.x)), y: Math.min(...pts.map(q => q.y)), x2: Math.max(...pts.map(q => q.x)), y2: Math.max(...pts.map(q => q.y)), imgW: imageData.width } : null;
    return { ...p, angle, box };
  }
  return null;
}
