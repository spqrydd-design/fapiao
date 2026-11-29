// 读 Word（.docx）：把里面贴的图片按在文档里出现的先后顺序取出来。浏览器和 node 通用（不用 DOM）。
import { unzipSync, strFromU8 } from '../vendor/fflate/index.js';

const IMG_TYPES = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jpe: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp',
};
const VECTOR = /\.(emf|wmf|emz|wmz|svg)$/i;

export const isDocxName = name => /\.docx$/i.test(name || '');
export const isOldDocName = name => /\.(doc|wps|rtf)$/i.test(name || '');

/** 看文件开头判断格式：'zip'（docx 是 zip 压缩包）| 'ole'（旧版 .doc/.wps 或加了密码的 docx）| 'rtf' | 'html'（网页另存的"Word"）| null */
export function sniffContainer(bytes) {
  if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b) return 'zip';
  if (bytes.length >= 8 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) return 'ole';
  const head = String.fromCharCode(...bytes.slice(0, 600)).replace(/^\uFEFF|^\xEF\xBB\xBF/, '').trimStart().toLowerCase();
  if (head.startsWith('{\\rtf')) return 'rtf';
  if (head.startsWith('<') || head.startsWith('mime-version') || /<html|<\?xml|content-type:\s*multipart/.test(head)) return 'html';
  return null;
}

/** 按图片的真实内容（而不是扩展名）判断类型 */
function sniffImage(d) {
  if (d.length >= 8 && d[0] === 0x89 && d[1] === 0x50 && d[2] === 0x4e && d[3] === 0x47) return 'image/png';
  if (d.length >= 3 && d[0] === 0xff && d[1] === 0xd8 && d[2] === 0xff) return 'image/jpeg';
  if (d.length >= 6 && d[0] === 0x47 && d[1] === 0x49 && d[2] === 0x46) return 'image/gif';
  if (d.length >= 2 && d[0] === 0x42 && d[1] === 0x4d) return 'image/bmp';
  if (d.length >= 12 && d[0] === 0x52 && d[1] === 0x49 && d[2] === 0x46 && d[3] === 0x46 && d[8] === 0x57 && d[9] === 0x45 && d[10] === 0x42 && d[11] === 0x50) return 'image/webp';
  return null;
}

function parseRels(xml) {
  const rels = new Map();
  for (const m of xml.matchAll(/<Relationship\b([^>]*?)\/?>/g)) {
    const attr = name => (new RegExp(`\\b${name}="([^"]*)"`).exec(m[1]) || [])[1];
    const id = attr('Id'), target = attr('Target');
    if (id && target) rels.set(id, { target, external: attr('TargetMode') === 'External' });
  }
  return rels;
}

function resolvePath(base, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg && seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

/**
 * 取出图片。返回 { images: [{name, type, data}], skipped: [{name, reason}], hasText }
 * 打不开时抛出带中文说明的错误。
 */
export function docxImages(bytes) {
  const kind = sniffContainer(bytes);
  if (kind === 'ole') throw new Error('这个 Word 文件是旧格式（.doc / .wps），或者设了打开密码，读不了。请在 Word / WPS 里"另存为 .docx"（不设密码），或者把里面的发票截图后再上传。');
  if (kind === 'rtf') throw new Error('这是 RTF 格式的文档，读不了。请在 Word / WPS 里"另存为 .docx"，或者把发票截图后再上传。');
  if (kind === 'html') throw new Error('这个"Word"其实是网页格式另存的，读不了。请用 Word / WPS 打开后"另存为 .docx"，或者把发票截图后再上传。');
  if (!bytes.length) throw new Error('这个 Word 文件是空的。');
  if (kind !== 'zip') throw new Error('这个 Word 文件打不开（可能已经损坏）。请重新保存一份 .docx，或者把发票截图后再上传。');
  let zip;
  try {
    zip = unzipSync(bytes, { filter: f => f.name.startsWith('word/') || f.name === '[Content_Types].xml' });
  } catch {
    throw new Error('这个 Word 文件打不开（可能已经损坏）。请重新保存一份 .docx，或者把发票截图后再上传。');
  }
  const docPath = 'word/document.xml';
  if (!zip[docPath]) throw new Error('这个文件不是 Word 文档。');
  const xml = strFromU8(zip[docPath]);
  const relsFile = zip['word/_rels/document.xml.rels'];
  const rels = relsFile ? parseRels(strFromU8(relsFile)) : new Map();

  // 正文里引用图片的地方，按出现顺序：新式 <a:blip r:embed>，旧式（WPS、老 Word）<v:imagedata r:id>
  const order = [];
  for (const m of xml.matchAll(/<a:blip\b[^>]*?\br:(?:embed|link)="([^"]+)"|<v:imagedata\b[^>]*?\br:id="([^"]+)"/g)) order.push(m[1] || m[2]);

  const seen = new Set();
  const images = [], skipped = [];
  const take = (path, label) => {
    if (seen.has(path)) return;
    seen.add(path);
    const data = zip[path];
    const name = label || path.split('/').pop();
    if (!data) { skipped.push({ name, reason: '链接到外部的图片，Word 里没有存这张图' }); return; }
    if (VECTOR.test(path)) { skipped.push({ name, reason: '矢量图（EMF/WMF）浏览器打不开' }); return; }
    // 以图片内容为准（有的 Word 里扩展名和实际格式不一致）
    const type = sniffImage(data);
    if (!type) { skipped.push({ name, reason: IMG_TYPES[(path.split('.').pop() || '').toLowerCase()] ? '图片已损坏' : '这种图片格式（如 TIFF）浏览器打不开' }); return; }
    images.push({ name, type, data });
  };
  for (const id of order) {
    const rel = rels.get(id);
    if (!rel) continue;
    if (rel.external) { skipped.push({ name: rel.target.split('/').pop(), reason: '链接到外部的图片，Word 里没有存这张图' }); continue; }
    take(resolvePath(docPath, rel.target));
  }
  // 正文里没引用到、但压缩包里有的图片（比如在文本框里的写法比较特殊）：按文件名顺序补在后面
  const rest = Object.keys(zip).filter(p => p.startsWith('word/media/') && !seen.has(p))
    .sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
  // 只补那些正文完全没引用图片时的情况，免得把页眉里的 logo 也当成发票
  if (!order.length) for (const p of rest) take(p);
  const hasText = /<w:t[ >][^<]*[一-龥\w]/.test(xml);
  return { images, skipped, hasText };
}
