// 读 Word：把里面贴的发票图片按在文档里出现的先后顺序取出来。浏览器和 node 通用（不用 DOM）。
// 支持：.docx（含裁剪、修订删除、文本框、拼接文档、嵌入的 PDF 附件）、旧版 .doc / .wps、
//       Word 2003 XML、Flat OPC、单个文件网页（MHT）、HTML、RTF。
// 返回 { images:[{name,type,data,crop?}], skipped:[{name,reason}], hasText, attachments:[{name,type,data}], kind }
// crop = [左, 上, 右, 下] 各边裁掉的比例（0–1）。打不开时抛出带中文说明的错误。
import { unzipSync, strFromU8, strToU8 } from '../vendor/fflate/index.js';

const BAD = '这个 Word 文件打不开（可能已经损坏）。请重新保存一份 .docx，或者把发票截图后再上传。';
export const OFD_MSG = '这是 OFD 格式的电子发票，暂时读不了。开票时一般会同时给 PDF 版，请上传 PDF 或者截图。';
const VECTOR = /\.(emf|wmf|emz|wmz|svg)$/i;
const RNS = /^(?:http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006|http:\/\/purl\.oclc\.org\/ooxml\/officeDocument)\/relationships$/;

function sniffImage(d) {
  if (d.length >= 8 && d[0] === 0x89 && d[1] === 0x50 && d[2] === 0x4e && d[3] === 0x47) return 'image/png';
  if (d.length >= 3 && d[0] === 0xff && d[1] === 0xd8 && d[2] === 0xff) return 'image/jpeg';
  if (d.length >= 6 && d[0] === 0x47 && d[1] === 0x49 && d[2] === 0x46) return 'image/gif';
  if (d.length >= 2 && d[0] === 0x42 && d[1] === 0x4d) return 'image/bmp';
  if (d.length >= 12 && d[0] === 0x52 && d[1] === 0x49 && d[8] === 0x57 && d[9] === 0x45) return 'image/webp';
  return null;
}
const isEmfWmf = d => (d.length > 44 && d[0] === 1 && d[40] === 0x20 && d[41] === 0x45 && d[42] === 0x4d && d[43] === 0x46) || (d[0] === 0xd7 && d[1] === 0xcd && d[2] === 0xc6 && d[3] === 0x9a);
const unxml = s => s.replace(/&(amp|lt|gt|quot|apos|#x?[0-9a-f]+);/gi, (m, e) => ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" })[e.toLowerCase()] ?? String.fromCodePoint(e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : +e.slice(1)));
const attrs = s => { const o = {}; for (const m of s.matchAll(/([\w.-]+:)?([\w.-]+)\s*=\s*(["'])([\s\S]*?)\3/g)) o[(m[1] || '') + m[2]] = unxml(m[4]); return o; };
const b64 = s => { const bin = atob(s.replace(/[^A-Za-z0-9+/=]/g, '')); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; };

function parseRels(xml) {
  const rels = new Map();
  for (const m of xml.matchAll(/<(?:[\w.-]+:)?Relationship\b([^>]*?)\/?>/g)) {
    const a = attrs(m[1]);
    if (a.Id && a.Target != null) rels.set(a.Id, { target: a.Target, type: a.Type || '', external: a.TargetMode === 'External' });
  }
  return rels;
}
function resolvePath(base, target) {
  let t = target.replace(/\\/g, '/');
  try { t = decodeURIComponent(t); } catch { /* keep */ }
  if (t.startsWith('/')) return t.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const seg of t.split('/')) { if (seg === '..') parts.pop(); else if (seg && seg !== '.') parts.push(seg); }
  return parts.join('/');
}
const relsPathOf = part => part.replace(/[^/]*$/, m => `_rels/${m}.rels`);
const decodeXml = u => (u[0] === 0xff && u[1] === 0xfe) ? new TextDecoder('utf-16le').decode(u) : (u[0] === 0xfe && u[1] === 0xff) ? new TextDecoder('utf-16be').decode(u) : strFromU8(u);

/** Walk the main part in document order; skip tracked deletions / move-from; tag OLE previews; keep crops. */
function collectRefs(xml) {
  const rp = new Set(['r']);
  for (const m of xml.matchAll(/xmlns:([\w.-]+)\s*=\s*["']([^"']+)["']/g)) if (RNS.test(m[2])) rp.add(m[1]);
  const rid = a => { for (const p of rp) for (const k of ['embed', 'id', 'pict']) if (a[`${p}:${k}`]) return a[`${p}:${k}`]; for (const k in a) if (/:relid$/.test(k)) return a[k]; return null; };
  const link = a => { for (const p of rp) if (a[`${p}:link`]) return a[`${p}:link`]; return null; };
  const refs = [];
  let del = 0, obj = null;
  const ac = [];   // mc:AlternateContent stack: ignore a Fallback when its Choice already gave a picture
  const re = /<(\/?)(?:[\w.-]+:)?(del|moveFrom|object|blip|imagedata|srcRect|OLEObject|altChunk|AlternateContent|Choice|Fallback)\b([^>]*?)(\/?)>/g;
  for (const m of xml.matchAll(re)) {
    const [, close, tag, rest, selfClose] = m;
    if (tag === 'AlternateContent') { if (close) ac.pop(); else if (!selfClose) ac.push({ start: 0, had: false, skip: false }); continue; }
    if (tag === 'Choice' && ac.length) { const t = ac[ac.length - 1]; if (!close) t.start = refs.length; else t.had = t.had || refs.length > t.start; continue; }
    if (tag === 'Fallback' && ac.length) { ac[ac.length - 1].skip = !close && ac[ac.length - 1].had; continue; }
    if (ac.some(t => t.skip)) continue;
    if (tag === 'del' || tag === 'moveFrom') { if (selfClose) continue; del += close ? -1 : 1; if (del < 0) del = 0; continue; }
    if (tag === 'object') { if (close) { if (obj) refs.push(obj); obj = null; } else if (!selfClose) obj = { kind: 'ole', preview: null, ole: null, progId: '' }; continue; }
    if (close || del) continue;
    const a = attrs(rest);
    if (tag === 'OLEObject' && obj) { obj.ole = rid(a); obj.progId = a.ProgID || ''; continue; }
    if (tag === 'altChunk') { refs.push({ kind: 'chunk', id: rid(a) }); continue; }
    if (tag === 'srcRect') { const last = refs[refs.length - 1]; if (last && last.kind === 'img') { const c = ['l', 't', 'r', 'b'].map(k => (+a[k] || 0) / 100000); if (c.some(Boolean)) last.crop = c; } continue; }
    const id = rid(a), lk = link(a);
    if (obj && tag === 'imagedata') { obj.preview = id; continue; }
    if (tag === 'imagedata') {
      const f = v => (v ? (/f$/.test(v) ? parseFloat(v) / 65536 : parseFloat(v)) : 0);
      const c = [f(a.cropleft), f(a.croptop), f(a.cropright), f(a.cropbottom)];
      refs.push({ kind: 'img', id, link: lk, crop: c.some(Boolean) ? c : undefined });
    } else refs.push({ kind: 'img', id, link: lk });
  }
  return refs;
}

/** Central directory: name -> {crc, size} without inflating anything (for dedupe of identical pictures). */
function centralDir(d) {
  let e = d.length - 22; while (e > 0 && !(d[e] === 0x50 && d[e + 1] === 0x4b && d[e + 2] === 5 && d[e + 3] === 6)) e--;
  const dv = new DataView(d.buffer, d.byteOffset, d.byteLength), out = new Map();
  let o = dv.getUint32(e + 16, true); const n = dv.getUint16(e + 10, true);
  for (let i = 0; i < n && o + 46 <= d.length; i++) {
    const fl = dv.getUint16(o + 28, true), xl = dv.getUint16(o + 30, true), cl = dv.getUint16(o + 32, true);
    const name = strFromU8(d.subarray(o + 46, o + 46 + fl), !(dv.getUint16(o + 8, true) & 2048));
    out.set(name, { crc: dv.getUint32(o + 16, true), size: dv.getUint32(o + 24, true) });
    o += 46 + fl + xl + cl;
  }
  return out;
}

/** Files can come from a zip (lazy) or from a Flat-OPC XML (already decoded). */
function zipSource(bytes) {
  const cd = centralDir(bytes);
  const meta = unzipSync(bytes, { filter: f => /\.(xml|rels)$/i.test(f.name) && f.originalSize < 64 << 20 });
  return {
    has: p => cd.has(p), names: () => [...cd.keys()], key: p => { const c = cd.get(p); return c ? `${c.crc}:${c.size}` : p; },
    text: p => (meta[p] ? decodeXml(meta[p]) : null),
    bytes: p => (meta[p] || (cd.has(p) ? unzipSync(bytes, { filter: f => f.name === p })[p] : null)),
  };
}
function mapSource(files) {
  return { has: p => p in files, names: () => Object.keys(files), key: p => p, text: p => (files[p] ? decodeXml(files[p]) : null), bytes: p => files[p] || null };
}

function fromPackage(src, depth) {
  if (src.has('OFD.xml') && !src.has('word/document.xml')) throw new Error(OFD_MSG);
  const root = src.text('_rels/.rels');
  const mainRel = root && [...parseRels(root).values()].find(r => /\/officeDocument$/.test(r.type));
  let main = mainRel ? resolvePath('', mainRel.target) : 'word/document.xml';
  if (!src.has(main)) main = src.names().find(n => /^word\/document\d*\.xml$/i.test(n)) || main;
  const xml = src.text(main);
  if (xml == null) throw new Error('这个文件不是 Word 文档（里面没有正文）。如果是从别的软件导出的，请用 Word / WPS 打开后另存为 .docx。');
  const rels = parseRels(src.text(relsPathOf(main)) || '');
  const refs = collectRefs(xml);
  const images = [], skipped = [], attachments = [], seen = new Set();
  const take = (path, crop, label) => {
    const key = src.key(path) + (crop ? `#${crop.join(',')}` : '');
    if (seen.has(key)) return; seen.add(key);
    const name = label || path.split('/').pop();
    if (!src.has(path)) { skipped.push({ name, reason: '图片文件在 Word 里缺失（文件可能不完整）' }); return; }
    if (VECTOR.test(path)) { skipped.push({ name, reason: '矢量图（EMF/WMF/SVG）浏览器打不开' }); return; }
    const d = src.bytes(path), type = d && sniffImage(d);
    if (!type) { skipped.push({ name, reason: d && isEmfWmf(d) ? '矢量图（EMF/WMF/SVG）浏览器打不开' : '这种图片格式（如 TIFF）浏览器打不开' }); return; }
    // lazy: getter re-reads from the zip each time, so the pipeline holds one picture at a time
    const entry = { name, type, ...(crop ? { crop } : {}) };
    Object.defineProperty(entry, 'data', { enumerable: true, get: () => src.bytes(path) });
    images.push(entry);
  };
  let resolved = 0;
  for (const r of refs) {
    if (r.kind === 'ole') {
      const ole = r.ole && rels.get(r.ole);
      const p = ole && !ole.external ? resolvePath(main, ole.target) : null;
      const d = p && src.bytes(p);
      const pdf = d && pdfIn(d);
      if (pdf) attachments.push({ name: (p.split('/').pop() || 'attachment').replace(/\.\w+$/, '.pdf'), type: 'application/pdf', data: pdf });
      else skipped.push({ name: p ? p.split('/').pop() : 'object', reason: /Excel|Word|PowerPoint/i.test(r.progId) ? '嵌入的 Office 附件（图标），不是图片' : '嵌入的附件（图标），不是图片' });
      resolved++; continue;
    }
    if (r.kind === 'chunk') {
      const rel = rels.get(r.id); if (!rel) continue;
      const p = resolvePath(main, rel.target), d = src.bytes(p); resolved++;
      if (!d) continue;
      try { const sub = depth < 2 ? anyImages(d, depth + 1) : null; if (sub) { images.push(...sub.images); skipped.push(...sub.skipped); attachments.push(...sub.attachments); } } catch { /* ignore */ }
      continue;
    }
    // prefer the embedded copy; only fall back to r:link when there is no embedded one
    const rel = rels.get(r.id) || rels.get(r.link);
    if (!rel) continue;
    resolved++;
    if (rel.external) { skipped.push({ name: rel.target.split('/').pop(), reason: '链接到外部的图片，Word 里没有存这张图' }); continue; }
    take(resolvePath(main, rel.target), r.crop);
  }
  if (!resolved) {
    // nothing in the body resolved: take media that no header/footer/numbering/glossary part points at
    const elsewhere = new Set();
    for (const n of src.names()) if (/^word\/(?:.*\/)?_rels\/.*\.rels$/.test(n) && n !== relsPathOf(main)) {
      const base = n.replace(/_rels\/(.*)\.rels$/, '$1');
      for (const r of parseRels(src.text(n) || '').values()) if (!r.external) elsewhere.add(resolvePath(base, r.target));
    }
    src.names().filter(p => /^word\/media\//.test(p) && !elsewhere.has(p)).sort((a, b) => a.localeCompare(b, 'en', { numeric: true })).forEach(p => take(p));
  }
  const hasText = /<(?:[\w.-]+:)?t[ >][^<]*[一-龥\w]/.test(xml);
  return { images, skipped, hasText, attachments };
}

function pdfIn(d) {
  for (let i = 0; i + 5 < d.length; i++) if (d[i] === 0x25 && d[i + 1] === 0x50 && d[i + 2] === 0x44 && d[i + 3] === 0x46 && d[i + 4] === 0x2d) {
    for (let j = d.length - 5; j > i; j--) if (d[j] === 0x25 && d[j + 1] === 0x25 && d[j + 2] === 0x45 && d[j + 3] === 0x4f && d[j + 4] === 0x46) return d.slice(i, j + 5);
    return null;
  }
  return null;
}

/** Non-zip "Word" files that still carry their pictures inline. */
function fromText(bytes) {
  const s = decodeXml(bytes).replace(/^﻿/, '');
  const images = [], skipped = [], attachments = [];
  const push = (name, data) => { const type = sniffImage(data); if (type) images.push({ name, type, data }); else skipped.push({ name, reason: '这种图片格式（如 TIFF）浏览器打不开' }); };
  if (/^\s*\{\\rtf/.test(s)) {                                     // RTF: \pngblip / \jpegblip hex; skip \nonshppict WMF copies
    const body = s.replace(/\{\\nonshppict[\s\S]*?\}\}/g, '');
    let i = 0;
    for (const m of body.matchAll(/\\(pngblip|jpegblip)\b(?:[^{}]|\{\\\*\\blipuid[^}]*\})*?((?:[0-9a-fA-F]{2}\s*){16,})\}/g)) {
      const hex = m[2].replace(/\s+/g, ''); const u = new Uint8Array(hex.length >> 1);
      for (let k = 0; k < u.length; k++) u[k] = parseInt(hex.substr(k * 2, 2), 16);
      push(`第${++i}张.${m[1] === 'pngblip' ? 'png' : 'jpg'}`, u);
    }
    return { images, skipped, attachments, hasText: true, kind: 'rtf' };
  }
  if (/<pkg:package\b/.test(s)) {                                  // Flat OPC: rebuild the package and reuse the docx logic
    const files = {};
    for (const m of s.matchAll(/<pkg:part\b([^>]*)>([\s\S]*?)<\/pkg:part>/g)) {
      const name = (attrs(m[1])['pkg:name'] || '').replace(/^\//, '');
      const x = /<pkg:xmlData>([\s\S]*?)<\/pkg:xmlData>/.exec(m[2]), b = /<pkg:binaryData>([\s\S]*?)<\/pkg:binaryData>/.exec(m[2]);
      if (x) files[name] = strToU8(x[1]); else if (b) files[name] = b64(b[1]);
    }
    if (!files['_rels/.rels']) files['_rels/.rels'] = strToU8('<Relationships><Relationship Id="r" Type="x/officeDocument" Target="word/document.xml"/></Relationships>');
    return { ...fromPackage(mapSource(files), 1), kind: 'flatopc' };
  }
  if (/<w:wordDocument\b|progid="Word\.Document"/.test(s)) {      // Word 2003 XML: <w:binData> base64 in document order
    const seen = new Set();
    for (const m of s.matchAll(/<w:binData\b([^>]*)>([\s\S]*?)<\/w:binData>/g)) {
      const name = attrs(m[1])['w:name'] || `img${seen.size}`; if (seen.has(name)) continue; seen.add(name);
      push(name.replace(/^wordml:\/\//, ''), b64(m[2]));
    }
    return { images, skipped, attachments, hasText: /<w:t>[^<]*[一-龥\w]/.test(s), kind: 'xml2003' };
  }
  const mime = /boundary\s*=\s*"?([^"\r\n;]+)"?/i.exec(s.slice(0, 4000));
  if (/^(?:[\w-]+:.*\r?\n)*?MIME-Version:/im.test(s.slice(0, 2000)) && mime) {   // MHT: base64 parts, in the order the HTML uses them
    const parts = s.split('--' + mime[1]).slice(1).map(p => { const i = p.search(/\r?\n\r?\n/); return { head: p.slice(0, i), body: p.slice(i).trim() }; });
    const loc = h => (/Content-Location:\s*(\S+)/i.exec(h) || [])[1];
    const html = parts.find(p => /Content-Type:\s*text\/html/i.test(p.head));
    const imgs = parts.filter(p => /Content-Type:\s*image\//i.test(p.head) && /base64/i.test(p.head));
    const htmlText = html ? html.body.replace(/=\r?\n/g, '').replace(/=([0-9A-F]{2})/g, (m, h) => String.fromCharCode(parseInt(h, 16))) : '';
    const rank = p => { const l = loc(p.head) || ''; const k = htmlText.indexOf(l.split('/').pop()); return k < 0 ? 1e12 : k; };
    imgs.sort((a, b) => rank(a) - rank(b)).forEach((p, i) => push((loc(p.head) || `img${i}`).split('/').pop(), b64(p.body)));
    return { images, skipped, attachments, hasText: /[一-龥]/.test(htmlText), kind: 'mht' };
  }
  if (/<html|<body|<img/i.test(s)) {                               // HTML: only data: URIs can be read offline
    let i = 0;
    for (const m of s.matchAll(/<img\b[^>]*?\bsrc\s*=\s*["']data:image\/[\w+.-]+;base64,([^"']+)["']/gi)) push(`第${++i}张`, b64(m[1]));
    const ext = (s.match(/<img\b[^>]*?\bsrc\s*=\s*["']https?:/gi) || []).length;
    if (ext) skipped.push({ name: '网页图片', reason: `${ext} 张图片是网址链接，Word 里没有存这张图` });
    return { images, skipped, attachments, hasText: /[一-龥]/.test(s.replace(/<[^>]*>/g, '')), kind: 'html' };
  }
  return null;
}

function anyImages(bytes, depth = 0) {
  if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b) {
    let src; try { src = zipSource(bytes); } catch { throw new Error(BAD); }
    return fromPackage(src, depth);
  }
  return fromText(bytes);
}

// ---------- 旧版 .doc / .wps（OLE 复合文档）----------
/** 极简 CFB（复合文档）读取：返回 { names: Set, stream(name) → Uint8Array|null } */
function readCfb(d) {
  const dv = new DataView(d.buffer, d.byteOffset, d.byteLength);
  const ss = 1 << dv.getUint16(0x1e, true), mss = 1 << dv.getUint16(0x20, true);
  const cutoff = dv.getUint32(0x38, true) || 4096;
  const sec = n => 512 + n * ss;          // 第 n 个扇区的位置（头部永远占 512 字节，4096 字节扇区时头部补齐到一个扇区）
  const secOff = ss === 4096 ? (n => 4096 + n * 4096) : sec;
  const u32 = o => (o + 4 <= d.length ? dv.getUint32(o, true) : 0xfffffffe);
  // DIFAT → FAT 扇区表
  const fatSecs = [];
  for (let i = 0; i < 109; i++) { const s = u32(0x4c + i * 4); if (s < 0xfffffffa) fatSecs.push(s); }
  let dif = u32(0x44), guard = 0;
  while (dif < 0xfffffffa && guard++ < 1000) {
    const base = secOff(dif);
    for (let i = 0; i < ss / 4 - 1; i++) { const s = u32(base + i * 4); if (s < 0xfffffffa) fatSecs.push(s); }
    dif = u32(base + ss - 4);
  }
  const fat = [];
  for (const s of fatSecs) { const base = secOff(s); for (let i = 0; i < ss / 4; i++) fat.push(u32(base + i * 4)); }
  const chain = (start, max = 1 << 20) => { const out = []; let s = start; while (s < 0xfffffffa && out.length < max) { out.push(s); s = fat[s] ?? 0xfffffffe; } return out; };
  const readChain = (start, size) => {
    const out = new Uint8Array(size); let o = 0;
    for (const s of chain(start)) { if (o >= size) break; const b = secOff(s); const n = Math.min(ss, size - o, Math.max(0, d.length - b)); out.set(d.subarray(b, b + n), o); o += n; }
    return out.subarray(0, o);
  };
  // 目录
  const dirSecs = chain(u32(0x30));
  const entries = [];
  for (const s of dirSecs) {
    const base = secOff(s);
    for (let i = 0; i < ss / 128; i++) {
      const o = base + i * 128; if (o + 128 > d.length) break;
      const nl = dv.getUint16(o + 0x40, true); const type = d[o + 0x42];
      if (!type || nl < 2) continue;
      let name = ''; for (let k = 0; k < nl / 2 - 1; k++) name += String.fromCharCode(dv.getUint16(o + k * 2, true));
      entries.push({ name, type, start: u32(o + 0x74), size: u32(o + 0x78) });
    }
  }
  const root = entries.find(e => e.type === 5);
  let mini = null, minifat = null;
  const miniStream = () => {
    if (!mini) {
      mini = root ? readChain(root.start, root.size) : new Uint8Array(0);
      minifat = [];
      const mf = readChain(u32(0x3c), u32(0x40) * ss);
      const mdv = new DataView(mf.buffer, mf.byteOffset, mf.byteLength);
      for (let i = 0; i + 4 <= mf.length; i += 4) minifat.push(mdv.getUint32(i, true));
    }
    return { mini, minifat };
  };
  const stream = name => {
    const e = entries.find(x => x.type === 2 && x.name === name);
    if (!e) return null;
    if (e.size >= cutoff) return readChain(e.start, e.size);
    const { mini: m, minifat: mf } = miniStream();
    const out = new Uint8Array(e.size); let o = 0, s = e.start, guard2 = 0;
    while (s < 0xfffffffa && o < e.size && guard2++ < 1 << 20) { const n = Math.min(mss, e.size - o); out.set(m.subarray(s * mss, s * mss + n), o); o += n; s = mf[s] ?? 0xfffffffe; }
    return out.subarray(0, o);
  };
  return { names: new Set(entries.map(e => e.name)), stream };
}

/** 在一段字节里按顺序找出完整的 PNG 和 JPEG（旧版 Word 把图片原样存在 Data / WordDocument 流里） */
function scanRawImages(u) {
  const out = [];
  let i = 0;
  while (i < u.length - 8) {
    if (u[i] === 0x89 && u[i + 1] === 0x50 && u[i + 2] === 0x4e && u[i + 3] === 0x47 && u[i + 4] === 0x0d && u[i + 5] === 0x0a) {
      let p = i + 8, end = -1;
      while (p + 12 <= u.length) {
        const len = ((u[p] << 24) | (u[p + 1] << 16) | (u[p + 2] << 8) | u[p + 3]) >>> 0;
        const type = String.fromCharCode(u[p + 4], u[p + 5], u[p + 6], u[p + 7]);
        if (!/^[A-Za-z]{4}$/.test(type) || len > u.length) break;
        p += 12 + len;
        if (type === 'IEND') { end = p; break; }
      }
      if (end > 0) { if (end - i >= 2048) out.push(u.slice(i, end)); i = end; continue; }
    } else if (u[i] === 0xff && u[i + 1] === 0xd8 && u[i + 2] === 0xff) {
      let p = i + 2, end = -1;
      while (p + 4 <= u.length) {
        if (u[p] !== 0xff) break;
        while (u[p] === 0xff && p < u.length) p++;
        const m = u[p++];
        if (m === 0xd9) { end = p; break; }
        if ((m >= 0xd0 && m <= 0xd7) || m === 0x01) continue;
        const len = (u[p] << 8) | u[p + 1];
        p += len;
        if (m === 0xda) {                 // 扫描数据：找下一个真正的标记
          while (p + 1 < u.length && !(u[p] === 0xff && u[p + 1] !== 0 && !(u[p + 1] >= 0xd0 && u[p + 1] <= 0xd7))) p++;
        }
      }
      if (end > 0) { if (end - i >= 2048) out.push(u.slice(i, end)); i = end; continue; }
    }
    i++;
  }
  return out;
}

function fromOle(bytes) {
  let cfb = null;
  try { cfb = readCfb(bytes); } catch { /* 结构不对，下面按"旧格式"处理 */ }
  // 加了密码的 .docx 外面也是这种格式：目录里有 EncryptionInfo（读目录失败时，直接在字节里找这个名字）
  const hasName = name => {
    if (cfb && cfb.names.has(name)) return true;
    const u = new Uint8Array(name.length * 2);
    for (let i = 0; i < name.length; i++) u[i * 2] = name.charCodeAt(i);
    outer: for (let i = 0; i + u.length < bytes.length; i++) { for (let k = 0; k < u.length; k++) if (bytes[i + k] !== u[k]) continue outer; return true; }
    return false;
  };
  if (hasName('EncryptionInfo') || hasName('EncryptedPackage')) {
    throw new Error('这个 Word 文件设了打开密码，读不了。请在 Word / WPS 里去掉密码后再上传，或者把里面的发票截图后再上传。');
  }
  const images = [], skipped = [];
  if (cfb && (cfb.names.has('WordDocument') || cfb.names.has('WpsCustomData'))) {
    const seen = new Set();
    let n = 0;
    for (const name of ['Data', 'WordDocument']) {
      const s = cfb.stream(name);
      if (!s) continue;
      for (const img of scanRawImages(s)) {
        const key = img.length + ':' + img[img.length >> 1] + ':' + img[img.length >> 2];
        if (seen.has(key)) continue;
        seen.add(key);
        images.push({ name: `第${++n}张.${img[0] === 0x89 ? 'png' : 'jpg'}`, type: img[0] === 0x89 ? 'image/png' : 'image/jpeg', data: img });
      }
    }
  }
  if (!images.length) throw new Error('这个 Word 文件是旧格式（.doc / .wps），里面没有读到图片。请在 WPS / Word 里"另存为 .docx"，或者把里面的发票截图后再上传。');
  return { images, skipped, attachments: [], hasText: true, kind: 'doc' };
}

export function docxImages(bytes) {
  if (!bytes.length) throw new Error('这个 Word 文件是空的（0 KB），可能没下载完整。请在微信里先点开把文件下载完，再重新选择。');
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) return fromOle(bytes);
  const s4 = String.fromCharCode(...bytes.slice(0, 5));
  if (s4 === '%PDF-') throw new Error('这个文件其实是 PDF（只是扩展名写成了 Word）。请把扩展名改成 .pdf 再传，或者直接选 PDF。');
  const r = anyImages(bytes);
  if (r) return r;
  throw new Error(BAD);
}
