// 极简 DOCX 生成器：Word 里只放发票图片（纯图片，无文字），按给定顺序紧凑排在 A4 竖版上。
// 横版发票（约 1.6:1）一页两张；竖长图（如火车票截图）放得下就和别的图同页，放不下单独一页。
// 不用 DOM、不用 Node 专有 API：浏览器（iOS Safari / 安卓 Chrome / 鸿蒙 / 微信内置）和 node 都能直接跑。
// 返回 zip 字节（Uint8Array），由调用方包成 Blob 下载。
import { zipSync, strToU8 } from '../vendor/fflate/index.js';

// ---- 单位 ----
const EMU_PER_TWIP = 635;            // 1 twip = 1/1440 英寸 = 635 EMU
const TWIPS_PER_CM = 1440 / 2.54;    // 1 cm = 360000 EMU = 566.93 twip
const A4 = { w: 11906, h: 16838 };   // A4 竖版，单位 twip

// 图片所在行的高度 = 图片高 + 段落字体的"下沉"。段落字号已压到 1 磅（IMG_SZ），
// 再给每张图预留 0.15 cm 余量，保证 JS 算好的分页在 Word / WPS / Pages / LibreOffice 里不会被挤乱。
const LINE_SLACK_EMU = 54000;
const IMG_SZ = 2;                    // 图片段落字号，半磅为单位：2 = 1pt

const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
};
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const TYPES = {
  jpeg: { ext: 'jpeg', mime: 'image/jpeg' },
  png: { ext: 'png', mime: 'image/png' },
};

const esc = s => String(s).replace(/[<>&"']/g, c => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;', "'": '&apos;' }[c]));

// ---- 图片字节小工具 ----

/** 看文件头判断真实格式：'png' | 'jpeg' | null */
function sniffType(d) {
  if (d.length >= 8 && d[0] === 0x89 && d[1] === 0x50 && d[2] === 0x4e && d[3] === 0x47 && d[4] === 0x0d && d[5] === 0x0a && d[6] === 0x1a && d[7] === 0x0a) return 'png';
  if (d.length >= 3 && d[0] === 0xff && d[1] === 0xd8 && d[2] === 0xff) return 'jpeg';
  return null;
}

/** 从文件头读像素尺寸（PNG 的 IHDR、JPEG 的 SOFn），读不到返回 null */
function readSize(d, type) {
  const u16 = i => (d[i] << 8) | d[i + 1];
  if (type === 'png') {
    if (d.length < 24) return null;
    const u32 = i => ((d[i] << 24) >>> 0) + (d[i + 1] << 16) + (d[i + 2] << 8) + d[i + 3];
    return { width: u32(16), height: u32(20) };
  }
  // JPEG：逐段跳过，直到遇到 SOF0..SOF15（C4=DHT、C8=JPG、CC=DAC 不是 SOF）
  let i = 2;
  while (i + 9 < d.length) {
    if (d[i] !== 0xff) return null;
    const m = d[i + 1];
    if (m === 0xff) { i++; continue; }                         // 填充字节
    if (m === 0x01 || (m >= 0xd0 && m <= 0xd9)) { i += 2; continue; } // 无长度的标记
    if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
      return { width: u16(i + 7), height: u16(i + 5) };
    }
    if (m === 0xda) return null;                                // 到了图像数据还没找到
    i += 2 + u16(i + 2);
  }
  return null;
}

/** 检查并整理一张输入图片 */
function normalizeImage(img, i) {
  if (!img || typeof img !== 'object') throw new TypeError(`images[${i}] 不是对象`);
  let data = img.data;
  // 用 toString 判断而不是 instanceof：来自 iframe 等别的 realm 的 ArrayBuffer 也能认
  const tag = Object.prototype.toString.call(data);
  if (tag === '[object ArrayBuffer]' || tag === '[object SharedArrayBuffer]') data = new Uint8Array(data);
  else if (ArrayBuffer.isView(data) && !(data instanceof Uint8Array)) data = new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
  if (!(data instanceof Uint8Array) || data.length === 0) throw new TypeError(`images[${i}].data 必须是非空 Uint8Array`);

  // 以文件头为准（防止标错类型导致 Word 里显示红叉）；只支持 Word 全平台都认的 JPEG / PNG
  const declared = String(img.type || '').toLowerCase().replace(/^image\//, '').replace(/^jpg$/, 'jpeg');
  const type = sniffType(data);
  if (!type) throw new Error(`images[${i}] 不是 JPEG/PNG（声明类型：${declared || '无'}），请先转成 JPEG 或 PNG`);

  // 宽高：优先用调用方给的（已按 EXIF 方向摆正的显示尺寸），缺了再从文件头读
  let { width, height } = img;
  if (!(width > 0 && height > 0 && Number.isFinite(width) && Number.isFinite(height))) {
    const s = readSize(data, type);
    if (!s || !(s.width > 0 && s.height > 0)) throw new Error(`images[${i}] 缺少有效的 width/height，且无法从文件头读出`);
    ({ width, height } = s);
  }
  return { data, type, ext: TYPES[type].ext, mime: TYPES[type].mime, width, height };
}

// ---- 排版 ----

/**
 * 只算排版，不生成文件（buildDocx 内部用，也方便界面预估页数、测试核对尺寸）。
 * 返回 { pageTwips, marginTwips, gapTwips, usable: { cx, cy }, pages: [[{ index, cx, cy }]] }，尺寸单位 EMU。
 */
export function planDocxLayout(opts = {}) {
  const { imgs, ...plan } = layout(opts); // 不把图片字节带出去
  return plan;
}

function layout({ images = [], marginCm = 1.27, gapCm = 0.5, maxPerPage = 2 } = {}) {
  if (!Array.isArray(images)) throw new TypeError('images 必须是数组');
  if (!(marginCm >= 0) || !(gapCm >= 0)) throw new RangeError('marginCm / gapCm 不能为负数');
  maxPerPage = Math.floor(maxPerPage);
  if (!(maxPerPage >= 1)) throw new RangeError('maxPerPage 至少为 1');

  const marginTwips = Math.round(marginCm * TWIPS_PER_CM);
  const gapTwips = Math.round(gapCm * TWIPS_PER_CM);
  const usable = {
    cx: (A4.w - 2 * marginTwips) * EMU_PER_TWIP,
    cy: (A4.h - 2 * marginTwips) * EMU_PER_TWIP,
  };
  const gap = gapTwips * EMU_PER_TWIP;
  // 横图高度上限：保证两张一定能放进一页；竖图上限：整页可用高度（放得下别的就同页，否则独占一页）
  const halfCap = Math.floor((usable.cy - gap - 2 * LINE_SLACK_EMU) / 2);
  const fullCap = usable.cy - LINE_SLACK_EMU;
  if (usable.cx < 360000 || halfCap < 360000) throw new RangeError('页边距或图片间距太大，页面放不下图片');

  const norm = images.map(normalizeImage);
  const pages = [];
  let cur = null, used = 0;
  norm.forEach((img, index) => {
    const ratio = img.height / img.width;
    const cap = img.width >= img.height && maxPerPage >= 2 ? halfCap : fullCap;
    // 先撑满可用宽度（小图也放大，方便看清），超高再按高度缩，始终保持宽高比
    let cx = usable.cx, cy = Math.floor(usable.cx * ratio);
    if (cy > cap) { cy = cap; cx = Math.floor(cap / ratio); }
    cx = Math.max(1, cx); cy = Math.max(1, cy);

    const need = gap + cy + LINE_SLACK_EMU;
    if (!cur || cur.length >= maxPerPage || used + need > usable.cy) {
      cur = []; pages.push(cur); used = cy + LINE_SLACK_EMU;
    } else {
      used += need;
    }
    cur.push({ index, cx, cy });
  });

  return { pageTwips: { ...A4 }, marginTwips, gapTwips, usable, pages, imgs: norm };
}

// ---- XML 片段 ----

function imageParagraph({ id, rid, name, cx, cy, pageBreak, before }) {
  // pPr 子元素顺序必须符合规范（pageBreakBefore → snapToGrid → spacing → jc → rPr），乱序会让 Word 报"修复"
  return '<w:p><w:pPr>' +
    (pageBreak ? '<w:pageBreakBefore/>' : '') +
    '<w:snapToGrid w:val="0"/>' +
    `<w:spacing w:before="${before}" w:after="0" w:line="240" w:lineRule="auto"/>` +
    '<w:jc w:val="center"/>' +
    `<w:rPr><w:sz w:val="${IMG_SZ}"/><w:szCs w:val="${IMG_SZ}"/></w:rPr>` +
    '</w:pPr>' +
    `<w:r><w:rPr><w:noProof/><w:sz w:val="${IMG_SZ}"/><w:szCs w:val="${IMG_SZ}"/></w:rPr><w:drawing>` +
    '<wp:inline distT="0" distB="0" distL="0" distR="0">' +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
    `<wp:docPr id="${id}" name="Picture ${id}"/>` +
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
    `<a:graphic><a:graphicData uri="${NS.pic}"><pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="${id}" name="${esc(name)}"/><pic:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></pic:cNvPicPr></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
}

const STYLES_XML = XML_HEAD +
  `<w:styles xmlns:w="${NS.w}">` +
  '<w:docDefaults>' +
  '<w:rPrDefault><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
  '</w:styles>';

// compatibilityMode=15：Word 不会在标题栏显示"兼容模式"
const SETTINGS_XML = XML_HEAD +
  `<w:settings xmlns:w="${NS.w}">` +
  '<w:defaultTabStop w:val="420"/>' +
  '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' +
  '</w:settings>';

/**
 * 生成只含图片的 .docx。
 * @param {object} opts
 * @param {Array<{data: Uint8Array, type: 'jpeg'|'png', width: number, height: number}>} opts.images 按顺序排列；width/height 为像素（缺省时从文件头读）
 * @param {number} [opts.marginCm=1.27] 四边页边距（厘米）
 * @param {number} [opts.gapCm=0.5]     同页两张图之间的间距（厘米）
 * @param {number} [opts.maxPerPage=2]  每页最多几张
 * @returns {Uint8Array} docx 文件字节
 */
export function buildDocx({ images = [], marginCm = 1.27, gapCm = 0.5, maxPerPage = 2 } = {}) {
  const plan = layout({ images, marginCm, gapCm, maxPerPage });
  const imgs = plan.imgs;

  // 关系 id：rId1 styles、rId2 settings、rId3.. 依次是图片
  const relId = i => `rId${i + 3}`;
  const mediaName = i => `image${i + 1}.${imgs[i].ext}`;

  let body = '';
  plan.pages.forEach((page, p) => {
    page.forEach((it, k) => {
      body += imageParagraph({
        id: it.index + 1,                 // docPr / cNvPr id 从 1 开始且唯一
        rid: relId(it.index),
        name: mediaName(it.index),
        cx: it.cx, cy: it.cy,
        pageBreak: p > 0 && k === 0,      // 新的一页的第一张：段前分页
        before: k === 0 ? 0 : plan.gapTwips, // 同页第二张起：段前留间距
      });
    });
  });
  if (!body) body = '<w:p/>';           // 没有图片也给一个空段落，保证文件合法

  const m = plan.marginTwips, hf = Math.round(m / 2);
  const sectPr = '<w:sectPr>' +
    `<w:pgSz w:w="${plan.pageTwips.w}" w:h="${plan.pageTwips.h}"/>` +
    `<w:pgMar w:top="${m}" w:right="${m}" w:bottom="${m}" w:left="${m}" w:header="${hf}" w:footer="${hf}" w:gutter="0"/>` +
    '<w:cols w:space="425"/>' +
    '<w:docGrid w:type="default" w:linePitch="312"/>' + // 不对齐网格，避免图片行被撑高
    '</w:sectPr>';

  const documentXml = XML_HEAD +
    `<w:document xmlns:w="${NS.w}" xmlns:r="${NS.r}" xmlns:wp="${NS.wp}" xmlns:a="${NS.a}" xmlns:pic="${NS.pic}">` +
    `<w:body>${body}${sectPr}</w:body></w:document>`; // sectPr 必须是 body 的最后一个子元素

  const contentTypes = XML_HEAD +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="jpeg" ContentType="image/jpeg"/>' +
    '<Default Extension="png" ContentType="image/png"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
    '</Types>';

  const rootRels = XML_HEAD +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>` +
    '</Relationships>';

  const docRels = XML_HEAD +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId2" Type="${REL}/settings" Target="settings.xml"/>` +
    imgs.map((_, i) => `<Relationship Id="${relId(i)}" Type="${REL}/image" Target="media/${mediaName(i)}"/>`).join('') +
    '</Relationships>';

  // XML 用 6 级压缩；图片本身已压缩，直接存储（level 0 = stored）
  const files = {
    '[Content_Types].xml': strToU8(contentTypes),
    '_rels/.rels': strToU8(rootRels),
    'word/document.xml': strToU8(documentXml),
    'word/_rels/document.xml.rels': strToU8(docRels),
    'word/styles.xml': strToU8(STYLES_XML),
    'word/settings.xml': strToU8(SETTINGS_XML),
  };
  imgs.forEach((img, i) => { files[`word/media/${mediaName(i)}`] = [img.data, { level: 0 }]; });
  return zipSync(files, { level: 6 });
}
