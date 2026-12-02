// 极简 XLSX 写入器 —— 纯 ES module，浏览器和 node 通用（不用 DOM / Buffer / fs）。
// 目标：Excel / WPS / Numbers / 手机预览打开时不弹“修复”提示。
//
//   import { buildXlsx } from './xlsx.js';
//   const bytes = buildXlsx({ sheets: [...] });          // Uint8Array
//   new Blob([bytes], { type: XLSX_MIME });              // 调用方自己包 Blob
//
// 设计要点：
// - 'text' 列一律写成字符串单元格（默认 inlineStr），20 位发票号、18 位税号不会变成 1.23E+19；
//   并且套 '@' 文本格式 + ignoredErrors，Excel 里编辑或点“转换为数字”都不会把它们变成科学计数法丢位。
// - 合计行写 SUM 公式 + JS 算好的缓存值，不会重算的预览器（iOS 快速查看、微信预览）也能看到数字；
//   workbook 里设 fullCalcOnLoad，Excel 打开时会重算。
// - 输出是确定性的：同样的输入 → 同样的字节（zip 时间戳固定，不写当前时间）。

import { zipSync, strToU8 } from '../vendor/fflate/index.js';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_BASE = 'application/vnd.openxmlformats-officedocument';
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

// Excel 硬性上限：超出会被判定为损坏
const MAX_CELL_CHARS = 32767;
const MAX_FORMULA_CHARS = 8192;
const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const MAX_ROW_HT = 409;

// 内置数字格式编号（所有语言版本的 Excel 都一样）：1='0'，4='#,##0.00'，9='0%'（各外观用哪个见 THEMES）
// 49='@'（文本格式）：text 列的字符串单元格用它。会计在 Excel 里双击改发票号再回车时，
// General 格式会把 20 位数字重新解析成 2.5442E+19 并丢掉后几位；'@' 格式则保持文本。
const TEXT_FMT = 49;
const NUMERIC_KINDS = new Set(['number', 'money', 'int', 'percent']);

// 固定的 zip 时间戳（本地时间构造 → 各时区写出的 DOS 时间字节都相同）
const ZIP_MTIME = new Date(2000, 0, 1, 0, 0, 0);

// Calibri 11 的“最大数字宽度”约 7px；Excel 列宽单位 = 字符数 + 5px 内边距
const MDW = 7;
const LINE_HT = 15; // 每行文字的大致高度（磅）

/* ---------------- 文本 / XML 工具 ---------------- */

const ESC = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' };

/** 去掉 XML 1.0 不允许的字符：控制符（\t \n \r 除外）、U+FFFE/U+FFFF、落单的代理项 */
function cleanXml(s) {
  return String(s)
    .replace(/[\0-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '')
    .replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]|[\uD800-\uDFFF]/g, (m) => (m.length === 2 ? m : ''));
}

/** XML 转义（文本和属性通用） */
function esc(s) {
  return cleanXml(s).replace(/[&<>"']/g, (c) => ESC[c]);
}

/** 按 UTF-16 长度截断，不把代理对劈开 */
function truncUtf16(s, max) {
  if (s.length <= max) return s;
  let end = max;
  const c = s.charCodeAt(end - 1);
  if (c >= 0xd800 && c <= 0xdbff) end -= 1;
  return s.slice(0, end);
}

/** 单元格文字的规范化：清掉非法字符、统一换行、限长 */
function normText(v) {
  const s = cleanXml(v).replace(/\r\n?/g, '\n');
  return truncUtf16(s, MAX_CELL_CHARS);
}

/** 单元格文字转义：Excel 会把字面的 _xHHHH_ 当成转义码，所以先把下划线本身转义掉，再做 XML 转义 */
function escCellText(s) {
  return esc(s.replace(/_(x[0-9A-Fa-f]{4}_)/g, '_x005F_$1'));
}

/** 生成 <t> 元素 */
function tElem(s) {
  const body = escCellText(s);
  const keep = /^\s|\s$|\n|\t| {2}/.test(s); // 首尾空格、换行、连续空格需要保留
  return keep ? `<t xml:space="preserve">${body}</t>` : `<t>${body}</t>`;
}

/** 0 → A，25 → Z，26 → AA */
function colName(i) {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/** 数字写进 <v>：JS 的 String() 会给出 xsd:double 合法的写法（含 1e+21 这种） */
function numStr(n) {
  return Object.is(n, -0) ? '0' : String(n);
}

/** 去掉浮点尾巴（0.1+0.2 → 0.3），保留 15 位有效数字，和 Excel 显示精度一致 */
function tidy(n) {
  return Number(n.toPrecision(15));
}

/* ---------------- 显示宽度估算（中日韩全角字符算 2） ---------------- */

function isWide(cp) {
  return (
    (cp >= 0x1100 && cp <= 0x115f) ||
    (cp >= 0x2e80 && cp <= 0x303e) ||
    (cp >= 0x3041 && cp <= 0x33ff) ||
    (cp >= 0x3400 && cp <= 0x4dbf) ||
    (cp >= 0x4e00 && cp <= 0x9fff) ||
    (cp >= 0xa000 && cp <= 0xa4cf) ||
    (cp >= 0xac00 && cp <= 0xd7a3) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0xfe30 && cp <= 0xfe4f) ||
    (cp >= 0xff00 && cp <= 0xff60) ||
    (cp >= 0xffe0 && cp <= 0xffe6) ||
    (cp >= 0x1f300 && cp <= 0x1faff) || // emoji
    (cp >= 0x20000 && cp <= 0x3fffd)
  );
}

/** 一行文字的显示宽度（字符单位） */
function lineWidth(s) {
  let w = 0;
  for (const ch of s) w += isWide(ch.codePointAt(0)) ? 2 : 1;
  return w;
}

/** 多行文字取最宽的一行 */
function textWidth(s) {
  let w = 0;
  for (const line of s.split('\n')) w = Math.max(w, lineWidth(line));
  return w;
}

/** 数字按列格式显示出来大概多宽 */
function numWidth(n, kind) {
  if (kind === 'money') {
    const [ip, fp] = Math.abs(n).toFixed(2).split('.');
    return ip.replace(/\B(?=(\d{3})+$)/g, ',').length + 3 + (n < 0 ? 1 : 0);
  }
  if (kind === 'int') return String(Math.round(n)).length;
  if (kind === 'percent') return String(Math.round(n * 100)).length + 1;
  return Math.min(numStr(n).length, 11); // General 格式最多显示约 11 个字符
}

/** 字符数 → Excel 的 width 属性值 */
function excelWidth(chars) {
  return Math.trunc(((chars * MDW + 5) / MDW) * 256) / 256;
}

const clamp = (x, lo, hi) => Math.min(hi, Math.max(lo, x));

/* ---------------- 单元格取值 ---------------- */

/** 把 "1,234.50"、"13%" 之类的字符串转成数字；超过 15 位有效数字的不转（避免丢精度） */
function parseNumeric(s, kind) {
  let t = s.trim();
  let pct = false;
  if (kind === 'percent' && t.endsWith('%')) {
    pct = true;
    t = t.slice(0, -1).trim();
  }
  if (!/\d/.test(t) || !/^[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d+)?$/.test(t)) return null;
  let digits = t.replace(/[-+,]/g, '');
  if (digits.includes('.')) digits = digits.replace(/0+$/, '');
  if (digits.replace('.', '').replace(/^0+/, '').length > 15) return null;
  const n = Number(t.replace(/,/g, ''));
  if (!Number.isFinite(n)) return null;
  return pct ? tidy(n / 100) : n;
}

function fmtDate(d) {
  const p = (x) => String(x).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}

/**
 * 原始值 + 列类型 → 统一的单元格描述
 *   { t:'s', v:string } 字符串   { t:'n', v:number } 数字   { t:'f', f, v? } 公式   null 空
 */
function resolveCell(raw, kind) {
  if (raw == null || raw === '') return null;
  // 单元格自己指定类型（同一列里混着不同格式时用，比如表格下方的汇总区）
  if (typeof raw === 'object' && !(raw instanceof Date) && (raw.kind === 'text' || NUMERIC_KINDS.has(raw.kind))) {
    const { kind: k, ...rest } = raw;
    const cell = resolveCell(typeof rest.formula === 'string' ? rest : rest.value, k);
    if (cell) cell.k = k;
    return cell;
  }
  if (raw instanceof Date) raw = Number.isNaN(raw.getTime()) ? '' : fmtDate(raw);
  else if (typeof raw === 'object') {
    const f = typeof raw.formula === 'string' ? cleanXml(raw.formula).trim().replace(/^=/, '').trim() : '';
    // 空公式（'='）会写出 <f></f>；超过 8192 字符的公式截断后必然是坏公式 —— 两种都会让 Excel 弹修复，
    // 所以这时不写公式，只写 value（有的话）
    if (f && f.length <= MAX_FORMULA_CHARS) {
      let v = raw.value;
      if (typeof v === 'number' && !Number.isFinite(v)) v = undefined;
      if (typeof v === 'string') v = normText(v);
      else if (typeof v !== 'number') v = undefined;
      return { t: 'f', f, v };
    }
    if ('value' in raw) return resolveCell(raw.value, kind);
    return null;
  }
  if (typeof raw === 'boolean') raw = raw ? 'TRUE' : 'FALSE';

  if (typeof raw === 'number') {
    if (!Number.isFinite(raw)) return null; // NaN / Infinity 一律当空（text 列里也不写成 "NaN"）
    if (kind !== 'text') return { t: 'n', v: raw };
  }
  const s = typeof raw === 'number' ? numStr(raw) : String(raw);
  if (NUMERIC_KINDS.has(kind)) {
    const n = parseNumeric(s, kind);
    if (n != null) return { t: 'n', v: n };
  }
  const v = normText(s);
  return v === '' ? null : { t: 's', v };
}

/** 单元格在列宽估算里占多宽 */
function cellWidth(c, kind) {
  if (c.t === 's') return textWidth(c.v);
  if (c.t === 'n') return numWidth(c.v, kind);
  if (typeof c.v === 'number') return numWidth(c.v, kind);
  if (typeof c.v === 'string') return textWidth(c.v);
  return 6;
}

/** 单元格在合计里贡献的数值（和 Excel 的 SUM 一样忽略文字） */
function cellNumber(c) {
  if (!c) return 0;
  if (c.t === 'n') return c.v;
  if (c.t === 'f' && typeof c.v === 'number') return c.v;
  return 0;
}

/* ---------------- 样式表 ---------------- */

// 两套外观：
//   plain  —— 默认，简洁（Calibri、浅蓝表头）
//   report —— 给会计看的报表：微软雅黑、表头深色白字、每格细框线、不显示网格线、标题行、横向 A4 打印一页宽
// 每种"角色"（表头 / 数据 / 小计 / 总计 / 标题……）一组样式；fillEmpty：这一行的空格子也要画底色和框线
const THEMES = {
  plain: {
    font: { name: 'Calibri', size: 11, family: 2 },
    numFmt: { money: 4, int: 1, percent: 9 },
    rowHt: null, lineHt: LINE_HT, headerHt: null, titleHt: 22, subtitleHt: null,
    gridlines: true, print: false,
    roles: {
      header: { bold: true, fill: 'DDEBF7', border: 'bottom', h: 'center', fillEmpty: true },
      data: {},
      subtotal: { bold: true, fill: 'F2F2F2', fillEmpty: true },
      total: { bold: true, border: 'top', fillEmpty: true },
      section: { bold: true, fillEmpty: true },
      note: {},
      title: { bold: true, size: 14 },
      subtitle: { color: '595959' },
    },
  },
  report: {
    font: { name: '微软雅黑', size: 10, family: 2, charset: 134 },
    numFmt: { money: 4, int: 1, percent: '0.0%' },
    rowHt: 20, lineHt: 15, headerHt: 26, titleHt: 32, subtitleHt: 20,
    gridlines: false, print: true,
    roles: {
      header: { bold: true, color: 'FFFFFF', fill: '1F5F74', border: 'gridHead', h: 'center', fillEmpty: true },
      data: { border: 'grid', fillEmpty: true },
      subtotal: { bold: true, color: '1F4E5F', fill: 'EAF1F4', border: 'band', fillEmpty: true },
      total: { bold: true, color: '1F2A30', fill: 'D5E3E9', border: 'bandTotal', fillEmpty: true },
      section: { bold: true, size: 12, color: '1F5F74' },
      note: { color: '7F7F7F' },
      title: { bold: true, size: 16, color: '1F2A30' },
      subtitle: { color: '595959' },
    },
  },
};

const thin = (rgb) => (rgb ? `style="thin"><color rgb="FF${rgb}"/>` : 'style="thin"><color auto="1"/>');
const BORDER_XML = {
  none: '<border><left/><right/><top/><bottom/><diagonal/></border>',
  bottom: `<border><left/><right/><top/><bottom ${thin()}</bottom><diagonal/></border>`, // 表头下边线
  top: `<border><left/><right/><top ${thin()}</top><bottom/><diagonal/></border>`, // 合计行上边线
  grid: `<border><left ${thin('D9D9D9')}</left><right ${thin('D9D9D9')}</right><top ${thin('D9D9D9')}</top><bottom ${thin('D9D9D9')}</bottom><diagonal/></border>`,
  gridHead: `<border><left ${thin('4F7F90')}</left><right ${thin('4F7F90')}</right><top ${thin('1F5F74')}</top><bottom ${thin('1F5F74')}</bottom><diagonal/></border>`,
  gridTotal:
    `<border><left ${thin('D9D9D9')}</left><right ${thin('D9D9D9')}</right><top ${thin('1F5F74')}</top>` +
    '<bottom style="double"><color rgb="FF1F5F74"/></bottom><diagonal/></border>',
};
// 横条：band（小计）、bandTotal（总计）；后缀 L / R / LR = 这一格在表格最左 / 最右，要画外框
for (const [name, top, bottom] of [
  ['band', `<top ${thin('D9D9D9')}</top>`, `<bottom ${thin('D9D9D9')}</bottom>`],
  ['bandTotal', `<top ${thin('1F5F74')}</top>`, '<bottom style="double"><color rgb="FF1F5F74"/></bottom>'],
]) {
  for (const sfx of ['', 'L', 'R', 'LR']) {
    const left = sfx.includes('L') ? `<left ${thin('D9D9D9')}</left>` : '<left/>';
    const right = sfx.includes('R') ? `<right ${thin('D9D9D9')}</right>` : '<right/>';
    BORDER_XML[name + sfx] = `<border>${left}${right}${top}${bottom}<diagonal/></border>`;
  }
}

class StyleBook {
  constructor(theme = THEMES.plain) {
    this.theme = theme;
    this.fonts = [];
    this.fontIdx = new Map();
    // 前两个填充是 Excel 规定必须有的
    this.fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    this.fillIdx = new Map();
    this.borders = [];
    this.borderIdx = new Map();
    this.numFmts = [];
    this.numFmtIdx = new Map();
    this.xfs = [];
    this.index = new Map();
    this.font({}); // 0 号字体 = 默认字体
    this.border('none'); // 0 号边框 = 无
    this.xfs.push('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>');
  }

  font({ bold = false, color = null, size = null }) {
    const f = this.theme.font;
    const sz = size || f.size;
    const key = `${bold}|${color || ''}|${sz}`;
    let id = this.fontIdx.get(key);
    if (id != null) return id;
    id = this.fonts.length;
    this.fonts.push(
      `<font>${bold ? '<b/>' : ''}<sz val="${sz}"/>${color ? `<color rgb="FF${color}"/>` : ''}<name val="${esc(f.name)}"/>` +
        `<family val="${f.family}"/>${f.charset ? `<charset val="${f.charset}"/>` : ''}</font>`,
    );
    this.fontIdx.set(key, id);
    return id;
  }

  fill(rgb) {
    if (!rgb) return 0;
    let id = this.fillIdx.get(rgb);
    if (id != null) return id;
    id = this.fills.length;
    this.fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="FF${rgb}"/><bgColor indexed="64"/></patternFill></fill>`);
    this.fillIdx.set(rgb, id);
    return id;
  }

  border(name) {
    const key = BORDER_XML[name] ? name : 'none';
    let id = this.borderIdx.get(key);
    if (id != null) return id;
    id = this.borders.length;
    this.borders.push(BORDER_XML[key]);
    this.borderIdx.set(key, id);
    return id;
  }

  /** 数字格式：数字 = 内置编号；文字 = 自定义格式（从 164 开始编号） */
  numFmtId(fmt) {
    if (typeof fmt === 'number') return fmt;
    if (!fmt) return 0;
    let id = this.numFmtIdx.get(fmt);
    if (id != null) return id;
    id = 164 + this.numFmts.length;
    this.numFmts.push(`<numFmt numFmtId="${id}" formatCode="${esc(fmt)}"/>`);
    this.numFmtIdx.set(fmt, id);
    return id;
  }

  /** 取得（必要时登记）一个单元格样式，返回 s 属性的值 */
  get({ numFmt = 0, bold = false, color = null, size = null, fill = null, border = null, h = null, wrap = false }) {
    const numId = this.numFmtId(numFmt);
    const fontId = this.font({ bold, color, size });
    const fillId = this.fill(fill);
    const borderId = this.border(border);
    const key = [numId, fontId, fillId, borderId, h || '', wrap].join('|');
    let id = this.index.get(key);
    if (id != null) return id;
    let attrs = `numFmtId="${numId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"`;
    if (numId) attrs += ' applyNumberFormat="1"';
    if (fontId) attrs += ' applyFont="1"';
    if (fillId) attrs += ' applyFill="1"';
    if (borderId) attrs += ' applyBorder="1"';
    attrs += ' applyAlignment="1"';
    const align = `<alignment${h ? ` horizontal="${h}"` : ''} vertical="center"${wrap ? ' wrapText="1"' : ''}/>`;
    id = this.xfs.length;
    this.xfs.push(`<xf ${attrs}>${align}</xf>`);
    this.index.set(key, id);
    return id;
  }

  xml() {
    return (
      XML_HEAD +
      `<styleSheet xmlns="${NS_MAIN}">` +
      (this.numFmts.length ? `<numFmts count="${this.numFmts.length}">${this.numFmts.join('')}</numFmts>` : '') +
      `<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts>` +
      `<fills count="${this.fills.length}">${this.fills.join('')}</fills>` +
      `<borders count="${this.borders.length}">${this.borders.join('')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '<dxfs count="0"/>' +
      '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
      '</styleSheet>'
    );
  }
}

/* ---------------- 共享字符串（可选） ---------------- */

class StringTable {
  constructor() {
    this.list = [];
    this.index = new Map();
    this.refs = 0;
  }
  add(s) {
    this.refs++;
    let i = this.index.get(s);
    if (i == null) {
      i = this.list.length;
      this.list.push(s);
      this.index.set(s, i);
    }
    return i;
  }
  xml() {
    const items = this.list.map((s) => `<si>${tElem(s)}</si>`).join('');
    return XML_HEAD + `<sst xmlns="${NS_MAIN}" count="${this.refs}" uniqueCount="${this.list.length}">${items}</sst>`;
  }
}

/* ---------------- 工作表名 ---------------- */

/** 表名比较用的键：Excel 判断重名不分大小写（也不分全角/半角），这里宁可多判重 */
const nameKey = (s) => s.normalize('NFKC').toLowerCase();

/** 表名：去掉 []:*?/\ 和非法字符，最长 31，不能以 ' 开头结尾，不能叫 History，大小写不敏感地去重 */
export function sanitizeSheetNames(sheets) {
  const used = new Set();
  return sheets.map((sh, i) => {
    // 空白和 ' 要一起剥：先 trim 再去 ' 会漏掉 " 'abc" 这种（剥完空格后又以 ' 开头 → Excel 判为损坏）
    let base = cleanXml(sh && sh.name != null ? sh.name : '')
      .replace(/[\[\]:*?\/\\\r\n\t]/g, '')
      .replace(/^[\s']+|[\s']+$/g, '');
    if (!base) base = `Sheet${i + 1}`;
    if (nameKey(base) === 'history') base += '_';
    base = truncUtf16(base, 31).replace(/[\s']+$/, '') || `Sheet${i + 1}`;
    let name = base;
    for (let k = 2; used.has(nameKey(name)); k++) {
      const suffix = ` (${k})`;
      name = truncUtf16(base, 31 - suffix.length).replace(/[\s']+$/, '') + suffix;
    }
    used.add(nameKey(name));
    return name;
  });
}

/** 公式 / 定义名里引用表名：一律加单引号，内部的 ' 写成 '' */
function quoteSheet(name) {
  return `'${name.replace(/'/g, "''")}'`;
}

/* ---------------- 单个工作表 ---------------- */

// 数据区里可以用的行样式 → 外观里的角色。nowrap：文字不换行，盖到右边空着的格子里（小计的说明文字、区块标题用）
const ROW_STYLES = {
  header: { role: 'header' },
  subtotal: { role: 'subtotal', nowrap: true },
  total: { role: 'total', nowrap: true },
  section: { role: 'section', nowrap: true },
  note: { role: 'note', nowrap: true },
};

function buildSheet(sheet, sheetIndex, styles, sst) {
  const theme = styles.theme;
  const columns = Array.isArray(sheet.columns) ? sheet.columns : [];
  const rawRows = (Array.isArray(sheet.rows) ? sheet.rows : []).slice(0, MAX_ROWS - 6);
  const freeze = sheet.freezeHeader !== false;

  // 行可以是数组（普通数据行），也可以是 { cells, style, span }：style 为 header / subtotal / total / section / note
  const isObj = (r) => r && !Array.isArray(r) && typeof r === 'object';
  const rowCells = (r) => (Array.isArray(r) ? r : isObj(r) && Array.isArray(r.cells) ? r.cells : null);
  const rowStyle = (r) => (isObj(r) && ROW_STYLES[r.style] ? r.style : null);

  // 列数 = 表头和数据行里最长的那个
  let ncols = columns.length;
  for (const r of rawRows) {
    const cells = rowCells(r);
    if (cells) ncols = Math.max(ncols, cells.length);
  }
  const totals = sheet.totals && typeof sheet.totals === 'object' ? sheet.totals : null;
  const labelCol = totals ? clamp(Math.trunc(Number(totals.labelCol) || 0), 0, MAX_COLS - 1) : 0;
  if (totals) ncols = Math.max(ncols, labelCol + 1);
  ncols = Math.min(ncols, MAX_COLS);

  const kinds = [];
  const aligns = [];
  for (let c = 0; c < ncols; c++) {
    const k = columns[c] && columns[c].kind;
    kinds.push(k === 'text' || NUMERIC_KINDS.has(k) ? k : 'auto');
    const a = columns[c] && columns[c].align;
    aligns.push(a === 'left' || a === 'center' || a === 'right' ? a : null);
  }
  const headers = [];
  for (let c = 0; c < ncols; c++) {
    const h = columns[c] && columns[c].header;
    headers.push(h == null ? '' : normText(h));
  }
  const hasHeader = ncols > 0;

  // 标题（可选）：第 1 行大标题，第 2 行小字说明，表头紧跟在下面
  const title = sheet.title && typeof sheet.title === 'object' ? sheet.title : null;
  const titleText = title && title.text != null ? normText(title.text) : '';
  const subText = title && title.sub != null ? normText(title.sub) : '';
  const topRows = (titleText ? 1 : 0) + (subText ? 1 : 0);
  const headerRow = topRows + 1;

  // 先把所有数据单元格解析好（列宽、合计都要用）。单元格可以带 color / bold 单独改字色、加粗
  const data = rawRows.map((r) => {
    const out = new Array(ncols).fill(null);
    const cells = rowCells(r);
    if (cells) {
      for (let c = 0; c < ncols; c++) {
        const raw = cells[c];
        const cell = resolveCell(raw, kinds[c]);
        if (cell && raw && typeof raw === 'object' && !(raw instanceof Date)) {
          if (typeof raw.color === 'string' && /^[0-9A-Fa-f]{6}$/.test(raw.color)) cell.color = raw.color.toUpperCase();
          if (raw.bold === true) cell.bold = true;
          if (raw.align === 'left' || raw.align === 'center' || raw.align === 'right') cell.align = raw.align;
        }
        out[c] = cell;
      }
    }
    return out;
  });
  const styleOf = rawRows.map(rowStyle);
  const blankOf = rawRows.map((r) => !rowCells(r)); // null 行：整行留空，不画框线
  // span: [起始列, 结束列]（从 0 数）——这一行只给这几列里的空格子上底色 / 框线
  const spanOf = rawRows.map((r) => {
    const sp = isObj(r) && Array.isArray(r.span) ? r.span.map((x) => Math.trunc(Number(x))) : null;
    return sp && sp.length === 2 && sp.every(Number.isInteger) ? sp : null;
  });
  const nData = data.length;
  const firstData = headerRow + 1;
  const lastData = headerRow + nData;
  const totalsRow = totals ? lastData + 1 : 0;

  // 合计行：sumCols 里的列写 SUM 公式和缓存值（带 style 的行不算）
  let totalsCells = null;
  if (totals) {
    totalsCells = new Array(ncols).fill(null);
    const label = totals.label == null ? '' : normText(totals.label);
    // labelCol 那一格只有真的有标题时才让给标题；没标题时 sumCols 里的那一列照样求和
    const sumCols = new Set(
      (Array.isArray(totals.sumCols) ? totals.sumCols : [])
        .map((x) => Math.trunc(Number(x)))
        .filter((x) => Number.isInteger(x) && x >= 0 && x < ncols && !(label && x === labelCol)),
    );
    for (const c of sumCols) {
      let sum = 0;
      data.forEach((row, i) => {
        if (!styleOf[i]) sum += cellNumber(row[c]);
      });
      sum = tidy(sum);
      const L = colName(c);
      // 没有数据行时不能写 SUM(C2:C1)（会变成循环引用），直接写 0
      totalsCells[c] = nData > 0 ? { t: 'f', f: `SUM(${L}${firstData}:${L}${lastData})`, v: sum } : { t: 'n', v: 0 };
    }
    if (label) totalsCells[labelCol] = { t: 's', v: label };
  }

  // 列宽（字符数）：给定的用给定的，否则按内容估算，夹在 6..60
  const colChars = [];
  for (let c = 0; c < ncols; c++) {
    const given = columns[c] && Number(columns[c].width);
    if (Number.isFinite(given) && given > 0) {
      colChars.push(clamp(given, 1, 255));
      continue;
    }
    let w = headers[c] ? textWidth(headers[c]) * 1.1 + 3 : 0; // 表头加粗 + 筛选按钮
    // 小计 / 标题这类不换行的行，文字本来就会盖到右边的空格子里，不参与列宽估算
    data.forEach((row, i) => {
      if (row[c] && !ROW_STYLES[styleOf[i]]?.nowrap) w = Math.max(w, cellWidth(row[c], row[c].k || kinds[c]) + 2);
    });
    if (totalsCells && totalsCells[c]) w = Math.max(w, cellWidth(totalsCells[c], kinds[c]) * 1.1 + 2);
    colChars.push(clamp(Math.ceil(w), 6, 60));
  }

  /** 文字放不下（有换行或比列宽长）就换行显示，并估算要几行 */
  const wrapLines = (s, c) => {
    const room = Math.max(1, colChars[c]);
    let lines = 0;
    for (const line of s.split('\n')) lines += Math.max(1, Math.ceil(lineWidth(line) / room));
    return lines;
  };

  /** 横条边框：表格最左 / 最右那一格补上外框（span 是这一行实际占的列） */
  const edgeBorder = (name, span, c) => {
    if (!name || !name.startsWith('band')) return name || null;
    const first = span ? span[0] : 0, last = span ? span[1] : ncols - 1;
    return name + (c === first ? 'L' : '') + (c === last ? 'R' : '');
  };

  /**
   * 写一个单元格；返回 [xml, 需要的行数]
   * row = { role, nowrap, empty }：role 是外观里的角色；empty=false 时这一格就算空也不画样式
   */
  const cellXml = (ref, cell, row, c) => {
    const role = theme.roles[row.role] || {};
    const header = row.role === 'header';
    const kind = (cell && cell.k) || kinds[c];
    const base = {
      bold: cell && cell.bold ? true : !!role.bold,
      color: (cell && cell.color) || role.color || null,
      size: role.size || null,
      fill: role.fill || null,
      border: edgeBorder(role.border, row.span, c),
      h: role.h || (cell && cell.align) || (row.nowrap || (cell && cell.k && cell.k !== kinds[c]) ? null : aligns[c]),
    };
    const numFmt = header ? 0 : theme.numFmt[kind] || 0; // 表头不套数字格式
    if (!cell) return [row.empty && role.fillEmpty ? `<c r="${ref}" s="${styles.get({ ...base, numFmt })}"/>` : '', 1];
    if (cell.t === 's') {
      const lines = row.nowrap ? 1 : wrapLines(cell.v, c);
      const textFmt = !header && kind === 'text' ? TEXT_FMT : 0;
      const s = styles.get({ ...base, numFmt: textFmt, wrap: lines > 1 });
      if (sst) return [`<c r="${ref}" s="${s}" t="s"><v>${sst.add(cell.v)}</v></c>`, lines];
      return [`<c r="${ref}" s="${s}" t="inlineStr"><is>${tElem(cell.v)}</is></c>`, lines];
    }
    const s = styles.get({ ...base, numFmt });
    if (cell.t === 'n') return [`<c r="${ref}" s="${s}"><v>${numStr(cell.v)}</v></c>`, 1];
    // 公式：缓存值是数字写 <v>，是文字用 t="str"
    const f = `<f>${esc(cell.f)}</f>`;
    if (typeof cell.v === 'number') return [`<c r="${ref}" s="${s}">${f}<v>${numStr(cell.v)}</v></c>`, 1];
    // 文字缓存值不做 _xHHHH_ 转义：Excel 打开会重算覆盖它，只有不重算的预览器（Quick Look）读它，而它们不解码 _x005F_
    if (typeof cell.v === 'string') return [`<c r="${ref}" s="${s}" t="str">${f}<v>${esc(cell.v)}</v></c>`, 1];
    return [`<c r="${ref}" s="${s}">${f}</c>`, 1];
  };

  /** 写一整行；多行文字的行给出固定行高，保证不会自动排版的预览器也显示完整 */
  const rowXml = (r, cells, row, { span = null, height = null } = {}) => {
    let body = '';
    let lines = 1;
    for (let c = 0; c < ncols; c++) {
      const outside = span && (c < span[0] || c > span[1]);
      const [x, n] = cellXml(colName(c) + r, cells[c], outside ? { ...row, empty: false, span } : { ...row, span }, c);
      body += x;
      lines = Math.max(lines, n);
    }
    if (!body) return '';
    let ht = height;
    if (lines > 1) ht = Math.max(ht || 0, lines * theme.lineHt + (theme.rowHt ? 5 : 0));
    const htAttr = ht ? ` ht="${Math.min(MAX_ROW_HT, ht)}" customHeight="1"` : '';
    return `<row r="${r}"${htAttr}>${body}</row>`;
  };

  let sheetData = '';
  const one = (text) => [{ t: 's', v: text }, ...new Array(Math.max(0, ncols - 1)).fill(null)];
  if (titleText) sheetData += rowXml(1, one(titleText), { role: 'title', nowrap: true, empty: false }, { height: theme.titleHt });
  if (subText) sheetData += rowXml(titleText ? 2 : 1, one(subText), { role: 'subtitle', nowrap: true, empty: false }, { height: theme.subtitleHt });
  if (hasHeader) {
    sheetData += rowXml(headerRow, headers.map((h) => (h ? { t: 's', v: h } : null)), { role: 'header', empty: true }, { height: theme.headerHt });
  }
  data.forEach((cells, i) => {
    if (blankOf[i]) return;
    const st = ROW_STYLES[styleOf[i]];
    sheetData += rowXml(firstData + i, cells, { role: st ? st.role : 'data', nowrap: !!(st && st.nowrap), empty: true }, { span: spanOf[i] });
  });
  if (totalsCells) sheetData += rowXml(totalsRow, totalsCells, { role: 'total', empty: true });

  const lastCol = colName(Math.max(0, ncols - 1));
  const lastRow = totals ? totalsRow : hasHeader ? Math.max(headerRow, lastData) : Math.max(1, topRows);
  const dimension = hasHeader || topRows ? `A1:${lastCol}${lastRow}` : 'A1';
  // autoFilter: false 不加筛选按钮；filterRows: n 只让前 n 行数据参与筛选（下面的汇总区不参与）
  const filterLast =
    Number.isInteger(sheet.filterRows) && sheet.filterRows >= 0 ? Math.min(lastData, headerRow + sheet.filterRows) : lastData;
  const filterRef = hasHeader && sheet.autoFilter !== false ? `A${headerRow}:${lastCol}${Math.max(headerRow, filterLast)}` : null;

  // 冻结表头（连同上面的标题）
  const top = `A${headerRow + 1}`;
  const view = hasHeader && freeze
    ? `<pane ySplit="${headerRow}" topLeftCell="${top}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="${top}" sqref="${top}"/>`
    : '<selection activeCell="A1" sqref="A1"/>';
  const tabSel = sheetIndex === 0 ? ' tabSelected="1"' : '';
  const grid = theme.gridlines ? '' : ' showGridLines="0"';

  const cols = ncols
    ? '<cols>' +
      colChars.map((w, c) => `<col min="${c + 1}" max="${c + 1}" width="${excelWidth(w)}" customWidth="1"/>`).join('') +
      '</cols>'
    : '';

  // text 列的数据区：告诉 Excel 不要标“以文本形式存储的数字”。否则每个发票号 / 纯数字税号都带绿色三角，
  // 会计点一下“转换为数字”就会把 20 位发票号变成 2.5442E+19 并永久丢掉后几位。
  const textRanges = [];
  if (nData > 0) {
    for (let c = 0; c < ncols; c++) {
      if (kinds[c] === 'text') textRanges.push(`${colName(c)}${firstData}:${colName(c)}${lastData}`);
    }
  }
  const ignored = textRanges.length
    ? `<ignoredErrors><ignoredError sqref="${textRanges.join(' ')}" numberStoredAsText="1"/></ignoredErrors>`
    : '';

  // 打印（report 外观）：A4 横向、一页宽、水平居中、每页重复表头、页脚印页码
  const print = theme.print;
  const sheetPr = print ? '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' : '';
  const fmt = theme.rowHt ? `<sheetFormatPr defaultRowHeight="${theme.rowHt}" customHeight="1"/>` : `<sheetFormatPr defaultRowHeight="${LINE_HT}"/>`;
  const printXml = print
    ? '<printOptions horizontalCentered="1"/>' +
      '<pageMargins left="0.4" right="0.4" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>' +
      '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>' +
      `<headerFooter><oddFooter>${esc('&C第 &P 页，共 &N 页')}</oddFooter></headerFooter>`
    : '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';

  // 元素顺序必须符合 schema：sheetPr, dimension, sheetViews, sheetFormatPr, cols, sheetData, autoFilter,
  // printOptions, pageMargins, pageSetup, headerFooter, ignoredErrors
  const xml =
    XML_HEAD +
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}">` +
    sheetPr +
    `<dimension ref="${dimension}"/>` +
    `<sheetViews><sheetView${tabSel}${grid} workbookViewId="0">${view}</sheetView></sheetViews>` +
    fmt +
    cols +
    (sheetData ? `<sheetData>${sheetData}</sheetData>` : '<sheetData/>') +
    (filterRef ? `<autoFilter ref="${filterRef}"/>` : '') +
    printXml +
    ignored +
    '</worksheet>';

  return {
    xml,
    filterRef: filterRef && `$A$${headerRow}:$${lastCol}$${Math.max(headerRow, filterLast)}`,
    printTitles: print && hasHeader ? `$${headerRow}:$${headerRow}` : null,
  };
}

/* ---------------- 包装各个部件 ---------------- */

function isoDate(d) {
  const dt = d instanceof Date ? d : new Date(d);
  if (Number.isNaN(dt.getTime())) return null;
  return dt.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

function corePropsXml({ title, creator, created }) {
  let body = '';
  if (title) body += `<dc:title>${esc(title)}</dc:title>`;
  if (creator) body += `<dc:creator>${esc(creator)}</dc:creator>`;
  const when = created != null ? isoDate(created) : null;
  if (when) {
    body += `<dcterms:created xsi:type="dcterms:W3CDTF">${when}</dcterms:created>`;
    body += `<dcterms:modified xsi:type="dcterms:W3CDTF">${when}</dcterms:modified>`;
  }
  return (
    XML_HEAD +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"' +
    ' xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    body +
    '</cp:coreProperties>'
  );
}

function appPropsXml(names) {
  const n = names.length;
  const titles = names.map((s) => `<vt:lpstr>${esc(s)}</vt:lpstr>`).join('');
  return (
    XML_HEAD +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"' +
    ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    '<Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
    '<HeadingPairs><vt:vector size="2" baseType="variant">' +
    `<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>${n}</vt:i4></vt:variant>` +
    '</vt:vector></HeadingPairs>' +
    `<TitlesOfParts><vt:vector size="${n}" baseType="lpstr">${titles}</vt:vector></TitlesOfParts>` +
    '<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>' +
    '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion>' +
    '</Properties>'
  );
}

/**
 * 生成 .xlsx 文件的字节。
 *
 * @param {object} opts
 * @param {Array<{
 *   name: string,
 *   columns: Array<{ header: string, width?: number, kind?: 'text'|'number'|'money'|'int'|'percent' }>,
 *   rows: Array<Row | { cells: Row, style: 'header'|'subtotal'|'total'|'section'|'note', span?: [number, number] }>,
 *     Row = Array<string|number|null|undefined|{ formula?: string, value?: number|string, kind?: 列类型 }>
 *     （单元格写 kind 可以覆盖这一列的类型；带 style 的行不计入 totals）
 *   totals?: { label: string, labelCol?: number, sumCols: number[] },
 *   freezeHeader?: boolean,
 *   autoFilter?: boolean,        false = 不加筛选按钮
 *   filterRows?: number,         只让前 n 行数据参与筛选
 *   title?: { text?: string, sub?: string },   表头上面的大标题和一行说明（表头随之下移）
 *   columns[].align?: 'left'|'center'|'right'；单元格对象还可以带 color: 'RRGGBB'、bold: true、align
 * }>} opts.sheets
 * @param {string} [opts.title]          文档属性：标题
 * @param {string} [opts.creator]        文档属性：作者
 * @param {Date|string} [opts.created]   文档属性：创建时间（不给就不写，保证输出确定）
 * @param {boolean} [opts.sharedStrings] true = 用共享字符串表代替 inlineStr（兼容性备用开关）
 * @param {'plain'|'report'} [opts.theme] 外观：plain（默认）或 report（报表：深色表头、框线、标题、打印设置）
 * @returns {Uint8Array}
 */
export function buildXlsx(opts) {
  const { sheets, title, creator, created, sharedStrings = false, theme } = opts || {}; // buildXlsx(null) 也不抛错
  let list = Array.isArray(sheets) ? sheets.filter((s) => s && typeof s === 'object') : [];
  if (!list.length) list = [{ name: 'Sheet1', columns: [], rows: [] }]; // 工作簿至少要有一张表
  const names = sanitizeSheetNames(list);
  const styles = new StyleBook(THEMES[theme] || THEMES.plain);
  const sst = sharedStrings ? new StringTable() : null;

  const files = {};
  const sheetParts = list.map((sh, i) => buildSheet(sh, i, styles, sst));

  // [Content_Types].xml 放在 zip 最前面
  const overrides = [
    `<Override PartName="/xl/workbook.xml" ContentType="${CT_BASE}.spreadsheetml.sheet.main+xml"/>`,
    ...sheetParts.map(
      (_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT_BASE}.spreadsheetml.worksheet+xml"/>`,
    ),
    `<Override PartName="/xl/styles.xml" ContentType="${CT_BASE}.spreadsheetml.styles+xml"/>`,
    sst ? `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT_BASE}.spreadsheetml.sharedStrings+xml"/>` : '',
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    `<Override PartName="/docProps/app.xml" ContentType="${CT_BASE}.extended-properties+xml"/>`,
  ].join('');
  files['[Content_Types].xml'] =
    XML_HEAD +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    overrides +
    '</Types>';

  files['_rels/.rels'] =
    XML_HEAD +
    `<Relationships xmlns="${NS_PKG_REL}">` +
    `<Relationship Id="rId1" Type="${NS_R}/officeDocument" Target="xl/workbook.xml"/>` +
    `<Relationship Id="rId2" Type="${NS_PKG_REL}/metadata/core-properties" Target="docProps/core.xml"/>` +
    `<Relationship Id="rId3" Type="${NS_R}/extended-properties" Target="docProps/app.xml"/>` +
    '</Relationships>';

  files['docProps/app.xml'] = appPropsXml(names);
  files['docProps/core.xml'] = corePropsXml({ title, creator, created });

  // workbook.xml：bookViews、表清单、筛选用的隐藏定义名、打开时重算
  const sheetEls = names.map((n, i) => `<sheet name="${esc(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('');
  const defined = sheetParts
    .map(
      (p, i) =>
        (p.filterRef
          ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${esc(quoteSheet(names[i]))}!${p.filterRef}</definedName>`
          : '') +
        (p.printTitles ? `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${esc(quoteSheet(names[i]))}!${p.printTitles}</definedName>` : ''),
    )
    .join('');
  files['xl/workbook.xml'] =
    XML_HEAD +
    `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}">` +
    '<workbookPr/>' +
    '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="16384" windowHeight="8192" activeTab="0"/></bookViews>' +
    `<sheets>${sheetEls}</sheets>` +
    (defined ? `<definedNames>${defined}</definedNames>` : '') +
    '<calcPr calcId="191029" fullCalcOnLoad="1"/>' +
    '</workbook>';

  const n = names.length;
  files['xl/_rels/workbook.xml.rels'] =
    XML_HEAD +
    `<Relationships xmlns="${NS_PKG_REL}">` +
    names.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${NS_R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
    `<Relationship Id="rId${n + 1}" Type="${NS_R}/styles" Target="styles.xml"/>` +
    (sst ? `<Relationship Id="rId${n + 2}" Type="${NS_R}/sharedStrings" Target="sharedStrings.xml"/>` : '') +
    '</Relationships>';

  // 样式和共享字符串要等所有表都生成完才知道全集
  files['xl/styles.xml'] = styles.xml();
  if (sst) files['xl/sharedStrings.xml'] = sst.xml();
  sheetParts.forEach((p, i) => {
    files[`xl/worksheets/sheet${i + 1}.xml`] = p.xml;
  });

  const zipInput = {};
  for (const [path, text] of Object.entries(files)) zipInput[path] = strToU8(text);
  return zipSync(zipInput, { level: 6, mtime: ZIP_MTIME });
}
