// 生成给会计的两个文件：Excel（统计）和 Word（纯发票原图）
import { buildXlsx, sanitizeSheetNames } from './xlsx.js';
import { buildDocx } from './docx.js';
import { toCents, toNum, toUpper, fmtMoney } from './money.js';
import { exportOrder, buyerOf } from './order.js';
import { verdict } from './checks.js';

const money = v => { const c = toCents(v); return c == null ? (v || null) : c / 100; };
const num = v => { const n = toNum(v); return n == null ? (v || null) : n; };
const fileLabel = r => r.fileName + (r.pageLabel ? ` ${r.pageLabel}` : r.pages > 1 ? ` 第${r.page}页` : '');
const checkText = r => {
  const problems = (r.checks || []).filter(c => c.ok === false).map(c => c.text);
  return problems.length ? problems.join('；') : verdict(r).text;
};
const q = s => `"${String(s).replace(/"/g, '""')}"`; // 公式里的文字

// 二维码第 2 段的发票种类代码（比认字出来的标题可靠）：专票 / 普票
const SPECIAL_CODES = new Set(['01', '08', '20', '31']);
const NORMAL_CODES = new Set(['04', '10', '11', '14', '32']);
/** 专票还是普票。先看二维码，再看票面标题；火车票、机票单独写出来；看不出来留空 */
export function invoiceKind(r) {
  const code = r.qr?.typeCode;
  if (SPECIAL_CODES.has(code)) return '专票';
  if (NORMAL_CODES.has(code)) return '普票';
  const t = String(r.fields?.title || '').replace(/\s+/g, '');
  if (/专用发票/.test(t)) return '专票';
  if (/普通发票/.test(t)) return '普票';
  if (/铁路/.test(t)) return '火车票';
  if (/航空|机票|行程单/.test(t)) return '机票';
  return '';
}

// 表格外观：标题占第 1、2 行，表头在第 3 行，数据从第 4 行开始（公式里的行号按这个算）
const DATA_ROW = 4;
const RED = 'A0452F', GREEN = '2E7D32', ORANGE = 'C55A11', GREY = '7F7F7F';
const C = { align: 'center' };
const kindCell = r => { const k = invoiceKind(r); return k === '专票' ? { value: k, color: RED } : k; };
const checkCell = r => {
  const v = verdict(r);
  return { value: checkText(r), color: v.level === 'ok' ? GREEN : v.level === 'warn' ? ORANGE : GREY };
};
/** 2026-11-11 → 2026.11.11（和会计的表格一样） */
const dotDate = d => (/^\d{4}-\d{2}-\d{2}$/.test(d || '') ? d.replace(/-/g, '.') : d || null);
const qs = name => `'${String(name).replace(/'/g, "''")}'`; // 公式里引用别的表
function dateRange(list) {
  const dates = list.map(r => r.fields.issue_date).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d || '')).sort();
  if (!dates.length) return '';
  return dates[0] === dates.at(-1) ? `开票日期 ${dotDate(dates[0])}` : `开票日期 ${dotDate(dates[0])} 至 ${dotDate(dates.at(-1))}`;
}

/**
 * 报账日期：按 年.月.日 写，月和日前面不补 0（2026 年 12 月 1 号 → 2026.12.1）。
 * 这一批的名字里有完整日期就用它（默认的批次名就是当天日期，比如 "2026-12-01"），否则用导出那天。
 */
export function reportDate(batchName, now = new Date()) {
  const m = /(\d{4})\s*[-./年]\s*(\d{1,2})\s*[-./月]\s*(\d{1,2})/.exec(String(batchName || ''));
  if (m) {
    const [y, mo, d] = [+m[1], +m[2], +m[3]];
    const dt = new Date(y, mo - 1, d);
    if (dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) return `${y}.${mo}.${d}`;
  }
  return `${now.getFullYear()}.${now.getMonth() + 1}.${now.getDate()}`;
}

const LIST_REF = /^[(（]?(详见|见).*清单[)）]?$/;
/** 内容：发票上的项目，"*宠物用品*猫砂" 写成 "宠物用品 猫砂"；几项用顿号隔开，超过 3 项只写前 3 项；火车票写路线车次 */
export function contentText(f) {
  if (f?.trip) return f.trip;
  const items = [...(f?.items || [])]
    .filter(it => it && it.name && !LIST_REF.test(String(it.name).trim()))
    .sort((a, b) => Math.abs(toCents(b.amount) || 0) - Math.abs(toCents(a.amount) || 0));
  const names = [];
  for (const it of items) {
    const t = String(it.name).trim();
    const m = /^[*＊]([^*＊]+)[*＊]\s*(.*)$/.exec(t);
    let s = t;
    if (m) {
      const short = m[1].trim(), body = m[2].trim();
      s = !body ? short : body.startsWith(short) ? body : `${short} ${body}`;
    }
    if (s && !names.includes(s)) names.push(s);
  }
  if (names.length) return names.length > 3 ? `${names.slice(0, 3).join('、')} 等 ${names.length} 项` : names.join('、');
  const title = f?.title || '';
  if (/铁路/.test(title)) return '火车票';
  if (/航空|机票|行程单/.test(title)) return '机票';
  return '';
}

/**
 * 一个购买方一张表，列和会计用的表格一样：
 *   序号（第几张发票，和网页上的"第 N 张"、Word 里的顺序一致）| 报账日期 | 开票日期 | 发票号 | 内容 | 票据类型 | 金额 | 税额 | 合计
 * 金额写成公式（Excel 里改了某张的金额，合计会跟着变），同时带上算好的值，手机预览这类不会算公式的也能看到数字。
 */
function buyerSheet(g, name, { reportDay, seqOf, batchName }) {
  const columns = [
    { header: '序号', width: 6, kind: 'int', ...C }, { header: '报账日期', width: 11, kind: 'text', ...C },
    { header: '开票日期', width: 12, kind: 'text', ...C }, { header: '发票号', width: 24, kind: 'text', ...C },
    { header: '内容', width: 32, kind: 'text' }, { header: '票据类型（普票，专票）', width: 13, kind: 'text', ...C },
    { header: '金额', width: 14, kind: 'money' }, { header: '税额', width: 12, kind: 'money' }, { header: '合计', width: 14, kind: 'money' },
  ];
  const rows = g.recs.map(r => {
    const f = r.fields;
    return [seqOf.get(r), reportDay, dotDate(f.issue_date), f.invoice_number, contentText(f), kindCell(r), money(f.amount_excl_tax), money(f.tax_amount), money(f.total)];
  });
  const n = rows.length, last = DATA_ROW + n - 1;
  const sum = (col, cents) => (n ? { formula: `SUM(${col}${DATA_ROW}:${col}${last})`, value: cents / 100 } : 0);
  rows.push({ style: 'total', cells: [null, '合计', null, `共 ${n} 张`, null, null, sum('G', g.amt), sum('H', g.tax), sum('I', g.tot)] });
  if (g.tot) rows.push({ style: 'note', cells: [null, `合计（大写）：${toUpper(g.tot)}`] });
  const sub = [g.taxId ? `税号 ${g.taxId}` : '', dateRange(g.recs), `共 ${n} 张`, `价税合计 ¥${fmtMoney(g.tot)}`,
    g.dups ? `另有 ${g.dups} 张重复，没算进来（见「汇总」）` : '', batchName ? `批次 ${batchName}` : ''].filter(Boolean).join('　·　');
  return { name, title: { text: g.name, sub }, columns, rows, filterRows: n, ref: { first: DATA_ROW, last } };
}

/** 最后一张"汇总"：每个购买方一行（金额用公式从各表加过来），然后是重复的发票 */
function summarySheet(groups, list, dups, { batchName, buyer, seqOf }) {
  const columns = [
    { header: '购买方', width: 34, kind: 'text' }, { header: '税号', width: 26, kind: 'text', ...C }, { header: '张数', width: 8, kind: 'int', ...C },
    { header: '金额', width: 14, kind: 'money' }, { header: '税额', width: 12, kind: 'money' }, { header: '合计', width: 14, kind: 'money' },
    { header: '占比', width: 9, kind: 'percent' },
  ];
  const all = { amt: 0, tax: 0, tot: 0 };
  for (const g of groups) { all.amt += g.amt; all.tax += g.tax; all.tot += g.tot; }
  const rows = [];
  const first = DATA_ROW, lastG = DATA_ROW + groups.length - 1, totRow = lastG + 1;
  groups.forEach((g, i) => {
    const r = DATA_ROW + i;
    const ref = col => (g.ref.last >= g.ref.first ? `SUM(${qs(g.sheet)}!${col}${g.ref.first}:${col}${g.ref.last})` : null);
    const cell = (col, cents) => (ref(col) ? { formula: ref(col), value: cents / 100 } : 0);
    rows.push([g.name, g.taxId || null, g.recs.length, cell('G', g.amt), cell('H', g.tax), cell('I', g.tot),
      { formula: `IF($F$${totRow}=0,0,F${r}/$F$${totRow})`, value: all.tot ? g.tot / all.tot : 0 }]);
  });
  const sum = (col, value) => (groups.length ? { formula: `SUM(${col}${first}:${col}${lastG})`, value } : 0);
  rows.push({ style: 'total', cells: ['合计', null, { ...sum('C', list.length), align: 'center' }, sum('D', all.amt / 100), sum('E', all.tax / 100), sum('F', all.tot / 100), sum('G', all.tot ? 1 : 0)] });
  if (all.tot) rows.push({ style: 'note', cells: [`合计（大写）：${toUpper(all.tot)}`] });

  // 重复的发票：同一个发票号码传了不止一次。每个号码列一行
  const dupCount = new Map(); // 序号 → 一共传了几次
  for (const d of dups) if (d.duplicateOf) dupCount.set(d.duplicateOf, (dupCount.get(d.duplicateOf) || 1) + 1);
  rows.push(null);
  rows.push({ style: 'section', cells: [dupCount.size ? { value: `重复的发票（多传了 ${dups.length} 张，已去掉）`, color: RED } : '重复的发票'] });
  if (!dupCount.size) {
    rows.push({ style: 'note', cells: ['这一批没有重复的发票。'] });
  } else {
    rows.push({ style: 'note', cells: [`下面这 ${dupCount.size} 个发票号码在这一批里传了不止一次。每张只算一次（就是对应序号的那一行），多出来的 ${dups.length} 张没有算进合计，也没有放进 Word。`] });
    const SPAN = [0, 6];
    rows.push({ style: 'header', span: SPAN, cells: ['购买方', '发票号', '传了几次', '开票日期', '票据类型', '合计', '序号'] });
    for (const [seq, n] of [...dupCount.entries()].sort((a, b) => a[0] - b[0])) {
      const r = list[seq - 1];
      if (!r) continue;
      const k = invoiceKind(r);
      rows.push({ span: SPAN, cells: [buyer.get(r)?.name || null, r.fields.invoice_number,
        { value: `${n} 次`, kind: 'text', color: RED }, { value: dotDate(r.fields.issue_date), kind: 'text', align: 'center' },
        { value: k, kind: 'text', align: 'center', color: k === '专票' ? RED : undefined }, money(r.fields.total), { value: seqOf.get(r), kind: 'int', align: 'center' }] });
    }
  }
  const sub = [dateRange(list), `共 ${list.length} 张`, `价税合计 ¥${fmtMoney(all.tot)}`, `${groups.length} 个购买方`,
    dups.length ? `另有 ${dups.length} 张重复，没算进合计（见下面）` : '', '序号和 Word 里发票的顺序一致'].filter(Boolean).join('　·　');
  return { name: '汇总', title: { text: `发票汇总${batchName ? `（${batchName}）` : ''}`, sub }, columns, rows, filterRows: groups.length };
}

/**
 * records：要导出的发票（已经去掉重复的，见 main.js 的 counted()）。
 * ordered：records 已经按 exportOrder 排好（网页里传 true，保证序号和网页上的"第 N 张"一样）。
 * duplicates：被去掉的重复发票（每张带 duplicateOf = 留下的那张的序号），在"汇总"里单独列出来。
 * batchName：写在标题里；里面有完整日期（"2026-11-29"）就当报账日期，否则报账日期用导出那天（now）。
 */
export function buildExcel(records, { batchName = '', duplicates = [], ordered = false, now = new Date() } = {}) {
  const list = ordered ? [...records] : exportOrder(records);
  const seqOf = new Map(list.map((r, i) => [r, i + 1]));
  const buyer = buyerOf([...list, ...duplicates]); // 和网页上一样：重复的也参与认购买方
  const groups = [];
  const byKey = new Map();
  for (const r of list) {
    const b = buyer.get(r);
    let g = byKey.get(b.key);
    if (!g) { g = { ...b, recs: [], amt: 0, tax: 0, tot: 0, dups: 0 }; byKey.set(b.key, g); groups.push(g); }
    g.recs.push(r);
    g.amt += toCents(r.fields.amount_excl_tax) || 0; g.tax += toCents(r.fields.tax_amount) || 0; g.tot += toCents(r.fields.total) || 0;
  }
  for (const d of duplicates) { const orig = list[(d.duplicateOf || 0) - 1]; if (orig) byKey.get(buyer.get(orig).key).dups++; }
  // 表名：每个购买方一张（名字太长、有特殊字符、重名的，按 Excel 的规矩改一下），最后是汇总和两张参考表
  const names = sanitizeSheetNames([...groups.map(g => ({ name: g.name })), { name: '汇总' }, { name: '商品明细' }, { name: '完整信息' }]);
  groups.forEach((g, i) => { g.sheet = names[i]; });
  const reportDay = reportDate(batchName, now);
  const sheets = groups.map(g => {
    const sh = buyerSheet(g, g.sheet, { reportDay, seqOf, batchName });
    g.ref = sh.ref;
    delete sh.ref;
    return sh;
  });
  sheets.push({ ...summarySheet(groups, list, duplicates, { batchName, buyer, seqOf }), name: names[groups.length] });

  const detailRows = list.map((r, i) => {
    const f = r.fields;
    return [i + 1, buyer.get(r).name, r.category, dotDate(f.issue_date), f.invoice_number, kindCell(r), f.title, f.seller_name, f.seller_tax_id, f.buyer_name, f.buyer_tax_id,
      money(f.amount_excl_tax), money(f.tax_amount), money(f.total), contentText(f), f.remarks || null, checkCell(r), fileLabel(r)];
  });
  const itemRows = [];
  list.forEach((r, i) => (r.fields.items || []).forEach(it => itemRows.push([
    i + 1, r.fields.invoice_number, buyer.get(r).name, it.name, it.spec, it.unit, num(it.quantity), num(it.unit_price), money(it.amount), it.tax_rate, it.tax === '***' ? '***' : money(it.tax),
  ])));
  sheets.push({
    name: names[groups.length + 1],
    title: { text: '商品明细', sub: '每张发票上的每一行商品或服务　·　发票序号就是各张表里的序号' },
    columns: [
      { header: '发票序号', width: 8, kind: 'int', ...C }, { header: '发票号', width: 24, kind: 'text', ...C }, { header: '购买方', width: 24, kind: 'text' },
      { header: '项目名称', width: 32, kind: 'text' }, { header: '规格型号', width: 12, kind: 'text' }, { header: '单位', width: 6, kind: 'text', ...C },
      { header: '数量', width: 8, kind: 'number' }, { header: '单价', width: 16, kind: 'number' }, { header: '金额', width: 13, kind: 'money' },
      { header: '税率', width: 8, kind: 'text', ...C }, { header: '税额', width: 12, kind: 'money' },
    ],
    rows: itemRows,
    totals: { label: '合计', sumCols: [8, 10] },
  });
  sheets.push({
    name: names[groups.length + 2],
    title: { text: '发票完整信息', sub: '税号、销售方、核对情况等全部识别结果　·　序号就是各张表里的序号' },
    columns: [
      { header: '序号', width: 6, kind: 'int', ...C }, { header: '购买方（分组）', width: 24, kind: 'text' }, { header: '类别', width: 10, kind: 'text', ...C },
      { header: '开票日期', width: 12, kind: 'text', ...C }, { header: '发票号', width: 24, kind: 'text', ...C }, { header: '票据类型', width: 10, kind: 'text', ...C },
      { header: '票面标题', width: 24, kind: 'text' }, { header: '销售方', width: 30, kind: 'text' }, { header: '销售方税号', width: 22, kind: 'text', ...C },
      { header: '购买方', width: 30, kind: 'text' }, { header: '购买方税号', width: 22, kind: 'text', ...C },
      { header: '金额', width: 14, kind: 'money' }, { header: '税额', width: 12, kind: 'money' }, { header: '合计', width: 14, kind: 'money' },
      { header: '内容', width: 30, kind: 'text' }, { header: '发票备注', width: 30, kind: 'text' }, { header: '核对情况', width: 30, kind: 'text' },
      { header: '文件名', width: 24, kind: 'text' },
    ],
    rows: detailRows,
    totals: { label: '合计', sumCols: [11, 12, 13] },
  });
  return buildXlsx({ theme: 'report', sheets });
}

/** ordered：records 已经按 exportOrder 排好（网页里传 true） */
export async function buildWord(records, { ordered = false } = {}) {
  const list = ordered ? records : exportOrder(records);
  const images = [];
  for (const r of list) {
    for (const img of [r.image, ...(r.extraImages || [])]) {
      if (!img?.blob) continue;
      images.push({ data: new Uint8Array(await img.blob.arrayBuffer()), type: 'jpeg', width: img.width, height: img.height });
    }
  }
  return buildDocx({ images });
}
