// 生成给会计的两个文件：Excel（统计）和 Word（纯发票原图）
import { buildXlsx } from './xlsx.js';
import { buildDocx } from './docx.js';
import { toCents, toNum, toUpper, fmtMoney } from './money.js';
import { exportOrder } from './order.js';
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
function dateRange(list) {
  const dates = list.map(r => r.fields.issue_date).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d || '')).sort();
  if (!dates.length) return '';
  return dates[0] === dates.at(-1) ? `开票日期 ${dates[0]}` : `开票日期 ${dates[0]} 至 ${dates.at(-1)}`;
}

/**
 * 第一张表"明细和汇总"：每张发票一行（日期、号码、专票 / 普票、金额），按类别分组、每组后面有小计，
 * 最后是总计和分类汇总。金额都写成公式（Excel 里改了某张的金额，小计、汇总会跟着变），
 * 同时带上算好的值，手机预览、微信预览这类不会算公式的也能看到数字。
 */
function mainSheet(list, batchName, dups = []) {
  // 列：A 序号 B 类别 C 开票日期 D 发票号码 E 发票类型（专票 / 普票） F 开票单位 G 金额 H 税额 I 价税合计 J 核对情况
  const columns = [
    { header: '序号', width: 6, kind: 'int', ...C }, { header: '类别', width: 10, kind: 'text', ...C },
    { header: '开票日期', width: 12, kind: 'text', ...C }, { header: '发票号码', width: 24, kind: 'text', ...C },
    { header: '发票类型', width: 10, kind: 'text', ...C }, { header: '开票单位', width: 34, kind: 'text' },
    { header: '金额（不含税）', width: 15, kind: 'money' }, { header: '税额', width: 12, kind: 'money' },
    { header: '价税合计', width: 15, kind: 'money' }, { header: '核对情况', width: 26, kind: 'text' },
  ];
  const rows = [];
  const at = () => rows.length + DATA_ROW; // 下一行在 Excel 里是第几行
  const cents = (r, k) => toCents(r.fields[k]) || 0;
  const sumF = (col, a, b, c) => (b >= a ? { formula: `SUBTOTAL(9,${col}${a}:${col}${b})`, value: c / 100 } : 0);

  // 按类别分组（list 已经按 类别 → 日期 排好）
  const groups = [];
  for (const r of list) {
    if (!groups.length || groups.at(-1).cat !== r.category) groups.push({ cat: r.category, recs: [] });
    groups.at(-1).recs.push(r);
  }
  let seq = 0;
  const all = { amt: 0, tax: 0, tot: 0 };
  for (const g of groups) {
    g.first = at();
    g.amt = 0; g.tax = 0; g.tot = 0;
    for (const r of g.recs) {
      const f = r.fields;
      rows.push([++seq, r.category, f.issue_date, f.invoice_number, kindCell(r), f.seller_name || (invoiceKind(r) ? null : f.title),
        money(f.amount_excl_tax), money(f.tax_amount), money(f.total), checkCell(r)]);
      g.amt += cents(r, 'amount_excl_tax'); g.tax += cents(r, 'tax_amount'); g.tot += cents(r, 'total');
    }
    const last = at() - 1;
    rows.push({ style: 'subtotal', cells: [null, `${g.cat}小计（${g.recs.length} 张）`, null, null, null, null,
      sumF('G', g.first, last, g.amt), sumF('H', g.first, last, g.tax), sumF('I', g.first, last, g.tot), null] });
    all.amt += g.amt; all.tax += g.tax; all.tot += g.tot;
  }
  const lastDetail = at() - 1; // 最后一个小计行
  const filterRows = rows.length; // 筛选只管明细和小计（按类别筛选时，总计会跟着只算筛出来的）
  rows.push({ style: 'total', cells: [null, `总计（共 ${list.length} 张）`, null, null, null, null,
    sumF('G', DATA_ROW, lastDetail, all.amt), sumF('H', DATA_ROW, lastDetail, all.tax), sumF('I', DATA_ROW, lastDetail, all.tot), null] });

  // 分类汇总（B~G 列）
  rows.push(null);
  rows.push({ style: 'section', cells: ['分类汇总'] });
  const SPAN = [1, 6];
  rows.push({ style: 'header', span: SPAN, cells: [null, '类别', '张数', '金额（不含税）', '税额', '价税合计', '占比'] });
  const firstSum = at(), lastSum = firstSum + groups.length - 1, totRow = lastSum + 1;
  const rng = col => `$${col}$${DATA_ROW}:$${col}$${Math.max(DATA_ROW, lastDetail)}`;
  for (const g of groups) {
    const r = at();
    rows.push({ span: SPAN, cells: [null, { value: g.cat, kind: 'text' },
      { formula: `COUNTIF(${rng('B')},${q(g.cat)})`, value: g.recs.length, kind: 'int', align: 'center' },
      { formula: `SUMIF(${rng('B')},${q(g.cat)},${rng('G')})`, value: g.amt / 100, kind: 'money' },
      { formula: `SUMIF(${rng('B')},${q(g.cat)},${rng('H')})`, value: g.tax / 100, kind: 'money' },
      { formula: `SUMIF(${rng('B')},${q(g.cat)},${rng('I')})`, value: g.tot / 100, kind: 'money' },
      { formula: `IF($F$${totRow}=0,0,F${r}/$F$${totRow})`, value: all.tot ? g.tot / all.tot : 0, kind: 'percent' }] });
  }
  const sum = (col, value, kind) => (groups.length ? { formula: `SUM(${col}${firstSum}:${col}${lastSum})`, value, kind } : { value: 0, kind });
  rows.push({ style: 'total', span: SPAN, cells: [null, '合计', { ...sum('C', list.length, 'int'), align: 'center' }, sum('D', all.amt / 100, 'money'),
    sum('E', all.tax / 100, 'money'), sum('F', all.tot / 100, 'money'), sum('G', all.tot ? 1 : 0, 'percent')] });
  if (all.tot) rows.push({ style: 'note', cells: [null, `价税合计（大写）：${toUpper(all.tot)}`] });

  // 重复的发票：同一个发票号码传了不止一次。每个号码列一行：序号（明细里留下的那一张）、传了几次、号码等
  const dupCount = new Map(); // 序号 → 一共传了几次
  for (const d of dups) if (d.duplicateOf) dupCount.set(d.duplicateOf, (dupCount.get(d.duplicateOf) || 1) + 1);
  rows.push(null);
  rows.push({ style: 'section', cells: [dupCount.size ? { value: `重复的发票（多传了 ${dups.length} 张，已去掉）`, color: RED } : '重复的发票'] });
  if (!dupCount.size) {
    rows.push({ style: 'note', cells: ['这一批没有重复的发票。'] });
  } else {
    rows.push({ style: 'note', cells: [`下面这 ${dupCount.size} 个发票号码在这一批里传了不止一次。每张只算一次（就是上面明细里同一序号的那一行），多出来的 ${dups.length} 张没有算进合计，也没有放进 Word。`] });
    const SPAN_D = [0, 6];
    rows.push({ style: 'header', span: SPAN_D, cells: ['序号', '传了几次', '开票日期', '发票号码', '发票类型', '开票单位', '价税合计'] });
    for (const [seq, n] of [...dupCount.entries()].sort((a, b) => a[0] - b[0])) {
      const r = list[seq - 1];
      if (!r) continue;
      const f = r.fields;
      rows.push({ span: SPAN_D, cells: [seq, { value: `${n} 次`, color: RED }, f.issue_date, f.invoice_number, kindCell(r),
        f.seller_name || (invoiceKind(r) ? null : f.title), money(f.total)] });
    }
  }

  const sub = [dateRange(list), `共 ${list.length} 张`, `价税合计 ¥${fmtMoney(all.tot)}`, dups.length ? `另有 ${dups.length} 张重复，没算进合计（见表格最下面）` : '',
    '序号和 Word 里发票的顺序一致'].filter(Boolean).join('　·　');
  return { name: '明细和汇总', title: { text: `发票统计表${batchName ? `（${batchName}）` : ''}`, sub }, columns, rows, filterRows };
}

/**
 * records 已经去掉了重复的发票（见 main.js 的 counted()）；batchName 写在标题里；
 * duplicates：被去掉的重复发票（每张带 duplicateOf = 明细里留下的那张的序号），在第一张表最下面单独列出来
 */
export function buildExcel(records, { batchName = '', duplicates = [] } = {}) {
  const list = exportOrder(records);
  const detailRows = list.map((r, i) => {
    const f = r.fields;
    return [i + 1, r.category, f.issue_date, f.invoice_number, kindCell(r), f.title, f.seller_name, f.seller_tax_id, f.buyer_name, f.buyer_tax_id,
      money(f.amount_excl_tax), money(f.tax_amount), money(f.total), f.remarks || null, checkCell(r), fileLabel(r)];
  });
  const itemRows = [];
  list.forEach((r, i) => (r.fields.items || []).forEach(it => itemRows.push([
    i + 1, r.fields.invoice_number, r.category, it.name, it.spec, it.unit, num(it.quantity), num(it.unit_price), money(it.amount), it.tax_rate, it.tax === '***' ? '***' : money(it.tax),
  ])));
  return buildXlsx({
    theme: 'report',
    sheets: [
      mainSheet(list, batchName, duplicates),
      {
        name: '商品明细',
        title: { text: '商品明细', sub: '每张发票上的每一行商品或服务　·　发票序号就是第一张表的序号' },
        columns: [
          { header: '发票序号', width: 8, kind: 'int', ...C }, { header: '发票号码', width: 24, kind: 'text', ...C }, { header: '类别', width: 10, kind: 'text', ...C },
          { header: '项目名称', width: 32, kind: 'text' }, { header: '规格型号', width: 12, kind: 'text' }, { header: '单位', width: 6, kind: 'text', ...C },
          { header: '数量', width: 8, kind: 'number' }, { header: '单价', width: 16, kind: 'number' }, { header: '金额', width: 13, kind: 'money' },
          { header: '税率', width: 8, kind: 'text', ...C }, { header: '税额', width: 12, kind: 'money' },
        ],
        rows: itemRows,
        totals: { label: '合计', sumCols: [8, 10] },
      },
      {
        name: '完整信息',
        title: { text: '发票完整信息', sub: '购买方、销售方税号等全部识别结果　·　序号就是第一张表的序号' },
        columns: [
          { header: '序号', width: 6, kind: 'int', ...C }, { header: '类别', width: 10, kind: 'text', ...C }, { header: '开票日期', width: 12, kind: 'text', ...C },
          { header: '发票号码', width: 24, kind: 'text', ...C }, { header: '发票类型', width: 10, kind: 'text', ...C }, { header: '票面标题', width: 24, kind: 'text' },
          { header: '销售方', width: 30, kind: 'text' },
          { header: '销售方税号', width: 22, kind: 'text', ...C }, { header: '购买方', width: 30, kind: 'text' }, { header: '购买方税号', width: 22, kind: 'text', ...C },
          { header: '金额（不含税）', width: 14, kind: 'money' }, { header: '税额', width: 12, kind: 'money' }, { header: '价税合计', width: 14, kind: 'money' },
          { header: '发票备注', width: 30, kind: 'text' }, { header: '核对情况', width: 30, kind: 'text' },
          { header: '文件名', width: 24, kind: 'text' },
        ],
        rows: detailRows,
        totals: { label: '合计', sumCols: [10, 11, 12] },
      },
    ],
  });
}

export async function buildWord(records) {
  const list = exportOrder(records);
  const images = [];
  for (const r of list) {
    for (const img of [r.image, ...(r.extraImages || [])]) {
      if (!img?.blob) continue;
      images.push({ data: new Uint8Array(await img.blob.arrayBuffer()), type: 'jpeg', width: img.width, height: img.height });
    }
  }
  return buildDocx({ images });
}
