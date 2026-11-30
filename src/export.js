// 生成给会计的两个文件：Excel（统计）和 Word（纯发票原图）
import { buildXlsx } from './xlsx.js';
import { buildDocx } from './docx.js';
import { toCents, toNum, toUpper } from './money.js';
import { exportOrder } from './order.js';
import { verdict } from './checks.js';
import { describe } from './describe.js';

const money = v => { const c = toCents(v); return c == null ? (v || null) : c / 100; };
const num = v => { const n = toNum(v); return n == null ? (v || null) : n; };
const fileLabel = r => r.fileName + (r.pageLabel ? ` ${r.pageLabel}` : r.pages > 1 ? ` 第${r.page}页` : '');
const checkText = r => {
  const problems = (r.checks || []).filter(c => c.ok === false).map(c => c.text);
  return problems.length ? problems.join('；') : verdict(r).text;
};
const q = s => `"${String(s).replace(/"/g, '""')}"`; // 公式里的文字

/**
 * 第一张表"明细和汇总"：每张发票一行（日期、号码、具体事项、金额），按类别分组、每组后面有小计，
 * 最后是总计和分类汇总。金额都写成公式（Excel 里改了某张的金额，小计、汇总会跟着变），
 * 同时带上算好的值，手机预览、微信预览这类不会算公式的也能看到数字。
 */
function mainSheet(list) {
  // 列：A 序号 B 类别 C 开票日期 D 发票号码 E 具体事项 F 开票单位 G 金额 H 税额 I 价税合计 J 核对情况
  const columns = [
    { header: '序号', width: 6, kind: 'int' }, { header: '类别', width: 10, kind: 'text' },
    { header: '开票日期', width: 12, kind: 'text' }, { header: '发票号码', width: 23, kind: 'text' },
    { header: '具体事项', width: 42, kind: 'text' }, { header: '开票单位', width: 30, kind: 'text' },
    { header: '金额（不含税）', width: 15, kind: 'money' }, { header: '税额', width: 12, kind: 'money' },
    { header: '价税合计', width: 15, kind: 'money' }, { header: '核对情况', width: 24, kind: 'text' },
  ];
  const rows = [];
  const at = () => rows.length + 2; // 下一行在 Excel 里是第几行（第 1 行是表头）
  const cents = (r, k) => toCents(r.fields[k]) || 0;
  const sumF = (fn, col, a, b, c) => (b >= a ? { formula: `${fn}(9,${col}${a}:${col}${b})`, value: c / 100 } : 0);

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
      rows.push([++seq, r.category, f.issue_date, f.invoice_number, describe(f), f.seller_name || f.title,
        money(f.amount_excl_tax), money(f.tax_amount), money(f.total), checkText(r)]);
      g.amt += cents(r, 'amount_excl_tax'); g.tax += cents(r, 'tax_amount'); g.tot += cents(r, 'total');
    }
    const last = at() - 1;
    rows.push({ style: 'subtotal', cells: [null, `${g.cat}小计（${g.recs.length} 张）`, null, null, null, null,
      sumF('SUBTOTAL', 'G', g.first, last, g.amt), sumF('SUBTOTAL', 'H', g.first, last, g.tax), sumF('SUBTOTAL', 'I', g.first, last, g.tot), null] });
    all.amt += g.amt; all.tax += g.tax; all.tot += g.tot;
  }
  const lastDetail = at() - 1; // 最后一个小计行
  const filterRows = rows.length; // 筛选只管明细和小计（按类别筛选时，总计会跟着只算筛出来的）
  rows.push({ style: 'total', cells: [null, `总计（共 ${list.length} 张）`, null, null, null, null,
    sumF('SUBTOTAL', 'G', 2, lastDetail, all.amt), sumF('SUBTOTAL', 'H', 2, lastDetail, all.tax), sumF('SUBTOTAL', 'I', 2, lastDetail, all.tot), null] });

  // 分类汇总（B~G 列）
  rows.push(null);
  rows.push({ style: 'section', cells: ['分类汇总'] });
  const dates = list.map(r => r.fields.issue_date).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d || '')).sort();
  const info = [];
  if (dates.length) info.push(dates[0] === dates.at(-1) ? `开票日期：${dates[0]}` : `开票日期：${dates[0]} 至 ${dates.at(-1)}`);
  info.push(`共 ${list.length} 张发票`, '序号和 Word 文件里发票的顺序一致');
  rows.push({ style: 'note', cells: [info.join('；')] });
  const SPAN = [1, 6];
  rows.push({ style: 'header', span: SPAN, cells: [null, '类别', '张数', '金额（不含税）', '税额', '价税合计', '占比'] });
  const firstSum = at(), lastSum = firstSum + groups.length - 1, totRow = lastSum + 1;
  const rng = col => `$${col}$2:$${col}$${Math.max(2, lastDetail)}`;
  for (const g of groups) {
    const r = at();
    rows.push([null, g.cat,
      { formula: `COUNTIF(${rng('B')},${q(g.cat)})`, value: g.recs.length, kind: 'int' },
      { formula: `SUMIF(${rng('B')},${q(g.cat)},${rng('G')})`, value: g.amt / 100, kind: 'money' },
      { formula: `SUMIF(${rng('B')},${q(g.cat)},${rng('H')})`, value: g.tax / 100, kind: 'money' },
      { formula: `SUMIF(${rng('B')},${q(g.cat)},${rng('I')})`, value: g.tot / 100, kind: 'money' },
      { formula: `IF($F$${totRow}=0,0,F${r}/$F$${totRow})`, value: all.tot ? g.tot / all.tot : 0, kind: 'percent' }]);
  }
  const sum = (col, value, kind) => (groups.length ? { formula: `SUM(${col}${firstSum}:${col}${lastSum})`, value, kind } : { value: 0, kind });
  rows.push({ style: 'total', span: SPAN, cells: [null, '合计', sum('C', list.length, 'int'), sum('D', all.amt / 100, 'money'),
    sum('E', all.tax / 100, 'money'), sum('F', all.tot / 100, 'money'), sum('G', all.tot ? 1 : 0, 'percent')] });
  if (all.tot) rows.push({ style: 'note', cells: [null, `价税合计（大写）：${toUpper(all.tot)}`] });

  return { name: '明细和汇总', columns, rows, filterRows };
}

/** records 已经去掉了重复的发票（见 main.js 的 counted()） */
export function buildExcel(records) {
  const list = exportOrder(records);
  const detailRows = list.map((r, i) => {
    const f = r.fields;
    return [i + 1, r.category, f.issue_date, f.invoice_number, f.title, f.seller_name, f.seller_tax_id, f.buyer_name, f.buyer_tax_id,
      money(f.amount_excl_tax), money(f.tax_amount), money(f.total), describe(f), f.remarks || null, checkText(r), fileLabel(r)];
  });
  const itemRows = [];
  list.forEach((r, i) => (r.fields.items || []).forEach(it => itemRows.push([
    i + 1, r.fields.invoice_number, r.category, it.name, it.spec, it.unit, num(it.quantity), num(it.unit_price), money(it.amount), it.tax_rate, it.tax === '***' ? '***' : money(it.tax),
  ])));
  return buildXlsx({
    sheets: [
      mainSheet(list),
      {
        name: '商品明细',
        columns: [
          { header: '发票序号', width: 8, kind: 'int' }, { header: '发票号码', width: 24, kind: 'text' }, { header: '类别', width: 10, kind: 'text' },
          { header: '项目名称', width: 30, kind: 'text' }, { header: '规格型号', width: 12, kind: 'text' }, { header: '单位', width: 6, kind: 'text' },
          { header: '数量', width: 8, kind: 'number' }, { header: '单价', width: 16, kind: 'number' }, { header: '金额', width: 12, kind: 'money' },
          { header: '税率', width: 8, kind: 'text' }, { header: '税额', width: 12, kind: 'money' },
        ],
        rows: itemRows,
        totals: { label: '合计', sumCols: [8, 10] },
      },
      {
        name: '完整信息',
        columns: [
          { header: '序号', width: 6, kind: 'int' }, { header: '类别', width: 10, kind: 'text' }, { header: '开票日期', width: 12, kind: 'text' },
          { header: '发票号码', width: 24, kind: 'text' }, { header: '发票类型', width: 24, kind: 'text' }, { header: '销售方', width: 30, kind: 'text' },
          { header: '销售方税号', width: 22, kind: 'text' }, { header: '购买方', width: 30, kind: 'text' }, { header: '购买方税号', width: 22, kind: 'text' },
          { header: '金额（不含税）', width: 14, kind: 'money' }, { header: '税额', width: 12, kind: 'money' }, { header: '价税合计', width: 14, kind: 'money' },
          { header: '具体事项', width: 30, kind: 'text' }, { header: '发票备注', width: 30, kind: 'text' }, { header: '核对情况', width: 30, kind: 'text' },
          { header: '文件名', width: 24, kind: 'text' },
        ],
        rows: detailRows,
        totals: { label: '合计', sumCols: [9, 10, 11] },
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
