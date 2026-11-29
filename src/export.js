// 生成给会计的两个文件：Excel（统计）和 Word（纯发票原图）
import { buildXlsx } from './xlsx.js';
import { buildDocx } from './docx.js';
import { toCents, toNum } from './money.js';
import { exportOrder, markDuplicates } from './order.js';
import { verdict } from './checks.js';

const money = v => { const c = toCents(v); return c == null ? (v || null) : c / 100; };
const num = v => { const n = toNum(v); return n == null ? (v || null) : n; };

function mainItem(f) {
  const items = [...(f.items || [])].sort((a, b) => Math.abs(toCents(b.amount) || 0) - Math.abs(toCents(a.amount) || 0));
  const name = items[0]?.name || '';
  return items.length > 1 ? `${name} 等 ${items.length} 项` : name;
}

export function buildExcel(records) {
  const list = exportOrder(records);
  markDuplicates(list);
  // 分类汇总
  const cats = new Map();
  for (const r of list) {
    const c = cats.get(r.category) || { n: 0, amt: 0, tax: 0, tot: 0 };
    c.n++; c.amt += toCents(r.fields.amount_excl_tax) || 0; c.tax += toCents(r.fields.tax_amount) || 0; c.tot += toCents(r.fields.total) || 0;
    cats.set(r.category, c);
  }
  const summaryRows = [...cats.entries()].map(([cat, c]) => [cat, c.n, c.amt / 100, c.tax / 100, c.tot / 100]);
  const detailRows = list.map((r, i) => {
    const f = r.fields, v = verdict(r);
    const problems = (r.checks || []).filter(c => c.ok === false).map(c => c.text);
    return [i + 1, r.category, f.issue_date, f.invoice_number, f.title, f.seller_name, f.seller_tax_id, f.buyer_name, f.buyer_tax_id,
      money(f.amount_excl_tax), money(f.tax_amount), money(f.total), mainItem(f),
      problems.length ? problems.join('；') : v.text, r.duplicateOf ? '与第 ' + r.duplicateOf + ' 张号码重复' : '', r.fileName + (r.pages > 1 ? ` 第${r.page}页` : '')];
  });
  const itemRows = [];
  list.forEach((r, i) => (r.fields.items || []).forEach(it => itemRows.push([
    i + 1, r.fields.invoice_number, r.category, it.name, it.spec, it.unit, num(it.quantity), num(it.unit_price), money(it.amount), it.tax_rate, it.tax === '***' ? '***' : money(it.tax),
  ])));
  return buildXlsx({
    sheets: [
      {
        name: '分类汇总',
        columns: [{ header: '类别', width: 12, kind: 'text' }, { header: '张数', width: 8, kind: 'int' }, { header: '金额（不含税）', width: 16, kind: 'money' },
          { header: '税额', width: 14, kind: 'money' }, { header: '价税合计', width: 16, kind: 'money' }],
        rows: summaryRows,
        totals: { label: '合计', sumCols: [1, 2, 3, 4] },
      },
      {
        name: '发票明细',
        columns: [
          { header: '序号', width: 6, kind: 'int' }, { header: '类别', width: 10, kind: 'text' }, { header: '开票日期', width: 12, kind: 'text' },
          { header: '发票号码', width: 24, kind: 'text' }, { header: '发票类型', width: 24, kind: 'text' }, { header: '销售方', width: 30, kind: 'text' },
          { header: '销售方税号', width: 22, kind: 'text' }, { header: '购买方', width: 30, kind: 'text' }, { header: '购买方税号', width: 22, kind: 'text' },
          { header: '金额（不含税）', width: 14, kind: 'money' }, { header: '税额', width: 12, kind: 'money' }, { header: '价税合计', width: 14, kind: 'money' },
          { header: '主要项目', width: 30, kind: 'text' }, { header: '核对结果', width: 30, kind: 'text' }, { header: '重复提醒', width: 16, kind: 'text' },
          { header: '文件名', width: 24, kind: 'text' },
        ],
        rows: detailRows,
        totals: { label: '合计', sumCols: [9, 10, 11] },
      },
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
