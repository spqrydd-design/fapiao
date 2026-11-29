// 显示和导出用同一个顺序：按类别（固定顺序）→ 开票日期 → 上传先后
import { CATEGORIES } from './categories.js';

export function exportOrder(records) {
  const catIdx = c => { const i = CATEGORIES.indexOf(c); return i < 0 ? CATEGORIES.length - 1 : i; };
  return [...records].sort((a, b) =>
    catIdx(a.category) - catIdx(b.category) ||
    String(a.fields?.issue_date || '9999').localeCompare(String(b.fields?.issue_date || '9999')) ||
    ((a.addedAt || 0) - (b.addedAt || 0)) || ((a.page || 0) - (b.page || 0)));
}

/** 发票号码重复的标出来：rec.duplicateOf = 第一次出现的那张的编号（编号不算重复的，和界面上"第 N 张"一致） */
export function markDuplicates(ordered) {
  const seen = new Map();
  let n = 0;
  for (const r of ordered) {
    const key = r.fields?.invoice_number ? `${r.fields.invoice_code || ''}#${r.fields.invoice_number}` : null;
    r.duplicateOf = null;
    if (key && seen.has(key)) { r.duplicateOf = seen.get(key); continue; }
    n++;
    if (key) seen.set(key, n);
  }
}
