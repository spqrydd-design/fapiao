// 显示和导出用同一个顺序：按购买方分组（发票多的购买方在前）→ 开票日期 → 上传先后。
// 网页上的"第 N 张"、Excel 的序号、Word 里图片的顺序都按这个排，所以三处对得上。

export const UNKNOWN_BUYER = '购买方没认出来';

const normName = s => String(s || '').replace(/\s+/g, '').replace(/（/g, '(').replace(/）/g, ')');
const taxIdOf = s => { const t = String(s || '').toUpperCase().replace(/\s+/g, ''); return /^[0-9A-Z]{15,20}$/.test(t) ? t : ''; };
/** 一样长、最多差一个字：多半是认字认错了一个字 */
function oneOff(a, b) {
  if (a.length !== b.length || a.length < 6) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i] && ++d > 1) return false;
  return true;
}
const mostCommon = list => {
  const n = new Map();
  for (const x of list) if (x) n.set(x, (n.get(x) || 0) + 1);
  let best = '', bn = 0;
  for (const [x, c] of n) if (c > bn) { best = x; bn = c; }
  return best;
};

/**
 * 每张发票属于哪个购买方：返回 Map(发票记录 → { key, name, taxId })
 * 同一个税号、或同一个名称的算一家；名称只差一个字（认字错了）的也并到一起，除非两边的税号都认出来了而且不一样。
 * 名称和税号都没认出来的，放在一起叫"购买方没认出来"。
 */
export function buyerOf(records) {
  const info = records.map(r => ({ name: normName(r.fields?.buyer_name), id: taxIdOf(r.fields?.buyer_tax_id) }));
  const parent = info.map((_, i) => i);
  const find = i => (parent[i] === i ? i : (parent[i] = find(parent[i])));
  const union = (a, b) => { a = find(a); b = find(b); if (a !== b) parent[b] = a; };
  const byId = new Map(), byName = new Map();
  info.forEach((x, i) => {
    if (x.id) { if (byId.has(x.id)) union(byId.get(x.id), i); else byId.set(x.id, i); }
    if (x.name) { if (byName.has(x.name)) union(byName.get(x.name), i); else byName.set(x.name, i); }
  });
  const idsOf = root => new Set(info.filter((_, i) => find(i) === root).map(x => x.id).filter(Boolean));
  const names = [...byName.keys()];
  for (let a = 0; a < names.length; a++) {
    for (let b = a + 1; b < names.length; b++) {
      if (!oneOff(names[a], names[b])) continue;
      const ra = find(byName.get(names[a])), rb = find(byName.get(names[b]));
      if (ra === rb) continue;
      const ia = idsOf(ra), ib = idsOf(rb);
      if (ia.size && ib.size && ![...ia].some(x => ib.has(x))) continue;
      union(ra, rb);
    }
  }
  const groups = new Map();
  info.forEach((x, i) => {
    const root = x.name || x.id ? find(i) : -1;
    if (!groups.has(root)) groups.set(root, []);
    groups.get(root).push(i);
  });
  const out = new Map();
  for (const [root, members] of groups) {
    const name = root === -1 ? '' : mostCommon(members.map(i => info[i].name));
    const taxId = root === -1 ? '' : mostCommon(members.map(i => info[i].id));
    const g = { key: root === -1 ? '?' : taxId || name, name: name || (taxId ? `税号 ${taxId}` : UNKNOWN_BUYER), taxId };
    for (const i of members) out.set(records[i], g);
  }
  return out;
}

export function exportOrder(records) {
  const buyer = buyerOf(records);
  // 购买方的先后按"有几张不同的发票"排（重复传的不多算，免得多传几张就把顺序打乱）
  const invoices = new Map();
  for (const r of records) {
    const k = buyer.get(r).key;
    if (!invoices.has(k)) invoices.set(k, new Set());
    invoices.get(k).add(r.fields?.invoice_number ? `${r.fields.invoice_code || ''}#${r.fields.invoice_number}` : r);
  }
  const count = new Map([...invoices].map(([k, s]) => [k, s.size]));
  const grp = r => buyer.get(r);
  return [...records].sort((a, b) => {
    const ga = grp(a), gb = grp(b);
    if (ga.key !== gb.key) {
      if (ga.key === '?' || gb.key === '?') return ga.key === '?' ? 1 : -1; // 没认出购买方的放最后
      return (count.get(gb.key) - count.get(ga.key)) || ga.name.localeCompare(gb.name, 'zh') || ga.key.localeCompare(gb.key);
    }
    return String(a.fields?.issue_date || '9999').localeCompare(String(b.fields?.issue_date || '9999')) ||
      ((a.addedAt || 0) - (b.addedAt || 0)) || ((a.page || 0) - (b.page || 0));
  });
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
