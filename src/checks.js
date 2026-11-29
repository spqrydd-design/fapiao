// 自动核对：给每张发票列出"对得上 / 对不上 / 没法核对"的几项，界面和 Excel 都用这个结果。
import { toCents, toNum, toRate, parseUpper, usccValid, idCardValid, fmtMoney } from './money.js';

/** 返回 [{ ok: true|false|null, text }] */
export function runChecks(f, { qr = null } = {}) {
  const out = [];
  const push = (ok, text) => out.push({ ok, text });
  const items = f.items || [];
  const amt = toCents(f.amount_excl_tax), tax = toCents(f.tax_amount), tot = toCents(f.total);

  if (tot == null) push(false, '没找到价税合计，请对照原图填上');
  if (!f.invoice_number) push(false, '没找到发票号码');
  if (!f.issue_date) push(false, '没找到开票日期');
  else if (!validDate(f.issue_date)) push(false, `开票日期"${f.issue_date}"看起来不对`);

  const itemAmts = items.map(it => toCents(it.amount));
  if (amt != null && items.length && itemAmts.every(v => v != null)) {
    const s = itemAmts.reduce((a, b) => a + b, 0);
    push(s === amt, s === amt ? `明细金额相加 = 合计金额 ${fmtMoney(amt)}` : `明细金额相加是 ${fmtMoney(s)}，合计金额写的是 ${fmtMoney(amt)}`);
  }
  const itemTaxes = items.map(it => (it.tax === '***' ? 0 : toCents(it.tax)));
  if (tax != null && items.length && itemTaxes.every(v => v != null)) {
    const s = itemTaxes.reduce((a, b) => a + b, 0);
    push(s === tax, s === tax ? `明细税额相加 = 合计税额 ${fmtMoney(tax)}` : `明细税额相加是 ${fmtMoney(s)}，合计税额写的是 ${fmtMoney(tax)}`);
  }
  if (amt != null && tax != null && tot != null) {
    const ok = amt + tax === tot;
    push(ok, ok ? `金额 + 税额 = 价税合计 ${fmtMoney(tot)}` : `金额 ${fmtMoney(amt)} + 税额 ${fmtMoney(tax)} = ${fmtMoney(amt + tax)}，但价税合计写的是 ${fmtMoney(tot)}`);
  }
  if (f.total_in_words) {
    const u = parseUpper(f.total_in_words);
    if (u == null) push(null, '大写金额读不懂，没法核对');
    else if (tot != null) push(u === tot, u === tot ? '大写金额和小写一致' : `大写金额是 ${fmtMoney(u)}，和小写 ${fmtMoney(tot)} 不一致`);
  }
  // 明细行
  const badQty = [], badTax = [];
  items.forEach((it, i) => {
    const q = toNum(it.quantity), p = toNum(it.unit_price), a = toCents(it.amount), r = toRate(it.tax_rate), t = toCents(it.tax);
    if (q != null && p != null && a != null) {
      const exp = Math.round(q * p * 100);
      if (Math.abs(exp - a) > Math.max(1, Math.abs(a) * 0.0005)) badQty.push(i + 1);
    }
    if (a != null && r != null && t != null && Math.abs(Math.round(a * r) - t) > 1) badTax.push(i + 1);
  });
  const hasQ = items.some(it => toNum(it.quantity) != null && toNum(it.unit_price) != null);
  if (hasQ) push(!badQty.length, badQty.length ? `第 ${badQty.join('、')} 行：数量×单价 和金额对不上` : '每行 数量×单价 = 金额');
  const hasT = items.some(it => toRate(it.tax_rate) != null && toCents(it.tax) != null);
  if (hasT) {
    // 差额征税的发票，税额本来就不等于 金额×税率；只要各行税额加起来和合计、价税合计都对得上，就不算错
    const taxSum = itemTaxes.every(v => v != null) ? itemTaxes.reduce((a, b) => a + b, 0) : null;
    const totalsAgree = taxSum != null && taxSum === tax && amt != null && tot != null && amt + tax === tot;
    if (badTax.length && (totalsAgree || /差额/.test((f.remarks || '') + items.map(i => i.name).join('')))) {
      push(null, `第 ${badTax.join('、')} 行的税额不是按 金额×税率 算的（可能是差额征税），合计数是对得上的`);
    } else push(!badTax.length, badTax.length ? `第 ${badTax.join('、')} 行：金额×税率 和税额对不上` : '每行 金额×税率 = 税额');
  }
  // 税号校验位
  for (const [key, label] of [['seller_tax_id', '销售方'], ['buyer_tax_id', '购买方']]) {
    const id = (f[key] || '').toUpperCase();
    if (id.length === 18) {
      const ok = usccValid(id) || idCardValid(id);
      push(ok, ok ? `${label}税号校验位正确` : `${label}税号校验位对不上，可能有字认错了`);
    }
  }
  if (qr) {
    const same = (!qr.number || qr.number === f.invoice_number) && (!qr.date || qr.date === f.issue_date);
    push(same, same ? '和发票二维码里的号码、日期一致' : '和发票二维码里的号码或日期不一致');
  }
  return out;
}

/**
 * 认字"不太确定"的字段，如果已经被核对规则证实了（比如金额+税额=价税合计、税号校验位对），
 * 就不再提醒；只留下真正需要人看的地方。直接修改 f.uncertain。
 */
export function pruneUncertain(f, qr = null) {
  if (!f.uncertain?.length) return f;
  const amt = toCents(f.amount_excl_tax), tax = toCents(f.tax_amount), tot = toCents(f.total);
  const upper = parseUpper(f.total_in_words);
  const items = f.items || [];
  const itemAmts = items.map(it => toCents(it.amount));
  const sumOk = amt != null && tax != null && tot != null && amt + tax === tot;
  const upperOk = upper != null && upper === tot;
  const itemsOk = items.length && itemAmts.every(v => v != null) && itemAmts.reduce((a, b) => a + b, 0) === amt;
  const ok = new Set();
  if (sumOk && (upperOk || itemsOk)) ['amount_excl_tax', 'tax_amount', 'total'].forEach(k => ok.add(k));
  if (upperOk) ok.add('total_in_words');
  for (const k of ['seller_tax_id', 'buyer_tax_id']) { const id = (f[k] || '').toUpperCase(); if (id.length === 18 && (usccValid(id) || idCardValid(id))) ok.add(k); }
  if (qr?.number && qr.number === f.invoice_number) ok.add('invoice_number');
  if (qr?.date && qr.date === f.issue_date) ok.add('issue_date');
  const anyQP = items.some(it => it.quantity || it.unit_price);
  items.forEach((it, i) => {
    const q = toNum(it.quantity), p = toNum(it.unit_price), a = toCents(it.amount), r = toRate(it.tax_rate), t = toCents(it.tax);
    // 有数量/单价的票：这一行三个数都得在，而且 数量×单价=金额
    const qOk = anyQP ? (q != null && p != null && a != null && Math.abs(Math.round(q * p * 100) - a) <= Math.max(1, Math.abs(a) * 0.0005)) : a != null;
    const tOk = (r == null && (it.tax === '***' || !it.tax)) || (a != null && r != null && t != null && Math.abs(Math.round(a * r) - t) <= 1);
    const textOk = !/\d{3,}|[A-Z]{2,}\d/.test(it.unit || '');   // 单位里混进了长串数字，说明分列出错了
    if (qOk && tOk && textOk && itemsOk && sumOk) ok.add(`items.${i}`);
  });
  f.uncertain = f.uncertain.filter(k => !ok.has(k));
  return f;
}

function validDate(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
  if (!m) return false;
  const d = new Date(+m[1], +m[2] - 1, +m[3]);
  if (d.getFullYear() !== +m[1] || d.getMonth() !== +m[2] - 1 || d.getDate() !== +m[3]) return false;
  return +m[1] >= 2000 && d.getTime() <= Date.now() + 86400000 * 2;
}

/** 汇总状态：'ok' 全对上 / 'warn' 有需要看一眼的 / 'none' 没法核对 */
export function verdict(rec) {
  const checks = rec.checks || [];
  const fails = checks.filter(c => c.ok === false).length;
  const unsure = (rec.fields?.uncertain || []).length;
  if (fails) return { level: 'warn', text: `${fails} 处对不上` };
  if (unsure) return { level: 'warn', text: `${unsure} 处看不太清` };
  if (checks.some(c => c.ok)) return { level: 'ok', text: '已核对' };
  return { level: 'none', text: '没法自动核对' };
}
