// 从文字框里找出发票字段。认字结果和 PDF 文字都先变成文字框（见 layout.js），再交给这里。
import { groupRows, sameRow, cx, cy, splitBox } from './layout.js';
import { toCents, centsToStr, parseUpper, repairTaxId, toNum, toRate } from './money.js';
import { restoreStars } from './categories.js';

/** 统一全角半角、去掉空格，便于匹配 */
export const norm = s => String(s || '')
  .replace(/\s+/g, '')
  .replace(/[（]/g, '(').replace(/[）]/g, ')')
  .replace(/[：﹕∶]/g, ':')
  .replace(/[，]/g, ',');

 /** 票面上的各种标签：往右找值时碰到它们就停 */
const LABEL_RE = /名称|识别号|信用代码|号码|代码|日期|地址|电话|开户行|账号|校验码|机器编号|开票人|收款人|复核|备注|[:]$/;
const MONEY_RE = /[¥￥YV羊]?-?\d[\d,]*\.\d{2}(?!\d)/g;
const UPPER_SET = new Set('零壹贰叁肆伍陆柒捌玖拾佰仟万亿圆元角分整正负');
const UPPER_DIGITS = /[零壹贰叁肆伍陆柒捌玖]/;

/** 找标签后面的值：先看同一个框里标签后面的文字，再看同一行右边紧挨着的框 */
function valueAfter(boxes, labelRe, valueRe, opts = {}) {
  for (const b of boxes) {
    const r = valueAfterBox(b, boxes, labelRe, valueRe, opts);
    if (r) return r;
  }
  return null;
}

/** 只找某一个标签框 b 后面的值（找不到就返回 null，不去看别的同名标签） */
function valueAfterBox(b, boxes, labelRe, valueRe, { below = false } = {}) {
  {
    const t = norm(b.text);
    const m = labelRe.exec(t);
    if (!m) return null;
    const rest = t.slice(m.index + m[0].length).replace(/^:/, '');
    const v = valueRe.exec(rest);
    if (v) return { value: v[1] ?? v[0], box: b };
    const right = boxes
      .filter(o => o !== b && sameRow(o, b, 0.35) && o.x > b.x + b.w * 0.6 && o.x - (b.x + b.w) < b.h * 12)
      .sort((p, q) => p.x - q.x);
    // 值可能被拆成几段（如校验码 "60512 38274 91036 28475"），依次拼上右边的框再试
    let joined = rest;
    for (const o of right.slice(0, 5)) {
      const ot = norm(o.text);
      if (LABEL_RE.test(ot)) break;
      joined += ot.replace(/^:/, '');
      const v2 = valueRe.exec(joined);
      if (v2) return { value: v2[1] ?? v2[0], box: o };
    }
    if (below) {
      const under = boxes
        .filter(o => o !== b && o.y > b.y + b.h * 0.5 && o.y - (b.y + b.h) < b.h * 2.5 && Math.abs(o.x - b.x) < b.w)
        .sort((p, q) => p.y - q.y);
      for (const o of under.slice(0, 1)) {
        const v3 = valueRe.exec(norm(o.text));
        if (v3) return { value: v3[1] ?? v3[0], box: o };
      }
    }
  }
  return null;
}

function moneyValues(text) {
  return (norm(text).match(MONEY_RE) || []).map(toCents).filter(v => v != null);
}

function findTitle(boxes, pageH) {
  const anchor = boxes.find(b => /发票号码|开票日期/.test(norm(b.text)));
  const limit = anchor ? Math.max(pageH * 0.4, anchor.y + anchor.h * 4) : pageH * 0.4;
  const top = anchor ? anchor.y - anchor.h * 8 : -Infinity;
  const cands = boxes.filter(b => {
    const t = norm(b.text);
    return /发票|客票|行程单/.test(t) && !/号码|代码|开票|专用章|监制|联$/.test(t) && t.length <= 30 && b.y < limit && b.y > top;
  });
  cands.sort((a, b) => b.h - a.h);
  const best = cands[0];
  if (!best) return null;
  const parts = boxes.filter(b => b === best || (sameRow(b, best, 0.5) && b.h >= best.h * 0.7 && Math.abs(b.x - best.x) < best.w * 3 && !/号码|代码|日期/.test(b.text)))
    .sort((a, b) => a.x - b.x);
  let t = norm(parts.map(b => b.text).join(''));
  if (t.includes('(') && !t.includes(')')) t += ')';
  return t ? t.replace(/[()]/g, m => (m === '(' ? '（' : '）')) : null;
}

function partyMarkers(boxes) {
  const buy = [], sell = [];
  for (const b of boxes) {
    const t = norm(b.text);
    if (/章|:/.test(t) || t.length > 6) continue;
    if (/^购(买方?)?(信息)?$/.test(t) || /^购买方/.test(t)) buy.push(b);
    else if (/^销(售方?)?(信息)?$/.test(t) || /^销售方/.test(t)) sell.push(b);
  }
  return { buy, sell };
}

function assignParty(b, markers) {
  let best = null;
  for (const [party, list] of [['buyer', markers.buy], ['seller', markers.sell]]) {
    for (const m of list) {
      if (m.x > b.x + 4) continue;
      const dx = b.x - (m.x + m.w);
      const dy = Math.max(0, Math.abs(cy(b) - cy(m)) - m.h / 2);
      const cost = dx + 3 * dy;
      if (!best || cost < best.cost) best = { party, cost };
    }
  }
  return best ? best.party : null;
}

/** 有两个值但没有标记时：同一行的左边是购买方；上下排列时上面是购买方 */
function assignByOrder(list) {
  if (list.length < 2) return list.map(() => null);
  const [a, b] = list;
  const sameLine = Math.abs(cy(a.box) - cy(b.box)) < Math.max(a.box.h, b.box.h);
  const firstIsBuyer = sameLine ? a.box.x < b.box.x : a.box.y < b.box.y;
  return list.map((it, i) => (i === 0 ? (firstIsBuyer ? 'buyer' : 'seller') : i === 1 ? (firstIsBuyer ? 'seller' : 'buyer') : null));
}

function collectLabeled(boxes, labelRe, valueRe) {
  const out = [];
  for (const b of boxes) {
    const t = norm(b.text);
    const m = labelRe.exec(t);
    if (!m) continue;
    const r = valueAfterBox(b, boxes, labelRe, valueRe);
    out.push({ box: b, value: r ? r.value : '', conf: Math.min(b.conf ?? 1, r?.box?.conf ?? 1) });
  }
  return out;
}

const HEAD_KEYS = [
  ['name', /项目名称|(货|贷|货)物或应税劳务|服务名称|^名称$/],
  ['spec', /规格型号|^型号$/],
  ['unit', /^单位$/],
  ['quantity', /^数量$/],
  ['unit_price', /^单价$/],
  ['amount', /^金额$/],
  ['tax_rate', /税率|征收率/],
  ['tax', /^税额$/],
];

function findHeader(rows) {
  let best = null;
  for (const row of rows) {
    const parts = row.boxes.flatMap(splitBox);
    // 相邻的单字框（"单" "位"）拼起来再试
    const merged = [];
    for (let i = 0; i < parts.length; i++) {
      merged.push(parts[i]);
      if (i + 1 < parts.length && norm(parts[i].text).length === 1 && norm(parts[i + 1].text).length === 1) {
        const a = parts[i], b = parts[i + 1];
        merged.push({ ...a, text: a.text + b.text, w: b.x + b.w - a.x });
      }
    }
    const anchors = {};
    for (const p of merged) {
      const t = norm(p.text);
      for (const [key, re] of HEAD_KEYS) {
        if (!anchors[key] && re.test(t)) { anchors[key] = p; break; }
      }
    }
    const n = Object.keys(anchors).length;
    if (n >= 3 && (!best || n > best.n)) best = { row, anchors, n };
  }
  return best;
}

const cleanNum = s => {
  const t = String(s || '').replace(/[¥￥Y,，\s]/g, '');
  return /^-?\d+(\.\d+)?$/.test(t) ? t : (t || '');
};
const cleanRate = s => {
  const t = norm(s).replace(/％/g, '%');
  if (/^\d+(\.\d+)?%$/.test(t)) return t;
  if (/零税率/.test(t)) return t.includes('出口') ? '出口零税率' : t.includes('普通') ? '普通零税率' : '零税率';
  if (/免税|不征税|\*{2,}/.test(t)) return t.includes('免') ? '免税' : t.includes('不征') ? '不征税' : '***';
  const m = /(\d+(?:\.\d+)?)%/.exec(t);
  return m ? m[1] + '%' : t;
};
const NUM_TOKEN = /^[¥￥YV羊]?-?\d[\d,]*(\.\d+)?$/;
/** 数字列里把形近字母换回数字：BB.49 → 88.49、2B.30 → 28.30、S → 5 */
function fixDigits(t) {
  const s = t.replace(/^[^\p{L}\p{N}¥￥*＊%％\-−]+/u, '').replace(/^−/, '-');
  if (!/\d/.test(s) && !/^[SOlIZB]$/.test(s)) return s;
  if (!/^-?[¥￥YV]?-?[\dBOoDQSlIZ.,，]+[%％]?$/.test(s)) return s;
  const head = (/^-?[¥￥YV]?-?/.exec(s) || [''])[0];
  return head + s.slice(head.length).replace(/[B]/g, '8').replace(/[OoDQ]/g, '0').replace(/S/g, '5').replace(/[lI]/g, '1').replace(/Z/g, '2').replace(/，/g, ',');
}
const RATE_TOKEN = /^\d{1,2}(\.\d+)?[%％]$|免税|不征税|零税率|^\*{2,}$/;
const STAR_TAX = /^[*＊]+$/;

function extractItems(rows, header, stopY) {
  const A = header.anchors;
  const textCols = ['name', 'spec', 'unit'].filter(k => A[k]).map(k => ({ key: k, c: cx(A[k]) })).sort((a, b) => a.c - b.c);
  const numCols = ['quantity', 'unit_price', 'amount', 'tax_rate', 'tax'].filter(k => A[k]).map(k => ({ key: k, c: cx(A[k]) })).sort((a, b) => a.c - b.c);
  // 数字区：从最后一个文字列（单位/规格）表头的右边开始；没有就从"数量"/"单价"表头左边开始
  const firstNum = A.quantity || A.unit_price || A.amount;
  let numZoneX = firstNum ? firstNum.x - firstNum.w * 0.8 : Infinity;
  if (A.unit) numZoneX = Math.min(numZoneX, A.unit.x + A.unit.w * 1.6);
  else if (A.spec) numZoneX = Math.min(numZoneX, A.spec.x + A.spec.w * 1.5);
  const nearest = (list, b) => list.reduce((best, col) => (!best || Math.abs(col.c - cx(b)) < Math.abs(best.c - cx(b)) ? col : best), null)?.key;
  const textColOf = b => {
    if (!textCols.length) return 'name';
    if (A.name && b.x <= cx(A.name)) return 'name';
    const bounds = textCols.map((col, i) => ({ key: col.key, hi: i === textCols.length - 1 ? Infinity : (col.c + textCols[i + 1].c) / 2 }));
    return (bounds.find(k => cx(b) < k.hi) || bounds[bounds.length - 1]).key;
  };

  // 第一遍：逐行分列
  const parsed = [];
  for (const row of rows) {
    if (row.y < header.row.bottom - 2 || row.y >= stopY) continue;
    const toks = row.boxes.flatMap(x => (x.text.includes(' ') ? splitBox(x) : [x])).sort((a, b) => a.x - b.x);
    const conf = Math.min(1, ...toks.map(t => t.conf ?? 1));
    const textToks = [], numToks = [];
    for (const t of toks) {
      let nt = norm(t.text);
      if (!/[\p{L}\p{N}%％*＊]/u.test(nt)) continue;           // 纯符号（← | 之类）是认字噪声
      const inNumZone = cx(t) >= numZoneX;
      if (inNumZone) nt = fixDigits(nt);
      if (inNumZone && (NUM_TOKEN.test(nt) || RATE_TOKEN.test(nt) || STAR_TAX.test(nt) || /^[\dA-Za-z.%％*]{1,3}$/.test(nt))) numToks.push({ ...t, nt });
      else textToks.push(t);
    }
    const cells = {};
    for (const t of textToks) { const k = textColOf(t); cells[k] = cells[k] ? cells[k] + ' ' + t.text : t.text; }
    // 合计行（金额前带 ¥ 且没有名称）不是明细
    if (!cells.name && numToks.length && numToks.every(t => /^[¥￥YV羊]/.test(t.nt))) continue;
    if (/合[计計]|小计|总计|共计/.test(norm(row.text)) || row.boxes.some(b => /^(合|台|含)?[计計]$/.test(norm(b.text)))) continue;
    // 数字按语义分列：税率左边依次是 数量、单价、金额；右边是税额
    const ri = numToks.findIndex(t => RATE_TOKEN.test(t.nt));
    if (ri >= 0) {
      cells.tax_rate = numToks[ri].nt;
      const before = numToks.slice(0, ri), after = numToks.slice(ri + 1);
      if (after[0]) cells.tax = after[0].nt;
      const b = [...before];
      if (b.length) cells.amount = b.pop().nt;
      if (b.length === 2) { cells.unit_price = b.pop().nt; cells.quantity = b.pop().nt; }
      else if (b.length === 1) {
        const t = b[0];
        const k = A.quantity && A.unit_price ? nearest([{ key: 'quantity', c: cx(A.quantity) }, { key: 'unit_price', c: cx(A.unit_price) }], t)
          : (/\.\d{3,}/.test(t.nt) ? 'unit_price' : 'quantity');
        cells[k] = t.nt;
      } else if (b.length > 2) { cells.unit_price = b.pop().nt; cells.quantity = b.pop().nt; }
    } else {
      for (const t of numToks) { const k = nearest(numCols, t) || 'amount'; if (!cells[k]) cells[k] = t.nt; }
    }
    const hasNumbers = ['amount', 'quantity', 'unit_price', 'tax'].some(k => cells[k] && /\d/.test(cells[k]));
    const onlyName = !!cells.name && !hasNumbers && !cells.spec && !cells.unit && !cells.tax_rate;
    if (!hasNumbers && !cells.name) continue;
    parsed.push({ row, cells, conf, hasNumbers, onlyName, cy: (row.y + row.bottom) / 2 });
  }
  // 第二遍：有数字的行是一条明细；只有名称的行（名称太长折行）并到最近的那条明细上——
  // 数字可能印在名称第一行，也可能印在两行名称中间
  const itemRows = parsed.filter(p => !p.onlyName);
  const items = itemRows.map(p => ({
    name: '', spec: (p.cells.spec || '').trim(), unit: (p.cells.unit || '').trim(),
    quantity: cleanNum(p.cells.quantity), unit_price: cleanNum(p.cells.unit_price), amount: cleanNum(p.cells.amount),
    tax_rate: p.cells.tax_rate ? cleanRate(p.cells.tax_rate) : '',
    tax: p.cells.tax ? (STAR_TAX.test(norm(p.cells.tax)) ? '***' : cleanNum(p.cells.tax)) : '',
    _conf: p.conf, _parts: p.cells.name ? [{ y: p.cy, t: p.cells.name }] : [],
  }));
  for (const p of parsed.filter(q => q.onlyName)) {
    let best = -1, dist = Infinity;
    itemRows.forEach((q, i) => { const d = Math.abs(q.cy - p.cy); if (d < dist) { dist = d; best = i; } });
    const rowH = Math.max(p.row.h || 10, 6);
    if (best >= 0 && dist < rowH * 2.6) items[best]._parts.push({ y: p.cy, t: p.cells.name });
    else if (!itemRows.length) items.push({ name: '', spec: '', unit: '', quantity: '', unit_price: '', amount: '', tax_rate: '', tax: '', _conf: p.conf, _parts: [{ y: p.cy, t: p.cells.name }] });
  }
  for (const it of items) {
    it.name = it._parts.sort((a, b) => a.y - b.y).map(x => x.t.replace(/\s+/g, '')).join('')
      .replace(/\((?=[\u4e00-\u9fa5])/g, '（').replace(/(?<=[\u4e00-\u9fa5])\)/g, '）');
    delete it._parts;
    // 免税/不征税的行，税额那格印的是很小的 *，认字常漏掉
    if (!it.tax && /免税|不征税|零税率/.test(it.tax_rate)) it.tax = '***';
  }
  for (const it of items) it.name = restoreStars(it.name);
  // 兜底：如果某一行的金额正好等于其他行之和，又没有名称，那是合计行
  if (items.length >= 3) {
    const vals = items.map(it => toCents(it.amount));
    const total = vals.reduce((a, v) => a + (v || 0), 0);
    const idx = items.findIndex((it, i) => !it.name && vals[i] != null && vals[i] * 2 === total);
    if (idx >= 0) items.splice(idx, 1);
  }
  return items;
}

const STATION = /^[一-龥]{1,10}站$/;
const SEAT = /(商务座|特等座|优选一等座|一等座|二等座|高级软卧|一等卧|二等卧|动卧|软卧|硬卧|软座|硬座|无座)/;

/** 火车票：出发站 → 到达站、车次、开车时间、座位，例如 "北京南→上海虹桥 G101 2025-09-01 08:00 二等座" */
function findTrip(boxes, rows) {
  const T = boxes.map(b => ({ b, t: norm(b.text) }));
  const st = T.filter(x => STATION.test(x.t) && !/(加油|服务|收费)站$/.test(x.t));
  let best = null;
  for (const a of st) {
    for (const c of st) {
      if (a === c || c.b.x <= a.b.x + a.b.w || !sameRow(a.b, c.b, 0.4)) continue;
      const score = a.b.h + c.b.h - Math.abs(cy(a.b) - cy(c.b));
      if (!best || score > best.score) best = { from: a, to: c, score };
    }
  }
  let from = null, to = null, train = null;
  if (best) {
    from = best.from.t.slice(0, -1);
    to = best.to.t.slice(0, -1);
    const h = Math.max(best.from.b.h, best.to.b.h);
    const left = best.from.b.x + best.from.b.w, right = best.to.b.x;
    const tr = T.find(x => /^([GDCZTKSYL]\d{1,4}|\d{4})$/.test(x.t) && cx(x.b) > left && cx(x.b) < right && Math.abs(cy(x.b) - cy(best.from.b)) < h * 2);
    if (tr) train = tr.t;
  } else {
    // 认字时整行连成了一个框："北京南站G101上海虹桥站"
    for (const row of rows) {
      const m = /([一-龥]{1,10})站([GDCZTKSYL]\d{1,4}|\d{4})([一-龥]{1,10})站/.exec(norm(row.text));
      if (m) { [, from, train, to] = m; break; }
    }
  }
  if (!from || !to) return null;
  const all = rows.map(r => norm(r.text)).join('|');
  const tm = /(\d{4})年(\d{1,2})月(\d{1,2})日\|?(\d{1,2}):(\d{2})\|?开/.exec(all);
  const when = tm ? `${tm[1]}-${tm[2].padStart(2, '0')}-${tm[3].padStart(2, '0')} ${tm[4].padStart(2, '0')}:${tm[5]}` : '';
  const seat = SEAT.exec(all)?.[1] || '';
  return [`${from}→${to}`, train, when, seat].filter(Boolean).join(' ');
}

function findRemarks(boxes, rows) {
  const marker = boxes.find(b => /^备注$|^备$/.test(norm(b.text)));
  if (!marker) {
    const inline = valueAfter(boxes, /备注/, /(.+)/);
    return inline ? inline.value : '';
  }
  const rowH = rows.length ? rows.map(r => r.h).sort((a, b) => a - b)[Math.floor(rows.length / 2)] : 16;
  const top = marker.y - rowH * 2, bottom = marker.y + marker.h + rowH * 2;
  const skip = /开票人|收款人|复核|销售方|名称|识别号|信用代码|地址|开户行|小写|大写|价税合计|^注$/;
  return boxes
    .filter(b => b !== marker && b.x > marker.x + marker.w && b.y >= top && b.y <= bottom && !skip.test(norm(b.text)) && !/^\d+$/.test(norm(b.text)))
    .sort((a, b) => a.y - b.y || a.x - b.x)
    .map(b => b.text.trim())
    .join(' ');
}

/**
 * 主函数：boxes → 发票字段
 * opts.source: 'pdf'（文字精确）或 'ocr'（认字，可能有错）
 */
export function extractFields(boxes, { pageW = 0, pageH = 0, source = 'ocr', qr = null } = {}) {
  if (!pageH) pageH = Math.max(1, ...boxes.map(b => b.y + b.h));
  if (!pageW) pageW = Math.max(1, ...boxes.map(b => b.x + b.w));
  const rows = groupRows(boxes);
  const f = {
    title: null, doc_type: null, invoice_code: null, invoice_number: null, issue_date: null, check_code: null,
    buyer_name: null, buyer_tax_id: null, seller_name: null, seller_tax_id: null,
    amount_excl_tax: null, tax_amount: null, total: null, total_in_words: null,
    items: [], remarks: '', trip: null, issuer: null,
    notes: [], uncertain: [], source,
  };
  const lowConf = (key, conf) => { if (source === 'ocr' && conf < 0.9 && !f.uncertain.includes(key)) f.uncertain.push(key); };

  f.title = findTitle(boxes, pageH);
  f.doc_type = f.title;

  let r = valueAfter(boxes, /发票号码|票据号码/, /^(\d{8,20})/);
  if (r) { f.invoice_number = r.value; lowConf('invoice_number', r.box.conf); }
  else {
    const top = boxes.filter(b => b.y < pageH * 0.3).map(b => /\d{20}/.exec(norm(b.text))).find(Boolean);
    if (top) f.invoice_number = top[0];
  }
  r = valueAfter(boxes, /发票代码/, /^(\d{10,12})/);
  if (r) { f.invoice_code = r.value; lowConf('invoice_code', r.box.conf); }

  const DATE_RE = /(\d{4})[年\-/.](\d{1,2})[月\-/.](\d{1,2})/;
  r = valueAfter(boxes, /开票日期|开具日期|填开日期/, /^(\d{4}[年\-/.]\d{1,2}[月\-/.]\d{1,2})/);
  let dm = null;
  if (r) { dm = DATE_RE.exec(r.value); lowConf('issue_date', r.box.conf); }
  if (!dm) {
    for (const b of boxes) { const m = /(\d{4})[年\-/.](\d{1,2})[月\-/.](\d{1,2})日?/.exec(norm(b.text)); if (m && b.y < pageH * 0.35) { dm = m; break; } }
  }
  if (dm) f.issue_date = `${dm[1]}-${String(dm[2]).padStart(2, '0')}-${String(dm[3]).padStart(2, '0')}`;

  r = valueAfter(boxes, /校验码/, /^([\d]{20})/);
  if (r) f.check_code = r.value;

  // 购买方 / 销售方
  const markers = partyMarkers(boxes);
  const names = collectLabeled(boxes, /^(?:名称|称)(?=:)/, /^(.+)$/).filter(n => n.value && !/^(项目|货物)/.test(n.value));
  // 认字时税号里的字母偶尔被认成长得像的汉字（L→工），先换回来再取
  const ids = collectLabeled(boxes.map(b => (/识别号|信用代码/.test(b.text) ? { ...b, text: b.text.replace(/(?<=[0-9A-Z])工(?=[0-9A-Z])/g, 'L') } : b)),
    /(?:统一社会信用代码|纳税人识别号|识别号)/, /([0-9A-Z〇]{15,20})/);
  for (const list of [names, ids]) {
    const order = assignByOrder(list);
    list.forEach((it, i) => { it.party = assignParty(it.box, markers) || order[i]; });
    // 两个都被分到同一方时，用前后/左右关系再分一次
    if (list.length >= 2 && list[0].party === list[1].party) { const o = assignByOrder(list); list.forEach((it, i) => { it.party = o[i]; }); }
  }
  for (const n of names) {
    const key = n.party === 'seller' ? 'seller_name' : n.party === 'buyer' ? 'buyer_name' : null;
    if (key && !f[key]) { f[key] = n.value.replace(/^:/, ''); lowConf(key, n.conf); }
  }
  for (const it of ids) {
    const key = it.party === 'seller' ? 'seller_tax_id' : it.party === 'buyer' ? 'buyer_tax_id' : null;
    if (!key || f[key] || !it.value) continue;
    if (source === 'ocr') {
      const fix = repairTaxId(it.value);
      f[key] = fix.value;
      if (fix.status === 'fixed') f.notes.push({ field: key, text: `税号${fix.note}` });
      if (fix.status === 'bad' || (fix.value || '').length !== 18) { f.uncertain.push(key); }
      else lowConf(key, it.conf);
    } else f[key] = it.value;
  }

  // 金额
  const sumRow = rows.find(row => {
    const t = norm(row.text);
    if (/价税|大写|小写|统计|会计/.test(t)) return false;
    return /合[计計]/.test(t) || row.boxes.some(b => /^(合|台|含)?[计計]$/.test(norm(b.text)));
  });
  if (sumRow) {
    const labelX = Math.max(...sumRow.boxes.filter(b => /合|计|計|台/.test(norm(b.text))).map(b => b.x + b.w));
    const money = sumRow.boxes.filter(b => b.x >= labelX - 2).flatMap(b => moneyValues(b.text).map(v => ({ v, b })));
    if (money[0]) { f.amount_excl_tax = centsToStr(money[0].v); lowConf('amount_excl_tax', money[0].b.conf); }
    if (money[1]) { f.tax_amount = centsToStr(money[1].v); lowConf('tax_amount', money[1].b.conf); }
    else if (money[0] && /\*{2,}/.test(sumRow.text)) f.tax_amount = '0.00';
  }
  r = valueAfter(boxes, /小写\)?/, /(-?[¥￥Y]?-?\d[\d,]*\.\d{2})/);
  if (r) { f.total = centsToStr(toCents(r.value)); lowConf('total', r.box.conf); }
  if (!r) {
    // 铁路电子客票："票价:￥xx.xx"；机票行程单："合计 CNY xxx.xx"（有的是表头在上、金额在下）
    const ticket = /客票|行程单/.test(f.title || '') || boxes.some(b => /票价|旅客|乘车|航班|行程单/.test(norm(b.text)));
    if (ticket) {
      // 机票行程单先找"合计"（含燃油附加费、民航发展基金），火车票只有"票价"
      const re = /^(?:CNY|¥|￥|Y)?(-?\d[\d,]*\.\d{2})/;
      const t = valueAfter(boxes, /^合计/, re, { below: true }) || valueAfter(boxes, /票价/, re, { below: true });
      if (t) { f.total = centsToStr(toCents(t.value)); lowConf('total', t.box.conf); }
    }
  }

  {
    const label = boxes.find(b => /价税合计|大写/.test(norm(b.text)));
    const cands = [];
    for (const b of boxes) {
      if (/名称|公司|店|厂|中心/.test(norm(b.text)) && !/[⊗ⓧⓍ⨂]/.test(b.text)) continue;
      const runs = norm(b.text).replace(/元/g, '圆').match(new RegExp(`[${[...UPPER_SET].join('')}]{2,}`, 'g')) || [];
      const run = runs.sort((a, b2) => b2.length - a.length)[0];
      if (!run || !/[圆角分]/.test(run) || !UPPER_DIGITS.test(run) || parseUpper(run) == null) continue;
      const near = (label && sameRow(b, label, 0.3)) || b === label || /[⊗ⓧⓍ⨂]/.test(b.text);
      // 红字发票写成"（负数）壹佰…"：把负号带上
      const neg = !run.startsWith('负') && /负/.test(norm(b.text).split(run)[0] || '');
      cands.push({ b, run: neg ? '负' + run : run, score: (near ? 10 : 0) + run.length });
    }
    cands.sort((a, b2) => b2.score - a.score);
    if (cands[0]) { f.total_in_words = cands[0].run; lowConf('total_in_words', cands[0].b.conf ?? 1); }
  }

  // 明细
  const header = findHeader(rows);
  if (header) {
    const stopY = sumRow ? sumRow.y - 1 : (rows.find(rw => rw.y > header.row.y && /价税合计|大写|小写/.test(norm(rw.text)))?.y ?? Infinity);
    f.items = extractItems(rows, header, stopY);
    for (const [i, it] of f.items.entries()) { if (source === 'ocr' && it._conf < 0.9) f.uncertain.push(`items.${i}`); delete it._conf; }
  }

  f.remarks = findRemarks(boxes, rows);
  if (/铁路|客票/.test(f.title || '') || boxes.some(b => /票价|乘车/.test(norm(b.text)))) f.trip = findTrip(boxes, rows);
  r = valueAfter(boxes, /开票人/, /^([一-龥A-Za-z·]{1,10})/);
  if (r) f.issuer = r.value;

  reconcile(f, qr);
  return f;
}

/** 用几个来源互相印证，自动更正明显的认字错误 */
export function reconcile(f, qr = null) {
  const items = f.items || [];
  const sum = key => {
    const vals = items.map(it => toCents(it[key]));
    return vals.length && vals.every(v => v != null) ? vals.reduce((a, b) => a + b, 0) : null;
  };
  const note = (field, text) => f.notes.push({ field, text });
  let amount = toCents(f.amount_excl_tax), tax = toCents(f.tax_amount), total = toCents(f.total);
  fixItems(f, items, amount, tax, total, note);
  const upper = parseUpper(f.total_in_words);
  const itemsAmount = sum('amount');
  const itemsTax = items.some(it => it.tax === '***') ? null : sum('tax');

  if (amount == null && itemsAmount != null) { amount = itemsAmount; note('amount_excl_tax', '合计金额没认出来，按明细加总补上'); }
  if (tax == null && itemsTax != null) { tax = itemsTax; note('tax_amount', '合计税额没认出来，按明细加总补上'); }
  // 价税合计：小写、大写、金额+税额 三方投票
  const sumAT = amount != null && tax != null ? amount + tax : null;
  if (total != null && upper != null && total !== upper) {
    if (sumAT === upper) { note('total', `小写金额认成了 ${centsToStr(total)}，大写金额和"金额+税额"都是 ${centsToStr(upper)}，已更正`); total = upper; }
  } else if (total == null && upper != null) { total = upper; note('total', '小写金额没认出来，按大写金额补上'); }
  else if (total == null && sumAT != null) { total = sumAT; note('total', '价税合计没认出来，按金额+税额算出'); }
  // 金额 / 税额 和明细、价税合计互相印证
  if (total != null && amount != null && tax != null && amount + tax !== total) {
    if (itemsAmount != null && itemsAmount + tax === total && itemsAmount !== amount) { note('amount_excl_tax', `合计金额认成了 ${centsToStr(amount)}，按明细和价税合计更正为 ${centsToStr(itemsAmount)}`); amount = itemsAmount; }
    else if (itemsTax != null && amount + itemsTax === total && itemsTax !== tax) { note('tax_amount', `合计税额认成了 ${centsToStr(tax)}，按明细和价税合计更正为 ${centsToStr(itemsTax)}`); tax = itemsTax; }
  }
  if (qr) applyQr(f, qr, { amount, tax, total }, v => { amount = v; }, v => { total = v; });
  f.amount_excl_tax = centsToStr(amount);
  f.tax_amount = centsToStr(tax);
  f.total = centsToStr(total);
  return f;
}

/**
 * 明细行内部互相印证：数量×单价=金额、金额×税率=税额。
 * 只有改完以后能和合计数对上时才改，避免越改越错。
 */
function fixItems(f, items, amount, tax, total, note) {
  if (!items.length) return;
  // 数量：认成了字母（如 5→S），或者和 金额÷单价 对不上。
  // 只有各行金额加起来正好等于合计金额（说明金额可信）时，才按 金额÷单价 改数量；
  // 否则可能是金额认错了，交给下面按 数量×单价 改金额。
  const amountsNow = items.map(it => toCents(it.amount));
  const amountTarget0 = amount ?? (total != null && tax != null ? total - tax : null);
  const amountsTrusted = amountTarget0 != null && amountsNow.every(v => v != null) && amountsNow.reduce((a, b) => a + b, 0) === amountTarget0;
  items.forEach((it, i) => {
    const q = toNum(it.quantity), p = toNum(it.unit_price), a = toCents(it.amount);
    if (!p || a == null) return;
    const off = q != null && Math.abs(Math.round(q * p * 100) - a) > Math.max(1, Math.abs(a) * 0.0005);
    // 有单价却没数量（认漏了），或数量认成了字母：直接算；数量是数字但对不上：只在金额可信时才改
    if (q != null && !(off && amountsTrusted)) return;
    const qq = a / 100 / p;
    if (qq > 0 && Math.abs(qq - Math.round(qq)) < 0.002) {
      note(`items.${i}.quantity`, it.quantity ? `第 ${i + 1} 行数量认成了"${it.quantity}"，按金额÷单价更正为 ${Math.round(qq)}` : `第 ${i + 1} 行数量没认出来，按金额÷单价补上 ${Math.round(qq)}`);
      it.quantity = String(Math.round(qq));
    }
  });
  const taxTarget = tax ?? (total != null && amount != null ? total - amount : null);
  const amountTarget = amount ?? (total != null && tax != null ? total - tax : null);
  // 税额：按 金额×税率 推算，改完后各行税额之和要等于合计税额
  const expTax = items.map(it => {
    const a = toCents(it.amount), r = toRate(it.tax_rate);
    return a != null && r != null ? Math.round(a * r) : null;
  });
  const curTax = items.map(it => (it.tax === '***' ? 0 : toCents(it.tax)));
  if (taxTarget != null && expTax.every((v, i) => v != null || curTax[i] != null)) {
    const fixed = curTax.map((t, i) => (t == null || (expTax[i] != null && Math.abs(expTax[i] - t) > 1) ? expTax[i] : t));
    const changed = fixed.some((v, i) => v !== curTax[i]);
    if (changed && fixed.every(v => v != null) && fixed.reduce((x, y) => x + y, 0) === taxTarget) {
      fixed.forEach((v, i) => {
        if (v !== curTax[i]) {
          if (items[i].tax) note(`items.${i}.tax`, `第 ${i + 1} 行税额认成了 ${items[i].tax}，按金额×税率更正为 ${centsToStr(v)}`);
          items[i].tax = centsToStr(v);
        }
      });
    }
  }
  // 金额：按 数量×单价 推算，改完后各行金额之和要等于合计金额
  const curAmt = items.map(it => toCents(it.amount));
  const expAmt = items.map(it => { const q = toNum(it.quantity), p = toNum(it.unit_price); return q != null && p != null ? Math.round(q * p * 100) : null; });
  if (amountTarget != null) {
    const fixed = curAmt.map((a, i) => (a == null || (expAmt[i] != null && Math.abs(expAmt[i] - a) > Math.max(1, Math.abs(a) * 0.0005)) ? expAmt[i] : a));
    const changed = fixed.some((v, i) => v !== curAmt[i]);
    if (changed && fixed.every(v => v != null) && fixed.reduce((x, y) => x + y, 0) === amountTarget) {
      fixed.forEach((v, i) => {
        if (v !== curAmt[i]) {
          if (items[i].amount) note(`items.${i}.amount`, `第 ${i + 1} 行金额认成了 ${items[i].amount}，按数量×单价更正为 ${centsToStr(v)}`);
          items[i].amount = centsToStr(v);
        }
      });
    }
  }
}

/** 二维码里的号码、日期、金额是准的：和认字结果不一致时以二维码为准 */
function applyQr(f, qr, { tax, total }, setAmount, setTotal) {
  const note = (field, text) => f.notes.push({ field, text });
  if (qr.number && qr.number !== f.invoice_number) {
    if (f.invoice_number) note('invoice_number', `发票号码认成了 ${f.invoice_number}，按二维码更正`);
    f.invoice_number = qr.number;
  }
  if (qr.code && !f.invoice_code) f.invoice_code = qr.code;
  if (qr.code && f.invoice_code && qr.code !== f.invoice_code) { note('invoice_code', `发票代码认成了 ${f.invoice_code}，按二维码更正`); f.invoice_code = qr.code; }
  if (qr.date && qr.date !== f.issue_date) {
    if (f.issue_date) note('issue_date', `开票日期认成了 ${f.issue_date}，按二维码更正`);
    f.issue_date = qr.date;
  }
  if (qr.checkCode && !f.check_code) f.check_code = qr.checkCode;
  // 二维码金额：数电票是价税合计，老版发票是不含税金额。只在能和其他数字对上时才拿来更正
  const qa = toCents(qr.amount);
  if (qa != null) {
    const cur = toCents(f.amount_excl_tax);
    const kind = qr.amountKind || 'unknown';
    if (cur === qa || total === qa) { /* 一致 */ }
    else if (kind !== 'excl_tax' && (total == null || (cur != null && tax != null && cur + tax === qa))) {
      if (total != null) note('total', `价税合计认成了 ${centsToStr(total)}，按二维码更正为 ${centsToStr(qa)}`);
      else note('total', '价税合计没认出来，按二维码补上');
      setTotal(qa);
    } else if (kind !== 'total' && tax != null && total != null && qa + tax === total) {
      if (cur != null) note('amount_excl_tax', `合计金额认成了 ${f.amount_excl_tax}，按二维码更正`);
      setAmount(qa);
    } else if (kind === 'excl_tax' && cur == null) {
      setAmount(qa);
      note('amount_excl_tax', '合计金额没认出来，按二维码补上');
    }
  }
  for (const k of ['invoice_number', 'issue_date', 'invoice_code']) f.uncertain = f.uncertain.filter(u => u !== k);
}
