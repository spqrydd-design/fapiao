// 金额、大写金额、税号校验 —— 纯函数，浏览器和 node 都能用。

/** 把 "¥1,234.50"、"Y285.15"、"-12.3" 之类转成整数"分"；认不出返回 null */
export function toCents(v) {
  if (v == null) return null;
  let s = String(v).trim();
  if (!s) return null;
  s = s.replace(/^[VvYy羊半](?=-?\d)/, '').replace(/[¥￥$€£]|CNY|RMB|元/g, '').replace(/[,，\s]/g, '').replace(/[−–—]/g, '-');
  let neg = false;
  if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
  if (s.startsWith('-')) { neg = !neg; s = s.slice(1); }
  if (s.startsWith('+')) s = s.slice(1);
  if (!/^(\d+(\.\d*)?|\.\d+)$/.test(s)) return null;
  const [ip, fp = ''] = s.split('.');
  let c = parseInt(ip || '0', 10) * 100 + parseInt((fp + '00').slice(0, 2), 10);
  if (fp.length > 2 && Number(fp[2]) >= 5) c += 1;
  return neg ? -c : c;
}

/** 分 → "1234.50"（不带千位分隔） */
export function centsToStr(c) {
  if (c == null) return null;
  const neg = c < 0, a = Math.abs(c);
  return (neg ? '-' : '') + Math.floor(a / 100) + '.' + String(a % 100).padStart(2, '0');
}

/** 分 → "1,234.50"（显示用） */
export function fmtMoney(c) {
  if (c == null) return '—';
  const neg = c < 0, a = Math.abs(c);
  return (neg ? '-' : '') + Math.floor(a / 100).toLocaleString('en-US') + '.' + String(a % 100).padStart(2, '0');
}

/** 一般数字（数量、单价、税率）→ Number；认不出返回 null */
export function toNum(v) {
  if (v == null) return null;
  const s = String(v).replace(/[¥￥Y,，\s]/g, '').replace(/[−–—]/g, '-');
  if (!/^-?(\d+(\.\d*)?|\.\d+)$/.test(s)) return null;
  return parseFloat(s);
}

/** "13%" → 0.13；"免税"/"不征税"/"***" → null */
export function toRate(v) {
  if (v == null) return null;
  const m = /(-?\d+(?:\.\d+)?)\s*%/.exec(String(v));
  return m ? parseFloat(m[1]) / 100 : null;
}

const CN_DIG = { 零: 0, 〇: 0, 壹: 1, 一: 1, 贰: 2, 貳: 2, 二: 2, 两: 2, 叁: 3, 參: 3, 三: 3, 肆: 4, 四: 4, 伍: 5, 五: 5, 陆: 6, 陸: 6, 六: 6, 柒: 7, 七: 7, 捌: 8, 八: 8, 玖: 9, 九: 9 };
const CN_UNIT = { 拾: 10, 十: 10, 佰: 100, 百: 100, 仟: 1000, 千: 1000 };
export const UPPER_CHARS = '零壹贰叁肆伍陆柒捌玖拾佰仟万亿圆元角分整正负';

function parseIntCN(str) {
  if (!str) return 0;
  let total = 0, section = 0, num = 0, any = false;
  for (const ch of str) {
    if (ch in CN_DIG) { num = CN_DIG[ch]; any = true; }
    else if (ch in CN_UNIT) { let n = num; if (n === 0 && (ch === '拾' || ch === '十')) n = 1; section += n * CN_UNIT[ch]; num = 0; any = true; }
    else if (ch === '万' || ch === '萬') { section += num; total += section * 1e4; section = 0; num = 0; any = true; }
    else if (ch === '亿' || ch === '億') { section += num; total = (total + section) * 1e8; section = 0; num = 0; any = true; }
    else return null;
  }
  return any ? total + section + num : null;
}

/** 大写金额（"壹佰零肆圆伍角整"）→ 分；读不懂返回 null */
export function parseUpper(raw) {
  if (!raw) return null;
  let s = String(raw).replace(/[\s⊗ⓧⓍ⨂×Xx:：()（）]/g, '').replace(/人民币|大写|价税合计/g, '');
  s = s.replace(/小写.*$/, '');
  let sign = 1;
  if (s.startsWith('负')) { sign = -1; s = s.slice(1).replace(/^数/, ''); }
  s = s.replace(/元/g, '圆').replace(/[正整]/g, '');
  if (!s) return null;
  let intPart = s, frac = '';
  const yi = s.indexOf('圆');
  if (yi >= 0) { intPart = s.slice(0, yi); frac = s.slice(yi + 1); }
  else if (/[角分]/.test(s)) { intPart = ''; frac = s; }
  const iv = parseIntCN(intPart);
  if (iv == null) return null;
  let jiao = 0, fen = 0, pend = null;
  for (const ch of frac) {
    if (ch in CN_DIG) pend = CN_DIG[ch];
    else if (ch === '角') { if (pend == null) return null; jiao = pend; pend = null; }
    else if (ch === '分') { if (pend == null) return null; fen = pend; pend = null; }
    else return null;
  }
  if (pend) return null;
  return sign * (iv * 100 + jiao * 10 + fen);
}

/** 分 → 规范大写（壹佰零肆圆伍角整），用于展示"应该是什么" */
export function toUpper(c) {
  if (c == null) return null;
  const D = '零壹贰叁肆伍陆柒捌玖';
  const neg = c < 0; c = Math.abs(c);
  const yuan = Math.floor(c / 100), jiao = Math.floor(c / 10) % 10, fen = c % 10;
  const sec = n => { // 0..9999
    const u = ['', '拾', '佰', '仟']; let out = '', zero = false;
    for (let i = 3; i >= 0; i--) {
      const d = Math.floor(n / 10 ** i) % 10;
      if (d === 0) { if (out) zero = true; continue; }
      if (zero) { out += '零'; zero = false; }
      out += D[d] + u[i];
    }
    return out;
  };
  let s = '';
  if (yuan > 0) {
    const yi = Math.floor(yuan / 1e8), wan = Math.floor(yuan / 1e4) % 1e4, ge = yuan % 1e4;
    if (yi) s += sec(yi) + '亿';
    if (wan) s += (yi && wan < 1000 ? '零' : '') + sec(wan) + '万';
    else if (yi && ge) s += '零';
    if (ge) s += ((yi || wan) && ge < 1000 && !s.endsWith('零') ? '零' : '') + sec(ge);
    s += '圆';
  }
  if (jiao === 0 && fen === 0) s += '整';
  else {
    if (jiao) s += D[jiao] + '角'; else if (yuan > 0) s += '零';
    if (fen) s += D[fen] + '分'; else s += '整';
  }
  if (!s || s === '整') s = '零圆整';
  return (neg ? '负' : '') + s;
}

// ---- 统一社会信用代码（18 位）校验 ----
export const USCC_CHARS = '0123456789ABCDEFGHJKLMNPQRTUWXY';
const UW = [1, 3, 9, 27, 19, 26, 16, 17, 20, 29, 25, 13, 8, 24, 10, 30, 28];
export function usccValid(id) {
  if (!/^[0-9A-HJ-NP-RTUWXY]{18}$/.test(id)) return false;
  let s = 0;
  for (let i = 0; i < 17; i++) s += USCC_CHARS.indexOf(id[i]) * UW[i];
  return USCC_CHARS[(31 - (s % 31)) % 31] === id[17];
}
const IDW = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2], IDC = '10X98765432';
/** 18 位居民身份证号（个人作为购买方时会出现） */
export function idCardValid(id) {
  if (!/^\d{17}[\dX]$/.test(id)) return false;
  let s = 0;
  for (let i = 0; i < 17; i++) s += Number(id[i]) * IDW[i];
  return IDC[s % 11] === id[17];
}

// 认字时常见的形近字符
const CONFUSE = {
  0: 'DQOU8', 1: '7ILT', 2: 'Z', 3: '8', 4: 'A', 5: 'S6', 6: 'G58B', 7: '1T', 8: 'B360', 9: '',
  A: '4', B: '8RE', C: 'G0L', D: '0Q', E: 'FBL', F: 'EPT', G: '6C', H: 'NM', J: 'U1', K: 'XR', L: '1EC',
  M: 'NHW', N: 'MH', P: 'RF', Q: '0D', R: 'PBK', T: 'Y71F', U: '0JV', W: 'M', X: 'KY', Y: 'XTV',
};
const TO_DIGIT = { O: '0', D: '0', Q: '0', U: '0', I: '1', L: '1', T: '1', Z: '2', S: '5', G: '6', B: '8' };

/**
 * 认字结果里的税号：先做无歧义的清理（O→0、I→1 等不可能出现的字母），
 * 校验不过时尝试只改一个形近字符让校验位对上。只有唯一解时才改。
 * 返回 {value, status: 'ok'|'fixed'|'bad'|'other', note}
 */
// 特别容易认混的字符对（双向），用来给候选改法排序
const STRONG = new Set(['0Q', '0O', '0D', '1I', '1L', '8B', '5S', '2Z', 'EF', 'UV', '6G', '0U', '1T', '7T', 'KX', 'PR', 'MN', 'CG']
  .flatMap(p => [p, p[1] + p[0]]));

export function repairTaxId(raw) {
  if (!raw) return { value: raw, status: 'other' };
  const orig = String(raw).toUpperCase().replace(/[\s\-—_·.]/g, '');
  if (orig.length !== 18) return { value: orig, status: /^[0-9A-Z]{15,20}$/.test(orig) ? 'other' : 'bad' };
  // 信用代码里不可能出现的字符、以及第 3–8 位（行政区划码，只能是数字）里的字母，都记为"可疑位"
  const odd = new Set();
  const chars = orig.split('').map((ch, i) => {
    if (ch === '〇') { odd.add(i); return '0'; }
    if (i >= 2 && i <= 7 && TO_DIGIT[ch]) { odd.add(i); return TO_DIGIT[ch]; }
    if ('OIZSV'.includes(ch)) { odd.add(i); return { O: '0', I: '1', Z: '2', S: '5', V: 'U' }[ch]; }
    return ch;
  });
  const v = chars.join('');
  if (usccValid(v) || idCardValid(v)) return { value: v, status: v === orig ? 'ok' : 'fixed', note: v === orig ? '' : `原来认成 ${orig}` };
  // 只改一个字让校验位对上；按"可疑位优先、常见认混优先"打分，最高分唯一时才采用
  const cands = [];
  for (let i = 0; i < 18; i++) {
    const alts = new Set([...(CONFUSE[v[i]] || '')]);
    if (orig[i] === '〇') ['Q', 'D', 'O'].forEach(a => alts.add(a));
    for (const alt of alts) {
      if (alt === 'O' || alt === 'I' || alt === 'S' || alt === 'Z' || alt === 'V') continue;
      const cand = v.slice(0, i) + alt + v.slice(i + 1);
      if (!usccValid(cand)) continue;
      let score = 1;
      if (STRONG.has(v[i] + alt) || (orig[i] === '〇' && 'QDO'.includes(alt))) score += 2;
      if (odd.has(i)) score += 3;
      cands.push({ cand, score });
    }
  }
  cands.sort((a, b) => b.score - a.score);
  if (cands.length && (cands.length === 1 || cands[0].score > cands[1].score)) {
    return { value: cands[0].cand, status: 'fixed', note: `原来认成 ${orig}，按校验位改了 1 个字` };
  }
  return { value: v, status: 'bad', note: '校验位对不上，可能有字认错了' };
}
