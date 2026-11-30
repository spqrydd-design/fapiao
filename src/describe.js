// 一张发票"具体是什么事"：用户自己填了就用用户的，没填就按发票内容自动写一句（Excel 和列表里用）
import { toCents } from './money.js';

// 只看名称看不出是什么的项目，后面带上税收分类简称："服务费" → "服务费（信息技术服务）"
const GENERIC = /^(服务费|服务|费用|其他|其他费用|技术服务费|手续费|佣金|劳务费|代理费|材料费|货款|商品|明细|项目)$/;
const LIST_REF = /^[(（]?详见.*清单[)）]?$|^[(（]?见.*清单[)）]?$/;

function itemLabel(name) {
  const t = String(name || '').trim();
  const m = /^[*＊]([^*＊]+)[*＊]\s*(.*)$/.exec(t);
  if (!m) return t;
  const short = m[1].trim(), body = m[2].trim();
  if (!body) return short;
  return GENERIC.test(body) ? `${body}（${short}）` : body;
}

/** 按发票内容自动生成的说明（火车票：路线车次；普通发票：项目名称） */
export function autoDescribe(f) {
  if (!f) return '';
  if (f.trip) return f.trip;
  const items = [...(f.items || [])]
    .filter(it => it && it.name && !LIST_REF.test(String(it.name).trim()))
    .sort((a, b) => Math.abs(toCents(b.amount) || 0) - Math.abs(toCents(a.amount) || 0));
  const names = [];
  for (const it of items) {
    const n = itemLabel(it.name);
    if (n && !names.includes(n)) names.push(n);
  }
  if (names.length) return names.length > 3 ? `${names.slice(0, 3).join('、')} 等 ${names.length} 项` : names.join('、');
  const title = f.title || '';
  if (/铁路/.test(title)) return '火车票';
  if (/航空|机票|行程单/.test(title)) return '机票';
  if (/客票/.test(title)) return '客票';
  return '';
}

/** 导出用：用户填的"具体事项"优先 */
export function describe(f) {
  const own = String(f?.purpose || '').trim();
  return own || autoDescribe(f);
}
