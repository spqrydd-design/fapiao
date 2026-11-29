// 版面工具：把认字结果 / PDF 文字片段统一成"文字框"，摆正倾斜，按行分组。
// 文字框 box = { text, x, y, w, h, conf }，坐标 y 向下。

/** PDF 和认字结果里常混进长得一样的"部首字"（⼦⽉⽇⽤…，U+2F00 起）和兼容汉字，统一换成普通汉字 */
export function fixText(s) {
  return String(s ?? '').replace(/[\u2E80-\u2FDF\uF900-\uFAFF]/g, ch => ch.normalize('NFKC'));
}

const median = a => { if (!a.length) return 0; const s = [...a].sort((p, q) => p - q); return s[Math.floor(s.length / 2)]; };

/**
 * 认字结果（四点框）→ 文字框，并按整体倾斜角摆正。
 * lines: [{ text, mean, box: [[x,y]↖, ↗, ↘, ↙] }]
 */
export function boxesFromOcr(lines) {
  const angles = [];
  for (const l of lines) {
    const [p0, p1] = l.box;
    const dx = p1[0] - p0[0], dy = p1[1] - p0[1];
    const hgt = Math.hypot(l.box[3][0] - p0[0], l.box[3][1] - p0[1]);
    if (dx > 3 * hgt && dx > 40) angles.push(Math.atan2(dy, dx));
  }
  const angle = angles.length >= 3 ? median(angles) : 0;
  const cos = Math.cos(-angle), sin = Math.sin(-angle);
  const rot = ([x, y]) => [x * cos - y * sin, x * sin + y * cos];
  const boxes = [];
  for (const l of lines) {
    const text = fixText(l.text).trim();
    if (!text) continue;
    const pts = l.box.map(rot);
    const xs = pts.map(p => p[0]), ys = pts.map(p => p[1]);
    const x = Math.min(...xs), y = Math.min(...ys);
    boxes.push({ text, x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y, conf: l.mean ?? 1 });
  }
  normalizeOrigin(boxes);
  return { boxes, angle: angle * 180 / Math.PI };
}

/**
 * PDF 文字片段 → 文字框。pdf.js 常把一行拆成很多小片（甚至一个字一片），
 * 这里把同一基线上、挨得很近的片段拼起来；隔得远的（表格的不同列）保持分开。
 * items: [{ str, x, y, w, h }]（已换成 y 向下的页面坐标，y 是字的顶部）
 */
export function boxesFromPdfItems(items) {
  const parts = items.filter(it => it.str && it.str.trim() !== '').map(it => ({ ...it, str: fixText(it.str) }));
  parts.sort((a, b) => (a.y + a.h / 2) - (b.y + b.h / 2) || a.x - b.x);
  const rows = [];
  for (const p of parts) {
    const cy = p.y + p.h / 2;
    let row = rows.find(r => Math.abs(r.cy - cy) < Math.max(1.5, Math.min(r.h, p.h) * 0.3));
    if (!row) { row = { cy, h: p.h, items: [] }; rows.push(row); }
    row.items.push(p);
  }
  const boxes = [];
  for (const row of rows) {
    row.items.sort((a, b) => a.x - b.x);
    let cur = null;
    for (const it of row.items) {
      const charW = it.h * 0.9;
      if (cur && !it.vertical && !cur.vertical && it.x - (cur.x + cur.w) < charW * 0.5 && it.x >= cur.x + cur.w - charW * 0.5 && Math.abs(it.h - cur.h) < Math.max(cur.h, it.h) * 0.35) {
        const gap = it.x - (cur.x + cur.w);
        cur.text += (gap > charW * 0.6 && /\w$/.test(cur.text) && /^\w/.test(it.str) ? ' ' : '') + it.str;
        const right = Math.max(cur.x + cur.w, it.x + it.w);
        const top = Math.min(cur.y, it.y), bottom = Math.max(cur.y + cur.h, it.y + it.h);
        cur.w = right - cur.x; cur.y = top; cur.h = bottom - top;
      } else {
        if (cur) boxes.push(cur);
        cur = { text: it.str, x: it.x, y: it.y, w: it.w, h: it.h, conf: 1 };
      }
    }
    if (cur) boxes.push(cur);
  }
  for (const b of boxes) b.text = b.text.replace(/\s+/g, ' ').trim();
  return boxes.filter(b => b.text);
}

function normalizeOrigin(boxes) {
  if (!boxes.length) return;
  const minX = Math.min(...boxes.map(b => b.x)), minY = Math.min(...boxes.map(b => b.y));
  for (const b of boxes) { b.x -= minX; b.y -= minY; }
}

export const cx = b => b.x + b.w / 2;
export const cy = b => b.y + b.h / 2;

/** 两个框在竖直方向上是否算同一行 */
export function sameRow(a, b, k = 0.5) {
  const overlap = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
  return overlap > Math.min(a.h, b.h) * k;
}

/**
 * 按行分组（从上到下），每行内从左到右。
 * 一个框只并进"中线足够接近"的那一行（而不是碰到任何一个框就并），
 * 免得表格里上下居中的格子（比如"单位"）把折行名称的上下两行串成一行。
 */
export function groupRows(boxes) {
  const sorted = boxes.filter(b => !(b.h > b.w * 2.2 && b.text.length >= 2)).sort((a, b) => cy(a) - cy(b));
  const rows = [];
  for (const b of sorted) {
    const c = cy(b);
    let best = null, bestD = Infinity;
    for (const r of rows) {
      const d = Math.abs(r.cy - c);
      if (d <= Math.min(r.h, b.h) * 0.5 && d < bestD) { best = r; bestD = d; }
    }
    if (!best) { best = { boxes: [], cy: c, h: b.h }; rows.push(best); }
    best.boxes.push(b);
    best.cy = best.boxes.reduce((sum, x) => sum + cy(x), 0) / best.boxes.length;
    best.h = median(best.boxes.map(x => x.h));
  }
  for (const r of rows) {
    r.boxes.sort((a, b) => a.x - b.x);
    r.y = Math.min(...r.boxes.map(b => b.y));
    r.bottom = Math.max(...r.boxes.map(b => b.y + b.h));
    r.text = r.boxes.map(b => b.text).join(' ');
  }
  rows.sort((a, b) => a.cy - b.cy);
  return rows;
}

/** 一个框里如果有空格分隔的几段，按字数比例估计每段的位置（表格里相邻两列被认成一个框时用） */
export function splitBox(b) {
  const text = b.text.replace(/(\d)[,，]\s+(\d{3})(?!\d)/g, '$1,$2');
  if (text !== b.text) b = { ...b, text };
  const parts = b.text.split(/\s+/).filter(Boolean);
  if (parts.length < 2) return [b];
  const total = b.text.length;
  let pos = 0;
  const out = [];
  for (const p of parts) {
    const start = b.text.indexOf(p, pos);
    out.push({ ...b, text: p, x: b.x + b.w * (start / total), w: b.w * (p.length / total) });
    pos = start + p.length;
  }
  return out;
}

export const textOf = s => String(s || '').replace(/\s+/g, '');
