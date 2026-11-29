// 截图自动裁边：在手机/电脑上看 PDF 时截的图，四周常有一圈灰色背景、页码条、状态栏。
// 做法：
//   1. 看最外一圈：如果大部分是白的（直接截的发票），不裁。
//   2. 取外圈的主色当"背景色"，从四周往里把和背景色相近、连在一起的地方都标成背景。
//   3. 剩下的"前景"里最大的一整块就是那张纸（纸上的字、表格线都和纸连在一起），页码条之类是零碎小块。
//   4. 这块的外框里大部分得是白色，才认定是纸；否则（比如桌上拍的照片）不裁。

const WHITE = 232;

/** 最外一圈像素里白色的比例（直接截的发票接近 1；照片、带灰边的截图很低） */
export function edgeWhiteRatio(img) {
  const { data, width: W, height: H } = img;
  let n = 0, w = 0;
  const step = Math.max(1, Math.floor(Math.max(W, H) / 400));
  const white = i => data[i] >= WHITE && data[i + 1] >= WHITE && data[i + 2] >= WHITE;
  for (let x = 0; x < W; x += step) for (const y of [0, H - 1]) { n++; if (white((y * W + x) * 4)) w++; }
  for (let y = 0; y < H; y += step) for (const x of [0, W - 1]) { n++; if (white((y * W + x) * 4)) w++; }
  return n ? w / n : 1;
}

/** imageData → {x, y, w, h} 或 null */
export function findPaperRect(img) {
  const { data, width: W, height: H } = img;
  if (W < 60 || H < 60) return null;
  const step = Math.max(1, Math.ceil(Math.max(W, H) / 500));
  const cols = Math.floor(W / step), rows = Math.floor(H / step);
  const N = cols * rows;
  const R = new Uint8Array(N), G = new Uint8Array(N), B = new Uint8Array(N);
  for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) {
    const i = ((r * step) * W + c * step) * 4, k = r * cols + c;
    R[k] = data[i]; G[k] = data[i + 1]; B[k] = data[i + 2];
  }
  const isWhite = k => R[k] >= WHITE && G[k] >= WHITE && B[k] >= WHITE;

  // 1. 外圈：几乎纯白（直接截的发票）就不裁。浅灰背景（240 左右）不算白
  const edge = [];
  for (let c = 0; c < cols; c++) edge.push(c, (rows - 1) * cols + c);
  for (let r = 1; r < rows - 1; r++) edge.push(r * cols, r * cols + cols - 1);
  const pureWhite = k => R[k] >= 250 && G[k] >= 250 && B[k] >= 250;
  if (edge.filter(pureWhite).length / edge.length > 0.5) return null;

  // 2. 背景色 = 外圈各通道的中位数；从外圈把相近的颜色连片标成背景
  const med = arr => { const s = edge.map(k => arr[k]).sort((a, b) => a - b); return s[s.length >> 1]; };
  const bgR = med(R), bgG = med(G), bgB = med(B);
  // 背景越接近白色，"相近"的范围就要越小，不然白纸也会被当成背景
  const bgMax = Math.max(bgR, bgG, bgB);
  const TOL = Math.max(3, Math.min(22, (255 - bgMax) / 2));
  const like = k => Math.abs(R[k] - bgR) <= TOL && Math.abs(G[k] - bgG) <= TOL && Math.abs(B[k] - bgB) <= TOL;
  const bg = new Uint8Array(N);
  const stack = [];
  for (const k of edge) if (like(k) && !bg[k]) { bg[k] = 1; stack.push(k); }
  while (stack.length) {
    const p = stack.pop();
    const x = p % cols;
    for (const q of [x > 0 ? p - 1 : -1, x < cols - 1 ? p + 1 : -1, p - cols, p + cols]) {
      if (q >= 0 && q < N && !bg[q] && like(q)) { bg[q] = 1; stack.push(q); }
    }
  }

  // 3. 前景里最大的连通块
  const seen = new Uint8Array(N);
  let best = null;
  for (let s = 0; s < N; s++) {
    if (bg[s] || seen[s]) continue;
    let n = 0, minX = cols, minY = rows, maxX = 0, maxY = 0;
    seen[s] = 1; stack.push(s);
    while (stack.length) {
      const p = stack.pop();
      n++;
      const x = p % cols, y = (p - x) / cols;
      if (x < minX) minX = x; if (x > maxX) maxX = x; if (y < minY) minY = y; if (y > maxY) maxY = y;
      for (const q of [x > 0 ? p - 1 : -1, x < cols - 1 ? p + 1 : -1, p - cols, p + cols]) {
        if (q >= 0 && q < N && !bg[q] && !seen[q]) { seen[q] = 1; stack.push(q); }
      }
    }
    if (!best || n > best.n) best = { n, minX, minY, maxX, maxY };
  }
  if (!best) return null;
  const bw = best.maxX - best.minX + 1, bh = best.maxY - best.minY + 1;
  if (bw * bh < N * 0.15) return null;

  // 4. 外框里白色要占大头
  let wcount = 0;
  const paperWhite = bgMax >= WHITE ? (k => R[k] > bgMax + TOL && G[k] > bgMax + TOL && B[k] > bgMax + TOL) : isWhite;
  for (let y = best.minY; y <= best.maxY; y++) for (let x = best.minX; x <= best.maxX; x++) if (paperWhite(y * cols + x)) wcount++;
  if (wcount / (bw * bh) < 0.5) return null;
  const margin = Math.min(best.minX, best.minY, cols - 1 - best.maxX, rows - 1 - best.maxY);
  if (bw * bh > N * 0.97 && margin <= 1) return null;

  const x = best.minX * step, y = best.minY * step;
  return { x, y, w: Math.min(W - x, bw * step), h: Math.min(H - y, bh * step) };
}
