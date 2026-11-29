// 从 pdf.js 的页面对象取出文字片段（y 向下的页面坐标）。浏览器和 node 通用。
const mul = (m, n) => [
  m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
  m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5],
];

export async function pageTextItems(page, scale = 1) {
  const viewport = page.getViewport({ scale });
  const content = await page.getTextContent();
  const items = [];
  for (const it of content.items) {
    if (!it.str || !it.str.trim()) continue;
    const tx = mul(viewport.transform, it.transform);
    const fontH = Math.hypot(tx[2], tx[3]) || Math.abs(it.height * scale) || 10;
    const w = Math.abs(it.width * scale) || fontH * it.str.length * 0.6;
    // 竖排文字（字的方向旋转 90°）：tx[0] 接近 0
    const vertical = Math.abs(tx[0]) < Math.abs(tx[1]);
    if (vertical) items.push({ str: it.str, x: tx[4] - fontH, y: tx[5], w: fontH, h: w, vertical: true });
    else items.push({ str: it.str, x: tx[4], y: tx[5] - fontH, w, h: fontH });
  }
  return { items, width: viewport.width, height: viewport.height };
}
