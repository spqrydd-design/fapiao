// 离线缓存：打开过一次以后，没网也能用（认字模型由 ocr-engine.js 自己缓存）。
// 每次发布 VERSION 都会变（scripts/pack.mjs 自动改）。新版整套缓存好以后，
// 等用户把页面全关掉、下次再打开时整体换成新版，避免新旧文件混着用。
const VERSION = '20261202-1812';
const LIBS_VERSION = 'libs-1';          // 第三方库（vendor/）换版本时手动改这个
const SHELL = `fapiao-shell-${VERSION}`;
const LIBS = `fapiao-${LIBS_VERSION}`;
const KEEP = new Set([SHELL, LIBS, 'fapiao-models-v1']);
const SHELL_FILES = [
  './', 'index.html', 'app.css', 'manifest.webmanifest', 'icons/icon.svg', 'icons/icon-192.png', 'icons/icon-180.png',
  'src/main.js', 'src/pipeline.js', 'src/layout.js', 'src/fields.js', 'src/money.js', 'src/categories.js', 'src/checks.js',
  'src/crop.js', 'src/ocr.js', 'src/ocr-worker.js', 'src/ocr-engine.js', 'src/qr.js', 'src/pdf.js', 'src/pdftext.js',
  'src/store.js', 'src/order.js', 'src/export.js', 'src/xlsx.js', 'src/docx.js', 'src/polyfills.js', 'src/pdf-worker.js', 'src/docxin.js', 'src/describe.js', 'vendor/fflate/index.js',
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(SHELL).then(c => c.addAll(SHELL_FILES.map(u => new Request(u, { cache: 'reload' })))));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k.startsWith('fapiao-') && !KEEP.has(k)).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;
  if (url.pathname.includes('/models/')) return;            // 模型文件交给页面自己的缓存
  if (url.pathname.includes('/vendor/')) {
    // 第三方库：先用缓存，没有再下载并存起来
    e.respondWith(caches.open(LIBS).then(async c => {
      // 先在所有缓存里找（fflate 这类小库在安装时已经放进了页面缓存）
      const hit = (await c.match(req)) || (await caches.match(req, { ignoreSearch: true }));
      if (hit) return hit;
      const res = await fetch(req);
      if (res.ok) c.put(req, res.clone());
      return res;
    }));
    return;
  }
  // 页面本身：用这一版缓存好的整套文件；缓存里没有的再上网取
  e.respondWith(caches.open(SHELL).then(async c => {
    const hit = await c.match(req, { ignoreSearch: true });
    if (hit) return hit;
    try { return await fetch(req); } catch (err) { return (await c.match('index.html')) || Response.error(); }
  }));
});
