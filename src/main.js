// 页面逻辑：添加文件 → 排队处理 → 显示/修改 → 导出
import { processFile, reOcr, needsBetterOcr, isPdf, isImage, isWord, isUnknownType } from './pipeline.js';
import { runChecks, verdict, pruneUncertain } from './checks.js';
import { CATEGORIES, categorize } from './categories.js';
import { toCents, fmtMoney } from './money.js';
import { modelCached } from './ocr.js';
import { exportOrder, markDuplicates, buyerOf } from './order.js';
import { describe } from './describe.js';
import * as store from './store.js';

const $ = s => document.querySelector(s);
const state = { records: [], queue: [], busy: false, filter: 'all', batchId: null, rev: 0, exported: { xlsx: -1, docx: -1 } };
const urls = new Map();            // 记录 id → 缩略图地址
const fullUrls = new Map();        // 记录 id → 大图地址（展开核对时用）
const cardEls = new Map();         // 记录 id → 卡片元素
const groupEls = new Map();        // 购买方 → 分组标题元素
const saveTimers = new Map();      // 记录 id → 延迟保存的计时器

// ---------- 小工具 ----------
function h(tag, props = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'text') el.textContent = v;
    else if (k === 'value') el.value = v;
    else if (k === 'dataset') Object.assign(el.dataset, v);
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k in el && typeof v !== 'string') el[k] = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const kid of kids.flat()) if (kid != null && kid !== false) el.append(kid instanceof Node ? kid : document.createTextNode(String(kid)));
  return el;
}
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
let toastTimer = null;
function toast(msg, ms = 2600) {
  const t = $('#toast'); t.textContent = msg; t.hidden = false;
  clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; }, ms);
}
const notices = new Map();   // key → 一条提示（同一个 key 只留最新的）
function notice(node, key = 'main') {
  if (node) notices.set(key, node); else notices.delete(key);
  const n = $('#notice');
  const items = [...notices.values()].map(x => h('p', { class: 'notice-line' }, x));
  if (items.length) items.push(h('button', { type: 'button', class: 'btn small', text: '知道了', onclick: () => { notices.clear(); notice(null); } }));
  n.replaceChildren(...items);
  n.hidden = !notices.size;
}
const isWeChat = /MicroMessenger/i.test(navigator.userAgent);
const isMobile = matchMedia('(hover: none) and (pointer: coarse)').matches;
const done = () => state.records.filter(r => r.status === 'done');
/** 要计入合计、要导出的：处理好的、且不是重复的 */
const counted = () => { const list = exportOrder(done()); markDuplicates(list); return list.filter(r => !r.duplicateOf); };
function thumbUrl(r) {
  if (urls.has(r.id)) return urls.get(r.id);
  const blob = r.image?.thumb || r.image?.blob;
  if (!blob) return '';
  const u = URL.createObjectURL(blob);
  urls.set(r.id, u);
  return u;
}
function dropUrl(id) {
  const u = urls.get(id); if (u) URL.revokeObjectURL(u); urls.delete(id);
  for (const f of fullUrls.get(id) || []) URL.revokeObjectURL(f);
  fullUrls.delete(id);
}
function fullUrlsOf(r) {
  if (!fullUrls.has(r.id)) fullUrls.set(r.id, [r.image, ...(r.extraImages || [])].filter(x => x?.blob).map(x => URL.createObjectURL(x.blob)));
  return fullUrls.get(r.id);
}
const needsLook = r => r.status !== 'done' || verdict(r).level === 'warn' || !!r.duplicateOf;

// ---------- 保存 ----------
/** 存到本机。已经删掉的、上一批的不存（避免"复活"）；没处理完/失败的连原文件一起存，刷新后还能接着处理 */
function persist(r) {
  if (!state.records.includes(r)) return;
  const { file, ...rest } = r;
  const rec = { ...rest, batchId: state.batchId };
  if (r.status !== 'done' && file) rec.file = file;
  store.put(rec);
}
function persistSoon(r) {
  clearTimeout(saveTimers.get(r.id));
  saveTimers.set(r.id, setTimeout(() => { saveTimers.delete(r.id); persist(r); }, 400));
}
function flushSaves() {
  for (const [id, t] of saveTimers) { clearTimeout(t); const r = state.records.find(x => x.id === id); if (r) persist(r); }
  saveTimers.clear();
}
/** 数据有变化：用来判断"导出以后又改过" */
function changed() {
  state.rev++;
  store.setMeta('rev', state.rev);
}
const notExported = () => ['xlsx', 'docx'].filter(k => state.exported[k] !== state.rev);

// ---------- 添加文件 ----------
function addFiles(list) {
  const files = [...(list || [])].filter(Boolean);
  if (!files.length) return;
  let skipped = 0;
  for (const f of files) {
    if (!isPdf(f) && !isImage(f) && !isWord(f) && !isUnknownType(f)) { skipped++; continue; }
    const key = `${f.name}|${f.size}|${f.lastModified}`;
    // 之前没处理成的同一个文件：换成这次新加的
    const failed = state.records.find(r => r.fileKey === key && r.status === 'error');
    if (failed) removeRecord(failed, true);
    if (f.name && state.records.some(r => r.fileKey === key)) { skipped++; continue; }
    const r = { id: uid(), fileKey: key, fileName: f.name || `粘贴的截图 ${new Date().toLocaleTimeString()}`, file: f, status: 'queued', addedAt: Date.now() + state.queue.length, v: 1 };
    state.records.push(r);
    state.queue.push(r);
    persist(r);
  }
  if (skipped) toast(`有 ${skipped} 个文件跳过了（不是图片、PDF、Word，或已经加过）`);
  changed();
  render();
  pump();
}

async function pump() {
  if (state.busy) return;
  state.busy = true;
  const total = () => state.records.filter(r => r.status === 'queued' || r.status === 'working').length;
  let n = 0;
  try {
    while (state.queue.length) {
      const r = state.queue.shift();
      if (!state.records.includes(r)) continue;
      n++;
      r.status = 'working'; r.v++;
      renderList();
      const label = () => `正在处理 ${n}/${n + total() - 1}：${r.fileName}`;
      let pos = null;          // PDF 第几页 / Word 第几张图
      showProgress(label(), null);
      try {
        const results = await processFile(r.file, {
          model: 'tiny',
          onStatus: s => {
            if (s.phase === 'download') {
              const mb = x => (x / 1e6).toFixed(1);
              showProgress(s.total ? `第一次使用，正在下载认字模型 ${mb(s.got)} / ${mb(s.total)} MB（只下载一次）`
                : `第一次使用，正在下载认字模型，已下载 ${mb(s.got)} MB（只下载一次）`, s.total ? s.got / s.total : null);
            } else if (s.phase === 'pdf') { pos = { ...s, unit: '页' }; showProgress(`${label()}（第 ${s.page}/${s.pages} 页）`, (s.page - 1) / s.pages); }
            else if (s.phase === 'word') { pos = { ...s, unit: '张图' }; showProgress(`${label()}（Word 里第 ${s.page}/${s.pages} 张图）`, (s.page - 1) / s.pages); }
            else if (s.phase === 'ocr') showProgress(`${label()}（${pos ? `第 ${pos.page}/${pos.pages} ${pos.unit}，` : ''}认字中）`, pos ? (pos.page - 0.5) / pos.pages : null);
          },
        });
        // 已经下载过高精度模型：标准模式没对上的，自动用高精度再认一次
        for (const res of results) {
          if (needsBetterOcr(res) && await modelCached('small').catch(() => false)) {
            showProgress(`${label()}（用高精度模式复核）`, null);
            try { pickBetter(res, await reOcr(res, 'small')); } catch { /* 保留原结果 */ }
          }
        }
        const idx = state.records.indexOf(r);
        if (idx < 0) continue;            // 处理中被删掉了，或者已经开始新的一批
        const made = results.map((res, i) => ({
          ...res, id: i === 0 ? r.id : uid(), fileKey: r.fileKey, fileName: r.fileName, addedAt: r.addedAt, status: 'done', v: r.v + 1,
        }));
        state.records.splice(idx, 1, ...made);
        made.forEach(persist);
        changed();
        if (results.wordSummary) wordNotice(r.fileName, results.wordSummary);
      } catch (err) {
        console.error(err);
        if (!state.records.includes(r)) continue;
        r.status = 'error'; r.error = friendly(err); r.v++;
        // 网络、内存这类问题重试可能就好了；文件格式的问题重试也没用
        r.retryable = /网络|内存|没能处理/.test(r.error);
        persist(r);                       // 原文件一起留着，可以点"重试"
      }
      render();
    }
  } finally {
    state.busy = false;
    hideProgress();
    render();
  }
}

/** 两次识别结果取更好的那个；用户手动选过的类别不动 */
/** 处理完一个 Word：说明认出几张、跳过了哪些、为什么 */
function wordNotice(fileName, sm) {
  const parts = [`「${fileName}」认出 ${sm.found} 张发票`];
  if (sm.notInvoice.length) parts.push(`第 ${sm.notInvoice.join('、')} 张图不像发票，已跳过（如果其中有发票，请把那张图单独截图上传）`);
  if (sm.failed.length) parts.push(`${sm.failed.map(f => f.label).join('、')}没处理成（${sm.failed[0].reason}），已跳过`);
  if (sm.unreadable.length) parts.push(`另有 ${sm.unreadable.length} 张图片打不开（${sm.unreadable[0].reason}），已跳过`);
  if (parts.length > 1) notice(h('span', { text: parts.join('；') + '。' }), 'word:' + fileName);
}

function pickBetter(target, cand) {
  const score = x => x.checks.filter(c => c.ok === false).length + (x.fields.uncertain || []).length;
  if (score(cand) > score(target)) return false;
  const keepCat = target.categoryManual ? target.category : null;
  const keepInfo = (target.fields?.notes || []).filter(n => n.kind === 'info');
  const keepPurpose = target.fields?.purpose;
  Object.assign(target, cand);
  if (keepCat) target.category = keepCat;
  if (keepPurpose) target.fields.purpose = keepPurpose;
  if (keepInfo.length) target.fields.notes = [...keepInfo, ...(target.fields.notes || []).filter(n => n.kind !== 'info')];
  return true;
}

function friendly(err) {
  const m = String(err?.message || err || '');
  if (/password|PasswordException/i.test(m)) return '这个 PDF 设了打开密码，读不了。请用不带密码的版本，或者截图后再上传。';
  if (/Invalid PDF|PDF structure|InvalidPDF|MissingPDF|Unexpected server response/i.test(m)) return '这个 PDF 打不开（可能已经损坏或没下载完整）。请重新下载一份，或者截图后再上传。';
  if (/[\u4e00-\u9fa5]/.test(m) && /HEIC|打不开|PDF|只支持|没找到|Word|读不了|不像发票|没有图片|截图后|OFD|空的|密码/.test(m)) return m;
  if (/下载失败|fetch|network|Failed to fetch|import/i.test(m)) return '网络不太好，认字需要的文件没下载下来。请检查网络后点「重试」。';
  if (/memory|内存|allocation/i.test(m)) return '手机内存不够，处理不了这张图。可以换一张小一点的截图再试。';
  return '这张没能处理：' + m.slice(0, 80);
}

function showProgress(text, frac) {
  $('#progress').hidden = false;
  $('#progress-text').textContent = text;
  $('#progress-bar').style.width = frac == null ? '35%' : `${Math.round(frac * 100)}%`;
}
function hideProgress() { $('#progress').hidden = true; }

// ---------- 显示 ----------
function render() {
  renderSummary();
  renderList();
  const any = state.records.length > 0;
  $('#empty').hidden = any;
  const ok = done().length > 0;
  $('#btn-xlsx').disabled = !ok;
  $('#btn-docx').disabled = !ok;
  $('#btn-new').disabled = !any;
}

function renderSummary() {
  const all = exportOrder(done());
  markDuplicates(all);
  const list = all.filter(r => !r.duplicateOf);
  $('#summary').hidden = !all.length;
  if (!all.length) return;
  const buyer = buyerOf(all);
  const groups = new Map();
  let total = 0;
  for (const r of list) {
    const b = buyer.get(r);
    const c = groups.get(b.key) || { name: b.name, n: 0, t: 0 };
    c.n++; c.t += toCents(r.fields.total) || 0; total += toCents(r.fields.total) || 0;
    groups.set(b.key, c);
  }
  $('#sum-total').textContent = fmtMoney(total);
  $('#sum-count').textContent = `共 ${list.length} 张`;
  $('#sum-cats').replaceChildren(...[...groups.values()].map(c =>
    h('li', {}, h('b', { text: c.name }), `${c.n} 张`, h('span', { class: 'num', text: '¥' + fmtMoney(c.t) }))));
  const warn = list.filter(r => verdict(r).level === 'warn').length;
  const dup = all.length - list.length;
  const parts = [];
  if (warn) parts.push(`${warn} 张需要看一眼（标黄）`);
  if (dup) parts.push(`另有 ${dup} 张和前面的发票号码重复，没算进合计，也不会导出`);
  $('#sum-attention').hidden = !parts.length;
  $('#sum-attention').textContent = parts.join('；');
  // 重复的发票号码单独列出来：号码、传了几次、算在第几张
  const dupCount = new Map();
  for (const r of all) if (r.duplicateOf) dupCount.set(r.duplicateOf, (dupCount.get(r.duplicateOf) || 1) + 1);
  $('#sum-dups').hidden = !dupCount.size;
  $('#sum-dups-list').replaceChildren(...[...dupCount.entries()].sort((a, b) => a[0] - b[0]).map(([seq, n]) =>
    h('li', {}, h('span', { class: 'mono', text: list[seq - 1]?.fields.invoice_number || '（号码没认出来）' }), ` 传了 ${n} 次，只算第 ${seq} 张`)));
}

function renderList() {
  const box = $('#list');
  const pending = state.records.filter(r => r.status !== 'done');
  const allDone = exportOrder(done());
  markDuplicates(allDone);
  const warnCount = state.records.filter(needsLook).length;
  $('#list-head').hidden = !state.records.length;
  $('#list-title').textContent = `这一批的发票 · ${state.records.length} 张`;
  $('#f-warn').textContent = warnCount ? `只看要核对的（${warnCount}）` : '只看要核对的';
  for (const [id, on] of [['#f-all', state.filter === 'all'], ['#f-warn', state.filter === 'warn']]) { $(id).classList.toggle('on', on); $(id).setAttribute('aria-pressed', String(on)); }
  const ordered = allDone;
  const seqOf = new Map(ordered.filter(r => !r.duplicateOf).map((r, i) => [r.id, i + 1]));
  const nodes = [];
  for (const r of pending) nodes.push(card(r));
  let lastKey = null;
  const buyer = buyerOf(ordered);
  const groupTotals = new Map();
  for (const r of ordered) { if (r.duplicateOf) continue; const k = buyer.get(r).key; groupTotals.set(k, (groupTotals.get(k) || 0) + (toCents(r.fields.total) || 0)); }
  const shown = state.filter === 'warn' ? ordered.filter(needsLook) : ordered;
  if (state.filter === 'warn' && !shown.length && !pending.length && ordered.length) nodes.push(h('p', { class: 'empty-filter', text: '都核对好了，没有需要看的。' }));
  for (const r of shown) {
    const seq = seqOf.get(r.id);
    const b = buyer.get(r);
    if (b.key !== lastKey) {
      lastKey = b.key;
      let g = groupEls.get(b.key);
      if (!g) { g = h('h3', { class: 'group-title' }, h('span'), h('span', { class: 'num' })); groupEls.set(b.key, g); }
      g.firstChild.textContent = b.name;
      g.lastChild.textContent = '¥' + fmtMoney(groupTotals.get(b.key) || 0);
      nodes.push(g);
    }
    const el = card(r);
    el.querySelector('.seq').textContent = seq ? `第 ${seq} 张` : '重复';
    nodes.push(el);
  }
  // 只挪动位置变了的元素：正在输入的框、展开的卡片都不受影响
  const active = document.activeElement;
  const activeId = active?.id, selA = active?.selectionStart, selB = active?.selectionEnd;
  let i = 0;
  for (const n of nodes) { const cur = box.childNodes[i]; if (cur !== n) box.insertBefore(n, cur || null); i++; }
  while (box.childNodes.length > nodes.length) box.lastChild.remove();
  if (activeId && document.activeElement !== active) {
    const el = document.getElementById(activeId);
    if (el) { el.focus({ preventScroll: true }); try { el.setSelectionRange(selA, selB); } catch { /* 不是文本框 */ } }
  }
  for (const id of [...cardEls.keys()]) if (!state.records.some(r => r.id === id)) { cardEls.delete(id); dropUrl(id); }
}

function card(r) {
  const old = cardEls.get(r.id);
  if (old && old.dataset.v === String(r.v)) { refreshHead(r, old); return old; }
  const wasOpen = old?.querySelector('details')?.open;
  const el = buildCard(r);
  if (wasOpen) { const d = el.querySelector('details'); if (d) d.open = true; }
  cardEls.set(r.id, el);
  return el;
}

function buildCard(r) {
  const el = h('article', { class: 'card', dataset: { id: r.id, v: String(r.v) } });
  if (r.status !== 'done') {
    const working = r.status === 'working', queued = r.status === 'queued';
    el.append(
      h('div', { class: 'card-main' },
        h('div', { class: 'thumb', 'aria-hidden': 'true' }),
        h('div', { class: 'facts' },
          h('div', { class: 'line1' }, h('span', { class: `pill ${r.status === 'error' ? 'bad' : 'busy'}`, text: working ? '处理中' : queued ? '排队中' : '没处理成' })),
          h('div', { class: 'seller', text: r.fileName }))),
      h('div', { class: `state ${r.status === 'error' ? 'err' : ''}` },
        working ? h('span', { class: 'spin', 'aria-hidden': 'true' }) : null,
        h('span', { text: r.status === 'error' ? r.error : working ? '正在识别…' : '等前面的处理完' }),
        r.status === 'error' && r.file && r.retryable !== false ? h('button', { type: 'button', class: 'btn small', text: '重试', onclick: () => retry(r) }) : null,
        r.status === 'error' ? h('button', { type: 'button', class: 'btn small ghost', text: '删除', onclick: () => removeRecord(r) }) : null),
    );
    return el;
  }
  const f = r.fields;
  el.append(
    h('div', { class: 'card-main' },
      h('button', { type: 'button', class: 'thumb', 'aria-label': '看原图', onclick: () => openViewer(r) }, h('img', { src: thumbUrl(r), alt: '' })),
      h('div', { class: 'facts' },
        h('div', { class: 'line1' },
          catSelect(r),
          h('span', { class: 'pill-slot' }),
          h('div', { class: 'amount num' })),
        h('div', { class: 'seller' }),
        h('div', { class: 'what', hidden: true }),
        h('div', { class: 'meta' }, h('span', { class: 'seq' }), h('span', { class: 'info' })))),
  );
  const det = h('details', { class: 'more' }, h('summary', { text: '对照原图核对、修改' }));
  det.addEventListener('toggle', () => { if (det.open && !det.dataset.built) { det.append(buildDetail(r)); det.dataset.built = '1'; } }, { once: false });
  el.append(det);
  refreshHead(r, el);
  return el;
}

function catSelect(r) {
  const opts = [...new Set([...CATEGORIES, r.category])];
  const sel = h('select', { class: 'cat', 'aria-label': '类别' }, ...opts.map(c => h('option', { value: c, text: c, selected: c === r.category })));
  sel.addEventListener('change', () => {
    r.category = sel.value; r.categoryManual = true;
    persistSoon(r); changed();
    render();
    requestAnimationFrame(() => { cardEls.get(r.id)?.scrollIntoView({ block: 'nearest' }); sel.focus({ preventScroll: true }); });
  });
  return sel;
}

function refreshHead(r, el) {
  if (r.status !== 'done') return;
  const f = r.fields;
  const v = verdict(r);
  const slot = el.querySelector('.pill-slot');
  if (slot) {
    slot.replaceChildren(h('span', { class: `pill ${v.level}`, text: v.text }));
    if (r.duplicateOf) slot.append(' ', h('span', { class: 'pill dup', text: `和第 ${r.duplicateOf} 张重复，不计入合计和导出` }));
  }
  // 改了字段后自动换了类别：下拉框也跟着变
  const sel = el.querySelector('select.cat');
  if (sel && sel.value !== r.category) {
    if (![...sel.options].some(o => o.value === r.category)) sel.append(h('option', { value: r.category, text: r.category }));
    sel.value = r.category;
  }
  const seller = el.querySelector('.seller');
  if (seller) seller.textContent = f.seller_name || f.title || r.fileName;
  const what = el.querySelector('.what');
  if (what) { const t = describe(f); what.textContent = t; what.hidden = !t; }
  const info = el.querySelector('.info');
  if (info) info.textContent = [f.issue_date, f.invoice_number].filter(Boolean).join(' · ') || '日期、号码没认出来';
  const amt = el.querySelector('.amount');
  if (amt) {
    const t = toCents(f.total);
    amt.classList.toggle('missing', t == null);
    amt.textContent = t == null ? '金额待填' : fmtMoney(t);
  }
  const ul = el.querySelector('.checks');
  if (ul) ul.replaceChildren(...checkItems(r));
}

function checkItems(r) {
  const items = (r.checks || []).map(c => h('li', { class: c.ok === true ? 'ok' : c.ok === false ? 'bad' : '', text: c.text }));
  if (!items.length) items.push(h('li', { text: '这张票据没有能自动核对的数字，请对照原图看一眼' }));
  return items;
}

const FIELD_DEFS = [
  ['title', '票据类型', 'wide'], ['issue_date', '开票日期'], ['invoice_number', '发票号码', 'mono'], ['invoice_code', '发票代码', 'mono'],
  ['seller_name', '销售方', 'wide'], ['seller_tax_id', '销售方税号', 'mono'], ['buyer_name', '购买方', 'wide'], ['buyer_tax_id', '购买方税号', 'mono'],
  ['amount_excl_tax', '金额（不含税）', 'mono'], ['tax_amount', '税额', 'mono'], ['total', '价税合计', 'mono'], ['total_in_words', '大写金额', 'wide'],
  ['check_code', '校验码', 'mono'], ['remarks', '备注', 'wide area'],
];
const ITEM_DEFS = [['name', '项目名称'], ['spec', '规格型号'], ['unit', '单位'], ['quantity', '数量', 'n'], ['unit_price', '单价', 'n'], ['amount', '金额', 'n'], ['tax_rate', '税率', 'n'], ['tax', '税额', 'n']];

function buildDetail(r) {
  const f = r.fields;
  const outer = h('div', { class: 'detail' });
  const fig = h('figure', { class: 'detail-img' },
    ...fullUrlsOf(r).map(u => h('button', { type: 'button', 'aria-label': '放大看原图', onclick: () => openViewer(r) }, h('img', { src: u, alt: '发票原图' }))),
    h('figcaption', { text: '点图片可以放大' }));
  fig.style.margin = '0';
  const wrap = h('div', { class: 'detail-body' });
  outer.append(fig, wrap);
  wrap.append(h('ul', { class: 'checks' }, ...checkItems(r)));
  const infos = (f.notes || []).filter(n => n.kind === 'info'), fixes = (f.notes || []).filter(n => n.kind !== 'info');
  if (infos.length) wrap.append(h('p', { class: 'notes' }, h('b', { text: '提示：' }), infos.map(n => n.text).join('；')));
  if (fixes.length) wrap.append(h('p', { class: 'notes' }, h('b', { text: '已自动更正：' }), fixes.map(n => n.text).join('；')));
  const grid = h('div', { class: 'fields' });
  for (const [key, label, cls = ''] of FIELD_DEFS) {
    const id = `f-${r.id}-${key}`;
    const unsure = (f.uncertain || []).includes(key);
    const input = cls.includes('area')
      ? h('textarea', { id, rows: 2, dataset: { key }, value: f[key] ?? '' })
      : h('input', { id, type: 'text', dataset: { key }, value: f[key] ?? '', autocomplete: 'off', spellcheck: 'false', inputMode: /amount|tax_amount|total$/.test(key) ? 'decimal' : undefined });
    grid.append(h('div', { class: `field ${cls} ${unsure ? 'unsure' : ''}` },
      h('label', { for: id, text: label }), input, unsure ? h('span', { class: 'tip', text: '看不太清，请对照原图' }) : null));
  }
  wrap.append(grid);
  if (f.items?.length) {
    const table = h('table', { class: 'items' },
      h('thead', {}, h('tr', {}, ...ITEM_DEFS.map(([, l]) => h('th', { text: l })))),
      h('tbody', {}, ...f.items.map((it, i) => h('tr', {}, ...ITEM_DEFS.map(([k, l, cls]) => {
        const unsure = (f.uncertain || []).includes(`items.${i}`);
        return h('td', { class: `${cls || ''} ${unsure ? 'unsure' : ''}` },
          h('input', { type: 'text', 'aria-label': `第 ${i + 1} 行${l}`, id: `f-${r.id}-items-${i}-${k}`, dataset: { key: `items.${i}.${k}` }, value: it[k] ?? '', autocomplete: 'off', spellcheck: 'false' }));
      })))));
    wrap.append(h('div', { class: 'items-wrap' }, table));
  }
  const actions = h('div', { class: 'card-actions' });
  if (r.source === 'ocr' && r.model !== 'small') {
    const upgrade = h('button', { type: 'button', class: 'btn small', text: '用高精度模式再认一次' });
    upgrade.addEventListener('click', () => upgradeOcr(r, upgrade));
    actions.append(upgrade);
  }
  actions.append(h('button', { type: 'button', class: 'btn small see-original', text: '看原图', onclick: () => openViewer(r) }));
  actions.append(h('button', { type: 'button', class: 'btn small ghost', text: '删除这张', onclick: () => removeRecord(r) }));
  wrap.append(actions);

  // 修改字段：输入时更新核对结果，离开输入框时再重新排序
  wrap.addEventListener('input', e => {
    const key = e.target?.dataset?.key;
    if (!key) return;
    const val = e.target.value.trim();
    const m = /^items\.(\d+)\.(\w+)$/.exec(key);
    if (m) f.items[+m[1]][m[2]] = val;
    else f[key] = val || null;
    f.uncertain = (f.uncertain || []).filter(u => u !== key && !(m && u === `items.${m[1]}`));
    e.target.closest('.field, td')?.classList.remove('unsure');
    e.target.closest('.field')?.querySelector('.tip')?.remove();
    pruneUncertain(f, r.qr);
    r.checks = runChecks(f, { qr: r.qr });
    if (!r.categoryManual) r.category = categorize(f);
    r.editRev = (r.editRev || 0) + 1;
    changed();
    persistSoon(r);
    refreshHead(r, cardEls.get(r.id));
    renderSummary();
  });
  // 改完离开输入框：只重新排一下顺序（日期、类别可能变了），卡片本身不重建
  wrap.addEventListener('change', () => render());
  return outer;
}

async function upgradeOcr(r, btn) {
  const cached = await modelCached('small').catch(() => false);
  if (!cached && !btn.dataset.confirmed) {
    btn.dataset.confirmed = '1';
    btn.textContent = '要下载约 31 MB（建议连 Wi-Fi），再点一次开始';
    return;
  }
  btn.disabled = true;
  btn.textContent = '正在用高精度模式识别…';
  const editRev = r.editRev || 0;
  try {
    const res = await reOcr(r, 'small', s => {
      if (s.phase === 'download') btn.textContent = s.total ? `正在下载高精度模型 ${(s.got / 1e6).toFixed(1)} / ${(s.total / 1e6).toFixed(1)} MB` : `正在下载高精度模型，已下载 ${(s.got / 1e6).toFixed(1)} MB`;
    });
    if (!state.records.includes(r)) return;
    if ((r.editRev || 0) !== editRev) {
      btn.disabled = false; btn.textContent = '用高精度模式再认一次';
      toast('识别期间你改过这张发票，已保留你的修改');
      return;
    }
    const replaced = pickBetter(r, res);
    r.model = 'small';
    r.v++;
    if (replaced) changed();
    persist(r);
    render();
    toast(replaced ? '高精度模式认得更好，已经换成新的结果' : '高精度模式的结果没有更好，保留原来的');
  } catch (e) {
    btn.disabled = false;
    btn.textContent = '用高精度模式再认一次';
    toast(friendly(e));
  }
}

function removeRecord(r, quiet = false) {
  clearTimeout(saveTimers.get(r.id)); saveTimers.delete(r.id);
  state.records = state.records.filter(x => x !== r);
  state.queue = state.queue.filter(x => x !== r);
  store.remove(r.id);
  if (quiet) return;
  changed();
  render();
  toast('已删除');
}
function retry(r) {
  r.status = 'queued'; r.error = ''; r.v++;
  state.queue.push(r);
  persist(r);
  render();
  pump();
}

function openViewer(r) {
  const body = $('#viewer-body');
  const imgs = [r.image, ...(r.extraImages || [])].filter(x => x?.blob);
  const made = imgs.map(x => URL.createObjectURL(x.blob));
  body.replaceChildren(...made.map(u => h('img', { src: u, alt: '发票原图' })));
  $('#viewer').hidden = false;
  $('#viewer').dataset.urls = JSON.stringify(made);
  $('#viewer-close').focus();
}
function closeViewer() {
  const v = $('#viewer');
  for (const u of JSON.parse(v.dataset.urls || '[]')) URL.revokeObjectURL(u);
  v.dataset.urls = '[]';
  v.hidden = true;
  $('#viewer-body').replaceChildren();
}

// ---------- 导出 ----------
const MIME = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
};
function safeName(s) { return String(s || '').replace(/[\\/:*?"<>|]/g, '_').trim() || today(); }

async function saveFile(bytes, filename, ext) {
  const blob = new Blob([bytes], { type: MIME[ext] });
  const file = typeof File === 'function' ? new File([blob], filename, { type: MIME[ext] }) : null;
  // 手机上优先弹出"分享"，可以直接发到微信、存到文件
  if (isMobile && file && navigator.canShare?.({ files: [file] })) {
    try { await navigator.share({ files: [file], title: filename }); return 'shared'; }
    catch (e) { if (e?.name === 'AbortError') return 'cancelled'; }
  }
  const a = h('a', { href: URL.createObjectURL(blob), download: filename });
  document.body.append(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 8000);
  return 'downloaded';
}

async function doExport(kind, btn) {
  const recs = counted();
  if (!recs.length) return;
  flushSaves();
  const name = safeName($('#batch-name').value);
  const old = btn.textContent;
  btn.disabled = true; btn.textContent = '正在生成…';
  try {
    const ex = await import('./export.js');
    const dups = done().filter(r => r.duplicateOf); // counted() 刚标过重复
    const bytes = kind === 'xlsx' ? ex.buildExcel(recs, { batchName: name, duplicates: dups, ordered: true }) : await ex.buildWord(recs, { ordered: true });
    const filename = kind === 'xlsx' ? `发票统计-${name}.xlsx` : `发票原件-${name}.docx`;
    const how = await saveFile(bytes, filename, kind);
    if (how === 'cancelled') return;
    if (isWeChat && how === 'downloaded') {
      // 微信不让网页下载文件，这次不算导出成功
      notice(h('span', {}, '微信里下载不了文件。请点右上角「···」，选「在浏览器打开」，再点导出。'), 'wechat');
      toast('微信里下载不了，请换到浏览器里导出', 4000);
      return;
    }
    state.exported[kind] = state.rev;
    store.setMeta('exported', { ...state.exported });
    const dup = done().length - recs.length;
    toast(`${how === 'shared' ? '已生成' : '已下载'} ${filename}${dup ? `（${dup} 张重复的没放进去）` : ''}`, 3200);
  } catch (e) {
    console.error(e);
    toast('生成文件失败：' + String(e?.message || e).slice(0, 60));
  } finally {
    btn.disabled = false; btn.textContent = old;
  }
}

function askNewBatch() {
  const n = state.records.length;
  const missing = notExported().map(k => (k === 'xlsx' ? 'Excel' : 'Word'));
  const busy = state.records.some(r => r.status === 'queued' || r.status === 'working');
  $('#confirm-text').textContent = busy
    ? `还有发票正在处理。清空后这一批的 ${n} 张都会删掉，确定吗？`
    : missing.length
      ? `这一批的 ${n} 张还没导出 ${missing.join(' 和 ')}（或者导出以后又改过）。清空后就找不回了，确定吗？`
      : `清空这一批的 ${n} 张，开始新的一批？已经导出的文件不受影响。`;
  $('#confirm').hidden = false;
  $('#confirm-no').focus();
}
function closeConfirm() { $('#confirm').hidden = true; $('#btn-new').focus(); }
async function newBatch() {
  $('#confirm').hidden = true;
  for (const t of saveTimers.values()) clearTimeout(t);
  saveTimers.clear();
  state.queue = [];
  state.records = [];
  for (const id of [...urls.keys()]) dropUrl(id);
  cardEls.clear(); groupEls.clear();
  state.batchId = uid();
  await store.setMeta('batchId', state.batchId);
  await store.clearAll();
  $('#batch-name').value = today();
  store.setMeta('batchName', $('#batch-name').value);
  state.rev = 0; state.exported = { xlsx: 0, docx: 0 };
  store.setMeta('rev', 0); store.setMeta('exported', { ...state.exported });
  render();
  toast('已清空，可以开始新的一批了');
}

// ---------- 启动 ----------
async function init() {
  const name = await store.getMeta('batchName');
  $('#batch-name').value = name || today();
  $('#batch-name').addEventListener('change', () => store.setMeta('batchName', $('#batch-name').value));
  state.batchId = (await store.getMeta('batchId')) || null;
  if (!state.batchId) { state.batchId = uid(); await store.setMeta('batchId', state.batchId); }
  state.rev = (await store.getMeta('rev')) || 0;
  state.exported = { xlsx: -1, docx: -1, ...((await store.getMeta('exported')) || {}) };
  const saved = (await store.loadAll()).filter(r => !r.batchId || r.batchId === state.batchId);
  state.records = saved.map(r => {
    const x = { ...r, v: 1 };
    if (x.status === 'queued' || x.status === 'working') {
      if (x.file) { x.status = 'queued'; state.queue.push(x); }
      else { x.status = 'error'; x.error = '页面关闭时这张还没处理完，请重新添加'; }
    }
    return x;
  });
  state.queue.sort((a, b) => a.addedAt - b.addedAt);
  render();
  if (state.queue.length) pump();
  if (!store.available) notice(h('span', {}, '这个浏览器不让网页在本机保存数据（可能是无痕模式），刷新或关闭页面后这一批会丢失，请处理完马上导出。'), 'db');

  $('#pick').addEventListener('change', e => { addFiles(e.target.files); e.target.value = ''; });
  $('#camera').addEventListener('change', e => { addFiles(e.target.files); e.target.value = ''; });
  const intake = $('#intake');
  ['dragenter', 'dragover'].forEach(t => intake.addEventListener(t, e => { e.preventDefault(); intake.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(t => intake.addEventListener(t, e => { if (t === 'dragleave' && intake.contains(e.relatedTarget)) return; intake.classList.remove('over'); }));
  window.addEventListener('dragover', e => e.preventDefault());
  window.addEventListener('drop', e => { e.preventDefault(); intake.classList.remove('over'); addFiles(e.dataTransfer?.files); });
  document.addEventListener('paste', e => {
    const files = [...(e.clipboardData?.files || [])];
    if (!files.length) return;
    e.preventDefault();
    addFiles(files.map((f, i) => (f.name && f.name !== 'image.png') ? f
      : new File([f], `粘贴的截图-${new Date().toLocaleTimeString().replace(/:/g, '')}${files.length > 1 ? '-' + (i + 1) : ''}.png`, { type: f.type || 'image/png' })));
  });
  $('#btn-xlsx').addEventListener('click', e => doExport('xlsx', e.currentTarget));
  $('#btn-docx').addEventListener('click', e => doExport('docx', e.currentTarget));
  $('#btn-new').addEventListener('click', askNewBatch);
  $('#f-all').addEventListener('click', () => { state.filter = 'all'; renderList(); });
  $('#f-warn').addEventListener('click', () => { state.filter = 'warn'; renderList(); });
  $('#confirm-yes').addEventListener('click', newBatch);
  $('#confirm-no').addEventListener('click', closeConfirm);
  $('#viewer-close').addEventListener('click', closeViewer);
  $('#viewer').addEventListener('click', e => { if (e.target.id === 'viewer') closeViewer(); });
  document.addEventListener('keydown', e => {
    if (e.key !== 'Escape') return;
    if (!$('#viewer').hidden) closeViewer();
    else if (!$('#confirm').hidden) closeConfirm();
  });
  window.addEventListener('pagehide', flushSaves);
  document.addEventListener('visibilitychange', () => { if (document.hidden) flushSaves(); });
  // 请浏览器别自动清理这一批（iPhone 上长时间不打开可能会被清掉）
  navigator.storage?.persist?.().catch(() => {});
  // 太旧的浏览器：截图和照片认不了（需要 WebAssembly SIMD）
  if (typeof WebAssembly !== 'object' || !WebAssembly.validate(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0, 1, 5, 1, 96, 0, 1, 123, 3, 2, 1, 0, 10, 10, 1, 8, 0, 65, 0, 253, 15, 253, 98, 11]))) {
    notice(h('span', {}, '这个浏览器版本太旧，截图和照片认不了（电子发票 PDF 还可以）。请更新微信或系统，或者换用手机自带的浏览器打开。'), 'simd');
  }

  if (isWeChat) notice(h('span', {}, '在微信里打开时，导出的文件可能下载不了。建议点右上角「···」选「在浏览器打开」。'), 'wechat');
  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('sw.js').then(reg => {
      const tell = () => toast('有新版本已经下载好，把页面关掉再打开就会更新', 5000);
      if (reg.waiting && navigator.serviceWorker.controller) tell();
      reg.addEventListener('updatefound', () => {
        const nw = reg.installing;
        nw?.addEventListener('statechange', () => { if (nw.state === 'installed' && navigator.serviceWorker.controller) tell(); });
      });
    }).catch(() => { /* 不影响使用 */ });
  }
}
init();
