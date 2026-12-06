'use strict';
/* Docs Editor — renderer (browser build) */
const $ = (s, r) => (r || document).querySelector(s);
const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
const FC = window.StonicFontConverter;
const editor = $('#doc');
const LS_KEY = 'office-word-editor:v1';
const PAGE_SIZES = {
  a4: [794, 1123], letter: [816, 1056], legal: [816, 1344], a5: [559, 794]
};
const MARGINS = { normal: 96, narrow: 48, wide: 144 };

let currentPath = null;
let dirty = false;
let zoom = 100;
let savedRange = null;
let liveTimer = null;
let notifyTimer = null;
let krutiMode = false;
let formatPainter = null;
let citations = [];
let mergeRecipients = [];
let trackChanges = false;
let customPad = null;
let customPadLeft = null;
let customPadRight = null;
let customPadTop = null;
let customPadBottom = null;
let docPassword = '';
let tableTheme = 'doc-table-grid';
let hoverTable = null;
let spokenUtterance = null;
let pageCount = 1;
let paginateTimer = null;
let pageBgColor = '';
const PAGE_GAP = 24;

/* ---------------- helpers ---------------- */
function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}
function textToHtml(s) {
  const text = String(s == null ? '' : s).replace(/\r\n/g, '\n');
  if (!text) return '';
  return text.split('\n').map((line) => '<p>' + (line ? escapeHtml(line) : '<br>') + '</p>').join('');
}
function offsetWithin(el, root) {
  let y = 0;
  let n = el;
  while (n && n !== root) {
    y += n.offsetTop || 0;
    n = n.offsetParent;
  }
  return y;
}
function currentPageNumber() {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount || !editor.contains(sel.anchorNode)) return 1;
  const node = sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement;
  if (!node) return 1;
  const m = rulerPageMetrics();
  const y = offsetWithin(node, editor);
  const page = Math.floor((y - m.padTop) / (m.pageH + PAGE_GAP)) + 1;
  return Math.max(1, Math.min(pageCount || 1, page || 1));
}
function cleanHtml() {
  if (!editor.querySelector('.page-spacer')) return editor.innerHTML;
  const box = editor.cloneNode(true);
  $$('.page-spacer', box).forEach((s) => s.remove());
  return box.innerHTML;
}
function pageStackHeight(count) {
  const m = rulerPageMetrics();
  return Math.max(1, count) * m.pageH + Math.max(0, count - 1) * PAGE_GAP;
}
function normalizeRootText() {
  Array.from(editor.childNodes).forEach((n) => {
    if (n.nodeType !== 3 || !String(n.textContent || '').trim()) return;
    const p = document.createElement('p');
    n.parentNode.insertBefore(p, n);
    p.appendChild(n);
  });
}
function pageBlockNodes() {
  return Array.from(editor.childNodes).filter((n) => {
    if (n.nodeType === 3) return !!String(n.textContent || '').trim();
    if (n.nodeType !== 1) return false;
    if (n.classList.contains('page-spacer') || n.classList.contains('doc-watermark')) return false;
    const cs = getComputedStyle(n);
    if (cs.display === 'none' || cs.position === 'absolute' || cs.position === 'fixed') return false;
    return true;
  });
}
function nodeBox(node) {
  if (node.nodeType === 1) {
    const cs = getComputedStyle(node);
    if (cs.display === 'none' || cs.position === 'absolute' || cs.position === 'fixed') return null;
    return {
      top: offsetWithin(node, editor),
      height: node.offsetHeight || 0,
      marginBottom: parseFloat(cs.marginBottom) || 0
    };
  }
  if (node.nodeType === 3) {
    const r = document.createRange();
    r.selectNodeContents(node);
    const rects = Array.from(r.getClientRects());
    if (!rects.length) return null;
    const er = editor.getBoundingClientRect();
    let top = Infinity, bottom = -Infinity;
    rects.forEach((rect) => { top = Math.min(top, rect.top); bottom = Math.max(bottom, rect.bottom); });
    return { top: top - er.top, height: Math.max(0, bottom - top), marginBottom: 0 };
  }
  return null;
}
function removePageSpacers() {
  $$('.page-spacer', editor).forEach((s) => s.remove());
}
function addPageSpacerBefore(node, height) {
  if (!(height > 0.5)) return null;
  const spacer = document.createElement('div');
  spacer.className = 'page-spacer';
  spacer.contentEditable = 'false';
  spacer.setAttribute('aria-hidden', 'true');
  spacer.style.height = height.toFixed(2) + 'px';
  node.parentNode.insertBefore(spacer, node);
  return spacer;
}
function addInlinePageSpacerAt(node, offset, height) {
  if (!(height > 0.5) || !node || node.nodeType !== 3) return null;
  const text = node.nodeValue || '';
  if (offset >= text.length) return null;
  let target = node;
  if (offset > 0) target = node.splitText(offset);
  const spacer = document.createElement('span');
  spacer.className = 'page-spacer page-spacer-inline';
  spacer.contentEditable = 'false';
  spacer.setAttribute('aria-hidden', 'true');
  spacer.style.height = height.toFixed(2) + 'px';
  target.parentNode.insertBefore(spacer, target);
  return spacer;
}
function splittableParagraph(el) {
  return !!(el && el.nodeType === 1 && /^(P|LI|BLOCKQUOTE)$/.test(el.tagName));
}
function findLineSplit(block, limitBottom) {
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT, {
    acceptNode(n) {
      if (!n.nodeValue || !n.nodeValue.trim()) return NodeFilter.FILTER_SKIP;
      if (n.parentElement && n.parentElement.closest('.page-spacer')) return NodeFilter.FILTER_SKIP;
      return NodeFilter.FILTER_ACCEPT;
    }
  });
  const er = editor.getBoundingClientRect();
  let node;
  while ((node = walker.nextNode())) {
    const text = node.nodeValue || '';
    for (let i = 0; i < text.length; i++) {
      const r = document.createRange();
      r.setStart(node, i);
      r.setEnd(node, Math.min(i + 1, text.length));
      const rect = r.getBoundingClientRect();
      if (!rect || rect.height <= 0) continue;
      const top = rect.top - er.top;
      const bottom = rect.bottom - er.top;
      if (bottom > limitBottom + 0.5) return { node, offset: i, lineTop: top };
    }
  }
  return null;
}
function renderPageBgs() {
  const box = $('#pageBgs');
  if (!box) return;
  const m = rulerPageMetrics();
  let html = '';
  for (let p = 0; p < pageCount; p++) {
    const top = p * (m.pageH + PAGE_GAP);
    html += '<div class="doc-page-bg" style="top:' + top + 'px;height:' + m.pageH + 'px' +
      (pageBgColor ? ';background:' + pageBgColor : '') + '"></div>';
  }
  box.innerHTML = html;
}
/* Lay out Word-style pages. Content stays in one editable surface; zero-width
   spacers push the next paragraph onto the following page at a block boundary. */
function paginate() {
  if (!editor) return;
  normalizeRootText();
  const readLike = document.body.classList.contains('read-mode') || document.body.classList.contains('web-layout');
  if (readLike) {
    removePageSpacers();
    editor.style.minHeight = '';
    pageCount = 1;
    renderPageBgs();
    buildRuler();
    updateStats();
    return;
  }
  const m = rulerPageMetrics();
  const contentH = Math.max(80, m.pageH - m.padTop - m.padBottom);
  removePageSpacers();
  editor.style.minHeight = m.pageH + 'px';

  const nodes = pageBlockNodes();
  let page = 1;
  let forcePage = false;
  let lastBottom = m.padTop;

  const currentMetrics = () => {
    const top = (page - 1) * (m.pageH + PAGE_GAP);
    return { top, contentTop: top + m.padTop, contentBottom: top + m.pageH - m.padBottom };
  };

  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i];
    if (!editor.contains(node)) continue;
    let metrics = currentMetrics();
    let box = nodeBox(node);
    if (!box) continue;

    if (forcePage) {
      page++;
      forcePage = false;
      metrics = currentMetrics();
      if (box.top < metrics.contentTop - 0.5) {
        addPageSpacerBefore(node, metrics.contentTop - box.top);
        box = nodeBox(node) || box;
      }
    }

    // Content may already have flowed into the margin/gap (for example after a
    // very tall block). Advance pages first, then pin it to the next text area.
    while (box.top > metrics.contentBottom + 0.5) {
      page++;
      metrics = currentMetrics();
    }
    if (box.top < metrics.contentTop - 0.5) {
      addPageSpacerBefore(node, metrics.contentTop - box.top);
      box = nodeBox(node) || box;
    }

    if (box.height > 0.5 && box.top + box.height > metrics.contentBottom + 0.5) {
      // A block that fits on one page belongs together; move it to the next page.
      if (box.height <= contentH + 0.5) {
        page++;
        metrics = currentMetrics();
        const shift = metrics.contentTop - box.top;
        if (shift > 0.5) {
          addPageSpacerBefore(node, shift);
          box = nodeBox(node) || box;
        }
      } else if (splittableParagraph(node)) {
        // A very long paragraph cannot fit on one page. Word splits it between
        // lines; use an inline page spacer at the first line crossing the
        // bottom of each page so the text continues on the next page.
        let guard = 0;
        while (box.height > 0.5 && box.top + box.height > metrics.contentBottom + 0.5 && guard++ < 60) {
          const split = findLineSplit(node, metrics.contentBottom);
          if (!split) break;
          page++;
          metrics = currentMetrics();
          const shift = metrics.contentTop - split.lineTop;
          if (shift <= 0.5) break;
          if (!addInlinePageSpacerAt(split.node, split.offset, shift)) break;
          box = nodeBox(node) || box;
        }
      }
    }

    lastBottom = Math.max(lastBottom, box.top + box.height + box.marginBottom);
    if (box.height > 0.5 && box.top + box.height > metrics.contentBottom + 0.5) {
      lastBottom = Math.max(lastBottom, box.top + box.height);
    }
    if (node.nodeType === 1 &&
        (node.classList.contains('page-break') || node.classList.contains('section-break'))) {
      forcePage = true;
    }
  }

  let pages = Math.max(page, Math.ceil((lastBottom + PAGE_GAP + m.padBottom - 0.5) / (m.pageH + PAGE_GAP)), 1);
  if (forcePage) pages = Math.max(pages, page + 1);
  pageCount = pages;
  editor.style.minHeight = pageStackHeight(pages) + 'px';
  renderPageBgs();
  buildRuler();
  updateStats();
}
function schedulePaginate() {
  if (paginateTimer) cancelAnimationFrame(paginateTimer);
  paginateTimer = requestAnimationFrame(() => {
    paginateTimer = null;
    paginate();
  });
}
function docTitleFromPath(p) {
  if (!p) return 'Untitled Document';
  const n = p.split(/[\\/]/).pop();
  return n.replace(/\.[^.]+$/, '');
}
function setDirty(v) {
  dirty = !!v;
  $('#sbSaved').textContent = dirty ? 'Unsaved' : 'Saved';
  $('#sbSaved').style.color = dirty ? '#d97706' : '#0f9d58';
}
function notify(msg) {
  const el = $('#sbMsg');
  if (!el) return;
  el.textContent = msg;
  el.classList.add('on');
  if (notifyTimer) clearTimeout(notifyTimer);
  notifyTimer = setTimeout(() => { el.textContent = ''; el.classList.remove('on'); }, 4500);
}
function setStatus(msg) { notify(msg); }
/* Conversion ka clear feedback — status bar ke alawa ek floating toast. */
let convToastTimer = null;
function showToast(msg) {
  let el = document.getElementById('convToast');
  if (!el) {
    el = document.createElement('div');
    el.id = 'convToast';
    document.body.appendChild(el);
  }
  el.textContent = msg;
  el.classList.add('show');
  if (convToastTimer) clearTimeout(convToastTimer);
  convToastTimer = setTimeout(() => el.classList.remove('show'), 2200);
}
/* Copy/cut par sirf asli inline formatting bhejo. Browser ki default copy
   dark-theme ka color/background bhi bhej deti hai, jisse WhatsApp/Notepad
   jaise light apps me text invisible lagta hai (light text on light bg). */
function safeClipboardHtml(range) {
  const holder = document.createElement('div');
  holder.appendChild(range.cloneContents());
  Array.prototype.forEach.call(holder.querySelectorAll('[style],[face]'), (el) => {
    if (el.style) {
      // Theme ke dark color/background hatao — pasted text default (black) rahe.
      el.style.removeProperty('color');
      el.style.removeProperty('background');
      el.style.removeProperty('background-color');
      el.style.removeProperty('-webkit-text-fill-color');
      const deco = el.style.textDecorationLine || el.style.textDecoration || '';
      if (/underline|line-through|overline/i.test(deco)) {
        const keep = deco.split(/\s+/).filter((t) => /^(underline|line-through|overline)$/i.test(t));
        el.style.removeProperty('text-decoration');
        el.style.removeProperty('text-decoration-style');
        el.style.removeProperty('text-decoration-color');
        el.style.removeProperty('text-decoration-thickness');
        el.style.textDecorationLine = keep.length ? keep.join(' ') : 'underline';
      }
      if (/kruti/i.test(el.style.fontFamily || '')) {
        el.style.fontFamily = '"Mangal", "Nirmala UI", "Noto Sans Devanagari", sans-serif';
      }
      if (!el.style.cssText) el.removeAttribute('style');
    }
    el.removeAttribute('face');
  });
  Array.prototype.forEach.call(holder.querySelectorAll('span'), (sp) => {
    if (!sp.attributes.length) {
      const p = sp.parentNode;
      if (!p) return;
      while (sp.firstChild) p.insertBefore(sp.firstChild, sp);
      p.removeChild(sp);
    }
  });
  return holder.innerHTML;
}
function richCopyHandler(e, isCut) {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount || sel.isCollapsed) return;
  const range = sel.getRangeAt(0);
  if (!editor.contains(range.commonAncestorContainer)) return;
  const text = sel.toString();
  if (!text) return;
  let html = '';
  try { html = safeClipboardHtml(range); } catch (err) { html = ''; }
  try {
    e.clipboardData.setData('text/plain', text);
    if (html) e.clipboardData.setData('text/html', html);
    e.preventDefault();
  } catch (err) { return; }
  if (isCut) {
    editor.focus();
    try { document.execCommand('delete'); } catch (err) {
      try { range.deleteContents(); } catch (e2) {}
    }
    savedRange = null;
    afterEdit();
    setStatus('Cut ho gaya');
  } else {
    setStatus('Copy ho gaya — ' + text.length + ' characters');
  }
}


/* ---------------- selection ---------------- */
function saveSel() {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount || !editor.contains(sel.anchorNode)) return;
  const r = sel.getRangeAt(0);
  // Focus toolbar/modal par jaate waqt browser selection collapse kar deta hai.
  // Us collapse se pehle wala asli selection bacha ke rakho.
  const focused = document.activeElement === editor || editor.contains(document.activeElement);
  if (r.collapsed && !focused && savedRange && !savedRange.collapsed) return;
  savedRange = r.cloneRange();
}
function restoreSel() {
  if (!savedRange) return false;
  if (!editor.contains(savedRange.startContainer) || !editor.contains(savedRange.endContainer)) {
    savedRange = null;
    return false;
  }
  try {
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(savedRange);
    editor.focus();
    return true;
  } catch (e) { return false; }
}
function ensureEditorSel() {
  if (!restoreSel()) caretToEnd();
}
function setKrutiMode(on, silent) {
  krutiMode = !!on;
  if (krutiMode) editor.style.fontFamily = '';
  editor.classList.toggle('kruti-mode', krutiMode);
  const b = $('#btnKrutiMode');
  if (b) b.classList.toggle('on', krutiMode);
  const pick = $('#fontFamily');
  if (pick) pick.value = krutiMode ? 'Kruti Dev 010' : 'Calibri';
  if (!silent) {
    setStatus(krutiMode
      ? 'Kruti Font ON — ab Krutidev me type karo, phir ⚡ Convert'
      : 'Krutidev font OFF — Unicode Hindi normal font me dikhegi');
  }
}
function caretToEnd() {
  const r = document.createRange();
  r.selectNodeContents(editor);
  r.collapse(false);
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(r);
  editor.focus();
}

/* ---------------- exec ---------------- */
function cmd(name, val) {
  editor.focus();
  try { document.execCommand(name, false, val == null ? null : val); } catch (e) {}
  afterEdit();
}
function applyInline(prop, value) {
  const sel = window.getSelection();
  if (!sel) return;
  if (!sel.rangeCount || !editor.contains(sel.anchorNode)) { caretToEnd(); }
  const s2 = window.getSelection();
  if (!s2.rangeCount) return;
  const range = s2.getRangeAt(0);
  const span = document.createElement('span');
  span.style[prop] = value;
  if (range.collapsed) {
    span.appendChild(document.createTextNode('\u200b'));
    range.insertNode(span);
    const r = document.createRange();
    r.setStart(span.firstChild, 1);
    r.collapse(true);
    s2.removeAllRanges();
    s2.addRange(r);
  } else {
    try { range.surroundContents(span); }
    catch (e) {
      const frag = range.extractContents();
      span.appendChild(frag);
      range.insertNode(span);
    }
    s2.removeAllRanges();
    const r = document.createRange();
    r.selectNodeContents(span);
    s2.addRange(r);
  }
  editor.focus();
  afterEdit();
}
function insertHtmlAtCursor(html) {
  if (!restoreSel()) caretToEnd();
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) { editor.insertAdjacentHTML('beforeend', html); afterEdit(); return; }
  const range = sel.getRangeAt(0);
  range.deleteContents();
  const tpl = document.createElement('template');
  tpl.innerHTML = html;
  const frag = tpl.content;
  const blockTags = /^(P|DIV|H[1-6]|UL|OL|TABLE|BLOCKQUOTE|PRE|SECTION|FIGURE)$/;
  const first = frag.firstElementChild;
  const isBlock = !!(first && blockTags.test(first.tagName));
  let caretNode = null;

  if (isBlock && range.collapsed) {
    let block = range.startContainer;
    if (block && block.nodeType === 3) block = block.parentNode;
    while (block && block !== editor && !blockTags.test(block.tagName)) block = block.parentNode;
    if (block && block !== editor) {
      const after = document.createRange();
      after.selectNodeContents(block);
      after.setStart(range.endContainer, range.endOffset);
      const afterFrag = after.extractContents();
      const clone = block.cloneNode(false);
      clone.appendChild(afterFrag);
      block.parentNode.insertBefore(frag, block.nextSibling);
      block.parentNode.insertBefore(clone, frag.nextSibling);
      const lastInserted = clone.previousSibling;
      if (lastInserted && lastInserted.nodeType === 1 && lastInserted.tagName === 'P') caretNode = lastInserted;
      else caretNode = clone;
    }
  }

  if (!caretNode) {
    const last = frag.lastChild;
    range.insertNode(frag);
    if (last) {
      if (last.nodeType === 1 && last.tagName === 'P') caretNode = last;
      else {
        const r = document.createRange();
        r.setStartAfter(last);
        r.collapse(true);
        sel.removeAllRanges();
        sel.addRange(r);
        saveSel();
        afterEdit();
        return;
      }
    } else {
      caretNode = null;
    }
  }

  const r = document.createRange();
  if (caretNode) { r.setStart(caretNode, 0); r.collapse(true); sel.removeAllRanges(); sel.addRange(r); }
  saveSel();
  afterEdit();
}
function insertNodeAtCursor(node) {
  if (!restoreSel()) caretToEnd();
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return;
  const range = sel.getRangeAt(0);
  range.deleteContents();
  range.insertNode(node);
  const r = document.createRange();
  r.setStartAfter(node);
  r.collapse(true);
  sel.removeAllRanges();
  sel.addRange(r);
  saveSel();
  afterEdit();
}
function selectedBlocks() {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return [];
  const range = sel.getRangeAt(0);
  const all = $$('p, li, h1, h2, h3, blockquote, div.doc-header, div.doc-footer', editor);
  return all.filter((el) => {
    try { return range.intersectsNode(el); } catch (e) { return false; }
  });
}

/* ---------------- stats ---------------- */
function updateStats() {
  const text = editor.innerText || '';
  const words = text.trim() ? text.trim().split(/\s+/).filter(Boolean).length : 0;
  const chars = text.replace(/\n/g, '').length;
  const paras = $$('p, li, h1, h2, h3, blockquote', editor).filter((p) => (p.innerText || '').trim()).length;
  const pages = Math.max(1, pageCount || 1);
  $('#stWords').textContent = words;
  $('#stChars').textContent = chars;
  $('#stParas').textContent = paras;
  $('#stPages').textContent = pages;
  $('#sbWords').textContent = 'Words: ' + words;
  $('#sbChars').textContent = 'Chars: ' + chars;
  $('#sbPage').textContent = 'Page ' + currentPageNumber() + ' of ' + pages;
}

/* ---------------- autosave ---------------- */
function snapshot() {
  return {
    html: cleanHtml(),
    path: currentPath,
    title: $('#docTitle').textContent,
    zoom,
    dark: document.body.classList.contains('dark'),
    page: $('#pageSize').value,
    orientation: $('#orientation').value,
    margins: $('#margins').value,
    pad: customPad,
    padLeft: customPadLeft,
    padRight: customPadRight,
    padTop: customPadTop,
    padBottom: customPadBottom,
    pageColor: $('#pageColor').value,
    docTheme: editor.getAttribute('data-theme') || 'office',
    docFont: editor.style.fontFamily || '',
    docSpacing: editor.classList.contains('sp-compact') ? 'compact'
      : editor.classList.contains('sp-relaxed') ? 'relaxed'
      : editor.classList.contains('sp-normal') ? 'normal' : '',
    pageBorder: editor.style.border || '',
    spell: editor.spellcheck,
    kruti: krutiMode
  };
}
function saveLocal() {
  try { localStorage.setItem(LS_KEY, JSON.stringify(snapshot())); } catch (e) {}
}
function afterEdit() {
  setDirty(true);
  refreshListMarkers();
  schedulePaginate();
  updateStats();
  if (liveTimer) clearTimeout(liveTimer);
  liveTimer = setTimeout(saveLocal, 700);
}
function restoreLocal() {
  let s = null;
  try { s = JSON.parse(localStorage.getItem(LS_KEY) || 'null'); } catch (e) {}
  if (!s || typeof s.html !== 'string') return;
  editor.innerHTML = s.html;
  currentPath = s.path || null;
  $('#docTitle').textContent = s.title || docTitleFromPath(currentPath);
  setDirty(false);
  if (s.zoom) setZoom(s.zoom);
  if (s.dark) document.body.classList.add('dark');
  if (s.page) $('#pageSize').value = s.page;
  if (s.orientation) $('#orientation').value = s.orientation;
  if (s.margins) $('#margins').value = s.margins;
  customPad = typeof s.pad === 'number' ? s.pad : null;
  customPadLeft = typeof s.padLeft === 'number' ? s.padLeft : (typeof s.pad === 'number' ? s.pad : null);
  customPadRight = typeof s.padRight === 'number' ? s.padRight : (typeof s.pad === 'number' ? s.pad : null);
  customPadTop = typeof s.padTop === 'number' ? s.padTop : null;
  customPadBottom = typeof s.padBottom === 'number' ? s.padBottom : null;
  if (s.pageColor) { $('#pageColor').value = s.pageColor; pageBgColor = s.pageColor; editor.style.background = ''; }
  if (s.docTheme) { editor.setAttribute('data-theme', s.docTheme); const t = $('#themeSelect'); if (t) t.value = s.docTheme; }
  if (s.docFont) { editor.style.fontFamily = s.docFont; const f = $('#docFontSet'); if (f && s.docFont) f.value = s.docFont; }
  if (s.docSpacing) { editor.classList.add('sp-' + s.docSpacing); const sp = $('#docSpacing'); if (sp) sp.value = s.docSpacing; }
  if (s.pageBorder) editor.style.border = s.pageBorder;
  if (typeof s.spell === 'boolean') { editor.spellcheck = s.spell; }
  if (typeof s.kruti === 'boolean') setKrutiMode(s.kruti, true);
  applyPageSetup();
  refreshListMarkers();
  updateStats();
}

/* ---------------- page setup / zoom ---------------- */
function applyPageSetup() {
  const size = $('#pageSize').value;
  const orient = $('#orientation').value;
  let [w, h] = PAGE_SIZES[size] || PAGE_SIZES.a4;
  if (orient === 'landscape') { const t = w; w = h; h = t; }
  const pad = customPad != null ? customPad : (MARGINS[$('#margins').value] || 96);
  const padLeft = customPadLeft != null ? customPadLeft : pad;
  const padRight = customPadRight != null ? customPadRight : pad;
  const padTop = customPadTop != null ? customPadTop : pad;
  const padBottom = customPadBottom != null ? customPadBottom : pad;
  const root = document.documentElement.style;
  root.setProperty('--page-w', w + 'px');
  root.setProperty('--page-h', h + 'px');
  root.setProperty('--page-pad', pad + 'px');
  root.setProperty('--page-pad-left', padLeft + 'px');
  root.setProperty('--page-pad-right', padRight + 'px');
  root.setProperty('--page-pad-top', padTop + 'px');
  root.setProperty('--page-pad-bottom', padBottom + 'px');
  $('#pageMeta').textContent = size.toUpperCase() + ' · ' + (orient === 'landscape' ? 'Landscape' : 'Portrait');
  paginate();
}
function setZoom(z) {
  zoom = Math.min(200, Math.max(50, Math.round(z)));
  document.documentElement.style.setProperty('--zoom', String(zoom / 100));
  $('#zoomRange').value = zoom;
  $('#zoomVal').textContent = zoom + '%';
  $('#sbZoom').textContent = zoom + '%';
}

/* ---------------- tabs ---------------- */
function setTab(name) {
  $$('.tab').forEach((t) => t.classList.toggle('active', t.dataset.tab === name));
  $$('.panel').forEach((p) => p.classList.toggle('active', p.dataset.panel === name));
}

/* ---------------- in-place Krutidev ⇄ Unicode conversion ---------------- */
function detectDirection(text) {
  const dev = (text.match(/[\u0900-\u097F]/g) || []).length;
  const lat = (text.match(/[A-Za-z]/g) || []).length;
  return lat > dev ? 'k2u' : 'u2k';
}
function convertPlain(text, dir) {
  if (!FC) return text;
  const m = String(text).match(/^(\s*)([\s\S]*?)(\s*)$/);
  if (!m || !m[2]) return text;
  const core = dir === 'k2u' ? FC.krutidevToUnicode(m[2]) : FC.unicodeToKrutidev(m[2]);
  return m[1] + core + m[3];
}
function swapFontFamily(el, dir) {
  const styleAttr = el.getAttribute('style') || '';
  const face = el.getAttribute('face') || '';
  const css = (el.style && el.style.fontFamily) || '';
  const hay = styleAttr + ' ' + face + ' ' + css;
  if (dir === 'k2u' && /kruti/i.test(hay)) {
    el.style.fontFamily = '"Mangal", "Nirmala UI", sans-serif';
    el.removeAttribute('face');
  } else if (dir === 'u2k' && /mangal|nirmala|devanagari/i.test(hay)) {
    el.style.fontFamily = '"Kruti Dev 010", monospace';
    el.removeAttribute('face');
  }
}
// Sirf text nodes convert hote hain, isliye bold/list/table/image formatting intact rehti hai.
function convertHtml(html, dir) {
  const holder = document.createElement('div');
  holder.innerHTML = html;
  const walker = document.createTreeWalker(holder, NodeFilter.SHOW_TEXT, null);
  const nodes = [];
  while (walker.nextNode()) nodes.push(walker.currentNode);
  nodes.forEach((node) => {
    const parent = node.parentNode;
    if (!parent || parent.nodeName === 'SCRIPT' || parent.nodeName === 'STYLE') return;
    node.nodeValue = convertPlain(node.nodeValue, dir);
  });
  const els = holder.querySelectorAll('[style],[face]');
  for (let i = 0; i < els.length; i++) swapFontFamily(els[i], dir);
  return holder.innerHTML;
}
/* In-place selection conversion: sirf text nodes badalte hain, isliye underline style,
   bold, list, table sab exactly waise hi rehte hain. */
function convertSelectionInPlace(range, dir) {
  const font = dir === 'k2u' ? '"Mangal", "Nirmala UI", sans-serif' : '"Kruti Dev 010", monospace';
  const want = dir === 'k2u' ? /mangal|nirmala|devanagari/i : /kruti/i;
  // 1) Inline Kruti/Devanagari font families pehle swap karo (formatting intact)
  const els = editor.querySelectorAll('[style],[face]');
  for (let i = 0; i < els.length; i++) {
    try { if (range.intersectsNode(els[i])) swapFontFamily(els[i], dir); } catch (e) {}
  }
  // 2) Selected text nodes convert karo — DOM/underline style structure same rehta hai
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT, null);
  const items = [];
  while (walker.nextNode()) {
    const node = walker.currentNode;
    const parent = node.parentNode;
    if (!parent || parent.nodeName === 'SCRIPT' || parent.nodeName === 'STYLE') continue;
    let hit = false;
    try { hit = range.intersectsNode(node); } catch (e) { hit = false; }
    if (!hit) continue;
    const len = node.nodeValue ? node.nodeValue.length : 0;
    let start = range.startContainer === node ? range.startOffset : 0;
    let end = range.endContainer === node ? range.endOffset : len;
    start = Math.max(0, Math.min(start, len));
    end = Math.max(0, Math.min(end, len));
    if (start < end) items.push({ node: node, start: start, end: end });
  }
  const parts = [];
  items.forEach((it) => {
    let node = it.node;
    if (!node.parentNode) return;
    const len = node.nodeValue ? node.nodeValue.length : 0;
    if (it.end < len) node.splitText(it.end);
    if (it.start > 0) node = node.splitText(it.start);
    const converted = convertPlain(node.nodeValue, dir);
    if (!converted) return;
    node.nodeValue = converted;
    parts.push(node);
    const parent = node.parentElement;
    let ff = '';
    try { ff = parent ? (getComputedStyle(parent).fontFamily || '') : ''; } catch (e) {}
    if (want.test(ff)) return; // Pehle se sahi font me hai
    const span = document.createElement('span');
    span.style.fontFamily = font;
    node.parentNode.insertBefore(span, node);
    span.appendChild(node);
  });
  return parts;
}
function flashConverted(parts) {
  const els = new Set();
  parts.forEach((n) => {
    const el = n && n.parentElement;
    if (el && el !== editor) els.add(el);
  });
  els.forEach((el) => {
    el.classList.remove('conv-flash');
    void el.offsetWidth;
    el.classList.add('conv-flash');
    setTimeout(() => el.classList.remove('conv-flash'), 1400);
  });
}
function replaceRangeHtml(range, html, docWide) {
  editor.focus();
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
  let ok = false;
  try { ok = document.execCommand('insertHTML', false, html); } catch (e) { ok = false; }
  if (!ok) {
    if (docWide) editor.innerHTML = html;
    else { range.deleteContents(); range.insertNode(range.createContextualFragment(html)); }
  }
  savedRange = null;
  afterEdit();
}
function convertInPlace(mode) {
  if (!FC) { setStatus('Converter load nahi hua'); return; }
  const sel = window.getSelection();
  const inside = !!(sel && sel.rangeCount && editor.contains(sel.anchorNode) && !sel.getRangeAt(0).collapsed);
  const text = inside ? sel.toString() : (editor.innerText || '');
  if (!String(text).trim()) { setStatus('Document khaali hai — pehle text likho'); return; }
  const dir = mode === 'auto' ? detectDirection(text) : mode;
  const name = dir === 'k2u' ? 'Krutidev → Unicode' : 'Unicode → Krutidev';
  const doneText = convertPlain(text, dir);
  if (inside) {
    const range = sel.getRangeAt(0);
    const parts = convertSelectionInPlace(range, dir);
    // Unicode convert hone ke baad Kruti typing mode band (warna naya Unicode
    // text Kruti Dev font me invisible dikhta hai).
    setKrutiMode(dir === 'u2k', true);
    let outRange = null;
    if (parts.length) {
      try {
        outRange = document.createRange();
        outRange.setStartBefore(parts[0]);
        outRange.setEndAfter(parts[parts.length - 1]);
      } catch (e) { outRange = null; }
      if (outRange && !outRange.collapsed) {
        const s2 = window.getSelection();
        s2.removeAllRanges();
        s2.addRange(outRange);
        savedRange = outRange.cloneRange();
      }
    }
    flashConverted(parts);
    afterEdit();
    writeClipboard(doneText);
    showToast('✓ ' + name + ' convert ho gaya');
    setStatus('Selected text convert ho gaya · ' + name + ' · clipboard me bhi copy');
  } else {
    const range = document.createRange();
    range.selectNodeContents(editor);
    replaceRangeHtml(range, convertHtml(editor.innerHTML, dir), true);
    setKrutiMode(dir === 'u2k', true);
    writeClipboard(doneText);
    showToast('✓ ' + name + ' convert ho gaya');
    setStatus('Poora document convert ho gaya · ' + name + ' · clipboard me bhi copy');
  }
}
async function writeClipboard(text) {
  const value = String(text == null ? '' : text);
  try {
    if (window.officeAPI && window.officeAPI.copyText) {
      const r = await window.officeAPI.copyText(value);
      return !!(r && r.ok !== false);
    }
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(value);
      return true;
    }
  } catch (e) {}
  return false;
}
// Convert selection (ya poora document) bina badle seedha clipboard me daalo.
async function copyConverted(mode) {
  if (!FC) { setStatus('Converter load nahi hua'); return; }
  const sel = window.getSelection();
  const inside = !!(sel && sel.rangeCount && editor.contains(sel.anchorNode) && !sel.getRangeAt(0).collapsed);
  const text = inside ? sel.toString() : (editor.innerText || '');
  if (!String(text).trim()) { setStatus('Pehle text select karo ya document me likho'); return; }
  const dir = mode === 'auto' ? detectDirection(text) : mode;
  const name = dir === 'k2u' ? 'Krutidev → Unicode' : 'Unicode → Krutidev';
  const ok = await writeClipboard(convertPlain(text, dir));
  setStatus(ok ? (name + ' clipboard me copy ho gaya') : 'Clipboard copy fail ho gaya');
}
async function readClipboard() {
  try {
    if (window.officeAPI && window.officeAPI.readText) return (await window.officeAPI.readText()) || '';
    if (navigator.clipboard && navigator.clipboard.readText) return (await navigator.clipboard.readText()) || '';
  } catch (e) {}
  return '';
}
// Clipboard converter: paste/type once, dono versions (Krutidev + Unicode)
// ek saath dikhte hain aur har ek alag se copy ho sakti hai.
function clipboardConverterModal() {
  if (!FC) { setStatus('Converter load nahi hua'); return; }
  const body = '' +
    '<div class="conv-modal">' +
      '<label class="conv-lbl">Input — paste karo (Krutidev ya Unicode, dono chalega)' +
        '<textarea id="convInput" class="conv-ta uni-font" spellcheck="false" placeholder="Yahan text paste ya type karo…"></textarea>' +
      '</label>' +
      '<div class="conv-actions">' +
        '<button type="button" class="cbtn" id="convLoadDoc" title="Editor ka text input me load karo">⬇ Document</button>' +
        '<button type="button" class="cbtn" id="convAutoDoc" title="Document/selection auto convert karo (clipboard me bhi copy)">⚡ Convert</button>' +
        '<button type="button" class="cbtn" id="convK2UDoc" title="Document Krutidev → Unicode">K→U</button>' +
        '<button type="button" class="cbtn" id="convU2KDoc" title="Document Unicode → Krutidev">U→K</button>' +
        '<button type="button" class="cbtn" id="convKrutiFont" title="Editor me Krutidev font on/off">अ Kruti Font</button>' +
      '</div>' +
      '<div class="conv-two">' +
        '<div class="conv-box">' +
          '<div class="conv-head"><span class="dot kruti"></span>Krutidev' +
            '<button type="button" class="cbtn primary" id="convCopyK">📋 Copy</button></div>' +
          '<textarea id="convK" class="conv-ta kruti-font" spellcheck="false" readonly placeholder="Krutidev yahan dikhega"></textarea>' +
        '</div>' +
        '<div class="conv-box">' +
          '<div class="conv-head"><span class="dot uni"></span>Unicode' +
            '<button type="button" class="cbtn primary" id="convCopyU">📋 Copy</button></div>' +
          '<textarea id="convU" class="conv-ta uni-font" spellcheck="false" readonly placeholder="Unicode yahan dikhega"></textarea>' +
        '</div>' +
      '</div>' +
      '<div class="conv-hint" id="convHint">Clipboard se auto-paste ho raha hai…</div>' +
    '</div>';
  openModal('Krutidev ⇄ Unicode Clipboard', body, [
    { label: 'Paste', onClick: async () => {
        const t = await readClipboard();
        const inp = $('#convInput');
        if (inp && t) { inp.value = t; inp.dispatchEvent(new Event('input')); }
        else setStatus('Clipboard khaali hai');
      } },
    { label: 'Close', primary: true }
  ], () => {
    const inp = $('#convInput');
    const kOut = $('#convK');
    const uOut = $('#convU');
    const hint = $('#convHint');
    if (!inp || !kOut || !uOut || !hint) return;
    const refresh = () => {
      const raw = inp.value;
      if (!String(raw).trim()) {
        kOut.value = ''; uOut.value = '';
        hint.textContent = 'Krutidev ya Unicode text likho — dono versions neeche dikhenge.';
        return;
      }
      const dir = detectDirection(raw);
      if (dir === 'k2u') {
        kOut.value = raw;
        uOut.value = convertPlain(raw, 'k2u');
        hint.textContent = 'Detected: Krutidev → Unicode (Krutidev original, Unicode converted)';
      } else {
        uOut.value = raw;
        kOut.value = convertPlain(raw, 'u2k');
        hint.textContent = 'Detected: Unicode → Krutidev (Unicode original, Krutidev converted)';
      }
    };
    inp.addEventListener('input', refresh);
    $('#convCopyK').addEventListener('click', async () => {
      const ok = await writeClipboard(kOut.value || convertPlain(inp.value, 'u2k'));
      setStatus(ok ? 'Krutidev clipboard me copy ho gaya' : 'Clipboard copy fail ho gaya');
    });
    $('#convCopyU').addEventListener('click', async () => {
      const ok = await writeClipboard(uOut.value || convertPlain(inp.value, 'k2u'));
      setStatus(ok ? 'Unicode clipboard me copy ho gaya' : 'Clipboard copy fail ho gaya');
    });
    const loadDoc = () => { inp.value = editor.innerText || ''; refresh(); };
    const runDoc = (mode) => {
      convertInPlace(mode);
      inp.value = editor.innerText || '';
      refresh();
    };
    const onDocBtn = (id, fn) => { const el = $(id); if (el) el.addEventListener('click', fn); };
    onDocBtn('#convLoadDoc', loadDoc);
    onDocBtn('#convAutoDoc', () => runDoc('auto'));
    onDocBtn('#convK2UDoc', () => runDoc('k2u'));
    onDocBtn('#convU2KDoc', () => runDoc('u2k'));
    onDocBtn('#convKrutiFont', () => {
      setKrutiMode(!krutiMode);
      saveLocal();
      const b = $('#convKrutiFont');
      if (b) b.classList.toggle('on', krutiMode);
    });
    (async () => {
      const t = await readClipboard();
      if (t && String(t).trim()) {
        inp.value = t;
        refresh();
        hint.textContent = 'Clipboard se auto-paste hua — dono versions neeche hain.';
      } else {
        refresh();
      }
      inp.focus();
    })();
  }, { wide: true });
}

/* ---------------- modal ---------------- */
function openModal(title, bodyHtml, buttons, onOpen, opts) {
  saveSel();
  $('#modalTitle').textContent = title;
  $('#modalBody').innerHTML = bodyHtml;
  $('#modalBox').classList.toggle('wide', !!(opts && opts.wide));
  const foot = $('#modalFoot');
  foot.innerHTML = '';
  (buttons || []).forEach((b) => {
    const el = document.createElement('button');
    el.className = 'mbtn' + (b.primary ? ' primary' : '');
    el.textContent = b.label;
    el.onclick = () => { if (b.onClick) b.onClick(); if (b.close !== false) closeModal(); };
    foot.appendChild(el);
  });
  $('#modalMask').classList.remove('hidden');
  if (onOpen) onOpen();
}
function closeModal() {
  $('#modalMask').classList.add('hidden');
  $('#modalBox').classList.remove('wide');
  $('#modalBody').innerHTML = '';
  $('#modalFoot').innerHTML = '';
}

/* ---------------- file ops ---------------- */
function buildFileHtml() {
  const title = $('#docTitle').textContent || 'Document';
  return '<!DOCTYPE html>\n' +
    '<html xmlns:o="urn:schemas-microsoft-com:office:office" ' +
    'xmlns:w="urn:schemas-microsoft-com:office:word" ' +
    'xmlns="http://www.w3.org/TR/REC-html40">\n<head>\n' +
    '<meta charset="utf-8">\n<title>' + escapeHtml(title) + '</title>\n' +
    '<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View>' +
    '<w:Zoom>100</w:Zoom></w:WordDocument></xml><![endif]-->\n' +
    '<style>\n@page { size: A4; margin: 1in; }\n' +
    'body { font-family: Calibri, Arial, sans-serif; font-size: 11pt; line-height: 1.6; color: #111827; }\n' +
    'h1{font-size:24pt} h2{font-size:18pt} h3{font-size:14pt}\n' +
    'table{border-collapse:collapse;width:100%} td,th{border:1px solid #999;padding:6px}\n' +
    'th{background:#eef4fb;text-align:left} img{max-width:100%}\n' +
    'blockquote{border-left:3px solid #bbb;margin:8px 0;padding:4px 10px;color:#444}\n' +
    '</style>\n</head>\n<body>\n<div id="doc">' + cleanHtml() + '</div>\n</body>\n</html>\n';
}
function contentForExt(ext) {
  if (ext === '.txt') return editor.innerText || '';
  return buildFileHtml();
}
function confirmDiscard() {
  if (!dirty) return true;
  return window.confirm('Is document me unsaved changes hain. Aage badhna hai?');
}
async function newDoc() {
  if (!confirmDiscard()) return;
  editor.innerHTML = '';
  currentPath = null;
  $('#docTitle').textContent = 'Untitled Document';
  setDirty(false);
  paginate();
  saveLocal();
  setStatus('Naya document');
  setTab('home');
  editor.focus();
}
async function openDoc() {
  if (!confirmDiscard()) return;
  const r = await window.officeAPI.openFile();
  if (!r) return;
  if (r.error) { openModal('Open fail', '<p>' + escapeHtml(r.error) + '</p>', [{ label: 'OK', primary: true }]); return; }
  currentPath = r.path || null;
  $('#docTitle').textContent = docTitleFromPath(currentPath);
  editor.innerHTML = r.html ? r.content : textToHtml(r.content);
  setDirty(false);
  paginate();
  saveLocal();
  setStatus('Opened: ' + (currentPath || ''));
  setTab('home');
  editor.focus();
}
async function saveDoc() {
  if (!currentPath) return saveDocAs();
  const ext = (currentPath.match(/\.[^.]+$/) || [''])[0].toLowerCase();
  const r = await window.officeAPI.saveFile(currentPath, contentForExt(ext));
  if (r && r.ok) { setDirty(false); setStatus('Saved: ' + r.path); }
  else { openModal('Save fail', '<p>' + escapeHtml((r && r.error) || 'Unknown error') + '</p>', [{ label: 'OK', primary: true }]); }
  return r;
}
async function saveDocAs() {
  const def = ($('#docTitle').textContent || 'Document').replace(/[\\/:*?"<>|]/g, '-') + '.doc';
  const r = await window.officeAPI.saveAs(buildFileHtml(), def, editor.innerText || '');
  if (!r) return null;
  if (r.ok) {
    currentPath = r.path;
    $('#docTitle').textContent = docTitleFromPath(r.path);
    setDirty(false);
    setStatus('Saved: ' + r.path);
    saveLocal();
  } else {
    openModal('Save fail', '<p>' + escapeHtml(r.error || 'Unknown error') + '</p>', [{ label: 'OK', primary: true }]);
  }
  return r;
}
async function printDoc() {
  await window.officeAPI.print();
}

/* ---------------- insert helpers ---------------- */
function insertTableModal() {
  openModal('Insert Table', '' +
    '<div class="row">' +
    '<label>Rows<input type="number" id="tblRows" min="1" max="50" value="3"></label>' +
    '<label>Columns<input type="number" id="tblCols" min="1" max="20" value="3"></label>' +
    '</div>' +
    '<label style="flex-direction:row;align-items:center;gap:8px"><input type="checkbox" id="tblHead" checked> Header row</label>',
    [
      { label: 'Cancel' },
      { label: 'Insert', primary: true, onClick: () => {
        const rows = Math.max(1, Math.min(50, +$('#tblRows').value || 1));
        const cols = Math.max(1, Math.min(20, +$('#tblCols').value || 1));
        const head = $('#tblHead').checked;
        let html = '<table class="' + tableTheme + '">';
        for (let r = 0; r < rows; r++) {
          html += '<tr>';
          for (let c = 0; c < cols; c++) {
            const tag = head && r === 0 ? 'th' : 'td';
            html += '<' + tag + '><br></' + tag + '>';
          }
          html += '</tr>';
        }
        html += '</table><p><br></p>';
        insertHtmlAtCursor(html);
      } }
    ]);
}
function insertLinkModal() {
  const sel = window.getSelection();
  const hasSel = sel && sel.rangeCount && !sel.getRangeAt(0).collapsed;
  openModal('Insert Link', '' +
    '<label>URL<input type="url" id="linkUrl" placeholder="https://example.com"></label>' +
    (hasSel ? '' : '<label>Text<input type="text" id="linkText" placeholder="Link text"></label>'),
    [
      { label: 'Cancel' },
      { label: 'Insert', primary: true, onClick: () => {
        const url = ($('#linkUrl').value || '').trim();
        if (!url) return;
        if (hasSel) { cmd('createLink', url); }
        else {
          const t = ($('#linkText').value || url).trim();
          insertHtmlAtCursor('<a href="' + escapeHtml(url) + '">' + escapeHtml(t) + '</a>&nbsp;');
        }
      } }
    ],
    () => setTimeout(() => $('#linkUrl').focus(), 30));
}
function insertSymbolModal() {
  const symbols = ['₹','₹','©','®','™','°','±','×','÷','½','¼','¾','⅓','⅔','→','←','↑','↓','↔','•','✓','✗','★','☆','♥','♦','§','¶','†','‡','…','–','—','“','”','‘','’','«','»','ॐ','☎','✉','⚡','€','£','$','%','‰','∞','≈','≠','≤','≥','∑','√','µ','Ω','α','β','π'];
  const grid = symbols.map((s, i) => '<button class="sym" data-sym="' + escapeHtml(s) + '" title="' + escapeHtml(s) + '">' + escapeHtml(s) + '</button>').join('');
  openModal('Symbol', '<div class="sym-grid">' + grid + '</div>', [{ label: 'Close' }], () => {
    $$('#modalBody .sym').forEach((b) => {
      b.onclick = () => { insertHtmlAtCursor(escapeHtml(b.dataset.sym)); closeModal(); };
    });
  });
}
async function insertImage() {
  const r = await window.officeAPI.pickImage();
  if (!r) return;
  const html = '<span class="img-wrap" contenteditable="false" draggable="true" style="display:inline-block; position:relative; resize:both; overflow:hidden; max-width:100%; min-width:120px; vertical-align:middle;">' +
    '<img src="' + r.dataUrl + '" alt="' + escapeHtml(r.name) + '" style="width:100%; height:auto; display:block; max-width:100%;">' +
    '</span>&nbsp;';
  insertHtmlAtCursor(html);
}
function insertDateTime() {
  const d = new Date();
  const s = d.toLocaleDateString('en-IN', { day: '2-digit', month: 'long', year: 'numeric' }) +
    ', ' + d.toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' });
  insertHtmlAtCursor(escapeHtml(s) + '&nbsp;');
}
function insertHeaderFooter(which) {
  const tag = which === 'header' ? 'doc-header' : 'doc-footer';
  const label = which === 'header' ? 'Header' : 'Footer';
  openModal('Insert ' + label, '<label>Text<input type="text" id="hfText" value="' + label + '" placeholder="' + label + ' text"></label>', [
    { label: 'Cancel' },
    { label: 'Insert', primary: true, onClick: () => {
      const txt = ($('#hfText').value || label);
      const html = '<div class="' + tag + '" contenteditable="true">' + escapeHtml(txt) + '</div>';
      if (which === 'header') {
        editor.insertAdjacentHTML('afterbegin', html);
      } else {
        editor.insertAdjacentHTML('beforeend', html);
      }
      afterEdit();
    } }
  ]);
}
function addComment() {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount || sel.getRangeAt(0).collapsed) {
    setStatus('Pehle text select karo, phir comment add karo');
    return;
  }
  const savedCommentRange = sel.getRangeAt(0).cloneRange();
  openModal('Add Comment', '<label>Comment<input type="text" id="commentText" placeholder="Comment likho…"></label>', [
    { label: 'Cancel' },
    { label: 'Add', primary: true, onClick: () => {
      const text = $('#commentText').value || 'Comment';
      const range = savedCommentRange;
      const span = document.createElement('span');
      span.className = 'doc-comment';
      span.title = text;
      try { range.surroundContents(span); }
      catch (e) { const frag = range.extractContents(); span.appendChild(frag); range.insertNode(span); }
      afterEdit();
      setStatus('Comment add ho gaya');
    } }
  ], () => setTimeout(() => { const i = $('#commentText'); if (i) i.focus(); }, 30));
}

/* ---------------- find / replace ---------------- */
function findNext(query, backward) {
  if (!query) return false;
  return window.find(query, false, !!backward, true, false, false, false);
}
function findReplaceModal(withReplace) {
  openModal(withReplace ? 'Find & Replace' : 'Find', '' +
    '<label>Find<input type="text" id="findText" placeholder="Search text…"></label>' +
    (withReplace ? '<label>Replace with<input type="text" id="replaceText" placeholder="Replacement…"></label>' : ''),
    [
      { label: 'Close' },
      { label: 'Find Next', onClick: () => { findNext($('#findText').value, false); }, close: false },
      ...(withReplace ? [
        { label: 'Replace', onClick: () => {
          const q = $('#findText').value, r = $('#replaceText').value;
          const sel = window.getSelection();
          if (sel && sel.rangeCount && sel.toString() && sel.toString().toLowerCase() === q.toLowerCase()) {
            document.execCommand('insertText', false, r);
            afterEdit();
          } else if (findNext(q, false)) {
            document.execCommand('insertText', false, r);
            afterEdit();
          }
        }, close: false },
        { label: 'Replace All', primary: true, onClick: () => {
          const q = $('#findText').value, r = $('#replaceText').value;
          if (!q) return;
          let n = 0;
          editor.focus();
          while (n < 5000 && findNext(q, false)) {
            document.execCommand('insertText', false, r);
            n++;
          }
          afterEdit();
          setStatus('Replaced ' + n + ' occurrence(s)');
        }, close: false }
      ] : [])
    ],
    () => setTimeout(() => $('#findText').focus(), 30));
}

/* ---------------- word count dialog ---------------- */
function wordCountModal() {
  const text = editor.innerText || '';
  const chars = text.length;
  const charsNoSpace = text.replace(/\s/g, '').length;
  const words = text.trim() ? text.trim().split(/\s+/).filter(Boolean).length : 0;
  const lines = text ? text.split('\n').length : 0;
  const paras = $$('p, li, h1, h2, h3, blockquote', editor).filter((p) => (p.innerText || '').trim()).length;
  openModal('Word Count', '' +
    '<div class="wc-grid">' +
    '<div><b>' + words + '</b><span>Words</span></div>' +
    '<div><b>' + chars + '</b><span>Characters</span></div>' +
    '<div><b>' + charsNoSpace + '</b><span>Characters (no spaces)</span></div>' +
    '<div><b>' + lines + '</b><span>Lines</span></div>' +
    '<div><b>' + paras + '</b><span>Paragraphs</span></div>' +
    '<div><b>' + ($('#stPages').textContent) + '</b><span>Pages</span></div>' +
    '</div>', [{ label: 'Close', primary: true }]);
}
function aboutModal() {
  openModal('About Docs Editor', '' +
    '<p><b>Docs Editor</b> — free online document editor with in-place Krutidev ⇄ Unicode conversion. Browser me chalta hai, kuch install nahi karna.</p>' +
    '<p style="color:#6b7280">Document ke andar hi <b>Convert</b> button se selected text ya poora matter convert hota hai (UPDES-compatible mapping). Krutidev me type karne ke liye Home tab me <b>Kruti Font</b> on karo. Files: .doc (Word), .html, .txt. DOCX import text-only.</p>' +
    '<p style="color:#6b7280">Shortcuts: Ctrl+S save · Ctrl+Shift+S save as · Ctrl+Shift+C convert · Ctrl+O open · Ctrl+N new · Ctrl+P print · Ctrl+F find · Ctrl+H replace</p>',
    [{ label: 'Close', primary: true }]);
}

/* ============================================================
   MS WORD-LIKE EXTRA FEATURES
   ============================================================ */

/* ---------------- generic helpers ---------------- */
function docText() {
  const c = editor.cloneNode(true);
  c.querySelectorAll('.doc-watermark').forEach((el) => el.remove());
  return c.innerText || c.textContent || '';
}
function hasEditorSelection() {
  const sel = window.getSelection();
  return !!(sel && sel.rangeCount && editor.contains(sel.anchorNode) && !sel.getRangeAt(0).collapsed);
}
function blockAt(node) {
  let el = node && node.nodeType === 1 ? node : (node && node.parentElement);
  while (el && el !== editor) {
    if (/^(P|LI|H[1-6]|BLOCKQUOTE)$/.test(el.tagName)) return el;
    el = el.parentElement;
  }
  return null;
}
function insertAtStart(html) {
  editor.insertAdjacentHTML('afterbegin', html);
  afterEdit();
}
function unwrapNode(el) {
  const parent = el.parentNode;
  if (!parent) return;
  while (el.firstChild) parent.insertBefore(el.firstChild, el);
  parent.removeChild(el);
}
function applyStyleToSelection(styles, className) {
  const sel = window.getSelection();
  if (!sel) return;
  if (!sel.rangeCount || !editor.contains(sel.anchorNode)) caretToEnd();
  const s2 = window.getSelection();
  if (!s2.rangeCount) return;
  const range = s2.getRangeAt(0);
  const span = document.createElement('span');
  if (className) span.className = className;
  if (styles) Object.keys(styles).forEach((k) => { span.style[k] = styles[k]; });
  if (range.collapsed) {
    span.appendChild(document.createTextNode('\u200b'));
    range.insertNode(span);
    const r = document.createRange();
    r.setStart(span.firstChild, 1);
    r.collapse(true);
    s2.removeAllRanges();
    s2.addRange(r);
  } else {
    try { range.surroundContents(span); }
    catch (e) { const frag = range.extractContents(); span.appendChild(frag); range.insertNode(span); }
    s2.removeAllRanges();
    const r = document.createRange();
    r.selectNodeContents(span);
    s2.addRange(r);
  }
  editor.focus();
  afterEdit();
}
/* Underline robust toggle: Underline Style se lagaya underline bhi
   (text-decoration shorthand ho ya longhand) hat jaye. */
function underlineCarrierEls(range) {
  const out = new Set();
  const consider = (n) => {
    let e = n && (n.nodeType === 1 ? n : n.parentElement);
    while (e && e !== editor) {
      let has = false;
      try { has = (getComputedStyle(e).textDecorationLine || '').indexOf('underline') >= 0; } catch (err) {}
      if (has) out.add(e);
      e = e.parentElement;
    }
  };
  consider(range.startContainer);
  consider(range.endContainer);
  const root = range.commonAncestorContainer;
  const rootEl = root && (root.nodeType === 1 ? root : root.parentElement);
  if (rootEl && rootEl !== editor && rootEl.querySelectorAll) {
    Array.prototype.forEach.call(rootEl.querySelectorAll('*'), (e) => {
      try { if (range.intersectsNode(e)) consider(e); } catch (err) {}
    });
  }
  return out;
}
function rangeIsUnderlined(range) {
  if (underlineCarrierEls(range).size > 0) return true;
  try { return document.queryCommandState('underline'); } catch (e) { return false; }
}
function clearUnderlineEl(el) {
  const style = el.style;
  if (style) {
    const KEEP = ['overline', 'line-through', 'blink'];
    ['textDecoration', 'textDecorationLine'].forEach((prop) => {
      const v = style[prop];
      if (!v) return;
      const keep = v.split(/\s+/).filter((t) => t && t.toLowerCase() !== 'underline');
      style[prop] = keep.some((t) => KEEP.indexOf(t.toLowerCase()) >= 0) ? keep.join(' ') : 'none';
    });
    if (style.textDecorationStyle) style.removeProperty('text-decoration-style');
    if (style.textDecorationColor) style.removeProperty('text-decoration-color');
    if (style.textDecoration === 'none') style.removeProperty('text-decoration');
    if (style.textDecorationLine === 'none') style.removeProperty('text-decoration-line');
    if (!style.cssText) el.removeAttribute('style');
  }
  if (el.tagName === 'U' && !el.attributes.length) {
    const p = el.parentNode;
    if (p) { while (el.firstChild) p.insertBefore(el.firstChild, el); p.removeChild(el); }
  }
}
function stripUnderlineFromRange(range) {
  underlineCarrierEls(range).forEach(clearUnderlineEl);
}
function tidyInlineArtifacts() {
  Array.prototype.slice.call(editor.querySelectorAll('span')).forEach((sp) => {
    if (sp.getAttribute('style') === '') sp.removeAttribute('style');
    if (!sp.attributes.length) {
      const p = sp.parentNode;
      if (p) {
        while (sp.firstChild) p.insertBefore(sp.firstChild, sp);
        p.removeChild(sp);
      }
    }
  });
}
function toggleUnderline() {
  let sel = window.getSelection();
  const inEditor = !!(sel && sel.rangeCount && editor.contains(sel.anchorNode));
  const focused = document.activeElement === editor || editor.contains(document.activeElement);
  if (!inEditor || (sel.getRangeAt(0).collapsed && !focused)) {
    if (!restoreSel() && !inEditor) caretToEnd();
  }
  sel = window.getSelection();
  if (!sel || !sel.rangeCount) return;
  const range = sel.getRangeAt(0);
  const btn = $('[data-cmd="underline"]');
  if (range.collapsed) {
    // Caret par sirf typing state toggle hota hai (Word jaisa)
    editor.focus();
    try { document.execCommand('underline'); } catch (e) {}
    afterEdit();
    return;
  }
  if (rangeIsUnderlined(range)) {
    stripUnderlineFromRange(range);
    tidyInlineArtifacts();
    afterEdit();
    if (btn) btn.classList.remove('on');
    setStatus('Underline hataya');
  } else {
    editor.focus();
    sel.removeAllRanges();
    sel.addRange(range);
    try { document.execCommand('underline'); } catch (e) {}
    afterEdit();
    if (btn) btn.classList.add('on');
    setStatus('Underline lagaya');
  }
}
function eachSelectedBlock(fn) {
  const blocks = selectedBlocks();
  if (blocks.length) blocks.forEach(fn);
  else fn(editor);
}
function currentFontPx() {
  const sel = window.getSelection();
  const node = sel && sel.anchorNode;
  const el = node && (node.nodeType === 1 ? node : node.parentElement);
  return parseFloat(getComputedStyle(el || editor).fontSize) || 16;
}
function nudgeFont(delta) {
  applyStyleToSelection({ fontSize: Math.max(8, currentFontPx() + delta) + 'px' });
  setStatus('Font size: ' + Math.round(currentFontPx()) + ' px');
}

/* ---------------- format painter ---------------- */
function toggleFormatPainter() {
  if (formatPainter) {
    formatPainter = null;
    document.body.classList.remove('painter-on');
    setStatus('Format Painter off');
    return;
  }
  const sel = window.getSelection();
  const node = sel && sel.anchorNode;
  if (!node || !editor.contains(node)) { setStatus('Pehle source text par cursor/selection rakho'); return; }
  const el = node.nodeType === 1 ? node : node.parentElement;
  const cs = getComputedStyle(el || editor);
  formatPainter = {
    fontFamily: cs.fontFamily, fontSize: cs.fontSize, color: cs.color,
    backgroundColor: cs.backgroundColor, fontWeight: cs.fontWeight,
    fontStyle: cs.fontStyle, textDecoration: cs.textDecorationLine,
    fontVariant: cs.fontVariant
  };
  document.body.classList.add('painter-on');
  setStatus('Format Painter ON — ab jis text par format chahiye use select karo');
}
function applyFormatPainter() {
  if (!formatPainter || !hasEditorSelection()) return;
  const st = {
    fontFamily: formatPainter.fontFamily, fontSize: formatPainter.fontSize,
    color: formatPainter.color, fontWeight: formatPainter.fontWeight,
    fontStyle: formatPainter.fontStyle, textDecoration: formatPainter.textDecoration
  };
  if (formatPainter.backgroundColor && formatPainter.backgroundColor !== 'rgba(0, 0, 0, 0)') {
    st.backgroundColor = formatPainter.backgroundColor;
  }
  applyStyleToSelection(st);
  formatPainter = null;
  document.body.classList.remove('painter-on');
  setStatus('Formatting apply ho gayi');
}

/* ---------------- font / case / effects ---------------- */
function changeCase(mode) {
  if (!mode) return;
  if (!hasEditorSelection()) { setStatus('Change case ke liye text select karo'); return; }
  const t = window.getSelection().toString();
  let out = t;
  if (mode === 'lower') out = t.toLowerCase();
  else if (mode === 'upper') out = t.toUpperCase();
  else if (mode === 'capitalize') out = t.replace(/\b\p{L}/gu, (c) => c.toUpperCase());
  else if (mode === 'sentence') {
    const low = t.toLowerCase();
    out = low.replace(/(^\s*\p{L})|([.!?]\s+\p{L})/gu, (m) => m.toUpperCase());
  } else if (mode === 'toggle') {
    out = t.replace(/\p{L}/gu, (c) => c === c.toUpperCase() ? c.toLowerCase() : c.toUpperCase());
  }
  document.execCommand('insertText', false, out);
  afterEdit();
  $('#caseSelect').value = '';
}
function textEffectsModal() {
  const opts = [
    ['shadow', 'Shadow'], ['glow', 'Glow'], ['outline', 'Outline'], ['emboss', 'Emboss'], ['none', 'None']
  ];
  openModal('Text Effects', '<div class="row" style="flex-wrap:wrap">' +
    opts.map((o) => '<button class="mbtn" data-effect="' + o[0] + '">' + o[1] + '</button>').join('') +
    '</div><p class="hint-text">Pehle text select karo, phir effect chuno.</p>',
    [{ label: 'Close' }], () => {
      $$('#modalBody [data-effect]').forEach((b) => {
        b.onclick = () => {
          const e = b.dataset.effect;
          if (e === 'shadow') applyStyleToSelection({ textShadow: '2px 2px 4px rgba(15,23,42,.35)' });
          else if (e === 'glow') applyStyleToSelection({ textShadow: '0 0 10px rgba(27,110,194,.85)' });
          else if (e === 'outline') applyStyleToSelection({ color: '#ffffff', WebkitTextStroke: '1px #1b6ec2' });
          else if (e === 'emboss') applyStyleToSelection({ textShadow: '1px 1px 0 #ffffff, -1px -1px 0 #94a3b8' });
          else applyStyleToSelection({ textShadow: 'none', WebkitTextStroke: '0px transparent' });
          closeModal();
        };
      });
    });
}


/* ---------------- paragraph / styles ---------------- */
function applyNamedStyle(name) {
  ensureEditorSel();
  const map = {
    'Title': { tag: 'H1', cls: 'doc-title-style' },
    'Subtitle': { tag: 'P', cls: 'doc-subtitle' },
    'Heading 1': { tag: 'H1' },
    'Heading 2': { tag: 'H2' },
    'Heading 3': { tag: 'H3' },
    'Heading 4': { tag: 'H4' },
    'Quote': { tag: 'BLOCKQUOTE' },
    'Intense Quote': { tag: 'BLOCKQUOTE', cls: 'intense' },
    'No Spacing': { tag: 'P', cls: 'doc-no-spacing' },
    'List Paragraph': { tag: 'P', cls: 'doc-list-para' }
  };
  const spec = map[name];
  if (!spec) return;
  cmd('formatBlock', spec.tag);
  const sel = window.getSelection();
  const block = blockAt(sel && sel.anchorNode);
  if (block) {
    block.classList.remove('doc-title-style', 'doc-subtitle', 'intense', 'doc-no-spacing', 'doc-list-para');
    if (spec.cls) block.classList.add(spec.cls);
  }
  const pick = $('#styleSelect');
  if (pick) {
    if (name === 'Title' || name === 'Subtitle' || name === 'No Spacing' || name === 'List Paragraph' || name === 'Intense Quote') pick.value = 'P';
    else if (/^Heading/.test(name)) pick.value = 'H' + name.slice(-1);
    else pick.value = 'BLOCKQUOTE';
  }
  afterEdit();
}
/* ---------------- Multilevel list (Word-style; Kruti Dev + Unicode dono par) ---------------- */
const ML_HI = 'कखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसह'.split('');
function mlAlpha(i) {
  let n = i, s = '';
  if (n < 1) return String(i);
  while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); }
  return s;
}
function mlRoman(i) {
  if (i < 1 || i > 3999) return String(i);
  const t = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
    [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let n = i, s = '';
  for (let k = 0; k < t.length; k++) { while (n >= t[k][0]) { s += t[k][1]; n -= t[k][0]; } }
  return s;
}
function mlHi(i) { return ML_HI[i - 1] || String(i); }
// Har preset: 6 levels ke marker functions (index 1-based)
const ML_PRESETS = {
  hindi: [
    (i) => '(' + mlHi(i) + ')', (i) => '(' + mlRoman(i) + ')', (i) => '(' + i + ')',
    (i) => mlHi(i) + '.', (i) => mlRoman(i) + '.', (i) => i + '.'
  ],
  default: [
    (i) => i + '.', (i) => mlAlpha(i) + '.', (i) => mlRoman(i) + '.',
    (i) => '(' + mlAlpha(i) + ')', (i) => '(' + mlRoman(i) + ')', (i) => '(' + i + ')'
  ],
  brackets: [
    (i) => '(' + i + ')', (i) => '(' + mlAlpha(i) + ')', (i) => '(' + mlRoman(i) + ')',
    (i) => i + '.', (i) => mlAlpha(i) + '.', (i) => mlRoman(i) + '.'
  ],
  letters: [
    (i) => mlAlpha(i) + '.', (i) => mlRoman(i) + '.', (i) => i + '.',
    (i) => '(' + mlAlpha(i) + ')', (i) => '(' + mlRoman(i) + ')', (i) => '(' + i + ')'
  ]
};
const ML_LABELS = {
  hindi: 'Hindi ((क) (ख) (ग))',
  default: '1. a. i.',
  brackets: '(1) (a) (i)',
  letters: 'a. b. c.'
};
let mlPreset = 'hindi';

function mlMarkerOf(presetKey, level, idx) {
  const p = ML_PRESETS[presetKey] || ML_PRESETS[mlPreset] || ML_PRESETS.hindi;
  return p[Math.min(level, p.length - 1)](idx);
}
// Topmost list (OL/UL) dhoondho node se
function findListRoot(node) {
  let el = node;
  while (el && el !== editor) {
    if (el.tagName === 'OL' || el.tagName === 'UL') {
      let top = el;
      while (top.parentElement && top.parentElement.tagName === 'LI' &&
        top.parentElement.parentElement &&
        (top.parentElement.parentElement.tagName === 'OL' || top.parentElement.parentElement.tagName === 'UL')) {
        top = top.parentElement.parentElement;
      }
      return top;
    }
    el = el.parentElement;
  }
  return null;
}
function ulToOl(ul) {
  const ol = document.createElement('ol');
  while (ul.firstChild) ol.appendChild(ul.firstChild);
  if (ul.parentNode) ul.parentNode.replaceChild(ol, ul);
  return ol;
}
// List ka marker text har li par --mk me bhar do (CSS ::before use karega)
function refreshListMarkers() {
  try {
    if (!editor) return;
    $$('ol[data-ml]', editor).forEach((root) => {
      const key = root.getAttribute('data-ml');
      const walk = (ol, level) => {
        const fn = (i) => mlMarkerOf(key, level, i);
        let idx = 0;
        Array.from(ol.children).forEach((ch) => {
          if (ch.tagName === 'OL') { walk(ch, level + 1); return; }
          if (ch.tagName !== 'LI') return;
          idx++;
          ch.style.setProperty('--mk', '"' + fn(idx).replace(/\\/g, '\\\\').replace(/"/g, '\\"') + '"');
          Array.from(ch.children).forEach((c) => {
            if (c.tagName === 'OL') walk(c, level + 1);
          });
        });
      };
      walk(root, 0);
    });
  } catch (e) { /* boot se pehle call ho jaye to ignore */ }
}
function caretInLi(li) {
  try {
    const w = document.createTreeWalker(li, NodeFilter.SHOW_TEXT);
    const t = w.nextNode();
    const r = document.createRange();
    if (t) { r.setStart(t, 0); r.collapse(true); }
    else { r.selectNodeContents(li); r.collapse(true); }
    const s = window.getSelection();
    s.removeAllRanges(); s.addRange(r);
  } catch (e) {}
  saveSel();
  editor.focus();
}
function restoreRangeIn(range, li) {
  try {
    const s = window.getSelection();
    if (range && li.contains(range.startContainer)) {
      s.removeAllRanges(); s.addRange(range);
    } else caretInLi(li);
  } catch (e) { caretInLi(li); }
  saveSel();
  editor.focus();
}
function currentLi() {
  const s = window.getSelection();
  let n = s && s.anchorNode;
  while (n && n !== editor) {
    if (n.nodeType === 1 && n.tagName === 'LI') return n;
    n = n.parentNode;
  }
  return null;
}
// Root OL ko multilevel bana do (agar plain numbered list hai to)
function ensureMlRoot(li) {
  const root = findListRoot(li);
  if (root && root.tagName === 'OL' && !root.hasAttribute('data-ml')) {
    root.setAttribute('data-ml', mlPreset);
  }
  return root;
}
// Word: Tab = item ek level neeche, Shift+Tab = ek level upar
function mlDemote(li) {
  const prev = li.previousElementSibling;
  if (!prev || prev.tagName !== 'LI') { setStatus('Pehle item par level change nahi ho sakta'); return false; }
  const sel = window.getSelection();
  const range = sel && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
  const wantUl = li.parentElement && li.parentElement.tagName === 'UL';
  let sub = null;
  Array.from(prev.children).forEach((c) => {
    if (wantUl ? c.tagName === 'UL' : c.tagName === 'OL') sub = c;
  });
  if (!sub) {
    sub = document.createElement(wantUl ? 'ul' : 'ol');
    prev.appendChild(sub);
  }
  sub.appendChild(li);
  ensureMlRoot(li);
  restoreRangeIn(range, li);
  refreshListMarkers();
  afterEdit();
  setStatus('List level neeche (Tab)');
  return true;
}
function mlPromote(li) {
  const list = li.parentElement;
  if (!list || (list.tagName !== 'OL' && list.tagName !== 'UL')) return false;
  const holder = list.parentElement;
  if (!holder || holder.tagName !== 'LI') { setStatus('Yeh item pehle se top level par hai'); return false; }
  const sel = window.getSelection();
  const range = sel && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
  const parentList = holder.parentElement;
  if (!parentList) return false;
  parentList.insertBefore(li, holder.nextSibling);
  if (!list.children.length) list.remove();
  restoreRangeIn(range, li);
  refreshListMarkers();
  afterEdit();
  setStatus('List level upar (Shift+Tab)');
  return true;
}
function toggleMultilevel(preset) {
  const want = (typeof preset === 'string' && ML_PRESETS[preset]) ? preset : null;
  ensureEditorSel();
  const sel = window.getSelection();
  let root = findListRoot(sel && sel.anchorNode);
  // Bina preset ke: agar pehle se multilevel hai to band karo (Word jaisa toggle)
  if (root && !want && root.hasAttribute('data-ml')) {
    root.removeAttribute('data-ml');
    Array.from(root.querySelectorAll('li')).forEach((li) => li.style.removeProperty('--mk'));
    afterEdit();
    setStatus('Multilevel list band');
    return;
  }
  if (!root) {
    document.execCommand('insertOrderedList');
    const sel2 = window.getSelection();
    root = findListRoot(sel2 && sel2.anchorNode);
  }
  if (!root) { setStatus('Multilevel list ke liye text select karo'); return; }
  if (root.tagName === 'UL') root = ulToOl(root);
  const key = want || mlPreset;
  root.setAttribute('data-ml', key);
  mlPreset = key;
  refreshListMarkers();
  afterEdit();
  setStatus('Multilevel list on — ' + (ML_LABELS[key] || key));
}

/* ---------------- Multilevel gallery popup (Word jaisa) ---------------- */
let mlMenuEl = null;
let mlAnchor = null;
function closeMLMenu() {
  if (mlMenuEl) mlMenuEl.classList.add('hidden');
}
function showMLMenu(anchor, atX, atY) {
  mlAnchor = anchor || null;
  if (!mlMenuEl) {
    mlMenuEl = document.createElement('div');
    mlMenuEl.id = 'mlMenu';
    mlMenuEl.className = 'ctx-menu hidden';
    mlMenuEl.setAttribute('role', 'menu');
    document.body.appendChild(mlMenuEl);
    mlMenuEl.addEventListener('mousedown', (e) => { e.preventDefault(); });
    mlMenuEl.addEventListener('click', (e) => {
      const item = e.target.closest('.ctx-item');
      if (!item || !item.dataset.ml) return;
      closeMLMenu();
      restoreSel();
      toggleMultilevel(item.dataset.ml);
    });
    document.addEventListener('mousedown', (e) => {
      if (!mlMenuEl || mlMenuEl.classList.contains('hidden')) return;
      if (mlMenuEl.contains(e.target)) return;
      if (mlAnchor && mlAnchor.contains && mlAnchor.contains(e.target)) return;
      closeMLMenu();
    }, true);
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeMLMenu(); });
    window.addEventListener('resize', closeMLMenu);
    document.addEventListener('scroll', () => { if (mlMenuEl && !mlMenuEl.classList.contains('hidden')) closeMLMenu(); }, true);
  }
  const m = mlMenuEl;
  m.innerHTML = '';
  const head = document.createElement('div');
  head.className = 'ctx-head';
  head.textContent = 'Multilevel List';
  m.appendChild(head);
  ['hindi', 'default', 'brackets', 'letters'].forEach((key) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'ctx-item';
    b.dataset.ml = key;
    b.setAttribute('role', 'menuitem');
    const ic = document.createElement('span');
    ic.className = 'ci';
    ic.textContent = '≡';
    const tx = document.createElement('span');
    tx.className = 'cl';
    tx.textContent = ML_LABELS[key] || key;
    const pv = document.createElement('span');
    pv.className = 'kbd';
    pv.textContent = mlMarkerOf(key, 0, 1) + ' ' + mlMarkerOf(key, 0, 2) + ' ' + mlMarkerOf(key, 0, 3);
    b.appendChild(ic); b.appendChild(tx); b.appendChild(pv);
    if ((root2Attr() === key) || (!root2Attr() && key === mlPreset)) b.style.background = '#e8f1fc';
    m.appendChild(b);
  });
  m.classList.remove('hidden');
  m.style.left = '-9999px';
  m.style.top = '-9999px';
  const mw = m.offsetWidth;
  const mh = m.offsetHeight;
  let left;
  let top;
  if (anchor) {
    const r = anchor.getBoundingClientRect();
    left = r.left;
    top = r.bottom + 4;
  } else {
    left = atX || 20;
    top = atY || 20;
  }
  if (left + mw + 6 > window.innerWidth) left = Math.max(6, window.innerWidth - mw - 6);
  if (top + mh + 6 > window.innerHeight) top = Math.max(6, (anchor ? anchor.getBoundingClientRect().top - mh - 4 : 20));
  m.style.left = Math.max(6, left) + 'px';
  m.style.top = Math.max(6, top) + 'px';
}
// Gallery me current list ka preset highlight karne ke liye
function root2Attr() {
  try {
    const s = window.getSelection();
    const root = findListRoot(s && s.anchorNode);
    return root ? root.getAttribute('data-ml') : null;
  } catch (e) { return null; }
}
function applyBlockShading(color) {
  eachSelectedBlock((b) => { b.style.backgroundColor = color; });
  afterEdit();
}
function bordersModal() {
  openModal('Paragraph Borders', '' +
    '<div class="row">' +
    '<label>Position<select id="bdPos"><option value="box">Box</option><option value="bottom">Bottom</option><option value="top">Top</option><option value="all">All sides</option><option value="none">None</option></select></label>' +
    '<label>Style<select id="bdStyle"><option value="solid">Solid</option><option value="dashed">Dashed</option><option value="dotted">Dotted</option><option value="double">Double</option></select></label>' +
    '</div>' +
    '<div class="row">' +
    '<label>Width<select id="bdWidth"><option value="1">1 px</option><option value="2">2 px</option><option value="3">3 px</option><option value="4">4 px</option></select></label>' +
    '<label>Color<input type="color" id="bdColor" value="#1b6ec2"></label>' +
    '</div>',
    [{ label: 'Cancel' }, { label: 'Apply', primary: true, onClick: () => {
      const pos = $('#bdPos').value, st = $('#bdStyle').value, w = $('#bdWidth').value, color = $('#bdColor').value;
      eachSelectedBlock((b) => {
        if (pos === 'none') { b.style.border = ''; return; }
        if (pos === 'box' || pos === 'all') b.style.border = w + 'px ' + st + ' ' + color;
        else if (pos === 'bottom') b.style.borderBottom = w + 'px ' + st + ' ' + color;
        else b.style.borderTop = w + 'px ' + st + ' ' + color;
      });
      afterEdit();
    } }]);
}
function sortSelection(desc) {
  const blocks = selectedBlocks().filter((b) => /^(P|LI|H[1-6])$/.test(b.tagName));
  if (blocks.length < 2) { setStatus('Sort ke liye kam se kam 2 paragraphs/lines select karo'); return; }
  const parent = blocks[0].parentNode;
  if (!blocks.every((b) => b.parentNode === parent)) { setStatus('Ek hi list/paragraph group select karo'); return; }
  const sorted = blocks.slice().sort((a, b) =>
    (a.innerText || '').localeCompare(b.innerText || '', 'hi', { sensitivity: 'base' }));
  if (desc) sorted.reverse();
  const markers = blocks.map((b) => {
    const m = document.createComment('sort');
    parent.insertBefore(m, b);
    return m;
  });
  sorted.forEach((el, i) => markers[i].parentNode.insertBefore(el, markers[i]));
  markers.forEach((m) => m.remove());
  afterEdit();
  setStatus('Sorted ' + sorted.length + ' item(s)');
}
function setBlockSpacing(where, pt) {
  eachSelectedBlock((b) => { b.style[where] = pt + 'px'; });
  afterEdit();
}
function toggleMarks() {
  editor.classList.toggle('show-marks');
  const on = editor.classList.contains('show-marks');
  const a = $('#btnShowMarks'), b = $('#btnViewMarks');
  if (a) a.classList.toggle('on', on);
  if (b) b.classList.toggle('on', on);
  setStatus(on ? 'Formatting marks ON' : 'Formatting marks OFF');
}


/* ---------------- pages / shapes / charts ---------------- */
function hexToRgba(hex, a) {
  const h = String(hex || '#1b6ec2').replace('#', '');
  const n = h.length === 3 ? h.split('').map((c) => c + c).join('') : h;
  const r = parseInt(n.slice(0, 2), 16) || 27;
  const g = parseInt(n.slice(2, 4), 16) || 110;
  const b = parseInt(n.slice(4, 6), 16) || 194;
  return 'rgba(' + r + ',' + g + ',' + b + ',' + a + ')';
}
function insertCoverPage() {
  const title = $('#docTitle').textContent || 'Document Title';
  const date = new Date().toLocaleDateString('en-IN', { day: '2-digit', month: 'long', year: 'numeric' });
  insertAtStart('<div class="doc-cover" contenteditable="true">' +
    '<h1>' + escapeHtml(title) + '</h1>' +
    '<p class="doc-cover-sub">Subtitle yahan likho</p>' +
    '<p class="doc-cover-author">Author Name</p>' +
    '<p class="doc-cover-meta">' + escapeHtml(date) + '</p></div>' +
    '<div class="page-break"></div><p><br></p>');
  setStatus('Cover page insert ho gaya');
}
function insertBlankPage() {
  insertHtmlAtCursor('<div class="page-break"></div><p><br></p>');
  setStatus('Blank page insert ho gayi');
}
function insertShape(type, color) {
  color = color || ($('#inkColor') ? $('#inkColor').value : '#1b6ec2');
  let style = 'display:inline-flex;align-items:center;justify-content:center;text-align:center;vertical-align:middle;padding:8px;box-sizing:border-box;color:#111;min-width:80px;min-height:48px;resize:both;overflow:hidden;';
  if (type === 'triangle') {
    style = 'display:inline-flex;align-items:flex-start;justify-content:center;text-align:center;vertical-align:middle;padding:28px 12px 8px 12px;box-sizing:border-box;color:#fff;min-width:140px;min-height:120px;resize:both;overflow:hidden;background:' + color + ';clip-path:polygon(50% 0%,0% 100%,100% 100%);';
  } else if (type === 'arrow' || type === 'star') {
    style += 'background:' + color + ';color:#fff;resize:both;overflow:hidden;';
  } else {
    style += 'background:' + hexToRgba(color, 0.22) + ';border:2px solid ' + color + ';';
  }
  insertHtmlAtCursor('<span class="doc-shape ' + type + '" contenteditable="true" draggable="true" style="' + style + '">Text</span>&nbsp;');
}
function shapesModal() {
  openModal('Insert Shape', '' +
    '<div class="row">' +
    '<label>Shape<select id="shapeType">' +
    '<option value="rect">Rectangle</option><option value="round">Rounded rectangle</option>' +
    '<option value="circle">Circle</option><option value="triangle">Triangle</option>' +
    '<option value="arrow">Arrow</option><option value="star">Star</option></select></label>' +
    '<label>Color<input type="color" id="shapeColor" value="#1b6ec2"></label>' +
    '</div><p class="hint-text">Shape document me inline insert hogi.</p>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      insertShape($('#shapeType').value, $('#shapeColor').value);
    } }]);
}
function buildChartSvg(type, title, labels, values, color) {
  const W = 560, H = 320, LEFT = 48, TOP = 36, RIGHT = 20, BOTTOM = 52;
  const plotW = W - LEFT - RIGHT, plotH = H - TOP - BOTTOM;
  const max = Math.max.apply(null, values.concat([1]));
  const safe = (s) => String(s).replace(/[<>&"']/g, (c) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;', "'": '&#39;' }[c]));
  let body = '';
  if (type === 'pie') {
    const cx = W / 2, cy = TOP + plotH / 2, r = Math.min(plotW, plotH) / 2 - 8;
    const total = values.reduce((a, b) => a + b, 0) || 1;
    const colors = ['#1b6ec2', '#22a06b', '#f59e0b', '#7c3aed', '#ef4444', '#0891b2', '#84cc16', '#e11d48'];
    let angle = -Math.PI / 2;
    values.forEach((v, i) => {
      const slice = (v / total) * Math.PI * 2;
      const x1 = cx + r * Math.cos(angle), y1 = cy + r * Math.sin(angle);
      const x2 = cx + r * Math.cos(angle + slice), y2 = cy + r * Math.sin(angle + slice);
      const large = slice > Math.PI ? 1 : 0;
      body += '<path d="M' + cx + ',' + cy + ' L' + x1 + ',' + y1 + ' A' + r + ',' + r + ' 0 ' + large + ' 1 ' + x2 + ',' + y2 + ' Z" fill="' + colors[i % colors.length] + '"></path>';
      angle += slice;
    });
    body += '<text x="' + cx + '" y="' + (H - 14) + '" text-anchor="middle" font-size="12" fill="#64748b">' + safe(labels.join(' · ')) + '</text>';
  } else if (type === 'line') {
    const step = values.length > 1 ? plotW / (values.length - 1) : plotW;
    const pts = values.map((v, i) => {
      const x = LEFT + i * step;
      const y = TOP + plotH - (v / max) * plotH;
      return [x, y];
    });
    body += '<polyline fill="none" stroke="' + color + '" stroke-width="3" points="' + pts.map((p) => p[0] + ',' + p[1]).join(' ') + '"></polyline>';
    pts.forEach((p, i) => {
      body += '<circle cx="' + p[0] + '" cy="' + p[1] + '" r="4" fill="' + color + '"></circle>';
      body += '<text x="' + p[0] + '" y="' + (H - 24) + '" text-anchor="middle" font-size="11" fill="#475569">' + safe(labels[i] || '') + '</text>';
    });
  } else {
    const n = values.length || 1;
    const slot = plotW / n;
    const bw = slot * 0.58;
    values.forEach((v, i) => {
      const h = (v / max) * plotH;
      const x = LEFT + i * slot + (slot - bw) / 2;
      const y = TOP + plotH - h;
      body += '<rect x="' + x + '" y="' + y + '" width="' + bw + '" height="' + h + '" rx="4" fill="' + color + '"></rect>';
      body += '<text x="' + (x + bw / 2) + '" y="' + (y - 6) + '" text-anchor="middle" font-size="11" fill="#334155">' + safe(String(v)) + '</text>';
      body += '<text x="' + (x + bw / 2) + '" y="' + (H - 24) + '" text-anchor="middle" font-size="11" fill="#475569">' + safe(labels[i] || '') + '</text>';
    });
  }
  return '<svg class="doc-chart" viewBox="0 0 ' + W + ' ' + H + '" width="100%" height="100%" preserveAspectRatio="xMidYMid meet" xmlns="http://www.w3.org/2000/svg">' +
    '<rect x="0" y="0" width="' + W + '" height="' + H + '" fill="transparent"></rect>' +
    '<text x="' + (W / 2) + '" y="22" text-anchor="middle" font-size="15" font-weight="600" fill="#0f172a">' + safe(title) + '</text>' +
    body + '</svg>';
}
function chartModal() {
  openModal('Insert Chart', '' +
    '<div class="row">' +
    '<label>Type<select id="chartType"><option value="bar">Column</option><option value="line">Line</option><option value="pie">Pie</option></select></label>' +
    '<label>Color<input type="color" id="chartColor" value="#1b6ec2"></label>' +
    '</div>' +
    '<label>Chart title<input type="text" id="chartTitle" value="Sales Report"></label>' +
    '<label>Labels (comma separated)<input type="text" id="chartLabels" value="Jan, Feb, Mar, Apr"></label>' +
    '<label>Values (comma separated)<input type="text" id="chartValues" value="12, 19, 8, 23"></label>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const type = $('#chartType').value;
      const labels = ($('#chartLabels').value || '').split(',').map((s) => s.trim()).filter(Boolean);
      const values = ($('#chartValues').value || '').split(',').map((s) => parseFloat(s)).filter((n) => !isNaN(n));
      if (!values.length) { setStatus('Values sahi daalo'); return; }
      const svg = buildChartSvg(type, $('#chartTitle').value || 'Chart', labels, values, $('#chartColor').value);
      insertHtmlAtCursor('<div class="doc-chart-wrap" contenteditable="false" draggable="true" style="display:inline-block; resize:both; overflow:auto; max-width:100%; min-width:200px; min-height:120px;">' + svg + '</div><p><br></p>');
    } }]);
}
function smartArtModal() {
  openModal('Insert SmartArt', '' +
    '<label>Items (ek line me ek item)<textarea id="saItems">Plan\nDesign\nBuild\nLaunch</textarea></label>' +
    '<label>Layout<select id="saLayout"><option value="list">Vertical list</option><option value="cycle">Cycle</option></select></label>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const items = ($('#saItems').value || '').split(/\n+/).map((s) => s.trim()).filter(Boolean);
      if (!items.length) return;
      const layout = $('#saLayout').value;
      let inner = '<div class="doc-smartart">';
      items.forEach((t, i) => {
        if (i) inner += '<div class="sa-arrow">' + (layout === 'cycle' ? '↻' : '↓') + '</div>';
        inner += '<div class="sa-item" contenteditable="true">' + escapeHtml(t) + '</div>';
      });
      inner += '</div>';
      const html = '<div class="smartart-wrap" contenteditable="true" style="display:inline-block; resize:both; overflow:auto; min-width:200px; max-width:100%; vertical-align:top; outline:none;">' + inner + '</div><p><br></p>';
      insertHtmlAtCursor(html);
    } }]);
}
function insertTextBox() {
  insertHtmlAtCursor('<div class="doc-textbox" contenteditable="true">Yahan text likho…</div><p><br></p>');
  setStatus('Text box insert ho gaya');
}
function wordArtModal() {
  openModal('Insert WordArt', '' +
    '<label>Text<input type="text" id="waText" value="Docs Editor"></label>' +
    '<label>Style<select id="waStyle"><option value="">Gradient</option><option value="wa-outline">Outline</option><option value="wa-shadow">Shadow</option></select></label>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const t = $('#waText').value || 'WordArt';
      insertHtmlAtCursor('<span class="doc-wordart ' + $('#waStyle').value + '">' + escapeHtml(t) + '</span>&nbsp;');
    } }]);
}
function applyDropCap() {
  const sel = window.getSelection();
  const block = (sel && blockAt(sel.anchorNode)) || (selectedBlocks()[0]);
  if (!block) { setStatus('Paragraph par cursor rakho'); return; }
  if (block.querySelector('.doc-dropcap')) { setStatus('Is paragraph me drop cap lag chuka hai'); return; }
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT, null);
  let node = null;
  while (walker.nextNode()) {
    if ((walker.currentNode.nodeValue || '').trim()) { node = walker.currentNode; break; }
  }
  if (!node) { setStatus('Paragraph khaali hai'); return; }
  const value = node.nodeValue;
  const idx = value.search(/\S/);
  if (idx < 0) return;
  const ch = value[idx];
  const before = value.slice(0, idx);
  const after = value.slice(idx + 1);
  const span = document.createElement('span');
  span.className = 'doc-dropcap';
  span.textContent = ch;
  node.nodeValue = before;
  const afterNode = document.createTextNode(after);
  const parent = node.parentNode;
  parent.insertBefore(span, node.nextSibling);
  parent.insertBefore(afterNode, span.nextSibling);
  afterEdit();
  setStatus('Drop cap applied');
}
function signatureModal() {
  openModal('Insert Signature Line', '' +
    '<div class="row"><label>Name<input type="text" id="sigName" value="Author Name"></label>' +
    '<label>Title<input type="text" id="sigTitle" placeholder="Designation"></label></div>' +
    '<label>Email / phone<input type="text" id="sigMeta" placeholder="email@example.com"></label>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      insertHtmlAtCursor('<div class="doc-signature"><div class="sig-line"></div>' +
        '<div class="sig-name">' + escapeHtml($('#sigName').value) + '</div>' +
        '<div class="sig-meta">' + escapeHtml($('#sigTitle').value) + '</div>' +
        '<div class="sig-meta">' + escapeHtml($('#sigMeta').value) + '</div></div><p><br></p>');
    } }]);
}
function quickPartsModal() {
  openModal('Quick Parts / Field', '' +
    '<label>Field<select id="qpField">' +
    '<option value="date">Current date</option><option value="title">Document title</option>' +
    '<option value="filename">File name</option><option value="wordcount">Word count</option>' +
    '<option value="page">Page number</option></select></label>' +
    '<p class="hint-text">Field document me insert ho jaayega.</p>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const f = $('#qpField').value;
      let text = '';
      if (f === 'date') text = new Date().toLocaleDateString('en-IN', { day: '2-digit', month: 'long', year: 'numeric' });
      else if (f === 'title') text = $('#docTitle').textContent;
      else if (f === 'filename') text = currentPath ? currentPath.split(/[\\/]/).pop() : 'Untitled Document';
      else if (f === 'wordcount') text = String($('#stWords').textContent || '0');
      else text = '1';
      insertHtmlAtCursor('<span class="doc-field" data-field="' + f + '">' + escapeHtml(text) + '</span>&nbsp;');
      refreshFields();
    } }]);
}
function equationModal() {
  const quick = ['x²', 'x₂', '√x', '∑', '∫', 'π', 'α', 'β', '≤', '≥', '≠', '∞', '±', '≈'];
  openModal('Insert Equation', '' +
    '<label>Equation<input type="text" id="eqText" placeholder="e.g. E = mc²"></label>' +
    '<div class="row" style="flex-wrap:wrap">' + quick.map((q) => '<button class="mbtn" data-eq="' + q + '">' + q + '</button>').join('') + '</div>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const t = $('#eqText').value || 'E = mc²';
      insertHtmlAtCursor('<span class="doc-equation">' + escapeHtml(t) + '</span>&nbsp;');
    } }], () => {
      $$('#modalBody [data-eq]').forEach((b) => { b.onclick = () => { $('#eqText').value += b.dataset.eq; $('#eqText').focus(); }; });
    });
}
function insertPageNumber() {
  let footer = editor.querySelector('.doc-footer');
  if (!footer) {
    footer = document.createElement('div');
    footer.className = 'doc-footer';
    footer.contentEditable = 'true';
    editor.appendChild(footer);
  }
  footer.innerHTML = 'Page <span class="doc-field" data-field="page">1</span> of <span class="doc-field" data-field="pages">1</span>';
  refreshFields();
  afterEdit();
  setStatus('Page number insert ho gaya');
}
function pageEstimate() {
  const pageH = parseFloat(getComputedStyle(document.documentElement).getPropertyValue('--page-h')) || 1123;
  const rect = editor.getBoundingClientRect();
  const y = (window.innerHeight / 2) - rect.top;
  return Math.max(1, Math.min(999, Math.ceil(y / pageH)));
}
function refreshFields() {
  const pages = $('#stPages') ? ($('#stPages').textContent || '1') : '1';
  const page = pageEstimate();
  $$('.doc-field[data-field="page"]', editor).forEach((el) => { el.textContent = String(page); });
  $$('.doc-field[data-field="pages"]', editor).forEach((el) => { el.textContent = String(pages); });
  $$('.doc-field[data-field="wordcount"]', editor).forEach((el) => { el.textContent = String($('#stWords').textContent || '0'); });
}

/* ---------------- bookmarks / cross-ref / TOC ---------------- */
function ensureHeadingIds() {
  $$('h1,h2,h3,h4', editor).filter((h) => !h.closest('.doc-toc')).forEach((h, i) => {
    if (!h.id) h.id = 'doc-heading-' + (i + 1);
  });
}
function headingList() {
  ensureHeadingIds();
  return $$('h1,h2,h3,h4', editor).filter((h) => !h.closest('.doc-toc'))
    .map((h) => ({ id: h.id, text: h.innerText || h.textContent, level: +h.tagName.slice(1) }));
}
function bookmarkList() {
  return $$('.doc-bookmark', editor).map((b) => ({ id: b.id || b.getAttribute('name') || '', text: b.innerText || b.textContent || b.getAttribute('name') || 'Bookmark' }));
}
function bookmarkModal() {
  const selected = hasEditorSelection() ? window.getSelection().toString() : '';
  const savedBookmarkRange = hasEditorSelection() ? window.getSelection().getRangeAt(0).cloneRange() : null;
  openModal('Insert Bookmark', '<label>Name<input type="text" id="bmName" value="' + escapeHtml(selected || 'Bookmark1') + '"></label>' +
    '<p class="hint-text">Bookmark ka use cross-reference aur navigation me hota hai.</p>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const name = ($('#bmName').value || 'Bookmark1').trim().replace(/\s+/g, '_');
      const id = 'bm-' + name.replace(/[^\w-]/g, '');
      if (savedBookmarkRange) {
        const range = savedBookmarkRange;
        const a = document.createElement('a');
        a.className = 'doc-bookmark';
        a.id = id;
        a.setAttribute('name', name);
        try { range.surroundContents(a); }
        catch (e) { const frag = range.extractContents(); a.appendChild(frag); range.insertNode(a); }
        afterEdit();
      } else {
        insertHtmlAtCursor('<span class="doc-bookmark" id="' + id + '">' + escapeHtml(name) + '</span>&nbsp;');
      }
      setStatus('Bookmark: ' + name);
    } }]);
}
function crossRefModal() {
  const headings = headingList();
  const bms = bookmarkList();
  if (!headings.length && !bms.length) { setStatus('Pehle heading ya bookmark banao'); return; }
  let options = '';
  headings.forEach((h) => { options += '<option value="' + h.id + '">' + escapeHtml(h.text) + ' (Heading)</option>'; });
  bms.forEach((b) => { options += '<option value="' + b.id + '">' + escapeHtml(b.text) + ' (Bookmark)</option>'; });
  openModal('Insert Cross-reference', '<label>Reference<select id="xrefTarget">' + options + '</select></label>' +
    '<p class="hint-text">Selected heading/bookmark ka clickable reference insert hoga.</p>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const id = $('#xrefTarget').value;
      const text = (($('#xrefTarget').selectedOptions[0] || {}).textContent || 'Reference').replace(/ \((Heading|Bookmark)\)$/, '');
      insertHtmlAtCursor('<a href="#' + id + '" class="doc-xref">' + escapeHtml(text) + '</a>&nbsp;');
    } }]);
}
function tocHtml() {
  const heads = headingList();
  if (!heads.length) return '';
  const items = heads.map((h) =>
    '<p class="toc-item toc-h' + h.level + '"><a href="#' + h.id + '">' + escapeHtml(h.text) + '</a></p>').join('');
  return '<div class="doc-toc" contenteditable="false"><p class="toc-head">Contents</p>' + items + '</div>';
}
function insertTOC() {
  const html = tocHtml();
  if (!html) { setStatus('TOC ke liye pehle headings (H1–H4) banao'); return; }
  insertHtmlAtCursor(html + '<p><br></p>');
  setStatus('Table of Contents insert ho gaya');
}
function updateTOC() {
  const heads = headingList();
  if (!heads.length) { setStatus('Koi heading nahi mili'); return; }
  const items = heads.map((h) =>
    '<p class="toc-item toc-h' + h.level + '"><a href="#' + h.id + '">' + escapeHtml(h.text) + '</a></p>').join('');
  const boxes = $$('.doc-toc', editor);
  if (!boxes.length) { setStatus('Pehle TOC insert karo'); return; }
  boxes.forEach((b) => { b.innerHTML = '<p class="toc-head">Contents</p>' + items; });
  afterEdit();
  setStatus('TOC update ho gaya');
}
function removeTOC() {
  const boxes = $$('.doc-toc', editor);
  if (!boxes.length) return;
  boxes.forEach((b) => b.remove());
  afterEdit();
  setStatus('TOC remove ho gaya');
}
function captionsList() {
  return $$('.doc-caption', editor).map((c) => c.innerText || c.textContent || '');
}
function captionModal() {
  const count = $$('.doc-caption', editor).length + 1;
  openModal('Insert Caption', '' +
    '<div class="row"><label>Label<select id="capLabel"><option>Figure</option><option>Table</option><option>Equation</option></select></label>' +
    '<label>Number<input type="number" id="capNum" min="1" value="' + count + '"></label></div>' +
    '<label>Caption text<input type="text" id="capText" placeholder="Caption yahan likho"></label>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const label = $('#capLabel').value;
      const n = $('#capNum').value || count;
      const text = $('#capText').value || 'Caption';
      insertHtmlAtCursor('<p class="doc-caption">' + escapeHtml(label + ' ' + n + ': ' + text) + '</p>');
    } }]);
}
function insertTableOfFigures() {
  const caps = captionsList();
  if (!caps.length) { setStatus('Pehle captions insert karo'); return; }
  const items = caps.map((c) => '<p class="toc-item">' + escapeHtml(c) + '</p>').join('');
  insertHtmlAtCursor('<div class="doc-tof" contenteditable="false"><p class="toc-head">Table of Figures</p>' + items + '</div><p><br></p>');
}

/* ---------------- notes / citations / index ---------------- */
function insertNote(kind) {
  const foot = kind === 'foot';
  openModal(foot ? 'Insert Footnote' : 'Insert Endnote',
    '<label>Note text<textarea id="noteText" placeholder="Note yahan likho…"></textarea></label>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const text = $('#noteText').value || 'Note';
      const n = $$('.doc-noteref[data-kind="' + kind + '"]', editor).length + 1;
      const ref = document.createElement('span');
      ref.className = 'doc-noteref';
      ref.dataset.kind = kind;
      ref.style.cssText = 'vertical-align:super;font-size:.75em;color:#155a9e;font-weight:700';
      ref.textContent = String(n);
      insertNodeAtCursor(ref);
      let box = editor.querySelector(foot ? '.doc-footnotes' : '.doc-endnotes');
      if (!box) {
        box = document.createElement('div');
        box.className = foot ? 'doc-footnotes' : 'doc-endnotes';
        editor.appendChild(box);
      }
      box.insertAdjacentHTML('beforeend', '<p class="doc-note"><sup>' + n + '</sup> ' + escapeHtml(text) + '</p>');
      afterEdit();
      setStatus((foot ? 'Footnote' : 'Endnote') + ' ' + n + ' insert ho gaya');
    } }], () => setTimeout(() => $('#noteText').focus(), 30));
}
function citationModal() {
  openModal('Insert Citation', '' +
    '<label>Author<input type="text" id="citAuthor" placeholder="Author name"></label>' +
    '<div class="row"><label>Year<input type="text" id="citYear" placeholder="2026"></label>' +
    '<label>Title<input type="text" id="citTitle" placeholder="Book/article title"></label></div>' +
    '<label>Source / publisher<input type="text" id="citSource" placeholder="Publisher"></label>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const author = $('#citAuthor').value || 'Author';
      const year = $('#citYear').value || '';
      const title = $('#citTitle').value || '';
      const source = $('#citSource').value || '';
      const item = { author: author, year: year, title: title, source: source };
      if (!citations.some((c) => c.author === author && c.year === year && c.title === title)) citations.push(item);
      insertHtmlAtCursor('<span class="doc-citation">(' + escapeHtml(author) + (year ? ', ' + escapeHtml(year) : '') + ')</span>&nbsp;');
      afterEdit();
    } }]);
}
function insertBibliography() {
  if (!citations.length) { setStatus('Pehle citation insert karo'); return; }
  const sorted = citations.slice().sort((a, b) => (a.author || '').localeCompare(b.author || '', 'hi'));
  const items = sorted.map((c) =>
    '<p class="bib-item">' + escapeHtml(c.author) + (c.year ? ' (' + escapeHtml(c.year) + ')' : '') +
    (c.title ? '. <i>' + escapeHtml(c.title) + '</i>' : '') + (c.source ? '. ' + escapeHtml(c.source) : '') + '.</p>').join('');
  insertHtmlAtCursor('<div class="doc-bibliography" contenteditable="false"><p class="bib-head">Bibliography</p>' + items + '</div><p><br></p>');
  setStatus('Bibliography insert ho gayi');
}
function markIndexEntry() {
  if (!hasEditorSelection()) { setStatus('Index entry ke liye text select karo'); return; }
  const term = window.getSelection().toString().trim();
  if (!term) return;
  const savedIndexRange = window.getSelection().getRangeAt(0).cloneRange();
  openModal('Mark Index Entry', '<label>Term<input type="text" id="idxTerm" value="' + escapeHtml(term) + '"></label>' +
    '<p class="hint-text">Selected text index entry ke roop me mark hoga.</p>',
    [{ label: 'Cancel' }, { label: 'Mark', primary: true, onClick: () => {
      const t = $('#idxTerm').value || term;
      const range = savedIndexRange;
      const span = document.createElement('span');
      span.className = 'doc-index-entry';
      span.dataset.term = t;
      try { range.surroundContents(span); }
      catch (e) { const frag = range.extractContents(); span.appendChild(frag); range.insertNode(span); }
      afterEdit();
      setStatus('Index entry mark ho gayi');
    } }]);
}
function insertIndex() {
  const entries = $$('.doc-index-entry', editor).map((e) => e.dataset.term || e.innerText || '').filter(Boolean);
  if (!entries.length) { setStatus('Pehle index entries mark karo'); return; }
  const uniq = Array.from(new Set(entries)).sort((a, b) => a.localeCompare(b, 'hi'));
  const items = uniq.map((t) => '<p class="idx-item">' + escapeHtml(t) + ' … 1</p>').join('');
  insertHtmlAtCursor('<div class="doc-index" contenteditable="false"><p class="idx-head">Index</p>' + items + '</div><p><br></p>');
}

/* ---------------- mailings ---------------- */
function envelopeModal() {
  openModal('Envelopes', '' +
    '<label>Delivery address<textarea id="envTo" placeholder="Name\nAddress\nCity – PIN"></textarea></label>' +
    '<label>Return address<textarea id="envFrom" placeholder="Your name / address"></textarea></label>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const to = ($('#envTo').value || '').trim() || 'Recipient Name\nAddress\nCity – PIN';
      const from = ($('#envFrom').value || '').trim();
      insertHtmlAtCursor('<div class="doc-envelope"><div class="env-return">' + escapeHtml(from) + '</div>' +
        '<div class="env-to">' + escapeHtml(to) + '</div></div><div class="page-break"></div><p><br></p>');
    } }]);
}
function labelsModal() {
  openModal('Labels', '' +
    '<div class="row"><label>Rows<input type="number" id="lblRows" min="1" max="12" value="5"></label>' +
    '<label>Columns<input type="number" id="lblCols" min="1" max="6" value="2"></label></div>' +
    '<label>Label text<textarea id="lblText" placeholder="Name\nAddress\nCity – PIN"></textarea></label>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const rows = Math.max(1, Math.min(12, +$('#lblRows').value || 1));
      const cols = Math.max(1, Math.min(6, +$('#lblCols').value || 1));
      const text = ($('#lblText').value || '').trim() || 'Name\nAddress\nCity – PIN';
      let html = '<table class="doc-labels">';
      for (let r = 0; r < rows; r++) {
        html += '<tr>';
        for (let c = 0; c < cols; c++) html += '<td>' + escapeHtml(text) + '</td>';
        html += '</tr>';
      }
      html += '</table><p><br></p>';
      insertHtmlAtCursor(html);
    } }]);
}
function editRecipients() {
  const presets = ['Name | City | Address', 'Rahul Sharma | Delhi | 12 MG Road', 'Priya Verma | Lucknow | 5 Hazratganj'];
  const current = mergeRecipients.length
    ? mergeRecipients.map((r) => [r.Name || '', r.City || '', r.Address || ''].join(' | ')).join('\n')
    : presets.join('\n');
  openModal('Edit Recipient List', '<label>Recipients (Name | City | Address)<textarea id="recipientsText" style="min-height:130px">' + escapeHtml(current) + '</textarea></label>' +
    '<p class="hint-text">Har line ek recipient hai. Header line bhi rakh sakte ho.</p>',
    [{ label: 'Cancel' }, { label: 'Save', primary: true, onClick: () => {
      const lines = ($('#recipientsText').value || '').split(/\n+/).map((s) => s.trim()).filter(Boolean);
      const out = [];
      lines.forEach((line) => {
        if (/^name\s*\|/i.test(line)) return;
        const parts = line.split('|').map((s) => s.trim());
        out.push({ Name: parts[0] || '', City: parts[1] || '', Address: parts[2] || '' });
      });
      mergeRecipients = out;
      setStatus(mergeRecipients.length + ' recipient(s) save ho gaye');
    } }]);
}
function mergeFieldNames() {
  if (mergeRecipients.length) {
    const keys = [];
    mergeRecipients.forEach((r) => Object.keys(r).forEach((k) => { if (keys.indexOf(k) === -1) keys.push(k); }));
    return keys;
  }
  return ['Name', 'City', 'Address'];
}
function mergeFieldModal() {
  const names = mergeFieldNames();
  openModal('Insert Merge Field', '<label>Field<select id="mfName">' + names.map((n) => '<option>' + escapeHtml(n) + '</option>').join('') + '</select></label>' +
    '<p class="hint-text">Finish &amp; Merge par ye field recipient data se replace hoga.</p>',
    [{ label: 'Cancel' }, { label: 'Insert', primary: true, onClick: () => {
      const name = $('#mfName').value;
      insertHtmlAtCursor('<span class="doc-mergefield" contenteditable="false">«' + escapeHtml(name) + '»</span>&nbsp;');
    } }]);
}
function toggleHighlightMerge() {
  editor.classList.toggle('no-highlight-merge');
  const on = !editor.classList.contains('no-highlight-merge');
  $('#btnHighlightMerge').classList.toggle('on', on);
  setStatus(on ? 'Merge fields highlighted' : 'Merge fields normal');
}
function mergedHtmlFor(rec) {
  const box = document.createElement('div');
  box.innerHTML = editor.innerHTML;
  box.querySelectorAll('.doc-mergefield').forEach((el) => {
    const key = (el.textContent || '').replace(/[«»]/g, '').trim();
    el.textContent = rec[key] || '';
    el.className = '';
  });
  return box.innerHTML;
}
function previewMerge() {
  if (!mergeRecipients.length) { setStatus('Pehle recipients edit karo (Mailings → Recipients)'); return; }
  const rec = mergeRecipients[0];
  openModal('Preview Results', '<div class="hint-text">Recipient: <b>' + escapeHtml(rec.Name || '1') + '</b></div>' +
    '<div style="border:1px solid var(--line);border-radius:8px;padding:12px;max-height:320px;overflow:auto">' + mergedHtmlFor(rec) + '</div>',
    [{ label: 'Close', primary: true }]);
}
function finishMerge() {
  if (!mergeRecipients.length) { setStatus('Pehle recipients edit karo (Mailings → Recipients)'); return; }
  if (!window.confirm('Document ko ' + mergeRecipients.length + ' recipient copies me merge karna hai? Current content replace ho jaayega.')) return;
  const parts = mergeRecipients.map((rec) => mergedHtmlFor(rec));
  editor.innerHTML = parts.join('<div class="page-break"></div>');
  afterEdit();
  setStatus('Merge complete — ' + mergeRecipients.length + ' copies ban gayi');
}

/* ---------------- drawing pad ---------------- */
function openDrawPad() {
  openModal('Draw Pad', '' +
    '<div class="draw-wrap">' +
    '<div class="draw-tools">' +
    '<label>Color<input type="color" id="drawColor" value="' + escapeHtml($('#inkColor') ? $('#inkColor').value : '#1b6ec2') + '"></label>' +
    '<label>Pen<input type="range" id="drawSize" min="1" max="24" value="' + escapeHtml($('#inkSize') ? $('#inkSize').value : '4') + '"></label>' +
    '<button class="mbtn" id="drawClear">Clear</button>' +
    '</div>' +
    '<canvas id="drawCanvas"></canvas>' +
    '<p class="hint-text">Mouse/pen se drawing banao. Insert par ye image ban kar document me chali jaayegi.</p>' +
    '</div>',
    [{ label: 'Cancel' }, { label: 'Insert Drawing', primary: true, onClick: () => {
      const c = $('#drawCanvas');
      if (!c) return;
      const data = c.toDataURL('image/png');
      insertHtmlAtCursor('<img class="doc-ink" src="' + data + '" alt="Drawing" style="max-width:100%"><p><br></p>');
    } }], () => setTimeout(initDrawCanvas, 30));
}
function initDrawCanvas() {
  const c = $('#drawCanvas');
  if (!c) return;
  const rect = c.getBoundingClientRect();
  c.width = Math.max(320, Math.round(rect.width));
  c.height = Math.max(200, Math.round(rect.height));
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, c.width, c.height);
  let drawing = false, last = null;
  const pos = (e) => {
    const r = c.getBoundingClientRect();
    return { x: (e.clientX - r.left) * c.width / r.width, y: (e.clientY - r.top) * c.height / r.height };
  };
  const color = () => ($('#drawColor') ? $('#drawColor').value : '#1b6ec2');
  const size = () => +($('#drawSize') ? $('#drawSize').value : 4);
  c.onpointerdown = (e) => { drawing = true; last = pos(e); try { c.setPointerCapture(e.pointerId); } catch (x) {} };
  c.onpointermove = (e) => {
    if (!drawing) return;
    const p = pos(e);
    ctx.strokeStyle = color();
    ctx.lineWidth = size();
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(last.x, last.y);
    ctx.lineTo(p.x, p.y);
    ctx.stroke();
    last = p;
  };
  c.onpointerup = () => { drawing = false; };
  c.onpointerleave = () => { drawing = false; };
  const clear = $('#drawClear');
  if (clear) clear.onclick = () => { ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, c.width, c.height); };
}
function clearInk() {
  const inks = $$('img.doc-ink', editor);
  if (!inks.length) { setStatus('Koi drawing nahi mili'); return; }
  inks.forEach((i) => i.remove());
  afterEdit();
  setStatus(inks.length + ' drawing(s) remove ho gayi');
}

/* ---------------- table tools ---------------- */
function currentCell() {
  const sel = window.getSelection();
  let el = sel && sel.anchorNode;
  el = el && (el.nodeType === 1 ? el : el.parentElement);
  while (el && el !== editor) {
    if (el.tagName === 'TD' || el.tagName === 'TH') return el;
    el = el.parentElement;
  }
  return null;
}
function caretInCell(cell) {
  if (!cell) return;
  const r = document.createRange();
  const target = cell.firstChild && cell.firstChild.nodeType === 3 ? cell.firstChild : cell;
  if (target.nodeType === 3) r.setStart(target, target.textContent.length);
  else r.selectNodeContents(cell);
  r.collapse(true);
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(r);
  editor.focus();
  if (typeof saveSel === 'function') saveSel();
}
function tableRowAdd(above) {
  const cell = currentCell();
  if (!cell) { setStatus('Pehle table ke andar click karo'); return; }
  const row = cell.parentNode;
  const clone = row.cloneNode(true);
  Array.from(clone.children).forEach((c) => { c.innerHTML = '<br>'; });
  row.parentNode.insertBefore(clone, above ? row : row.nextSibling);
  afterEdit();
}
function tableColAdd(left) {
  const cell = currentCell();
  if (!cell) { setStatus('Pehle table ke andar click karo'); return; }
  const index = cell.cellIndex;
  const rows = Array.from(cell.closest('table').rows);
  rows.forEach((row) => {
    const ref = row.cells[index];
    if (!ref) return;
    const tag = ref.tagName === 'TH' ? 'th' : 'td';
    const nc = document.createElement(tag);
    nc.innerHTML = '<br>';
    row.insertBefore(nc, left ? ref : ref.nextSibling);
  });
  afterEdit();
}
function ctxTargetCells() {
  let cells = [];
  if (typeof selectedCells === 'function') {
    try { cells = selectedCells() || []; } catch (e) { cells = []; }
  }
  cells = cells.filter((c) => c && (c.tagName === 'TD' || c.tagName === 'TH'));
  const cell0 = currentCell();
  if (cell0) {
    const t0 = cell0.closest('table');
    cells = cells.filter((c) => c.closest('table') === t0);
  }
  if (cells.length) return cells;
  return cell0 ? [cell0] : [];
}
function tableDeleteRow() {
  const cells = ctxTargetCells();
  if (!cells.length) { setStatus('Pehle table ke andar click karo'); return; }
  const table = cells[0].closest('table');
  const rows = [];
  cells.forEach((c) => {
    const r = c.parentNode;
    if (r && rows.indexOf(r) < 0) rows.push(r);
  });
  rows.forEach((r) => r.remove());
  if (!table.rows.length) table.remove();
  afterEdit();
  setStatus(rows.length > 1 ? rows.length + ' rows delete ho gaye' : 'Row delete ho gaya');
}
function tableDeleteCol() {
  const cells = ctxTargetCells();
  if (!cells.length) { setStatus('Pehle table ke andar click karo'); return; }
  const table = cells[0].closest('table');
  const idxs = [];
  cells.forEach((c) => {
    const i = c.cellIndex;
    if (i >= 0 && idxs.indexOf(i) < 0) idxs.push(i);
  });
  idxs.sort((a, b) => b - a);
  idxs.forEach((i) => {
    Array.prototype.forEach.call(table.rows, (row) => {
      const cc = row.cells[i];
      if (cc) cc.remove();
    });
  });
  if (!table.querySelector('td, th')) table.remove();
  afterEdit();
  setStatus(idxs.length > 1 ? idxs.length + ' columns delete ho gaye' : 'Column delete ho gaya');
}
function tableDelete() {
  const cell = currentCell();
  if (!cell) { setStatus('Pehle table ke andar click karo'); return; }
  cell.closest('table').remove();
  afterEdit();
}

/* ---------------- Word-like table tools ---------------- */
function selectedCells() {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return [];
  if (sel.isCollapsed) {
    const c = currentCell();
    return c ? [c] : [];
  }
  const range = sel.getRangeAt(0);
  return $$('td, th', editor).filter((c) => {
    try { return range.intersectsNode(c); } catch (e) { return false; }
  });
}
function mergeCells() {
  const cells = selectedCells();
  if (cells.length < 2) { setStatus('Merge ke liye do ya zyada cells select karo'); return; }
  const table = cells[0].closest('table');
  if (!cells.every((c) => c.closest('table') === table)) { setStatus('Sirf ek table ke cells select karo'); return; }
  const rows = cells.map((c) => c.parentNode.rowIndex);
  const cols = cells.map((c) => c.cellIndex);
  const r1 = Math.min.apply(null, rows), r2 = Math.max.apply(null, rows);
  const c1 = Math.min.apply(null, cols), c2 = Math.max.apply(null, cols);
  if (r1 === r2 && c1 === c2) return;
  const ordered = cells.slice().sort((a, b) => (a.parentNode.rowIndex - b.parentNode.rowIndex) || (a.cellIndex - b.cellIndex));
  const first = table.rows[r1] && table.rows[r1].cells[c1];
  if (!first) { setStatus('Merge nahi ho paya'); return; }
  const content = ordered.map((c) => c.innerHTML).filter((h) => h && h !== '<br>' && h.replace(/<br\s*\/?>/g, '').trim() !== '');
  first.innerHTML = content.length ? content.join('<br>') : '<br>';
  first.rowSpan = r2 - r1 + 1;
  first.colSpan = c2 - c1 + 1;
  ordered.forEach((c) => { if (c !== first) c.remove(); });
  afterEdit();
  setStatus('Cells merge ho gaye');
}
function splitCell() {
  const cell = currentCell();
  if (!cell) { setStatus('Pehle table ke andar click karo'); return; }
  const rs = cell.rowSpan || 1, cs = cell.colSpan || 1;
  if (rs <= 1 && cs <= 1) { setStatus('Ye cell merged nahi hai'); return; }
  const table = cell.closest('table');
  const row = cell.parentNode;
  const rowIndex = row.rowIndex;
  const colIndex = cell.cellIndex;
  cell.removeAttribute('rowspan');
  cell.removeAttribute('colspan');
  const rowRef = cell.nextSibling;
  for (let i = 1; i < cs; i++) {
    const nc = document.createElement(cell.tagName);
    nc.innerHTML = '<br>';
    row.insertBefore(nc, rowRef);
  }
  for (let r = 1; r < rs; r++) {
    const tr = table.rows[rowIndex + r];
    if (!tr) continue;
    const ref = tr.cells[colIndex] || null;
    for (let c = 0; c < cs; c++) {
      const nc = document.createElement(cell.tagName);
      nc.innerHTML = '<br>';
      tr.insertBefore(nc, ref);
    }
  }
  afterEdit();
  setStatus('Cell split ho gaya');
}
// Word: "Split Table" (table break) — current row se table do hisso me split.
function splitTable() {
  const cell = currentCell();
  if (!cell) { setStatus('Pehle table ke andar click karo'); return; }
  const table = cell.closest('table');
  const row = cell.parentNode;
  const rows = Array.prototype.slice.call(table.rows);
  const idx = rows.indexOf(row);
  if (idx <= 0) { setStatus('Pahli row se table split nahi ho sakta — neeche wali row par click karo'); return; }
  const newTable = table.cloneNode(false);
  newTable.removeAttribute('id');
  const moved = rows.slice(idx);
  moved.forEach((r) => newTable.appendChild(r));
  table.parentNode.insertBefore(newTable, table.nextSibling);
  const firstCell = moved[0] && moved[0].cells[0];
  if (firstCell) caretInCell(firstCell);
  afterEdit();
  setStatus('Table split ho gaya — ' + idx + ' row upar, ' + moved.length + ' row neeche');
}
/* Word: right-click ▸ Select ▸ Cell / Column / Row / Table */
function selectCellList(cells) {
  if (!cells || !cells.length) return;
  const first = cells[0];
  const last = cells[cells.length - 1];
  const r = document.createRange();
  r.setStart(first, 0);
  r.setEnd(last, last.childNodes.length);
  const s = window.getSelection();
  s.removeAllRanges();
  s.addRange(r);
  saveSel();
}
function selectTableCell() {
  const c = currentCell();
  if (!c) { setStatus('Pehle table ke andar click karo'); return; }
  selectCellList([c]);
  setStatus('Cell select ho gaya');
}
function selectTableColumn() {
  const c = currentCell();
  if (!c) { setStatus('Pehle table ke andar click karo'); return; }
  const table = c.closest('table');
  const idx = c.cellIndex;
  const cells = [];
  Array.prototype.forEach.call(table.rows, (row) => {
    const cc = row.cells[idx];
    if (cc) cells.push(cc);
  });
  selectCellList(cells);
  setStatus('Column select ho gaya');
}
function selectTableRow() {
  const c = currentCell();
  if (!c) { setStatus('Pehle table ke andar click karo'); return; }
  selectCellList(Array.prototype.slice.call(c.parentNode.cells));
  setStatus('Row select ho gaya');
}
function selectWholeTable() {
  const c = currentCell();
  if (!c) { setStatus('Pehle table ke andar click karo'); return; }
  selectCellList(Array.prototype.slice.call(c.closest('table').querySelectorAll('td, th')));
  setStatus('Table select ho gaya');
}
function tablePropertiesModal() {
  const cell = currentCell();
  if (!cell) { setStatus('Pehle table ke andar click karo'); return; }
  const table = cell.closest('table');
  const rows = table.rows.length;
  const cols = table.rows[0] ? table.rows[0].cells.length : 0;
  openModal('Table Properties', '' +
    '<div class="row"><label>Width (%)<input type="number" id="tpWidth" min="20" max="100" step="5" value="100"></label>' +
    '<label>Alignment<select id="tpAlign"><option value="left">Left</option><option value="center">Center</option><option value="right">Right</option></select></label></div>' +
    '<div class="row"><label>Border width (px)<select id="tpBorderW"><option value="0">None</option><option value="1" selected>1 px</option><option value="2">2 px</option><option value="3">3 px</option></select></label>' +
    '<label>Border color<input type="color" id="tpBorderColor" value="#1f1f1f"></label></div>' +
    '<div class="row"><label>Cell shading<input type="color" id="tpShade" value="#ffffff"></label>' +
    '<label>Cell padding (px)<input type="number" id="tpPad" min="0" max="30" value="5"></label></div>' +
    '<p class="hint-text">Table: ' + rows + ' rows × ' + cols + ' columns. Word jaisa Table Grid style.</p>',
    [
      { label: 'Cancel' },
      { label: 'Apply', primary: true, onClick: () => {
        const w = Math.max(20, Math.min(100, +$('#tpWidth').value || 100));
        const align = $('#tpAlign').value;
        const bw = +$('#tpBorderW').value || 0;
        const bc = $('#tpBorderColor').value;
        const shade = $('#tpShade').value;
        const pad = Math.max(0, Math.min(30, +$('#tpPad').value || 0));
        table.style.width = w + '%';
        if (align === 'left') { table.style.marginLeft = '0'; table.style.marginRight = 'auto'; }
        else if (align === 'right') { table.style.marginLeft = 'auto'; table.style.marginRight = '0'; }
        else { table.style.marginLeft = 'auto'; table.style.marginRight = 'auto'; }
        table.style.border = bw ? bw + 'px solid ' + bc : 'none';
        $$('td, th', table).forEach((c) => {
          c.style.border = bw ? bw + 'px solid ' + bc : 'none';
          c.style.padding = pad + 'px 8px';
          c.style.backgroundColor = shade;
        });
        afterEdit();
        setStatus('Table properties apply ho gayi');
      } }
    ]);
}
function bindTableResize() {
  let drag = null;
  const nearBorder = (cell, clientX) => {
    if (!cell) return false;
    const r = cell.getBoundingClientRect();
    return Math.abs(clientX - r.right) <= 5;
  };
  editor.addEventListener('mousemove', (e) => {
    if (drag) return;
    const cell = e.target.closest && e.target.closest('td, th');
    editor.style.cursor = nearBorder(cell, e.clientX) ? 'col-resize' : '';
  });
  editor.addEventListener('mouseleave', () => { if (!drag) editor.style.cursor = ''; });
  editor.addEventListener('mousedown', (e) => {
    const cell = e.target.closest && e.target.closest('td, th');
    if (!cell || !nearBorder(cell, e.clientX)) return;
    e.preventDefault();
    const table = cell.closest('table');
    const col = cell.cellIndex;
    const scale = (editor.getBoundingClientRect().width / editor.offsetWidth) || 1;
    const firstRow = table.rows[0];
    if (!firstRow) return;
    const widths = Array.from(firstRow.cells).map((c) => c.getBoundingClientRect().width / scale);
    if (!widths[col + 1]) return;
    table.style.tableLayout = 'fixed';
    table.style.width = (table.getBoundingClientRect().width / scale) + 'px';
    Array.from(table.rows).forEach((row) => {
      Array.from(row.cells).forEach((c, i) => {
        if (i === col || i === col + 1) c.style.width = widths[i] + 'px';
      });
    });
    drag = { table, col, startX: e.clientX, scale, widths };
    document.body.classList.add('table-resizing');
  });
  document.addEventListener('mousemove', (e) => {
    if (!drag) return;
    const delta = (e.clientX - drag.startX) / drag.scale;
    const w1 = Math.max(28, drag.widths[drag.col] + delta);
    const w2 = Math.max(28, drag.widths[drag.col + 1] - delta);
    Array.from(drag.table.rows).forEach((row) => {
      if (row.cells[drag.col]) row.cells[drag.col].style.width = w1 + 'px';
      if (row.cells[drag.col + 1]) row.cells[drag.col + 1].style.width = w2 + 'px';
    });
  });
  document.addEventListener('mouseup', () => {
    if (!drag) return;
    drag = null;
    document.body.classList.remove('table-resizing');
    afterEdit();
    setStatus('Column width update ho gayi');
  });
}

/* ---------------- Word-style table move / resize handles ---------------- */
function tableFromNode(node) {
  let el = node && (node.nodeType === 1 ? node : node.parentElement);
  while (el && el !== editor) {
    if (el.tagName === 'TD' || el.tagName === 'TH') return el.closest ? el.closest('table') : null;
    el = el.parentElement;
  }
  return null;
}
function tableHandleContext() {
  let table = hoverTable && editor.contains(hoverTable) ? hoverTable : null;
  if (!table) {
    const cell = currentCell();
    if (cell) table = cell.closest('table');
  }
  if (!table && savedRange && editor.contains(savedRange.startContainer)) {
    table = tableFromNode(savedRange.startContainer);
  }
  if (!table || !editor.contains(table)) return null;
  const scale = Math.max(0.01, zoom / 100);
  const er = editor.getBoundingClientRect();
  const tr = table.getBoundingClientRect();
  if (!tr.width || !tr.height) return null;
  return {
    table, scale,
    left: (tr.left - er.left) / scale,
    top: (tr.top - er.top) / scale,
    width: tr.width / scale,
    height: tr.height / scale
  };
}
function positionTableHandles() {
  const mv = $('#tableMoveHandle'), rs = $('#tableResizeHandle');
  if (!mv || !rs) return;
  const body = document.body;
  const ctx = (body.classList.contains('read-mode') || body.classList.contains('web-layout'))
    ? null : tableHandleContext();
  if (!ctx) {
    mv.classList.add('hidden');
    rs.classList.add('hidden');
    return;
  }
  mv.classList.remove('hidden');
  rs.classList.remove('hidden');
  mv.style.left = ctx.left.toFixed(2) + 'px';
  mv.style.top = ctx.top.toFixed(2) + 'px';
  rs.style.left = (ctx.left + ctx.width).toFixed(2) + 'px';
  rs.style.top = (ctx.top + ctx.height).toFixed(2) + 'px';
}
function bindTableHandles() {
  const mv = $('#tableMoveHandle'), rs = $('#tableResizeHandle');
  if (!mv || !rs) return;
  let drag = null;

  mv.addEventListener('pointerdown', (e) => {
    const ctx = tableHandleContext();
    if (!ctx) return;
    e.preventDefault();
    const m = rulerPageMetrics();
    const table = ctx.table;
    table.style.position = 'relative';
    drag = {
      kind: 'move', table, startX: e.clientX, startY: e.clientY, scale: ctx.scale,
      baseL: parseFloat(table.style.left) || 0,
      baseT: parseFloat(table.style.top) || 0,
      startLeft: ctx.left, startTop: ctx.top,
      width: ctx.width, height: ctx.height,
      pageW: m.pageW, stackH: pageStackHeight(pageCount)
    };
    saveSel();
    document.body.classList.add('table-moving');
  });

  rs.addEventListener('pointerdown', (e) => {
    const ctx = tableHandleContext();
    if (!ctx) return;
    e.preventDefault();
    const table = ctx.table;
    const first = table.rows && table.rows[0];
    const widths = first ? Array.from(first.cells).map((c) => c.getBoundingClientRect().width / ctx.scale) : [];
    table.style.tableLayout = 'fixed';
    table.style.width = ctx.width.toFixed(2) + 'px';
    drag = {
      kind: 'resize', table, startX: e.clientX, startY: e.clientY, scale: ctx.scale,
      baseW: ctx.width, baseH: ctx.height, widths, left: ctx.left,
      pageW: rulerPageMetrics().pageW
    };
    saveSel();
    document.body.classList.add('table-resize-dragging');
  });

  document.addEventListener('pointermove', (e) => {
    if (!drag) return;
    const dx = (e.clientX - drag.startX) / drag.scale;
    const dy = (e.clientY - drag.startY) / drag.scale;
    if (drag.kind === 'move') {
      const maxL = Math.max(0, drag.pageW - drag.width);
      const targetL = Math.max(0, Math.min(maxL, drag.startLeft + dx));
      const maxT = Math.max(0, drag.stackH - drag.height);
      const targetT = Math.max(0, Math.min(maxT, drag.startTop + dy));
      drag.table.style.left = (drag.baseL + (targetL - drag.startLeft)).toFixed(2) + 'px';
      drag.table.style.top = (drag.baseT + (targetT - drag.startTop)).toFixed(2) + 'px';
    } else {
      const newW = Math.max(80, Math.min(drag.pageW, drag.baseW + dx));
      const ratio = newW / drag.baseW;
      drag.table.style.width = newW.toFixed(2) + 'px';
      const first = drag.table.rows && drag.table.rows[0];
      if (first) {
        Array.from(first.cells).forEach((c, i) => {
          if (drag.widths[i] == null) return;
          c.style.width = Math.max(12, drag.widths[i] * ratio).toFixed(2) + 'px';
        });
      }
      const newH = Math.max(30, drag.baseH + dy);
      drag.table.style.height = newH.toFixed(2) + 'px';
    }
    positionTableHandles();
  });

  document.addEventListener('pointerup', () => {
    if (!drag) return;
    const kind = drag.kind;
    drag = null;
    document.body.classList.remove('table-moving', 'table-resize-dragging');
    afterEdit();
    positionTableHandles();
    setStatus(kind === 'move' ? 'Table move ho gayi' : 'Table resize ho gayi');
  });

  // Word shows the handles while the pointer is over the table too.
  document.addEventListener('mousemove', (e) => {
    if (drag) return;
    const t = e.target && e.target.closest ? e.target.closest('#doc table') : null;
    const h = e.target && e.target.closest ? e.target.closest('.table-handle') : null;
    const next = t || (h ? hoverTable : null);
    if (next !== hoverTable) {
      hoverTable = next;
      positionTableHandles();
    }
  });
  window.addEventListener('resize', positionTableHandles);
}

/* ---------------- image formatting ---------------- */
function selectedImage() {
  const sel = window.getSelection();
  let el = sel && sel.anchorNode;
  el = el && (el.nodeType === 1 ? el : el.parentElement);
  while (el && el !== editor) {
    if (el.tagName === 'IMG') return el;
    if (el.classList && el.classList.contains('img-wrap')) {
      const img = el.querySelector('img');
      if (img) return img;
    }
    el = el.parentElement;
  }
  // Fallback: clicked element might be the wrap
  const active = document.activeElement;
  if (active && active.classList && active.classList.contains('img-wrap')) {
    const img = active.querySelector('img');
    if (img) return img;
  }
  // Also check if any img-wrap is focused/clicked via event target
  return null;
}
function imageFormatModal() {
  const img = selectedImage();
  if (!img) { setStatus('Pehle image par click karo'); return; }
  const wrap = img.closest('.img-wrap');
  const curW = wrap ? (parseInt(wrap.style.width, 10) || '') : (parseInt(img.style.width, 10) || '');
  const rotMatch = (img.style.transform || '').match(/rotate\((-?\d+(?:\.\d+)?)deg\)/);
  const curRot = rotMatch ? rotMatch[1] : '0';
  openModal('Format Picture', '' +
    '<div class="row"><label>Width (px)<input type="number" id="imgWidthPx" min="40" max="1200" value="' + (curW || 320) + '"></label>' +
    '<label>Rotation (°)<input type="number" id="imgRot" min="-360" max="360" value="' + curRot + '"></label></div>' +
    '<div class="row"><label>Border width<input type="number" id="imgBorder" min="0" max="12" value="' + (parseInt(img.style.borderWidth, 10) || 0) + '"></label>' +
    '<label>Border color<input type="color" id="imgBorderColor" value="#1b6ec2"></label></div>' +
    '<p class="hint-text">Image ko drag karke move kar sakte ho. Resize ke liye corner handle (CSS resize) use karo.</p>',
    [{ label: 'Cancel' }, { label: 'Apply', primary: true, onClick: () => {
      const w = Math.max(40, Math.min(1200, +$('#imgWidthPx').value || 320));
      const rot = Math.max(-180, Math.min(180, +$('#imgRot').value || 0));
      if (wrap) {
        wrap.style.width = w + 'px';
        wrap.style.maxWidth = '100%';
      } else {
        img.style.width = w + 'px';
        img.style.maxWidth = '100%';
      }
      img.style.height = 'auto';
      img.style.transform = rot ? ('rotate(' + rot + 'deg)') : '';
      const bw = +$('#imgBorder').value || 0;
      img.style.border = bw ? bw + 'px solid ' + $('#imgBorderColor').value : '';
      afterEdit();
      setStatus('Image updated');
    } }]);
}
function imageLayer(front) {
  const img = selectedImage();
  if (!img) { setStatus('Pehle image par click karo'); return; }
  img.style.position = 'relative';
  img.style.zIndex = front ? '20' : '-1';
  afterEdit();
}

/* ---------------- design / themes ---------------- */
function applyTheme(name) {
  editor.setAttribute('data-theme', name || 'office');
  afterEdit();
  setStatus('Theme: ' + (name || 'Office'));
}
function applyDocFont(font) {
  editor.style.fontFamily = font || '';
  afterEdit();
  setStatus(font ? 'Document font: ' + font : 'Theme font restore');
}
function applyDocSpacing(mode) {
  editor.classList.remove('sp-compact', 'sp-normal', 'sp-relaxed');
  if (mode) editor.classList.add('sp-' + mode);
  afterEdit();
  setStatus(mode ? 'Spacing: ' + mode : 'Theme spacing restore');
}
function setWatermark(text, color) {
  let wm = editor.querySelector('.doc-watermark');
  if (!wm) {
    wm = document.createElement('div');
    wm.className = 'doc-watermark';
    wm.contentEditable = 'false';
    editor.insertBefore(wm, editor.firstChild);
  }
  wm.textContent = text;
  wm.style.color = hexToRgba(color || '#1b6ec2', 0.1);
  afterEdit();
}
function removeWatermark() {
  $$('.doc-watermark', editor).forEach((w) => w.remove());
  afterEdit();
}
function watermarkModal() {
  const presets = ['DRAFT', 'CONFIDENTIAL', 'SAMPLE', 'COPY', 'INTERNAL'];
  openModal('Watermark', '' +
    '<label>Watermark text<input type="text" id="wmText" value="DRAFT"></label>' +
    '<div class="row"><label>Color<input type="color" id="wmColor" value="#1b6ec2"></label></div>' +
    '<div class="row" style="flex-wrap:wrap">' + presets.map((p) => '<button class="mbtn" data-wm="' + p + '">' + p + '</button>').join('') + '</div>',
    [
      { label: 'Remove', onClick: () => { removeWatermark(); setStatus('Watermark remove ho gaya'); } },
      { label: 'Apply', primary: true, onClick: () => {
        setWatermark(($('#wmText').value || '').trim() || 'DRAFT', $('#wmColor').value);
        setStatus('Watermark apply ho gaya');
      } }
    ],
    () => {
      $$('#modalBody [data-wm]').forEach((b) => { b.onclick = () => { $('#wmText').value = b.dataset.wm; }; });
    });
}
function pageBordersModal() {
  openModal('Page Borders', '' +
    '<div class="row"><label>Style<select id="pbStyle"><option value="solid">Solid</option><option value="double">Double</option><option value="dashed">Dashed</option><option value="dotted">Dotted</option><option value="groove">Groove</option></select></label>' +
    '<label>Width<select id="pbWidth"><option value="1">1 px</option><option value="2" selected>2 px</option><option value="3">3 px</option><option value="4">4 px</option><option value="6">6 px</option></select></label></div>' +
    '<div class="row"><label>Color<input type="color" id="pbColor" value="#1b6ec2"></label>' +
    '<label>Art<select id="pbArt"><option value="none">None</option><option value="shadow">Shadow</option><option value="3d">3-D</option></select></label></div>' +
    '<p class="hint-text">Border poore page par apply hota hai.</p>',
    [
      { label: 'Cancel' },
      { label: 'Remove', onClick: () => { editor.style.border = ''; editor.style.outline = ''; afterEdit(); } },
      { label: 'Apply', primary: true, onClick: () => {
        const w = $('#pbWidth').value, st = $('#pbStyle').value, c = $('#pbColor').value, art = $('#pbArt').value;
        editor.style.border = w + 'px ' + st + ' ' + c;
        if (art === 'shadow') editor.style.boxShadow = '6px 6px 0 ' + hexToRgba(c, 0.22);
        else if (art === '3d') editor.style.boxShadow = 'inset 2px 2px 0 #fff, inset -2px -2px 0 ' + hexToRgba(c, 0.5);
        else editor.style.boxShadow = '';
        afterEdit();
      } }
    ]);
}
function removeBackgrounds() {
  removeWatermark();
  editor.style.border = '';
  editor.style.outline = '';
  editor.style.boxShadow = '';
  editor.style.background = '';
  pageBgColor = '#ffffff';
  const pc = $('#pageColor');
  if (pc) pc.value = '#ffffff';
  renderPageBgs();
  afterEdit();
  setStatus('Page background/watermark/border remove ho gaya');
}
function pageSetupModal() {
  const basePad = customPad != null ? customPad : (MARGINS[$('#margins').value] || 96);
  const padTopIn = ((customPadTop != null ? customPadTop : basePad) / 96).toFixed(2);
  const padBottomIn = ((customPadBottom != null ? customPadBottom : basePad) / 96).toFixed(2);
  const padLeftIn = ((customPadLeft != null ? customPadLeft : basePad) / 96).toFixed(2);
  const padRightIn = ((customPadRight != null ? customPadRight : basePad) / 96).toFixed(2);
  openModal('Page Setup', '' +
    '<div class="row"><label>Top margin (in)<input type="number" id="psTop" step="0.05" min="0" max="3" value="' + padTopIn + '"></label>' +
    '<label>Bottom margin (in)<input type="number" id="psBottom" step="0.05" min="0" max="3" value="' + padBottomIn + '"></label></div>' +
    '<div class="row"><label>Left margin (in)<input type="number" id="psLeft" step="0.05" min="0" max="4" value="' + padLeftIn + '"></label>' +
    '<label>Right margin (in)<input type="number" id="psRight" step="0.05" min="0" max="4" value="' + padRightIn + '"></label></div>' +
    '<div class="row"><label>Orientation<select id="psOrient"><option value="portrait">Portrait</option><option value="landscape">Landscape</option></select></label>' +
    '<label>Page size<select id="psSize"><option value="a4">A4</option><option value="letter">Letter</option><option value="legal">Legal</option><option value="a5">A5</option></select></label></div>' +
    '<p class="hint-text">Margins inches me hain (1 inch = 96 px).</p>',
    [
      { label: 'Cancel' },
      { label: 'Apply', primary: true, onClick: () => {
        const top = Math.max(0, Math.min(3, parseFloat($('#psTop').value) || 0));
        const bottom = Math.max(0, Math.min(3, parseFloat($('#psBottom').value) || 0));
        const left = Math.max(0, Math.min(4, parseFloat($('#psLeft').value) || 0));
        const right = Math.max(0, Math.min(4, parseFloat($('#psRight').value) || 0));
        customPad = Math.round(top * 96);
        customPadTop = Math.round(top * 96);
        customPadBottom = Math.round(bottom * 96);
        customPadLeft = Math.round(left * 96);
        customPadRight = Math.round(right * 96);
        $('#orientation').value = $('#psOrient').value;
        $('#pageSize').value = $('#psSize').value;
        applyPageSetup();
        afterEdit();
        setStatus('Page setup apply ho gaya');
      } }
    ],
    () => {
      $('#psOrient').value = $('#orientation').value;
      $('#psSize').value = $('#pageSize').value;
    });
}

/* ---------------- columns / breaks / page extras ---------------- */
function applyColumns(v) {
  editor.classList.remove('cols-2', 'cols-3', 'cols-left', 'cols-right');
  if (v === '2' || v === 'left' || v === 'right') editor.classList.add(v === '2' ? 'cols-2' : ('cols-' + v));
  if (v === '3') editor.classList.add('cols-3');
  afterEdit();
  setStatus('Columns: ' + v);
}
function insertSectionBreak() {
  insertHtmlAtCursor('<div class="section-break" contenteditable="false"></div><p><br></p>');
  setStatus('Section break insert ho gaya');
}
function insertColumnBreak() {
  insertHtmlAtCursor('<div class="column-break" contenteditable="false"></div>');
  setStatus('Column break insert ho gaya');
}
function toggleLineNumbers() {
  editor.classList.toggle('line-numbers');
  const on = editor.classList.contains('line-numbers');
  $('#btnLineNumbers').classList.toggle('on', on);
  setStatus(on ? 'Line numbers ON' : 'Line numbers OFF');
}
function toggleHyphenation() {
  editor.classList.toggle('hyphenate');
  const on = editor.classList.contains('hyphenate');
  $('#btnHyphenation').classList.toggle('on', on);
  setStatus(on ? 'Hyphenation ON' : 'Hyphenation OFF');
}
function paragraphDialog() {
  openModal('Paragraph', '' +
    '<div class="row"><label>Alignment<select id="pdAlign"><option value="left">Left</option><option value="center">Center</option><option value="right">Right</option><option value="justify">Justify</option></select></label>' +
    '<label>Line spacing<select id="pdLine"><option value="1">1.0</option><option value="1.15">1.15</option><option value="1.5">1.5</option><option value="2">2.0</option></select></label></div>' +
    '<div class="row"><label>Left indent (px)<input type="number" id="pdLeft" min="0" max="300" step="4" value="0"></label>' +
    '<label>Right indent (px)<input type="number" id="pdRight" min="0" max="300" step="4" value="0"></label></div>' +
    '<div class="row"><label>Space before (px)<input type="number" id="pdBefore" min="0" max="120" step="2" value="0"></label>' +
    '<label>Space after (px)<input type="number" id="pdAfter" min="0" max="120" step="2" value="0"></label></div>',
    [
      { label: 'Cancel' },
      { label: 'Apply', primary: true, onClick: () => {
        const align = $('#pdAlign').value;
        const line = $('#pdLine').value;
        const left = +$('#pdLeft').value || 0;
        const right = +$('#pdRight').value || 0;
        const before = +$('#pdBefore').value || 0;
        const after = +$('#pdAfter').value || 0;
        const cmdMap = { left: 'justifyLeft', center: 'justifyCenter', right: 'justifyRight', justify: 'justifyFull' };
        cmd(cmdMap[align]);
        eachSelectedBlock((b) => {
          b.style.lineHeight = line;
          b.style.paddingLeft = left + 'px';
          b.style.paddingRight = right + 'px';
          b.style.marginTop = before + 'px';
          b.style.marginBottom = after + 'px';
        });
        afterEdit();
      } }
    ]);
}

/* Word's Tabs dialog: tab stop position, default tab stops, alignment,
   leader, Set / Clear / Clear All */
function tabsDialog(selectPos) {
  const targets = rulerTargets();
  if (!targets.length) { setStatus('Pehle paragraph me click karo'); return; }
  const toCm = (px) => (px / RULER_CM);
  const listHtml = () => {
    const stops = blockTabs(targets[0]);
    if (!stops.length) return '<li class="empty">(koi tab stop nahi)</li>';
    return stops.map((t, i) => {
      const name = (t.type || 'left').charAt(0).toUpperCase() + (t.type || 'left').slice(1);
      const sel = (selectPos != null && Math.abs(t.pos - selectPos) < 0.6) ? ' class="sel"' : '';
      return '<li data-i="' + i + '"' + sel + '>' + toCm(t.pos).toFixed(2) + ' cm — ' + name +
        (t.leader && t.leader !== 'none' ? ', Leader' : '') + '</li>';
    }).join('');
  };
  const typeRadios = TAB_TYPES.map((t, i) =>
    '<label><input type="radio" name="tdAlign" value="' + t.id + '"' +
    ((selectPos != null && i === 0) || (selectPos == null && i === 0) ? ' checked' : '') + '> ' +
    t.name.replace(' Tab', '') + '</label>').join('');
  const leaderRadios = [['none', 'None'], ['dot', '1  · · ·'], ['dash', '2  – – –'], ['ul', '3  ___']]
    .map((l, i) => '<label><input type="radio" name="tdLeader" value="' + l[0] + '"' +
      (i === 0 ? ' checked' : '') + '> ' + l[1] + '</label>').join('');

  openModal('Tabs', '' +
    '<div class="row"><label>Tab stop position (cm)<input type="number" id="tdPos" min="-10" max="40" step="0.01" value="' +
      (selectPos != null ? toCm(selectPos).toFixed(2) : '') + '"></label>' +
    '<label>Default tab stops (cm)<input type="number" id="tdDef" min="0.1" max="5" step="0.01" value="' +
      toCm(defaultTabStop).toFixed(2) + '"></label></div>' +
    '<ul class="tab-list" id="tdList">' + listHtml() + '</ul>' +
    '<div class="row"><button class="mbtn" id="tdSet" type="button">Set</button>' +
    '<button class="mbtn" id="tdClear" type="button">Clear</button>' +
    '<button class="mbtn" id="tdClearAll" type="button">Clear All</button></div>' +
    '<div class="row tab-cols"><div><b>Alignment</b>' + typeRadios + '</div>' +
    '<div><b>Leader</b>' + leaderRadios + '</div></div>',
    [
      { label: 'Cancel' },
      { label: 'OK', primary: true, onClick: () => {
        const def = parseFloat($('#tdDef') && $('#tdDef').value);
        if (isFinite(def) && def > 0) defaultTabStop = def * RULER_CM;
        applyTabsDialog(targets);
      } }
    ],
    () => {
      const refresh = () => { const l = $('#tdList'); if (l) l.innerHTML = listHtml(); };
      const readForm = () => {
        const posCm = parseFloat($('#tdPos') && $('#tdPos').value);
        const ar = document.querySelector('input[name="tdAlign"]:checked');
        const lr = document.querySelector('input[name="tdLeader"]:checked');
        return {
          pos: isFinite(posCm) ? Math.round(posCm * RULER_CM * 100) / 100 : null,
          type: ar ? ar.value : 'left',
          leader: lr ? lr.value : 'none'
        };
      };
      const setBtn = $('#tdSet');
      if (setBtn) setBtn.onclick = () => {
        const f = readForm();
        if (f.pos == null) { setStatus('Tab stop position daalo'); return; }
        targets.forEach((b) => addBlockTab(b, f.pos, f.type, f.leader));
        positionRulerMarks();
        refresh();
        setStatus('Tab stop set: ' + (f.pos / RULER_CM).toFixed(2) + ' cm');
      };
      const clearBtn = $('#tdClear');
      if (clearBtn) clearBtn.onclick = () => {
        const f = readForm();
        if (f.pos == null) { setStatus('Tab stop position daalo'); return; }
        targets.forEach((b) => setBlockTabs(b, blockTabs(b).filter((t) => Math.abs(t.pos - f.pos) > 0.5)));
        positionRulerMarks();
        refresh();
        setStatus('Tab stop clear');
      };
      const clearAllBtn = $('#tdClearAll');
      if (clearAllBtn) clearAllBtn.onclick = () => {
        targets.forEach((b) => setBlockTabs(b, []));
        positionRulerMarks();
        refresh();
        setStatus('Saare tab stop clear');
      };
      const list = $('#tdList');
      if (list) list.addEventListener('click', (e) => {
        const li = e.target.closest ? e.target.closest('li') : null;
        if (!li || li.classList.contains('empty') || li.dataset.i == null) return;
        const t = blockTabs(targets[0])[parseInt(li.dataset.i, 10)];
        if (!t) return;
        Array.prototype.forEach.call(list.children, (x) => x.classList.remove('sel'));
        li.classList.add('sel');
        $('#tdPos').value = toCm(t.pos).toFixed(2);
        const ar = document.querySelector('input[name="tdAlign"][value="' + (t.type || 'left') + '"]');
        if (ar) ar.checked = true;
        const lr = document.querySelector('input[name="tdLeader"][value="' + (t.leader || 'none') + '"]');
        if (lr) lr.checked = true;
      });
    }
  );
}
function applyTabsDialog(targets) {
  const posEl = $('#tdPos');
  const posCm = posEl ? parseFloat(posEl.value) : NaN;
  if (isFinite(posCm)) {
    const pos = Math.round(posCm * RULER_CM * 100) / 100;
    const ar = document.querySelector('input[name="tdAlign"]:checked');
    const lr = document.querySelector('input[name="tdLeader"]:checked');
    targets.forEach((b) => addBlockTab(b, pos, ar ? ar.value : 'left', lr ? lr.value : 'none'));
  }
  positionRulerMarks();
  afterEdit();
}

/* ---------------- track changes / compare ---------------- */
function toggleTrackChanges() {
  trackChanges = !trackChanges;
  const b = $('#btnTrack');
  if (b) b.classList.toggle('on', trackChanges);
  setStatus(trackChanges ? 'Track Changes ON — naya text green, delete red mark hoga' : 'Track Changes OFF');
}
function trackedBeforeInput(e) {
  if (!trackChanges) return;
  if (e.inputType === 'insertText' && e.data && !e.isComposing) {
    e.preventDefault();
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const range = sel.getRangeAt(0);
    range.deleteContents();
    const span = document.createElement('span');
    span.className = 'doc-insertion';
    span.textContent = e.data;
    range.insertNode(span);
    const r = document.createRange();
    r.setStartAfter(span);
    r.collapse(true);
    sel.removeAllRanges();
    sel.addRange(r);
    afterEdit();
  } else if (e.inputType === 'insertFromPaste') {
    // default paste allowed, but mark inserted content after paste
  } else if (e.inputType === 'deleteContentBackward') {
    e.preventDefault();
    markPrevCharDeleted();
    afterEdit();
  }
}
function markPrevCharDeleted() {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return;
  const r = sel.getRangeAt(0);
  if (!r.collapsed) {
    const span = document.createElement('span');
    span.className = 'doc-deletion';
    try { r.surroundContents(span); }
    catch (err) { const frag = r.extractContents(); span.appendChild(frag); r.insertNode(span); }
    return;
  }
  let node = r.startContainer;
  let off = r.startOffset;
  if (node && node.nodeType !== 3) {
    const lastText = (n) => {
      if (!n) return null;
      if (n.nodeType === 3) return n;
      for (let i = n.childNodes.length - 1; i >= 0; i--) {
        const t = lastText(n.childNodes[i]);
        if (t && t.nodeValue) return t;
      }
      return null;
    };
    const prev = off > 0 ? node.childNodes[off - 1] : node.previousSibling;
    const t = lastText(prev);
    if (t) { node = t; off = t.nodeValue.length; }
  }
  if (!node || node.nodeType !== 3) return;
  if (off <= 0) return;
  const delNode = node.splitText(off - 1);
  delNode.splitText(1);
  const span = document.createElement('span');
  span.className = 'doc-deletion';
  delNode.parentNode.insertBefore(span, delNode);
  span.appendChild(delNode);
  const nr = document.createRange();
  nr.setStartAfter(span);
  nr.collapse(true);
  sel.removeAllRanges();
  sel.addRange(nr);
}
function acceptChanges() {
  $$('.doc-insertion', editor).forEach((el) => unwrapNode(el));
  $$('.doc-deletion', editor).forEach((el) => el.remove());
  afterEdit();
  setStatus('Saare changes accept ho gaye');
}
function rejectChanges() {
  $$('.doc-insertion', editor).forEach((el) => el.remove());
  $$('.doc-deletion', editor).forEach((el) => unwrapNode(el));
  afterEdit();
  setStatus('Saare changes reject ho gaye');
}
function diffTokens(a, b) {
  const A = a.split(/(\s+)/).filter((s) => s !== '');
  const B = b.split(/(\s+)/).filter((s) => s !== '');
  if (A.length * B.length > 500000) return null;
  const n = A.length, m = B.length;
  const dp = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      dp[i][j] = A[i] === B[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    }
  }
  const out = [];
  let i = 0, j = 0;
  while (i < n && j < m) {
    if (A[i] === B[j]) { out.push(['same', A[i]]); i++; j++; }
    else if (dp[i + 1][j] >= dp[i][j + 1]) { out.push(['del', A[i]]); i++; }
    else { out.push(['ins', B[j]]); j++; }
  }
  while (i < n) out.push(['del', A[i++]]);
  while (j < m) out.push(['ins', B[j++]]);
  return out;
}
function renderDiffHtml(a, b) {
  const parts = diffTokens(a, b);
  if (!parts) return '<p class="hint-text">Text bahut bada hai — diff skip kiya.</p>';
  let html = '';
  parts.forEach((p) => {
    const t = escapeHtml(p[1]);
    if (p[0] === 'same') html += t;
    else if (p[0] === 'ins') html += '<ins>' + t + '</ins>';
    else html += '<del>' + t + '</del>';
  });
  return html;
}
function compareModal() {
  const base = docText();
  openModal('Compare Documents', '' +
    '<label>Original (current document)<textarea id="cmpA" style="min-height:70px">' + escapeHtml(base.slice(0, 6000)) + '</textarea></label>' +
    '<label>Revised text paste karo<textarea id="cmpB" style="min-height:90px" placeholder="Yahan revised text paste karo…"></textarea></label>' +
    '<div class="diff-view" id="cmpOut"><span class="hint-text">Compare par diff yahan dikhega.</span></div>',
    [
      { label: 'Close' },
      { label: 'Compare', primary: true, close: false, onClick: () => {
        $('#cmpOut').innerHTML = renderDiffHtml($('#cmpA').value || '', $('#cmpB').value || '');
      } },
      { label: 'Apply Revised', close: false, onClick: () => {
        const v = $('#cmpB').value || '';
        if (!v.trim()) { setStatus('Revised text khaali hai'); return; }
        if (!window.confirm('Current document ko revised text se replace karna hai?')) return;
        editor.innerHTML = textToHtml(v);
        closeModal();
        afterEdit();
        setStatus('Revised content apply ho gaya');
      } }
    ]);
}

/* ---------------- protect / final ---------------- */
function toggleProtection() {
  if (!editor.classList.contains('protected')) {
    const p = window.prompt('Protect document — password set karo (unlock ke liye):', '');
    if (p === null) return;
    docPassword = p;
    editor.contentEditable = 'false';
    editor.classList.add('protected');
    afterEdit();
    setStatus('Document protected hai (Restrict Editing dobara dabao unlock ke liye)');
  } else {
    const p = window.prompt('Unlock password daalo:', '');
    if (p === null) return;
    if (p !== docPassword) { setStatus('Galat password'); return; }
    editor.contentEditable = 'true';
    editor.classList.remove('protected');
    afterEdit();
    setStatus('Protection hat gayi');
  }
  $('#btnProtect').classList.toggle('on', editor.classList.contains('protected'));
}
function markFinal() {
  openModal('Mark as Final', '<p>Document ko final mark karna hai? Editing ke liye dobara Restrict Editing toggle kar sakte ho.</p>' +
    '<p class="hint-text">Ye ek visual marker hai — content save rahega.</p>',
    [
      { label: 'Cancel' },
      { label: 'Mark Final', primary: true, onClick: () => {
        editor.classList.add('marked-final');
        const note = document.createElement('div');
        note.className = 'doc-final-note';
        note.contentEditable = 'false';
        note.textContent = '✔ Marked as Final — ' + new Date().toLocaleDateString('en-IN');
        editor.insertBefore(note, editor.firstChild);
        afterEdit();
        setStatus('Document marked as final');
      } }
    ]);
}

/* ---------------- views / navigation ---------------- */
function setView(mode) {
  document.body.classList.remove('read-mode', 'web-layout');
  $('#readExit').classList.add('hidden');
  if (mode === 'read') { document.body.classList.add('read-mode'); $('#readExit').classList.remove('hidden'); }
  else if (mode === 'web') document.body.classList.add('web-layout');
  if (mode !== 'read') setTimeout(() => { try { setZoom(zoom); } catch (e) {} }, 20);
  paginate();
  setStatus(mode === 'web' ? 'Web Layout' : mode === 'read' ? 'Read Mode' : 'Print Layout');
  $('#btnPrintLayout').classList.toggle('on', mode === 'print');
  $('#btnWebLayout').classList.toggle('on', mode === 'web');
  $('#btnReadMode').classList.toggle('on', mode === 'read');
}
function exitReadMode() {
  document.body.classList.remove('read-mode');
  $('#readExit').classList.add('hidden');
  $('#btnReadMode').classList.remove('on');
  paginate();
  setStatus('Read mode closed');
}
/* ---------------- Word-like ruler ---------------- */
const RULER_CM = 96 / 2.54;
const TAB_TYPES = [
  { id: 'left', glyph: 'L', name: 'Left Tab' },
  { id: 'center', glyph: '┴', name: 'Center Tab' },
  { id: 'right', glyph: '┘', name: 'Right Tab' },
  { id: 'bar', glyph: '│', name: 'Bar Tab' },
  { id: 'decimal', glyph: '·', name: 'Decimal Tab' }
];
let tabSelIdx = 0;          // selected tab type in the selector box
let defaultTabStop = 48;    // 0.5 inch, Word's default
let lastTabAdd = null;      // pending click-added tab (undone by double-click)
let suppressRulerClick = false;

function blockTabs(b) {
  if (!b || !b.dataset || !b.dataset.tabs) return [];
  return String(b.dataset.tabs).split(';').map((s) => {
    const p = s.split(',');
    return { pos: parseFloat(p[0]), type: p[1] || 'left', leader: p[2] || 'none' };
  }).filter((t) => isFinite(t.pos)).sort((a, c) => a.pos - c.pos);
}
function setBlockTabs(b, arr) {
  if (!b || !b.dataset) return;
  if (!arr || !arr.length) delete b.dataset.tabs;
  else b.dataset.tabs = arr.map((t) =>
    (Math.round(t.pos * 100) / 100) + ',' + (t.type || 'left') + ',' + (t.leader || 'none')).join(';');
}
function addBlockTab(b, pos, type, leader) {
  const arr = blockTabs(b).filter((t) => Math.abs(t.pos - pos) > 0.5);
  arr.push({ pos, type: type || 'left', leader: leader || 'none' });
  arr.sort((a, c) => a.pos - c.pos);
  setBlockTabs(b, arr);
}
function renderRulerTabs() {
  const box = $('#rulerTabStops');
  if (!box) return;
  const m = rulerPageMetrics();
  const block = rulerBlock();
  const stops = block ? blockTabs(block) : [];
  const glyphs = {};
  TAB_TYPES.forEach((t) => { glyphs[t.id] = t.glyph; });
  box.innerHTML = stops.map((t, i) => {
    const label = (t.type || 'left').charAt(0).toUpperCase() + (t.type || 'left').slice(1);
    return '<span class="rtab" data-i="' + i + '" data-type="' + (t.type || 'left') + '" style="left:' + (m.padLeft + t.pos).toFixed(2) + 'px" title="' +
      label + ' Tab — ' + (t.pos / RULER_CM).toFixed(2) + ' cm">' + (glyphs[t.type] || 'L') + '</span>';
  }).join('');
}
/* next tab stop after `offset` px from the left text margin:
   custom stops + Word's 0.5" defaults, each custom stop cancelling
   the default stops to its left. */
function nextTabStop(offset) {
  const b = rulerBlock();
  const custom = b ? blockTabs(b).map((t) => t.pos) : [];
  const step = defaultTabStop > 4 ? defaultTabStop : 48;
  const maxCustom = custom.length ? Math.max.apply(null, custom) : -Infinity;
  const eff = custom.slice();
  for (let d = step; d < 4000; d += step) if (d > maxCustom) eff.push(d);
  eff.sort((a, c) => a - c);
  for (let i = 0; i < eff.length; i++) if (eff[i] > offset + 0.5) return eff[i];
  return offset + step;
}
function caretOffsetFromMargin(range) {
  const scale = Math.max(0.01, zoom / 100);
  const pad = rulerPageMetrics().padLeft;
  const er = editor.getBoundingClientRect();
  let cr = null;
  try { cr = range.getBoundingClientRect(); } catch (e) {}
  if (cr && (cr.left || cr.top)) return (cr.left - er.left) / scale - pad;
  // Caret sits on an element boundary (right after a tab span) — Chromium
  // reports a zero rect there, so drop a zero-width marker to measure it.
  const marker = document.createElement('span');
  marker.style.cssText = 'display:inline-block;width:0;height:0;overflow:hidden;';
  let off = 0;
  try {
    const r2 = range.cloneRange();
    r2.insertNode(marker);
    const mr = marker.getBoundingClientRect();
    if (mr && (mr.left || mr.top)) off = (mr.left - er.left) / scale - pad;
    const parent = marker.parentNode;
    const sib = marker.nextSibling;
    parent.removeChild(marker);
    const s2 = window.getSelection();
    const restore = document.createRange();
    if (sib) restore.setStart(sib, 0);
    else restore.setStart(parent, parent.childNodes.length);
    restore.collapse(true);
    s2.removeAllRanges();
    s2.addRange(restore);
  } catch (e) {}
  return off;
}
function insertTabStop() {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return false;
  let range = sel.getRangeAt(0);
  if (!range.collapsed) {
    try { document.execCommand('insertText', false, '\t'); } catch (e) {}
    return false;
  }
  const offset = caretOffsetFromMargin(range);
  range = sel.rangeCount ? sel.getRangeAt(0) : range;
  const next = nextTabStop(offset);
  const w = Math.max(2, next - offset);
  const span = document.createElement('span');
  span.className = 'tab-ch';
  span.setAttribute('contenteditable', 'false');
  span.style.width = w.toFixed(2) + 'px';
  try {
    range.insertNode(span);
    const after = document.createRange();
    const sib = span.nextSibling;
    if (sib) after.setStart(sib, 0);
    else after.setStart(span.parentNode, span.parentNode.childNodes.length);
    after.collapse(true);
    sel.removeAllRanges();
    sel.addRange(after);
    return true;
  } catch (e) {
    try { document.execCommand('insertText', false, '\t'); } catch (err) {}
    return false;
  }
}

function rulerPageMetrics() {
  const cs = getComputedStyle(document.documentElement);
  const pageW = parseFloat(cs.getPropertyValue('--page-w')) || 794;
  const pageH = parseFloat(cs.getPropertyValue('--page-h')) || 1123;
  const pad = parseFloat(cs.getPropertyValue('--page-pad')) || 96;
  const padLeft = parseFloat(cs.getPropertyValue('--page-pad-left')) || pad;
  const padRight = parseFloat(cs.getPropertyValue('--page-pad-right')) || pad;
  const padTop = parseFloat(cs.getPropertyValue('--page-pad-top')) || pad;
  const padBottom = parseFloat(cs.getPropertyValue('--page-pad-bottom')) || pad;
  return {
    pageW, pageH, pad, padLeft, padRight, padTop, padBottom,
    textW: Math.max(60, pageW - padLeft - padRight)
  };
}
function rulerBlock() {
  const sel = window.getSelection();
  let node = null;
  if (sel && sel.rangeCount && editor.contains(sel.anchorNode)) node = sel.anchorNode;
  else if (savedRange && editor.contains(savedRange.startContainer)) node = savedRange.startContainer;
  if (!node) return null;
  return blockAt(node) || currentCell();
}
function rulerTargets() {
  const blocks = selectedBlocks();
  if (blocks.length) return blocks;
  const b = rulerBlock();
  return b ? [b] : [];
}
function tableRulerContext() {
  let cell = currentCell();
  if (!cell && savedRange && editor.contains(savedRange.startContainer)) {
    let el = savedRange.startContainer;
    el = el && (el.nodeType === 1 ? el : el.parentElement);
    while (el && el !== editor) {
      if (el.tagName === 'TD' || el.tagName === 'TH') { cell = el; break; }
      el = el.parentElement;
    }
  }
  const table = cell && cell.closest ? cell.closest('table') : null;
  const row = table && table.rows && table.rows[0];
  if (!table || !row || !row.cells || row.cells.length < 1) return null;
  return { cell, table, row, cells: Array.from(row.cells) };
}
/* Word shows the table's column boundaries on the ruler whenever the caret is
   inside a table. The boundaries are measured from the page edge, exactly like
   the page margins, so they line up with the grey/white margin zones. */
function renderRulerTableMarks() {
  const box = $('#rulerTableCols');
  if (!box) return;
  const ctx = tableRulerContext();
  if (!ctx) {
    if (box.innerHTML) box.innerHTML = '';
    return;
  }
  const scale = Math.max(0.01, zoom / 100);
  const er = editor.getBoundingClientRect();
  const tr = ctx.table.getBoundingClientRect();
  const left = (tr.left - er.left) / scale;
  const right = (tr.right - er.left) / scale;
  let html = '<span class="rtcol-edge" style="left:' + left.toFixed(2) + 'px"></span>' +
    '<span class="rtcol-edge" style="left:' + right.toFixed(2) + 'px"></span>';
  ctx.cells.forEach((cell, i) => {
    if (i >= ctx.cells.length - 1 || cell.colSpan > 1) return;
    const cr = cell.getBoundingClientRect();
    const x = (cr.right - er.left) / scale;
    html += '<span class="rtcol" data-ci="' + i + '" style="left:' + x.toFixed(2) + 'px" title="Column ' +
      (i + 1) + ' width — drag to resize"></span>';
  });
  // Dragging the table's right edge changes the last column and the overall
  // table width, exactly like Word's ruler boundary.
  const last = ctx.cells[ctx.cells.length - 1];
  const lr = last.getBoundingClientRect();
  html += '<span class="rtcol edge" data-edge="right" style="left:' +
    ((lr.right - er.left) / scale).toFixed(2) + 'px" title="Table right edge — drag to resize"></span>';
  box.innerHTML = html;
}
function positionRulerMarks() {
  document.body.classList.toggle('in-table', !!currentCell());
  const inner = $('#rulerInner');
  if (!inner) return;
  const m = rulerPageMetrics();
  const block = rulerBlock();
  const left = block ? (parseFloat(block.style.paddingLeft) || 0) : 0;
  const first = block ? (parseFloat(block.style.textIndent) || 0) : 0;
  const right = block ? (parseFloat(block.style.paddingRight) || 0) : 0;
  const l = $('#rulerLeft'), b = $('#rulerBoth'), f = $('#rulerFirst'), r = $('#rulerRight');
  if (l) l.style.left = (m.padLeft + left) + 'px';
  if (b) b.style.left = (m.padLeft + left) + 'px';
  if (f) f.style.left = (m.padLeft + left + first) + 'px';
  if (r) r.style.left = (m.pageW - m.padRight - right) + 'px';
  const mhl = $('#rulerMLeft'), mhr = $('#rulerMRight');
  if (mhl) mhl.style.left = m.padLeft + 'px';
  if (mhr) mhr.style.left = (m.pageW - m.padRight) + 'px';
  renderRulerTabs();
  renderRulerTableMarks();
  positionTableHandles();
}
function buildRuler() {
  const inner = $('#rulerInner');
  if (!inner) return;
  const m = rulerPageMetrics();
  const leftM = $('#rulerMarginLeft'), rightM = $('#rulerMarginRight');
  if (leftM) leftM.style.width = m.padLeft + 'px';
  if (rightM) rightM.style.width = m.padRight + 'px';

  // Word's metric ruler: every 0.25 cm a tick, measured from the LEFT TEXT
  // MARGIN in both directions across the whole page. Integer cm marks are
  // numbered with the distance from the text margin — the left margin zone
  // counts down (5,4,3,2,1 → 0 at the margin), the rest counts up and keeps
  // going through the right margin to the page edge.
  const q = RULER_CM / 4;
  let ticks = '';
  const kMin = Math.ceil(-m.padLeft / q);
  const kMax = Math.floor((m.pageW - m.padLeft) / q);
  for (let k = kMin; k <= kMax; k++) {
    const x = m.padLeft + k * q;
    const rem = ((k % 4) + 4) % 4;
    const cls = rem === 0 ? 'major' : (rem === 2 ? 'mid' : 'minor');
    ticks += '<span class="rtick ' + cls + '" style="left:' + x.toFixed(2) + 'px"></span>';
    if (rem === 0) ticks += '<span class="rnum" style="left:' + x.toFixed(2) + 'px">' + Math.abs(k / 4) + '</span>';
  }
  const tickBox = $('#rulerTicks');
  if (tickBox) tickBox.innerHTML = ticks;

  const rv = $('#rulerV');
  if (rv) {
    const stackH = pageStackHeight(Math.max(1, pageCount));
    rv.style.height = stackH + 'px';
    let vt = '';
    const vq = RULER_CM / 4;
    for (let p = 0; p < Math.max(1, pageCount); p++) {
      const base = p * (m.pageH + PAGE_GAP);
      vt += '<div class="rv-band top" style="top:' + base + 'px;height:' + m.padTop + 'px"></div>';
      vt += '<div class="rv-band bottom" style="top:' + (base + m.pageH - m.padBottom) + 'px;height:' + m.padBottom + 'px"></div>';
      if (p < pageCount - 1) {
        vt += '<div class="rv-band gap" style="top:' + (base + m.pageH) + 'px;height:' + PAGE_GAP + 'px"></div>';
      }
      // same numbering rule as the horizontal ruler, mirrored
      const kvMin = Math.ceil(-m.padTop / vq);
      const kvMax = Math.floor((m.pageH - m.padTop) / vq);
      for (let k = kvMin; k <= kvMax; k++) {
        const y = base + m.padTop + k * vq;
        const rem = ((k % 4) + 4) % 4;
        const cls = rem === 0 ? 'major' : (rem === 2 ? 'mid' : 'minor');
        vt += '<span class="rvtick ' + cls + '" style="top:' + y.toFixed(2) + 'px"></span>';
        if (rem === 0) vt += '<span class="rvnum" style="top:' + y.toFixed(2) + 'px">' + Math.abs(k / 4) + '</span>';
      }
    }
    const vTicks = $('#rulerVTicks');
    if (vTicks) vTicks.innerHTML = vt;
    const topHandle = $('#rulerVTopHandle'), bottomHandle = $('#rulerVBottomHandle');
    if (topHandle) topHandle.style.top = m.padTop + 'px';
    if (bottomHandle) bottomHandle.style.top = (m.pageH - m.padBottom) + 'px';
  }
  positionRulerMarks();
}
function bindVerticalRuler() {
  let drag = null;
  const start = (which, e) => {
    const m = rulerPageMetrics();
    drag = {
      which, startY: e.clientY,
      top: customPadTop != null ? customPadTop : m.padTop,
      bottom: customPadBottom != null ? customPadBottom : m.padBottom
    };
    e.preventDefault();
    document.body.classList.add('ruler-v-dragging');
  };
  const bind = (id, which) => {
    const el = $(id);
    if (el) el.addEventListener('pointerdown', (e) => start(which, e));
  };
  bind('#rulerVTopHandle', 'top');
  bind('#rulerVBottomHandle', 'bottom');

  document.addEventListener('pointermove', (e) => {
    if (!drag) return;
    const m = rulerPageMetrics();
    const delta = (e.clientY - drag.startY) / Math.max(0.01, zoom / 100);
    const maxPad = Math.max(24, m.pageH / 2 - 48);
    if (drag.which === 'top') {
      customPadTop = Math.max(0, Math.min(maxPad, drag.top + delta));
    } else {
      customPadBottom = Math.max(0, Math.min(maxPad, drag.bottom - delta));
    }
    document.documentElement.style.setProperty('--page-pad-top', (customPadTop != null ? customPadTop : m.padTop) + 'px');
    document.documentElement.style.setProperty('--page-pad-bottom', (customPadBottom != null ? customPadBottom : m.padBottom) + 'px');
    buildRuler();
  });
  document.addEventListener('pointerup', () => {
    if (!drag) return;
    drag = null;
    document.body.classList.remove('ruler-v-dragging');
    applyPageSetup();
    afterEdit();
    setStatus('Page margin update ho gaya');
  });
}
function bindMarginDrag() {
  let drag = null;
  const start = (which, e) => {
    const m = rulerPageMetrics();
    drag = {
      which, startX: e.clientX, scale: Math.max(0.01, zoom / 100),
      left: customPadLeft != null ? customPadLeft : m.padLeft,
      right: customPadRight != null ? customPadRight : m.padRight,
      pageW: m.pageW
    };
    e.preventDefault();
    saveSel();
    suppressRulerClick = true;
    document.body.classList.add('ruler-dragging');
  };
  const bind = (id, which) => {
    const el = $(id);
    if (el) el.addEventListener('pointerdown', (e) => start(which, e));
  };
  bind('#rulerMLeft', 'left');
  bind('#rulerMRight', 'right');
  // The whole grey margin zone is a drag target too (like grabbing the
  // grey/white boundary in Word) — this is much easier to hit than a 1px line.
  bind('#rulerMarginLeft', 'left');
  bind('#rulerMarginRight', 'right');

  document.addEventListener('pointermove', (e) => {
    if (!drag) return;
    const dx = (e.clientX - drag.startX) / drag.scale;
    const minText = 120;
    if (drag.which === 'left') {
      customPadLeft = Math.max(0, Math.min(drag.pageW - drag.right - minText, drag.left + dx));
      document.documentElement.style.setProperty('--page-pad-left', customPadLeft + 'px');
    } else {
      customPadRight = Math.max(0, Math.min(drag.pageW - drag.left - minText, drag.right - dx));
      document.documentElement.style.setProperty('--page-pad-right', customPadRight + 'px');
    }
    buildRuler();
  });
  document.addEventListener('pointerup', () => {
    if (!drag) return;
    drag = null;
    document.body.classList.remove('ruler-dragging');
    suppressRulerClick = true;
    setTimeout(() => { suppressRulerClick = false; }, 0);
    applyPageSetup();
    afterEdit();
    setStatus('Page margin update ho gaya');
  });
}
function bindTableColDrag() {
  const layer = $('#rulerTableCols');
  if (!layer) return;
  let drag = null;
  layer.addEventListener('pointerdown', (e) => {
    const h = e.target && e.target.closest ? e.target.closest('.rtcol') : null;
    if (!h) return;
    const ctx = tableRulerContext();
    if (!ctx) return;
    const edge = h.dataset.edge || '';
    const ci = parseInt(h.dataset.ci, 10);
    const scale = Math.max(0.01, zoom / 100);
    e.preventDefault();
    e.stopPropagation();
    const widths = ctx.cells.map((c) => c.getBoundingClientRect().width / scale);
    const total = widths.reduce((sum, w) => sum + w, 0);
    ctx.cells.forEach((c, i) => { c.style.width = widths[i].toFixed(2) + 'px'; });
    ctx.table.style.width = total.toFixed(2) + 'px';
    if (edge === 'right') {
      drag = {
        mode: 'right', table: ctx.table, last: ctx.cells[ctx.cells.length - 1],
        startX: e.clientX, scale, baseW: total, baseLast: widths[widths.length - 1]
      };
    } else {
      const a = ctx.cells[ci], b = ctx.cells[ci + 1];
      if (!a || !b) return;
      drag = {
        mode: 'pair', a, b, startX: e.clientX, scale,
        aw: widths[ci], bw: widths[ci + 1]
      };
    }
    saveSel();
    document.body.classList.add('ruler-dragging');
  });
  document.addEventListener('pointermove', (e) => {
    if (!drag) return;
    const dx = (e.clientX - drag.startX) / drag.scale;
    if (drag.mode === 'right') {
      const nw = Math.max(24, drag.baseLast + dx);
      drag.last.style.width = nw.toFixed(2) + 'px';
      drag.table.style.width = (drag.baseW + (nw - drag.baseLast)).toFixed(2) + 'px';
    } else {
      const pair = drag.aw + drag.bw;
      const nw = Math.max(24, Math.min(pair - 24, drag.aw + dx));
      drag.a.style.width = nw.toFixed(2) + 'px';
      drag.b.style.width = (pair - nw).toFixed(2) + 'px';
    }
    renderRulerTableMarks();
  });
  document.addEventListener('pointerup', (e) => {
    if (!drag) return;
    const moved = Math.abs((e.clientX - drag.startX) / drag.scale) > 1;
    drag = null;
    document.body.classList.remove('ruler-dragging');
    if (moved) {
      suppressRulerClick = true;
      setTimeout(() => { suppressRulerClick = false; }, 0);
    }
    positionRulerMarks();
    afterEdit();
    if (moved) setStatus('Column width update ho gaya');
  });
}
function bindRulerDrag() {
  let drag = null;
  const start = (kind, e) => {
    const targets = rulerTargets();
    if (!targets.length) { setStatus('Pehle paragraph me click karo'); return; }
    const m = rulerPageMetrics();
    drag = {
      kind, startX: e.clientX, scale: Math.max(0.01, zoom / 100),
      pageW: m.pageW, pad: m.padLeft, textW: m.textW,
      items: targets.map((b) => ({
        b,
        left: parseFloat(b.style.paddingLeft) || 0,
        first: parseFloat(b.style.textIndent) || 0,
        right: parseFloat(b.style.paddingRight) || 0
      }))
    };
    e.preventDefault();
    document.body.classList.add('ruler-dragging');
    saveSel();
  };
  const bind = (id, kind) => {
    const el = $(id);
    if (el) el.addEventListener('pointerdown', (e) => start(kind, e));
  };
  bind('#rulerLeft', 'left');
  bind('#rulerBoth', 'both');
  bind('#rulerFirst', 'first');
  bind('#rulerRight', 'right');

  document.addEventListener('pointermove', (e) => {
    if (!drag) return;
    const delta = (e.clientX - drag.startX) / drag.scale;
    const maxLeft = drag.textW - 46;
    drag.items.forEach((it) => {
      if (drag.kind === 'left') {
        // Word's hanging-indent triangle keeps the first line fixed.
        const newLeft = Math.max(0, Math.min(maxLeft, it.left + delta));
        it.b.style.paddingLeft = newLeft + 'px';
        it.b.style.textIndent = (it.left + it.first - newLeft) + 'px';
      } else if (drag.kind === 'both') {
        // The small square below the ruler moves left indent and first line.
        it.b.style.paddingLeft = Math.max(0, Math.min(maxLeft, it.left + delta)) + 'px';
      } else if (drag.kind === 'first') {
        it.b.style.textIndent = Math.max(-90, Math.min(drag.textW - 24, it.first + delta)) + 'px';
      } else {
        it.b.style.paddingRight = Math.max(0, Math.min(maxLeft, it.right - delta)) + 'px';
      }
    });
    positionRulerMarks();
  });
  document.addEventListener('pointerup', () => {
    if (!drag) return;
    drag = null;
    document.body.classList.remove('ruler-dragging');
    afterEdit();
    setStatus('Indent update ho gaya');
  });

  // Word: double-click on the bottom half of the horizontal ruler (or on a
  // tab marker) opens the Tabs dialog; double-click in the indent area opens
  // the Paragraph dialog. The vertical ruler opens Page Setup.
  const hr = $('#ruler');
  if (hr) {
    hr.addEventListener('dblclick', (e) => {
      e.preventDefault();
      // the clicks of this double-click must not leave a tab stop behind
      if (lastTabAdd && Date.now() - lastTabAdd.time < 600) {
        (lastTabAdd.snaps || []).forEach((s) => setBlockTabs(s.b, s.prev));
        lastTabAdd = null;
        positionRulerMarks();
      }
      const mk = e.target && e.target.closest ? e.target.closest('.rtab') : null;
      const mh = e.target && e.target.closest ? e.target.closest('.ruler-mhandle') : null;
      const tc = e.target && e.target.closest ? e.target.closest('.rtcol') : null;
      const rect = hr.getBoundingClientRect();
      const bottomHalf = (e.clientY - rect.top) >= rect.height / 2;
      if (mh) pageSetupModal();
      else if (tc) return;
      else if (mk || bottomHalf) tabsDialog(mk ? (parseFloat(mk.style.left) - rulerPageMetrics().padLeft) : null);
      else paragraphDialog();
    });
  }
  const vr = $('#rulerV');
  if (vr) vr.addEventListener('dblclick', (e) => { e.preventDefault(); pageSetupModal(); });

  bindRulerTabs();
}

/* tab selector box, click-to-add, tab marker dragging */
function bindRulerTabs() {
  const selBtn = $('#rulerTabSel');
  if (selBtn) {
    selBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      tabSelIdx = (tabSelIdx + 1) % TAB_TYPES.length;
      const t = TAB_TYPES[tabSelIdx];
      const g = $('#rulerTabSelGlyph');
      if (g) g.textContent = t.glyph;
      selBtn.title = t.name;
      setStatus(t.name + ' selected');
    });
  }

  const hr = $('#ruler');
  if (hr) {
    // single click on the bottom half of the ruler adds a tab stop
    hr.addEventListener('click', (e) => {
      if (suppressRulerClick) return;
      if (e.target && e.target.closest && (e.target.closest('.ruler-indent') || e.target.closest('.rtab') ||
        e.target.closest('.ruler-mhandle') || e.target.closest('.rtcol'))) return;
      const rect = hr.getBoundingClientRect();
      if ((e.clientY - rect.top) < rect.height / 2) return; // top half = indent zone
      const targets = rulerTargets();
      if (!targets.length) { setStatus('Pehle paragraph me click karo'); return; }
      const scale = Math.max(0.01, zoom / 100);
      const m = rulerPageMetrics();
      const x = (e.clientX - rect.left) / scale;
      const pos = Math.round((x - m.padLeft) * 10) / 10;
      const snaps = targets.map((b) => ({ b, prev: blockTabs(b) }));
      targets.forEach((b) => addBlockTab(b, pos, TAB_TYPES[tabSelIdx].id));
      lastTabAdd = { pos, time: Date.now(), snaps };
      positionRulerMarks();
      afterEdit();
      setStatus('Tab stop set: ' + (pos / RULER_CM).toFixed(2) + ' cm');
    });
  }

  // drag a tab marker to move it; drop it off the ruler to delete it
  const layer = $('#rulerTabStops');
  let tabDrag = null;
  if (layer) {
    layer.addEventListener('pointerdown', (e) => {
      const mk = e.target.closest ? e.target.closest('.rtab') : null;
      if (!mk) return;
      e.preventDefault();
      e.stopPropagation();
      const m = rulerPageMetrics();
      tabDrag = {
        mk, startX: e.clientX, startY: e.clientY,
        scale: Math.max(0.01, zoom / 100),
        base: parseFloat(mk.style.left) - m.padLeft,
        moved: false
      };
      saveSel();
      document.body.classList.add('ruler-dragging');
    });
  }
  document.addEventListener('pointermove', (e) => {
    if (!tabDrag) return;
    const m = rulerPageMetrics();
    const dx = (e.clientX - tabDrag.startX) / tabDrag.scale;
    const dy = (e.clientY - tabDrag.startY) / tabDrag.scale;
    if (Math.abs(dx) > 2 || Math.abs(dy) > 2) tabDrag.moved = true;
    const x = m.padLeft + tabDrag.base + dx;
    tabDrag.mk.style.left = x.toFixed(2) + 'px';
    const idx = parseInt(tabDrag.mk.dataset.i, 10);
    const block = rulerBlock();
    if (block) {
      const arr = blockTabs(block);
      if (arr[idx]) { arr[idx].pos = x - m.padLeft; setBlockTabs(block, arr); }
    }
  });
  document.addEventListener('pointerup', (e) => {
    if (!tabDrag) return;
    const d = tabDrag;
    tabDrag = null;
    document.body.classList.remove('ruler-dragging');
    if (d.moved) {
      suppressRulerClick = true;
      setTimeout(() => { suppressRulerClick = false; }, 0);
    }
    if (!d.moved) return;
    const hrEl = $('#ruler');
    const rect = hrEl ? hrEl.getBoundingClientRect() : null;
    const offRuler = !rect || e.clientX < rect.left || e.clientX > rect.right ||
      e.clientY < rect.top || e.clientY > rect.bottom;
    const orig = d.base;
    const idx = parseInt(d.mk.dataset.i, 10);
    const finalPos = parseFloat(d.mk.style.left) - rulerPageMetrics().padLeft;
    if (offRuler) {
      rulerTargets().forEach((b) => {
        const arr = blockTabs(b).filter((t) =>
          Math.abs(t.pos - orig) > 0.5 && Math.abs(t.pos - finalPos) > 0.5);
        setBlockTabs(b, arr);
      });
      positionRulerMarks();
      afterEdit();
      setStatus('Tab stop clear ho gaya');
      return;
    }
    // propagate the final position to the other selected paragraphs
    rulerTargets().forEach((b) => {
      if (b === rulerBlock()) return;
      const arr = blockTabs(b).filter((t) => Math.abs(t.pos - orig) > 0.5);
      arr.push({ pos: finalPos, type: d.mk.dataset.type || 'left', leader: 'none' });
      arr.sort((a, c) => a.pos - c.pos);
      setBlockTabs(b, arr);
    });
    positionRulerMarks();
    afterEdit();
    setStatus('Tab stop set: ' + (finalPos / RULER_CM).toFixed(2) + ' cm');
  });
}

function toggleRuler() {
  const r = $('#ruler');
  r.classList.toggle('hidden');
  const v = $('#rulerV');
  if (v) v.classList.toggle('hidden');
  const on = !r.classList.contains('hidden');
  const ts = $('#rulerTabSel');
  if (ts) ts.classList.toggle('hidden', !on);
  $('#btnRuler').classList.toggle('on', on);
  if (on) buildRuler();
  setStatus(on ? 'Ruler ON' : 'Ruler OFF');
}
function toggleGridlines() {
  editor.classList.toggle('gridlines');
  const on = editor.classList.contains('gridlines');
  $('#btnGridlines').classList.toggle('on', on);
  setStatus(on ? 'Gridlines ON' : 'Gridlines OFF');
}
function buildNavList() {
  const heads = headingList();
  const box = $('#navList');
  if (!heads.length) {
    box.innerHTML = '<p class="nav-empty">Headings yahan dikhengi.<br>Home → Styles se Heading 1/2/3 lagao.</p>';
    return;
  }
  box.innerHTML = heads.map((h) =>
    '<button class="nav-item lvl-' + Math.min(3, h.level) + '" data-target="' + h.id + '">' + escapeHtml(h.text || '(untitled)') + '</button>').join('');
  $$('#navList .nav-item').forEach((b) => {
    b.onclick = () => {
      const t = editor.querySelector('[id="' + b.dataset.target + '"]');
      if (t) { t.scrollIntoView({ behavior: 'smooth', block: 'center' }); const r = document.createRange(); r.selectNodeContents(t); const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); }
    };
  });
}
function toggleNavPane() {
  const pane = $('#navPane');
  pane.classList.toggle('hidden');
  const on = !pane.classList.contains('hidden');
  $('#btnNavPane').classList.toggle('on', on);
  if (on) buildNavList();
  setStatus(on ? 'Navigation pane ON' : 'Navigation pane OFF');
}
function fitPageWidth() {
  const wrap = document.querySelector('#workspace');
  const pageW = parseFloat(getComputedStyle(document.documentElement).getPropertyValue('--page-w')) || 794;
  if (!wrap) return;
  const avail = wrap.clientWidth - 80;
  setZoom(Math.min(200, Math.max(50, Math.round((avail / pageW) * 100))));
  setStatus('Page width fit: ' + zoom + '%');
}

/* ---------------- review extras ---------------- */
const THESAURUS = {
  good: ['fine', 'excellent', 'great', 'nice', 'positive'],
  bad: ['poor', 'weak', 'inferior', 'negative'],
  happy: ['glad', 'pleased', 'content', 'joyful'],
  sad: ['unhappy', 'gloomy', 'down', 'sorrowful'],
  fast: ['quick', 'rapid', 'swift', 'speedy'],
  slow: ['sluggish', 'gradual', 'delayed'],
  important: ['significant', 'key', 'crucial', 'vital'],
  work: ['job', 'task', 'labour', 'effort'],
  help: ['assist', 'support', 'aid'],
  show: ['display', 'reveal', 'present'],
  start: ['begin', 'commence', 'launch'],
  end: ['finish', 'conclude', 'stop'],
  big: ['large', 'huge', 'massive'],
  small: ['tiny', 'little', 'minor'],
  beautiful: ['lovely', 'pretty', 'attractive'],
  smart: ['clever', 'intelligent', 'bright'],
  hard: ['difficult', 'tough', 'challenging'],
  easy: ['simple', 'effortless', 'straightforward']
};
function thesaurusModal() {
  const sel = window.getSelection();
  const word = (sel && editor.contains(sel.anchorNode) ? sel.toString() : '').trim().split(/\s+/)[0] || '';
  const key = word.toLowerCase().replace(/[^a-z]/g, '');
  const list = THESAURUS[key] || [];
  openModal('Thesaurus', '' +
    '<label>Word<input type="text" id="thWord" value="' + escapeHtml(word || 'good') + '"></label>' +
    '<div id="thResult" style="margin-top:8px"></div>' +
    '<p class="hint-text">Offline thesaurus — common English words ke synonyms.</p>',
    [
      { label: 'Close' },
      { label: 'Replace', primary: true, onClick: () => {
        const w = ($('#thWord').value || '').trim();
        if (!w || !hasEditorSelection()) { setStatus('Replace ke liye word select karo'); return; }
        document.execCommand('insertText', false, w);
        afterEdit();
      } }
    ],
    () => {
      const run = () => {
        const w = ($('#thWord').value || '').toLowerCase().replace(/[^a-z]/g, '');
        const syns = THESAURUS[w] || [];
        $('#thResult').innerHTML = syns.length
          ? '<div class="row" style="flex-wrap:wrap">' + syns.map((s) => '<button class="mbtn" data-syn="' + escapeHtml(s) + '">' + escapeHtml(s) + '</button>').join('') + '</div>'
          : '<p class="hint-text">Is word ke synonyms nahi mile. Doosra word try karo.</p>';
        $$('#thResult [data-syn]').forEach((b) => { b.onclick = () => { $('#thWord').value = b.dataset.syn; }; });
      };
      $('#thWord').addEventListener('input', run);
      run();
    });
}
function readAloud() {
  if (!('speechSynthesis' in window)) { setStatus('Read Aloud is machine par available nahi'); return; }
  if (spokenUtterance) { window.speechSynthesis.cancel(); spokenUtterance = null; setStatus('Read Aloud stopped'); return; }
  const sel = window.getSelection();
  const text = (sel && editor.contains(sel.anchorNode) && sel.toString().trim()) ? sel.toString() : docText();
  if (!text.trim()) { setStatus('Padhne ke liye text nahi hai'); return; }
  const u = new SpeechSynthesisUtterance(text.slice(0, 5000));
  u.lang = /[\u0900-\u097F]/.test(text) ? 'hi-IN' : 'en-IN';
  u.rate = 1;
  u.onend = () => { spokenUtterance = null; $('#btnReadAloud').classList.remove('on'); };
  spokenUtterance = u;
  $('#btnReadAloud').classList.add('on');
  window.speechSynthesis.speak(u);
  setStatus('Read Aloud chal raha hai — dobara dabao stop ke liye');
}
const MINI_DICT = {
  hello: 'नमस्ते', thanks: 'धन्यवाद', thank: 'धन्यवाद', yes: 'हाँ', no: 'नहीं', please: 'कृपया',
  water: 'पानी', food: 'खाना', book: 'किताब', house: 'घर', home: 'घर', school: 'स्कूल', teacher: 'शिक्षक',
  student: 'छात्र', friend: 'मित्र', mother: 'माँ', father: 'पिता', brother: 'भाई', sister: 'बहन',
  good: 'अच्छा', bad: 'बुरा', big: 'बड़ा', small: 'छोटा', love: 'प्यार', peace: 'शांति',
  work: 'काम', time: 'समय', day: 'दिन', night: 'रात', today: 'आज', tomorrow: 'कल',
  'नमस्ते': 'hello', 'धन्यवाद': 'thanks', 'पानी': 'water', 'खाना': 'food', 'किताब': 'book',
  'घर': 'home', 'स्कूल': 'school', 'शिक्षक': 'teacher', 'छात्र': 'student', 'मित्र': 'friend',
  'माँ': 'mother', 'पिता': 'father', 'भाई': 'brother', 'बहन': 'sister', 'अच्छा': 'good',
  'बुरा': 'bad', 'बड़ा': 'big', 'छोटा': 'small', 'प्यार': 'love', 'शांति': 'peace', 'काम': 'work'
};
function translateModal() {
  const sel = window.getSelection();
  const preset = (sel && editor.contains(sel.anchorNode) ? sel.toString() : '').trim();
  openModal('Translate (offline)', '' +
    '<label>Text<textarea id="trText" style="min-height:80px">' + escapeHtml(preset) + '</textarea></label>' +
    '<div class="diff-view" id="trOut"><span class="hint-text">Translate dabao — common words ka offline dictionary result yahan aayega.</span></div>' +
    '<p class="hint-text">Note: ye offline mini-dictionary hai, poora machine translation nahi.</p>',
    [
      { label: 'Close' },
      { label: 'Translate', primary: true, close: false, onClick: () => {
        const src = $('#trText').value || '';
        const out = src.replace(/[A-Za-z\u0900-\u097F]+/g, (w) => {
          const k = w.toLowerCase();
          const hit = MINI_DICT[k] || MINI_DICT[w];
          if (!hit) return w;
          return w[0] === w[0].toUpperCase() ? hit.charAt(0).toUpperCase() + hit.slice(1) : hit;
        });
        $('#trOut').innerHTML = escapeHtml(out).replace(/\n/g, '<br>');
      } }
    ]);
}

/* ---------------- help ---------------- */
function helpModal() {
  openModal('Help — Docs Editor', '' +
    '<div class="help-body">' +
    '<h4>Krutidev / Unicode</h4>' +
    '<p>1) <b>⚡ Convert</b> dabao — poora document ya selected text convert hota hai (auto-detect).</p>' +
    '<p>2) Krutidev me type karne ke liye Home → <b>Kruti Font</b> ON karo, type karo, phir Convert.</p>' +
    '<p>3) K→U / U→K buttons se direction force kar sakte ho. Shortcut: Ctrl+Shift+C.</p>' +
    '<h4>File</h4>' +
    '<p>.doc (Word-compatible HTML), .html, .txt save; .docx text import; PDF export; print.</p>' +
    '<h4>Tips</h4>' +
    '<p>Status bar me messages dikhte hain. Autosave localStorage me hota hai.</p>' +
    '</div>',
    [{ label: 'Close', primary: true }]);
}
function shortcutsModal() {
  const rows = [
    ['Ctrl+S', 'Save'], ['Ctrl+Shift+S', 'Save As'], ['Ctrl+O', 'Open'], ['Ctrl+N', 'New'],
    ['Ctrl+P', 'Print'], ['Ctrl+F', 'Find'], ['Ctrl+H', 'Replace'], ['Ctrl+Shift+C', 'Convert Krutidev ⇄ Unicode'],
    ['Ctrl+B / I / U', 'Bold / Italic / Underline'], ['Ctrl+Z / Y', 'Undo / Redo'],
    ['Ctrl+= / Ctrl+-', 'Zoom in / out'], ['Ctrl+0', 'Zoom 100%'], ['Esc', 'Modal / Focus mode close']
  ];
  openModal('Keyboard Shortcuts', '<table class="shortcut-table">' +
    rows.map((r) => '<tr><td><kbd>' + escapeHtml(r[0]) + '</kbd></td><td>' + escapeHtml(r[1]) + '</td></tr>').join('') +
    '</table>', [{ label: 'Close', primary: true }]);
}

/* ---------------- backstage (File) ---------------- */
function fileModal() {
  openModal('File', '' +
    '<div class="backstage">' +
    '<div class="bs-actions">' +
    '<button class="bs-btn" data-bs="new"><span class="bs-ico">📄</span><b>New</b><span>Blank document</span></button>' +
    '<button class="bs-btn" data-bs="open"><span class="bs-ico">📂</span><b>Open</b><span>.doc .html .txt .docx</span></button>' +
    '<button class="bs-btn" data-bs="save"><span class="bs-ico">💾</span><b>Save</b><span>Ctrl+S</span></button>' +
    '<button class="bs-btn" data-bs="saveAs"><span class="bs-ico">🗃</span><b>Save As</b><span>New file / copy</span></button>' +
    '<button class="bs-btn" data-bs="pdf"><span class="bs-ico">📕</span><b>Export PDF</b><span>PDF file banao</span></button>' +
    '<button class="bs-btn" data-bs="print"><span class="bs-ico">🖨</span><b>Print</b><span>Ctrl+P</span></button>' +
    '<button class="bs-btn" data-bs="pageSetup"><span class="bs-ico">⚙</span><b>Page Setup</b><span>Margins / size</span></button>' +
    '<button class="bs-btn" data-bs="about"><span class="bs-ico">ℹ</span><b>About</b><span>Version & info</span></button>' +
    '</div>' +
    '<div class="bs-info">' +
    '<div>Document: <b>' + escapeHtml($('#docTitle').textContent) + '</b></div>' +
    '<div>Location: <b>' + escapeHtml(currentPath || 'Not saved yet') + '</b></div>' +
    '<div>Words: <b>' + ($('#stWords').textContent || '0') + '</b></div>' +
    '<div>Pages: <b>' + ($('#stPages').textContent || '1') + '</b></div>' +
    '</div></div>',
    [{ label: 'Close', primary: true }],
    () => {
      $$('#modalBody [data-bs]').forEach((b) => {
        b.onclick = async () => {
          const a = b.dataset.bs;
          closeModal();
          await new Promise((r) => setTimeout(r, 20));
          if (a === 'new') newDoc();
          else if (a === 'open') openDoc();
          else if (a === 'save') saveDoc();
          else if (a === 'saveAs') saveDocAs();
          else if (a === 'print') printDoc();
          else if (a === 'pageSetup') pageSetupModal();
          else if (a === 'about') aboutModal();
          else if (a === 'pdf') exportPDF();
        };
      });
    },
    { wide: true });
}
async function exportPDF() {
  if (!window.officeAPI || !window.officeAPI.exportPDF) { setStatus('PDF export available nahi'); return; }
  const def = ($('#docTitle').textContent || 'Document').replace(/[\\/:*?"<>|]/g, '-') + '.pdf';
  const r = await window.officeAPI.exportPDF(def);
  if (!r) return;
  if (r.ok) setStatus('PDF export: ' + r.path);
  else openModal('PDF export fail', '<p>' + escapeHtml(r.error || 'Unknown error') + '</p>', [{ label: 'OK', primary: true }]);
}

/* ---------------- Word-like right-click menu ---------------- */
let ctxMenuEl = null;
let lastCtxX = 40;
let lastCtxY = 40;

function ensureCtxMenu() {
  if (ctxMenuEl) return ctxMenuEl;
  const m = document.createElement('div');
  m.id = 'ctxMenu';
  m.className = 'ctx-menu hidden';
  m.setAttribute('role', 'menu');
  document.body.appendChild(m);
  m.addEventListener('mousedown', (e) => { e.preventDefault(); });
  m.addEventListener('click', (e) => {
    const item = e.target.closest('.ctx-item, .ctx-po');
    if (!item || item.classList.contains('disabled')) return;
    const action = item.dataset.action;
    closeCtxMenu();
    runCtxAction(action);
  });
  document.addEventListener('mousedown', (e) => {
    if (m.classList.contains('hidden')) return;
    if (m.contains(e.target)) return;
    if (ctxSubEl && ctxSubEl.contains(e.target)) return;
    closeCtxMenu();
  }, true);
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !m.classList.contains('hidden')) closeCtxMenu();
  });
  window.addEventListener('resize', closeCtxMenu);
  window.addEventListener('blur', closeCtxMenu);
  document.addEventListener('scroll', () => {
    if (!m.classList.contains('hidden')) closeCtxMenu();
  }, true);
  ctxMenuEl = m;
  return m;
}
function closeCtxMenu() {
  hideCtxSub();
  if (ctxMenuEl) ctxMenuEl.classList.add('hidden');
}
function ctxAddItem(menu, icon, label, action, opts) {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = 'ctx-item';
  b.dataset.action = action;
  b.setAttribute('role', 'menuitem');
  const ic = document.createElement('span');
  ic.className = 'ci';
  ic.textContent = icon || '';
  const tx = document.createElement('span');
  tx.className = 'cl';
  tx.textContent = label;
  b.appendChild(ic);
  b.appendChild(tx);
  if (opts && opts.hint) {
    const k = document.createElement('span');
    k.className = 'kbd';
    k.textContent = opts.hint;
    b.appendChild(k);
  }
  if (opts && opts.disabled) { b.classList.add('disabled'); b.disabled = true; }
  menu.appendChild(b);
  return b;
}
function ctxAddSep(menu) {
  const d = document.createElement('div');
  d.className = 'ctx-sep';
  menu.appendChild(d);
}
// Word-style submenu (Insert / Delete / Select) — hover ya click par khulta hai.
let ctxSubEl = null;
function hideCtxSub() {
  if (ctxSubEl) { ctxSubEl.remove(); ctxSubEl = null; }
}
function ctxAddSub(menu, icon, label, entries) {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = 'ctx-item ctx-sub';
  b.setAttribute('role', 'menuitem');
  b.setAttribute('aria-haspopup', 'menu');
  const ic = document.createElement('span');
  ic.className = 'ci';
  ic.textContent = icon || '';
  const tx = document.createElement('span');
  tx.className = 'cl';
  tx.textContent = label;
  const ar = document.createElement('span');
  ar.className = 'arrow';
  ar.textContent = '▸';
  b.appendChild(ic);
  b.appendChild(tx);
  b.appendChild(ar);
  b.addEventListener('mouseenter', () => ctxOpenSub(b));
  b.addEventListener('click', (e) => { e.stopPropagation(); ctxOpenSub(b); });
  b.addEventListener('mouseleave', () => {
    setTimeout(() => {
      if (ctxSubEl && ctxSubEl._parent === b && !b.matches(':hover') && !ctxSubEl.matches(':hover')) hideCtxSub();
    }, 140);
  });
  b._ctxEntries = entries;
  menu.appendChild(b);
  return b;
}
function ctxOpenSub(parent) {
  if (ctxSubEl && ctxSubEl._parent === parent) return;
  hideCtxSub();
  const sub = document.createElement('div');
  sub.className = 'ctx-menu ctx-submenu';
  sub.setAttribute('role', 'menu');
  sub._parent = parent;
  parent._ctxEntries.forEach((e) => ctxAddItem(sub, e.icon, e.label, e.action, e.opts));
  document.body.appendChild(sub);
  ctxSubEl = sub;
  sub.style.left = '-9999px';
  sub.style.top = '-9999px';
  const r = parent.getBoundingClientRect();
  const mw = sub.offsetWidth;
  const mh = sub.offsetHeight;
  let left = r.right - 2;
  let top = r.top - 5;
  if (left + mw + 6 > window.innerWidth) left = Math.max(6, r.left - mw + 2);
  if (top + mh + 6 > window.innerHeight) top = Math.max(6, window.innerHeight - mh - 6);
  sub.style.left = left + 'px';
  sub.style.top = top + 'px';
  sub.addEventListener('mousedown', (e) => { e.preventDefault(); });
  sub.addEventListener('mouseleave', () => {
    setTimeout(() => {
      if (ctxSubEl === sub && !sub.matches(':hover') && !parent.matches(':hover')) hideCtxSub();
    }, 140);
  });
  sub.addEventListener('click', (e) => {
    const item = e.target.closest('.ctx-item');
    if (!item || item.classList.contains('disabled')) return;
    closeCtxMenu();
    runCtxAction(item.dataset.action);
  });
}
// Paste Options strip (Word ke menu ke top par)
function ctxAddPasteOpts(menu, disabled) {
  const wrap = document.createElement('div');
  wrap.className = 'ctx-paste-opts';
  const lbl = document.createElement('span');
  lbl.className = 'ctx-po-label';
  lbl.textContent = 'Paste Options:';
  wrap.appendChild(lbl);
  [['A', 'Keep Source Formatting (K)'],
   ['a̅', 'Merge Formatting (M)'],
   ['A', 'Keep Text Only (T)']].forEach(([glyph, title]) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'ctx-po' + (disabled ? ' disabled' : '');
    b.dataset.action = 'paste';
    b.title = title;
    b.textContent = glyph;
    if (disabled) b.disabled = true;
    wrap.appendChild(b);
  });
  menu.appendChild(wrap);
}
// Right-click should place the caret where the user clicked, unless the
// click landed inside the current selection (Word keeps the selection).
function ctxPrepare(x, y) {
  const sel = window.getSelection();
  if (!sel) return;
  let targetEl = null;
  try { targetEl = document.elementFromPoint(x, y); } catch (e) {}
  // Agar image/wrap/object par right-click hua to usko select karo taaki Cut/Copy kaam kare
  if (targetEl && editor.contains(targetEl)) {
    const img = targetEl.tagName === 'IMG' ? targetEl : (targetEl.closest ? targetEl.closest('img') : null);
    const wrap = targetEl.classList && targetEl.classList.contains('img-wrap') ? targetEl
      : (targetEl.closest ? targetEl.closest('.img-wrap') : null);
    const objWrap = wrap || img;
    if (objWrap) {
      try {
        const r = document.createRange();
        r.selectNode(objWrap);
        sel.removeAllRanges();
        sel.addRange(r);
        saveSel();
        return;
      } catch (e) {}
    }
    // SmartArt / shapes / svg / textbox / chart objects (table ko skip karo)
    const chartWrap = targetEl.closest ? targetEl.closest('.doc-chart-wrap') : null;
    if (chartWrap && editor.contains(chartWrap)) {
      try {
        const r = document.createRange();
        r.selectNode(chartWrap);
        sel.removeAllRanges();
        sel.addRange(r);
        saveSel();
        return;
      } catch (e) {}
    }
    const smartWrap = targetEl.closest ? targetEl.closest('.smartart-wrap') : null;
    if (smartWrap && editor.contains(smartWrap)) {
      try {
        const r = document.createRange();
        r.selectNode(smartWrap);
        sel.removeAllRanges();
        sel.addRange(r);
        saveSel();
        return;
      } catch (e) {}
    }
    const obj = targetEl.closest ? targetEl.closest('svg, .doc-shape, .doc-textbox, .doc-signature, .doc-smartart') : null;
    if (obj && obj !== editor) {
      // agar svg chart ke andar hai to wrap select karo
      const cw = obj.closest ? obj.closest('.doc-chart-wrap') : null;
      if (cw) {
        try {
          const r = document.createRange();
          r.selectNode(cw);
          sel.removeAllRanges();
          sel.addRange(r);
          saveSel();
          return;
        } catch (e) {}
      }
      try {
        const r = document.createRange();
        r.selectNode(obj);
        sel.removeAllRanges();
        sel.addRange(r);
        saveSel();
        return;
      } catch (e) {}
    }
  }
  const hasEditorSel = !!(sel.rangeCount && editor.contains(sel.anchorNode));
  const selected = hasEditorSel && !sel.getRangeAt(0).collapsed;
  let rangeAtPoint = null;
  try { rangeAtPoint = document.caretRangeFromPoint ? document.caretRangeFromPoint(x, y) : null; } catch (e) {}
  if (rangeAtPoint && editor.contains(rangeAtPoint.startContainer)) {
    let inside = false;
    if (selected) {
      try {
        inside = sel.getRangeAt(0).comparePoint(rangeAtPoint.startContainer, rangeAtPoint.startOffset) === 0;
      } catch (e) {}
    }
    if (!inside) {
      const r = document.createRange();
      r.setStart(rangeAtPoint.startContainer, rangeAtPoint.startOffset);
      r.collapse(true);
      sel.removeAllRanges();
      sel.addRange(r);
    }
  }
  saveSel();
}
function showContextMenu(x, y) {
  lastCtxX = x;
  lastCtxY = y;
  closeMLMenu();
  const menu = ensureCtxMenu();
  menu.innerHTML = '';
  hideCtxSub();
  const sel = window.getSelection();
  const editable = !!(editor && editor.isContentEditable);
  const hasSel = !!(sel && sel.rangeCount && editor.contains(sel.anchorNode) && !sel.getRangeAt(0).collapsed);
  const cell = currentCell();
  const inTable = !!cell;

  // Word: menu ke top par Paste Options icons ki strip
  ctxAddPasteOpts(menu, !editable);
  ctxAddItem(menu, '✂', 'Cut', 'cut', { hint: 'Ctrl+X', disabled: !editable || !hasSel });
  ctxAddItem(menu, '⧉', 'Copy', 'copy', { hint: 'Ctrl+C', disabled: !hasSel });
  ctxAddItem(menu, '📋', 'Paste', 'paste', { hint: 'Ctrl+V', disabled: !editable });
  ctxAddSep(menu);

  // Detect object context
  let objEl = null;
  try {
    const elAt = document.elementFromPoint(lastCtxX, lastCtxY);
    if (elAt && editor.contains(elAt)) {
      objEl = elAt.closest ? elAt.closest('.smartart-wrap, .doc-textbox, .doc-shape, .doc-signature, .doc-chart-wrap, .img-wrap') : null;
    }
  } catch (e) {}
  if (inTable) {
    // Word's table menu: Insert / Delete / Select submenus + merge/split/properties
    ctxAddSub(menu, '⤒', 'Insert', [
      { icon: '⤒', label: 'Rows Above', action: 'rowAbove' },
      { icon: '⤓', label: 'Rows Below', action: 'rowBelow' },
      { icon: '⇤', label: 'Columns to the Left', action: 'colLeft' },
      { icon: '⇥', label: 'Columns to the Right', action: 'colRight' }
    ]);
    ctxAddSub(menu, '🗑', 'Delete', [
      { icon: '🗑', label: 'Rows', action: 'delRow' },
      { icon: '🗑', label: 'Columns', action: 'delCol' },
      { icon: '🗑', label: 'Table', action: 'delTable' }
    ]);
    ctxAddSub(menu, '▭', 'Select', [
      { icon: '□', label: 'Select Cell', action: 'selCell' },
      { icon: '▮', label: 'Select Column', action: 'selCol' },
      { icon: '▬', label: 'Select Row', action: 'selRow' },
      { icon: '▦', label: 'Select Table', action: 'selTable' }
    ]);
    ctxAddItem(menu, '⇱⇲', 'Merge Cells', 'mergeCells');
    ctxAddItem(menu, '⇲⇱', 'Split Cells', 'splitCell');
    ctxAddItem(menu, '⤓', 'Split Table', 'splitTable');
    ctxAddItem(menu, '▦', 'Table Properties…', 'tableProps');
    ctxAddSep(menu);
  } else {
    if (objEl) {
      ctxAddItem(menu, '✎', 'Edit Text', 'editObjText', { disabled: !editable });
      ctxAddItem(menu, '↻', 'Rotate 90°', 'rotate90');
      ctxAddSep(menu);
    }
    ctxAddItem(menu, 'A', 'Font…', 'font');
    ctxAddItem(menu, '¶', 'Paragraph…', 'paragraph');
    ctxAddSep(menu);
    ctxAddItem(menu, '•', 'Bullets', 'bullets', { disabled: !editable });
    ctxAddItem(menu, '1.', 'Numbering', 'numbering', { disabled: !editable });
    ctxAddItem(menu, '1.1', 'Multilevel List', 'multilevel', { disabled: !editable });
    ctxAddSep(menu);
  }
  ctxAddItem(menu, '🔗', 'Link…', 'link', { disabled: !editable });
  ctxAddItem(menu, '💬', 'New Comment', 'comment', { disabled: !editable });
  ctxAddSep(menu);
  ctxAddItem(menu, '▭', 'Select All', 'selectAll', { hint: 'Ctrl+A' });

  menu.classList.remove('hidden');
  menu.style.left = '-9999px';
  menu.style.top = '-9999px';
  const pad = 8;
  const mw = menu.offsetWidth;
  const mh = menu.offsetHeight;
  let left = x;
  let top = y;
  if (left + mw + pad > window.innerWidth) left = Math.max(pad, window.innerWidth - mw - pad);
  if (top + mh + pad > window.innerHeight) top = Math.max(pad, y - mh);
  menu.style.left = left + 'px';
  menu.style.top = top + 'px';
}
function ctxSelectAll() {
  editor.focus();
  const r = document.createRange();
  r.selectNodeContents(editor);
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(r);
  saveSel();
  setStatus('Poora document select ho gaya');
}
async function ctxPaste() {
  restoreSel();
  let text = '';
  try { text = await readClipboard(); } catch (e) {}
  if (!text) { setStatus('Clipboard khali hai'); return; }
  restoreSel();
  editor.focus();
  try {
    // newline ko <br> bana kar paste — Word jaisa line break preserve
    document.execCommand('insertHTML', false, escapeHtml(text).replace(/\r?\n/g, '<br>'));
  } catch (e) {
    try { document.execCommand('insertText', false, text); } catch (e2) {}
  }
  afterEdit();
}
function runCtxAction(action) {
  const editable = !!(editor && editor.isContentEditable);
  switch (action) {
    case 'cut': restoreSel(); cmd('cut'); break;
    case 'copy': restoreSel(); cmd('copy'); break;
    case 'paste': ctxPaste(); break;
    case 'rotate90':
      try {
        const img = (typeof selectedImage === 'function') ? selectedImage() : null;
        if (img) {
          const m = (img.style.transform || '').match(/rotate\((-?\d+(?:\.\d+)?)deg\)/);
          let cur = m ? parseFloat(m[1]) : 0;
          cur = (cur + 90) % 360;
          img.style.transform = 'rotate(' + cur + 'deg)';
          break;
        }
        const elAt = document.elementFromPoint(lastCtxX, lastCtxY);
        const shp = elAt && editor.contains(elAt) ? elAt.closest('.doc-shape') : null;
        if (shp) {
          const m = (shp.style.transform || '').match(/rotate\((-?\d+(?:\.\d+)?)deg\)/);
          let cur = m ? parseFloat(m[1]) : 0;
          cur = (cur + 90) % 360;
          shp.style.transform = 'rotate(' + cur + 'deg)';
        }
      } catch (e) {}
      break;
    case 'editObjText':
      try {
        const elAt = document.elementFromPoint(lastCtxX, lastCtxY);
        const obj = elAt && editor.contains(elAt) ? elAt.closest('.smartart-wrap, .doc-textbox, .doc-shape, .doc-signature') : null;
        if (obj) {
          obj.focus && obj.focus();
          const target = obj.classList.contains('smartart-wrap') ? (obj.querySelector('.sa-item') || obj) : obj;
          if (target && target !== obj) {
            const r = document.createRange();
            r.selectNodeContents(target);
            r.collapse(false);
            const sel = window.getSelection();
            sel.removeAllRanges();
            sel.addRange(r);
          } else if (obj.contentEditable === 'true') {
            const r = document.createRange();
            r.selectNodeContents(obj);
            r.collapse(false);
            const sel = window.getSelection();
            sel.removeAllRanges();
            sel.addRange(r);
          }
          editor.focus();
        }
      } catch (e) {}
      break;
    case 'font': restoreSel(); fontDialog(); break;
    case 'paragraph': restoreSel(); paragraphDialog(); break;
    case 'bullets': if (editable) { restoreSel(); cmd('insertUnorderedList'); } break;
    case 'numbering': if (editable) { restoreSel(); cmd('insertOrderedList'); } break;
    case 'multilevel': if (editable) { restoreSel(); showMLMenu(null, lastCtxX + 4, lastCtxY + 4); } break;
    case 'rowAbove': restoreSel(); tableRowAdd(true); break;
    case 'rowBelow': restoreSel(); tableRowAdd(false); break;
    case 'colLeft': restoreSel(); tableColAdd(true); break;
    case 'colRight': restoreSel(); tableColAdd(false); break;
    case 'delRow': restoreSel(); tableDeleteRow(); break;
    case 'delCol': restoreSel(); tableDeleteCol(); break;
    case 'delTable': restoreSel(); tableDelete(); break;
    case 'mergeCells': restoreSel(); mergeCells(); break;
    case 'splitCell': restoreSel(); splitCell(); break;
    case 'splitTable': restoreSel(); splitTable(); break;
    case 'selCell': restoreSel(); selectTableCell(); break;
    case 'selCol': restoreSel(); selectTableColumn(); break;
    case 'selRow': restoreSel(); selectTableRow(); break;
    case 'selTable': restoreSel(); selectWholeTable(); break;
    case 'tableProps': restoreSel(); tablePropertiesModal(); break;
    case 'link': restoreSel(); insertLinkModal(); break;
    case 'comment': restoreSel(); addComment(); break;
    case 'selectAll': ctxSelectAll(); break;
  }
}
function fontDialog() {
  const sel = window.getSelection();
  const node = sel && sel.anchorNode
    ? (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement)
    : editor;
  const cs = getComputedStyle(node || editor);
  const fam = (cs.fontFamily || 'Calibri').split(',')[0].replace(/["']/g, '').trim();
  const size = Math.round(parseFloat(cs.fontSize) || 16);
  const bold = (parseInt(cs.fontWeight, 10) || 400) >= 600;
  const italic = cs.fontStyle === 'italic';
  const underline = (cs.textDecorationLine || '').indexOf('underline') >= 0;
  const faces = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Courier New', 'Cambria', 'Mangal', 'Nirmala UI', 'Kruti Dev 010', 'Poppins'];
  if (faces.indexOf(fam) < 0 && fam) faces.unshift(fam);
  const opts = faces.map((f) => '<option value="' + escapeHtml(f) + '"' + (f === fam ? ' selected' : '') + '>' + escapeHtml(f) + '</option>').join('');
  openModal('Font', '' +
    '<div class="row">' +
      '<label>Font<select id="fdFamily">' + opts + '</select></label>' +
      '<label>Size (px)<input type="number" id="fdSize" min="6" max="200" step="1" value="' + size + '"></label>' +
    '</div>' +
    '<div class="row">' +
      '<label class="check-row"><input type="checkbox" id="fdBold"' + (bold ? ' checked' : '') + '> Bold</label>' +
      '<label class="check-row"><input type="checkbox" id="fdItalic"' + (italic ? ' checked' : '') + '> Italic</label>' +
      '<label class="check-row"><input type="checkbox" id="fdUnderline"' + (underline ? ' checked' : '') + '> Underline</label>' +
    '</div>' +
    '<div class="row"><label>Color<input type="color" id="fdColor" value="#111827"></label></div>',
    [
      { label: 'Cancel' },
      { label: 'OK', primary: true, onClick: () => {
        const family = ($('#fdFamily').value || 'Calibri').trim();
        const fsize = Math.max(6, Math.min(200, +$('#fdSize').value || 16));
        const color = $('#fdColor').value || '#111827';
        const b = $('#fdBold').checked;
        const i = $('#fdItalic').checked;
        const u = $('#fdUnderline').checked;
        restoreSel();
        const s2 = window.getSelection();
        const hasSel = !!(s2 && s2.rangeCount && editor.contains(s2.anchorNode) && !s2.getRangeAt(0).collapsed);
        if (hasSel) {
          ensureEditorSel();
          applyInline('fontFamily', '"' + family + '"');
          applyInline('fontSize', fsize + 'px');
          applyInline('color', color);
          applyInline('fontWeight', b ? '700' : '400');
          applyInline('fontStyle', i ? 'italic' : 'normal');
          if (u) {
            applyInline('textDecorationLine', 'underline');
          } else {
            const ur = window.getSelection();
            if (ur && ur.rangeCount && !ur.getRangeAt(0).collapsed) stripUnderlineFromRange(ur.getRangeAt(0));
          }
        } else {
          editor.focus();
          editor.style.fontFamily = family;
          editor.style.fontSize = fsize + 'px';
          editor.style.color = color;
        }
        afterEdit();
      } }
    ]);
}
function bindPageContextMenu() {
  const page = $('#pageWrap');
  if (!page) return;
  page.addEventListener('contextmenu', (e) => {
    if (!$('#modalMask').classList.contains('hidden')) return;
    e.preventDefault();
    ctxPrepare(e.clientX, e.clientY);
    showContextMenu(e.clientX, e.clientY);
  });
  document.addEventListener('keydown', (e) => {
    const isMenuKey = e.key === 'ContextMenu' || (e.shiftKey && e.key === 'F10');
    if (!isMenuKey) return;
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !editor.contains(sel.anchorNode)) return;
    e.preventDefault();
    saveSel();
    const rect = sel.getRangeAt(0).getBoundingClientRect();
    showContextMenu(rect.left, rect.bottom || rect.top);
  });
}

function bindToolbar() {
  // Prevent buttons from stealing the editor selection.
  document.addEventListener('mousedown', (e) => {
    const b = e.target.closest('button');
    if (b && (b.closest('#ribbon') || b.closest('#tabs') || b.closest('#quick-actions') || b.closest('#titlebar'))) e.preventDefault();
  });

  $$('.tab').forEach((t) => t.addEventListener('click', () => {
    if (t.dataset.tab === 'file') { fileModal(); return; }
    setTab(t.dataset.tab);
  }));

  bindPageContextMenu();

  $$('#ribbon [data-cmd]').forEach((b) => {
    b.addEventListener('click', () => {
      if (b.dataset.cmd === 'underline') { toggleUnderline(); return; }
      cmd(b.dataset.cmd);
    });
  });
  // Toolbar/modal buttons focus na churaayein, warna editor selection collapse ho jaati hai.
  // (Inputs/selects ko chhod kar, taaki font/size dropdowns normal chalein.)
  document.addEventListener('mousedown', (e) => {
    const t = e.target;
    if (!t || !t.closest) return;
    if (t.closest('input, select, textarea, option')) return;
    const btn = t.closest('#ribbon button, #modalMask button');
    if (btn) e.preventDefault();
  }, true);

  // Copy/cut: sirf clean formatting clipboard me jaye (dark-theme color nahi).
  document.addEventListener('copy', (e) => richCopyHandler(e, false), true);
  document.addEventListener('cut', (e) => richCopyHandler(e, true), true);

  $('#fontFamily').addEventListener('change', (e) => {
    const font = e.target.value;
    const sel = window.getSelection();
    const hasSel = !!(sel && sel.rangeCount && editor.contains(sel.anchorNode) && !sel.getRangeAt(0).collapsed);
    if (hasSel) {
      ensureEditorSel();
      applyInline('fontFamily', '"' + font + '"');
      return;
    }
    if (/^kruti/i.test(font)) {
      setKrutiMode(true);
    } else {
      setKrutiMode(false, true);
      editor.style.fontFamily = font;
      $('#fontFamily').value = font;
      setStatus('Font: ' + font);
    }
    afterEdit();
  });
  $('#fontSize').addEventListener('change', (e) => {
    ensureEditorSel();
    applyInline('fontSize', e.target.value + 'px');
  });
  $('#styleSelect').addEventListener('change', (e) => {
    ensureEditorSel();
    cmd('formatBlock', e.target.value);
  });
  $('#lineSpacing').addEventListener('change', (e) => {
    ensureEditorSel();
    const v = e.target.value;
    const blocks = selectedBlocks();
    if (blocks.length) blocks.forEach((b) => b.style.lineHeight = v);
    else editor.style.lineHeight = v;
    afterEdit();
  });
  $('#foreColor').addEventListener('change', (e) => { ensureEditorSel(); cmd('foreColor', e.target.value); });
  $('#hiliteColor').addEventListener('change', (e) => { ensureEditorSel(); cmd('hiliteColor', e.target.value); });

  $('#btnFind').addEventListener('click', () => findReplaceModal(false));
  $('#btnReplace').addEventListener('click', () => findReplaceModal(true));
  $('#btnTable').addEventListener('click', insertTableModal);
  $('#btnImage').addEventListener('click', insertImage);
  $('#btnLink').addEventListener('click', insertLinkModal);
  $('#btnPageBreak').addEventListener('click', () => insertHtmlAtCursor('<div class="page-break"></div><p><br></p>'));
  $('#btnHR').addEventListener('click', () => cmd('insertHorizontalRule'));
  $('#btnDate').addEventListener('click', insertDateTime);
  $('#btnSymbol').addEventListener('click', insertSymbolModal);
  $('#btnHeader').addEventListener('click', () => insertHeaderFooter('header'));
  $('#btnFooter').addEventListener('click', () => insertHeaderFooter('footer'));
  $('#btnSpell').addEventListener('click', () => {
    editor.spellcheck = !editor.spellcheck;
    $('#btnSpell').innerHTML = (editor.spellcheck ? '✓' : '✗') + '<span>Spell Check: ' + (editor.spellcheck ? 'On' : 'Off') + '</span>';
    afterEdit();
  });
  $('#btnCount').addEventListener('click', wordCountModal);
  $('#btnComment').addEventListener('click', addComment);
  $('#btnClearComments').addEventListener('click', () => {
    $$('.doc-comment', editor).forEach((s) => {
      const parent = s.parentNode;
      while (s.firstChild) parent.insertBefore(s.firstChild, s);
      parent.removeChild(s);
    });
    afterEdit();
  });

  $('#pageSize').addEventListener('change', applyPageSetup);
  $('#orientation').addEventListener('change', applyPageSetup);
  $('#margins').addEventListener('change', () => {
    customPad = null; customPadTop = null; customPadBottom = null;
    customPadLeft = null; customPadRight = null;
    applyPageSetup();
  });
  $('#pageColor').addEventListener('input', (e) => { pageBgColor = e.target.value; renderPageBgs(); afterEdit(); });
  $('#resetPageColor').addEventListener('click', () => { $('#pageColor').value = '#ffffff'; pageBgColor = '#ffffff'; renderPageBgs(); afterEdit(); });
  $('#zoomRange').addEventListener('input', (e) => setZoom(+e.target.value));
  $('#zoomReset').addEventListener('click', () => setZoom(100));
  $('#sbZoom').addEventListener('click', () => setZoom(100));
  $('#toggleDark').addEventListener('click', () => { document.body.classList.toggle('dark'); afterEdit(); });
  $('#toggleFocus').addEventListener('click', () => { document.body.classList.toggle('focus-mode'); });
  $('#langSelect').addEventListener('change', (e) => { $('#sbLang').textContent = e.target.value; afterEdit(); });

  // quick actions
  $('#qaSave').addEventListener('click', saveDoc);
  $('#qaPrint').addEventListener('click', printDoc);
  $('#qaConvert').addEventListener('click', () => convertInPlace('auto'));

  // in-place Krutidev ⇄ Unicode
  $('#btnConvertAuto').addEventListener('click', () => convertInPlace('auto'));
  $('#btnK2U').addEventListener('click', () => convertInPlace('k2u'));
  $('#btnU2K').addEventListener('click', () => convertInPlace('u2k'));
  $('#btnKrutiMode').addEventListener('click', () => { setKrutiMode(!krutiMode); saveLocal(); });

  // modal close
  $('#modalClose').addEventListener('click', closeModal);
  $('#modalMask').addEventListener('click', (e) => { if (e.target === $('#modalMask')) closeModal(); });

  // editor events
  editor.addEventListener('input', () => {
    afterEdit();
    document.querySelectorAll('.doc-shape').forEach((el) => {
      if (!el.textContent || el.textContent.trim() === '') el.innerHTML = '\u00A0';
    });
  });
  editor.addEventListener('focus', saveSel);
  editor.addEventListener('keyup', saveSel);
  editor.addEventListener('mouseup', saveSel);
  document.addEventListener('selectionchange', () => {
    saveSel();
    positionRulerMarks();
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const st = (name) => { try { return document.queryCommandState(name); } catch (e) { return false; } };
    $$('.rb.fmt').forEach((b) => {
      const c = b.dataset.cmd;
      if (c === 'bold' || c === 'italic' || c === 'underline' || c === 'strikeThrough') b.classList.toggle('on', st(c));
    });
  });

  // ---------------- Word-feature bindings ----------------
  const on = (sel, ev, fn) => { const el = $(sel); if (el) el.addEventListener(ev, fn); };

  // Home extras
  on('#btnFormatPainter', 'click', toggleFormatPainter);
  editor.addEventListener('mouseup', () => { if (formatPainter) applyFormatPainter(); });
  on('#btnGrowFont', 'click', () => nudgeFont(2));
  on('#btnShrinkFont', 'click', () => nudgeFont(-2));
  on('#btnTextEffects', 'click', textEffectsModal);
  on('#caseSelect', 'change', (e) => changeCase(e.target.value));
  // Ek click = seedha Hindi multilevel (क) (ख) (ग) — gallery nahi.
  // Gallery ke liye button par right-click ya context menu ka "Multilevel List".
  on('#btnMultilevel', 'click', () => {
    toggleMultilevel(root2Attr() === 'hindi' ? undefined : 'hindi');
  });
  const bml = $('#btnMultilevel');
  if (bml) {
    bml.addEventListener('mousedown', (e) => e.preventDefault());
    bml.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      showMLMenu(bml);
    });
  }
  on('#btnBorders', 'click', bordersModal);
  on('#shadeColor', 'change', (e) => applyBlockShading(e.target.value));
  on('#btnSort', 'click', () => sortSelection(false));
  on('#btnShowMarks', 'click', toggleMarks);
  on('#spaceBefore', 'change', (e) => setBlockSpacing('marginTop', Math.round((+e.target.value) * 1.333)));
  on('#spaceAfter', 'change', (e) => setBlockSpacing('marginBottom', Math.round((+e.target.value) * 1.333)));
  $$('.style-chip').forEach((b) => b.addEventListener('click', () => applyNamedStyle(b.dataset.style)));

  // Insert
  on('#btnCover', 'click', insertCoverPage);
  on('#btnBlankPage', 'click', insertBlankPage);
  on('#tableTheme', 'change', (e) => {
    tableTheme = e.target.value;
    $$('table', editor).forEach((t) => { t.className = tableTheme; });
    afterEdit();
    setStatus('Table style: ' + tableTheme.replace('doc-table-', ''));
  });
  on('#btnShapes', 'click', shapesModal);
  on('#btnIcons', 'click', insertSymbolModal);
  on('#btnChart', 'click', chartModal);
  on('#btnSmartArt', 'click', smartArtModal);
  on('#btnBookmark', 'click', bookmarkModal);
  on('#btnCrossRef', 'click', crossRefModal);
  on('#btnPageNumber', 'click', insertPageNumber);
  on('#btnTextBox', 'click', insertTextBox);
  on('#btnQuickParts', 'click', quickPartsModal);
  on('#btnWordArt', 'click', wordArtModal);
  on('#btnDropCap', 'click', applyDropCap);
  on('#btnSignature', 'click', signatureModal);
  on('#btnEquation', 'click', equationModal);
  on('#btnInsertComment', 'click', addComment);

  // Draw
  on('#btnDrawPad', 'click', openDrawPad);
  on('#btnHighlighter', 'click', () => applyStyleToSelection({ backgroundColor: '#fff59d' }));
  on('#btnClearInk', 'click', clearInk);
  $$('.shape-chip').forEach((b) => b.addEventListener('click', () => insertShape(b.dataset.shape)));
  on('#btnBringFront', 'click', () => imageLayer(true));
  on('#btnSendBack', 'click', () => imageLayer(false));

  // Design
  on('#themeSelect', 'change', (e) => applyTheme(e.target.value));
  on('#docFontSet', 'change', (e) => applyDocFont(e.target.value));
  on('#docSpacing', 'change', (e) => applyDocSpacing(e.target.value));
  on('#btnWatermark', 'click', watermarkModal);
  on('#btnPageBorders', 'click', pageBordersModal);
  on('#btnRemoveBg', 'click', removeBackgrounds);

  // Layout
  on('#btnPageSetup', 'click', pageSetupModal);
  on('#columns', 'change', (e) => applyColumns(e.target.value));
  on('#btnColumnBreak', 'click', insertColumnBreak);
  on('#btnPageBreakLayout', 'click', () => insertHtmlAtCursor('<div class="page-break"></div><p><br></p>'));
  on('#btnSectionBreak', 'click', insertSectionBreak);
  on('#btnLineNumbers', 'click', toggleLineNumbers);
  on('#btnHyphenation', 'click', toggleHyphenation);
  on('#indentLeft', 'change', (e) => {
    const v = +e.target.value || 0;
    eachSelectedBlock((b) => { b.style.paddingLeft = v + 'px'; });
    afterEdit();
  });
  on('#indentRight', 'change', (e) => {
    const v = +e.target.value || 0;
    eachSelectedBlock((b) => { b.style.paddingRight = v + 'px'; });
    afterEdit();
  });
  on('#spaceBeforeLayout', 'change', (e) => setBlockSpacing('marginTop', +e.target.value || 0));
  on('#spaceAfterLayout', 'change', (e) => setBlockSpacing('marginBottom', +e.target.value || 0));
  on('#lineSpacingLayout', 'change', (e) => {
    const v = e.target.value;
    const blocks = selectedBlocks();
    if (blocks.length) blocks.forEach((b) => { b.style.lineHeight = v; });
    else editor.style.lineHeight = v;
    afterEdit();
  });
  on('#btnParagraphDialog', 'click', paragraphDialog);
  on('#btnRowAbove', 'click', () => tableRowAdd(true));
  on('#btnRowBelow', 'click', () => tableRowAdd(false));
  on('#btnColLeft', 'click', () => tableColAdd(true));
  on('#btnColRight', 'click', () => tableColAdd(false));
  on('#btnDelRow', 'click', tableDeleteRow);
  on('#btnDelCol', 'click', tableDeleteCol);
  on('#btnDelTable', 'click', tableDelete);
  on('#btnMergeCells', 'click', mergeCells);
  on('#btnSplitCell', 'click', splitCell);
  on('#btnSplitTable', 'click', splitTable);
  on('#btnTableProps', 'click', tablePropertiesModal);
  bindTableResize();
  on('#btnBringFront2', 'click', () => imageLayer(true));
  on('#btnSendBack2', 'click', () => imageLayer(false));
  on('#btnImageFormat', 'click', imageFormatModal);

  // References
  on('#btnTOC', 'click', insertTOC);
  on('#btnUpdateTOC', 'click', updateTOC);
  on('#btnRemoveTOC', 'click', removeTOC);
  on('#btnFootnote', 'click', () => insertNote('foot'));
  on('#btnEndnote', 'click', () => insertNote('end'));
  on('#btnCitation', 'click', citationModal);
  on('#btnBibliography', 'click', insertBibliography);
  on('#btnCaption', 'click', captionModal);
  on('#btnTableOfFigures', 'click', insertTableOfFigures);
  on('#btnCrossRef2', 'click', crossRefModal);
  on('#btnMarkIndex', 'click', markIndexEntry);
  on('#btnInsertIndex', 'click', insertIndex);
  on('#btnUpdateFields', 'click', () => { refreshFields(); afterEdit(); setStatus('Fields update ho gaye'); });

  // Mailings
  on('#btnEnvelope', 'click', envelopeModal);
  on('#btnLabels', 'click', labelsModal);
  on('#btnEditRecipients', 'click', editRecipients);
  on('#mergeType', 'change', (e) => setStatus('Mail merge type: ' + e.target.value));
  on('#btnMergeField', 'click', mergeFieldModal);
  on('#btnHighlightMerge', 'click', toggleHighlightMerge);
  on('#btnPreviewMerge', 'click', previewMerge);
  on('#btnFinishMerge', 'click', finishMerge);

  // Review
  on('#btnThesaurus', 'click', thesaurusModal);
  on('#btnReadAloud', 'click', readAloud);
  on('#btnTranslate', 'click', translateModal);
  on('#btnShowComments', 'click', () => {
    document.body.classList.toggle('hide-comments');
    const on2 = !document.body.classList.contains('hide-comments');
    $('#btnShowComments').classList.toggle('on', on2);
    setStatus(on2 ? 'Comments visible' : 'Comments hidden');
  });
  on('#btnTrack', 'click', toggleTrackChanges);
  on('#btnAcceptChanges', 'click', acceptChanges);
  on('#btnRejectChanges', 'click', rejectChanges);
  on('#btnCompare', 'click', compareModal);
  on('#btnProtect', 'click', toggleProtection);
  on('#btnMarkFinal', 'click', markFinal);
  editor.addEventListener('beforeinput', trackedBeforeInput);

  // View
  on('#btnPrintLayout', 'click', () => setView('print'));
  on('#btnWebLayout', 'click', () => setView('web'));
  on('#btnReadMode', 'click', () => setView('read'));
  on('#btnRuler', 'click', toggleRuler);
  on('#btnGridlines', 'click', toggleGridlines);
  on('#btnNavPane', 'click', toggleNavPane);
  on('#navClose', 'click', toggleNavPane);
  on('#btnViewMarks', 'click', toggleMarks);
  on('#btnPageWidth', 'click', fitPageWidth);
  on('#readExit', 'click', exitReadMode);
  bindRulerDrag();
  bindVerticalRuler();
  bindMarginDrag();
  bindTableColDrag();
  bindTableHandles();

  // Help
  on('#btnHelp', 'click', helpModal);
  on('#btnShortcuts', 'click', shortcutsModal);

  // keyboard shortcuts
  document.addEventListener('keydown', (e) => {
    const ctrl = e.ctrlKey || e.metaKey;
    if (e.key === 'Tab' && !ctrl && !e.altKey) {
      const modalOpen = !$('#modalMask').classList.contains('hidden');
      const inEditor = editor.contains(e.target) || e.target === editor;
      const cell = inEditor && !modalOpen ? currentCell() : null;
      if (cell) {
        e.preventDefault();
        const table = cell.closest('table');
        const cells = Array.from(table.querySelectorAll('td, th'));
        const idx = cells.indexOf(cell);
        if (!e.shiftKey) {
          if (idx === cells.length - 1) {
            const row = cell.parentNode;
            const clone = row.cloneNode(true);
            Array.from(clone.children).forEach((c) => { c.innerHTML = '<br>'; });
            row.parentNode.insertBefore(clone, row.nextSibling);
            caretInCell(clone.cells[0]);
            afterEdit();
          } else {
            caretInCell(cells[idx + 1]);
          }
        } else if (idx > 0) {
          caretInCell(cells[idx - 1]);
        }
        return;
      }
      if (inEditor && !modalOpen) {
        // Word: Tab list item ka level badhata hai, Shift+Tab ghataata hai
        const li = currentLi();
        if (li) {
          e.preventDefault();
          if (e.shiftKey) mlPromote(li); else mlDemote(li);
          return;
        }
        e.preventDefault();
        editor.focus();
        // Word: Tab moves the caret to the next tab stop (0.5" defaults,
        // custom stops on the ruler cancel the defaults to their left)
        insertTabStop();
        afterEdit();
        return;
      }
    }
    if (e.key === 'Escape') {
      if (!$('#modalMask').classList.contains('hidden')) { closeModal(); e.preventDefault(); return; }
      if (document.body.classList.contains('read-mode')) { exitReadMode(); e.preventDefault(); return; }
      if (document.body.classList.contains('focus-mode')) { document.body.classList.remove('focus-mode'); e.preventDefault(); return; }
    }
    if (!ctrl) return;
    const k = e.key.toLowerCase();
    if (k === 'u' && !e.shiftKey) { e.preventDefault(); toggleUnderline(); }
    else if (k === 'c' && e.shiftKey) { e.preventDefault(); convertInPlace('auto'); }
    else if (k === 's' && e.shiftKey) { e.preventDefault(); saveDocAs(); }
    else if (k === 's') { e.preventDefault(); saveDoc(); }
    else if (k === 'o') { e.preventDefault(); openDoc(); }
    else if (k === 'n') { e.preventDefault(); newDoc(); }
    else if (k === 'p') { e.preventDefault(); printDoc(); }
    else if (k === 'f') { e.preventDefault(); findReplaceModal(false); }
    else if (k === 'h') { e.preventDefault(); findReplaceModal(true); }
    else if (k === '=' || k === '+') { e.preventDefault(); setZoom(zoom + 10); }
    else if (k === '-') { e.preventDefault(); setZoom(zoom - 10); }
    else if (k === '0') { e.preventDefault(); setZoom(100); }
  });

  // menu from main process
  if (window.officeAPI && window.officeAPI.onMenu) {
    window.officeAPI.onMenu((action) => {
      switch (action) {
        case 'new': newDoc(); break;
        case 'open': openDoc(); break;
        case 'save': saveDoc(); break;
        case 'saveAs': saveDocAs(); break;
        case 'print': printDoc(); break;
        case 'zoomIn': setZoom(zoom + 10); break;
        case 'zoomOut': setZoom(zoom - 10); break;
        case 'zoomReset': setZoom(100); break;
        case 'convertAuto': convertInPlace('auto'); break;
        case 'convertK2U': convertInPlace('k2u'); break;
        case 'convertU2K': convertInPlace('u2k'); break;
        case 'exportPDF': exportPDF(); break;
        case 'help': helpModal(); break;
        case 'shortcuts': shortcutsModal(); break;
        case 'about': aboutModal(); break;
      }
    });
  }

  window.addEventListener('beforeunload', (e) => {
    saveLocal();
    if (dirty) { e.preventDefault(); e.returnValue = ''; }
  });
}

/* ---------------- boot ---------------- */
function boot() {
  try { document.execCommand('styleWithCSS', false, true); } catch (e) {}
  try { document.execCommand('defaultParagraphSeparator', false, 'p'); } catch (e) {}
  bindToolbar();
  restoreLocal();
  refreshListMarkers();
  setKrutiMode(krutiMode, true);
  $('#btnRuler').classList.add('on');
  applyPageSetup();
  setZoom(zoom);
  buildRuler();
  updateStats();
  setTab('home');
  editor.focus();
  setStatus('Ready');
}
boot();
