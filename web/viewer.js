// Katphi Office - visor (y edición PDF si el plugin premium está activo).
// Habla con Python por QWebChannel ("office"); solo conoce el token de su
// documento. Todo el texto de los documentos se inserta como datos
// (textContent) salvo el HTML de documentos, que genera y escapa Python.

const L = (s) => (window.KATPHI_I18N && window.KATPHI_I18N[s]) || s;  // textos traducidos (i18n.js)
const token = decodeURIComponent(location.hash.slice(1));
const $ = (sel) => document.querySelector(sel);
let bridge = null;
let meta = null;
let caps = [];
let shown = 0;        // versión del documento que se está mostrando
let keyHandler = null;
let beforePrint = null;   // el editor de hojas prepara su vista de impresión

function doPrint() {
  if (beforePrint) beforePrint();
  bridge.printDoc(token);
}

// ---------------------------------------------------------------- iconos

const ICONS = {
  zoomIn: 'M11 4a7 7 0 1 0 0 14a7 7 0 0 0 0-14zM21 21l-5-5M8 11h6M11 8v6',
  zoomOut: 'M11 4a7 7 0 1 0 0 14a7 7 0 0 0 0-14zM21 21l-5-5M8 11h6',
  fit: 'M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5',
  print: 'M7 9V3h10v6M7 18H4v-7h16v7h-3M7 14h10v7H7z',
  copy: 'M9 9h11v11H9zM5 15H4V4h11v1',
  external: 'M14 4h6v6M20 4l-9 9M18 14v6H4V6h6',
  prev: 'M15 6l-6 6l6 6',
  next: 'M9 6l6 6l-6 6',
  present: 'M3 4h18v12H3zM12 16v4M8 20h8M10 8l4 2l-4 2z',
  search: 'M11 4a7 7 0 1 0 0 14a7 7 0 0 0 0-14zM21 21l-5-5',
  pointer: 'M5 3l14 7l-6 2l-2 6z',
  text: 'M5 6V4h14v2M12 4v16M9 20h6',
  ink: 'M3 17c3-3 5 1 8-2s2-7 5-8s3 3 5 2M4 21h16',
  highlight: 'M4 20h7M9 15l-3 3h4l9-9l-4-4z',
  image: 'M4 5h16v14H4zM4 16l5-5l4 4l2-2l5 5M15 9.5a1.5 1.5 0 1 0 0-.01',
  save: 'M5 4h11l4 4v12H5zM8 4v5h7V4M8 20v-6h8v6',
  saveAs: 'M5 4h11l4 4v5M5 4v16h7M8 4v5h7V4M15 18h7M18 15l3 3l-3 3',
  rotate: 'M20 12a8 8 0 1 1-2.3-5.6M20 4v5h-5',
  trash: 'M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3',
  extract: 'M6 3h9l4 4v14H6zM12 10v7M9 14l3 3l3-3',
  merge: 'M6 3h7v7H6zM11 14h7v7h-7zM9 10v4h4',
  reload: 'M20 12a8 8 0 1 1-2.3-5.6M20 4v5h-5',
};

function icon(name) {
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  svg.setAttribute('viewBox', '0 0 24 24');
  const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
  path.setAttribute('d', ICONS[name] || '');
  svg.appendChild(path);
  return svg;
}

function btn(name, title, onClick) {
  const b = document.createElement('button');
  b.className = 'icon-btn';
  b.title = title;
  b.setAttribute('aria-label', title);
  b.appendChild(icon(name));
  b.addEventListener('click', onClick);
  return b;
}

function el(tag, cls, text) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
}

function sep() { return el('span', 'sep'); }

function call(method, ...args) {
  return new Promise((resolve) => bridge[method](...args, resolve));
}

// ---------------------------------------------------------------- arranque

function applyTheme(t) {
  const r = document.documentElement.style;
  const map = { bg: '--bg', surface: '--surface', text: '--text', muted: '--muted',
                accent: '--accent', accentText: '--accent-text', button: '--button',
                border: '--border' };
  for (const [k, v] of Object.entries(map)) if (t[k]) r.setProperty(v, t[k]);
  document.documentElement.classList.toggle('dark', !!t.dark);
}

function showState(text, withActions) {
  const content = $('#content');
  content.replaceChildren();
  const box = el('div', 'state');
  box.appendChild(el('div', '', text));
  if (withActions) {
    const actions = el('div', 'actions');
    const ext = el('button', 'text-btn', L('Abrir con la aplicación del sistema'));
    ext.addEventListener('click', () => bridge.openExternally(token));
    actions.appendChild(ext);
    box.appendChild(actions);
  }
  content.appendChild(box);
}

function setNotice(lines) {
  const n = $('#notice');
  const list = (lines || []).filter(Boolean);
  n.hidden = list.length === 0;
  n.textContent = list.join(' · ');
}

function baseToolbar() {
  $('#doc-name').textContent = meta.name || '';
  const left = $('#tb-left');
  left.querySelectorAll('.badge').forEach((b) => b.remove());
  const label = { pdf: 'PDF', sheets: L('Hoja de cálculo'), document: L('Documento'), slides: L('Presentación') }[meta.family];
  if (label) left.appendChild(el('span', 'badge', (meta.fmt || '').toUpperCase() || label));
  if (meta.readOnly) left.appendChild(el('span', 'badge', L('Solo lectura')));
  // Sin edición para este tipo de documento: decirlo y llevar a la tienda
  const editCap = { sheets: 'sheets_edit', pdf: 'pdf_edit' }[meta.family];
  if (!meta.readOnly && !(editCap && caps.includes(editCap))) {
    const ro = el('span', 'badge', L('Solo lectura'));
    left.appendChild(ro);
    if (editCap) {
      const store = el('button', 'text-btn upsell', L('Editar con Katphi Office'));
      store.title = L('La edición se instala con el plugin Katphi Office (premium) desde la tienda de plugins');
      store.addEventListener('click', () => bridge.openStore());
      left.appendChild(store);
    } else {
      ro.title = L('La edición de documentos de texto y presentaciones aún no está disponible');
    }
  }
  const right = $('#tb-right');
  right.replaceChildren(
    btn('print', L('Imprimir (Ctrl+P)'), doPrint),
    btn('copy', L('Guardar una copia'), () => bridge.saveCopy(token)),
    btn('external', L('Abrir con la aplicación del sistema'), () => bridge.openExternally(token)),
  );
  $('#tb-center').replaceChildren();
  $('#edit-bar').hidden = true;
  $('#edit-bar').replaceChildren();
}

async function refresh() {
  meta = JSON.parse(await call('status', token));
  document.title = (meta.name || L('Documento')) + ' - Katphi Office';
  if (meta.status === 'loading') { showState(L('Abriendo documento…')); return; }
  if (meta.status === 'error') {
    $('#doc-name').textContent = meta.name || '';
    showState(meta.error || L('No se pudo abrir el documento'), true);
    return;
  }
  if (meta.version === shown) return;
  shown = meta.version;
  caps = JSON.parse(await call('capabilities', token));
  baseToolbar();
  if (keyHandler) document.removeEventListener('keydown', keyHandler);
  keyHandler = null;
  beforePrint = null;
  const resp = await fetch(`doc/${encodeURIComponent(token)}/model.json?v=${meta.version}`);
  if (!resp.ok) { showState(L('No se pudo leer el documento'), true); return; }
  const model = await resp.json();
  setNotice(model.warnings);
  const content = $('#content');
  content.replaceChildren();
  try {
    if (model.kind === 'document') renderDocument(model);
    else if (model.kind === 'sheets' && caps.includes('sheets_edit')) await renderSheetEditor();
    else if (model.kind === 'sheets') renderSheets(model);
    else if (model.kind === 'slides') renderSlides(model);
    else if (model.kind === 'pdf') await renderPdf();
  } catch (e) {
    console.error(e);
    showState(L('Error al mostrar el documento: ') + e.message, true);
  }
  document.body.dataset.ready = '1';
}

document.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'p') {
    e.preventDefault();
    bridge && doPrint();
  }
});

new QWebChannel(qt.webChannelTransport, async (channel) => {
  bridge = channel.objects.office;
  bridge.docReady.connect((t) => { if (t === token) refresh(); });
  try { applyTheme(JSON.parse(await call('theme'))); } catch (e) { /* tema por defecto */ }
  refresh();
});

// ---------------------------------------------------------------- zoom común

function zoomControls(get, set) {
  const label = el('span', 'tb-label', '100 %');
  const upd = () => { label.textContent = Math.round(get() * 100) + ' %'; };
  const center = $('#tb-center');
  center.append(
    btn('zoomOut', L('Alejar'), () => { set(Math.max(0.25, get() - 0.1)); upd(); }),
    label,
    btn('zoomIn', L('Acercar'), () => { set(Math.min(4, get() + 0.1)); upd(); }),
  );
  upd();
  return upd;
}

// ---------------------------------------------------------------- documentos

function renderDocument(model) {
  const wrap = el('div', 'doc-wrap');
  const page = el('article', 'doc-page');
  // HTML generado y escapado en Python (documents.py); la CSP impide scripts
  page.innerHTML = model.html || '';
  wrap.appendChild(page);
  $('#content').appendChild(wrap);
  let zoom = 1;
  zoomControls(() => zoom, (z) => { zoom = z; page.style.zoom = String(z); });
}

// ---------------------------------------------------------------- hojas

function colName(i) {
  let s = '';
  i += 1;
  while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
  return s;
}

function renderSheets(model) {
  const view = el('div', 'sheet-view');
  const bar = el('div', 'formula-bar');
  const ref = el('span', 'ref', 'A1');
  const val = el('span', 'value', '');
  bar.append(ref, val);
  const scroll = el('div', 'grid-scroll');
  const tabs = el('div', 'sheet-tabs');
  view.append(bar, scroll, tabs);
  $('#content').appendChild(view);
  const visible = model.sheets.map((s, i) => [s, i]).filter(([s]) => !s.hidden);
  let zoom = 1;
  let current = null;
  const CHUNK = 400;

  function show(sheet) {
    current = sheet;
    scroll.replaceChildren();
    scroll.scrollTop = 0;
    const nCols = Math.max(10, sheet.rows.reduce((m, r) => Math.max(m, r.length), 0));
    const covered = new Set();
    const spans = new Map();
    for (const [r1, c1, r2, c2] of sheet.merges) {
      spans.set(r1 + ':' + c1, [r2 - r1 + 1, c2 - c1 + 1]);
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (r !== r1 || c !== c1) covered.add(r + ':' + c);
    }
    const table = el('table', 'grid');
    table.style.zoom = String(zoom);
    const thead = el('thead');
    const hr = el('tr');
    hr.appendChild(el('th', 'corner', ''));
    for (let c = 0; c < nCols; c++) {
      const th = el('th', '', colName(c));
      const w = sheet.colWidths[c];
      th.style.minWidth = (w || 64) + 'px';
      hr.appendChild(th);
    }
    thead.appendChild(hr);
    const tbody = el('tbody');
    table.append(thead, tbody);
    scroll.appendChild(table);
    let rendered = 0;
    const nRows = Math.max(sheet.rows.length, 30);

    function addRows() {
      const end = Math.min(nRows, rendered + CHUNK);
      const frag = document.createDocumentFragment();
      for (let r = rendered; r < end; r++) {
        const tr = el('tr');
        tr.appendChild(el('th', '', String(r + 1)));
        const row = sheet.rows[r] || [];
        for (let c = 0; c < nCols; c++) {
          const key = r + ':' + c;
          if (covered.has(key)) continue;
          const cell = row[c];
          const td = el('td');
          td.dataset.r = r; td.dataset.c = c;
          const span = spans.get(key);
          if (span) { if (span[0] > 1) td.rowSpan = span[0]; if (span[1] > 1) td.colSpan = span[1]; }
          if (cell) {
            td.textContent = cell.v;
            if (cell.t === 'n') td.classList.add('n');
            if (cell.t === 'e') td.classList.add('e');
            const s = cell.s;
            if (s) {
              if (s.b) td.style.fontWeight = '700';
              if (s.i) td.style.fontStyle = 'italic';
              if (s.u) td.style.textDecoration = 'underline';
              if (s.c && /^#[0-9a-f]{6}$/.test(s.c)) td.style.color = s.c;
              if (s.bg && /^#[0-9a-f]{6}$/.test(s.bg)) td.style.background = s.bg;
              if (s.a) td.style.textAlign = s.a;
              if (s.w) td.classList.add('w');
            }
          }
          tr.appendChild(td);
        }
        frag.appendChild(tr);
      }
      tbody.appendChild(frag);
      rendered = end;
    }
    addRows();
    scroll.onscroll = () => {
      if (rendered < nRows && scroll.scrollTop + scroll.clientHeight > scroll.scrollHeight - 600) addRows();
    };
    tabs.querySelectorAll('button').forEach((b) => b.classList.toggle('active', b._sheet === sheet));
    ref.textContent = 'A1';
    val.textContent = cellText(sheet, 0, 0);
  }

  function cellText(sheet, r, c) {
    const cell = (sheet.rows[r] || [])[c];
    if (!cell) return '';
    return cell.f || cell.v;
  }

  scroll.addEventListener('click', (e) => {
    const td = e.target.closest('td');
    if (!td) return;
    scroll.querySelectorAll('td.sel').forEach((x) => x.classList.remove('sel'));
    td.classList.add('sel');
    const r = +td.dataset.r, c = +td.dataset.c;
    ref.textContent = colName(c) + (r + 1);
    val.textContent = cellText(current, r, c);
  });

  for (const [s] of visible) {
    const b = el('button', '', s.name);
    b._sheet = s;
    b.addEventListener('click', () => show(s));
    tabs.appendChild(b);
  }
  zoomControls(() => zoom, (z) => { zoom = z; const t = scroll.querySelector('table'); if (t) t.style.zoom = String(z); });
  if (visible.length) show(visible[0][0]); else showState(L('El libro no tiene hojas visibles'));
}

// Editor de hojas (plugin premium office_suite, servido en suite/sheets/)
async function renderSheetEditor() {
  setNotice([]);
  showState(L('Abriendo el editor de hojas…'));
  const mod = await import('./suite/sheets/editor.js');
  $('#content').replaceChildren();
  const ctl = await mod.mountSheetEditor({
    bridge, token, meta, call, content: $('#content'), center: $('#tb-center'),
    btn, sep, setNotice, showState,
  });
  if (ctl.keyHandler) {
    keyHandler = ctl.keyHandler;
    document.addEventListener('keydown', keyHandler, true);
  }
  beforePrint = ctl.beforePrint || null;
}

// ---------------------------------------------------------------- presentaciones

const EMU_PER_PT = 12700;

function buildSlide(model, slide, widthPx) {
  const heightPx = widthPx * model.height / model.width;
  const pxPerPt = heightPx / (model.height / EMU_PER_PT);
  const box = el('div', 'slide');
  box.style.width = widthPx + 'px';
  box.style.height = heightPx + 'px';
  if (slide.bg && /^#[0-9a-f]{6}$/.test(slide.bg)) box.style.background = slide.bg;
  for (const s of slide.shapes) {
    const d = el('div', 'shp ' + s.type);
    d.style.left = (s.x / model.width * 100) + '%';
    d.style.top = (s.y / model.height * 100) + '%';
    d.style.width = (s.w / model.width * 100) + '%';
    d.style.height = (s.h / model.height * 100) + '%';
    if (s.rot) d.style.transform = `rotate(${Number(s.rot) || 0}deg)`;
    if (s.fill && /^#[0-9a-f]{6}$/.test(s.fill)) d.style.background = s.fill;
    if (s.type === 'image' && typeof s.src === 'string' && s.src.startsWith('data:image/')) {
      const img = el('img');
      img.src = s.src;
      img.alt = '';
      d.appendChild(img);
    } else if (s.type === 'table') {
      const t = el('table', 'slide-table');
      t.style.fontSize = (12 * pxPerPt) + 'px';
      for (const row of s.rows) {
        const tr = el('tr');
        for (const cell of row) tr.appendChild(el('td', '', cell));
        t.appendChild(tr);
      }
      d.appendChild(t);
    } else if (s.paragraphs) {
      for (const p of s.paragraphs) {
        const pe = el('p');
        if (p.align) pe.style.textAlign = p.align;
        if (p.level) pe.style.paddingLeft = (p.level * 18 * pxPerPt) + 'px';
        if (!p.runs.length) pe.appendChild(document.createElement('br'));
        for (const r of p.runs) {
          const span = el('span', '', r.t);
          span.style.fontSize = ((r.size || 18) * pxPerPt) + 'px';
          if (r.b) span.style.fontWeight = '700';
          if (r.i) span.style.fontStyle = 'italic';
          if (r.u) span.style.textDecoration = 'underline';
          if (r.color && /^#[0-9a-f]{6}$/.test(r.color)) span.style.color = r.color;
          pe.appendChild(span);
        }
        d.appendChild(pe);
      }
    }
    box.appendChild(d);
  }
  return box;
}

function renderSlides(model) {
  const view = el('div', 'slides-view');
  const thumbs = el('div', 'thumbs');
  const stage = el('div', 'stage');
  const main = el('div', 'stage-main');
  const notes = el('div', 'notes');
  stage.append(main, notes);
  view.append(thumbs, stage);
  $('#content').appendChild(view);
  let index = 0;
  const counter = el('span', 'tb-label', '');

  function fitWidth() {
    const w = main.clientWidth - 32, h = main.clientHeight - 32;
    return Math.max(200, Math.min(w, h * model.width / model.height));
  }
  function go(i) {
    if (!model.slides.length) return;
    index = Math.max(0, Math.min(model.slides.length - 1, i));
    main.replaceChildren(buildSlide(model, model.slides[index], fitWidth()));
    notes.textContent = model.slides[index].notes || '';
    notes.hidden = !model.slides[index].notes;
    thumbs.querySelectorAll('.thumb').forEach((t, n) => t.classList.toggle('active', n === index));
    counter.textContent = `${index + 1} / ${model.slides.length}`;
  }
  model.slides.forEach((s, i) => {
    const t = el('div', 'thumb');
    t.appendChild(buildSlide(model, s, 160));
    t.appendChild(el('div', 'num', String(i + 1)));
    t.addEventListener('click', () => go(i));
    thumbs.appendChild(t);
  });

  function present() {
    const p = el('div', 'presenter');
    let i = index;
    const draw = () => {
      const w = Math.min(window.innerWidth, window.innerHeight * model.width / model.height);
      p.replaceChildren(buildSlide(model, model.slides[i], w));
    };
    const keys = (e) => {
      if (['ArrowRight', 'PageDown', ' ', 'Enter'].includes(e.key)) { i = Math.min(model.slides.length - 1, i + 1); draw(); }
      else if (['ArrowLeft', 'PageUp', 'Backspace'].includes(e.key)) { i = Math.max(0, i - 1); draw(); }
      else if (e.key === 'Escape') { close(); }
    };
    const close = () => {
      document.removeEventListener('keydown', keys);
      if (document.fullscreenElement) document.exitFullscreen();
      p.remove();
      go(i);
    };
    p.addEventListener('click', () => { i = Math.min(model.slides.length - 1, i + 1); draw(); });
    document.addEventListener('keydown', keys);
    document.body.appendChild(p);
    draw();
    p.requestFullscreen().catch(() => {});
    document.addEventListener('fullscreenchange', function onfs() {
      if (!document.fullscreenElement) { document.removeEventListener('fullscreenchange', onfs); if (p.isConnected) close(); }
    });
  }

  $('#tb-center').append(
    btn('prev', L('Diapositiva anterior'), () => go(index - 1)), counter,
    btn('next', L('Diapositiva siguiente'), () => go(index + 1)), sep(),
    btn('present', L('Presentar (F5)'), present),
  );
  keyHandler = (e) => {
    if (document.querySelector('.presenter')) return;
    if (e.key === 'F5') { e.preventDefault(); present(); }
    else if (e.key === 'ArrowRight' || e.key === 'PageDown') go(index + 1);
    else if (e.key === 'ArrowLeft' || e.key === 'PageUp') go(index - 1);
  };
  document.addEventListener('keydown', keyHandler);
  new ResizeObserver(() => go(index)).observe(main);
  if (model.slides.length) go(0); else showState(L('La presentación no tiene diapositivas'));
}

// ---------------------------------------------------------------- PDF

let pdfjsLib = null;
let pdfViewerMod = null;

async function loadPdfJs() {
  if (!pdfjsLib) {
    pdfjsLib = await import('./pdfjs/build/pdf.min.mjs');
    globalThis.pdfjsLib = pdfjsLib;
    pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('pdfjs/build/pdf.worker.min.mjs', location.href).href;
    pdfViewerMod = await import('./pdfjs/web/pdf_viewer.mjs');
  }
}

function toBase64(bytes) {
  let bin = '';
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + step));
  return btoa(bin);
}

async function renderPdf() {
  await loadPdfJs();
  const canEdit = caps.includes('pdf_edit');
  const canPages = caps.includes('pdf_pages');
  const { AnnotationEditorType, AnnotationMode } = pdfjsLib;

  const container = el('div');
  container.id = 'viewerContainer';
  const viewerDiv = el('div', 'pdfViewer');
  viewerDiv.id = 'viewer';
  container.appendChild(viewerDiv);
  $('#content').appendChild(container);

  const eventBus = new pdfViewerMod.EventBus();
  const linkService = new pdfViewerMod.PDFLinkService({ eventBus, externalLinkTarget: pdfViewerMod.LinkTarget.BLANK });
  const findController = new pdfViewerMod.PDFFindController({ eventBus, linkService });
  const viewer = new pdfViewerMod.PDFViewer({
    container, viewer: viewerDiv, eventBus, linkService, findController,
    annotationMode: canEdit ? AnnotationMode.ENABLE_FORMS : AnnotationMode.ENABLE,
    annotationEditorMode: canEdit ? AnnotationEditorType.NONE : AnnotationEditorType.DISABLE,
  });
  linkService.setViewer(viewer);

  const task = pdfjsLib.getDocument({
    url: `doc/${encodeURIComponent(token)}/raw?v=${meta.version}`,
    cMapUrl: 'pdfjs/cmaps/', cMapPacked: true,
    standardFontDataUrl: 'pdfjs/standard_fonts/', wasmUrl: 'pdfjs/wasm/', iccUrl: 'pdfjs/iccs/',
    isEvalSupported: false, enableXfa: false,
  });
  const doc = await task.promise;
  viewer.setDocument(doc);
  linkService.setDocument(doc, null);
  window.__katphiPdf = { doc, viewer, eventBus };   // para pruebas

  // Página y zoom
  const pageInput = el('input', 'tb-input page');
  pageInput.value = '1';
  const total = el('span', 'tb-label', `/ ${doc.numPages}`);
  pageInput.addEventListener('change', () => {
    const n = parseInt(pageInput.value, 10);
    if (n >= 1 && n <= doc.numPages) viewer.currentPageNumber = n;
  });
  eventBus.on('pagechanging', (e) => { pageInput.value = String(e.pageNumber); });
  eventBus.on('pagesinit', () => { viewer.currentScaleValue = 'page-width'; document.body.dataset.pdfPages = String(doc.numPages); });

  const findInput = el('input', 'tb-input');
  findInput.placeholder = L('Buscar');
  findInput.style.width = '140px';
  const find = (prev) => eventBus.dispatch('find', {
    source: null, type: 'again', query: findInput.value, caseSensitive: false,
    entireWord: false, highlightAll: true, findPrevious: !!prev, matchDiacritics: false });
  findInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') find(e.shiftKey); });

  $('#tb-center').append(
    btn('prev', L('Página anterior'), () => viewer.previousPage()), pageInput, total,
    btn('next', L('Página siguiente'), () => viewer.nextPage()), sep(),
  );
  zoomControls(() => viewer.currentScale || 1, (z) => { viewer.currentScale = z; });
  $('#tb-center').append(btn('fit', L('Ajustar al ancho'), () => { viewer.currentScaleValue = 'page-width'; }),
    sep(), findInput);

  keyHandler = (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { e.preventDefault(); findInput.focus(); findInput.select(); }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's' && canEdit) { e.preventDefault(); savePdf(false); }
  };
  document.addEventListener('keydown', keyHandler);

  if (!canEdit && !canPages) return;

  // ---- edición (plugin premium)
  let dirty = false;
  const storage = doc.annotationStorage;
  storage.onSetModified = () => { dirty = true; bridge.setDirty(token, true); };
  storage.onResetModified = () => { dirty = false; bridge.setDirty(token, false); };

  async function savePdf(saveAs) {
    const data = await doc.saveDocument();
    const res = JSON.parse(await call('pdfSave', token, toBase64(data), !!saveAs));
    if (!res.ok) { if (res.error) alert(res.error); return; }
    if (!saveAs || res.replaced) { dirty = false; bridge.setDirty(token, false); }
  }

  async function pageOp(op) {
    if (dirty && !confirm(L('Hay cambios sin guardar en las anotaciones. Se guardarán antes de continuar. ¿Seguir?'))) return;
    if (dirty) await savePdf(false);
    const res = JSON.parse(await call('pdfPageOp', token, JSON.stringify(op)));
    if (!res.ok && res.error) alert(res.error);
  }

  const bar = $('#edit-bar');
  bar.hidden = false;
  bar.appendChild(el('span', 'title', L('Editar PDF')));
  if (canEdit) {
    const modes = [
      ['pointer', L('Seleccionar'), AnnotationEditorType.NONE],
      ['text', L('Añadir texto'), AnnotationEditorType.FREETEXT],
      ['ink', L('Dibujar o firmar a mano'), AnnotationEditorType.INK],
      ['highlight', L('Resaltar texto'), AnnotationEditorType.HIGHLIGHT],
      ['image', L('Insertar imagen o firma escaneada'), AnnotationEditorType.STAMP],
    ];
    const buttons = [];
    for (const [ic, title, mode] of modes) {
      const b = btn(ic, title, () => {
        viewer.annotationEditorMode = { mode };
        buttons.forEach((x) => x.classList.toggle('active', x === b));
      });
      buttons.push(b);
      bar.appendChild(b);
    }
    buttons[0].classList.add('active');
    bar.append(sep(),
      btn('save', L('Guardar (Ctrl+S)'), () => savePdf(false)),
      btn('saveAs', L('Guardar como…'), () => savePdf(true)));
  }
  if (canPages) {
    bar.append(sep(),
      btn('rotate', L('Girar la página actual'), () => pageOp({ op: 'rotate', pages: [viewer.currentPageNumber], angle: 90 })),
      btn('trash', L('Eliminar la página actual'), () => {
        if (doc.numPages > 1 && confirm(`¿Eliminar la página ${viewer.currentPageNumber}?`))
          pageOp({ op: 'delete', pages: [viewer.currentPageNumber] });
      }),
      btn('extract', L('Extraer páginas a un PDF nuevo'), () => {
        const ranges = prompt(`Páginas a extraer (p. ej. 1-3,5). Total: ${doc.numPages}`, String(viewer.currentPageNumber));
        if (ranges) pageOp({ op: 'extract', ranges });
      }),
      btn('merge', L('Añadir páginas de otros PDF al final'), () => pageOp({ op: 'merge' })));
  }
}
