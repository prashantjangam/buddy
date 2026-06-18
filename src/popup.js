// KnowledgeBase Search — popup.js  (CSP-safe, no inline handlers)

// ─── STATE ────────────────────────────────────────────────────────────────────
let KB = [];          // [{id, source, sourceType, question, answer, category, keywords}]
let FILES = [];       // [{name, type, count, addedAt}]
let CFG = { fuzzy: true, autoexpand: false, score: true, maxResults: 10, searchFields: 'all' };
let activeFilter = 'all';
let pendingImport = null;   // { fileName, rows, keys, type }

// ─── BOOT ────────────────────────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', async () => {
  await loadStorage();
  renderFileList();
  renderFilters();
  applySettings();
  wireEvents();
});

// ─── WIRE ALL EVENT LISTENERS (no onclick in HTML) ───────────────────────────
function wireEvents() {
  // Tab nav
  ['search','files','settings'].forEach(t => {
    document.getElementById(`hbtn-${t}`).addEventListener('click', () => switchTab(t));
    document.getElementById(`tab-${t}`).addEventListener('click', () => switchTab(t));
  });

  // Search
  document.getElementById('searchBtn').addEventListener('click', doSearch);
  document.getElementById('searchInput').addEventListener('keydown', e => {
    if (e.key === 'Enter') doSearch();
  });
  document.getElementById('searchInput').addEventListener('input', debounce(() => {
    const q = document.getElementById('searchInput').value.trim();
    if (q.length >= 2) doSearch();
    else if (!q) resetResults();
  }, 280));

  // File upload
  document.getElementById('fileInput').addEventListener('change', e => {
    handleFiles([...e.target.files]);
    e.target.value = '';
  });

  // Drag-and-drop
  const dz = document.getElementById('dropZone');
  dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('drag'); });
  dz.addEventListener('dragleave', () => dz.classList.remove('drag'));
  dz.addEventListener('drop', e => {
    e.preventDefault(); dz.classList.remove('drag');
    handleFiles([...e.dataTransfer.files]);
  });

  // Mapping modal
  document.getElementById('mapCancel').addEventListener('click', closeModal);
  document.getElementById('mapConfirm').addEventListener('click', confirmImport);
  document.getElementById('mapOverlay').addEventListener('click', e => {
    if (e.target === document.getElementById('mapOverlay')) closeModal();
  });

  // Settings toggles
  ['fuzzy','autoexpand','score'].forEach(k =>
    document.getElementById(`tog-${k}`).addEventListener('click', () => flipToggle(k))
  );
  document.getElementById('set-maxResults').addEventListener('change', e => {
    CFG.maxResults = Number(e.target.value); saveStorage();
  });
  document.getElementById('set-searchFields').addEventListener('change', e => {
    CFG.searchFields = e.target.value; saveStorage();
  });

  // Clear data
  document.getElementById('clearBtn').addEventListener('click', clearAll);
}

// ─── STORAGE ─────────────────────────────────────────────────────────────────
function loadStorage() {
  return new Promise(ok => {
    chrome.storage.local.get(['KB', 'FILES', 'CFG'], d => {
      if (d.KB)    KB    = d.KB;
      if (d.FILES) FILES = d.FILES;
      if (d.CFG)   CFG   = { ...CFG, ...d.CFG };
      ok();
    });
  });
}
function saveStorage() {
  return new Promise(ok => chrome.storage.local.set({ KB, FILES, CFG }, ok));
}

// ─── TABS ────────────────────────────────────────────────────────────────────
function switchTab(name) {
  ['search','files','settings'].forEach(t => {
    document.getElementById(`view-${t}`).classList.toggle('active', t === name);
    document.getElementById(`tab-${t}`).classList.toggle('active', t === name);
    document.getElementById(`hbtn-${t}`).classList.toggle('active', t === name);
  });
}

// ─── FILE HANDLING ────────────────────────────────────────────────────────────
async function handleFiles(files) {
  for (const f of files) {
    const ext = f.name.split('.').pop().toLowerCase();
    if (!['json','xlsx','xls','csv'].includes(ext)) {
      toast('Unsupported: ' + f.name, 'err'); continue;
    }
    try {
      if (ext === 'json') await ingestJSON(f);
      else await ingestSheet(f, ext);
    } catch (err) {
      toast('Parse error: ' + f.name, 'err');
      console.error('KBS parse error', err);
    }
  }
}

async function ingestJSON(file) {
  const raw = await file.text();
  let parsed;
  try { parsed = JSON.parse(raw); }
  catch { toast('Invalid JSON', 'err'); return; }

  const arr = Array.isArray(parsed)
    ? parsed
    : (parsed.data || parsed.items || parsed.kb || parsed.knowledge || parsed.records || null);

  if (!arr || !arr.length) { toast('No rows found in JSON', 'err'); return; }
  openModal(file.name, arr, Object.keys(arr[0]), 'json');
}

async function ingestSheet(file, ext) {
  const buf = await file.arrayBuffer();
  const wb  = XLSX.read(new Uint8Array(buf), { type: 'array' });
  const ws  = wb.Sheets[wb.SheetNames[0]];
  const arr = XLSX.utils.sheet_to_json(ws, { defval: '' });
  if (!arr.length) { toast('Empty spreadsheet', 'err'); return; }
  openModal(file.name, arr, Object.keys(arr[0]), ext === 'csv' ? 'csv' : 'xlsx');
}

// ─── MAPPING MODAL ────────────────────────────────────────────────────────────
function openModal(fileName, rows, keys, type) {
  pendingImport = { fileName, rows, keys, type };

  document.getElementById('mapSub').textContent =
    '"' + fileName + '" — ' + rows.length + ' rows. Map columns below:';

  const guess = pats => keys.find(k => pats.some(p => p.test(k))) || '';

  const gQ = guess([/^question$/i,/^q$/i,/query/i,/prompt/i,/^title$/i,/^name$/i]) || keys[0];
  const gA = guess([/^answer$/i,/^ans$/i,/^a$/i,/response/i,/^value$/i,/description/i,/content/i,/reply/i]) || keys[1] || keys[0];
  const gC = guess([/category/i,/^type$/i,/^group$/i,/^topic$/i]);
  const gK = guess([/keyword/i,/^tags$/i,/^key$/i]);

  const opts = keys.map(k => '<option value="' + esc(k) + '">' + esc(k) + '</option>').join('');
  const none = '<option value="">— None —</option>';

  document.getElementById('mapFields').innerHTML =
    '<div class="mrow"><div class="mlabel">Question *</div><select class="msel" id="mq">' + opts + '</select></div>' +
    '<div class="mrow"><div class="mlabel">Answer *</div><select class="msel" id="ma">' + opts + '</select></div>' +
    '<div class="mrow"><div class="mlabel">Category</div><select class="msel" id="mc">' + none + opts + '</select></div>' +
    '<div class="mrow"><div class="mlabel">Keywords</div><select class="msel" id="mk">' + none + opts + '</select></div>';

  document.getElementById('mq').value = gQ;
  document.getElementById('ma').value = gA;
  if (gC) document.getElementById('mc').value = gC;
  if (gK) document.getElementById('mk').value = gK;

  document.getElementById('mapOverlay').classList.add('show');
}

function closeModal() {
  document.getElementById('mapOverlay').classList.remove('show');
  pendingImport = null;
}

async function confirmImport() {
  if (!pendingImport) return;
  const { fileName, rows, type } = pendingImport;

  const qF = document.getElementById('mq').value;
  const aF = document.getElementById('ma').value;
  const cF = document.getElementById('mc').value;
  const kF = document.getElementById('mk').value;

  if (!qF || !aF) { toast('Select Question and Answer columns', 'err'); return; }

  if (FILES.find(f => f.name === fileName)) {
    toast('"' + fileName + '" already loaded', 'err');
    closeModal(); return;
  }

  const entries = rows.map((row, i) => ({
    id:         fileName + '__' + i,
    source:     fileName,
    sourceType: type,
    question:   String(row[qF] != null ? row[qF] : '').trim(),
    answer:     String(row[aF] != null ? row[aF] : '').trim(),
    category:   cF ? String(row[cF] != null ? row[cF] : '').trim() : '',
    keywords:   kF ? String(row[kF] != null ? row[kF] : '').split(/[,;|]/).map(s => s.trim()).filter(Boolean) : [],
  })).filter(e => e.question && e.answer);

  if (!entries.length) { toast('No valid Q&A rows found', 'err'); return; }

  KB.push(...entries);
  FILES.push({ name: fileName, type, count: entries.length, addedAt: Date.now() });

  await saveStorage();
  closeModal();
  renderFileList();
  renderFilters();
  toast('Imported ' + entries.length + ' entries from "' + fileName + '"', 'ok');
  switchTab('search');
}

// ─── FILE LIST ────────────────────────────────────────────────────────────────
function renderFileList() {
  const list = document.getElementById('fileList');
  const sec  = document.getElementById('fileSection');
  const none = document.getElementById('noFiles');

  if (!FILES.length) { sec.style.display = 'none'; none.style.display = 'flex'; return; }
  sec.style.display = 'block'; none.style.display = 'none';

  list.innerHTML = '';
  FILES.forEach(f => {
    const typeLabel = f.type === 'json' ? '{ }' : f.type === 'csv' ? '📊' : '📗';
    const item = document.createElement('div');
    item.className = 'fitem';
    item.innerHTML =
      '<div class="ficon ' + f.type + '">' + typeLabel + '</div>' +
      '<div class="finfo"><div class="fname" title="' + esc(f.name) + '">' + esc(f.name) + '</div>' +
      '<div class="fmeta">' + f.count + ' entries · ' + new Date(f.addedAt).toLocaleDateString() + '</div></div>' +
      '<button class="del-btn" title="Remove">✕</button>';
    item.querySelector('.del-btn').addEventListener('click', () => removeFile(f.name));
    list.appendChild(item);
  });
}

async function removeFile(name) {
  KB    = KB.filter(e => e.source !== name);
  FILES = FILES.filter(f => f.name !== name);
  await saveStorage();
  renderFileList();
  renderFilters();
  toast('Removed "' + name + '"', 'ok');
  resetResults();
}

// ─── SEARCH ───────────────────────────────────────────────────────────────────
function doSearch() {
  const q = document.getElementById('searchInput').value.trim();
  if (!q) return;

  if (!KB.length) {
    showEmpty('No knowledge loaded yet — upload a file in the Files tab.');
    return;
  }

  setLoading(true);
  setTimeout(() => {
    const results = scoreAll(q);
    setLoading(false);
    renderResults(results, q);
  }, 50);
}

function scoreAll(query) {
  const q      = query.toLowerCase();
  const tokens = q.split(/\s+/).filter(Boolean);
  const max    = Number(CFG.maxResults) || 10;
  const fuzzy  = CFG.fuzzy !== false;
  const fields = CFG.searchFields || 'all';
  const src    = activeFilter;

  return KB
    .filter(e => src === 'all' || e.source === src)
    .map(e => {
      const question = e.question.toLowerCase();
      const answer   = e.answer.toLowerCase();
      const kw       = (e.keywords || []).join(' ').toLowerCase();
      const cat      = (e.category || '').toLowerCase();
      let s = 0;

      // exact phrase in question/answer
      if (question.includes(q)) s += 120;
      else if (answer.includes(q)) s += 60;

      // per-token scoring
      for (const t of tokens) {
        if (fields !== 'answer'   && question.includes(t)) s += 35;
        if (fields !== 'question' && answer.includes(t))   s += 18;
        if (kw.includes(t))  s += 22;
        if (cat.includes(t)) s += 10;
      }

      // fuzzy fallback only when nothing matched
      if (fuzzy && s === 0) {
        s += fuzzyScore(q, question) * 0.4;
        s += fuzzyScore(q, answer)   * 0.2;
      }

      // starts-with bonus
      if (tokens.length && question.startsWith(tokens[0])) s += 15;

      return { ...e, _s: Math.round(s) };
    })
    .filter(e => e._s > 0)
    .sort((a, b) => b._s - a._s)
    .slice(0, max);
}

function fuzzyScore(pat, str) {
  let s = 0, pi = 0;
  for (let i = 0; i < str.length && pi < pat.length; i++) {
    if (str[i] === pat[pi]) { s += 8; pi++; }
  }
  return pi === pat.length ? s : 0;
}

// ─── RENDER RESULTS ───────────────────────────────────────────────────────────
function renderResults(results, query) {
  const list  = document.getElementById('resultsList');
  const hdr   = document.getElementById('resultsHdr');
  const empty = document.getElementById('emptyState');
  const cnt   = document.getElementById('resultsCount');

  empty.style.display = 'none';
  hdr.style.display   = 'flex';

  if (!results.length) {
    cnt.textContent = '0 found';
    list.innerHTML =
      '<div class="empty-state" style="padding:24px 10px">' +
      '<div class="empty-icon">🔎</div>' +
      '<div class="empty-title">No matches found</div>' +
      '<div class="empty-sub">Try shorter keywords, or enable Fuzzy Matching in Settings.</div></div>';
    return;
  }

  cnt.textContent = results.length + ' found';
  const tokens = query.toLowerCase().split(/\s+/);
  list.innerHTML = '';

  results.forEach(r => {
    const card = document.createElement('div');
    card.className = 'rcard' + (CFG.autoexpand ? ' open' : '');

    const scoreTag = CFG.score !== false
      ? '<span class="rscore">' + Math.min(r._s, 99) + '%</span>' : '';
    const catTag = r.category
      ? '<span class="rcat">' + esc(r.category) + '</span>' : '';
    const dotCls = r.sourceType === 'json' ? 'dot-json' : 'dot-excel';

    card.innerHTML =
      '<div class="rtop"><div class="rq">' + hilite(r.question, tokens) + '</div>' + scoreTag + '</div>' +
      '<div class="rmeta"><div class="rsrc"><span class="dot ' + dotCls + '"></span>' + esc(short(r.source, 20)) + '</div>' + catTag + '</div>' +
      '<div class="rans"><div class="rans-body">' + esc(r.answer) + '</div>' +
      '<button class="copy-btn">⎘ Copy answer</button></div>';

    card.addEventListener('click', () => card.classList.toggle('open'));

    card.querySelector('.copy-btn').addEventListener('click', e => {
      e.stopPropagation();
      const btn = e.currentTarget;
      navigator.clipboard.writeText(r.answer).then(() => {
        btn.textContent = '✓ Copied!';
        btn.classList.add('done');
        setTimeout(() => { btn.textContent = '⎘ Copy answer'; btn.classList.remove('done'); }, 1600);
      }).catch(() => toast('Copy failed', 'err'));
    });

    list.appendChild(card);
  });
}

function hilite(text, tokens) {
  let out = esc(text);
  tokens.forEach(t => {
    if (!t) return;
    try { out = out.replace(new RegExp('(' + escRe(t) + ')', 'gi'), '<mark>$1</mark>'); }
    catch(e) { /* ignore bad regex */ }
  });
  return out;
}

// ─── FILTERS ─────────────────────────────────────────────────────────────────
function renderFilters() {
  const wrap = document.getElementById('filterChips');
  wrap.innerHTML = '';

  const allChip = document.createElement('div');
  allChip.className = 'fchip' + (activeFilter === 'all' ? ' active' : '');
  allChip.textContent = 'All (' + KB.length + ')';
  allChip.addEventListener('click', () => setFilter('all'));
  wrap.appendChild(allChip);

  const sources = [...new Set(KB.map(e => e.source))];
  sources.forEach(src => {
    const cnt  = KB.filter(e => e.source === src).length;
    const type = (FILES.find(f => f.name === src) || {}).type || 'xlsx';
    const c = document.createElement('div');
    c.className = 'fchip' + (activeFilter === src ? ' active' : '');
    const dot = document.createElement('span');
    dot.className = 'dot ' + (type === 'json' ? 'dot-json' : 'dot-excel');
    c.appendChild(dot);
    c.appendChild(document.createTextNode(short(src, 14) + ' (' + cnt + ')'));
    c.addEventListener('click', () => setFilter(src));
    wrap.appendChild(c);
  });
}

function setFilter(src) {
  activeFilter = src;
  renderFilters();
  const q = document.getElementById('searchInput').value.trim();
  if (q) doSearch();
}

// ─── SETTINGS ─────────────────────────────────────────────────────────────────
function applySettings() {
  document.getElementById('tog-fuzzy').classList.toggle('on', CFG.fuzzy !== false);
  document.getElementById('tog-autoexpand').classList.toggle('on', !!CFG.autoexpand);
  document.getElementById('tog-score').classList.toggle('on', CFG.score !== false);
  document.getElementById('set-maxResults').value = CFG.maxResults || 10;
  document.getElementById('set-searchFields').value = CFG.searchFields || 'all';
}

async function flipToggle(key) {
  CFG[key] = !CFG[key];
  document.getElementById('tog-' + key).classList.toggle('on', CFG[key]);
  await saveStorage();
}

async function clearAll() {
  const btn = document.getElementById('clearBtn');
  const lbl = btn.querySelector('.slabel');
  if (btn.dataset.confirm !== '1') {
    lbl.textContent = '⚠ Tap again to confirm';
    btn.dataset.confirm = '1';
    setTimeout(() => {
      if (btn.dataset.confirm) { lbl.textContent = 'Clear All Data'; delete btn.dataset.confirm; }
    }, 3000);
    return;
  }
  delete btn.dataset.confirm;
  lbl.textContent = 'Clear All Data';
  KB = []; FILES = [];
  await saveStorage();
  renderFileList();
  renderFilters();
  resetResults();
  toast('All data cleared', 'ok');
}

// ─── UI HELPERS ──────────────────────────────────────────────────────────────
function setLoading(on) {
  document.getElementById('loader').style.display = on ? 'flex' : 'none';
  document.getElementById('resultsList').style.opacity = on ? '0.3' : '1';
}

function resetResults() {
  document.getElementById('resultsList').innerHTML = '';
  document.getElementById('resultsHdr').style.display = 'none';
  const es = document.getElementById('emptyState');
  es.style.display = 'flex';
  es.innerHTML =
    '<div class="empty-icon">🧠</div>' +
    '<div class="empty-title">Your knowledge, instantly</div>' +
    '<div class="empty-sub">Upload Excel or JSON files in the Files tab, then search any question.</div>';
}

function showEmpty(msg) {
  document.getElementById('resultsList').innerHTML = '';
  document.getElementById('resultsHdr').style.display = 'none';
  const es = document.getElementById('emptyState');
  es.style.display = 'flex';
  es.innerHTML = '<div class="empty-icon">📂</div><div class="empty-title">' + msg + '</div>';
}

function toast(msg, type) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.className = 'toast ' + (type || '') + ' show';
  clearTimeout(el._t);
  el._t = setTimeout(() => el.classList.remove('show'), 2800);
}

// ─── UTILS ────────────────────────────────────────────────────────────────────
function debounce(fn, ms) {
  let t; return function() { var a = arguments; clearTimeout(t); t = setTimeout(function(){ fn.apply(null,a); }, ms); };
}

function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

function escRe(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function short(name, max) {
  if (!name || name.length <= max) return name;
  var dot = name.lastIndexOf('.');
  var ext = dot > 0 ? name.slice(dot) : '';
  return name.slice(0, max - ext.length - 1) + '\u2026' + ext;
}
