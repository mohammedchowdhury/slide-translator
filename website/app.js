'use strict';
/* Client-side port of translate_pptx.py: translates the text of .pptx decks
 * (slides + speaker notes) while keeping every font, size, color and shape.
 * A .pptx is a ZIP of XML — we only rewrite <a:t> text nodes and re-zip.
 *
 * Translation providers (free, no key): Google translate (gtx endpoint),
 * Lingva mirrors, MyMemory — tried in that order. Identical strings are
 * deduped in memory within a single run; nothing is ever stored.
 */

window.APP_VERSION = 5;   // bump alongside the ?v= in index.html when app.js changes

/* ---------------- constants ---------------- */

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const POLITENESS_DELAY_MS = 150;
const TRANSLATE_CONCURRENCY = 5;   // strings translated in parallel
const RETRY_ATTEMPTS = 4;          // 1 try + 3 retries per string
const RETRY_BASE_MS = 400;         // exponential backoff: 0.4s, 0.8s, 1.6s (+ jitter)
const SLIDE_XML_RE = /^ppt\/(slides\/slide|notesSlides\/notesSlide)\d+\.xml$/;
const TRANSLATABLE = /[A-Za-z]/;   // skip strings with no letters
const LABEL_TAIL = /:\s*$/;        // bold lead-in like "Learning Target: "

const LANGUAGES = [
  { code: 'en',    name: 'English' },
  { code: 'es',    name: 'Spanish' },
  { code: 'fr',    name: 'French' },
  { code: 'de',    name: 'German' },
  { code: 'it',    name: 'Italian' },
  { code: 'pt',    name: 'Portuguese' },
  { code: 'nl',    name: 'Dutch' },
  { code: 'ru',    name: 'Russian' },
  { code: 'uk',    name: 'Ukrainian' },
  { code: 'pl',    name: 'Polish' },
  { code: 'tr',    name: 'Turkish' },
  { code: 'ar',    name: 'Arabic' },
  { code: 'fa',    name: 'Persian' },
  { code: 'ur',    name: 'Urdu' },
  { code: 'hi',    name: 'Hindi' },
  { code: 'bn',    name: 'Bengali' },
  { code: 'zh-CN', name: 'Chinese (Simplified)' },
  { code: 'zh-TW', name: 'Chinese (Traditional)' },
  { code: 'ja',    name: 'Japanese' },
  { code: 'ko',    name: 'Korean' },
  { code: 'vi',    name: 'Vietnamese' },
  { code: 'tl',    name: 'Filipino' },
  { code: 'ht',    name: 'Haitian Creole' },
];
const LANG_NAME = Object.fromEntries(LANGUAGES.map(l => [l.code, l.name]));

// Manual corrections for strings the free APIs get wrong (win over cache),
// keyed by target language. The original list is Spanish-specific; add more
// languages here as needed.
const MANUAL = {
  es: {
    'Learning Target:': 'Objetivo de aprendizaje:',
    'Turn & Talk (1 min)': 'Discusión en parejas (1 min)',
    'I see...': 'Veo...',
    'I feel...': 'Siento...',
    'I hear...': 'Oigo...',
    'I taste..': 'Pruebo...',
    'I smell..': 'Huelo...',
    'Group Time!': '¡Tiempo de grupo!',
    'Directions:': 'Instrucciones:',
    'Biotic Factors': 'Factores bióticos',
    'Abiotic Factors': 'Factores abióticos',
    'Desert Ecosystem': 'Ecosistema de desierto',
    '[type answer here]': '[Escriba la respuesta aquí]',
  },
};

// Dedupe key per language pair so the same string is only sent to the
// translation API once per run. Entries live in memory for the current page
// visit only — nothing is persisted anywhere.
const cacheKey = (sl, tl, text) => `${sl}|${tl}|${text}`;
const cache = new Map();

/* ---------------- activity log ---------------- */

const logEl = document.getElementById('log');
function log(msg) {
  const time = new Date().toLocaleTimeString();
  logEl.textContent += `[${time}] ${msg}\n`;
  logEl.scrollTop = logEl.scrollHeight;
}

/* ---------------- translation providers ---------------- */

const providers = [
  { name: 'google',   fn: googleTranslate,   disabled: false },
  { name: 'lingva',   fn: lingvaTranslate,   disabled: false },
  { name: 'mymemory', fn: myMemoryTranslate, disabled: false },
];
let activeProvider = null;   // sticky once one succeeds
let stats = newStats();

function newStats() { return { cache: 0, manual: 0, untranslated: 0, google: 0, lingva: 0, mymemory: 0 }; }
const sleep = ms => new Promise(res => setTimeout(res, ms));

// Free endpoints can hang; never let one string stall the whole deck.
function fetchWithTimeout(url, timeoutMs = 15000) {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  return fetch(url, { signal: ctrl.signal }).finally(() => clearTimeout(timer));
}

let lastChainFailAt = 0;   // when every provider last failed — avoids punishing a whole deck during an outage

async function translateText(text, sl, tl) {
  const key = cacheKey(sl, tl, text);
  const manual = MANUAL[tl];
  if (manual && Object.prototype.hasOwnProperty.call(manual, text)) {
    stats.manual++;
    cache.set(key, manual[text]);
    return manual[text];
  }
  if (cache.has(key)) {
    stats.cache++;
    return cache.get(key);
  }

  // if every provider just failed, don't burn the full retry schedule on every string
  const attempts = Date.now() - lastChainFailAt < 1500 ? 1 : RETRY_ATTEMPTS;

  for (let attempt = 1; attempt <= attempts; attempt++) {
    if (attempt > 1) {
      const wait = RETRY_BASE_MS * 2 ** (attempt - 2) + Math.random() * 300;
      log(`Retrying in ${(wait / 1000).toFixed(1)}s (attempt ${attempt} of ${RETRY_ATTEMPTS})…`);
      await sleep(wait);
    }
    const r = await tryProviderChain(text, sl, tl);
    if (r.ok) {
      let result = r.value;
      // free APIs sometimes drop trailing punctuation such as the label colon
      if (text.trim().endsWith(':') && !result.trimEnd().endsWith(':')) result += ':';
      cache.set(key, result);
      return result;
    }
  }

  stats.untranslated++;
  log(`!! left untranslated: ${JSON.stringify(text.slice(0, 50))}`);
  return text;  // deliberately NOT cached — a later file should retry with recovered services
}

// One pass through the translation services. Providers that just failed are
// skipped for a while (their own escalating cooldown), so bursts back off
// naturally instead of hammering a struggling endpoint.
async function tryProviderChain(text, sl, tl) {
  const now = Date.now();
  let order = providers.filter(p => p.fails === 0 || now >= (p.coolUntil || 0));
  if (order.length === 0) order = providers;   // everyone cooling — try anyway
  if (activeProvider && order.includes(activeProvider)) {
    order = [activeProvider, ...order.filter(p => p !== activeProvider)];
  }

  let firstError = null;
  for (const p of order) {
    try {
      const value = await p.fn(text, sl, tl);
      p.fails = 0;
      p.coolUntil = 0;
      activeProvider = p;
      stats[p.name]++;
      return { ok: true, value };
    } catch (err) {
      const msg = err && err.name === 'AbortError' ? 'request timed out' : err.message;
      if (!firstError) firstError = msg;
      if (Date.now() - (p.lastLog || 0) > 2000) {   // keep the log readable during outages
        log(`[${p.name}] failed: ${msg}`);
        p.lastLog = Date.now();
      }
      p.fails = (p.fails || 0) + 1;
      p.coolUntil = Date.now() + Math.min(30000, 500 * 2 ** (p.fails - 1));
    } finally {
      await sleep(POLITENESS_DELAY_MS);  // be polite to the free endpoints
    }
  }
  lastChainFailAt = Date.now();
  return { ok: false, error: firstError };
}

function chunkText(text, maxLen) {
  if (text.length <= maxLen) return [text];
  const chunks = [];
  let rest = text;
  while (rest.length > maxLen) {
    const window = rest.slice(0, maxLen);
    let cut = -1;
    for (const re of [/[.!?…]["')\]]?\s/g, /\s/g]) {  // prefer sentence end, then space
      let m, last = -1;
      while ((m = re.exec(window))) last = m.index + m[0].length;
      if (last > maxLen * 0.5) { cut = last; break; }
    }
    if (cut <= 0) cut = maxLen;
    chunks.push(rest.slice(0, cut));
    rest = rest.slice(cut);
  }
  if (rest) chunks.push(rest);
  return chunks;
}

async function googleTranslate(text, sl, tl) {
  const parts = [];
  for (const chunk of chunkText(text, 1200)) {
    const url = 'https://translate.googleapis.com/translate_a/single' +
      `?client=gtx&sl=${encodeURIComponent(sl)}&tl=${encodeURIComponent(tl)}&dt=t&q=${encodeURIComponent(chunk)}`;
    const res = await fetchWithTimeout(url);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (!Array.isArray(data) || !Array.isArray(data[0])) throw new Error('unexpected response');
    parts.push(data[0].filter(seg => seg && typeof seg[0] === 'string').map(seg => seg[0]).join(''));
  }
  return parts.join('');
}

const LINGVA_INSTANCES = [
  'https://lingva.ml',
  'https://lingva.lunar.icu',
  'https://lingva.garudalinux.org',
];

async function lingvaTranslate(text, sl, tl) {
  let lastErr = new Error('no Lingva instance tried');
  for (const base of LINGVA_INSTANCES) {
    try {
      const res = await fetchWithTimeout(`${base}/api/v1/${encodeURIComponent(sl)}/${encodeURIComponent(tl)}/${encodeURIComponent(text)}`);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      if (typeof data.translation !== 'string') throw new Error('unexpected response');
      return data.translation;
    } catch (err) { lastErr = err; }
  }
  throw lastErr;
}

async function myMemoryTranslate(text, sl, tl) {
  const parts = [];
  for (const chunk of chunkText(text, 450)) {
    const url = 'https://api.mymemory.translated.net/get' +
      `?q=${encodeURIComponent(chunk)}&langpair=${encodeURIComponent(sl)}|${encodeURIComponent(tl)}`;
    const res = await fetchWithTimeout(url);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (data.responseStatus !== 200) throw new Error(data.responseDetails || 'MyMemory error');
    const t = data.responseData && data.responseData.translatedText;
    if (typeof t !== 'string' || !t) throw new Error('empty translation');
    parts.push(t);
  }
  return parts.join(' ');
}

/* ---------------- pptx surgery ---------------- */

function paragraphRuns(para) {
  const runs = [];
  for (const child of para.childNodes) {
    if (child.nodeType === 1 && child.localName === 'r' && child.namespaceURI === A_NS) runs.push(child);
  }
  return runs;
}

function getRunText(run) {
  for (const child of run.childNodes) {
    if (child.nodeType === 1 && child.localName === 't' && child.namespaceURI === A_NS) return child.textContent;
  }
  return '';
}

function setRunText(run, value) {
  let t = null;
  for (const child of run.childNodes) {
    if (child.nodeType === 1 && child.localName === 't' && child.namespaceURI === A_NS) { t = child; break; }
  }
  if (!t) {
    t = document.createElementNS(A_NS, 'a:t');
    run.appendChild(t);  // after <a:rPr>, matching the schema order
  }
  t.textContent = value;
}

const leadWs = t => t.slice(0, t.length - t.trimStart().length);
const trailWs = t => t.slice(t.trimEnd().length);

// Decide how a paragraph will be translated without touching the network:
// which runs keep their formatting and which text goes to the API.
function planParagraph(para) {
  const runs = paragraphRuns(para);
  const full = runs.map(getRunText).join('');
  if (runs.length === 0 || !TRANSLATABLE.test(full)) return null;

  if (runs.length === 1) {
    const t = getRunText(runs[0]);
    if (t.includes('\t')) {
      // tabs control layout alignment: translate tab-delimited chunks separately
      return { runs, kind: 'tabs', parts: t.split('\t') };
    }
    return { runs, kind: 'one', text: t };
  }

  const first = getRunText(runs[0]);
  if (LABEL_TAIL.test(first) && first.length < 60) {
    // keep the bold label run: translate it and the body separately
    return { runs, kind: 'label', first, body: runs.slice(1).map(getRunText).join('') };
  }

  // generic multi-run paragraph: merge into the dominant (longest) run's formatting
  let longest = runs[0];
  for (const r of runs) {
    if (getRunText(r).length > getRunText(longest).length) longest = r;
  }
  return { runs, kind: 'merge', full, longest };
}

function collectPlanTexts(plan, add) {
  if (plan.kind === 'tabs') plan.parts.forEach(add);
  else if (plan.kind === 'one') add(plan.text);
  else if (plan.kind === 'label') { add(plan.first); add(plan.body); }
  else add(plan.full);
}

function applyPlan(plan, results, sl, tl) {
  const seg = (text) => {
    const core = text.trim();
    if (!core || !TRANSLATABLE.test(core)) return text;   // keep whitespace-only chunks
    const t = results.get(core);
    return t === undefined ? text : leadWs(text) + t + trailWs(text);
  };

  if (plan.kind === 'tabs') {
    setRunText(plan.runs[0], plan.parts.map(seg).join('\t'));
  } else if (plan.kind === 'one') {
    setRunText(plan.runs[0], seg(plan.text));
  } else if (plan.kind === 'label') {
    setRunText(plan.runs[0], seg(plan.first));
    setRunText(plan.runs[1], seg(plan.body));
    for (const r of plan.runs.slice(2)) setRunText(r, '');
  } else {
    for (const r of plan.runs) setRunText(r, '');
    setRunText(plan.longest, seg(plan.full));
  }
  return true;
}

async function translatePptx(arrayBuffer, sl, tl, onProgress) {
  let zip;
  try {
    zip = await JSZip.loadAsync(arrayBuffer);
  } catch (err) {
    throw new Error('This file could not be opened as a PowerPoint (.pptx) — it may be corrupt or an older format like .ppt.');
  }
  const paths = Object.keys(zip.files).filter(p => SLIDE_XML_RE.test(p)).sort();
  if (paths.length === 0) throw new Error('No slide text found — is this really a .pptx file?');

  // parse everything up front; plan each paragraph without touching the network
  const docs = new Map();
  const plansByPath = new Map();
  let totalParas = 0;
  for (const path of paths) {
    const xmlText = (await zip.file(path).async('string')).replace(/^\uFEFF/, '');
    const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error(`Corrupt slide XML: ${path}`);
    docs.set(path, doc);
    const plans = [];
    for (const para of Array.from(doc.getElementsByTagNameNS(A_NS, 'p'))) {
      totalParas++;
      const plan = planParagraph(para);
      if (plan) plans.push(plan);
    }
    if (plans.length) plansByPath.set(path, plans);
  }

  // unique strings only — identical text is sent to the API once
  const cores = new Set();
  const add = t => { const c = t.trim(); if (c && TRANSLATABLE.test(c)) cores.add(c); };
  for (const plans of plansByPath.values()) {
    for (const plan of plans) collectPlanTexts(plan, add);
  }

  // translate with a small worker pool; failures retry with exponential
  // backoff inside translateText, so one flaky request never stalls the deck
  const results = new Map();
  const queue = [...cores];
  let next = 0;   // shared cursor — safe: claimed synchronously between awaits
  let done = 0;
  const workers = Array.from(
    { length: Math.min(TRANSLATE_CONCURRENCY, queue.length) },
    async () => {
      while (next < queue.length) {
        const s = queue[next++];
        results.set(s, await translateText(s, sl, tl));
        done++;
        if (onProgress) onProgress(queue.length ? done / queue.length : 1);
      }
    },
  );
  await Promise.all(workers);

  // write the translations back into the XML, preserving all formatting
  let changedParas = 0;
  for (const [path, plans] of plansByPath) {
    for (const plan of plans) { applyPlan(plan, results, sl, tl); changedParas++; }
    zip.file(path, new XMLSerializer().serializeToString(docs.get(path)));
  }

  const blob = await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    compression: 'DEFLATE',
    compressionOptions: { level: 4 },
  });
  return { blob, totalParas, changedParas, changedFiles: plansByPath.size };
}

/* ---------------- UI ---------------- */

// If the browser serves an old cached app.js alongside newer HTML (or vice
// versa), expected elements go missing and buttons die silently. Detect it
// and tell the user instead.
const REQUIRED_IDS = ['file-input', 'translate-btn', 'download-all-btn'];
const missingIds = REQUIRED_IDS.filter(id => !document.getElementById(id));
if (missingIds.length) {
  const banner = document.createElement('div');
  banner.style.cssText = 'position:fixed;left:16px;right:16px;bottom:16px;z-index:99;' +
    'background:#d97706;color:#fff;padding:12px 16px;border-radius:10px;font-weight:600;';
  banner.textContent = 'This tab loaded an old cached version — please refresh the page.';
  document.body.appendChild(banner);
  console.error("Chelsea's Slide Translator: missing elements", missingIds);
}

const els = {
  source: document.getElementById('source-lang'),
  target: document.getElementById('target-lang'),
  swap: document.getElementById('swap-langs'),
  dropzone: document.getElementById('dropzone'),
  input: document.getElementById('file-input'),
  filelist: document.getElementById('filelist'),
  translateBtn: document.getElementById('translate-btn'),
  downloadAllBtn: document.getElementById('download-all-btn'),
  clearBtn: document.getElementById('clear-btn'),
  overlay: document.getElementById('overlay'),
  overlayTitle: document.getElementById('overlay-title'),
  overlayFile: document.getElementById('overlay-file'),
  overlayStatus: document.getElementById('overlay-status'),
  overlayFill: document.getElementById('overlay-fill'),
};

function showOverlay({ title, file, status, pct }) {
  els.overlayTitle.textContent = title;
  els.overlayFile.textContent = file;
  els.overlayStatus.textContent = status;
  els.overlayFill.style.width = `${Math.round((pct || 0) * 100)}%`;
  els.overlay.hidden = false;
}

function updateOverlay({ status, pct }) {
  if (status !== undefined) els.overlayStatus.textContent = status;
  if (pct !== undefined) els.overlayFill.style.width = `${Math.round(pct * 100)}%`;
}

function hideOverlay() {
  els.overlay.hidden = true;
}

let files = [];       // {id, file, status: queued|working|done|error, progress, blob, error, result}
let running = false;
let nextId = 1;

function langName(code) { return LANG_NAME[code] || code; }

function outputName(name, tl) {
  const dot = name.lastIndexOf('.');
  const stem = dot > 0 ? name.slice(0, dot) : name;
  return `${stem} (${langName(tl)}).pptx`;
}

function populateSelects() {
  for (const el of [els.source, els.target]) {
    for (const l of LANGUAGES) {
      const opt = document.createElement('option');
      opt.value = l.code;
      opt.textContent = l.name;
      el.appendChild(opt);
    }
    el.value = el === els.source ? 'en' : 'es';
  }
}

function updateButtons() {
  const queued = files.filter(f => f.status === 'queued').length;
  const done = files.filter(f => f.status === 'done').length;
  els.translateBtn.textContent = running
    ? 'Translating…'
    : queued > 0 ? `Translate ${queued} file${queued === 1 ? '' : 's'}` : 'Translate';
  els.translateBtn.disabled = running || queued === 0;
  els.downloadAllBtn.disabled = running || done === 0;
  els.clearBtn.disabled = running || files.length === 0;
  els.dropzone.classList.toggle('disabled', running);
}

function renderList() {
  els.filelist.textContent = '';
  els.filelist.hidden = files.length === 0;
  for (const item of files) {
    const row = document.createElement('div');
    row.className = `file-row ${item.status}${item.warning ? ' warn' : ''}`;

    const info = document.createElement('div');
    info.className = 'file-info';
    const name = document.createElement('div');
    name.className = 'file-name';
    name.textContent = item.file.name;
    name.title = item.file.name;
    const size = document.createElement('div');
    size.className = 'file-size';
    size.textContent = formatBytes(item.file.size);
    info.append(name, size);
    row.appendChild(info);

    const status = document.createElement('div');
    status.className = 'file-status';
    if (item.status === 'queued') status.textContent = 'Queued';
    else if (item.status === 'working') status.textContent = `Translating ${Math.round(item.progress * 100)}%`;
    else if (item.status === 'done') {
      status.textContent = item.warning ? '✓ Done ⚠' : '✓ Done';
      status.title = item.warning || item.summary || '';
    } else {
      status.textContent = '✗ Failed';
      status.title = item.error || '';
    }
    row.appendChild(status);

    const actions = document.createElement('div');
    actions.className = 'file-actions';
    if (item.status === 'done') {
      const dl = document.createElement('button');
      dl.className = 'btn small';
      dl.textContent = 'Download';
      dl.addEventListener('click', () => downloadBlob(item.blob, outputName(item.file.name, item.targetLang)));
      actions.appendChild(dl);
    }
    if (!running) {
      const rm = document.createElement('button');
      rm.className = 'btn small ghost';
      rm.textContent = '✕';
      rm.title = 'Remove';
      rm.setAttribute('aria-label', `Remove ${item.file.name}`);
      rm.addEventListener('click', () => {
        files = files.filter(f => f !== item);
        renderList(); updateButtons();
      });
      actions.appendChild(rm);
    }
    row.appendChild(actions);

    if (item.status === 'working') {
      const bar = document.createElement('div');
      bar.className = 'progress';
      const fill = document.createElement('div');
      fill.className = 'progress-fill';
      fill.style.width = `${Math.round(item.progress * 100)}%`;
      bar.appendChild(fill);
      row.appendChild(bar);
    }
    if (item.status === 'error' && item.error) {
      const err = document.createElement('div');
      err.className = 'file-error';
      err.textContent = item.error;
      row.appendChild(err);
    }
    els.filelist.appendChild(row);
  }
  updateButtons();
}

function formatBytes(n) {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(0)} KB`;
  return `${(n / (1024 * 1024)).toFixed(1)} MB`;
}

function downloadBlob(blob, name) {
  if (!blob) {
    log(`Cannot download ${name}: the translated file is no longer in memory. Please translate again.`);
    return;
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function addFiles(list) {
  if (running) {
    log('Please wait — a translation is already running.');
    return;
  }
  for (const file of list) {
    if (!/\.pptx$/i.test(file.name)) {
      log(`Skipped ${file.name}: only .pptx files are supported.`);
      continue;
    }
    if (file.name.startsWith('~$')) {
      log(`Skipped ${file.name}: PowerPoint temp file.`);
      continue;
    }
    files.push({
      id: nextId++, file,
      status: 'queued', progress: 0, blob: null, error: null, summary: null,
    });
  }
  renderList();
}

async function translateAll() {
  const sl = els.source.value;
  const tl = els.target.value;
  if (sl === tl) {
    log('Source and target languages are the same — nothing to do.');
    return;
  }
  const queue = files.filter(f => f.status === 'queued');
  if (queue.length === 0) return;
  if (typeof JSZip === 'undefined') {
    log('The translator failed to load (JSZip missing) — check your connection and reload the page.');
    return;
  }
  running = true;
  document.body.classList.add('running');   // hide donation row while working
  try {
    await translateQueue(queue, sl, tl);
  } finally {
    hideOverlay();
    running = false;
    document.body.classList.remove('running');
    renderList();
  }
}

async function translateQueue(queue, sl, tl) {
  renderList();
  log(`=== Translating to ${langName(tl)} ===`);

  for (let i = 0; i < queue.length; i++) {
    const item = queue[i];
    item.status = 'working';
    item.progress = 0;
    renderList();
    stats = newStats();
    showOverlay({
      title: queue.length > 1 ? `Translating file ${i + 1} of ${queue.length}…` : 'Translating your presentation…',
      file: item.file.name,
      status: 'Opening the file and finding all the text…',
      pct: 0,
    });
    let lastPaint = 0;
    try {
      const buf = await item.file.arrayBuffer();
      const result = await translatePptx(buf, sl, tl, p => {
        item.progress = p;
        const now = performance.now();
        if (now - lastPaint > 150 || p >= 1) {   // throttle repaints
          lastPaint = now;
          renderList();
          updateOverlay({
            pct: p,
            status: `Translating the text — ${Math.round(p * 100)}%`,
          });
        }
      });
      item.blob = result.blob;
      item.targetLang = tl;
      if (stats.untranslated > 0) {
        item.warning = `${stats.untranslated} text block${stats.untranslated === 1 ? '' : 's'} couldn't be translated ` +
          '(the translation service was unreachable) and were left in the original language.';
      }
      item.status = 'done';
      const viaApi = stats.google + stats.lingva + stats.mymemory;
      const detail = [`${stats.manual} manual`, `${stats.cache} deduped`];
      if (viaApi) {
        const provider = stats.google ? 'google' : stats.lingva ? 'lingva' : 'mymemory';
        detail.push(`${viaApi} via ${provider}`);
      }
      if (stats.untranslated) detail.push(`${stats.untranslated} untranslated`);
      item.summary = `${result.totalParas} paragraphs, ${result.changedParas} translated (${detail.join(', ')})`;
      log(`${item.file.name} → ${outputName(item.file.name, tl)}  [${item.summary}]`);
      if (item.warning) log(`WARNING ${item.file.name}: ${item.warning}`);
    } catch (err) {
      item.status = 'error';
      item.error = err.message;
      log(`FAILED ${item.file.name}: ${err.message}`);
    }
    renderList();
  }
}

async function downloadAll() {
  const done = files.filter(f => f.status === 'done');
  if (done.length === 0) return;
  try {
    const tl = done[0].targetLang;
    const outZip = new JSZip();
    const used = new Set();
    for (const item of done) {
      let name = outputName(item.file.name, tl);
      let i = 2;
      while (used.has(name.toLowerCase())) {
        name = outputName(item.file.name, tl).replace(/\.pptx$/i, ` ${i}.pptx`);
        i++;
      }
      used.add(name.toLowerCase());
      outZip.file(name, item.blob);
    }
    const blob = await outZip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
    downloadBlob(blob, `Translated (${langName(tl)}).zip`);
    log(`Packaged ${done.length} file(s) into Translated (${langName(tl)}).zip`);
  } catch (err) {
    log(`Could not build the ZIP: ${err.message}`);
  }
}

function resetDoneForLanguageChange() {
  let changed = false;
  for (const item of files) {
    if (item.status === 'done' && item.targetLang !== els.target.value) {
      item.status = 'queued';
      item.blob = null;
      item.warning = null;
      changed = true;
    }
  }
  if (changed) {
    log('Language changed — previously translated files will be redone.');
    renderList();
  }
}

/* ---------------- wire up ---------------- */

populateSelects();
updateButtons();

els.dropzone.addEventListener('click', () => els.input.click());
els.dropzone.addEventListener('keydown', e => {
  if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); els.input.click(); }
});
els.input.addEventListener('change', () => { addFiles(els.input.files); els.input.value = ''; });
for (const ev of ['dragenter', 'dragover']) {
  els.dropzone.addEventListener(ev, e => { e.preventDefault(); els.dropzone.classList.add('dragover'); });
}
for (const ev of ['dragleave', 'drop']) {
  els.dropzone.addEventListener(ev, e => { e.preventDefault(); els.dropzone.classList.remove('dragover'); });
}
els.dropzone.addEventListener('drop', e => addFiles(e.dataTransfer.files));

els.translateBtn.addEventListener('click', translateAll);
els.downloadAllBtn.addEventListener('click', downloadAll);
els.clearBtn.addEventListener('click', () => { files = []; renderList(); });
els.swap.addEventListener('click', () => {
  [els.source.value, els.target.value] = [els.target.value, els.source.value];
  resetDoneForLanguageChange();
});
els.target.addEventListener('change', resetDoneForLanguageChange);
els.source.addEventListener('change', resetDoneForLanguageChange);

// last-resort safety net: surface unexpected errors in the activity log
// instead of failing silently
window.addEventListener('unhandledrejection', e =>
  log(`Unexpected error: ${e.reason && (e.reason.message || e.reason)}`));
window.addEventListener('error', e => log(`Unexpected error: ${e.message || 'unknown'}`));

// debug/testing hooks
window.__translatePptx = (buf, sl, tl, onProgress) => translatePptx(buf, sl, tl, onProgress);
window.__translateText = (text, sl, tl) => translateText(text, sl, tl);
