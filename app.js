/* Lesson Planner — fills an Excel, CSV or Word lesson plan template from lesson photos using Gemini.
   Everything runs in the browser. Settings live in localStorage, the template in IndexedDB. */
'use strict';

const DEFAULT_TEMPLATE = 'default-template.xlsx'; // the school template, built into the app
const DEFAULT_MODEL = 'gemini-3.5-flash-lite'; // free-tier model Google recommends (Dec 2026); the app switches automatically if it's retired
const $ = (id) => document.getElementById(id);
const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

/* ---------- storage helpers ---------- */
const store = {
  get(k, d = '') { try { return localStorage.getItem('lp.' + k) ?? d; } catch { return d; } },
  set(k, v) { try { localStorage.setItem('lp.' + k, v); } catch {} },
};
function idb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open('lesson-planner', 1);
    req.onupgradeneeded = () => req.result.createObjectStore('files');
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}
async function idbDo(mode, fn) {
  const db = await idb();
  return new Promise((res, rej) => {
    const tx = db.transaction('files', mode);
    const r = fn(tx.objectStore('files'));
    tx.oncomplete = () => res(r && 'result' in r ? r.result : undefined);
    tx.onerror = () => rej(tx.error);
  });
}
const idbGet = (k) => idbDo('readonly', (s) => s.get(k));
const idbPut = (k, v) => idbDo('readwrite', (s) => s.put(v, k));
const idbDel = (k) => idbDo('readwrite', (s) => s.delete(k));

/* ---------- state ---------- */
let template = null;     // { name, buffer }
let handler = null;      // from Templates.load
let photos = [];         // lesson photos: { id, dataUrl, base64, mime }
let review = null;       // { mode: 'plan', sections: [...] } or { mode: 'fills', fills: [...] }

/* ---------- small helpers ---------- */
function showStatus(msg, isErr = false, el = $('status')) { el.textContent = msg; el.classList.toggle('err', isErr); }
function todayISO() { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function defaultYear() { // Indian academic year starts in April
  const d = new Date(); const y = d.getMonth() >= 3 ? d.getFullYear() : d.getFullYear() - 1;
  return `${y}-${String((y + 1) % 100).padStart(2, '0')}`;
}
function dateRange() { // "08-12-2026 to 12-12-2026", or one date when both are the same
  const f = $('dDate').value, t = $('dDateTo').value;
  if (f && t && f !== t) return `${fmtDate(f)} to ${fmtDate(t)}`;
  return fmtDate(f || t);
}
function fmtDate(iso) { if (!iso) return ''; const [y, m, d] = iso.split('-'); return `${d}-${m}-${y}`; } // DD-MM-YYYY (guess)

/* ---------- setup ---------- */
async function loadHandler() {
  handler = null;
  if (template) { try { handler = await Templates.load(template.name, template.buffer); } catch (e) { console.warn(e); } }
  renderImageSections();
}

function refreshSetup() {
  const ready = $('apiKey').value.trim() && template;
  $('setupDone').classList.toggle('hidden', !ready);
  $('templateInfo').classList.toggle('hidden', !template);
  $('templateInput').classList.toggle('hidden', !!template);
  if (template) $('templateName').textContent = '📄 ' + template.name;
}

function imageSections() {
  try { return JSON.parse(store.get('imageSections', 'null')); } catch { return null; }
}
function renderImageSections() {
  const box = $('imageSections'), wrap = $('imageSectionsWrap');
  const plan = handler?.plan;
  wrap.classList.toggle('hidden', !plan);
  if (!plan) return;
  let chosen = imageSections();
  if (!chosen) chosen = plan.sections.filter((s) => /motivation|recall|प्रेरणा|aids|ict/i.test(s.title)).map((s) => s.letter); // default guess
  box.innerHTML = '';
  for (const s of plan.sections) {
    const l = document.createElement('label');
    l.className = 'check';
    l.innerHTML = `<input type="checkbox" value="${s.letter}"> <span>${esc(s.title)}</span>`;
    const cb = l.querySelector('input');
    cb.checked = chosen.includes(s.letter);
    cb.addEventListener('change', () => {
      store.set('imageSections', JSON.stringify([...box.querySelectorAll('input:checked')].map((x) => x.value)));
    });
    box.appendChild(l);
  }
  if (!imageSections()) store.set('imageSections', JSON.stringify(chosen));
}

async function initSetup() {
  $('apiKey').value = store.get('apiKey');
  $('rules').value = store.get('rules');
  $('language').value = store.get('language', 'Hindi');
  try { const t = await idbGet('template'); if (t) template = t; } catch (e) { console.warn(e); }
  if (!template) { // first run: use the school template that ships with the app
    try {
      const res = await fetch(DEFAULT_TEMPLATE);
      if (res.ok) { template = { name: 'Lesson plan.xlsx', buffer: await res.arrayBuffer() }; try { await idbPut('template', template); } catch {} }
    } catch (e) { console.warn('No default template', e); }
  }
  refreshSetup();
  await loadHandler();
  if ($('apiKey').value && template) $('setup').open = false;

  $('apiKey').addEventListener('input', () => {
    const v = $('apiKey').value.trim();
    // Pasting the whole setup link here restores everything in one go.
    if (/[#&]s=/.test(v)) {
      if (applySetupLink(v)) {
        $('apiKey').value = store.get('apiKey'); $('rules').value = store.get('rules'); $('language').value = store.get('language', 'Hindi');
        for (const [id, key] of DETAIL_FIELDS) if (key !== 'lesson') $(id).value = store.get(key, $(id).value);
        renderImageSections(); refreshSetup();
        showStatus('Setup restored from the link. You\'re ready to go.', false, $('setupStatus'));
        return;
      }
      showStatus('That link didn\'t work. Ask for a new setup link.', true, $('setupStatus'));
      return;
    }
    store.set('apiKey', v); refreshSetup();
  });
  $('rules').addEventListener('input', () => store.set('rules', $('rules').value));
  $('language').addEventListener('input', () => store.set('language', $('language').value));
  $('templateInput').addEventListener('change', async (e) => {
    const f = e.target.files[0];
    if (!f) return;
    const buffer = await f.arrayBuffer();
    e.target.value = '';
    try { await Templates.load(f.name, buffer); } catch (err) { showStatus('Couldn\'t use that file: ' + err.message, true); return; }
    template = { name: f.name, buffer };
    try { await idbPut('template', template); } catch (err) { console.warn(err); }
    store.set('imageSections', 'null');
    refreshSetup();
    await loadHandler();
    showStatus('Template saved.');
  });
  $('templateClear').addEventListener('click', async () => {
    template = null; handler = null;
    try { await idbDel('template'); } catch {}
    refreshSetup(); renderImageSections();
  });
}

/* ---------- setup link: one link that sets everything up on another phone ----------
   The settings travel in the part of the link after "#", which browsers never send to any server.
   The link stays in the address bar so that "Add to Home Screen" on iPhone keeps it too. */
const LINK_KEYS = ['apiKey', 'rules', 'language', 'imageSections', 'subject', 'klass', 'year'];
const b64url = (s) => btoa(unescape(encodeURIComponent(s))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const unb64url = (s) => decodeURIComponent(escape(atob(s.replace(/-/g, '+').replace(/_/g, '/'))));
let cameFromSetupLink = false;

function applySetupLink(text = location.hash) {
  const m = /[#&]s=([\w-]+)/.exec(text);
  if (!m) return false;
  try {
    const data = JSON.parse(unb64url(m[1]));
    for (const k of LINK_KEYS) if (typeof data[k] === 'string') store.set(k, data[k]);
    if (text === location.hash) cameFromSetupLink = true;
    return true;
  } catch (e) { console.warn('Bad setup link', e); return false; }
}
function makeSetupLink() {
  const data = {};
  for (const k of LINK_KEYS) { const v = store.get(k, null); if (v) data[k] = v; }
  return location.origin + location.pathname + '#s=' + b64url(JSON.stringify(data));
}
async function shareSetupLink() {
  if (!store.get('apiKey')) { showStatus('Add the Gemini API key first.', true, $('setupStatus')); return; }
  const url = makeSetupLink();
  const text = 'Lesson Planner – यह लिंक खोलें, ऐप तैयार है:';
  try {
    if (navigator.share) { await navigator.share({ title: 'Lesson Planner', text, url }); }
    else { await navigator.clipboard.writeText(url); }
    showStatus('Link ready. It contains your API key, so send it only to the person who will use the app.', false, $('setupStatus'));
  } catch (e) {
    if (e.name === 'AbortError') return;
    try { await navigator.clipboard.writeText(url); showStatus('Link copied. Paste it in WhatsApp.', false, $('setupStatus')); }
    catch { prompt('Copy this link:', url); }
  }
}
function isStandalone() { return navigator.standalone === true || matchMedia('(display-mode: standalone)').matches; }
function initWelcome() {
  // iPhone Home Screen apps keep their own storage and start from the page's link, so when the settings
  // arrive by link we leave out the manifest; iPhone then keeps the full link (with settings) on the icon.
  if (!/[#&]s=/.test(location.hash)) {
    const l = document.createElement('link'); l.rel = 'manifest'; l.href = 'manifest.webmanifest'; document.head.appendChild(l);
  }
  if (cameFromSetupLink && !isStandalone()) $('welcome').classList.remove('hidden');
  $('welcomeClose').onclick = () => $('welcome').classList.add('hidden');
}

/* ---------- backup / restore setup ---------- */
const SETUP_KEYS = ['apiKey', 'rules', 'language', 'imageSections', 'subject', 'klass', 'year', 'model'];
const toB64 = (buf) => { let s = ''; const b = new Uint8Array(buf); for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000)); return btoa(s); };

async function exportSetup() {
  const data = { app: 'lesson-planner', saved: new Date().toISOString(), settings: {} };
  for (const k of SETUP_KEYS) { const v = store.get(k, null); if (v != null) data.settings[k] = v; }
  if (template) data.template = { name: template.name, base64: toB64(template.buffer) };
  const file = new File([JSON.stringify(data)], 'lesson-planner-setup.json', { type: 'application/json' });
  try {
    if (navigator.canShare && navigator.canShare({ files: [file] })) { await navigator.share({ files: [file], title: file.name }); }
    else {
      const url = URL.createObjectURL(file);
      const a = document.createElement('a'); a.href = url; a.download = file.name; document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
    }
    showStatus('Setup file ready. Keep it in Files or iCloud Drive. It contains your API key, so don\'t share it.', false, $('setupStatus'));
  } catch (e) { if (e.name !== 'AbortError') showStatus('Couldn\'t save the setup file: ' + e.message, true, $('setupStatus')); }
}

async function importSetup(file) {
  try {
    const data = JSON.parse(await file.text());
    if (data.app !== 'lesson-planner') throw new Error('this isn\'t a Lesson Planner setup file');
    for (const [k, v] of Object.entries(data.settings || {})) if (SETUP_KEYS.includes(k)) store.set(k, v);
    if (data.template?.base64) {
      const buffer = b64ToBytes(data.template.base64).buffer;
      template = { name: data.template.name, buffer };
      try { await idbPut('template', template); } catch (e) { console.warn(e); }
    }
    $('apiKey').value = store.get('apiKey'); $('rules').value = store.get('rules'); $('language').value = store.get('language', 'Hindi');
    for (const [id, key] of DETAIL_FIELDS) if (key !== 'lesson') $(id).value = store.get(key, $(id).value);
    refreshSetup();
    await loadHandler();
    showStatus('Setup loaded. You\'re ready to go.', false, $('setupStatus'));
  } catch (e) { showStatus('Couldn\'t load that file: ' + e.message, true, $('setupStatus')); }
}

function initBackup() {
  $('exportSetup').onclick = exportSetup;
  $('importSetupBtn').onclick = () => $('importSetup').click();
  $('importSetup').addEventListener('change', (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) importSetup(f); });
  // Ask the browser not to clear our saved data when space runs low.
  try { navigator.storage?.persist?.(); } catch {}
}

/* ---------- lesson details ---------- */
const DETAIL_FIELDS = [ // input id, storage key, default
  ['dSubject', 'subject', 'हिंदी'],
  ['dClass', 'klass', ''],
  ['dYear', 'year', null],
  ['dLesson', 'lesson', ''],
];
function initDetails() {
  for (const [id, key, def] of DETAIL_FIELDS) {
    $(id).value = store.get(key, def ?? defaultYear());
    $(id).addEventListener('input', () => store.set(key, $(id).value));
  }
  $('dDate').value = todayISO();
  $('dDateTo').value = todayISO();
  // Keep "to" on or after "from".
  $('dDate').addEventListener('change', () => { if (!$('dDateTo').value || $('dDateTo').value < $('dDate').value) $('dDateTo').value = $('dDate').value; });
  $('dDateTo').addEventListener('change', () => { if ($('dDate').value && $('dDateTo').value && $('dDateTo').value < $('dDate').value) $('dDate').value = $('dDateTo').value; });
}
function details() {
  return {
    subject: $('dSubject').value.trim(), klass: $('dClass').value.trim(), year: $('dYear').value.trim(),
    lesson: $('dLesson').value.trim(), date: dateRange(),
  };
}

/* ---------- photos ---------- */
function loadImage(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Could not open the picture'));
    img.src = src;
  });
}
// Shrink a picture (File/Blob) and return JPEG data.
async function shrink(blob, maxSide) {
  const url = URL.createObjectURL(blob);
  try {
    const img = await loadImage(url);
    const scale = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight));
    const c = document.createElement('canvas');
    c.width = Math.round(img.naturalWidth * scale); c.height = Math.round(img.naturalHeight * scale);
    const ctx = c.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(img, 0, 0, c.width, c.height);
    const dataUrl = c.toDataURL('image/jpeg', 0.85);
    return { dataUrl, base64: dataUrl.split(',')[1], mime: 'image/jpeg', width: c.width, height: c.height };
  } finally { URL.revokeObjectURL(url); }
}
const b64ToBytes = (b64) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));

function renderThumbs() {
  const box = $('thumbs');
  box.innerHTML = '';
  photos.forEach((p, i) => {
    const d = document.createElement('div');
    d.className = 'thumb';
    d.innerHTML = `<img alt="Lesson photo ${i + 1}"><button type="button" aria-label="Remove photo ${i + 1}">✕</button>`;
    d.querySelector('img').src = p.dataUrl;
    d.querySelector('button').onclick = () => { photos = photos.filter((x) => x.id !== p.id); renderThumbs(); };
    box.appendChild(d);
  });
}
function initPhotos() {
  $('addCamera').onclick = () => $('cameraInput').click();
  $('addLibrary').onclick = () => $('libraryInput').click();
  for (const id of ['cameraInput', 'libraryInput']) {
    $(id).addEventListener('change', async (e) => {
      for (const f of e.target.files) {
        try { photos.push({ id: Math.random().toString(36).slice(2), ...(await shrink(f, 1600)) }); } catch (err) { showStatus(err.message, true); }
      }
      e.target.value = '';
      renderThumbs();
    });
  }
}

/* ---------- Gemini ---------- */
// Google retires model names over time. We start with DEFAULT_MODEL, and if Google says a model is gone,
// we switch to the one it suggests, or the newest "flash" model this key can use, and remember it.
async function listFlashModels(key) {
  const res = await fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { headers: { 'x-goog-api-key': key } });
  if (!res.ok) return [];
  const data = await res.json().catch(() => ({}));
  const ver = (n) => parseFloat((/gemini-(\d+(?:\.\d+)?)/.exec(n) || [])[1] || '0');
  return (data.models || [])
    .filter((m) => (m.supportedGenerationMethods || []).includes('generateContent'))
    .map((m) => m.name.replace(/^models\//, ''))
    .filter((n) => /^gemini-[\d.]+-flash/.test(n) && !/image|tts|audio|live|embed|preview|exp/.test(n))
    .sort((x, y) => ver(y) - ver(x) || (/lite/.test(x) ? 1 : 0) - (/lite/.test(y) ? 1 : 0));
}

async function geminiOnce(model, key, body) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`;
  const res = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json', 'x-goog-api-key': key }, body: JSON.stringify(body) });
  const data = await res.json().catch(() => ({}));
  return { res, data, msg: data?.error?.message || res.statusText };
}

async function callGemini(prompt, images) {
  const key = store.get('apiKey');
  const body = {
    contents: [{ role: 'user', parts: [{ text: prompt }, ...images.map((p) => ({ inline_data: { mime_type: p.mime, data: p.base64 } }))] }],
    generationConfig: { responseMimeType: 'application/json', temperature: 0.4 },
  };
  const tried = new Set();
  let model = store.get('model', '') || DEFAULT_MODEL;
  let r, fallbacks = null;
  for (;;) {
    tried.add(model);
    r = await geminiOnce(model, key, body);
    const gone = (r.res.status === 404 || r.res.status === 400) && /no longer available|not found|not supported|deprecated|retired/i.test(r.msg);
    if (!gone) break;
    const suggested = (/models\/([\w.-]+)/.exec(r.msg.replace(/models\/[\w.-]+ is/, '')) || [])[1];
    if (!fallbacks) fallbacks = [suggested, ...(await listFlashModels(key))].filter(Boolean);
    const next = fallbacks.find((m) => !tried.has(m));
    if (!next) break;
    model = next;
  }
  if (r.res.ok && model !== store.get('model', '')) store.set('model', model);
  const { res, data, msg } = r;
  if (!res.ok) {
    if (res.status === 400 && /API key/i.test(msg)) throw new Error('Google says the API key isn\'t valid. Check it in Setup.');
    if (res.status === 429) throw new Error('You\'ve hit the free limit for now. Wait a minute and try again.');
    if (res.status === 503) throw new Error('Gemini is busy right now. Wait a minute and try again.');
    throw new Error('Gemini error (' + res.status + '): ' + msg);
  }
  const text = data?.candidates?.[0]?.content?.parts?.map((p) => p.text || '').join('') || '';
  if (!text) throw new Error('Gemini sent back an empty answer. Try again, or try clearer photos.');
  return JSON.parse(text.replace(/^```(?:json)?\s*|\s*```$/g, ''));
}

function detailsBlock(d) {
  return [`Subject: ${d.subject || '(not given)'}`, `Class: ${d.klass || '(not given)'}`, `Lesson / topic: ${d.lesson || '(work it out from the photos)'}`,
    `Date: ${d.date || '(not given)'}`, `Academic year: ${d.year || '(not given)'}`].join('\n');
}

function planPrompt(plan, d, rules, note, lang, imgLetters) {
  const secList = plan.sections.map((s) => `- ${s.letter}: ${s.title}`).join('\n');
  const hindi = /hindi|हिंदी|हिन्दी/i.test(lang);
  return `You are an experienced school teacher in India writing a pedagogical lesson plan.

The photos show this lesson's material (textbook pages, worksheets, notes). Read them carefully.

LESSON DETAILS (typed by the teacher, use them exactly):
${detailsBlock(d)}

The lesson plan has these sections (letter: heading):
${secList}

TEACHER'S STANDING RULES (always follow these; they override everything else):
${rules.trim() || '(none)'}

NOTE FOR THIS LESSON:
${note.trim() || '(none)'}

Write the content for EVERY section.
- Write in ${lang}${hindi ? ' (Devanagari script). Keep the lesson\'s own Hindi words, poem lines and names exactly as in the book' : ''}.
- The plan is a spreadsheet: each section is a column, and each section gets 5 to 10 separate rows (cells).
- Every row (cell) holds 2 to 3 full sentences, each sentence on its own line (separate them with "\\n"). Each row covers one clear point, step or idea.
- Make it specific to this lesson, practical for the classroom, and right for the class level.
- Do not repeat the section heading, subject, class, date or year inside the sections. Do not number the rows or add bullets.

Pictures: for these sections, suggest one picture each: ${imgLetters.length ? imgLetters.join(', ') : '(none)'}.
The picture must show the LESSON ITSELF: its story, characters, places or objects (for example, for an Akbar-Birbal story: Akbar and Birbal talking in the Mughal court). Never picture the teaching method or the section's heading (no "role play", "students in class", "teacher with chart" pictures). Use a different moment or object from the lesson for each picture.
For each picture give:
- "scene": one English sentence describing that moment as a colourful cartoon for children, naming the characters and what they wear and do, and the setting.
- "search": 2 to 4 English keywords about the lesson's characters or objects (for example "Akbar Birbal", "Mughal court", "earthen pot water").
- "caption": a short caption in ${lang}.

Heading details: the teacher may type the subject, lesson name and class in English or in Hindi written with English letters (for example "peene ka paani" or "Drinking water"). Give them back written in ${lang}${hindi ? ' Devanagari script (for example "peene ka paani" becomes "पीने का पानी", "Hindi" becomes "हिंदी")' : ''}. Transliterate Hindi words; translate English words. Keep class names like "III-A" or "5B" exactly as typed. If the lesson name is empty, use the lesson's title from the photos.

Return JSON only, in this shape:
{"details":{"subject":"...","lesson":"...","klass":"..."},"sections":[{"letter":"A","rows":["sentence one\\nsentence two", "...", "..."]}],"images":[{"letter":"B","scene":"...","search":"...","caption":"..."}]}`;
}

function fillsPrompt(h, d, rules, note) {
  const today = new Date().toLocaleDateString(undefined, { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });
  return `You are helping a teacher fill in their weekly lesson plan template.

The photos show this week's lesson material (textbook pages, worksheets, teacher guide, notes). Read them carefully.

TEMPLATE:
${h.listing}

LESSON DETAILS (typed by the teacher; put each in its matching blank if the template has one):
${detailsBlock(d)}

TEACHER'S STANDING RULES (always follow these exactly; they override everything else):
${rules.trim() || '(none)'}

NOTE FOR THIS WEEK:
${note.trim() || '(none)'}

Today's date is ${today}.

Fill in the template from the lesson photos. Return JSON only, in this shape:
{"fills":[{"id":"<id exactly as shown in square brackets>","mode":"set"|"append","text":"<what to write>"}]}

How to choose:
- "set" replaces the whole cell or paragraph. Use it for an empty spot, or one that is only a placeholder such as "[Objective]", "{{topic}}", "____" or "Click here to enter text".
- "append" keeps the existing text and adds yours after it. Use it when the spot holds a label followed by nothing, like "Objective:".
${h.guide}
- Never change headings, labels or instructions. Only fill the blanks.
- If the photos don't give you enough to fill a blank, leave it out rather than inventing details.
- Write in a clear, professional teacher voice. Keep each entry concise.`;
}

/* ---------- free pictures ----------
   1. Cartoon made for this lesson by Pollinations (free, no key): https://pollinations.ai
   2. Web search for illustrations: Openverse (free, openly licensed), then Wikimedia Commons. */
function cartoonUrl(scene, seed) {
  const prompt = `${scene}. Colourful cartoon illustration for Indian primary school children, storybook style, friendly faces, simple background, no text, no letters`;
  return `https://image.pollinations.ai/prompt/${encodeURIComponent(prompt)}?width=768&height=512&nologo=true&seed=${seed}`;
}
async function searchOpenverse(query) {
  const u = new URL('https://api.openverse.org/v1/images/');
  Object.entries({ q: query, category: 'illustration,digitized_artwork', page_size: '12', mature: 'false' }).forEach(([k, v]) => u.searchParams.set(k, v));
  const res = await fetchWithTimeout(u, 8000);
  if (!res.ok) return [];
  const data = await res.json().catch(() => ({}));
  return (data.results || []).map((r) => r.thumbnail).filter(Boolean);
}
async function searchWikimedia(query) {
  const u = new URL('https://commons.wikimedia.org/w/api.php');
  Object.entries({
    action: 'query', format: 'json', origin: '*', generator: 'search', gsrnamespace: '6', gsrlimit: '12',
    gsrsearch: `${query} filetype:bitmap`, prop: 'imageinfo', iiprop: 'url|mime', iiurlwidth: '600',
  }).forEach(([k, v]) => u.searchParams.set(k, v));
  const res = await fetchWithTimeout(u, 8000);
  if (!res.ok) return [];
  const data = await res.json();
  const pages = Object.values(data?.query?.pages || {}).sort((a, b) => (a.index || 0) - (b.index || 0));
  return pages.map((p) => p.imageinfo?.[0]).filter((ii) => ii && /jpeg|png/.test(ii.mime) && ii.thumburl).map((ii) => ii.thumburl);
}
// Ask both sites at once and use whichever answers first with pictures.
function searchPictures(query) {
  return new Promise((resolve, reject) => {
    let pending = 2, failed = 0;
    const done = (list, err) => {
      pending--; if (err) failed++;
      if (list && list.length) { resolve(list); return; }
      if (!pending) failed === 2 ? reject(new Error('Couldn\'t reach the picture websites (' + err.message + ').')) : resolve([]);
    };
    searchOpenverse(query).then((l) => done(l), (e) => done(null, e));
    searchWikimedia(query).then((l) => done(l), (e) => done(null, e));
  });
}
// fetch that gives up after `ms` milliseconds instead of spinning forever
async function fetchWithTimeout(url, ms, opts = {}) {
  const ctl = new AbortController();
  const t = setTimeout(() => ctl.abort(), ms);
  try { return await fetch(url, { ...opts, signal: ctl.signal }); }
  catch (e) { throw new Error(e.name === 'AbortError' ? 'took too long' : 'could not connect'); }
  finally { clearTimeout(t); }
}
async function pictureFromUrl(url, ms = 15000) {
  const res = await fetchWithTimeout(url, ms);
  if (!res.ok) throw new Error('Could not download the picture');
  return shrink(await res.blob(), 700);
}

/* ---------- generate ---------- */
async function generate() {
  if (!store.get('apiKey')) { $('setup').open = true; showStatus('Add your Gemini API key in Setup first.', true); return; }
  if (!template) { $('setup').open = true; showStatus('Add your lesson plan template in Setup first.', true); return; }
  if (!photos.length) { showStatus('Add at least one photo of the lesson.', true); return; }
  if (!navigator.onLine) { showStatus('You\'re offline. Connect to the internet to fill in the plan.', true); return; }

  const btn = $('generate');
  btn.disabled = true;
  btn.innerHTML = '<span class="spinner"></span> Reading your photos…';
  showStatus('This usually takes 20 to 60 seconds.');
  try {
    handler = await Templates.load(template.name, template.buffer);
    const d = details(), rules = store.get('rules'), note = $('weekNote').value;
    if (handler.plan) {
      const plan = handler.plan;
      const imgLetters = (imageSections() || []).filter((l) => plan.sections.some((s) => s.letter === l));
      const out = await callGemini(planPrompt(plan, d, rules, note, store.get('language', 'Hindi') || 'Hindi', imgLetters), photos);
      const byLetter = new Map((out.sections || []).map((s) => [String(s.letter || '').toUpperCase(), s.rows ?? s.text]));
      const imgs = new Map((out.images || []).map((s) => [String(s.letter || '').toUpperCase(), s]));
      const hd = out.details || {};
      const pick = (k) => (typeof hd[k] === 'string' && hd[k].trim()) ? hd[k].trim() : d[k];
      review = {
        mode: 'plan',
        heading: { subject: pick('subject'), lesson: pick('lesson'), klass: d.klass ? pick('klass') : '' },
        sections: plan.sections.map((s) => {
          const t = byLetter.get(s.letter);
          return {
            letter: s.letter, title: s.title, text: Array.isArray(t) ? t.map((x) => String(x).trim()).filter(Boolean).join('\n\n') : (t || ''),
            wantsImg: imgLetters.includes(s.letter),
            query: imgs.get(s.letter)?.search || d.lesson || '', caption: imgs.get(s.letter)?.caption || '',
            scene: imgs.get(s.letter)?.scene || imgs.get(s.letter)?.search || d.lesson || '',
            results: null, ri: -1, img: null,
          };
        }),
      };
      if (!review.sections.some((s) => s.text.trim())) throw new Error('Gemini didn\'t write anything. Check that the photos are clear and try again.');
      renderReview();
      showStatus('Done. Check each section below.');
      (async () => { for (const s of review.sections.filter((x) => x.wantsImg)) await cartoonPicture(s); })(); // one at a time: the free service allows one drawing at once
    } else {
      const out = await callGemini(fillsPrompt(handler, d, rules, note), photos);
      const seen = new Set();
      const fills = (Array.isArray(out) ? out : out.fills || [])
        .map((f) => ({ id: handler.normalizeId(f.id ?? ''), mode: f.mode === 'append' ? 'append' : 'set', text: typeof f.text === 'string' ? f.text.trim() : '' }))
        .filter((f) => f.text && handler.items.has(f.id) && !seen.has(f.id) && seen.add(f.id));
      if (!fills.length) throw new Error('Gemini didn\'t find anything to fill in. Check that the photos are clear and the template has blank spaces.');
      review = { mode: 'fills', fills };
      renderReview();
      showStatus(`Filled ${fills.length} spaces. Check them below.`);
    }
    $('reviewCard').classList.remove('hidden');
    showStatus('', false, $('saveStatus'));
    $('reviewCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) {
    console.error(e);
    showStatus(e.message || String(e), true);
  } finally {
    btn.disabled = false;
    btn.textContent = 'Fill in my plan';
  }
}

/* ---------- review ---------- */
function renderReview() {
  const box = $('fills');
  box.innerHTML = '';
  if (review.mode === 'plan') {
    const hd = document.createElement('div');
    hd.className = 'fill';
    hd.innerHTML = `<div class="sec-title">Heading (as it will appear in the plan)</div>
      <div class="grid2">
        <div><label for="hSubject">Subject</label><input type="text" id="hSubject"></div>
        <div><label for="hClass">Class</label><input type="text" id="hClass"></div>
        <div class="span2"><label for="hLesson">Lesson / topic</label><input type="text" id="hLesson"></div>
      </div>`;
    for (const [id, k] of [['hSubject', 'subject'], ['hClass', 'klass'], ['hLesson', 'lesson']]) {
      const inp = hd.querySelector('#' + id);
      inp.value = review.heading[k] || '';
      inp.addEventListener('input', () => { review.heading[k] = inp.value; });
    }
    box.appendChild(hd);
    review.sections.forEach((s) => {
      const d = document.createElement('div');
      d.className = 'fill';
      d.innerHTML = `<div class="sec-title"></div><textarea rows="7" aria-label="Section text"></textarea>
        <div class="pic-wrap"></div>
        <div class="pic-actions"><button type="button" class="small-btn add-pic">🖼️ Add a picture here</button></div>`;
      d.querySelector('.sec-title').textContent = s.title;
      const ta = d.querySelector('textarea');
      ta.value = s.text;
      ta.addEventListener('input', () => { s.text = ta.value; });
      s.el = d;
      d.querySelector('.add-pic').onclick = () => { s.wantsImg = true; if (!s.query) s.query = details().lesson; if (!s.scene) s.scene = review.heading?.lesson || details().lesson; renderPic(s); if (!s.img) cartoonPicture(s); };
      box.appendChild(d);
      renderPic(s);
    });
  } else {
    review.fills.forEach((f) => {
      const it = handler.items.get(f.id);
      const d = document.createElement('div');
      d.className = 'fill';
      d.innerHTML = `<div class="where"></div><textarea aria-label="Text to fill"></textarea><label class="skip"><input type="checkbox"> Leave this blank</label>`;
      d.querySelector('.where').textContent = it ? it.where : f.id;
      const ta = d.querySelector('textarea');
      ta.value = f.text;
      ta.addEventListener('input', () => { f.text = ta.value; });
      const cb = d.querySelector('input');
      cb.addEventListener('change', () => { f.skip = cb.checked; ta.disabled = cb.checked; });
      box.appendChild(d);
    });
  }
}

function renderPic(s) {
  const wrap = s.el.querySelector('.pic-wrap'), add = s.el.querySelector('.pic-actions');
  add.classList.toggle('hidden', s.wantsImg);
  if (!s.wantsImg) { wrap.innerHTML = ''; return; }
  wrap.innerHTML = `<div class="pic">
      <div class="pic-box">${s.loading ? '<span class="spinner"></span>' : s.img ? '<img alt="">' : '<span class="small">No picture yet</span>'}</div>
      <div class="pic-side">
        <textarea class="pic-scene" rows="2" aria-label="What the cartoon should show" placeholder="What the cartoon should show, in English"></textarea>
        <div class="pic-btns">
          <button type="button" class="small-btn pic-cartoon">🎨 New cartoon</button>
          <button type="button" class="small-btn pic-next">🔎 Web picture</button>
          <button type="button" class="small-btn pic-book">📖 From textbook photos</button>
          <button type="button" class="small-btn pic-mine">📱 My photo</button>
          <button type="button" class="small-btn pic-del">✕ No picture</button>
        </div>
        <div class="small pic-msg"></div>
      </div></div>`;
  if (s.img) wrap.querySelector('img').src = s.img.dataUrl;
  const q = wrap.querySelector('.pic-scene');
  q.value = s.scene || '';
  q.addEventListener('change', () => { s.scene = q.value.trim(); });
  wrap.querySelector('.pic-cartoon').onclick = () => { s.scene = q.value.trim(); cartoonPicture(s); };
  wrap.querySelector('.pic-next').onclick = () => {
    const t = q.value.trim();
    if (t && t !== s.query) { s.query = t; s.results = null; s.ri = -1; } // search for what's typed in the box
    nextPicture(s);
  };
  wrap.querySelector('.pic-book').onclick = () => {
    if (!photos.length) { s.msg = 'Add textbook photos in step 2 first.'; renderPic(s); return; }
    s.bi = ((s.bi ?? -1) + 1) % photos.length; // each tap shows the next textbook photo
    s.img = photos[s.bi]; s.msg = `Textbook photo ${s.bi + 1} of ${photos.length}`; renderPic(s);
  };
  wrap.querySelector('.pic-del').onclick = () => { s.wantsImg = false; s.img = null; renderPic(s); };
  wrap.querySelector('.pic-mine').onclick = () => {
    const inp = $('picInput');
    inp.onchange = async () => {
      const f = inp.files[0]; inp.value = '';
      if (!f) return;
      try { s.img = await shrink(f, 700); s.msg = ''; } catch (e) { s.msg = e.message; }
      renderPic(s);
    };
    inp.click();
  };
  if (s.msg) wrap.querySelector('.pic-msg').textContent = s.msg;
}

async function cartoonPicture(s) {
  if (!s.scene) { s.msg = 'Type what the picture should show, in English.'; renderPic(s); return; }
  s.loading = true; s.msg = 'Drawing a cartoon… this can take up to 30 seconds.'; renderPic(s);
  try {
    s.seed = (s.seed || Math.floor(Math.random() * 100000)) + 1;
    try { s.img = await pictureFromUrl(cartoonUrl(s.scene, s.seed), 45000); }
    catch (e) { s.msg = 'Still drawing… trying once more.'; renderPic(s); await new Promise((r) => setTimeout(r, 3000)); s.img = await pictureFromUrl(cartoonUrl(s.scene, s.seed + 7), 45000); }
    s.msg = '';
  } catch (e) {
    console.warn(e);
    s.loading = false;
    s.msg = 'The cartoon service didn\'t answer (' + e.message + '). Looking for a web picture instead…';
    renderPic(s);
    return nextPicture(s, true); // fall back to web pictures
  }
  s.loading = false; renderPic(s);
}

async function nextPicture(s, fromCartoon = false) {
  if (s.loading && !fromCartoon) return; // already busy, ignore extra taps
  if (!s.query) { s.msg = 'Type a few English words in the box, then tap Web picture.'; renderPic(s); return; }
  s.loading = true; s.msg = 'Searching the web for "' + s.query + '"…'; renderPic(s);
  const job = (async () => {
    if (!s.results) { s.results = await searchPictures(s.query); s.ri = -1; }
    if (!s.results.length) throw new Error('No web pictures found for "' + s.query + '". Try other words.');
    let lastErr;
    for (let tries = 0; tries < Math.min(3, s.results.length); tries++) { // the next few, in case one fails
      s.ri = (s.ri + 1) % s.results.length;
      try { return await pictureFromUrl(s.results[s.ri], 8000); } catch (e) { lastErr = e; }
    }
    throw new Error('Web pictures aren\'t loading right now (' + (lastErr?.message || 'no answer') + ').');
  })();
  const limit = new Promise((_, rej) => setTimeout(() => rej(new Error('The web picture search took too long.')), 25000));
  try {
    s.img = await Promise.race([job, limit]);
    s.msg = '';
  } catch (e) {
    console.warn(e);
    s.msg = (e.message || 'Couldn\'t get a picture.') + ' Try New cartoon, My photo or a textbook photo.';
  } finally {
    s.loading = false; renderPic(s);
  }
}

/* ---------- save ---------- */
function outputName() {
  const ext = Templates.kindOf(template.name);
  const d = details();
  const base = [d.lesson || template.name.replace(/\.[^.]+$/, ''), d.klass, d.date || todayISO()].filter(Boolean).join(' ');
  return `${base.replace(/[\\/:*?"<>|]+/g, '-')}.${ext}`;
}

async function save() {
  const btn = $('makeFile');
  btn.disabled = true;
  try {
    let blob;
    if (review.mode === 'plan') {
      const sections = {}, images = {};
      for (const s of review.sections) {
        sections[s.letter] = s.text.split(/\n\s*\n/).map((x) => x.trim()).filter(Boolean); // blank line = next row
        if (s.wantsImg && s.img) images[s.letter] = { bytes: b64ToBytes(s.img.base64), mime: s.img.mime, width: s.img.width, height: s.img.height, caption: s.caption };
      }
      blob = await handler.buildPlan({ details: { ...details(), ...review.heading }, sections, images });
    } else {
      blob = await handler.build(review.fills.filter((f) => !f.skip));
    }
    const name = outputName();
    const file = new File([blob], name, { type: blob.type });
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      try {
        await navigator.share({ files: [file], title: name });
        showStatus('Done. Pick Mail to email it, or Save to Files.', false, $('saveStatus'));
        return;
      } catch (e) {
        if (e.name === 'AbortError') { showStatus('', false, $('saveStatus')); return; }
        console.warn('Share failed, falling back to download', e);
      }
    }
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
    showStatus('Saved ' + name, false, $('saveStatus'));
  } catch (e) {
    console.error(e);
    showStatus('Couldn\'t make the file: ' + e.message, true, $('saveStatus'));
  } finally {
    btn.disabled = false;
  }
}

/* ---------- boot ---------- */
applySetupLink();
initWelcome();
initDetails();
initBackup();
$('shareLink').onclick = shareSetupLink;
initSetup();
initPhotos();
$('generate').addEventListener('click', generate);
$('makeFile').addEventListener('click', save);

if ('serviceWorker' in navigator && location.protocol === 'https:') {
  navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then((reg) => reg.update()).catch((e) => console.warn('SW failed', e));
  // When a new version takes over, reload once so the new code runs.
  let reloaded = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => { if (!reloaded) { reloaded = true; location.reload(); } });
}
// "Get the latest version": drop the saved copy of the app and reload from the server. Settings and template are kept.
$('forceUpdate').addEventListener('click', async (e) => {
  e.preventDefault();
  try {
    for (const r of (await navigator.serviceWorker?.getRegistrations()) || []) await r.unregister();
    for (const k of await caches.keys()) await caches.delete(k);
  } catch (err) { console.warn(err); }
  location.replace(location.pathname + '?fresh=' + Date.now() + location.hash);
});

// For automated tests only.
window.__lp = { get handler() { return handler; }, get review() { return review; } };
