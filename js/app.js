// Kurt's super cool nerd helper: app shell, router, pages.
import { DOCS, PORTAL, CATALOG, AVAIL, GLOSSARY } from './catalog.js';
import { RECIPES, getRecipe, LB_VIEW_JSON } from './recipes.js';
import { ERRORS, matchErrors } from './errors.js';
import { esc, fmt, resolve, renderDesigner, renderLegend, drawDeps, docLink, allNodes } from './designer.js';
import { kindOf, extractText, loadImage, extractTables, tablesFromHtml, extractRows, parseDelimited, readFlowZip, readFlowIds } from './attach.js';
import { clipBlocks } from './clip.js';
import { flowPackage, zip } from './flowpkg.js';
import { templateBlob, DEFAULT_CATS } from './wbtemplate.js';
import { sopSpec, sopHTML } from './sop.js';
import { scanAttachments, suggest, autoFill, foundAnything } from './prefill.js';
import { emptySentence, renderSentence, matchPlain, sentenceMissing, sentenceToRecipe } from './builder.js';

/* ---------------- state ---------------- */
const KEY = 'nerd-helper-v1';
const defaults = { recipeId: null, data: {}, wzStep: 0, view: 'preview', deps: false, gstep: 0, sel: null, tab: 'params', aiMode: 'A', newTab: 'recipe', sentence: emptySentence(), plain: '' };
let S = Object.assign({}, defaults, JSON.parse(localStorage.getItem(KEY) || '{}'));
const save = () => localStorage.setItem(KEY, JSON.stringify(S));
const $ = (sel, root = document) => root.querySelector(sel);
const app = () => $('#app');

function toast(msg) {
  const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg;
  document.body.appendChild(t); setTimeout(() => t.remove(), 1800);
}
async function copy(text, msg = 'Copied ✓') {
  try { await navigator.clipboard.writeText(text); toast(msg); }
  catch { const ta = document.createElement('textarea'); ta.value = text; document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove(); toast(msg); }
}

/* ---------------- recipe + data helpers ---------------- */
function currentRecipe() {
  if (S.recipeId === 'custom') return sentenceToRecipe(S.sentence);
  return getRecipe(S.recipeId);
}
function rdata(r) {
  if (!S.data[r.id]) S.data[r.id] = { inputs: {}, sources: [] };
  if (r.srcFields && !S.data[r.id].sources.length) S.data[r.id].sources.push({});
  return S.data[r.id];
}
// Inputs merged with defaults; __auto marks values that came from defaults (sky blue)
function effInputs(r) {
  const d = rdata(r), out = {}, auto = new Set();
  (r.inputs || []).forEach(i => {
    const v = d.inputs[i.id];
    if (v !== undefined && v !== '') out[i.id] = v;
    else if (i.def !== undefined) { out[i.id] = i.def; auto.add(i.id); }
  });
  out.__auto = auto;
  return out;
}
function inputClass(def, val) {
  if (val !== undefined && val !== '') return (def.def !== undefined && val === def.def) ? 'st-auto' : 'st-user';
  if (def.def !== undefined) return 'st-auto';
  return def.req ? 'st-req' : '';
}
function missingCount(r) {
  const d = rdata(r); let n = 0;
  (r.inputs || []).forEach(i => { if (i.req && !(d.inputs[i.id] || '').trim()) n++; });
  if (r.srcFields) d.sources.forEach(s => r.srcFields.forEach(f => { if (f.req && !(s[f.id] || '').trim()) n++; }));
  return n;
}

/* ---------------- shell ---------------- */
const NAV = [['wizard', 'Flow Wizard'], ['errors', 'Error Help'], ['office', 'Office Toolkit'], ['onenote', 'OneNote'], ['lineblock', 'Line & Block'], ['docs', 'Docs Library']];
function shell(route) {
  $('#nav').innerHTML = NAV.map(([id, t]) => `<a href="#/${id}" class="${route === id ? 'on' : ''}">${t}</a>`).join('');
}

function route() {
  const [r, q] = (location.hash.replace('#/', '') || 'wizard').split('?');
  const g = new URLSearchParams(q || '').get('guide');
  if (r === 'wizard' && g && getRecipe(g)) { S.recipeId = g; S.view = 'guided'; S.gstep = 0; save(); history.replaceState(null, '', '#/wizard'); }
  shell(r);
  ({ wizard: pageWizard, errors: pageErrors, office: pageOffice, onenote: pageOneNote, lineblock: pageLineBlock, settings: pageSettings, docs: pageDocs }[r] || pageWizard)();
  window.scrollTo(0, 0);
}
window.addEventListener('hashchange', route);

/* ================= FLOW WIZARD ================= */
function pageWizard() {
  if (!S.recipeId) return pageNewFlow();
  const r = currentRecipe();
  if (!r) { S.recipeId = null; save(); return pageNewFlow(); }
  const views = [['preview', 'Preview'], ['guided', 'Guided Build'], ['compact', 'Compact dock']];
  const head = `<div class="wz-head no-print"><span style="font-size:20px">${r.icon}</span><span class="title">${esc(r.name)}</span>
    <span class="muted small">${esc(r.summary)}</span><span style="margin-left:auto"></span>
    <div class="seg">${views.map(([v, t]) => `<button data-view="${v}" class="${S.view === v ? 'on' : ''}">${t}</button>`).join('')}</div>
    <button class="btn sm" data-act="change">↺ Change flow</button></div>`;
  if (S.view === 'guided') return renderGuided(r, head);
  if (S.view === 'compact') return renderCompact(r, head);
  renderPreview(r, head);
}

/* ---------- New flow (recipes | sentence | plain English) ---------- */
function pageNewFlow() {
  const tabs = [['recipe', '① Pick a recipe'], ['sentence', '② Build a sentence'], ['plain', '③ Describe in plain English']];
  let body = '';
  if (S.newTab === 'recipe') {
    const fixes = RECIPES.filter(r => r.guideOnly);
    body = `<div class="grid2">${RECIPES.filter(r => !r.guideOnly).map(r => `<button class="rc" data-recipe="${r.id}"><b>${r.icon} ${esc(r.name)}</b><span class="small muted">${esc(r.summary)}</span>
      <span class="small" style="margin-top:6px;display:block">${r.steps.length} guided steps · ${r.chapters.length} chapters</span></button>`).join('')}</div>
      ${fixes.length ? `<h3 style="margin-top:18px">🛠 Fix a flow you already have</h3><div class="grid2">${fixes.map(r => `<button class="rc" data-recipe="${r.id}" data-guide="1"><b>${r.icon} ${esc(r.name)}</b><span class="small muted">${esc(r.summary)}</span>
        <span class="small" style="margin-top:6px;display:block">${r.steps.length} guided steps</span></button>`).join('')}</div>` : ''}
      <div class="note info">Need something else? Describe it in <b>③ plain English</b> (you can attach screenshots and documents) or use <b>② Build a sentence</b>.</div>`;
  } else if (S.newTab === 'sentence') {
    const miss = sentenceMissing(S.sentence);
    body = `<p class="small muted">Only <b>standard</b> connectors are offered. Premium choices are flagged with a free alternative. Red = still needed.</p>
      ${attSeen.length ? `<div class="note info"><b>What the AI read in your pictures</b> (check it, then fix anything red below):<ul>${attSeen.map(t => `<li>${esc(t)}</li>`).join('')}</ul></div>` : ''}
      <div id="sb">${renderSentence(S.sentence)}</div>
      <div style="display:flex;gap:10px;margin-top:12px;align-items:center">
        <button class="btn pri" data-act="genflow" ${miss.length ? 'disabled' : ''}>Generate flow preview →</button>
        <span class="small muted">${miss.length ? 'Still needed: ' + miss.join(', ') : 'Ready.'}</span>
        <button class="btn sm" data-act="resetsb" style="margin-left:auto">Clear</button></div>`;
  } else {
    body = `<div class="grid2"><div>
      <textarea class="ta" id="plain" placeholder="Example: When someone drops an updated tasking tracker in the Taskings folder, tell the section in Teams about anything due in the next week, and keep a master list of all taskings.">${esc(S.plain)}</textarea>
      ${attachPanel()}
      <div style="display:flex;gap:8px;margin-top:10px;align-items:center">
        <button class="btn pri" data-act="plain2blocks">Convert to blocks</button>
        <div class="seg">${aiSeg()}</div></div>
      <p class="small muted">${S.aiMode === 'A' ? 'Offline mode: a keyword matcher reads your text and the text from attached documents. Pictures need Mode B.' : 'AI mode: sends your text, the document text shown above, and the redacted pictures to the AI. Do not include names, IDs, or CUI.'} Anything it can't work out stays <b style="color:#d92d2d">red</b> on the next screen. Nothing is built until you confirm.</p>
      </div><div class="card small"><b>Tips for good results</b><ul>
        <li>Say <b>when</b> it should run (every morning / when a file changes / when an email arrives).</li>
        <li>Say <b>where the data lives</b> (Excel tracker, SharePoint list, Power BI).</li>
        <li>Say <b>what should happen</b> (post in Teams, email, add to a list, create a Planner task).</li>
        <li>Add a <b>rule</b> if needed (“only items due in the next 7 days”).</li>
        <li><b>Attach</b> a screenshot of the tracker, a whiteboard photo, the FRAGORD, or the Excel file itself. Excel files show their table names and column headers.</li></ul></div></div>`;
  }
  app().innerHTML = `<div class="page"><h1>New flow</h1><p class="lead">Pick how you want to describe it. All three end in the same place: a designer preview with every field called out, plus a step-by-step Guided Build.</p>
    <div class="seg" style="margin-bottom:16px">${tabs.map(([t, l]) => `<button data-newtab="${t}" class="${S.newTab === t ? 'on' : ''}">${l}</button>`).join('')}</div>${body}</div>`;
  if (S.newTab === 'plain') drawAtt();
}
/* ---------- attachments for the plain-English draft (memory only, never saved) ---------- */
const ATTS = { wizard: [], errors: [] }; let attSeen = [];
const onErrors = () => location.hash.startsWith('#/errors');
const atts = () => ATTS[onErrors() ? 'errors' : 'wizard'];
const ATT_ICON = { image: '🖼️', docx: '📄', xlsx: '📊', pptx: '📽️', pdf: '📕', text: '📝' };
function attachPanel() {
  const imgs = atts().filter(a => a.kind === 'image').length;
  const err = onErrors();
  return `<div class="drop att" id="attdrop"><div>📎 <b>${err ? 'Add documents' : 'Add pictures or documents'}</b>: drop here${err ? '' : ', paste (Ctrl+V)'}, or <label class="btn sm"><input type="file" id="attfile" multiple hidden
      accept="${err ? '' : 'image/*,'}.pdf,.docx,.xlsx,.xlsm,.pptx,.txt,.log,.json,.csv,.tsv,.md">choose files</label>
    <br><span class="small muted">${err ? 'Error text saved to a file, flow code (Peek code / Code view saved as .json or .txt), run history CSV, PDF, Word, Excel, PowerPoint.' : 'Photos, screenshots, PDF, Word, Excel, PowerPoint, CSV, text.'} Read in this browser tab and never saved.</span></div></div>
  <div id="attlist">${atts().map((a, i) => `<div class="att-item"><div class="att-h"><span>${ATT_ICON[a.kind] || '📎'} <b>${esc(a.name)}</b></span>
      ${a.kind === 'image' && a.src ? `<button class="btn sm" data-act="attundo" data-i="${i}">↶ Undo box</button>` : ''}<button class="btn sm" data-act="attrm" data-i="${i}">✕ Remove</button></div>
    ${a.note ? `<div class="note${a.bad ? ' bad' : ''}">${esc(a.note)}</div>` : ''}
    ${a.kind === 'image' && a.src ? `<div class="att-img" data-i="${i}"></div><div class="small muted">Drag boxes over names, DoD IDs, emails and anything sensitive. ${S.aiMode === 'A' ? '<b>Switch to Mode B to have this picture read.</b>' : ''}</div>`
      : a.text !== undefined && !a.bad ? `<textarea class="ta att-txt" data-atttxt="${i}" rows="5">${esc(a.text)}</textarea><div class="small muted">This is all that will be used. Delete anything sensitive or off-topic.</div>` : ''}</div>`).join('')}
  ${S.aiMode === 'B' && atts().length && !onErrors() ? `<label class="small" style="display:block;margin-top:8px"><input type="checkbox" id="attc1"> I removed or blacked out all names, DoD IDs, emails, and unit data${imgs ? ' (black boxes on pictures)' : ''}.</label>
    <label class="small" style="display:block"><input type="checkbox" id="attc2"> None of this is CUI.</label>` : ''}
  ${err ? '' : `<div id="attfound">${foundHTML()}</div>`}</div>`;
}
/* ---------- Pre-fill from attachments (links, document names, headers, keys) ---------- */
const found = () => scanAttachments(ATTS.wizard);
function foundHTML() {
  const f = found(); if (!foundAnything(f)) return '';
  const row = (label, arr, note = '') => arr.length ? `<div class="small"><b>${label}:</b> ${arr.map(x => `<span class="tag">${esc(x)}</span>`).join(' ')}${note ? ` <span class="muted">${note}</span>` : ''}</div>` : '';
  return `<div class="note info found-box"><b>🔎 Found in your attachments</b> <span class="small muted">(read in this tab only; fields offer these as suggestions)</span>
    ${row('SharePoint sites', f.sites)}${row('Lists', f.lists, 'from the link, so check it matches the list’s display name')}${row('Libraries', f.libs)}${row('Folders', f.folders)}
    ${row('File paths', f.files)}${row('Documents', f.docs)}
    ${f.tables.map(t => row(`Columns in ${esc(t.from)}${t.xlName ? ` (table ${esc(t.xlName)})` : ''}`, t.headers)).join('')}
    ${row('Key columns', f.keys, 'good for matching records')}
    ${f.ssnSkipped ? '<div class="small">🔒 An SSN column was found and is never offered.</div>' : ''}
    ${f.onedrive ? '<div class="small muted">A personal OneDrive link was skipped. Flows should read from a SharePoint site, not someone’s OneDrive.</div>' : ''}</div>`;
}
let SG = 0;
function sgList(def) {
  if (!ATTS.wizard.length || def.type === 'select') return '';
  const sg = suggest(found(), def.fid || def.id, def.label);
  return sg.length ? sg.slice(0, 25) : '';
}
function drawAtt() {
  document.querySelectorAll('.att-img').forEach(el => {
    const a = atts()[+el.dataset.i]; if (!a) return;
    let cv = el.querySelector('canvas');
    if (!cv) {
      cv = document.createElement('canvas'); cv.width = a.src.width; cv.height = a.src.height; el.appendChild(cv);
      let start = null;
      const pt = e => { const b = cv.getBoundingClientRect(); const t = e.touches ? e.touches[0] || e.changedTouches[0] : e; return { x: (t.clientX - b.left) * cv.width / b.width, y: (t.clientY - b.top) * cv.height / b.height }; };
      const down = e => { e.preventDefault(); start = pt(e); };
      const move = e => { if (!start) return; e.preventDefault(); const p = pt(e); paint(cv, a); const c = cv.getContext('2d'); c.strokeStyle = '#ffd400'; c.lineWidth = 3; c.strokeRect(start.x, start.y, p.x - start.x, p.y - start.y); };
      const up = e => { if (!start) return; const p = pt(e); const r = { x: Math.min(start.x, p.x), y: Math.min(start.y, p.y), w: Math.abs(p.x - start.x), h: Math.abs(p.y - start.y) }; start = null; if (r.w > 4 && r.h > 4) a.rects.push(r); paint(cv, a); };
      cv.onmousedown = down; cv.onmousemove = move; cv.onmouseup = up; cv.onmouseleave = up;
      cv.addEventListener('touchstart', down, { passive: false }); cv.addEventListener('touchmove', move, { passive: false }); cv.addEventListener('touchend', up);
    }
    paint(cv, a);
  });
}
function paint(cv, a) { const c = cv.getContext('2d'); c.drawImage(a.src, 0, 0); c.fillStyle = '#000'; a.rects.forEach(r => c.fillRect(r.x, r.y, r.w, r.h)); }
function burned(a) { const c = document.createElement('canvas'); c.width = a.src.width; c.height = a.src.height; paint(c, a); return c.toDataURL('image/jpeg', 0.85); }
async function addFiles(files) {
  for (const f of files) {
    if (atts().length >= 8) { toast('8 attachments max'); break; }
    const kind = kindOf(f), a = { name: f.name || 'pasted picture.png', kind, rects: [] };
    try {
      if (kind === 'image' && onErrors()) { a.bad = true; a.note = S.aiMode === 'B' ? 'Pictures go in the screenshot box above, so you can black out sensitive parts.' : 'Switch to Mode B (AI) to send a redacted screenshot.'; }
      else if (kind === 'image') a.src = await loadImage(f);
      else if (kind === 'heic') { a.bad = true; a.note = 'iPhone HEIC photos cannot be opened in the browser. On the phone: Settings → Camera → Formats → Most Compatible, or screenshot the photo.'; }
      else if (kind === 'legacy') { a.bad = true; a.note = 'Old .doc/.xls/.ppt format. Open it and Save As .docx/.xlsx/.pptx, or save as PDF.'; }
      else if (kind === 'other') { a.bad = true; a.note = 'This file type cannot be read. Use a picture, PDF, Word, Excel, PowerPoint, CSV or text file.'; }
      else { const r = await extractText(f, kind, undefined, { headersOnly: !onErrors() }); a.text = r.text; a.note = r.note; if (!r.text) a.bad = true;
        if (!onErrors() && (kind === 'xlsx' || /\.(csv|tsv)$/i.test(f.name || ''))) a.note = [a.note, 'Column headers only: data rows and SSN columns are never read in.'].filter(Boolean).join(' ');
        if (!onErrors() && (/^(xlsx|docx|pptx)$/.test(kind) || /\.(csv|tsv)$/i.test(f.name || ''))) { try { a.tables = (await otkHeaders(f)).map(t => ({ name: t.name, xlName: t.xlName, headers: t.headers })); } catch { a.tables = []; } } }
    } catch (e) { a.bad = true; a.note = 'Could not read this file: ' + e.message; }
    atts().push(a);
  }
  renderAtt();
}
function renderAtt() {
  const host = $('#attlist'); if (!host) return;
  const tmp = document.createElement('div'); tmp.innerHTML = attachPanel();
  host.replaceWith(tmp.querySelector('#attlist')); drawAtt();
  if (onErrors()) errAttChanged();
}
const attDocsText = () => atts().filter(a => a.text && !a.bad).map(a => `--- From ${a.name} ---\n${a.text}`).join('\n\n');

const aiSeg = () => `<button data-ai="A" class="${S.aiMode === 'A' ? 'on' : ''}">A · Offline</button><button data-ai="B" class="${S.aiMode === 'B' ? 'on' : ''}">B · AI</button>`;

/* ---------- Preview (wizard form + designer + legend) ---------- */
function wizardSteps(r) { return r.srcFields ? ['Basics', r.rows.step, 'Review & export'] : ['Your values', 'Review & export']; }

function renderPreview(r, head) {
  const steps = wizardSteps(r);
  if (S.wzStep >= steps.length) S.wzStep = 0;
  const miss = missingCount(r);
  app().innerHTML = `${head}<div id="host" style="position:relative">
    <div class="wz"><aside class="wz-side">
      <ol class="steps">${steps.map((t, i) => `<li data-wz="${i}" class="${i < S.wzStep ? 'done' : i === S.wzStep ? 'cur' : ''}"><span class="n">${i < S.wzStep ? '✓' : i + 1}</span>${t}</li>`).join('')}</ol>
      <div id="wzform">${renderWizardForm(r, steps[S.wzStep])}</div>
      <div class="key"><div><i style="background:var(--r-bg);border-color:var(--r-bd)"></i>Required, still empty</div><div><i style="background:var(--g-bg);border-color:var(--g-bd)"></i>You filled it in ✓</div>
        <div><i style="background:var(--s-bg);border-color:var(--s-bd)"></i>Tool filled this</div><div><i style="background:var(--badge);border-color:#000;border-radius:50%"></i>Field you change in Power Automate</div></div>
      <p class="small muted" id="misscount">${miss ? `🔴 ${miss} required value${miss > 1 ? 's' : ''} still empty` : '✅ All required values filled'}</p>
    </aside><div id="designer"></div></div>
    <div class="legend"><h3>Field callouts: everything you change in Power Automate
      <span class="acts"><button class="btn sm" data-act="sheet">⬇ Download build sheet</button><button class="btn sm" data-act="print">🖨 Print</button></span></h3><div id="legend"></div></div>
    ${RECIPES.includes(r) ? '<div class="legend clip-card" id="clipcard"></div>' : ''}</div>`;
  refreshPreview(r);
}

// Wide flows scroll sideways: start with the main column centered
function centerCanvas() { document.querySelectorAll('.canvas').forEach(cv => { cv.scrollLeft = (cv.scrollWidth - cv.clientWidth) / 2; }); }

function refreshPreview(r) {
  const inp = effInputs(r);
  const flowName = resolve(r.flowName || r.name, inp).text;
  const prevX = $('#designer .canvas')?.scrollLeft;
  $('#designer').innerHTML = renderDesigner(r, inp, { show: ['all'], sel: S.sel, panel: S.tab, depsOn: S.deps, flowName });
  $('#legend').innerHTML = renderLegend(r, inp);
  renderClip(r, inp);
  const cv = $('#designer .canvas'); if (cv) { if (prevX == null) requestAnimationFrame(centerCanvas); else cv.scrollLeft = prevX; }
  const miss = missingCount(r);
  const mc = $('#misscount'); if (mc) mc.innerHTML = miss ? `🔴 ${miss} required value${miss > 1 ? 's' : ''} still empty` : '✅ All required values filled';
  if (S.deps && r.deps.length) requestAnimationFrame(() => drawDeps($('#host'), r.deps));
  else $('#host')?.querySelectorAll('svg.deps').forEach(x => x.remove());
}

/* ---------- Copy actions (experimental) ---------- */
let CLIP = [], PKG = null;
// "Upgrade my export": IDs read from the user's own exported flow. Kept in this tab only (never saved).
let UPG = null;
const pkgOpts = () => (UPG && UPG.pick && UPG.rid === S.recipeId ? { real: UPG.pick } : {});
const upgPick = () => { if (!UPG) return; const x = UPG.excel[UPG.xi], c = UPG.calendars[UPG.ci], o = UPG.onenote[0];
  UPG.pick = { ...(x ? { excel: { source: x.source, drive: x.drive, file: x.file, table: x.table } } : {}), ...(c ? { calendar: c.id } : {}), ...(o ? { notebookKey: o.notebookKey, sectionId: o.sectionId } : {}) }; };
const short = v => { const t = String(v); return t.length > 22 ? `${t.slice(0, 10)}…${t.slice(-8)}` : t; };
function tplHTML() {
  return `<div class="small" style="margin:6px 0"><b>No workbook yet?</b> Download a blank one with the table, columns, drop-downs, pop-up checks, red/amber/grey/green colour rules and date formulas already in place (two made-up example rows).
    <div class="fld" style="margin:4px 0"><label>Outlook_Category choices (comma-separated)</label><input id="tplcats" value="${esc(DEFAULT_CATS.join(', '))}"></div>
    <button class="btn sm" data-act="wbtpl">⬇ Workbook template (.xlsx)</button></div>`;
}
function upgHTML() {
  const pick = (id, list, cur, lab) => list.length > 1 ? `<select id="${id}">${list.map((x, i) => `<option value="${i}" ${i === cur ? 'selected' : ''}>${esc(lab(x))}</option>`).join('')}</select>` : esc(list[0] ? lab(list[0]) : '');
  return `<details class="clip-how" ${UPG ? 'open' : ''} id="upg"><summary><b>🔁 Upgrade my export</b> <span class="small muted">(keep your real workbook and calendar, nothing to re-pick)</span></summary>
    <p class="small">Already have this flow, or an older version of it? In Power Automate: your flow → <b>… → Export → Package (.zip)</b>, then drop that .zip here. The download above then reuses the Excel file and calendar your flow already points at, so those cards import ready to go. Read in this tab only; nothing is uploaded or saved.</p>
    <label class="btn sm"><input type="file" id="upgfile" accept=".zip" hidden>📎 Choose exported .zip</label>
    ${UPG && UPG.rid !== S.recipeId && !UPG.err ? `<div class="small muted">Your export was read for another recipe. Choose it again to use it here.</div>` : ''}
    ${UPG && UPG.err ? `<div class="note bad">${esc(UPG.err)} <button class="btn sm" data-act="upgclear">✕ Clear</button></div>` : ''}
    ${UPG && !UPG.err && UPG.rid === S.recipeId ? `<div class="note info small">✅ Read <b>${esc(UPG.name || 'your flow')}</b>:<ul class="clip-notes">
      <li>Excel workbook: ${UPG.excel.length ? `${pick('upgxl', UPG.excel, UPG.xi, x => `table ${short(x.table)} in file ${short(x.file)} (from “${x.card}”)`)}` : 'none found (Excel cards stay placeholders)'}</li>
      <li>Calendar: ${UPG.calendars.length ? `<select id="upgcal">${UPG.calendars.map((x, i) => `<option value="${i}" ${i === UPG.ci ? 'selected' : ''}>${esc(`${short(x.id)} (from “${x.card}”)`)}</option>`).join('')}<option value="-1" ${UPG.ci < 0 ? 'selected' : ''}>A different calendar: I’ll pick it after import</option></select>` : 'none found (pick it after import)'}</li>
      ${UPG.onenote.length ? `<li>OneNote section: from “${esc(UPG.onenote[0].card)}”</li>` : ''}</ul>
      Download the package again. <b>Import setup → Create as new</b>, test it, then turn the old flow off. <button class="btn sm" data-act="upgclear">✕ Forget it</button></div>` : ''}</details>`;
}
function pkgHTML(r, openImp) {
  if (!PKG) return '';
  const trg = r.nodes[0], hasHours = (trg.fields || []).some(f => f.id === 'hours'), hasTz = (trg.fields || []).some(f => f.id === 'tz');
  const notes = groupNotes(PKG.notes);
  if (hasHours && !hasTz) notes.unshift('Recurrence: the hour is read as UTC. Open the trigger → Time zone → pick yours (e.g. Eastern Standard Time).');
  return `<div class="clip-b clip-pkg"><div><b>Whole flow: download a package (.zip)</b>
      <div class="small muted">${esc(r.pkgWhat || 'Trigger + Try + Catch in one file')} for <b>My flows → Import → Import Package (Legacy)</b>. Uses ${esc(PKG.connectors.join(', '))}.</div>
      ${PKG.missing.length ? `<div class="small" style="color:#d92d2d">🔴 Fill in first: ${esc(PKG.missing.join(', '))}</div>` : ''}
      ${notes.length ? `<div class="small"><b>After you import:</b><ul class="clip-notes">${notes.map(n => `<li>${esc(n)}</li>`).join('')}</ul></div>` : ''}</div>
    <div class="clip-act"><button class="btn sm pri" data-pkg="1" ${PKG.missing.length ? 'disabled' : ''}>⬇️ Download flow package</button></div></div>
    <details class="clip-how clip-imp" ${openImp ? 'open' : ''}><summary><b>How to import (3 minutes)</b></summary><ol class="small">
      <li>Power Automate → <b>My flows</b> → <b>Import</b> → <b>Import Package (Legacy)</b> → <b>Upload</b> → pick the .zip.</li>
      <li>Under <b>Package content</b>, click the flow's <b>Import setup</b>: <b>Create as new</b> (recommended for a first try) or <b>Update</b> to overwrite a flow you already have. Save.</li>
      <li>Under <b>Related resources</b>, click each connection (SharePoint, Outlook…) → <b>Select during import</b> → pick your connection → <b>Save</b>.</li>
      <li><b>Import</b> → <b>Open flow</b>. Do the “After you import” fixes above, then <b>Save</b> → <b>Flow checker</b> → <b>Test</b>.</li>
      <li>Try it on a <b>copy</b> first, not a live flow. “Update” replaces the whole flow.</li>
      <li>Import blocked or errors? Use the Copy buttons below instead (or paste the error into Error Help). Nothing is lost.</li>
    </ol></details>`;
}
function renderClip(r, inp) {
  const host = $('#clipcard'); if (!host) return;
  CLIP = clipBlocks(r, inp);
  PKG = flowPackage(r, inp, undefined, pkgOpts());
  const open = host.querySelector('details.clip-how:not(.clip-imp)')?.open, openImp = host.querySelector('details.clip-imp')?.open;
  const blocks = CLIP.map(b => `<div class="clip-b"><div><b>${esc(b.title)}</b><div class="small muted">${esc(b.what)}</div>
      ${b.missing.length ? `<div class="small" style="color:#d92d2d">🔴 Fill in first: ${esc(b.missing.join(', '))}</div>` : ''}
      ${b.notes && b.notes.length ? `<div class="small"><b>After you paste:</b><ul class="clip-notes">${groupNotes(b.notes).map(n => `<li>${esc(n)}</li>`).join('')}</ul></div>` : ''}</div>
    <div class="clip-act"><button class="btn sm pri" data-clip="${b.id}" ${b.missing.length ? 'disabled' : ''}>📋 Copy ${esc(b.id === 'try' ? 'Try box' : 'Catch box')}</button>
      <details><summary class="small">Show the code</summary><textarea readonly class="clip-ta">${esc(b.json)}</textarea></details></div></div>`).join('');
  host.innerHTML = `<h3>📋 Copy actions &amp; flow package <span class="tag">experimental</span></h3>
    <p class="small muted">Skip the typing: download the whole flow as a package to import, or copy a box of actions and paste it into the <b>new</b> Power Automate designer. Built in this tab from your Inputs. Nothing is sent anywhere.
</p>
    ${pkgHTML(r, openImp)}
    ${blocks}
    <details class="clip-how" ${open ? 'open' : ''}><summary><b>How to paste (2 minutes)</b></summary><ol class="small">
      <li>Create the flow and set up the trigger by hand (Guided Build chapter “Create the flow”). Save.</li>
      <li>Click <b>Copy Try box</b>. In the designer, click the <b>+</b> under the trigger → <b>Paste an action</b>. If the browser asks to read the clipboard, choose <b>Allow</b>.</li>
      <li>Click <b>Copy Catch box</b>. Click the <b>+</b> <b>below</b> your Try box (outside it) → <b>Paste an action</b>.</li>
      <li>Catch → <b>Settings</b> → <b>Run after</b>: check Try is set to <b>has failed</b> and <b>has timed out</b> only.</li>
      <li>Open each SharePoint and Outlook card. If it shows a red ! or “Invalid connection”, pick your connection (or sign in).</li>
      <li><b>Save</b> → <b>Flow checker</b> → <b>Test</b>. Compare with the Preview above.</li>
      <li>No “Paste an action” option? You may be on the classic designer, or your browser blocked the clipboard. Turn on the new designer (top-right toggle), or build it with the Guided Build. Nothing is lost.</li>
    </ol><p class="small muted">Card names in the pasted box match the Guided Build, minus question marks (e.g. “Already in list”). If a paste fails, paste the error into Error Help.</p></details>`;
}

function inputHTML(def, val, attrs) {
  const cls = inputClass(def, val);
  const v = val ?? '';
  if (def.type === 'select') {
    const cur = v || def.def;
    return `<select class="${cls}" ${attrs}>${def.options.map(([k, l]) => `<option value="${k}" ${k === cur ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select>`;
  }
  const sg = sgList(def), lid = sg ? `sg${++SG}` : '';
  return `<input class="${cls}" ${attrs} value="${esc(v)}" placeholder="${esc(def.def ?? def.ph ?? '')}"${lid ? ` list="${lid}" title="Suggestions from your attachments: click and pick, or type"` : ''}>${lid ? `<datalist id="${lid}">${sg.map(x => `<option value="${esc(x)}">`).join('')}</datalist>` : ''}`;
}

function renderWizardForm(r, step) {
  const d = rdata(r);
  const next = `<div style="display:flex;gap:8px;margin-top:12px">${S.wzStep ? '<button class="btn" data-wznav="-1">Back</button>' : ''}${S.wzStep < wizardSteps(r).length - 1 ? '<button class="btn pri" data-wznav="1">Next →</button>' : ''}</div>`;
  if (step === 'Basics' || step === 'Your values') {
    return `<div class="card">${(r.inputs || []).map(i => `<div class="fld"><label>${esc(i.label)}${i.req ? ' <span class="rq">*</span>' : ''}</label>
      ${inputHTML(i, d.inputs[i.id], `data-inp="${i.id}" data-in="${i.id}"`)}${i.help ? `<div class="help">${esc(i.help)}</div>` : ''}</div>`).join('') || '<p class="small muted">Nothing to fill in. Everything is set on the cards.</p>'}${next}</div>`;
  }
  if (r.srcFields && step === r.rows.step) {
    return `${d.sources.map((s, si) => `<div class="src"><h4>${r.rows.item} ${si + 1}${s.name ? ' · ' + esc(s.name) : ''}${d.sources.length > 1 ? `<button class="x" data-rmsrc="${si}">✕ remove</button>` : ''}</h4>
      ${r.srcFields.map(f => {
        const warn = f.warn && f.warn[s[f.id] || f.def];
        return `<div class="fld"><label>${esc(f.label)}${f.req ? ' <span class="rq">*</span>' : ''}</label>${inputHTML(f, s[f.id], `data-src="${si}" data-sf="${f.id}"`)}
        ${f.help ? `<div class="help">${esc(f.help)}</div>` : ''}${warn ? `<div class="note bad">${esc(warn)}</div>` : ''}</div>`;
      }).join('')}</div>`).join('')}
      <button class="btn" data-act="addsrc">${r.rows.add}</button>${next}`;
  }
  // Review & export
  const miss = missingCount(r), inp = effInputs(r);
  let h = `<div class="card">${miss ? `<div class="note bad">🔴 ${miss} required value(s) still empty. Red fields on the earlier steps.</div>` : '<div class="note info">✅ Everything required is filled in.</div>'}`;
  // 1. Prep that import can't do for you (SharePoint lists, workbook)
  let prep = '';
  if (r.srcFields) prep += `<p class="small">Rows for your <b>${esc(inp[r.rows.listInput])}</b> list (paste in grid view):</p>
      <button class="btn sm" data-act="copyrows">📋 Copy rows for grid view</button>`;
  if (r.lists2) prep += `<p class="small" style="margin-top:8px">${esc(r.lists2.label)} <b>${esc(inp[r.lists2.listInput])}</b></p><div class="small mono" style="background:#f6f8f6;padding:6px;border-radius:6px">${esc(r.lists2.cols.join(', '))}</div>`;
  if (r.id === 'calsync' || r.id === 'calweek') prep += tplHTML();
  h += `<h4 class="rx-h">1 · Prep (import can’t do this part)</h4>${prep}
    <p class="small">Do Guided Build chapter 1, <b>${esc(r.chapters[0])}</b>: it sets up the lists/workbook the flow reads and writes.
    <button class="btn sm" data-act="guidedat" data-step="0">Open chapter 1 →</button></p>`;
  // 2. Import the flow (recommended) — built-in recipes only
  PKG = RECIPES.includes(r) ? flowPackage(r, inp, undefined, pkgOpts()) : null;
  const testAt = r.steps.findIndex(x => /^test/i.test(r.chapters[x.ch] || ''));
  if (PKG) {
    const tzFix = (r.nodes[0].fields || []).some(f => f.id === 'hours') && !(r.nodes[0].fields || []).some(f => f.id === 'tz');
    const fixes = [...groupNotes(PKG.notes), ...(tzFix ? ['Recurrence: set Time zone (the hour is read as UTC).'] : [])];
    h += `<h4 class="rx-h">2 · ⭐ Import the flow (recommended)</h4>
    ${PKG.missing.length ? `<div class="small" style="color:#d92d2d">🔴 Fill in first: ${esc(PKG.missing.join(', '))}</div>` : ''}
    <button class="btn pri" data-pkg="1" ${PKG.missing.length ? 'disabled' : ''}>⬇️ Download flow package (.zip)</button>${PKG.upgraded ? ' <span class="tag">uses your real IDs</span>' : ''}
    ${upgHTML()}
    <ol class="small rx-ol">
      <li><a href="https://make.powerautomate.appsplatform.us" target="_blank" rel="noopener">Power Automate (DoD)</a> → <b>My flows</b> → <b>Import</b> → <b>Import Package (Legacy)</b> → <b>Upload</b> the .zip.</li>
      <li><b>Import setup</b> → <b>Create as new</b>. Each connection under <b>Related resources</b> → <b>Select during import</b> → pick yours → <b>Save</b>.</li>
      <li><b>Import</b> → <b>Open flow</b>${fixes.length ? `, then fix:<ul class="clip-notes">${fixes.map(n => `<li>${esc(n)}</li>`).join('')}</ul>` : '.'}</li>
      <li><b>Save</b> → <b>Flow checker</b>.</li></ol>
    ${swapButtons(r)}
    ${testAt >= 0 ? `<h4 class="rx-h">3 · Test</h4><button class="btn sm rx-wrap" data-act="guidedat" data-step="${testAt}" title="${esc(r.chapters[r.steps[testAt].ch])}">Imported it → go to the Test steps</button>` : ''}
    <h4 class="rx-h">📄 One-page SOP</h4>
    <p class="small">What it does, who owns it, where its pieces live, and how to fix it, from your Inputs. Opens a print-ready page (Save as PDF). Keep it with the flow’s export.
    <button class="btn sm" data-act="sop">📄 Open the SOP</button></p>
    <h4 class="rx-h muted">Or build it by hand</h4>
    <p class="small">If import is blocked or errors: <button class="btn sm" data-act="guidedat" data-step="${r.steps.findIndex(x => /^create the flow$/i.test(r.chapters[x.ch] || ''))}">Guided Build, step by step</button> <button class="btn sm" data-act="sheet">⬇ Build sheet (text checklist)</button></p>`;
  } else {
    h += `<h4 class="rx-h">2 · Build the flow</h4><p class="small">Follow the <b>Guided Build</b> or the callout table below.</p><button class="btn sm" data-act="sheet">⬇ Download build sheet</button>`;
  }
  return h + `${next}</div>`;
}

function sourcesTSV(r) {
  const inp = effInputs(r), d = rdata(r);
  return d.sources.map(s => r.rows.tsv(s, inp).join('\t')).join('\n');
}

function buildSheet(r) {
  const inp = effInputs(r);
  const L = [`${r.name}: BUILD SHEET`, `Generated by Kurt's super cool nerd helper · ${new Date().toLocaleString()}`, `Portal: ${PORTAL}`, ''];
  if (r.srcFields) {
    L.push(`SETTINGS LIST: ${inp[r.rows.listInput]}`, r.rows.header.join(' | '), sourcesTSV(r).replace(/\t/g, ' | '), '', `${r.lists2.label} ${inp[r.lists2.listInput]}`, 'Columns: ' + r.lists2.cols.join(', '), '');
  }
  L.push('CARDS AND FIELDS');
  allNodes(r.nodes).forEach(n => {
    L.push('', `[${n.badge}] ${n.title}  (${n.conn}${n.rename ? ', rename the card to exactly this' : ''})`);
    (n.fields || []).forEach(f => L.push(`   ${f.label}: ${resolve(f.v, inp).text}`));
    (n.settings || []).forEach(f => L.push(`   SETTINGS → ${f.label}: ${f.v}`));
  });
  L.push('', 'STEP BY STEP');
  r.steps.forEach((s, i) => {
    L.push('', `${i + 1}. ${resolve(s.title, inp).text}`);
    (s.do || []).forEach(d => L.push('   - ' + d.replace(/\[\[v:(.+?)\]\]/g, (_, x) => resolve(x, inp).text).replace(/\[\[t:(.+?)\]\]/g, '$1').replace(/\*\*/g, '')));
  });
  return L.join('\n');
}

/* ---------- Guided Build ---------- */
function renderGuided(r, head) {
  const steps = r.steps, i = Math.min(S.gstep, steps.length - 1), st = steps[i];
  const inp = effInputs(r);
  const pct = Math.round((i / (steps.length - 1)) * 100);
  const chDone = c => steps.filter(s => s.ch === c).every(s => steps.indexOf(s) < i);
  const rail = r.chapters.map((c, ci) => {
    const first = steps.findIndex(s => s.ch === ci);
    return `<div class="ch ${chDone(ci) ? 'done' : st.ch === ci ? 'cur' : ''}" data-goto="${first}"><span class="n">${chDone(ci) ? '✓' : ci + 1}</span><div>${esc(c)}<small>${steps.filter(s => s.ch === ci).length} steps</small></div></div>`;
  }).join('');
  const nodesSoFar = allNodes(r.nodes).map(n => {
    const firstShow = steps.findIndex(s => s.show && (s.show.includes(n.id) || s.show.includes('all')));
    const cls = firstShow !== -1 && firstShow < i ? 'ok' : firstShow === i ? 'now' : '';
    return `<div class="gn ${cls}">${cls === 'ok' ? '✓ ' : cls === 'now' ? '▶ ' : ''}${esc(n.title)}</div>`;
  }).join('');
  const minsLeft = Math.max(1, Math.round((steps.length - i) * 0.9));
  app().innerHTML = `${head}
    <div class="prog"><b>${esc(r.name)}</b><span class="muted">Chapter ${st.ch + 1} of ${r.chapters.length} · Step ${i + 1} of ${steps.length}</span>
      <div class="bar"><i style="width:${pct}%"></i></div><span class="tag">⏱ ~${minsLeft} min left</span><span class="tag">🏅 ${r.chapters.filter((c, ci) => chDone(ci)).length} of ${r.chapters.length} chapters</span></div>
    <div class="gb"><aside class="rail"><h4>Mission</h4>${rail}<div class="sofar">Your flow so far${nodesSoFar}</div></aside>
      <div class="stage" id="stage">${renderScreen(r, st, inp)}${coachHTML(r, st, i, inp)}</div></div>`;
  requestAnimationFrame(() => { centerCanvas(); placeSpotlight(st); setTimeout(() => placeSpotlight(st), 120); });
}

// Guided Build buttons for cards the package leaves as placeholders (Excel "List rows").
function swapButtons(r) {
  if (!PKG || !PKG.swaps || !PKG.swaps.length) return '';
  return PKG.swaps.map(t => { const n = allNodes(r.nodes).find(x => x.title === t); let i = n ? r.steps.findIndex(st => st.sel === n.id) : -1;
    if (i < 0) i = r.steps.findIndex(st => (st.do || []).join(' ').includes(`[[v:${t}]]`));
    return i >= 0 ? `<button class="btn sm" data-act="guidedat" data-step="${i}">Show me how: add “${esc(t)}” (Guided Build step ${i + 1})</button>` : ''; }).join(' ');
}
// "A: fix" + "B: fix" → "A, B: fix" (same fix listed once)
function groupNotes(notes) {
  const by = new Map();
  notes.forEach(n => { const i = n.indexOf(': '); const k = i > 0 ? n.slice(i + 2).replace(/\s*\(usually “Calendar”\)/, '') : n; if (!by.has(k)) by.set(k, []); if (i > 0) by.get(k).push(n.slice(0, i)); });
  return [...by].map(([fix, who]) => (who.length ? `${who.join(', ')}: ${fix}` : fix));
}
// Guided Build, "Create the flow" chapter: offer the import shortcut instead of building by hand.
function shortcutHTML(r, st, inp) {
  if (!RECIPES.includes(r) || !/^create the flow$/i.test(r.chapters[st.ch] || '')) return '';
  PKG = flowPackage(r, inp, undefined, pkgOpts()); if (!PKG) return '';
  const testAt = r.steps.findIndex(s => /^test/i.test(r.chapters[s.ch] || ''));
  return `<details class="shortcut"><summary>⚡ <b>Shortcut: import the whole flow instead</b> <span class="small muted">(skips chapters ${st.ch + 1} to ${r.chapters.findIndex(c => /^test/i.test(c))})</span></summary>
    <ol class="small">
      <li>${PKG.missing.length ? `<span style="color:#d92d2d">🔴 Fill in first: ${esc(PKG.missing.join(', '))}</span> <button class="btn sm" data-view="preview">Open Preview to fill them</button>` : '<button class="btn sm pri" data-pkg="1">⬇️ Download flow package</button>'}</li>
      <li>Power Automate → <b>My flows</b> → <b>Import</b> → <b>Import Package (Legacy)</b> → <b>Upload</b> the .zip.</li>
      <li><b>Import setup</b> → <b>Create as new</b>. Each connection under <b>Related resources</b> → <b>Select during import</b> → pick yours.</li>
      <li><b>Import</b> → <b>Open flow</b>. Then fix:${groupNotes(PKG.notes).length ? `<ul class="clip-notes">${groupNotes(PKG.notes).map(n => `<li>${esc(n)}</li>`).join('')}</ul>` : ' nothing extra for this recipe.'}${(r.nodes[0].fields || []).some(f => f.id === 'hours') && !(r.nodes[0].fields || []).some(f => f.id === 'tz') ? ' Set the Recurrence <b>Time zone</b> (the hour is read as UTC).' : ''}</li>
      <li><b>Save</b> → <b>Flow checker</b>.</li></ol>
    ${swapButtons(r)}
    ${testAt >= 0 ? `<button class="btn sm" data-goto="${testAt}">Imported it → jump to “${esc(r.chapters[r.steps[testAt].ch])}”</button>` : ''}
    <div class="small muted" style="margin-top:4px">Import blocked or erroring? Close this and keep building step by step. Nothing is lost.</div></details>`;
}
function coachHTML(r, st, i, inp, compact = false) {
  const labels = Object.fromEntries((r.inputs || []).map(x => [x.id, x.label]));
  const F = s => fmt(s, inp, labels);
  const dos = (st.do || []).map((d, k) => `<div class="do"><span class="bdg">${k + 1}</span><div>${F(d)}</div></div>`).join('');
  const copies = (st.copies || []).map(([l, v]) => `<div class="small">${esc(l)}: <span class="type auto">${esc(v)}</span><button class="cpy" data-copy="${esc(v)}">📋</button></div>`).join('');
  const terms = [...new Set([...(st.text || '').matchAll(/\[\[t:(.+?)\]\]/g), ...(st.do || []).join(' ').matchAll(/\[\[t:(.+?)\]\]/g)].map(m => m[1].toLowerCase()))];
  const tip = terms.map(t => GLOSSARY[t] ? `<div class="tip">📖 <b>${esc(t[0].toUpperCase() + t.slice(1))}</b>: ${esc(GLOSSARY[t].d)} ${docLink(GLOSSARY[t].doc)}</div>` : '').join('');
  const body = `${shortcutHTML(r, st, inp)}${st.text ? `<div>${F(st.text)}</div>` : ''}${dos}${copies ? `<div style="margin-top:6px">${copies}</div>` : ''}${tip}
    ${st.why ? `<div class="why">💡 <b>Why?</b> ${F(st.why)}</div>` : ''}${st.check ? `<div class="chk">✅ <b>Checkpoint:</b> ${F(st.check)}</div>` : ''}
    ${st.alt ? `<details class="alt"><summary>▸ Something looks different?</summary><div style="margin-top:6px">${F(st.alt)}</div></details>` : ''}
    ${st.doc ? `<div class="small" style="margin-top:8px">📘 ${docLink(st.doc)}</div>` : ''}`;
  const last = i >= r.steps.length - 1;
  const ft = `<button class="btn" data-gnav="-1" ${i ? '' : 'disabled'}>← Back</button><button class="btn pri" data-gnav="1">${last ? 'Finish 🎉' : 'I did it ✓ Next'}</button>`;
  if (compact) return { body, ft };
  return `<div class="coach" id="coach"><div class="hd">🎯 <b>${esc(resolve(st.title, inp).text)}</b><span class="st">Step ${i + 1} / ${r.steps.length}</span></div>
    <div class="bd">${body}</div><div class="ft">${ft}<a class="btn warn" href="#/errors">Something looks different</a><span class="keys"><span class="kbd">←</span> <span class="kbd">→</span> to move</span></div></div>`;
}

function renderScreen(r, st, inp) {
  const site = inp.site || 'your site';
  if (st.screen === 'designer') return renderDesigner(r, inp, { show: st.show, sel: st.sel, panel: st.panel, search: st.search, pick: st.pick, pickConn: st.pickConn, guided: true, flowName: resolve(r.flowName || r.name, inp).text });
  if (st.screen === 'sp') {
    let body = '';
    if (st.sp === 'newlist') body = `<div style="display:flex;gap:10px"><span class="btn pri" data-sp="new">+ New</span><span class="btn">Page</span><span class="btn">Site contents</span></div>
      <div class="card" style="width:260px;margin-top:8px"><div>List</div><div class="muted small">Document library · Page · Space · App</div></div>`;
    else if (st.sp === 'cols') body = `<b>${esc(resolve(st.title, inp).text)}</b><div class="sp-cols">${st.spCols.map((c0, i) => { const c = resolve(c0, inp).text; return `<div class="sp-col"><b>${esc(c)}</b><span>${st.spTypes ? esc(st.spTypes[i] || '') : c === 'Title' ? 'exists already' : c === 'ColumnMap' ? 'Multiple lines of text' : /Seen|Suspense|Changed/.test(c) ? 'Date and time' : c === 'AssignedTo' ? 'Person (or text)' : 'Single line of text'}</span></div>`; }).join('')}<div class="sp-col" style="border-style:dashed">+ Add column</div></div>`;
    else if (st.sp === 'grid') body = `<div style="display:flex;gap:10px"><span class="btn">+ New</span><span class="btn pri" data-sp="grid">Edit in grid view</span><span class="btn">Share</span></div><div class="card" style="margin-top:12px">Title · SiteURL · Library · FilePath · TableName · ColumnMap</div>`;
    else body = `<div style="display:flex;gap:10px;align-items:center"><span class="btn">+ New</span><span class="btn">Edit in grid view</span><span class="btn pri" data-sp="view" style="margin-left:auto">All Items ▾ (views)</span></div><div class="card" style="margin-top:12px">Title · Section · AssignedTo · Suspense · Status · DocLink</div>`;
    return `<div class="fake"><div class="topbar" style="background:#036c70">SharePoint · ${esc(site)}</div><div class="body">${body}</div></div>`;
  }
  if (st.screen === 'pa-home') {
    const flows = (st.flows || [r.flowName || r.name]).map(x => resolve(x, inp).text);
    const main = st.home === 'flows'
      ? `<b>Cloud flows</b><table class="flows" style="margin-top:8px">${flows.map((f, k) => `<tr><td data-flow="${k}"><b>${esc(f)}</b></td><td class="muted small">Scheduled</td><td>✏️ Edit · ▶ Run · ⋯</td></tr>`).join('')}</table>`
      : st.home === 'tiles'
      ? `<b>Start from blank</b><div class="tiles"><div class="tile" data-tile="automated"><b>Automated cloud flow</b><span class="small muted">Triggered by an event</span></div><div class="tile" data-tile="instant"><b>Instant cloud flow</b><span class="small muted">Triggered manually</span></div><div class="tile" data-tile="scheduled"><b>Scheduled cloud flow</b><span class="small muted">You choose when</span></div></div>`
      : `<b style="font-size:18px">Good morning</b><p class="muted">make.powerautomate.appsplatform.us</p>`;
    return `<div class="fake"><div class="topbar" style="background:var(--pa)">▦ Power Automate</div><div class="pa-home"><div class="lnav"><div>Home</div><div class="${st.home && st.home !== 'flows' ? 'on' : ''}" data-home="create">+ Create</div><div>Templates</div><div class="${st.home === 'flows' ? 'on' : ''}" data-home="flows">My flows</div><div>Connectors</div></div><div class="body">${main}</div></div></div>`;
  }
  if (st.screen === 'xl') {   // the master workbook: flow-owned columns
    const x = st.xl || {}, rows = x.rows || [];
    const head = (x.cols || []).map(c => `<th>${esc(resolve(c, inp).text)}</th>`).join('');
    const body = rows.map(rw => `<tr>${rw.map((v, k) => `<td class="${(x.cls || [])[k] || ''}"${k === x.mark ? ' data-xl="mark"' : ''}>${esc(v)}</td>`).join('')}</tr>`).join('');
    return `<div class="fake"><div class="topbar" style="background:#107c41">Excel · ${esc((inp.file || 'master training workbook').split('/').pop())}</div><div class="body">
      <div class="small muted">Sheet: MasterEvents · table ${esc(inp.table || 'MasterEventsTable')}</div><table class="xlgrid" data-xl="grid">${'<tr>' + head + '</tr>'}${body}</table></div></div>`;
  }
  if (st.screen === 'ol') {   // Outlook day view: before / after
    const hours = ['7 AM', '8 AM', '9 AM'];
    const ev = (st.ol || []).map(e => ({ ...e, slot: e.slot }));
    return `<div class="fake"><div class="topbar" style="background:#0f6cbd">Outlook · Calendar · ${esc(resolve(st.olCal || '{{calName}}', inp).text)}</div><div class="body"><b>${esc(st.olDay || 'Saturday')}</b>
      <div class="olday" data-ol="day">${hours.map((h, k) => `<div class="h">${h}</div><div class="s">${ev.filter(e => e.slot === k).map(e => `<div class="ev ${e.bad ? 'bad' : ''}"${e.bad ? '' : ' data-ol="ok"'}>${esc(e.t)}</div>`).join('')}</div>`).join('')}</div></div></div>`;
  }
  if (st.screen === 'dlg') {
    return `<div class="fake"><div class="topbar" style="background:var(--pa)">▦ Power Automate</div><div class="body" style="background:rgba(0,0,0,.25)"><div class="dlg" data-dlg="form"><b style="font-size:16px">Build a cloud flow</b>
      <div class="f"><label>Flow name</label><div class="v2">${esc(r.flowName || r.name)}</div></div><div class="f"><label>Starting / Repeat every</label><div class="v2">${esc(resolve(st.repeat || '1 · Day', inp).text)}</div></div>
      <div style="text-align:right"><span class="btn">Skip</span> <span class="btn pri">Create</span></div></div></div></div>`;
  }
  return `<div class="fake"><div class="topbar" style="background:var(--pa)">▦ Power Automate · Run history</div><div class="body runs"><table><tr><th>Start</th><th>Duration</th><th>Status</th></tr>
    <tr class="ok"><td>Just now</td><td>00:00:41</td><td style="color:#107c10;font-weight:600">✔ Succeeded</td></tr><tr><td>—</td><td></td><td></td></tr></table></div></div>`;
}

function placeSpotlight(st) {
  const stage = $('#stage'); if (!stage) return;
  stage.querySelectorAll('.ring,.spot').forEach(x => x.remove());
  const coach = $('#coach');
  const tgt = st.target && stage.querySelector(st.target);
  const sr = stage.getBoundingClientRect();
  if (!tgt) { coach.style.left = '50%'; coach.style.top = '40px'; coach.style.transform = 'translateX(-50%)'; return; }
  // Container headers (loops/conditions) span the whole box: aim at the icon + title only
  const isHd = tgt.classList.contains('hd');
  (isHd ? tgt.firstElementChild : tgt).scrollIntoView({ block: 'nearest', inline: isHd ? 'center' : 'nearest' });
  const tr = tgt.getBoundingClientRect(), pad = 8;
  const box = { l: tr.left - sr.left - pad, t: tr.top - sr.top - pad, w: (isHd ? Math.min(tr.width, 320) : tr.width) + pad * 2, h: tr.height + pad * 2 };
  const cv = tgt.closest('.canvas');
  if (cv) { // keep the highlight inside the visible canvas
    const cr = cv.getBoundingClientRect(), cl = cr.left - sr.left, crr = cr.right - sr.left;
    if (box.l < cl) { box.w -= cl - box.l; box.l = cl; }
    if (box.l + box.w > crr) box.w = Math.max(40, crr - box.l);
  }
  const sx = stage.scrollLeft, sy = stage.scrollTop; // stage scrolls (overflow hidden): positions are in content coords
  const spot = document.createElement('div'); spot.className = 'spot';
  Object.assign(spot.style, { position: 'absolute', left: box.l + sx + 'px', top: box.t + sy + 'px', width: box.w + 'px', height: box.h + 'px', borderRadius: '10px', boxShadow: '0 0 0 4000px rgba(10,20,12,.55)', zIndex: 20, pointerEvents: 'none' });
  const ring = document.createElement('div'); ring.className = 'ring';
  Object.assign(ring.style, { left: box.l + sx + 'px', top: box.t + sy + 'px', width: box.w + 'px', height: box.h + 'px' });
  stage.append(spot, ring);
  const cw = coach.offsetWidth, ch = coach.offsetHeight, W = stage.clientWidth, H = stage.clientHeight;
  let left = box.l + box.w / 2 > W / 2 ? box.l - cw - 24 : box.l + box.w + 24;
  if (left < 10 || left + cw > W - 10) left = Math.min(Math.max(10, box.l), W - cw - 10);
  let top = Math.min(Math.max(10, box.t - 30), H - ch - 10);
  if (left + cw > box.l && left < box.l + box.w && top < box.t + box.h && top + ch > box.t) top = box.t + box.h + 16 > H - ch ? Math.max(10, box.t - ch - 16) : box.t + box.h + 16;
  Object.assign(coach.style, { left: left + sx + 'px', top: Math.max(10, top) + sy + 'px' });
}

/* ---------- Compact dock ---------- */
function renderCompact(r, head) {
  const i = Math.min(S.gstep, r.steps.length - 1), st = r.steps[i], inp = effInputs(r);
  const { body, ft } = coachHTML(r, st, i, inp, true);
  app().innerHTML = `${head}<div class="dock"><div class="top">🤓 Guided Build · ${esc(r.name)}<span style="margin-left:auto">${i + 1} / ${r.steps.length}</span></div>
    <div class="pb"><i style="width:${Math.round((i / (r.steps.length - 1)) * 100)}%"></i></div>
    <div class="c"><div class="small muted">Chapter ${st.ch + 1}: ${esc(r.chapters[st.ch])}</div><h3 style="margin:4px 0 8px">${esc(resolve(st.title, inp).text)}</h3>${body}
    <p class="small muted" style="margin-top:14px">Tip: snap this window to one half of the screen (Win + ←) and Power Automate to the other (Win + →).</p></div>
    <div class="ft">${ft}</div></div>`;
}

/* ================= ERROR HELP ================= */
let redactRects = [], redactImg = null;
function pageErrors() {
  app().innerHTML = `<div class="page"><h1>Error Help</h1><p class="lead">Paste an error message or attach a document (Mode A, works offline), or switch to Mode B to have AI read a <b>redacted</b> screenshot and your documents.</p>
    <div class="seg" style="margin-bottom:14px">${aiSeg()}</div>
    ${S.aiMode === 'A' ? `<div class="grid2"><div><textarea class="ta st-user" id="errtxt" placeholder="Paste the error text from the failed run here…"></textarea>
      <p class="small muted">Tip: in a failed run, click the red ✖ card → copy the message from <b>Outputs / body / error</b>.</p>
      ${attachPanel()}</div><div id="errout"><div class="card small muted">Matches appear here as you type or attach.</div>
      <div class="card" style="margin-top:12px"><b>Browse all ${ERRORS.length} known problems</b><ul class="small">${ERRORS.map(e => `<li><a href="#" data-err="${e.id}">${esc(e.title)}</a></li>`).join('')}</ul></div></div></div>`
    : `<div class="grid2"><div>
      <div class="drop" id="drop"><div>📷 <b>Paste a screenshot</b> (Ctrl+V) or <label class="btn sm"><input type="file" accept="image/*" id="imgfile" hidden>choose a file</label><br><span class="small">Then drag boxes over anything sensitive.</span></div></div>
      <div style="display:flex;gap:8px;margin:10px 0"><button class="btn sm" data-act="undo">↶ Undo box</button><button class="btn sm" data-act="clearimg">Clear</button></div>
      <textarea class="ta" id="aiq" style="min-height:70px" placeholder="(optional) What were you trying to do? Do not include names, IDs, or CUI."></textarea>
      ${attachPanel()}
      <label class="small" style="display:block;margin-top:8px"><input type="checkbox" id="c1"> I blacked out or deleted all names, DoD IDs, emails, SharePoint URLs, and unit data (screenshot and document text).</label>
      <label class="small" style="display:block"><input type="checkbox" id="c2"> Nothing I'm sending is CUI.</label>
      <button class="btn pri" id="sendai" style="margin-top:10px" disabled>Send to AI</button>
      <p class="small muted">Send a screenshot, documents, or both. Redaction is burned into the pixels in your browser before upload, and only the document text shown in the boxes is sent. The originals never leave this page.</p></div>
      <div><div class="note info">AI answers can be wrong. Every fix should point back to a Microsoft Learn page. Check before you change a production flow.</div><div id="aiout"></div></div></div>`}</div>`;
  if (S.aiMode === 'B') initRedactor(); else if (atts().length) { drawAtt(); errAttChanged(); }
}

function showErrMatches(list) {
  const out = $('#errout'); if (!out) return;
  out.innerHTML = list.length ? list.map(({ e }) => `<div class="match"><div class="h">${esc(e.title)}</div><div class="small">${esc(e.cause)}</div>
    <ol>${e.fix.map(f => `<li>${esc(f)}</li>`).join('')}</ol>${e.guide ? `<p><a class="btn sm pri" href="#/wizard?guide=${e.guide}">🛠 Walk me through it (Guided Build)</a></p>` : ''}<div class="small">📘 ${e.docs.map(docLink).join(' · ')}</div></div>`).join('')
    : `<div class="card small">No match in the offline library. Try Mode B with a redacted screenshot, or search <a href="https://learn.microsoft.com/search/?terms=power%20automate" target="_blank" rel="noopener">Microsoft Learn ↗</a>.</div>`;
}

function initRedactor() {
  const drop = $('#drop');
  const load = file => { const img = new Image(); img.onload = () => { redactImg = img; redactRects = []; drawRedact(); errAttChanged(); }; img.src = URL.createObjectURL(file); };
  $('#imgfile').onchange = e => e.target.files[0] && load(e.target.files[0]);
  document.onpaste = e => { if (location.hash !== '#/errors' || S.aiMode !== 'B') return; const it = [...e.clipboardData.items].find(x => x.type.startsWith('image/')); if (it) load(it.getAsFile()); };
  $('#c1').onchange = errAttChanged; $('#c2').onchange = errAttChanged;
  $('#sendai').onclick = sendAI;
  if (redactImg) drawRedact();
  drop.dataset.ready = '1'; errAttChanged();
}
function drawRedact() {
  const drop = $('#drop'); if (!drop || !redactImg) return;
  const maxW = 1280, sc = Math.min(1, maxW / redactImg.width);
  let cv = drop.querySelector('canvas');
  if (!cv) {
    drop.innerHTML = ''; cv = document.createElement('canvas'); drop.appendChild(cv);
    let start = null;
    const pt = e => { const b = cv.getBoundingClientRect(); return { x: (e.clientX - b.left) * cv.width / b.width, y: (e.clientY - b.top) * cv.height / b.height }; };
    cv.onmousedown = e => { start = pt(e); };
    cv.onmousemove = e => { if (!start) return; const p = pt(e); drawRedact(); const c = cv.getContext('2d'); c.strokeStyle = '#ffd400'; c.lineWidth = 3; c.strokeRect(start.x, start.y, p.x - start.x, p.y - start.y); };
    cv.onmouseup = e => { if (!start) return; const p = pt(e); const r = { x: Math.min(start.x, p.x), y: Math.min(start.y, p.y), w: Math.abs(p.x - start.x), h: Math.abs(p.y - start.y) }; start = null; if (r.w > 4 && r.h > 4) redactRects.push(r); drawRedact(); };
  }
  cv.width = Math.round(redactImg.width * sc); cv.height = Math.round(redactImg.height * sc);
  const c = cv.getContext('2d'); c.drawImage(redactImg, 0, 0, cv.width, cv.height);
  c.fillStyle = '#000'; redactRects.forEach(r => c.fillRect(r.x, r.y, r.w, r.h));
}
// Error Help: re-match (Mode A) or re-check the send button (Mode B) when text or attachments change.
function errAttChanged() {
  const docs = attDocsText();
  if (S.aiMode === 'A') { const t = $('#errtxt'); return showErrMatches(matchErrors([t ? t.value : '', docs].join('\n'))); }
  const b = $('#sendai'); if (b) b.disabled = !((redactImg || docs) && $('#c1').checked && $('#c2').checked);
}
async function sendAI() {
  const cv = $('#drop canvas'); const out = $('#aiout');
  out.innerHTML = '<div class="ai-out">Thinking…</div>';
  if (cv) drawRedact();
  const docs = attDocsText();
  const payload = cv ? { mode: 'image', image: cv.toDataURL('image/jpeg', 0.85), text: $('#aiq').value, docs } : { mode: 'error', text: $('#aiq').value, docs };
  try {
    const res = await fetch('/api/ai', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(payload) });
    const j = await res.json();
    out.innerHTML = `<div class="ai-out">${esc(j.answer || j.error || 'No answer.')}</div>`;
  } catch (e) { out.innerHTML = `<div class="note bad">AI is not reachable (${esc(e.message)}). Is the Workers AI binding set up? See README. Mode A still works offline.</div>`; }
}

/* ================= OFFICE TOOLKIT: "What can I automate with this file?" ================= */
// Reads ONLY table names and column headers, in the browser. Memory only.
let OTK = [];
const nh = h => String(h || '').toLowerCase().replace(/[^a-z0-9#]/g, '');
const KINDS = {
  roster: { label: 'Roster', fields: [['DODID', /^(dodid|edipi|dodidnumber|dodidno|dodnumber)$/], ['LastName', /^(last|lastname|lname|surname)$/], ['FirstName', /^(first|firstname|fname|givenname)$/],
    ['Rank', /^(rank|rnk|grade|paygrade|rankgrade)$/], ['Section', /section|platoon|^plt$|squad|office|^unit$|^dept/], ['Email', /e?mail/], ['IPPSAID', /ipps|employeeid|empid/], ['GCSSID', /gcss/]],
    need: m => m.LastName && m.FirstName },
  tasking: { label: 'Tasking tracker', fields: [['TaskingNo', /^(taskingno|taskno|tasking#|task#|tasknumber|taskingnumber|tasker|tasker#|no|#)$/], ['TaskName', /task|tasking|subject|description|action|title|requirement/],
    ['Suspense', /suspense|due|deadline/], ['AssignedTo', /poc|assigned|owner|responsible|opr|email/], ['Status', /status/], ['Section', /section|platoon|office|staff/], ['DocLink', /link|url|document|reference|^ref$/]],
    need: m => m.Suspense && m.TaskName },
  training: { label: 'Training schedule', fields: [['colId', /^(eventid|id|uid|eventno|event#)$/], ['colTitle', /^(event|eventname|training|trainingevent|activity|title|subject)$/],
    ['colStart', [/^start.*(datetime|iso)/, /start|begin|^date$|^from$/]], ['colEnd', [/^end.*(datetime|iso)/, /end|finish|stop|^to$/]],
    ['colSyncId', /outlookeventid|meetingid/], ['colSyncStatus', /syncstatus/], ['colSyncFp', /fingerprint/], ['colInclude', /syncinclude|includeinsync|oncalendar/],
    ['colReminder', /reminder/], ['colShowAs', /showas|freebusy/],
    ['colLoc', /location|where|range|site|place|^loc$/], ['colOIC', /oic|poc|ncoic|lead|instructor|facilitator/], ['colContact', /contact|phone/], ['colDesc', /description|details|notes/],
    ['colLinks', /links?$|url/], ['colRef', /orderref|reference|opord|fragord/], ['colUniform', /uniform|attire|dress/], ['colStatus', /status/],
    ['colAtt', /attendees|invite/], ['colAud', /audience|^who$|participants|^unit$|section/]],
    need: m => m.colStart && m.colTitle },
  mtoe: { label: 'MTOE / TDA', fields: [['para', /^(para|paragraph)$/], ['line', /^(line|ln|lin|lineno)$/], ['title', /dutytitle|positiontitle|^title$|^position$/], ['grade', /^(grade|gr|grd)$/], ['auth', /^(auth|authorized|req|required)$/]],
    need: m => (m.para || m.line) && m.title },
  positions: { label: 'Positions list export', fields: [['Title', /^(title|position)$/], ['Level', /^level$/], ['PosID', /posid/], ['AuthGrade', /authgrade/], ['Occupant', /occupant/]],
    need: m => m.Title && m.Level },
};
function mapHeaders(headers, kind) {
  const used = new Set(), m = {};
  // A field may list several patterns, best first (e.g. Start_DateTime_ISO before Start_Date).
  KINDS[kind].fields.forEach(([f, re]) => { for (const r of [].concat(re)) { const i = headers.findIndex((h, k) => !used.has(k) && !/ssn|social/.test(nh(h)) && r.test(nh(h))); if (i >= 0) { used.add(i); m[f] = headers[i]; break; } } });
  return m;
}
function classify(t) {
  const res = Object.keys(KINDS).map(k => { const m = mapHeaders(t.headers, k); return { k, m, ok: !!KINDS[k].need(m), n: Object.keys(m).length }; })
    .filter(r => r.ok).sort((a, b) => b.n - a.n);
  return { ...t, ssn: t.headers.some(h => /ssn|social/.test(nh(h))), fits: res };
}
async function otkHeaders(f) {
  const kind = kindOf(f);
  let tables = [];
  try { tables = await extractTables(f, kind); } catch (e) { if (kind !== 'xlsx') throw e; }
  const isXlTable = tables.some(t => /^Excel table /.test(t.name));
  if (kind === 'xlsx' && !isXlTable) { // no Excel table: find the header row in the biggest sheet
    const rows = await extractRows(f, kind);
    let best = 0, hi = 0; rows.slice(0, 20).forEach((r, i) => { const n = Object.keys(KINDS).reduce((a, k) => a + Object.keys(mapHeaders(r, k)).length, 0); if (n > best) { best = n; hi = i; } });
    tables = rows.length ? [{ name: 'Sheet (no Excel table yet)', headers: rows[hi].filter(Boolean), noTable: true }] : [];
  }
  return tables.map(t => ({ ...t, xlName: (/^Excel table (.*)$/.exec(t.name) || [])[1] || '' })).filter(t => t.headers.length);
}
async function otkAdd(files) {
  if (OTK.length + files.length > 8) toast('8 files max: the rest were skipped');
  for (const f of files.slice(0, Math.max(0, 8 - OTK.length))) {
    const item = { file: f, name: f.name, tables: [], err: '' };
    try { item.tables = (await otkHeaders(f)).map(classify); if (!item.tables.length) item.err = 'No table with column headers found.'; }
    catch (e) { item.err = kindOf(f) === 'pdf' ? 'PDFs do not keep columns. Use the Excel or Word version of this file.' : e.message; }
    OTK.push(item);
  }
  otkRender();
}
const FIT_ACTIONS = {
  roster: [['roster', 'Roster Merge: add as a source']],
  tasking: [['tasking', 'Tasking Tracker: add as a source']],
  training: [['calsync', 'Training Calendar Sync'], ['calweek', 'Week Ahead Digest'], ['trainplan', 'Training Plan Page'], ['onenote-match', 'Match my OneNote page']],
  mtoe: [['mtoe', 'Line & Block: build Positions from this MTOE']],
  positions: [['lbchart', 'Line & Block: draw the chart']],
};
function otkCard() {
  return `<div class="card" id="otk" style="margin-bottom:16px"><h3 style="margin-top:0">📎 What can I automate with this file?</h3>
  <p class="small">Drop in a roster, tasking tracker, training workbook, MTOE/TDA or Positions export. It reads <b>only table names and column headers</b>, in this browser tab, and tells you which recipe fits, with your column names already filled in. Nothing is saved or sent, and no data rows are kept.</p>
  <div class="drop att" id="otkdrop"><div>📎 <b>Add files</b>: drop here or <label class="btn sm"><input type="file" id="otkfile" multiple hidden accept=".xlsx,.xlsm,.csv,.tsv,.txt,.docx,.pptx,.htm,.html,.mht,.pdf,.xls,.one">choose files</label>
    <br><span class="small muted">Excel works best. Word/PowerPoint tables and CSV work too.</span></div></div>
  <div id="otkout">${OTK.map((it, fi) => `<div class="att-item"><div class="att-h"><span>📄 <b>${esc(it.name)}</b></span><button class="btn sm" data-act="otkrm" data-i="${fi}">✕ Remove</button></div>
    ${it.err ? `<div class="note bad">${esc(it.err)}</div>` : it.tables.map((t, ti) => `<div class="otk-t"><div class="small"><b>${esc(t.name)}</b>: ${t.headers.map(h => `<span class="tag">${esc(h)}</span>`).join(' ')}</div>
      ${t.ssn ? '<div class="note bad">🔒 This table has an SSN column. It is never mapped or copied. Consider removing it from shared files.</div>' : ''}
      ${t.noTable && t.fits.some(r => ['roster', 'tasking', 'training'].includes(r.k)) ? '<div class="note">No Excel table yet. In Excel, click in the data → <b>Ctrl+T</b> → Table Design → name it (e.g. tblRoster). Then flows can read it.</div>' : ''}
      ${t.fits.length ? t.fits.slice(0, 2).map((r, ri) => `<div class="otk-fit"><div class="small">${ri ? 'Could also be' : '✅ Looks like'} ${r.k === 'mtoe' ? 'an' : 'a'} <b>${KINDS[r.k].label}</b>: ${Object.entries(r.m).map(([f, h]) => `${esc(f.replace(/^col/, ''))} ← “${esc(h)}”`).join(' · ')}</div>
        <div style="display:flex;gap:6px;flex-wrap:wrap;margin-top:4px">${FIT_ACTIONS[r.k].map(([a, l]) => `<button class="btn sm ${ri ? '' : 'pri'}" data-act="otkuse" data-a="${a}" data-f="${fi}" data-t="${ti}" data-k="${r.k}">${l} →</button>`).join('')}</div></div>`).join('')
        : '<div class="small muted">No recipe matches these headers. Try <a href="#/wizard" data-act="otkplain">describing it in plain English</a> and attach the file there.</div>'}</div>`).join('')}</div>`).join('')}</div></div>`;
}
function otkRender() { const el = $('#otk'); if (!el) return; const d = document.createElement('div'); d.innerHTML = otkCard(); el.replaceWith(d.firstElementChild); }
function otkUse(a, it, t, k) {
  const m = (t.fits.find(r => r.k === k) || {}).m || {};
  const base = it.name.replace(/\.\w+$/, '');
  const go = (rid, step) => { S.recipeId = rid; S.view = 'preview'; S.wzStep = step; S.sel = null; save(); location.hash = '#/wizard'; route(); };
  if (a === 'roster' || a === 'tasking') {
    const r = getRecipe(a), d = rdata(r);
    const src = { name: base.slice(0, 30), table: t.xlName };
    Object.entries(m).forEach(([f, h]) => { src['map_' + f] = h; });
    if (a === 'roster') src.idType = m.DODID ? 'DODID' : m.IPPSAID ? 'IPPSA' : m.GCSSID ? 'GCSS' : 'NAME';
    const blank = d.sources.findIndex(x => !Object.values(x).some(Boolean));
    if (blank >= 0) d.sources[blank] = src; else d.sources.push(src);
    toast('Source added: pick the file path'); return go(a, 1);
  }
  if (a === 'calsync' || a === 'calweek' || a === 'trainplan') {
    const d = rdata(getRecipe(a)).inputs;
    if (t.xlName) d.table = t.xlName;
    Object.entries(m).forEach(([f, h]) => { d[f] = h; });
    toast('Column names filled in'); return go(a, 0);
  }
  if (a === 'onenote-match') { setTables([{ name: t.name, headers: t.headers }]); location.hash = '#/onenote'; return route(); }
  if (a === 'mtoe') { location.hash = '#/lineblock'; route(); return mtLoad(it.file); }
  if (a === 'lbchart') { location.hash = '#/lineblock'; route(); return lbFile(it.file); }
}

/* ================= OFFICE TOOLKIT ================= */
function pageOffice() {
  const card = (apps, title, body) => `<div class="card oc"><div class="apps">${apps.map(a => `<span class="tag">${a}</span>`).join('')}</div><h3>${title}</h3>${body}</div>`;
  app().innerHTML = `<div class="page"><h1>Office Toolkit</h1><p class="lead">Your biggest pain points, ranked, with what works on a standard Army 365 license. 🟩 Army / work.</p>
  ${otkCard()}
  <div class="grid2">
  ${card(['Excel', 'SharePoint', 'Teams'], '1 · Compile taskings from many Excel files + drill down', `<ul>
    <li><b>Build it:</b> <a href="#/wizard" data-recipe-link="tasking">Tasking Tracker recipe</a> merges every section's tracker into one list.</li>
    <li><b>Reminders:</b> <a href="#/wizard" data-recipe-link="suspense">Suspense Reminders recipe</a> emails each POC one digest 7/3/1/0 days out and daily once overdue, plus a watch list for you.</li>
    <li><b>Drill down by section:</b> a SharePoint view grouped by Section.</li>
    <li><b>Drill down by person:</b> a view filtered AssignedTo = [Me]. Everyone sees only their own taskings.</li>
    <li><b>Supporting documents:</b> keep a DocLink column. Store the OPORD/FRAGORD/MOI in a library with metadata (Type, Date, Unit, Suspense).</li>
    <li>Pin the list as a <b>Teams tab</b> in each section's channel.</li></ul>`)}
  ${card(['Outlook', 'Teams', 'Excel'], '2 · Outlook groups from the manning roster (no admin rights)', `<ul>
    <li>Flows can add/remove members of a <b>Microsoft 365 group you own</b> (Office 365 Groups connector: Add member / Remove member / List group members). ${docLink('groups')}</li>
    <li>They <b>cannot</b> edit classic distribution lists or mail-enabled security groups. Those need Exchange admin.</li>
    <li><b>Build it:</b> <a href="#/wizard" data-recipe-link="groupsync">Outlook Group Sync recipe</a>: Master Roster → compare to group members → report, add gains, safely remove losses.</li>
    <li>Get the group owner role on your section's Team. The Team <i>is</i> a Microsoft 365 group.</li></ul>`)}
  ${card(['OneNote', 'PowerPoint', 'Word'], '3 · Training meeting slides from OneNote + FRAGORDs', `<ul>
    <li><b>Calendar:</b> <a href="#/wizard" data-recipe-link="calsync">Training Calendar Sync recipe</a> turns the master training workbook into Outlook meetings that update and cancel on everyone's calendar.</li>
    <li><b>Workbook:</b> <button class="btn sm" data-act="wbtpl">⬇ Blank master training workbook (.xlsx)</button> with the drop-downs, pop-up checks and colour rules built in.</li>
    <li><b>Weekly digest:</b> <a href="#/wizard" data-recipe-link="calweek">Training Week Ahead Digest recipe</a> emails you every Monday: the next 7 days, plus any row the sync could not put on the calendar.</li>
    <li><b>OneNote plan:</b> <a href="#/wizard" data-recipe-link="trainplan">Monthly Training Plan Page recipe</a> writes next month's events from the same workbook to your training plan notebook.</li>
    <li>No standard connector edits PowerPoint files. The free path is <b>one source of truth</b>: a “Training Events” SharePoint list (built from the FRAGORD + schedule table your GenAI produces).</li>
    <li>From that list: a <b>Create HTML table</b> flow emails or OneNote-pages the next 6 weeks. For slides, Excel for the web “Copy as picture” into the deck, or embed the list view in the meeting's Teams tab.</li>
    <li>Keep the GenAI output in a <b>fixed CSV format</b> (Event, Start, End, Location, OIC, Uniform, Audience, Source para, Status) so it pastes straight into the Excel table.</li>
    <li>Only use command-approved GenAI tools for anything CUI.</li></ul>`)}
  ${card(['SharePoint', 'OneNote'], '4 · Monthly page: gains, losses, promotions', `<ul>
    <li>Roster Merge stores <b>FirstSeen</b> and <b>LastSeen</b>. New = FirstSeen this month; Departed = LastSeen older than X days; Promotions = Rank changed (add a PrevRank column).</li>
    <li><b>Build it:</b> <a href="#/wizard" data-recipe-link="onenote">Monthly Personnel Page recipe</a>: Get items → Create HTML table → <b>OneNote: Create page in a section</b> (standard connector). ${docLink('onenote')}</li></ul>`)}
  ${card(['SharePoint', 'Teams', 'PowerPoint'], '5 · Living line & block chart', `<ul>
    <li>A <b>Positions</b> list holds your MTOE/TDA slots (Title, PosID, Level, AuthGrade). S1 types a DoD ID on the slot a Soldier fills.</li>
    <li><b>Build it:</b> <a href="#/wizard" data-recipe-link="lineblock">Living Line & Block recipe</a>: every morning the flow fills names from the Master Roster and flags vacant, departed and grade-mismatched slots.</li>
    <li>The list view draws itself as a color-coded chart (pin it in Teams). For slides, export CSV → <a href="#/lineblock">Line & Block page</a> → Print / Save as PDF.</li></ul>`)}
  ${card(['Outlook', 'Teams', 'Word', 'Excel'], 'Quick wins (no flows needed)', `<ul>
    <li><b>Outlook:</b> Quick Steps for “Forward to S3 + flag”, rules by subject keywords (FRAGORD, TASKORD).</li>
    <li><b>Teams:</b> a “Taskings” channel with the list as a tab. @mention the tag for each section.</li>
    <li><b>Word:</b> Quick Parts / building blocks for OPORD paragraph shells. Save as a .dotx template in the library.</li>
    <li><b>Excel:</b> always Ctrl+T (tables) + data validation dropdowns, so flows never break on typos.</li></ul>`)}
  </div></div>`;
}

/* ================= ONENOTE ================= */
// "Match my existing page": read ONLY the header row of a table and map it to workbook columns.
let ONT = { tables: [], pick: 0, map: [], err: '' };
const ON_FIELDS = [
  ['date', 'Date (from start)', "formatDateTime(item()?['{{colStart}}'], 'ddd dd MMM')"],
  ['time', 'Time (start–end)', "concat(formatDateTime(item()?['{{colStart}}'], 'HHmm'), '–', formatDateTime(item()?['{{colEnd}}'], 'HHmm'))"],
  ['start', 'Start time', "formatDateTime(item()?['{{colStart}}'], 'HHmm')"],
  ['end', 'End time', "formatDateTime(item()?['{{colEnd}}'], 'HHmm')"],
  ['event', 'Event', "item()?['{{colTitle}}']"], ['loc', 'Location', "item()?['{{colLoc}}']"], ['oic', 'OIC / POC', "item()?['{{colOIC}}']"],
  ['uni', 'Uniform', "item()?['{{colUniform}}']"], ['aud', 'Audience', "item()?['{{colAud}}']"], ['status', 'Status', "item()?['{{colStatus}}']"],
  ['same', 'Workbook column with this name', null], ['blank', 'Leave blank (fill in by hand)', "''"],
];
function guessField(h) {
  const x = h.toLowerCase();
  if (/start/.test(x) && /time/.test(x)) return 'start';
  if (/(end|finish|stop)/.test(x) && /time/.test(x)) return 'end';
  if (/date|day|\bwhen\b/.test(x)) return 'date';
  if (/time|hours?|\bhrs?\b/.test(x)) return 'time';
  if (/event|training|activity|task|subject|title|description|\bwhat\b/.test(x)) return 'event';
  if (/location|where|place|range|site|room|\bloc\b/.test(x)) return 'loc';
  if (/oic|poc|lead|responsible|instructor|\bopr\b/.test(x)) return 'oic';
  if (/uniform|attire|dress|packing/.test(x)) return 'uni';
  if (/audience|\bwho\b|participants|attendees|unit|section|platoon|\bpax\b|personnel/.test(x)) return 'aud';
  if (/status/.test(x)) return 'status';
  return h.trim() ? 'same' : 'blank';
}
function setTables(t) {
  ONT = { tables: t.filter(x => x.headers.some(Boolean)), pick: 0, map: [], err: '' };
  if (!ONT.tables.length) ONT.err = 'No table found. Make sure the page has a table with a header row.';
  pickTable(0);
}
function pickTable(i) { ONT.pick = i; const t = ONT.tables[i]; ONT.map = t ? t.headers.map(h => ({ h, f: guessField(h) })) : []; }
function matchCols() {
  return ONT.map.filter(m => m.h).map(m => `${m.h.replace(/[=·]/g, '-')} = ${m.f === 'same' ? `item()?['${m.h.replace(/'/g, "''")}']` : ON_FIELDS.find(f => f[0] === m.f)[2]}`).join(' · ');
}
function matchCard() {
  const t = ONT.tables[ONT.pick];
  return `<div class="card" style="margin-top:16px" id="onmatch"><h3 style="margin-top:0">Match my existing page <span class="small muted">(🟩 for the Monthly Training Plan Page)</span></h3>
  <p class="small">Give it your current training-plan page and the flow builds new pages with <b>the same columns in the same order</b>. Only the header row of the table is read, in this browser tab. Nothing is saved or sent.</p>
  <div class="grid2"><div>
    <div class="drop att" id="ondrop"><div>📎 <b>Add a document</b>: drop here or <label class="btn sm"><input type="file" id="onfile" hidden accept=".docx,.xlsx,.xlsm,.pptx,.csv,.tsv,.txt,.htm,.html,.mht,.one,.pdf">choose a file</label>
      <br><span class="small muted">OneNote desktop: <b>File → Export → Page → Word (.docx)</b>. Also Word, Excel, PowerPoint, CSV, .mht.</span></div></div>
    <div class="paste-box" id="onpaste" contenteditable="true" data-ph="…or copy the table in OneNote (select it → Ctrl+C) and paste it here (Ctrl+V). Works in OneNote for the web."></div>
    ${ONT.err ? `<div class="note bad">${esc(ONT.err)}</div>` : ''}
  </div><div>${t ? `
    ${ONT.tables.length > 1 ? `<label class="small">Table <select id="onpick">${ONT.tables.map((x, i) => `<option value="${i}" ${i === ONT.pick ? 'selected' : ''}>${esc(x.name)}: ${esc(x.headers.slice(0, 4).join(', '))}…</option>`).join('')}</select></label>` : `<div class="small muted">${esc(t.name)}</div>`}
    <table class="lg on-map"><tr><th>Your column</th><th>Fill it from</th></tr>${ONT.map.map((m, i) => m.h ? `<tr><td><b>${esc(m.h)}</b></td><td><select data-onmap="${i}" class="${m.f === 'same' || m.f === 'blank' ? 'st-req' : 'st-auto'}">${ON_FIELDS.map(([id, l]) => `<option value="${id}" ${id === m.f ? 'selected' : ''}>${l}</option>`).join('')}</select>
      ${m.f === 'same' ? `<div class="small muted">Needs a workbook column named “${esc(m.h)}”.</div>` : ''}</td></tr>` : '').join('')}</table>
    <div style="display:flex;gap:8px;margin-top:10px;flex-wrap:wrap"><button class="btn pri sm" data-act="onuse">Use in the Training Plan recipe →</button><button class="btn sm" data-act="oncopy">📋 Copy columns</button><button class="btn sm" data-act="onclear">Clear</button></div>`
    : '<div class="card small muted">Your columns appear here.</div>'}</div></div></div>`;
}
function renderMatch() { const el = $('#onmatch'); if (!el) return; const d = document.createElement('div'); d.innerHTML = matchCard(); el.replaceWith(d.firstElementChild); }

function pageOneNote() {
  app().innerHTML = `<div class="page"><h1>OneNote</h1><p class="lead">Your setup: one page per month, with sub-pages holding the training plan.</p>
  <div class="grid2"><div class="card"><h3 style="margin-top:0">What a flow can do with OneNote (standard connector)</h3><ul class="small">
    <li>✅ <b>Create a page</b> in a section from HTML (tables included).</li><li>✅ <b>List pages</b> in a section and <b>read page content</b> as HTML.</li>
    <li>⚠ Reading tables back out of HTML is fragile. Formatting changes break it.</li><li>❌ Editing an existing table in place isn't reliable.</li></ul><p class="small">📘 ${docLink('onenote')}</p></div>
  <div class="card"><h3 style="margin-top:0">Recommended direction: Write, don't read</h3><p class="small">Keep events in a <b>Training Events</b> SharePoint list (the source of truth). A monthly flow <b>generates</b> that month's OneNote page and sub-page (training plan table, plus gains/losses/promotions from the Master Roster). OneNote becomes the readable notebook. The list is what flows trust.</p>
  <p class="small"><b>Decide later:</b> if you must keep authoring in OneNote, v2 can add a “read” flow for one tightly formatted table per sub-page.</p></div></div>
  ${matchCard()}
  <div class="note info">✅ Ready: <a href="#/wizard" data-recipe-link="onenote">Monthly Personnel Page recipe</a> writes last month’s gains, losses and promotions to your training plan notebook on the 1st. </div>
  <div class="note info">✅ Ready: <a href="#/wizard" data-recipe-link="trainplan">Monthly Training Plan Page recipe</a> writes next month's training events from the master training workbook to the same notebook on the 20th, so the plan is out early.</div></div>`;
}

/* ================= LINE & BLOCK ================= */
// Chart data lives only in this variable: never saved, never sent.
let LB = null;
const LB_SAMPLE = [
  ['Commander', '101-01', 0, 'O3', 'CPT Sample, Alex', 'Filled'],
  ['First Sergeant', '101-02', 1, 'E8', 'Departed – reassign', 'Departed – reassign'],
  ['Platoon Leader', '102-01', 1, 'O2', '1LT Example, Jordan', 'Filled'],
  ['Platoon Sergeant', '102-02', 2, 'E7', 'SSG Demo, Casey', 'Filled – E6 in E7 slot'],
  ['Squad Leader', '102-03', 3, 'E6', 'SSG Test, Riley', 'Filled'],
  ['Team Leader', '102-04', 3, 'E5', '', 'Vacant'],
  ['Rifleman', '102-05', 3, 'E4', 'SPC Mock, Taylor', 'Filled'],
  ['Supply Sergeant', '103-01', 1, 'E6', 'SGT Fake, Morgan', 'Filled – E5 in E6 slot'],
  ['Armorer', '103-02', 2, 'E4', '', 'Vacant'],
].map(([Title, PosID, Level, AuthGrade, Occupant, Status]) => ({ Title, PosID, Level, AuthGrade, Occupant: Occupant.startsWith('Departed') ? '' : Occupant, Status }));

// rows = arrays of strings, header row somewhere in the first 15 rows.
function lbFromRows(rows) {
  const norm = h => String(h || '').toLowerCase().replace(/[^a-z]/g, '');
  const hi = rows.slice(0, 15).findIndex(r => r.map(norm).includes('level') && r.map(norm).some(h => ['title', 'position', 'positiontitle'].includes(h)));
  if (hi < 0) throw new Error('Need at least Title and Level columns. This looks like an MTOE/TDA, not a Positions export? Use box 3 below. Found: ' + (rows[0] || []).filter(Boolean).join(', '));
  const head = rows[hi].map(norm), col = (...n) => head.findIndex(h => n.includes(h));
  const ix = { Title: col('title', 'position', 'positiontitle'), PosID: col('posid', 'paraline', 'para'), Level: col('level'), AuthGrade: col('authgrade', 'grade'), Occupant: col('occupant'), Status: col('status'), Sort: col('sort', 'order') };
  return rows.slice(hi + 1).filter(r => r.some(c => String(c).trim())).map(r => {
    const o = {}; for (const [k, i] of Object.entries(ix)) o[k] = i < 0 ? '' : String(r[i] ?? '').trim();
    o.Level = parseInt(o.Level, 10) || 0; return o;
  });
}
const lbParse = text => lbFromRows(parseDelimited(text));

/* ---- MTOE / TDA → Positions rows (Level guessed, all editable) ---- */
let MT = null; // { name, slots: [{Title, PosID, Level, AuthGrade}] }  memory only
const RANK_GRADE = { PVT: 'E1', PV1: 'E1', PV2: 'E2', PFC: 'E3', SPC: 'E4', CPL: 'E4', SGT: 'E5', SSG: 'E6', SFC: 'E7', MSG: 'E8', '1SG': 'E8', SGM: 'E9', CSM: 'E9', WO1: 'W1', CW2: 'W2', CW3: 'W3', CW4: 'W4', CW5: 'W5', '2LT': 'O1', '1LT': 'O2', CPT: 'O3', MAJ: 'O4', LTC: 'O5', COL: 'O6' };
const toGrade = g => { const x = String(g || '').toUpperCase().replace(/\s/g, ''); if (/^[EOW]-?\d$/.test(x)) return x.replace('-', ''); if (/^0\d$/.test(x)) return 'O' + x[1]; return RANK_GRADE[x] || x; };
function leaderTier(t) {
  t = t.toLowerCase();
  if (/\b(commander|cdr|commanding officer)\b/.test(t) && !/deputy|executive/.test(t)) return 0;
  if (/executive officer|\bxo\b|first sergeant|\b1sg\b|command sergeant major|\bcsm\b|deputy/.test(t)) return 1;
  if (/platoon leader|\bpl\b|\boic\b|officer in charge|section leader|detachment (commander|leader)|team chief.*officer/.test(t)) return 2;
  if (/platoon sergeant|\bpsg\b|section sergeant|ncoic|operations sergeant|\bsgm\b|sergeant major/.test(t)) return 3;
  if (/squad leader|section chief|team chief|\bsl\b|crew chief|shift (leader|supervisor)|supervisor|\bnco\b/.test(t)) return 4;
  if (/team leader|\btl\b|fire team/.test(t)) return 5;
  return 9;
}
function mtoeFromRows(rows) {
  const norm = h => String(h || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  const score = r => r.map(norm).filter(h => /^(para|paragraph|paraln|paraline|line|ln|lin|lineno|posid|title|dutytitle|positiontitle|position|description|grade|gr|rank|auth|authorized|req|required|qty)$/.test(h)).length;
  let hi = 0, best = -1; rows.slice(0, 20).forEach((r, i) => { const sc = score(r); if (sc > best) { best = sc; hi = i; } });
  if (best < 2) throw new Error('Could not find the header row. It needs columns like Para, Line, Duty Title, Grade (and AUTH/REQ if lines have more than one slot).');
  const head = rows[hi].map(norm), find = re => head.findIndex(h => re.test(h));
  const c = { pl: find(/^(paraln|paraline|posid|parline)$/), para: find(/^(para|paragraph)$/), line: find(/^(line|ln|lin|lineno|linenumber)$/), title: find(/^(dutytitle|positiontitle|title|position|description|duty)$/),
    grade: find(/^(grade|gr|rank|authgrade|grd)$/), auth: find(/^(auth|authorized|authqty|qty|quantity)$/), req: find(/^(req|required|reqqty)$/) };
  if (c.title < 0) throw new Error('No title column found (Duty Title / Position / Title).');
  const lines = [];
  rows.slice(hi + 1).forEach(r => {
    const title = String(r[c.title] || '').trim(); if (!title) return;
    const pid = c.pl >= 0 ? String(r[c.pl] || '').trim() : [c.para >= 0 ? String(r[c.para] || '').trim() : '', c.line >= 0 ? String(r[c.line] || '').trim().padStart(2, '0') : ''].filter(Boolean).join('-');
    const q = parseInt(c.auth >= 0 ? r[c.auth] : c.req >= 0 ? r[c.req] : '1', 10);
    const qty = isNaN(q) ? 1 : Math.max(0, Math.min(50, q));
    if (qty) lines.push({ Title: title, PosID: pid, AuthGrade: toGrade(c.grade >= 0 ? r[c.grade] : ''), qty, para: pid.split(/[-\s]/)[0] });
  });
  if (!lines.length) throw new Error('No positions found under the header row.');
  // Level guess per line: leader stack per paragraph; the first paragraph is the HQ.
  let firstPara = lines[0].para, stack = [], cur = null;
  lines.forEach(ln => {
    if (ln.para !== cur) { cur = ln.para; stack = []; }
    const base = ln.para === firstPara ? 0 : 1, t = leaderTier(ln.Title);
    if (t < 9) { while (stack.length && stack[stack.length - 1] >= t) stack.pop(); stack.push(t); ln.Level = base + stack.length - 1 + (base === 0 && t > 0 && !stack.includes(0) ? 1 : 0); }
    else ln.Level = base + stack.length;
    if (base === 1 && ln.Level === 0) ln.Level = 1;
  });
  return mtExpand(lines);
}
// Expand AUTH > 1 into slots and spread them across their leaders (2 SL + 4 TL → 2 TL under each SL).
function mtExpand(lines) {
  const slots = [];
  lines.forEach((ln, i) => {
    let p = i - 1; while (p >= 0 && lines[p].Level >= ln.Level) p--;
    ln.slots = Array.from({ length: ln.qty }, (_, k) => ({ Title: ln.Title, PosID: ln.qty > 1 ? `${ln.PosID}-${k + 1}` : ln.PosID, AuthGrade: ln.AuthGrade, Level: ln.Level, kids: [] }));
    if (p < 0) slots.push(...ln.slots);
    else { const ps = lines[p].slots; ln.slots.forEach((sl, k) => ps[Math.floor(k * ps.length / ln.slots.length)].kids.push(sl)); }
  });
  const out = []; const walk = sl => { out.push(sl); sl.kids.forEach(walk); };
  slots.forEach(walk);
  return out.map((sl, i) => ({ Title: sl.Title, PosID: sl.PosID, Level: sl.Level, AuthGrade: sl.AuthGrade, Sort: (i + 1) * 10 }));
}
function mtRender() {
  const el = $('#mtout'); if (!el) return;
  if (!MT) { el.innerHTML = ''; return; }
  el.innerHTML = `<div class="small muted" style="margin:8px 0">${MT.slots.length} slots from <b>${esc(MT.name)}</b>. Fix any Level that looks wrong: 0 = commander, each step down is +1. The chart below updates as you type.</div>
  <div class="mt-wrap"><table class="lg mt"><tr><th>Sort</th><th>PosID</th><th>Title</th><th>Grade</th><th>Level</th></tr>${MT.slots.map((r, i) => `<tr><td class="small muted">${r.Sort}</td><td>${esc(r.PosID)}</td><td><input data-mt="${i}" data-k="Title" value="${esc(r.Title)}"></td><td><input data-mt="${i}" data-k="AuthGrade" value="${esc(r.AuthGrade)}" style="width:52px"></td>
    <td><input type="number" min="0" max="9" data-mt="${i}" data-k="Level" value="${r.Level}" style="width:52px;margin-left:${r.Level * 10}px"></td></tr>`).join('')}</table></div>
  <div style="display:flex;gap:8px;margin-top:8px;flex-wrap:wrap"><button class="btn pri sm" data-act="mtcopy">📋 Copy rows for SharePoint</button><button class="btn sm" data-act="mtclear">Clear</button></div>
  <p class="small muted">Paste into the Positions list with <b>Edit in grid view</b> (click the first Title cell → Ctrl+V). Columns: Title, PosID, Level, AuthGrade, Sort. Add DODIDs after. Sort keeps each team under the right leader when a line has AUTH 2+.</p>`;
}
function mtChart() { LB = { rows: MT.slots.map(r => ({ ...r, Occupant: '', Status: 'Skeleton' })), title: (($('#lbtitle')?.value || '').trim()) || MT.name.replace(/\.\w+$/, '') + ' (skeleton)' }; lbRender(); }
async function mtLoad(f) {
  try { const rows = await extractRows(f, kindOf(f)); MT = { name: f.name, slots: mtoeFromRows(rows) }; $('#mterr').innerHTML = ''; mtRender(); mtChart(); }
  catch (e) { MT = null; $('#mterr').innerHTML = `<div class="note bad">${esc(e.message)}</div>`; mtRender(); }
}
async function lbFile(f) {
  const title = ($('#lbtitle')?.value || '').trim() || f.name.replace(/\.\w+$/, '');
  try { const rows = lbFromRows(await extractRows(f, kindOf(f))); if (!rows.length) throw new Error('No rows found.'); LB = { rows, title }; $('#lberr').innerHTML = ''; }
  catch (e) { LB = null; $('#lberr').innerHTML = `<div class="note bad">${esc(e.message)}</div>`; }
  lbRender();
}
function lbTree(rows) {
  const sorted = rows.some(r => r.Sort !== undefined && r.Sort !== '') ? [...rows].sort((a, b) => (+a.Sort || 0) - (+b.Sort || 0)) : rows.some(r => r.PosID) ? [...rows].sort((a, b) => a.PosID.localeCompare(b.PosID, undefined, { numeric: true })) : rows;
  const roots = [], stack = [];
  sorted.forEach(r => {
    const n = { ...r, kids: [] };
    while (stack.length && stack[stack.length - 1].Level >= n.Level) stack.pop();
    (stack.length ? stack[stack.length - 1].kids : roots).push(n);
    stack.push(n);
  });
  return roots;
}
function lbColor(st) { return st === 'Skeleton' ? 'plan' : st === 'Filled' ? 'ok' : (st === 'Vacant' || /^Departed/.test(st) || !st) ? 'bad' : 'warn'; }
function lbBox(n) {
  return `<div class="lb-box ${lbColor(n.Status)}"><b>${esc(n.Title)}</b><span class="lb-id">${esc([n.PosID, n.AuthGrade].filter(Boolean).join(' · '))}</span>
    ${n.Status === 'Skeleton' ? '' : `<span class="lb-occ">${n.Occupant ? esc(n.Occupant) : '<i>VACANT</i>'}</span>`}${n.Status && !['Filled', 'Vacant', 'Skeleton'].includes(n.Status) ? `<span class="lb-st">${esc(n.Status)}</span>` : ''}</div>`;
}
function lbNode(n) {
  if (!n.kids.length) return `<li>${lbBox(n)}</li>`;
  const leaves = n.kids.every(k => !k.kids.length);
  return `<li>${lbBox(n)}${leaves ? `<div class="lb-stack">${n.kids.map(lbBox).join('')}</div>` : `<ul>${n.kids.map(lbNode).join('')}</ul>`}</li>`;
}
function lbRender() {
  const box = $('#lbout'); if (!box) return;
  if (!LB) { box.innerHTML = '<p class="small" style="color:var(--muted)">No chart loaded.</p>'; return; }
  const c = { ok: 0, warn: 0, bad: 0, plan: 0 }; LB.rows.forEach(r => c[lbColor(r.Status)]++);
  box.innerHTML = `<div id="lbchart"><div class="lb-head"><h2>${esc(LB.title)}</h2><span class="small">${LB.rows.length} slots · ${c.plan ? `authorized structure (no names yet)` : `<span class="lb-k ok">${c.ok} filled</span> <span class="lb-k warn">${c.warn} mismatch</span> <span class="lb-k bad">${c.bad} vacant/departed</span>`} · as of ${new Date().toLocaleDateString()}</span></div>
    <div class="lb-tree"><ul>${lbTree(LB.rows).map(lbNode).join('')}</ul></div></div>`;
}
function lbLoad(text, title) {
  try { const rows = lbParse(text); if (!rows.length) throw new Error('No rows found.'); LB = { rows, title: title || 'Line & Block' }; $('#lberr').innerHTML = ''; }
  catch (e) { LB = null; $('#lberr').innerHTML = `<div class="note bad">${esc(e.message)}</div>`; }
  lbRender();
}
function pageLineBlock() {
  app().innerHTML = `<div class="page"><h1>Line & Block</h1><p class="lead">🟩 Army / work. Three tools for the <a href="#/wizard" data-recipe-link="lineblock">Living Line & Block recipe</a>. Files are read in this browser tab only. Nothing is saved or sent.</p>
  <div class="grid2 no-print">
    <div class="card"><h3 style="margin-top:0">1 · SharePoint view format (live chart)</h3>
      <p class="small">In your Positions list: view menu → <b>Format current view → Advanced mode</b> → paste → <b>Save</b>. Green = filled, amber = grade mismatch, red = vacant or departed. Rows indent by <b>Level</b>.</p>
      <button class="btn pri sm" data-act="lbcopy">📋 Copy view JSON</button>
      <details style="margin-top:8px"><summary class="small">Show JSON</summary><pre class="lb-json">${esc(LB_VIEW_JSON)}</pre></details></div>
    <div class="card"><h3 style="margin-top:0">2 · Printable chart (for briefings)</h3>
      <div class="note">🔒 <b>Stays in this browser tab.</b> Nothing is saved or sent anywhere; reload and it's gone. Names are PII: only load real data on your government computer.</div>
      <p class="small">Positions list → <b>Export → Export to CSV</b> → load it here. Excel, Word or PowerPoint tables work too. Needs Title and Level; uses PosID, AuthGrade, Occupant, Status if present.</p>
      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center"><input type="file" id="lbfile" accept=".csv,.tsv,.txt,.xlsx,.xlsm,.docx,.pptx">
        <input id="lbtitle" placeholder="Chart title, e.g. A Co, 1-23 IN" style="flex:1;min-width:180px"></div>
      <textarea id="lbpaste" class="ta" rows="3" placeholder="…or paste rows copied from the list/Excel (with the header row)" style="margin-top:8px;width:100%"></textarea>
      <div style="display:flex;gap:8px;margin-top:8px"><button class="btn sm" data-act="lbpaste">Draw from paste</button><button class="btn sm" data-act="lbsample">Show sample (fake data)</button>
        <button class="btn sm" data-act="lbclear">Clear</button><button class="btn pri sm" data-act="lbprint">🖨 Print / Save as PDF</button></div>
      <div id="lberr"></div></div>
  </div>
  <div class="card no-print" style="margin-top:16px"><h3 style="margin-top:0">3 · Build the Positions list from your MTOE / TDA</h3>
    <p class="small">Skip the typing in recipe step 2. Attach the MTOE/TDA as <b>Excel</b> (FMSWeb can export it), Word, or CSV. It reads Para, Line, Duty Title, Grade and AUTH (a line with AUTH 3 becomes 3 slots), guesses each slot's <b>Level</b>, and draws the skeleton below. Name columns are ignored.</p>
    <div class="note">🔒 Read in this browser tab only, never saved or sent. Handle the document per its marking, and only open it on your government computer.</div>
    <div class="drop att" id="mtdrop"><div>📎 <b>Add the MTOE / TDA</b>: drop here or <label class="btn sm"><input type="file" id="mtfile" hidden accept=".xlsx,.xlsm,.docx,.pptx,.csv,.tsv,.txt,.pdf,.xls">choose a file</label>
      <br><span class="small muted">Excel works best. PDFs lose their columns, so open the PDF, copy the table into Excel, and save.</span></div></div>
    <div id="mterr"></div><div id="mtout"></div></div>
  <div class="card lb-card" style="margin-top:16px"><div id="lbout"></div></div></div>`;
  lbRender(); mtRender();
}

/* ================= SETTINGS: move them between computers ================= */
// Only what you typed into recipes: site URLs, list names, column headers, your email. Never attachments.
let IMP = null;
const SET_KEYS = ['data', 'sentence', 'plain', 'aiMode'];
function settingsSummary(data) {
  return RECIPES.map(r => { const d = (data || {})[r.id]; if (!d) return null;
    const n = Object.values(d.inputs || {}).filter(v => String(v).trim()).length, m = (d.sources || []).filter(x => Object.values(x).some(Boolean)).length;
    return n || m ? { r, n, m } : null; }).filter(Boolean);
}
const sumHtml = list => list.length ? `<ul class="small">${list.map(({ r, n, m }) => `<li>${r.icon} <b>${esc(r.name)}</b>: ${n} value${n === 1 ? '' : 's'}${m ? `, ${m} source${m === 1 ? '' : 's'}` : ''}</li>`).join('')}</ul>` : '<p class="small muted">Nothing filled in yet.</p>';
function piiCheck(obj) {
  const t = JSON.stringify(obj);
  const out = [];
  if (/\b\d{3}-\d{2}-\d{4}\b/.test(t)) out.push('something shaped like an SSN');
  if (/\b\d{10}\b/.test(t)) out.push('a 10-digit number (DoD ID?)');
  return out;
}
function pageSettings() {
  const mine = settingsSummary(S.data), pii = piiCheck(SET_KEYS.map(k => S[k]));
  app().innerHTML = `<div class="page"><h1>Move settings</h1><p class="lead">🟩 Fill in recipes at home, build at work. This site saves your values in <b>this browser only</b>, so carry them over with a small file.</p>
  <div class="grid2">
    <div class="card"><h3 style="margin-top:0">1 · On this computer: export</h3>
      <p class="small">Downloads <b>nerd-helper-settings.json</b> with what you typed into recipes: site URLs, file paths, list names, column headers and your email. <b>No</b> attachments, documents, pictures or chart data (those are never saved).</p>
      ${sumHtml(mine)}
      ${pii.length ? `<div class="note bad">⚠ Found ${pii.join(' and ')} in your values. Recipes never need those. Find and clear it before exporting.</div>` : ''}
      <button class="btn pri" data-act="setexport" ${mine.length ? '' : 'disabled'}>⬇ Export settings</button>
      <p class="small muted">Then move the file the way your unit allows (for example, email it to your army.mil address). It holds no PII if the check above is clear.</p></div>
    <div class="card"><h3 style="margin-top:0">2 · On the other computer: import</h3>
      <div class="drop att" id="setdrop"><div>📎 <b>Open the settings file</b>: drop it here or <label class="btn sm"><input type="file" id="setfile" hidden accept=".json,application/json">choose file</label></div></div>
      <div id="setimp">${impHtml()}</div></div>
  </div></div>`;
}
function impHtml() {
  if (!IMP) return '';
  if (IMP.err) return `<div class="note bad">${esc(IMP.err)}</div>`;
  const list = settingsSummary(IMP.data.data);
  return `<div class="note info">From <b>${esc(IMP.name)}</b>, exported ${esc(IMP.data.exported || '?')}:</div>${sumHtml(list)}
    <div style="display:flex;gap:8px;flex-wrap:wrap"><button class="btn pri sm" data-act="setmerge">Add to mine (file wins where both have a recipe)</button><button class="btn sm warn" data-act="setreplace">Replace everything here</button></div>`;
}
function cleanImport(o) {
  if (!o || o.app !== 'nerd-helper' || typeof o.data !== 'object') throw new Error('This is not a nerd helper settings file.');
  const ids = new Set(RECIPES.map(r => r.id)), str = v => String(v ?? '').slice(0, 2000), data = {};
  Object.entries(o.data || {}).forEach(([id, d]) => {
    if (!ids.has(id) || !d || typeof d !== 'object') return;
    const inputs = {}; Object.entries(d.inputs || {}).forEach(([k, v]) => { if (/^\w{1,40}$/.test(k)) inputs[k] = str(v); });
    const sources = (Array.isArray(d.sources) ? d.sources : []).slice(0, 50).map(x => { const y = {}; Object.entries(x || {}).forEach(([k, v]) => { if (/^\w{1,40}$/.test(k)) y[k] = str(v); }); return y; });
    data[id] = { inputs, sources };
  });
  const out = { app: 'nerd-helper', exported: str(o.exported).slice(0, 40), data };
  if (o.sentence && typeof o.sentence === 'object') out.sentence = Object.assign(emptySentence(), JSON.parse(JSON.stringify(o.sentence)));
  if (typeof o.plain === 'string') out.plain = str(o.plain);
  if (o.aiMode === 'A' || o.aiMode === 'B') out.aiMode = o.aiMode;
  return out;
}
async function setLoad(f) {
  try { if (f.size > 1_000_000) throw new Error('File too big to be a settings file.'); IMP = { name: f.name, data: cleanImport(JSON.parse(await f.text())) }; }
  catch (e) { IMP = { err: e instanceof SyntaxError ? 'This file is not valid JSON.' : e.message }; }
  const el = $('#setimp'); if (el) el.innerHTML = impHtml();
}

/* ================= DOCS: "Find docs for this file" (offline keyword scan) ================= */
let DSC = [];
// [label, regex, doc ids, flag] flag: 'prem' = premium (not on a standard license), 'chk' = check DoD availability
const SCAN = [
  ['SharePoint', /shared_sharepointonline|\bsharepoint\b/i, ['sharepoint', 'getItems']],
  ['Excel Online (Business)', /shared_excelonlinebusiness|excel online|list rows present in a table/i, ['excel']],
  ['Office 365 Outlook', /shared_office365"|shared_office365\/|shared_office365\b(?!users|groups)|office 365 outlook|send an email/i, ['outlook']],
  ['Microsoft Teams', /shared_teams|microsoft teams|post (a )?message/i, ['teams']],
  ['Office 365 Groups', /shared_office365groups|office 365 groups/i, ['groups']],
  ['Office 365 Users', /shared_office365users|office 365 users/i, ['users']],
  ['OneNote (Business)', /shared_onenote|\bonenote\b/i, ['onenote']],
  ['Planner', /shared_planner|\bplanner\b/i, ['planner']],
  ['OneDrive for Business', /shared_onedriveforbusiness|onedrive/i, ['onedrive']],
  ['Power BI', /shared_powerbi|power bi/i, ['powerbi']],
  ['Microsoft Forms', /shared_microsoftforms|microsoft forms/i, ['forms'], 'chk'],
  ['Approvals', /shared_approvals|start and wait for an approval/i, ['approvals']],
  ['Word Online (Business)', /shared_wordonlinebusiness|word online|populate a microsoft word template/i, ['word', 'premium'], 'prem'],
  ['HTTP action', /"type"\s*:\s*"Http"|shared_webcontents|http with (azure ad|microsoft entra)|\bHTTP action\b/i, ['premium'], 'prem'],
  ['“When an HTTP request is received” trigger', /"type"\s*:\s*"Request"|when a http request is received/i, ['premium'], 'prem'],
  ['Dataverse', /shared_commondataservice|\bdataverse\b/i, ['premium'], 'prem'],
  ['SQL Server', /shared_sql\b|sql server/i, ['premium'], 'prem'],
  ['AI Builder', /shared_aibuilder|ai builder/i, ['premium'], 'prem'],
  ['Custom connector', /"apiId"\s*:\s*"\/providers\/Microsoft\.PowerApps\/apis\/(?!shared_)/i, ['premium'], 'prem'],
  ['Office Scripts (Run script)', /run script|officescripts|"operationId"\s*:\s*"RunScript/i, ['scripts'], 'chk'],
  ['Desktop flows (RPA)', /desktop flow|power automate desktop|shared_uiflow/i, ['padRegion'], 'chk'],
  ['Copilot', /\bcopilot\b/i, ['copilotGov'], 'chk'],
  ['Schedule / Recurrence', /"type"\s*:\s*"Recurrence"|\brecurrence\b|scheduled cloud flow/i, ['schedule']],
  ['Apply to each / For each', /"type"\s*:\s*"Foreach"|apply to each|for each/i, ['applyEach']],
  ['Condition / Switch', /"type"\s*:\s*"(If|Switch)"|\bcondition\b/i, ['condition']],
  ['Scopes & run after (error handling)', /"type"\s*:\s*"Scope"|run after|"runAfter"\s*:\s*\{[^}]*"(Failed|TimedOut)"/i, ['scopes']],
  ['Data operations (Filter array, Select, Compose, HTML table, Parse JSON)', /"type"\s*:\s*"(Query|Select|Compose|Table|Join|ParseJson)"|filter array|create html table|parse json|\bcompose\b/i, ['dataOps']],
  ['Variables', /InitializeVariable|SetVariable|AppendTo(Array|String)Variable|initialize variable|set variable/i, ['variables']],
  ['Expressions', /@\{|\b(formatDateTime|utcNow|addDays|concat|coalesce|convertFromUtc)\(|\b(items|outputs|body)\('/i, ['expr']],
  ['Pagination / Top Count', /paginationPolicy|pagination|top count|\$top/i, ['pagination']],
  ['Limits & throttling', /throttl|\b429\b|too many requests|timed? ?out|request limits/i, ['limits']],
  ['Errors & failed runs', /\bfailed\b|\berror\b|"status"\s*:\s*[45]\d\d/i, ['errors', 'errTrain']],
  ['Export / import packages', /export(ed)? (a |the )?(flow|package)|import package|\.zip\b|"resources"\s*:/i, ['exportImp']],
  ['US Government / DoD cloud', /appsplatform\.us|\bdod\b|gcc high|us government/i, ['usgov', 'connList']],
];
function scanDocs(text) {
  const hits = SCAN.filter(([, re]) => re.test(text)).map(([label, , docs, flag]) => ({ label, docs, flag }));
  const terms = Object.keys(GLOSSARY).filter(k => new RegExp('\\b' + k.replace(/ /g, '\\s+') + '\\b', 'i').test(text));
  return { hits, terms };
}
async function dscAdd(files) {
  for (const f of files.slice(0, 6)) {
    const it = { name: f.name, err: '', flows: [] };
    try {
      let text = '';
      if (/\.zip$/i.test(f.name)) { const z = await readFlowZip(f); text = z.text; it.flows = z.names; it.isFlow = true; }
      else { const k = kindOf(f); if (['image', 'heic', 'legacy', 'other'].includes(k)) throw new Error('Use a flow export (.zip), flow code (.json / .txt), PDF, Word, Excel, PowerPoint or text file.'); const r = await extractText(f, k, 2_000_000); text = r.text; if (!text) throw new Error(r.note || 'No readable text.'); it.isFlow = /"\$schema"\s*:\s*"[^"]*workflowdefinition|"triggers"\s*:\s*\{/i.test(text); }
      Object.assign(it, scanDocs(text));
    } catch (e) { it.err = e.message; }
    DSC.push(it);
  }
  dscRender();
}
function dscCard() {
  return `<div class="card" id="dsc" style="margin-bottom:16px"><h3 style="margin-top:0">📎 Find docs for this file</h3>
  <p class="small">Drop in a <b>flow export</b> (… → Export → Package (.zip)), flow code from <b>Peek code / Code view</b> saved as .json or .txt, an SOP or how-to, or an error log. It lists the Microsoft Learn pages and glossary terms that apply, and flags anything <b>premium</b> or worth checking in the DoD cloud. Scanned in this browser tab only. Nothing is saved or sent.</p>
  <div class="drop att" id="dscdrop"><div>📎 <b>Add files</b>: drop here or <label class="btn sm"><input type="file" id="dscfile" multiple hidden accept=".zip,.json,.txt,.log,.md,.csv,.pdf,.docx,.xlsx,.pptx">choose files</label></div></div>
  <div id="dscout">${DSC.map((it, i) => `<div class="att-item"><div class="att-h"><span>${it.isFlow ? '⚙️' : '📄'} <b>${esc(it.name)}</b>${it.flows.length ? ` <span class="small muted">flow: ${esc(it.flows.join(', '))}</span>` : ''}</span><button class="btn sm" data-act="dscrm" data-i="${i}">✕ Remove</button></div>
    ${it.err ? `<div class="note bad">${esc(it.err)}</div>` : !it.hits.length && !it.terms.length ? '<div class="small muted">Nothing Power Automate-related found in this file.</div>' : `
    ${it.hits.filter(h => h.flag === 'prem').map(h => `<div class="note bad">❌ <b>${esc(h.label)}</b> is premium. It will not run on a standard license. ${[...new Set([...h.docs, 'premium'])].map(docLink).join(' · ')}</div>`).join('')}
    ${it.hits.filter(h => h.flag === 'chk').map(h => `<div class="note">⚠ <b>${esc(h.label)}</b>: confirm it is available in your DoD tenant. ${h.docs.map(docLink).join(' · ')}</div>`).join('')}
    ${it.isFlow && !it.hits.some(h => h.flag === 'prem') ? '<div class="note info">✅ No premium connectors found in this flow.</div>' : ''}
    <table class="lg"><tr><th style="width:260px">Found</th><th>Read this</th></tr>${it.hits.filter(h => h.flag !== 'prem').map(h => `<tr><td>${esc(h.label)}</td><td>${[...new Set(h.docs)].map(docLink).join(' · ')}</td></tr>`).join('')}</table>
    ${it.terms.length ? `<div class="small" style="margin-top:6px"><b>Glossary:</b> ${it.terms.map(k => `<span title="${esc(GLOSSARY[k].d)}" class="tag">${esc(k)}</span>`).join(' ')}</div>` : ''}`}</div>`).join('')}</div></div>`;
}
function dscRender() { const el = $('#dsc'); if (!el) return; const d = document.createElement('div'); d.innerHTML = dscCard(); el.replaceWith(d.firstElementChild); }

/* ================= DOCS ================= */
function pageDocs() {
  const groups = { 'Start here': ['usgov', 'paLearn', 'designer', 'classicNew', 'trigger'], 'What you can use': ['connList', 'premium', 'scripts', 'copilotGov', 'padRegion'],
    'Connectors': ['sharepoint', 'getItems', 'excel', 'teams', 'outlook', 'groups', 'users', 'onenote', 'planner', 'onedrive', 'powerbi', 'forms', 'approvals', 'word'],
    'Building blocks': ['applyEach', 'condition', 'scopes', 'dataOps', 'variables', 'expr', 'pagination', 'copyPaste'], 'When it breaks': ['errors', 'errTrain', 'limits', 'exportImp'] };
  app().innerHTML = `<div class="page"><h1>Docs Library</h1><p class="lead">Every source this site cites, all official Microsoft Learn. Read these to learn it yourself.</p>
  ${dscCard()}
  <div class="grid3">${Object.entries(groups).map(([g, ids]) => `<div class="card"><h3 style="margin-top:0">${g}</h3><ul class="small" style="padding-left:18px;line-height:1.7">${ids.map(id => `<li>${docLink(id)}</li>`).join('')}</ul></div>`).join('')}</div>
  <div class="card" style="margin-top:16px"><h3 style="margin-top:0">Glossary</h3><table class="lg">${Object.entries(GLOSSARY).map(([k, v]) => `<tr><td style="width:160px"><b>${esc(k)}</b></td><td>${esc(v.d)}</td><td style="width:260px">${docLink(v.doc)}</td></tr>`).join('')}</table></div></div>`;
}

/* ================= events ================= */
document.addEventListener('click', async e => {
  const t = e.target.closest('[data-copy],[data-clip],[data-pkg],[data-view],[data-act],[data-recipe],[data-newtab],[data-ai],[data-wz],[data-wznav],[data-rmsrc],[data-gnav],[data-goto],[data-node],[data-tab],[data-err],[data-sb-add],[data-sb-rm],[data-recipe-link]');
  if (!t) return;
  const d = t.dataset;
  if (d.copy !== undefined) return copy(d.copy);
  if (d.pkg) { const p = PKG; if (!p || p.missing.length) return;
    const a = document.createElement('a'); a.href = URL.createObjectURL(zip(p.files)); a.download = `${p.name.replace(/[^\w]+/g, '-').replace(/^-|-$/g, '')}.zip`; a.click();
    return toast('Downloaded ✓ Now: My flows → Import → Import Package (Legacy)'); }
  if (d.clip) { const b = CLIP.find(x => x.id === d.clip); if (b) copy(b.json, 'Copied ✓ Now in Power Automate: + → Paste an action'); return; }
  if (d.recipeLink) { S.recipeId = d.recipeLink; S.view = 'preview'; S.wzStep = 0; save(); return; }
  if (d.view) { S.view = d.view; save(); return route(); }
  if (d.recipe) { S.recipeId = d.recipe; S.view = t.dataset.guide ? 'guided' : 'preview'; S.wzStep = 0; S.gstep = 0; S.sel = null; save(); return route(); }
  if (d.newtab) { S.newTab = d.newtab; save(); return route(); }
  if (d.ai) { S.aiMode = d.ai; save(); return route(); }
  if (d.wz) { S.wzStep = +d.wz; save(); return route(); }
  if (d.wznav) { S.wzStep += +d.wznav; save(); return route(); }
  if (d.rmsrc) { const r = currentRecipe(); rdata(r).sources.splice(+d.rmsrc, 1); save(); return route(); }
  if (d.gnav) { const r = currentRecipe(); S.gstep = Math.max(0, Math.min(r.steps.length - 1, S.gstep + +d.gnav)); if (+d.gnav > 0 && S.gstep === r.steps.length - 1 && t.textContent.includes('Finish')) toast('Flow built! 🎉'); save(); return route(); }
  if (d.goto) { S.gstep = +d.goto; save(); return route(); }
  if (d.tab && S.view === 'preview') { S.tab = d.tab; save(); return refreshPreview(currentRecipe()); }
  if (d.node && S.view === 'preview') { S.sel = d.node; S.tab = 'params'; save(); return refreshPreview(currentRecipe()); }
  if (d.err) { e.preventDefault(); const er = ERRORS.find(x => x.id === d.err); return showErrMatches([{ e: er }]); }
  if (d.sbAdd !== undefined) { S.sentence.actions.push(''); save(); return route(); }
  if (d.sbRm) { S.sentence.actions.splice(+d.sbRm, 1); save(); return route(); }
  const r = S.recipeId ? currentRecipe() : null;
  switch (d.act) {
    case 'change': S.recipeId = null; save(); return route();
    case 'upgclear': UPG = null; return route();
    case 'sop': { const w = window.open(URL.createObjectURL(new Blob([sopHTML(sopSpec(r, effInputs(r)))], { type: 'text/html' })), '_blank');
      if (!w) toast('Pop-up blocked: allow pop-ups for this site'); return; }
    case 'wbtpl': { let b; try { b = templateBlob({ cats: ($('#tplcats')?.value || '').split(',').filter(x => x.trim()).length ? $('#tplcats').value.split(',') : DEFAULT_CATS }); } catch (er) { return toast(er.message); }
      const a = document.createElement('a'); a.href = URL.createObjectURL(b); a.download = 'Master-Training-and-Events-TEMPLATE.xlsx'; a.click(); return toast('Downloaded ✓ Save it to SharePoint, then point the flow at it'); }
    case 'deps': S.deps = !S.deps; save(); return refreshPreview(r);
    case 'addsrc': rdata(r).sources.push({}); save(); return route();
    case 'copyrows': return copy(sourcesTSV(r));
    case 'print': return window.print();
    case 'lbcopy': return copy(LB_VIEW_JSON);
    case 'lbsample': LB = { rows: LB_SAMPLE.map(r => ({ ...r })), title: ($('#lbtitle')?.value || '').trim() || 'Sample Company (fake data)' }; return lbRender();
    case 'lbpaste': return lbLoad($('#lbpaste').value, ($('#lbtitle')?.value || '').trim());
    case 'mtcopy': return copy(['Title\tPosID\tLevel\tAuthGrade\tSort', ...MT.slots.map(r => [r.Title, r.PosID, r.Level, r.AuthGrade, r.Sort].join('\t'))].join('\n'));
    case 'mtclear': MT = null; LB = null; $('#mterr').innerHTML = ''; mtRender(); return lbRender();
    case 'lbclear': LB = null; $('#lbpaste').value = ''; $('#lbfile').value = ''; $('#lberr').innerHTML = ''; return lbRender();
    case 'lbprint': if (!LB) return toast('Load a chart first'); return window.print();
    case 'sheet': { const b = new Blob([buildSheet(r)], { type: 'text/plain' }); const a = document.createElement('a'); a.href = URL.createObjectURL(b); a.download = r.name.replace(/\W+/g, '-') + '-build-sheet.txt'; a.click(); return; }
    case 'guidedat': S.view = 'guided'; S.gstep = Math.max(0, +t.dataset.step || 0); S.sel = null; save(); return route();
    case 'resetsb': S.sentence = emptySentence(); save(); return route();
    case 'genflow': { S.recipeId = 'custom'; S.view = 'preview'; S.wzStep = 0; S.gstep = 0; S.sel = null; delete S.data.custom;
      const f = found(), r = sentenceToRecipe(S.sentence), filled = foundAnything(f) ? autoFill(r.inputs, rdata(r).inputs, f) : [];
      save(); route(); if (filled.length) toast(`Filled ${filled.length} field${filled.length > 1 ? 's' : ''} from your attachments. Check them (green). Others have suggestions.`); return; }
    case 'plain2blocks': {
      S.plain = $('#plain').value; save();
      const docs = attDocsText(), imgs = atts().filter(a => a.kind === 'image' && a.src);
      if (!S.plain.trim() && !docs && !imgs.length) return toast('Describe the flow or attach something first');
      let s = null; attSeen = [];
      if (S.aiMode === 'B') {
        if (atts().length && !($('#attc1')?.checked && $('#attc2')?.checked)) return toast('Tick both privacy boxes under the attachments first');
        t.disabled = true; t.textContent = imgs.length ? 'Reading pictures…' : 'Asking AI…';
        try {
          const res = await fetch('/api/ai', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ mode: 'blocks', text: S.plain, docs, images: imgs.slice(0, 3).map(burned) }) });
          const j = await res.json(); if (j.sentence) s = Object.assign(emptySentence(), j.sentence); attSeen = j.seen || [];
          if (imgs.length > 3) toast('Only the first 3 pictures were read');
          if (j.error) toast(j.error);
        } catch { toast('AI unavailable, so the offline matcher was used'); }
      } else if (imgs.length && !docs && !S.plain.trim()) return toast('Pictures need Mode B (AI). Or type a description.');
      S.sentence = s || matchPlain([S.plain, docs].filter(Boolean).join('\n')); S.newTab = 'sentence'; save(); return route();
    }
    case 'onuse': {
      const r = getRecipe('trainplan'); rdata(r).inputs.planCols = matchCols();
      S.recipeId = 'trainplan'; S.view = 'preview'; S.wzStep = 0; S.sel = 'tbl'; save(); toast('Columns set ✓');
      location.hash = '#/wizard'; return route();
    }
    case 'oncopy': return copy(matchCols().split(' · ').join('\n'));
    case 'onclear': ONT = { tables: [], pick: 0, map: [], err: '' }; return renderMatch();
    case 'otkplain': e.preventDefault(); S.recipeId = null; S.newTab = 'plain'; save(); location.hash = '#/wizard'; return route();
    case 'setexport': {
      const o = { app: 'nerd-helper', version: 1, exported: new Date().toISOString().slice(0, 16).replace('T', ' '), data: S.data, sentence: S.sentence, plain: S.plain, aiMode: S.aiMode };
      const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify(o, null, 1)], { type: 'application/json' }));
      a.download = `nerd-helper-settings-${new Date().toISOString().slice(0, 10)}.json`; a.click(); return toast('Exported ✓');
    }
    case 'setmerge': case 'setreplace': {
      if (!IMP || IMP.err) return;
      if (d.act === 'setreplace' && !confirm('Replace all recipe values on this computer with the file?')) return;
      const x = IMP.data;
      S.data = d.act === 'setreplace' ? x.data : Object.assign({}, S.data, x.data);
      if (x.sentence) S.sentence = x.sentence; if (x.plain !== undefined) S.plain = x.plain; if (x.aiMode) S.aiMode = x.aiMode;
      save(); IMP = null; toast('Settings imported ✓'); return route();
    }
    case 'dscrm': DSC.splice(+d.i, 1); return dscRender();
    case 'otkrm': OTK.splice(+d.i, 1); return otkRender();
    case 'otkuse': { const it = OTK[+d.f]; return otkUse(d.a, it, it.tables[+d.t], d.k); }
    case 'attrm': atts().splice(+d.i, 1); return renderAtt();
    case 'attundo': { const a = atts()[+d.i]; a.rects.pop(); return drawAtt(); }
    case 'undo': redactRects.pop(); return drawRedact();
    case 'clearimg': redactImg = null; redactRects = []; return route();
  }
});

document.addEventListener('input', e => {
  const t = e.target, d = t.dataset;
  if (d.inp || d.sf) {
    const r = currentRecipe(), rd = rdata(r);
    if (d.inp) rd.inputs[d.inp] = t.value; else rd.sources[+d.src][d.sf] = t.value;
    const def = d.inp ? r.inputs.find(i => i.id === d.inp) : r.srcFields.find(f => f.id === d.sf);
    t.className = inputClass(def, t.value);
    save(); refreshPreview(r);
    if (t.tagName === 'SELECT') route();
    return;
  }
  if (d.mt !== undefined && MT) { const r = MT.slots[+d.mt]; r[d.k] = d.k === 'Level' ? Math.max(0, parseInt(t.value, 10) || 0) : t.value; if (d.k === 'Level') t.style.marginLeft = r.Level * 10 + 'px'; return mtChart(); }
  if (d.atttxt !== undefined) { atts()[+d.atttxt].text = t.value; if (onErrors()) errAttChanged(); else { const fb = $('#attfound'); if (fb) fb.innerHTML = foundHTML(); } return; }
  if (t.id === 'errtxt') { t.className = 'ta ' + (t.value ? 'st-user' : ''); return errAttChanged(); }
  if (d.sb) {
    const s = S.sentence;
    if (d.sb === 'loop') s.loop = t.checked;
    else if (d.sb.startsWith('act')) s.actions[+d.sb.slice(3)] = t.value;
    else s[d.sb] = t.value;
    save();
    if (t.tagName === 'SELECT' || t.type === 'checkbox') route();
    else { t.classList.toggle('st-user', !!t.value); const m = sentenceMissing(s); const b = $('[data-act="genflow"]'); if (b) { b.disabled = !!m.length; b.nextElementSibling.textContent = m.length ? 'Still needed: ' + m.join(', ') : 'Ready.'; } }
  }
});

document.addEventListener('change', e => {
  if (e.target.id === 'onfile' && e.target.files[0]) { const f = e.target.files[0]; e.target.value = ''; extractTables(f, kindOf(f)).then(setTables, er => { ONT = { tables: [], pick: 0, map: [], err: er.message }; }).then(renderMatch); return; }
  if (e.target.id === 'onpick') { pickTable(+e.target.value); return renderMatch(); }
  if (e.target.dataset.onmap !== undefined) { ONT.map[+e.target.dataset.onmap].f = e.target.value; return renderMatch(); }
  if (e.target.id === 'attfile') { addFiles([...e.target.files]); e.target.value = ''; return; }
  if (e.target.id === 'setfile' && e.target.files[0]) { setLoad(e.target.files[0]); e.target.value = ''; return; }
  if (e.target.id === 'dscfile') { dscAdd([...e.target.files]); e.target.value = ''; return; }
  if (e.target.id === 'upgfile' && e.target.files[0]) { const f = e.target.files[0]; e.target.value = '';
    readFlowIds(f).then(x => { UPG = { ...x, xi: 0, ci: 0, rid: S.recipeId }; upgPick(); if (!x.excel.length && !x.calendars.length && !x.onenote.length) UPG.err = 'No workbook, calendar or OneNote IDs found in that flow. The package keeps its placeholders.'; },
      er => { UPG = { err: er.message, excel: [], calendars: [], onenote: [] }; }).then(() => { route(); toast(UPG.err ? 'Could not use that export' : 'Read ✓ Download the package again'); }); return; }
  if (e.target.id === 'upgxl' || e.target.id === 'upgcal') { UPG[e.target.id === 'upgxl' ? 'xi' : 'ci'] = +e.target.value; upgPick(); return route(); }
  if (e.target.id === 'otkfile') { otkAdd([...e.target.files]); e.target.value = ''; return; }
  if (e.target.id === 'mtfile' && e.target.files[0]) { mtLoad(e.target.files[0]); e.target.value = ''; return; }
  if (e.target.id !== 'lbfile' || !e.target.files[0]) return;
  lbFile(e.target.files[0]);
});

document.addEventListener('paste', e => {
  if (e.target.closest && e.target.closest('#onpaste')) {
    e.preventDefault(); const html = e.clipboardData.getData('text/html'), txt = e.clipboardData.getData('text/plain');
    let t = html ? tablesFromHtml(html) : [];
    if (!t.length && txt) { const first = txt.split(/\r?\n/)[0]; t = [{ name: 'Pasted', headers: first.split(first.includes('\t') ? '\t' : ',').map(x => x.trim()) }]; }
    setTables(t); return renderMatch();
  }
  if (!$('#attdrop') || onErrors() || /INPUT|TEXTAREA/.test(document.activeElement.tagName) && !e.clipboardData.files.length) return;
  const files = [...e.clipboardData.files]; if (!files.length) return;
  e.preventDefault(); addFiles(files);
});
document.addEventListener('dragover', e => { const z = e.target.closest && e.target.closest('#attdrop, #ondrop, #mtdrop, #otkdrop, #dscdrop, #setdrop'); if (z) { e.preventDefault(); z.classList.add('over'); } });
document.addEventListener('dragleave', e => { const z = e.target.closest && e.target.closest('#attdrop, #ondrop, #mtdrop, #otkdrop, #dscdrop, #setdrop'); if (z) z.classList.remove('over'); });
document.addEventListener('drop', e => { const o = e.target.closest && e.target.closest('#setdrop'); if (o) { e.preventDefault(); o.classList.remove('over'); if (e.dataTransfer.files[0]) setLoad(e.dataTransfer.files[0]); } });
document.addEventListener('drop', e => { const o = e.target.closest && e.target.closest('#dscdrop'); if (o) { e.preventDefault(); o.classList.remove('over'); dscAdd([...e.dataTransfer.files]); } });
document.addEventListener('drop', e => { const o = e.target.closest && e.target.closest('#otkdrop'); if (o) { e.preventDefault(); o.classList.remove('over'); otkAdd([...e.dataTransfer.files]); } });
document.addEventListener('drop', e => { const o = e.target.closest && e.target.closest('#mtdrop'); if (o) { e.preventDefault(); o.classList.remove('over'); if (e.dataTransfer.files[0]) mtLoad(e.dataTransfer.files[0]); } });
document.addEventListener('drop', e => { const o = e.target.closest && e.target.closest('#ondrop'); if (o) { e.preventDefault(); o.classList.remove('over'); const f = e.dataTransfer.files[0]; if (f) extractTables(f, kindOf(f)).then(setTables, er => { ONT = { tables: [], pick: 0, map: [], err: er.message }; }).then(renderMatch); return; } });
document.addEventListener('drop', e => { const z = e.target.closest && e.target.closest('#attdrop'); if (!z) return; e.preventDefault(); z.classList.remove('over'); addFiles([...e.dataTransfer.files]); });

document.addEventListener('keydown', e => {
  if (!S.recipeId || (S.view !== 'guided' && S.view !== 'compact') || /INPUT|TEXTAREA|SELECT/.test(document.activeElement.tagName)) return;
  if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') { const r = currentRecipe(); S.gstep = Math.max(0, Math.min(r.steps.length - 1, S.gstep + (e.key === 'ArrowRight' ? 1 : -1))); save(); route(); }
});
window.addEventListener('resize', () => { if (S.view === 'guided' && S.recipeId) placeSpotlight(currentRecipe().steps[Math.min(S.gstep, currentRecipe().steps.length - 1)]); });

route();
