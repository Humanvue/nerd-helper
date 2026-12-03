// Read uploaded documents in the browser. Nothing here touches the network.
// Supports: .txt .csv .md .json, .docx, .xlsx, .pptx, .pdf (text-based), images.

const MAX_TEXT = 6000;

export function kindOf(file) {
  const n = file.name.toLowerCase();
  if (file.type.startsWith('image/') || /\.(png|jpe?g|gif|webp|bmp)$/.test(n)) return 'image';
  if (/\.(heic|heif)$/.test(n)) return 'heic';
  if (n.endsWith('.docx')) return 'docx';
  if (n.endsWith('.xlsx') || n.endsWith('.xlsm')) return 'xlsx';
  if (n.endsWith('.pptx')) return 'pptx';
  if (n.endsWith('.pdf')) return 'pdf';
  if (/\.(txt|csv|tsv|md|json|xml|html?)$/.test(n) || file.type.startsWith('text/')) return 'text';
  if (/\.(doc|xls|ppt)$/.test(n)) return 'legacy';
  return 'other';
}

/* ---------- tiny zip reader (Office files are zip archives) ---------- */
async function inflate(bytes, raw) {
  // Keeps whatever decompressed before an error (PDF streams often have trailing bytes).
  const r = new Blob([bytes]).stream().pipeThrough(new DecompressionStream(raw ? 'deflate-raw' : 'deflate')).getReader();
  const parts = []; let n = 0;
  try { for (;;) { const { done, value } = await r.read(); if (done) break; parts.push(value); n += value.length; } } catch { /* trailing junk */ }
  const out = new Uint8Array(n); let o = 0; parts.forEach(p => { out.set(p, o); o += p.length; }); return out;
}
async function unzip(buf, want) {
  const u8 = new Uint8Array(buf), dv = new DataView(buf), out = {};
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('Not a valid Office file.');
  let p = dv.getUint32(eocd + 16, true); const n = dv.getUint16(eocd + 10, true);
  const dec = new TextDecoder();
  for (let k = 0; k < n; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true), size = dv.getUint32(p + 20, true);
    const nl = dv.getUint16(p + 28, true), el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nl));
    p += 46 + nl + el + cl;
    if (!want(name)) continue;
    const start = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
    const data = u8.subarray(start, start + size);
    out[name] = dec.decode(method === 8 ? await inflate(data, true) : data);
  }
  return out;
}
const xml = s => new DOMParser().parseFromString(s, 'application/xml');
const byTag = (d, t) => [...d.getElementsByTagName(t)];
const num = s => +(s.match(/(\d+)\.xml$/) || [0, 0])[1];

async function readDocx(buf) {
  const f = await unzip(buf, n => n === 'word/document.xml');
  const d = xml(f['word/document.xml'] || '');
  return byTag(d, 'w:p').map(p => {
    const t = byTag(p, 'w:t').map(x => x.textContent).join('');
    const inCell = p.parentNode && p.parentNode.nodeName === 'w:tc';
    return inCell ? t + ' |' : t;
  }).join('\n').replace(/ \|\n(?=\S)/g, ' | ').replace(/\n{3,}/g, '\n\n');
}

async function readXlsx(buf) {
  const f = await unzip(buf, n => n === 'xl/sharedStrings.xml' || n === 'xl/workbook.xml' || /^xl\/worksheets\/sheet\d+\.xml$/.test(n) || /^xl\/tables\/table\d+\.xml$/.test(n));
  const ss = f['xl/sharedStrings.xml'] ? byTag(xml(f['xl/sharedStrings.xml']), 'si').map(si => byTag(si, 't').map(t => t.textContent).join('')) : [];
  const names = f['xl/workbook.xml'] ? byTag(xml(f['xl/workbook.xml']), 'sheet').map(s => s.getAttribute('name')) : [];
  const parts = [];
  Object.keys(f).filter(n => n.startsWith('xl/tables/')).sort((a, b) => num(a) - num(b)).forEach(n => {
    const t = xml(f[n]).documentElement;
    parts.push(`Excel table "${t.getAttribute('displayName') || t.getAttribute('name')}" (${t.getAttribute('ref')}) columns: ${byTag(xml(f[n]), 'tableColumn').map(c => c.getAttribute('name')).join(', ')}`);
  });
  Object.keys(f).filter(n => n.startsWith('xl/worksheets/')).sort((a, b) => num(a) - num(b)).slice(0, 5).forEach((n, i) => {
    const rows = byTag(xml(f[n]), 'row').slice(0, 15).map(r => byTag(r, 'c').map(c => {
      const v = c.getElementsByTagName('v')[0], t = c.getAttribute('t');
      if (t === 's' && v) return ss[+v.textContent] ?? '';
      if (t === 'inlineStr') return byTag(c, 't').map(x => x.textContent).join('');
      return v ? v.textContent : '';
    }).join(' | '));
    parts.push(`Sheet "${names[i] || i + 1}" (first rows):\n` + rows.join('\n'));
  });
  return parts.join('\n\n');
}

async function readPptx(buf) {
  const f = await unzip(buf, n => /^ppt\/slides\/slide\d+\.xml$/.test(n));
  return Object.keys(f).sort((a, b) => num(a) - num(b)).map((n, i) =>
    `Slide ${i + 1}: ` + byTag(xml(f[n]), 'a:p').map(p => byTag(p, 'a:t').map(t => t.textContent).join('')).filter(Boolean).join(' / ')).join('\n');
}

// Best-effort text from text-based PDFs (FlateDecode content streams, Tj/TJ operators).
async function readPdf(buf) {
  const u8 = new Uint8Array(buf);
  const bin = new TextDecoder('latin1').decode(u8);
  const out = [];
  const re = /stream\r?\n/g; let m;
  while ((m = re.exec(bin))) {
    const start = m.index + m[0].length, end = bin.indexOf('endstream', start);
    if (end < 0) break;
    const head = bin.slice(Math.max(0, m.index - 300), m.index);
    let s = '';
    try { s = /FlateDecode/.test(head) ? new TextDecoder('latin1').decode(await inflate(u8.subarray(start, end), false)) : (/\/Filter/.test(head) ? '' : bin.slice(start, end)); }
    catch { s = ''; }
    if (!/(Tj|TJ)/.test(s)) continue;
    const lines = [];
    s.split(/\n|(?=BT)/).forEach(line => {
      const strs = [...line.matchAll(/\(((?:\\.|[^\\)])*)\)/g)].map(x => x[1].replace(/\\([nrtbf()\\])/g, (_, c) => ({ n: '\n', r: '', t: '\t', b: '', f: '' }[c] ?? c)).replace(/\\(\d{1,3})/g, (_, o) => String.fromCharCode(parseInt(o, 8))));
      if (strs.length) lines.push(strs.join(''));
    });
    out.push(lines.join(' ').replace(/\s+/g, ' '));
    re.lastIndex = end;
  }
  return out.join('\n');
}

const readable = t => { const letters = (t.match(/[A-Za-z]/g) || []).length; return t.length > 20 && letters / t.length > 0.4; };

// Returns { text, note } for documents.
export async function extractText(file, kind) {
  if (file.size > 15 * 1024 * 1024) return { text: '', note: 'Too big (over 15 MB). Copy the important part into a smaller file.' };
  let text = '';
  if (kind === 'text') text = await file.text();
  else {
    const buf = await file.arrayBuffer();
    if (kind === 'docx') text = await readDocx(buf);
    else if (kind === 'xlsx') text = await readXlsx(buf);
    else if (kind === 'pptx') text = await readPptx(buf);
    else if (kind === 'pdf') {
      text = await readPdf(buf);
      if (!readable(text)) return { text: '', note: 'No readable text in this PDF (it is probably scanned). Screenshot the important page and attach it as a picture instead.' };
    }
  }
  text = text.trim();
  const note = text.length > MAX_TEXT ? `Long document: only the first ${MAX_TEXT.toLocaleString()} characters are used. Trim it to the part that describes the process.` : '';
  return { text: text.slice(0, MAX_TEXT), note };
}

// Load an image, downscaled so phone photos are not huge.
export function loadImage(file, max = 1600) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      const sc = Math.min(1, max / Math.max(img.width, img.height));
      const c = document.createElement('canvas'); c.width = Math.round(img.width * sc); c.height = Math.round(img.height * sc);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(img.src); res(c);
    };
    img.onerror = () => rej(new Error('This picture format cannot be opened in the browser.'));
    img.src = URL.createObjectURL(file);
  });
}

/* ---------- table headers only (for matching an existing OneNote page layout) ---------- */
const cellText = (row, cellTag, textTag) => byTag(row, cellTag).map(c => byTag(c, textTag).map(t => t.textContent).join('').trim());
const clean = arr => arr.map(h => h.replace(/\s+/g, ' ').trim());
// Header row of every table in an HTML string (clipboard paste from OneNote, .htm export).
export function tablesFromHtml(html) {
  const d = new DOMParser().parseFromString(html, 'text/html');
  return [...d.querySelectorAll('table')].map((t, i) => {
    const r = t.querySelector('tr'); return { name: `Table ${i + 1}`, headers: clean(r ? [...r.children].map(c => c.textContent) : []) };
  }).filter(t => t.headers.some(Boolean));
}
// Returns [{ name, headers }] or throws with a helpful message.
export async function extractTables(file, kind) {
  const n = file.name.toLowerCase();
  if (n.endsWith('.one') || n.endsWith('.onepkg')) throw new Error('OneNote files cannot be read in a browser. In OneNote, copy the table and paste it in the box below, or export the page as Word (.docx).');
  if (/\.(html?|mht)$/.test(n)) {
    let t = await file.text();
    if (n.endsWith('.mht')) t = t.replace(/=\r?\n/g, '').replace(/=([0-9A-F]{2})/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
    return tablesFromHtml(t);
  }
  if (kind === 'text') {
    const first = (await file.text()).replace(/^﻿/, '').split(/\r?\n/)[0] || '';
    return [{ name: file.name, headers: clean(first.split(first.includes('\t') ? '\t' : first.includes('|') ? '|' : ',').map(h => h.replace(/^"|"$/g, ''))).filter(Boolean) }];
  }
  const buf = await file.arrayBuffer();
  if (kind === 'docx') {
    const f = await unzip(buf, x => x === 'word/document.xml');
    return byTag(xml(f['word/document.xml'] || ''), 'w:tbl').map((t, i) => ({ name: `Table ${i + 1}`, headers: clean(cellText(byTag(t, 'w:tr')[0], 'w:tc', 'w:t')) }));
  }
  if (kind === 'pptx') {
    const f = await unzip(buf, x => /^ppt\/slides\/slide\d+\.xml$/.test(x)); const out = [];
    Object.keys(f).sort((a, b) => num(a) - num(b)).forEach((k, s) => byTag(xml(f[k]), 'a:tbl').forEach((t, i) => out.push({ name: `Slide ${s + 1} table ${i + 1}`, headers: clean(cellText(byTag(t, 'a:tr')[0], 'a:tc', 'a:t')) })));
    return out;
  }
  if (kind === 'xlsx') {
    const text = await readXlsx(buf), out = [];
    text.split('\n').forEach(l => { const m = /^Excel table "(.*)" \(.*\) columns: (.*)$/.exec(l); if (m) out.push({ name: `Excel table ${m[1]}`, headers: m[2].split(', ') }); });
    if (!out.length) text.split('\n\n').forEach(b => { const ls = b.split('\n'); if (ls[1]) out.push({ name: ls[0].replace(' (first rows):', ''), headers: ls[1].split(' | ') }); });
    return out;
  }
  if (kind === 'pdf') throw new Error('PDFs do not keep table structure. Export the page as Word (.docx), or copy the table in OneNote and paste it below.');
  throw new Error('Use Word (.docx), Excel, PowerPoint, CSV, an .mht/.htm export, or paste the table.');
}
