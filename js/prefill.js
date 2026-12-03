// Pre-fill from attachments: SharePoint links, document names, column headers
// and key columns, found in this browser tab only. Nothing is sent or saved
// (only what you choose to put in a field is kept, like anything you type).
// SSN / Social Security columns are never offered.

const SSN = /(^|[^a-z])(ssn|ssan)([^a-z]|$)|social ?sec/i;
const DOC_EXT = 'xlsx|xlsm|xls|csv|docx|doc|pptx|ppt|pdf|one';
const SP_START = /https?:\/\/[a-z0-9.-]+\.sharepoint(?:-mil)?\.(?:us|com)\//gi;
// Up to 5 words, no brackets, ending in a document extension.
const DOC_NAME = new RegExp(`(?:^|[\\s"'(\\[/\\\\:])([A-Za-z0-9][\\w&#+,.-]*(?: [\\w&#+,.-]+){0,4}\\.(?:${DOC_EXT}))(?=$|[\\s"')\\]?,;:]|\\.(?:\\s|$))`, 'gi');
// Links pasted from Teams/Outlook can hold raw spaces: keep going while the next word still looks like a path.
export function findSpUrls(text) {
  const out = []; let m; SP_START.lastIndex = 0;
  while ((m = SP_START.exec(text))) {
    let end = m.index + m[0].length;
    const tok = () => { const r = /^[^\s"'<>\]|]+/.exec(text.slice(end)); return r ? r[0] : ''; };
    end += tok().length;
    while (!text.slice(m.index, end).includes('?') && /^ [^\s"'<>\]|]/.test(text.slice(end, end + 2))) {
      const nxt = /^ ([^\s"'<>\]|]+)/.exec(text.slice(end))[1];
      if (!/[\/?]|\.[a-z]{2,4}(?:[?#]|[.,;:)]*$)/i.test(nxt)) break;
      end += 1 + nxt.length;
    }
    out.push(text.slice(m.index, end)); SP_START.lastIndex = end;
  }
  return out;
}
// Strongest first. Labels are what the card shows.
const KEYS = [
  [/^(dod ?id|dodid|edipi|dod id number|dod ?id ?#)$/, 'DoD ID'], [/ippsa/, 'IPPSA ID'], [/gcss/, 'GCSS ID'],
  [/^(employee ?id|emp ?id|person ?id|member ?id)$/, 'Person ID'], [/^(tasking ?(no|number|#)|task ?id|control ?(no|number|#))$/, 'Tasking number'],
  [/^(e-?mail|email address|upn|user principal name)$/, 'Email'], [/^(id|item ?id|unique ?id|key)$/, 'ID'],
];
const norm = h => String(h).toLowerCase().replace(/[_\s]+/g, ' ').trim();
const add = (arr, v) => { v = String(v || '').trim(); if (v && !arr.includes(v)) arr.push(v); };
const dec = s => { try { return decodeURIComponent(s); } catch { return s; } };

// One SharePoint URL → { site, list, lib, folder, file }
export function parseSpUrl(raw) {
  const url = String(raw).replace(/[.,;:!?)]+$/, '');
  let u; try { u = new URL(url); } catch { return null; }
  let path = dec(u.pathname).replace(/^\/:[a-z]:\/[a-z]\//i, '/');   // sharing links: /:x:/r/sites/...
  const idParam = u.searchParams.get('id') || u.searchParams.get('RootFolder');
  if (/\/forms\/[^/]+\.aspx$/i.test(path) && idParam) path = dec(idParam);   // library view with ?id=/sites/T/Shared Documents/Folder
  if (/^\/personal\//i.test(path)) return { personal: true };               // OneDrive, not a site
  const m = /^\/(sites|teams)\/([^/]+)/i.exec(path);
  const site = u.origin + (m ? m[0] : '');
  const out = { site };
  const rest = (m ? path.slice(m[0].length) : path).split('/').filter(Boolean);
  const fileParam = u.searchParams.get('file');
  if (/^_layouts$/i.test(rest[0] || '')) { if (fileParam) out.doc = dec(fileParam); return out; }
  if (!rest.length || /^(sitepages|pages|siteassets)$/i.test(rest[0])) return out;
  if (/^lists$/i.test(rest[0])) { if (rest[1]) out.list = rest[1]; return out; }
  out.lib = /^shared documents$/i.test(rest[0]) ? 'Documents' : rest[0];
  const segs = rest.slice(1).filter(s => !/^forms$/i.test(s) && !/\.aspx$/i.test(s));
  const last = segs[segs.length - 1];
  if (last && new RegExp(`\\.(${DOC_EXT})$`, 'i').test(last)) { out.file = '/' + segs.join('/'); out.doc = last; if (segs.length > 1) out.folder = '/' + segs.slice(0, -1).join('/'); }
  else if (segs.length) out.folder = '/' + segs.join('/');
  return out;
}

const STOP = new Set('a an the is are was in on at of to from for and or see use using update updates file files called named attached attachment enclosure encl annex tab per with into this that our your their my lives saved stored as'.split(' '));
// "Annex C is Taskings Matrix.xlsx" → "Taskings Matrix.xlsx"
function trimLead(name) { const w = name.split(' '); let i = -1; w.slice(0, -1).forEach((x, k) => { if (STOP.has(x.toLowerCase())) i = k; }); return w.slice(i + 1).join(' '); }

export function keyLabel(h) { const n = norm(h); if (SSN.test(n)) return null; const k = KEYS.find(([re]) => re.test(n)); return k ? k[1] : null; }

// atts: [{ name, kind, text?, tables?: [{ name, xlName, headers }] }]
export function scanAttachments(atts) {
  const f = { sites: [], lists: [], libs: [], folders: [], files: [], docs: [], tables: [], headers: [], keys: [], links: 0, ssnSkipped: false, onedrive: false };
  for (const a of atts || []) {
    if (a.bad) continue;
    if (a.kind && a.kind !== 'image') add(f.docs, a.name);
    let text = a.text || '';
    const urls = findSpUrls(text);
    urls.forEach(u => { text = text.replace(u, ' '); });
    text = text.replace(/https?:\/\/\S+/g, ' ');
    for (const raw of urls) {
      const p = parseSpUrl(raw); if (!p) continue;
      if (p.personal) { f.onedrive = true; continue; }
      f.links++; add(f.sites, p.site); add(f.lists, p.list); add(f.libs, p.lib); add(f.folders, p.folder); add(f.files, p.file); add(f.docs, p.doc);
    }
    for (const m of text.matchAll(DOC_NAME)) if (!/^https?/i.test(m[1])) add(f.docs, trimLead(m[1].trim()));
    for (const t of a.tables || []) {
      const hs = (t.headers || []).map(h => String(h).trim()).filter(Boolean);
      if (hs.some(h => SSN.test(h))) f.ssnSkipped = true;
      const clean = hs.filter(h => !SSN.test(h));
      if (!clean.length) continue;
      f.tables.push({ from: a.name, name: t.name, xlName: t.xlName || '', headers: clean });
      clean.forEach(h => add(f.headers, h));
    }
  }
  // Key columns, strongest kind first
  f.headers.map(h => [h, keyLabel(h)]).filter(([, k]) => k)
    .sort((x, y) => KEYS.findIndex(k => k[1] === x[1]) - KEYS.findIndex(k => k[1] === y[1]))
    .forEach(([h]) => add(f.keys, h));
  // Excel files named in the text/attachments, as a path guess when no link gave the folder
  f.docs.filter(d => /\.xls[xm]$/i.test(d)).forEach(d => { if (!f.files.some(p => p.endsWith('/' + d))) add(f.files, '/' + d); });
  return f;
}

export const foundAnything = f => !!(f && (f.sites.length || f.lists.length || f.libs.length || f.files.length || f.docs.length || f.headers.length));

// Suggestions for one field. key = draft field id (fid) or a recipe input / source field id.
export function suggest(f, key, label = '') {
  if (!f || !key) return [];
  const k = String(key), L = String(label).toLowerCase();
  const xl = f.tables.map(t => t.xlName).filter(Boolean);
  if (/^(site|loc|source)$/.test(k)) return f.sites;
  if (/list$/i.test(k) || k === 'list') return f.lists;
  if (/^(lib|drive)$/.test(k)) return f.libs;
  if (k === 'folder') return f.folders;
  if (/^(file|filePath)$/.test(k)) return f.files;
  if (k === 'table') return [...new Set(xl)];
  if (k === 'key' || k === 'colId') return f.keys.length ? [...f.keys, ...f.headers.filter(h => !f.keys.includes(h))] : f.headers;
  if (/^map_/.test(k)) { const want = k.slice(4); const kl = keyLabel(want);
    return [...f.headers].sort((a, b) => score(b, want, kl) - score(a, want, kl)); }
  if (/^col[A-Z]/.test(k) || /column/.test(L)) return f.headers;
  return [];
}
function score(h, want, kl) { const n = norm(h).replace(/ /g, ''), w = want.toLowerCase(); return (n === w ? 3 : 0) + (n.includes(w) || w.includes(n) ? 1 : 0) + (kl && keyLabel(h) === kl ? 2 : 0); }

// Draft (custom) inputs: fill blanks that have exactly one candidate. Returns [{ id, label, value }].
export function autoFill(inputs, current, f) {
  const done = [];
  for (const i of inputs || []) {
    if (String(current[i.id] ?? '').trim()) continue;
    const key = i.fid || i.id;
    if (/^map_|^col[A-Z]/.test(key) || key === 'key' && f.keys.length !== 1) continue;
    const s = key === 'key' ? f.keys : suggest(f, key, i.label);
    if (s.length === 1) { current[i.id] = s[0]; done.push({ id: i.id, label: i.label, value: s[0] }); }
  }
  return done;
}
