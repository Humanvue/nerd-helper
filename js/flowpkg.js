// EXPERIMENTAL "Download flow package": builds the .zip that Power Automate's
// My flows → Import → Import Package (Legacy) accepts: the whole flow
// (Recurrence trigger + Try + Catch) with your values filled in.
// Layout copied from real exported packages (pnp/powerautomate-samples):
//   manifest.json
//   Microsoft.Flow/flows/manifest.json
//   Microsoft.Flow/flows/<id>/definition.json | apisMap.json | connectionsMap.json
// Everything is built in this browser tab. Nothing is uploaded.
import { buildScopes } from './clip.js';

const CONNECTORS = {
  shared_sharepointonline: 'SharePoint', shared_office365: 'Office 365 Outlook',
  shared_excelonlinebusiness: 'Excel Online (Business)', shared_office365groups: 'Office 365 Groups',
  shared_office365users: 'Office 365 Users', shared_onenote: 'OneNote (Business)', shared_teams: 'Microsoft Teams',
};
const uuid = () => (crypto.randomUUID ? crypto.randomUUID()
  : '10000000-1000-4000-8000-100000000000'.replace(/[018]/g, c => (c ^ (crypto.getRandomValues(new Uint8Array(1))[0] & (15 >> (c / 4)))).toString(16)));
const list = s => String(s || '').split(',').map(x => x.trim()).filter(Boolean);

// The recipe's first card is always Recurrence: turn its fields into a trigger.
function recurrence(trg, R) {
  const F = id => { const f = (trg.fields || []).find(x => x.id === id); return f ? R(String(f.v)).trim() : ''; };
  const rec = { frequency: F('freq') || 'Day', interval: Number(F('int')) || 1 };
  if (F('tz')) rec.timeZone = F('tz');
  if (F('start')) rec.startTime = F('start');
  const schedule = {};
  if (F('hours')) schedule.hours = list(F('hours'));
  if (F('wd')) schedule.weekDays = list(F('wd'));
  if (F('mins')) schedule.minutes = list(F('mins')).map(Number);
  if (Object.keys(schedule).length) rec.schedule = schedule;
  return { Recurrence: { recurrence: rec, type: 'Recurrence' } };
}

// Picker values Power Automate checks while SAVING an import (it looks up the Excel
// table, calendar or notebook). Typed names fail that check ("drive id appears to be
// malformed"), so the package sends placeholder expressions instead: the check is
// skipped, the import saves, and you re-pick each dropdown once in the designer.
const PICKERS = {
  GetItems: { conn: 'shared_excelonlinebusiness', keys: ['source', 'drive', 'file', 'table'], what: 'Location, Document Library, File and Table' },
  V4CalendarPostItem: { keys: ['table'], fill: 'PICK-YOUR-CALENDAR', what: 'Calendar id' },
  V4CalendarPatchItem: { keys: ['table'], fill: 'PICK-YOUR-CALENDAR', what: 'Calendar id' },
  CalendarDeleteItem_V2: { keys: ['calendar'], fill: 'PICK-YOUR-CALENDAR', what: 'Calendar id' },
  GetPagesInSection: { keys: ['notebookKey', 'sectionId'], fill: { notebookKey: 'PICK-YOUR-NOTEBOOK', sectionId: 'PICK-YOUR-SECTION' }, what: 'Notebook Key and Notebook section' },
  CreatePageInSection: { keys: ['notebookKey', 'sectionId'], fill: { notebookKey: 'PICK-YOUR-NOTEBOOK', sectionId: 'PICK-YOUR-SECTION' }, what: 'Notebook Key and Notebook section' },
};
const asExpr = v => `@{'${String(v).replace(/'/g, "''")}'}`;
// Excel "List rows" with typed values: even placeholder expressions were looked up
// on save (tested in the DoD tenant, Dec 2026). So the package leaves the Excel card
// out and puts a same-named Compose in its place; expressions that read it still
// save. After import: delete it, add the real Excel card, give it the same name.
const XL_CARD = { GetItems: 'List rows present in a table', PatchItem: 'Update a row' };
function excelSwap(name, a) {
  const p = a.inputs.parameters || {}, op = a.inputs.host.operationId;
  const v = k => String(p[k] ?? '').replace(/^@\{'(.*)'\}$/, '$1');
  const title = name.replace(/_/g, ' ');
  const inputs = {
    REPLACE_THIS_CARD: `Delete this card. In its place add Excel Online (Business) → ${XL_CARD[op]}, rename it exactly “${title}”.`,
    Location: v('source'), Document_Library: v('drive'), File: v('file'), Table: v('table'),
  };
  if (op === 'PatchItem') {
    inputs.Key_Column = v('idColumn'); inputs.Key_Value = `(fx) ${String(p.id || '').replace(/^@/, '')}`;
    Object.keys(p).filter(k => k.startsWith('item/')).forEach(k => { inputs[k.slice(5)] = `(fx) ${String(p[k]).replace(/^@/, '')}`; });
  } else {
    inputs.Show_all = 'DateTime Format = ISO 8601' + (p.$orderby ? ` · Order By = ${p.$orderby}` : '');
    inputs.Settings = 'Pagination On, Threshold 5000';
  }
  return { type: 'Compose', inputs, runAfter: a.runAfter, description: 'Placeholder from the nerd helper: replace with the Excel card (see the inputs).' };
}
// real = IDs read from the user's own export ("Upgrade my export"): { excel: {source, drive, file, table}, calendar, notebookKey, sectionId }.
// Real IDs import and save fine (they are what the designer itself stores), so those cards need no placeholder.
const realKey = (rule, k) => (rule.what === 'Calendar id' ? 'calendar' : /^(notebookKey|sectionId)$/.test(k) ? k : null);
function placeholderPickers(actions, fixes = [], swaps = [], rootActs = actions, real = {}) {
  for (const [name, a] of Object.entries(actions || {})) {
    const h0 = a.inputs && a.inputs.host;
    if (h0 && h0.connectionName === 'shared_excelonlinebusiness' && XL_CARD[h0.operationId]
      && !['source', 'drive', 'file', 'table'].some(k => /^@(?!\{')/.test(String((a.inputs.parameters || {})[k] ?? '')))) {
      if (real.excel) { Object.assign(a.inputs.parameters, real.excel); continue; }   // fixed workbook card: use the user's real IDs
      actions[name] = excelSwap(name, a); swaps.push(name.replace(/_/g, ' '));
      // Deleting the placeholder clears every field that points at it (new designer, seen Dec 2026).
      const ref = new RegExp(`\\('${name}'\\)`); const users = [];
      (function scan(acts) { for (const [k, x] of Object.entries(acts || {})) {
        if (k !== name && ref.test(JSON.stringify(x.inputs || {}) + JSON.stringify(x.foreach || ''))) users.push([k.replace(/_/g, ' '), JSON.stringify(x.inputs || {}).match(/"(from|foreach)":"(@[^"]+)"/)]);
        scan(x.actions); if (x.else) scan(x.else.actions); } })(rootActs);
      users.forEach(([u, m]) => fixes.push(`${u}: deleting the placeholder clears its From. Re-enter it as an expression (fx): ${m ? m[2].replace(/^@/, '') : `outputs('${name}')?['body/value']`}`));
      fixes.push(h0.operationId === 'PatchItem'
        ? `${name.replace(/_/g, ' ')}: it imports as a placeholder card. Delete it, then + → Excel Online (Business) → Update a row in the same spot, rename it exactly “${name.replace(/_/g, ' ')}”, pick Location → Document Library → File → Table, then Key Column, Key Value and each column exactly as the placeholder card lists them (values marked (fx) go in as expressions).`
        : `${name.replace(/_/g, ' ')}: it imports as a placeholder card. Delete it, then + → Excel Online (Business) → List rows present in a table in the same spot, rename it exactly “${name.replace(/_/g, ' ')}”, and pick Location → Document Library → File → Table (the placeholder card lists your values). Show all → DateTime Format ISO 8601; Settings → Pagination On, 5000.`);
      continue;
    }
    const h = a.inputs && a.inputs.host, rule = h && PICKERS[h.operationId];
    if (rule && (!rule.conn || rule.conn === h.connectionName)) {
      const p = a.inputs.parameters || (a.inputs.parameters = {}); let changed = false;
      rule.keys.forEach(k => {
        const cur = p[k];
        if (typeof cur === 'string' && cur.startsWith('@')) return;              // already an expression
        const rk = realKey(rule, k); if (rk && real[rk]) { p[k] = real[rk]; return; }   // the user's own ID: nothing to re-pick
        const fill = cur ?? (typeof rule.fill === 'object' ? rule.fill[k] : rule.fill);
        if (fill !== undefined) { p[k] = asExpr(fill); changed = true; }
      });
      if (changed) fixes.push(`${name.replace(/_/g, ' ')}: pick ${rule.what} again from the dropdowns (they import as placeholders so the import can save).`);
    }
    placeholderPickers(a.actions, fixes, swaps, rootActs, real);
    if (a.else) placeholderPickers(a.else.actions, fixes, swaps, rootActs, real);
  }
  return fixes;
}

// Every connector the actions use (host.connectionName), in first-seen order.
function connectorsIn(obj, out = new Set()) {
  if (Array.isArray(obj)) obj.forEach(x => connectorsIn(x, out));
  else if (obj && typeof obj === 'object') {
    if (obj.host && obj.host.connectionName) out.add(obj.host.connectionName);
    Object.values(obj).forEach(x => connectorsIn(x, out));
  }
  return out;
}

// Returns { files: {path: text}, missing[], notes[], connectors[] } or null if the recipe can't be packaged.
export function flowPackage(r, inputs, now = new Date(), opts = {}) {
  const trg = r.nodes[0];
  if (r.guideOnly || !trg) return null;
  let s, missing, actions, triggers, swaps = [], pickFixes = [];
  if (r.buildFlow) {   // recipes with their own trigger and actions (e.g. Echelon Approval Chain)
    const b = r.buildFlow(inputs);
    s = { notes: b.notes || [] }; missing = b.missing || []; triggers = b.triggers;
    actions = JSON.parse(JSON.stringify(b.actions));
  } else {
    if (trg.search !== 'Recurrence') return null;
    s = buildScopes(r, inputs);
    if (!s.tryOp) return null;
    missing = [...new Set([...s.missing, ...s.catchMissing])];
    actions = JSON.parse(JSON.stringify({ Try: { ...s.tryOp, runAfter: {} }, Catch: s.catchScope }));
    pickFixes = placeholderPickers(actions, [], swaps, actions, opts.real || {});
    triggers = recurrence(trg, s.R);
  }
  const conns = [...connectorsIn(actions)];
  const flowId = uuid();
  const apiRes = {}, connRes = {}, refs = {};
  conns.forEach(c => {
    apiRes[c] = uuid(); connRes[c] = uuid();
    refs[c] = { connectionName: `${c.replace(/_/g, '-')}-${uuid()}`, source: 'Embedded', id: `/providers/Microsoft.PowerApps/apis/${c}`, tier: 'NotSpecified' };
  });
  const name = String(r.flowName || r.name).replace(/\{\{(\w+)\}\}/g, (m, k) => inputs[k] ?? m);

  const definition = {
    name: flowId, id: `/providers/Microsoft.Flow/flows/${flowId}`, type: 'Microsoft.Flow/flows',
    properties: {
      apiId: '/providers/Microsoft.PowerApps/apis/shared_logicflows',
      displayName: name,
      definition: {
        $schema: 'https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#',
        contentVersion: '1.0.0.0',
        parameters: { $connections: { defaultValue: {}, type: 'Object' }, $authentication: { defaultValue: {}, type: 'SecureObject' } },
        triggers,
        actions,
        outputs: {},
      },
      connectionReferences: refs,
      flowFailureAlertSubscribed: false,
    },
  };

  const resources = {
    [flowId]: { type: 'Microsoft.Flow/flows', suggestedCreationType: 'New', creationType: 'Existing, New, Update',
      details: { displayName: name }, configurableBy: 'User', hierarchy: 'Root',
      dependsOn: conns.flatMap(c => [apiRes[c], connRes[c]]) },
  };
  conns.forEach(c => {
    const details = { displayName: CONNECTORS[c] || c };
    resources[apiRes[c]] = { id: `/providers/Microsoft.PowerApps/apis/${c}`, name: c, type: 'Microsoft.PowerApps/apis',
      suggestedCreationType: 'Existing', details, configurableBy: 'System', hierarchy: 'Child', dependsOn: [] };
    resources[connRes[c]] = { type: 'Microsoft.PowerApps/apis/connections', suggestedCreationType: 'Existing', creationType: 'Existing',
      details, configurableBy: 'User', hierarchy: 'Child', dependsOn: [apiRes[c]] };
  });
  const manifest = {
    schema: '1.0',
    details: { displayName: name, description: `Built by Kurt's super cool nerd helper (${r.name} recipe).`,
      createdTime: now.toISOString(), packageTelemetryId: uuid(), creator: 'N/A', sourceEnvironment: '' },
    resources,
  };

  const dir = `Microsoft.Flow/flows/${flowId}`;
  const files = {
    [`${dir}/apisMap.json`]: JSON.stringify(Object.fromEntries(conns.map(c => [c, apiRes[c]]))),
    [`${dir}/connectionsMap.json`]: JSON.stringify(Object.fromEntries(conns.map(c => [c, connRes[c]]))),
    [`${dir}/definition.json`]: JSON.stringify(definition, null, 2),
    'Microsoft.Flow/flows/manifest.json': JSON.stringify({ packageSchemaVersion: '1.0', flowAssets: { assetPaths: [flowId] } }),
    'manifest.json': JSON.stringify(manifest),
  };
  // Package notes: the placeholder fixes replace the paste-time picker notes for the same cards.
  const covered = new Set(pickFixes.map(n => n.split(':')[0]));
  const real = opts.real || {};
  const realDone = n => (real.calendar && /Calendar id/.test(n)) || (real.excel && /Location, Library, File or Table/.test(n)) || (real.notebookKey && /Notebook/.test(n));
  const notes = [...pickFixes, ...s.notes.filter(n => !realDone(n) && (!/pick|dropdown/i.test(n) || ![...covered].some(c => n.includes(c))))];
  return { files, missing, notes, swaps, connectors: conns.map(c => CONNECTORS[c] || c), name, upgraded: !!(real.excel || real.calendar || real.notebookKey) };
}

/* ---------- tiny zip writer (stored, no compression) ---------- */
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };

export function zip(files, when = new Date()) {
  const enc = new TextEncoder();
  const time = (when.getHours() << 11) | (when.getMinutes() << 5) | (when.getSeconds() >> 1);
  const date = ((when.getFullYear() - 1980) << 9) | ((when.getMonth() + 1) << 5) | when.getDate();
  const parts = [], central = []; let offset = 0;
  for (const [path, text] of Object.entries(files)) {
    const name = enc.encode(path), data = enc.encode(text), crc = crc32(data);
    const lh = new DataView(new ArrayBuffer(30));
    [[0, 0x04034b50, 4], [4, 20, 2], [6, 0x0800, 2], [8, 0, 2], [10, time, 2], [12, date, 2], [14, crc, 4], [18, data.length, 4], [22, data.length, 4], [26, name.length, 2], [28, 0, 2]]
      .forEach(([o, v, n]) => (n === 4 ? lh.setUint32(o, v, true) : lh.setUint16(o, v, true)));
    const ch = new DataView(new ArrayBuffer(46));
    [[0, 0x02014b50, 4], [4, 20, 2], [6, 20, 2], [8, 0x0800, 2], [10, 0, 2], [12, time, 2], [14, date, 2], [16, crc, 4], [20, data.length, 4], [24, data.length, 4], [28, name.length, 2], [30, 0, 2], [32, 0, 2], [34, 0, 2], [36, 0, 2], [38, 0, 4], [42, offset, 4]]
      .forEach(([o, v, n]) => (n === 4 ? ch.setUint32(o, v, true) : ch.setUint16(o, v, true)));
    parts.push(new Uint8Array(lh.buffer), name, data);
    central.push(new Uint8Array(ch.buffer), name);
    offset += 30 + name.length + data.length;
  }
  const cdSize = central.reduce((a, b) => a + b.length, 0), count = Object.keys(files).length;
  const end = new DataView(new ArrayBuffer(22));
  [[0, 0x06054b50, 4], [4, 0, 2], [6, 0, 2], [8, count, 2], [10, count, 2], [12, cdSize, 4], [16, offset, 4], [20, 0, 2]]
    .forEach(([o, v, n]) => (n === 4 ? end.setUint32(o, v, true) : end.setUint16(o, v, true)));
  return new Blob([...parts, ...central, new Uint8Array(end.buffer)], { type: 'application/zip' });
}
