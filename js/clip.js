// EXPERIMENTAL "Copy actions": builds the JSON the new Power Automate designer
// puts on the clipboard when you copy a Scope (mslaNode / isScopeNode), so a
// whole box of actions can be pasted with + → "Paste an action".
// Format taken from the open-source designer (Azure/LogicAppsUX, copypaste.ts).
import { ALERT, TZ_LABEL } from './recipes.js';

const API = c => ({ apiId: `/providers/Microsoft.PowerApps/apis/${c}`, connectionName: c });
const ex = e => '@' + String(e).replace(/^@/, '');          // whole-value expression
const after = prev => (prev ? { [prev]: ['Succeeded'] } : {});

// Chain a list of [name, def] so each runs after the one before.
function chain(list) {
  const out = {}; let prev = null;
  list.forEach(([name, def]) => { out[name] = { ...def, runAfter: after(prev) }; prev = name; });
  return out;
}
// "Key = expr · Key = expr" → [{header, value}]
function cols(str) {
  return str.split(' · ').map(p => { const i = p.indexOf(' = '); return { header: p.slice(0, i).trim(), value: ex(p.slice(i + 3).trim()) }; });
}
const compose = e => ({ type: 'Compose', inputs: ex(e) });
const query = (from, where) => ({ type: 'Query', inputs: { from: ex(from), where: ex(where) } });
const table = (from, c) => ({ type: 'Table', inputs: { from: ex(from), format: 'HTML', columns: cols(c) } });
const ifTrue = (left, yes) => ({ type: 'If', expression: { and: [{ equals: [ex(left), true] }] }, actions: chain(yes), else: { actions: {} } });
const ifGt0 = (left, yes) => ({ type: 'If', expression: { and: [{ greater: [ex(left), 0] }] }, actions: chain(yes), else: { actions: {} } });
const mail = p => ({ type: 'OpenApiConnection', inputs: { host: { ...API('shared_office365'), operationId: 'SendEmailV2' }, parameters: p, authentication: "@parameters('$authentication')" } });
const scope = (actions, runAfter = {}) => ({ type: 'Scope', actions: chain(actions), runAfter });
const payload = (nodeId, op) => JSON.stringify({ nodeId, serializedOperation: op, allConnectionData: {}, staticResults: {}, isScopeNode: true, mslaNode: true });

// Replace {{vars}}. Blank optional inputs become ''; blank required ones are reported.
function filler(r, inputs) {
  const defs = Object.fromEntries((r.inputs || []).map(i => [i.id, i]));
  const missing = new Set();
  const sub = (str, depth = 0) => str.replace(/\{\{(\w+)\}\}/g, (m, k) => {
    let v = String(inputs[k] ?? '').trim();
    if (v.includes('{{') && depth < 2) v = sub(v, depth + 1);
    if (!v && defs[k]?.req) { missing.add(defs[k].label); return `‹${defs[k].label}›`; }
    return v;
  });
  const R = v => typeof v === 'string' ? sub(v)
    : Array.isArray(v) ? v.map(R)
    : v && typeof v === 'object' ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, R(x)])) : v;
  return { R, missing };
}

function catchOp() {
  return scope([
    ['Failed_steps', query("result('Try')", ALERT.failC)],
    ['Run_link', compose(ALERT.runLink)],
    ['Send_failure_alert', mail({ 'emailMessage/To': '{{me}}', 'emailMessage/Subject': ALERT.subj, 'emailMessage/Body': ALERT.body, 'emailMessage/Importance': 'High' })],
    ['Terminate', { type: 'Terminate', inputs: { runStatus: 'Failed', runError: { code: 'TryFailed', message: ALERT.termMsg } } }],
  ], { Try: ['Failed', 'TimedOut'] });
}

function suspenseTry(c, inputs) {
  const P = "items('For_each_person')";
  const remindMail = { 'emailMessage/To': ex(c.to), 'emailMessage/Subject': "Suspense reminder: @{length(body('Their_taskings'))} open tasking(s)",
    'emailMessage/Body': "@{if(equals('{{test}}', 'Yes'), concat('<p><b>TEST MODE</b>, would go to ', " + P + ", '</p>'), '')}<p>Your open taskings from the {{taskList}} tracker:</p>@{replace(body('Their_table'), '<table>', '<table border=\"1\">')}<p>Done? Set Status to Complete on your section tracker and the reminders stop.</p>",
    'emailMessage/Importance': ex(c.imp) };
  const watchMail = { 'emailMessage/To': '{{me}}', 'emailMessage/Subject': "Suspense watch: @{length(body('Watch_list'))} overdue or due within {{leadDays}} day(s)",
    'emailMessage/Body': "@{replace(body('Watch_table'), '<table>', '<table border=\"1\">')}", 'emailMessage/Importance': 'Normal' };
  if (String(inputs.cc || '').trim()) watchMail['emailMessage/Cc'] = '{{cc}}';
  return scope([
    ['Today', compose(c.today)],
    ['Get_taskings_due_soon', { type: 'OpenApiConnection', inputs: { host: { ...API('shared_sharepointonline'), operationId: 'GetItems' },
      parameters: { dataset: '{{site}}', table: '{{taskList}}', '$filter': c.odata, '$orderby': 'Suspense asc', '$top': 5000 }, authentication: "@parameters('$authentication')" } }],
    ['Open_only', query("outputs('Get_taskings_due_soon')?['body/value']", c.openC)],
    ['Due_list', { type: 'Select', inputs: { from: "@body('Open_only')", select: {
      Task: "@item()?['Title']", Section: "@item()?['Section']", Email: ex(c.email), Due: "@convertFromUtc(item()?['Suspense'], '{{tz}}', 'ddd dd MMM')",
      Days: ex(c.days), Status: "@item()?['Status']", Link: "@item()?['DocLink']" } } }],
    ['Emails', { type: 'Select', inputs: { from: "@body('Due_list')", select: "@item()?['Email']" } }],
    ['People', compose("union(body('Emails'), body('Emails'))")],
    ['For_each_person', { type: 'Foreach', foreach: "@outputs('People')", actions: chain([
      ['Their_taskings', query("body('Due_list')", c.theirsC)],
      ['Hits_today', query("body('Their_taskings')", c.hitsC)],
      ['Remind', ifTrue(c.remind, [['Their_table', table("body('Their_taskings')", c.cols)], ['Send_reminder', mail(remindMail)]])],
    ]) }],
    ['Watch_list', query("body('Due_list')", c.watchC)],
    ['Anything_to_watch', ifGt0("length(body('Watch_list'))", [['Watch_table', table("body('Watch_list')", c.watchCols)], ['Send_watch_list', mail(watchMail)]])],
  ]);
}


/* ---------- Generic: turn a recipe's node tree into a Try scope ---------- */
// Operation IDs and parameter keys checked against learn.microsoft.com/connectors (Dec 2026).
const OPS = {
  'Get items': ['shared_sharepointonline', 'GetItems'], 'Create item': ['shared_sharepointonline', 'PostItem'],
  'Update item': ['shared_sharepointonline', 'PatchItem'], 'Delete item': ['shared_sharepointonline', 'DeleteItem'],
  'List rows present in a table': ['shared_excelonlinebusiness', 'GetItems'], 'Update a row': ['shared_excelonlinebusiness', 'PatchItem'],
  'Send an email (V2)': ['shared_office365', 'SendEmailV2'], 'Create event (V4)': ['shared_office365', 'V4CalendarPostItem'],
  'Update event (V4)': ['shared_office365', 'V4CalendarPatchItem'], 'Delete event (V2)': ['shared_office365', 'CalendarDeleteItem_V2'],
  'List group members': ['shared_office365groups', 'ListGroupMembers'], 'Add member to group': ['shared_office365groups', 'AddMemberToGroup'],
  'Remove member from group': ['shared_office365groups', 'RemoveMemberFromGroup'], 'Search for users (V2)': ['shared_office365users', 'SearchUserV2'],
  'Get pages for a specific section': ['shared_onenote', 'GetPagesInSection'], 'Create page in a section': ['shared_onenote', 'CreatePageInSection'],
};
const OPFN = { 'is equal to': 'equals', 'is greater than': 'greater', 'is less than': 'less', 'is greater than or equal to': 'greaterOrEquals', 'is less than or equal to': 'lessOrEquals' };
const conn = (search, parameters) => { const [c, op] = OPS[search]; return { type: 'OpenApiConnection', inputs: { host: { ...API(c), operationId: op }, parameters, authentication: "@parameters('$authentication')" } }; };

function genericTry(r, R) {
  const notes = new Set(); let count = 0;
  const used = new Set();
  const nameOf = n => { let b = n.title.trim().replace(/[?<>%&\\/.:#]/g, '').trim().replace(/\s+/g, '_'); let x = b, i = 2; while (used.has(x)) x = `${b}_${i++}`; used.add(x); return x; };
  const sel = (function find(l) { for (const n of l) { if (n.id === 'sel' && n.fields.some(f => f.id.startsWith('sel_'))) return n; for (const k of ['children', 'yes', 'no']) { const m = n[k] && find(n[k]); if (m) return m; } } return null; })(r.nodes);
  const selKeys = sel ? sel.fields.filter(f => f.id.startsWith('sel_')).map(f => f.label.split('→').pop().trim()) : [];
  const masterCols = r.masterDef ? r.masterDef.cols : null;
  const mergeCols = () => {
    const REC = "items('For_each_record')";
    const out = {};
    selKeys.forEach(k => { const col = k === 'TaskName' ? 'Title' : k; if (!masterCols || masterCols.includes(col)) out['item/' + col] = `@${REC}?['${k}']`; });
    if (!out['item/Title']) out['item/Title'] = `@{${REC}?['LastName']}, @{${REC}?['FirstName']}`;
    return out;
  };
  const F = (n, id) => (n.fields || []).find(f => f.id === id);
  const raw = f => (f ? R(String(f.v)) : '');
  const val = f => { if (!f) return undefined; const v = raw(f); return (f.expr || f.token) ? ex(v) : v; };
  const lit = v => (v === 'true' ? true : v === 'false' ? false : /^-?\d+(\.\d+)?$/.test(String(v).trim()) ? Number(v) : v);

  function action(n) {
    count++;
    const T = n.search, has = id => F(n, id);
    switch (T) {
      case 'Compose': { let v = val(F(n, 'in')); if (!F(n, 'in').expr) { try { v = JSON.parse(v); } catch {} } return { type: 'Compose', inputs: v }; }
      case 'Filter array': return query(raw(F(n, 'from')), raw(F(n, 'cond')));
      case 'Select': return { type: 'Select', inputs: { from: ex(raw(F(n, 'from'))), select: has('map') ? val(F(n, 'map'))
        : Object.fromEntries(n.fields.filter(f => f.id.startsWith('sel_')).map(f => [f.label.split('→').pop().trim(), val(f)])) } };
      case 'Create HTML table': return table(raw(F(n, 'from')), raw(F(n, 'cols')));
      case 'For each': { const a = { type: 'Foreach', foreach: ex(raw(F(n, 'from'))), actions: list(n.children || []) };
        if ((n.settings || []).some(s => s.id === 'conc')) a.runtimeConfiguration = { concurrency: { repetitions: 1 } }; return a; }
      case 'Condition': { const op = F(n, 'op').v, fn = OPFN[op] || (op === 'is not equal to' ? 'equals' : null);
        const L = val(F(n, 'left')), rf = F(n, 'right'), Rv = rf.expr ? lit(raw(rf)) : lit(raw(rf));
        let c = { [fn]: [L, Rv] }; if (op === 'is not equal to') c = { not: c };
        return { type: 'If', expression: { and: [c] }, actions: list(n.yes || []), else: { actions: list(n.no || []) } }; }
      case 'Get items': { const p = { dataset: val(F(n, 'site')), table: val(F(n, 'list')) };
        if (has('filter')) p.$filter = val(F(n, 'filter')); if (has('order')) p.$orderby = val(F(n, 'order')); if (has('top')) p.$top = Number(raw(F(n, 'top')));
        return conn(T, p); }
      case 'List rows present in a table': { const p = { source: val(F(n, 'loc')), drive: val(F(n, 'lib')), file: val(F(n, 'file')), table: val(F(n, 'table')), dateTimeFormat: 'ISO 8601' };
        if (has('ord')) p.$orderby = raw(F(n, 'ord'));
        notes.add(`${n.title}: if Location, Library, File or Table shows an error, pick each one again from its dropdown.`);
        return { ...conn(T, p), runtimeConfiguration: { paginationPolicy: { minimumItemCount: 5000 } } }; }
      case 'Update a row': {   // Excel: key column + key value, then one item/<column> per field. Blank values are skipped by Excel.
        const p = { source: val(F(n, 'loc')), drive: val(F(n, 'lib')), file: val(F(n, 'file')), table: val(F(n, 'table')), idColumn: raw(F(n, 'keycol')), id: val(F(n, 'key')) };
        (n.fields || []).filter(f => /^c\d+$/.test(f.id)).forEach(f => { p['item/' + R(f.label)] = val(f); });
        return conn(T, p); }
      case 'Create item': case 'Update item': {
        const p = { dataset: val(F(n, 'site')), table: val(F(n, 'list')) };
        if (T === 'Update item') p.id = val(F(n, 'id'));
        (n.fields || []).forEach(f => {
          if (['site', 'list', 'id'].includes(f.id)) return;
          if (f.id === 'cols') { Object.assign(p, mergeCols()); return; }
          const cols = f.label.split('+').map(x => x.trim());
          cols.forEach(c => { p['item/' + c] = val(f); });
        });
        return conn(T, p); }
      case 'Delete item': return conn(T, { dataset: val(F(n, 'site')), table: val(F(n, 'list')), id: val(F(n, 'id')) });
      case 'Send an email (V2)': { const p = { 'emailMessage/To': val(F(n, 'to')), 'emailMessage/Subject': val(F(n, 'subj')), 'emailMessage/Body': val(F(n, 'body')) };
        if (has('cc') && raw(F(n, 'cc')).trim()) p['emailMessage/Cc'] = val(F(n, 'cc'));
        p['emailMessage/Importance'] = has('imp') ? val(F(n, 'imp')) : 'Normal'; return conn(T, p); }
      case 'Create event (V4)': case 'Update event (V4)': {
        const p = {}; if (T === 'Update event (V4)') p.id = val(F(n, 'id'));
        const map = { subj: 'subject', start: 'start', end: 'end', tz: 'timeZone', att: 'requiredAttendees', loc: 'location', body: 'body' };
        Object.entries(map).forEach(([id, k]) => { if (has(id)) p['item/' + k] = val(F(n, id)); });
        if (p['item/timeZone'] && TZ_LABEL[p['item/timeZone']]) p['item/timeZone'] = TZ_LABEL[p['item/timeZone']];
        if (has('rem')) p['item/reminderMinutesBeforeStart'] = val(F(n, 'rem'));
        if (has('remOn')) p['item/isReminderOn'] = val(F(n, 'remOn'));
        if (has('show')) p['item/showAs'] = val(F(n, 'show'));
        if (has('resp')) p['item/responseRequested'] = /^y/i.test(raw(F(n, 'resp')));
        notes.add(`${n.title}: pick your Calendar id (usually “Calendar”) from the dropdown.`);
        return conn(T, p); }
      case 'Delete event (V2)': notes.add(`${n.title}: pick your Calendar id from the dropdown.`); return conn(T, { event: val(F(n, 'id')) });
      case 'List group members': return conn(T, { groupId: val(F(n, 'gid')), $top: Number(raw(F(n, 'top'))) });
      case 'Add member to group': case 'Remove member from group': return conn(T, { groupId: val(F(n, 'gid')), userUpn: val(F(n, 'upn')) });
      case 'Search for users (V2)': return conn(T, { searchTerm: val(F(n, 'term')), top: Number(raw(F(n, 'top'))) });
      case 'Get pages for a specific section': notes.add(`${n.title} and Create page in a section: pick your Notebook and Section from the dropdowns (they can't be typed).`); return conn(T, {});
      case 'Create page in a section': return conn(T, { pageContent: val(F(n, 'body')) });
      default: notes.add(`${n.title}: add this card by hand (not supported by Copy yet).`);
        return { type: 'Compose', inputs: `Replace me with: ${T}` };
    }
  }
  function list(nodes) { return chain(nodes.map(n => [nameOf(n), action(n)])); }
  const tryNode = r.nodes.find(n => n.id === 'try');
  const op = { type: 'Scope', actions: list(tryNode.children), runAfter: {} };
  return { op, count, notes: [...notes] };
}

// Shared by Copy actions and the flow package: the filled-in Try and Catch scopes.
export function buildScopes(r, inputs) {
  const f = filler(r, inputs);
  let tryOp = null, count = 0, notes = [];
  if (r.id === 'suspense' && r.clipSrc) { tryOp = f.R(suspenseTry(r.clipSrc, inputs)); count = 16; }
  else if (r.nodes.some(n => n.id === 'try')) { const g = genericTry(r, f.R); tryOp = g.op; count = g.count; notes = g.notes; }
  const fc = filler(r, inputs); const catchScope = fc.R(catchOp());
  return { tryOp, catchScope, count, notes, missing: [...f.missing], catchMissing: [...fc.missing], R: f.R };
}

// Returns [{ id, title, what, json, missing[], notes[] }] for a recipe.
export function clipBlocks(r, inputs) {
  if (r.buildFlow) return [];   // whole-flow package only (no Try/Catch boxes)
  const s = buildScopes(r, inputs);
  const out = [];
  if (s.tryOp) out.push(r.id === 'suspense'
    ? { id: 'try', title: `Try box: the whole flow (${s.count} actions)`, what: 'Paste under the Recurrence trigger. Contains Today, Get items, the filters, the For each loop with the reminder email, and the watch list.', json: payload('Try', s.tryOp), missing: s.missing, notes: [] }
    : { id: 'try', title: `Try box: the whole flow (${s.count} actions)`, what: 'Paste under the trigger. Everything after the trigger, with your values filled in.', json: payload('Try', s.tryOp), missing: s.missing, notes: s.notes });
  out.push({ id: 'catch', title: 'Catch box: failure alert (4 actions)', what: 'Paste below the Try box (outside it). Emails you the failed step, the error and a run link, then marks the run Failed.', json: payload('Catch', s.catchScope), missing: s.catchMissing, notes: [] });
  return out;
}
