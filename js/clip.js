// EXPERIMENTAL "Copy actions": builds the JSON the new Power Automate designer
// puts on the clipboard when you copy a Scope (mslaNode / isScopeNode), so a
// whole box of actions can be pasted with + → "Paste an action".
// Format taken from the open-source designer (Azure/LogicAppsUX, copypaste.ts).
import { ALERT } from './recipes.js';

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

// Returns [{ id, title, what, json, missing[] }] for a recipe.
export function clipBlocks(r, inputs) {
  const out = [];
  if (r.id === 'suspense' && r.clipSrc) {
    const f = filler(r, inputs); const op = f.R(suspenseTry(r.clipSrc, inputs));
    out.push({ id: 'try', title: 'Try box: the whole flow (16 actions)', what: 'Paste under the Recurrence trigger. Contains Today, Get items, the filters, the For each loop with the reminder email, and the watch list.', json: payload('Try', op), missing: [...f.missing] });
  }
  const f = filler(r, inputs); const op = f.R(catchOp());
  out.push({ id: 'catch', title: 'Catch box: failure alert (4 actions)', what: 'Paste below the Try box (outside it). Emails you the failed step, the error and a run link, then marks the run Failed.', json: payload('Catch', op), missing: [...f.missing] });
  return out;
}
