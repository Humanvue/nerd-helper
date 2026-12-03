// "Describe a new flow": sentence builder + plain-English matcher → generic recipe with guided steps.
import { CATALOG, AVAIL, findItem } from './catalog.js';
import { esc } from './designer.js';

export const emptySentence = () => ({ trigger: '', get: '', loop: false, condField: '', condOp: 'is equal to', condVal: '', actions: [''], name: '' });

// Keyword rules for the offline plain-English matcher
const RULES = [
  [/every (day|morning|week|monday)|daily|weekly|schedul|each morning/i, 'trigger', 'schedule'],
  [/(file|tracker|spreadsheet).*(drop|upload|add|creat|modif|updat|chang)|(drop|upload|updat).*(file|tracker|folder)/i, 'trigger', 'spFile'],
  [/new (item|row|entry) .*list|added to .*list/i, 'trigger', 'spItem'],
  [/email arriv|new email|when .*email/i, 'trigger', 'email'],
  [/form (response|submi)|forms/i, 'trigger', 'form'],
  [/button|manual|on demand|when i (click|press)/i, 'trigger', 'manual'],
  [/excel|spreadsheet|tracker|roster|workbook/i, 'get', 'excelRows'],
  [/sharepoint list|list items|from (the|a) list/i, 'get', 'spItems'],
  [/power ?bi|dataset|dataflow/i, 'get', 'pbiQuery'],
  [/calendar|events|meetings/i, 'get', 'events'],
  [/onenote/i, 'get', 'onenotePages'],
  [/\bteams\b|channel/i, 'act', 'teamsPost'],
  [/email|outlook|notify|remind/i, 'act', 'email'],
  [/master list|keep a list|log|track|combine|consolidat/i, 'act', 'spUpsert'],
  [/planner|task/i, 'act', 'planner'],
  [/calendar invite|create (an )?event|meeting invite/i, 'act', 'event'],
  [/onenote page|create .*page/i, 'act', 'onenotePage'],
  [/group|distro|distribution/i, 'act', 'groupAdd'],
  [/approv/i, 'act', 'approval'],
  [/pdf/i, 'act', 'pdf'],
  [/word template|fill .*word|memo|counseling/i, 'act', 'wordTpl'],
  [/extract|read .*(pdf|opord|fragord|word)/i, 'act', 'aiExtract'],
];

export function matchPlain(text) {
  const s = emptySentence();
  const acts = [];
  RULES.forEach(([re, slot, id]) => {
    if (!re.test(text)) return;
    if (slot === 'trigger' && !s.trigger) s.trigger = id;
    else if (slot === 'get' && !s.get) s.get = id;
    else if (slot === 'act' && !acts.includes(id)) acts.push(id);
  });
  const within = text.match(/(within|next|in the next)\s+(\d+|a|one|two|three|seven)\s*(day|week)/i);
  if (within || /overdue|due|suspense/i.test(text)) { s.loop = true; s.condField = 'Suspense'; s.condOp = 'is less than or equal to'; s.condVal = within ? `addDays(utcNow(), ${/week/i.test(within[3]) ? 7 : (parseInt(within[2]) || 7)})` : 'addDays(utcNow(), 7)'; }
  if (s.get && acts.length) s.loop = true;
  s.actions = acts.length ? acts : [''];
  return s;
}

function sel(name, list, val, ph) {
  const opts = list.map(x => `<option value="${x.id}" ${x.id === val ? 'selected' : ''}>${esc(x.label)}${x.avail === 'prem' ? ' (Premium)' : ''}</option>`).join('');
  return `<select class="chip ${val ? 'st-user' : 'st-req'}" data-sb="${name}"><option value="">${esc(ph)}</option>${opts}</select>`;
}
const av = id => { const it = findItem(id); if (!it) return ''; const a = AVAIL[it.avail]; return `<span class="av"><span class="tag ${a.cls}">${a.txt}</span></span>`; };

export function renderSentence(s) {
  const trig = findItem(s.trigger);
  let h = `<div class="sent">
    <div class="sl"><span class="kw">NAME</span><input class="chip ${s.name ? 'st-user' : 'st-req'}" data-sb="name" value="${esc(s.name)}" placeholder="Name this flow (e.g. Suspense reminders)" style="min-width:300px"></div>
    <div class="sl"><span class="kw">WHEN</span>${sel('trigger', CATALOG.triggers, s.trigger, 'pick what starts it…')}${s.trigger ? av(s.trigger) : ''}</div>
    <div class="sl"><span class="kw">GET</span>${sel('get', CATALOG.gets, s.get, '(optional) data to read…').replace('st-req', 'st-auto')}${s.get ? av(s.get) : ''}</div>
    <div class="sl"><span class="kw">FOR EACH</span><label class="small"><input type="checkbox" data-sb="loop" ${s.loop ? 'checked' : ''}> repeat the next steps for every row/item</label></div>`;
  if (s.loop) h += `<div class="sl"><span class="kw">ONLY IF</span>
      <input class="chip ${s.condField ? 'st-user' : 'st-auto'}" data-sb="condField" value="${esc(s.condField)}" placeholder="(optional) column, e.g. Status">
      <select class="chip st-auto" data-sb="condOp">${['is equal to', 'is not equal to', 'is less than or equal to', 'is greater than', 'contains'].map(o => `<option ${o === s.condOp ? 'selected' : ''}>${o}</option>`).join('')}</select>
      <input class="chip ${s.condVal ? 'st-user' : 'st-auto'}" data-sb="condVal" value="${esc(s.condVal)}" placeholder="value or expression"></div>`;
  s.actions.forEach((a, i) => {
    const it = findItem(a);
    h += `<div class="sl"><span class="kw">${i ? 'AND' : 'THEN'}</span>${sel('act' + i, CATALOG.actions, a, 'pick an action…')}${a ? av(a) : ''}${i ? `<button class="rm" data-sb-rm="${i}">✕ remove</button>` : ''}</div>`;
    if (it && it.avail === 'prem') h += `<div class="note bad" style="margin:0 0 8px">❌ ${esc(it.card)} needs a premium license. <b>Try instead:</b> ${esc(it.alt)}</div>`;
  });
  h += `<div class="sl"><button class="btn sm" data-sb-add>+ add another action</button></div></div>`;
  if (trig && trig.avail === 'chk') h += `<div class="note">⚠ ${esc(trig.conn)} is standard, but it is not in Microsoft's DoD connector list I could confirm. Check that it appears in your Power Automate before relying on it.</div>`;
  return h;
}

export function sentenceMissing(s) {
  const m = [];
  if (!s.name) m.push('name');
  if (!s.trigger) m.push('trigger');
  if (!s.actions.some(Boolean)) m.push('action');
  if ([s.trigger, s.get, ...s.actions].some(id => findItem(id)?.avail === 'prem')) m.push('premium');
  return m;
}

// Convert a sentence into a recipe object the designer + guided build understand.
export function sentenceToRecipe(s) {
  let badge = 0;
  const inputs = [];
  const node = (item, extra = {}) => {
    badge++;
    const fields = (item.fields || []).map(f => {
      if (f.kind === 'user') {
        const iid = `${item.id}_${f.id}_${badge}`;
        inputs.push({ id: iid, fid: f.id, label: `${item.card} → ${f.label}`, req: !f.opt, ph: f.ph });
        return { id: f.id, label: f.label, req: !f.opt, kind: 'user', v: `{{${iid}}}` };
      }
      return { id: f.id, label: f.label, kind: 'auto', v: f.v, expr: f.expr };
    });
    return { id: 'n' + badge, title: item.card, ic: item.ic, g: item.g, conn: item.conn, badge: String(badge), doc: item.doc, search: item.search, fields,
      settings: item.settings ? [{ id: 'set', label: 'Settings', kind: 'auto', v: item.settings }] : undefined, ...extra };
  };
  const trig = findItem(s.trigger);
  const nodes = [node(trig)];
  let getNode = null;
  if (s.get) { getNode = node(findItem(s.get)); nodes.push(getNode); }
  const actNodes = s.actions.filter(Boolean).map(a => node(findItem(a)));
  let body = actNodes;
  if (s.loop) {
    const loopId = 'n' + (++badge);
    const fromExpr = getNode ? `outputs('${getNode.title.replace(/ /g, '_')}')?['body/value']` : "triggerBody()";
    let inner = actNodes;
    if (s.condField) {
      const c = { id: 'n' + (++badge), title: 'Condition', type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', badge: String(badge), doc: 'condition', search: 'Condition',
        fields: [{ id: 'l', label: 'Choose a value', kind: 'auto', v: `items('For_each')?['${s.condField}']`, expr: true }, { id: 'op', label: 'Operator', kind: 'auto', v: s.condOp }, { id: 'r', label: 'Choose a value', kind: 'auto', v: s.condVal || "''", expr: true }],
        yes: actNodes, no: [] };
      inner = [c];
    }
    body = [{ id: loopId, title: 'For each', type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', badge: loopId.slice(1), doc: 'applyEach', search: 'For each',
      fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: fromExpr, expr: true }], children: inner }];
  }
  nodes.push(...body);

  // Generic guided steps
  const steps = [];
  const chapters = ['Create the flow', 'Build each step', 'Test & turn on'];
  steps.push({ ch: 0, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)', do: ['Go to [[v:https://make.powerautomate.appsplatform.us]]', 'Click **+ Create**'], doc: 'usgov' });
  const tile = trig.flowType === 'Scheduled cloud flow' ? 'scheduled' : trig.flowType === 'Instant cloud flow' ? 'instant' : 'automated';
  steps.push({ ch: 0, screen: 'pa-home', home: 'tiles', target: `[data-tile="${tile}"]`, title: `Pick “${trig.flowType}”`, text: 'The [[t:trigger]] you chose decides the flow type.', do: [`Click **${trig.flowType}**`] });
  steps.push({ ch: 0, screen: 'dlg', target: '[data-dlg="form"]', title: 'Name it and pick the trigger', do: [`Flow name: [[v:${s.name}]]`, trig.flowType === 'Scheduled cloud flow' ? 'Set how often it repeats' : `Search for and select [[v:${trig.search}]]`, 'Click **Create**'] });
  const all = [];
  const walk = list => list.forEach(n => { all.push(n); ['children', 'yes', 'no'].forEach(k => n[k] && walk(n[k])); });
  walk(nodes);
  const shown = [];
  all.forEach((n, i) => {
    shown.push(n.id);
    if (i > 0) steps.push({ ch: 1, screen: 'designer', show: shown.slice(0, -1), panel: 'add', search: n.search, pick: n.title, pickConn: n.conn, target: '.addpanel .search', title: `Add “${n.title}”`,
      do: [`Click **+** → **Add an action**`, `Search [[v:${n.search}]]`, `Pick **${n.title}** (${n.conn})`] });
    const ff = (n.fields || []);
    if (ff.length) steps.push({ ch: 1, screen: 'designer', show: [...shown], sel: n.id, panel: 'params', target: `[data-field="${n.id}.${ff[0].id}"]`, title: `Fill in “${n.title}”`,
      do: ff.map(f => `${f.label}: [[v:${f.v}]]`), doc: n.doc });
    if (n.settings) steps.push({ ch: 1, screen: 'designer', show: [...shown], sel: n.id, panel: 'settings', target: `[data-field="${n.id}.set"]`, title: 'Adjust settings', do: [n.settings[0].v] });
  });
  steps.push({ ch: 2, screen: 'designer', show: ['all'], target: '[data-cmd="checker"]', title: 'Save + Flow checker', do: ['Click **Save**', 'Open **Flow checker** and clear any errors'] });
  steps.push({ ch: 2, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'Test it', do: ['**Test → Manually → Run flow**'] });
  steps.push({ ch: 2, screen: 'run', target: '.runs tr.ok', title: 'Green run? Done.', do: ['Check the result where the flow writes', 'Turn the flow on'] });

  return { id: 'custom', name: s.name || 'My flow', icon: '🧩', summary: 'Built from your sentence.', inputs, srcFields: null, nodes, deps: [], chapters, steps, custom: true };
}
