// Fake Power Automate designer, value-state coloring, legend, and dependency arrows.
import { DOCS, GLOSSARY } from './catalog.js';

export const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

// Resolve {{vars}}. Returns { text, state } where state is 'user' | 'auto' | 'req'.
export function resolve(tpl, inputs, labels = {}) {
  const s = String(tpl ?? '');
  const vars = [...s.matchAll(/\{\{(\w+)\}\}/g)].map(m => m[1]);
  if (!vars.length) return { text: s, state: 'auto' };
  let missing = false, allAuto = true;
  const text = s.replace(/\{\{(\w+)\}\}/g, (_, k) => {
    let v = (inputs[k] ?? '').toString().trim();
    if (v.includes('{{')) v = v.replace(/\{\{(\w+)\}\}/g, (m, k2) => (inputs[k2] ?? '').toString().trim() || m);
    if (!v) { missing = true; return `‹${labels[k] || k}›`; }
    if (!(inputs.__auto && inputs.__auto.has(k))) allAuto = false;
    return v;
  });
  return { text, state: missing ? 'req' : allAuto ? 'auto' : 'user' };
}

// Mini markup → HTML. [[v:x]] value chip w/ copy · [[t:term]] glossary · **b**
export function fmt(str, inputs, labels) {
  let h = esc(str);
  h = h.replace(/\[\[v:(.+?)\]\]/g, (_, raw) => {
    const r = resolve(raw.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"'), inputs, labels);
    const cls = r.state === 'req' ? 'req' : r.state === 'auto' ? 'auto' : '';
    return `<span class="type ${cls}">${esc(r.text)}</span>${r.state !== 'req' ? `<button class="cpy" data-copy="${esc(r.text)}" title="Copy">📋</button>` : ''}`;
  });
  h = h.replace(/\[\[t:(.+?)\]\]/g, (_, t) => {
    const g = GLOSSARY[t.toLowerCase()];
    return g ? `<span class="term" title="${esc(g.d)}" data-term="${esc(t.toLowerCase())}">${esc(t)}</span>` : esc(t);
  });
  h = h.replace(/\*\*(.+?)\*\*/g, '<b>$1</b>');
  return h;
}

export function docLink(id) {
  const d = DOCS[id];
  return d ? `<a href="${d.u}" target="_blank" rel="noopener">${esc(d.t)} ↗</a>` : '';
}

// Flatten node tree
export function allNodes(nodes, out = []) {
  nodes.forEach(n => { out.push(n); ['children', 'yes', 'no'].forEach(k => n[k] && allNodes(n[k], out)); (n.cases || []).forEach(c => allNodes(c.nodes, out)); });
  return out;
}

function fieldState(f, inputs, labels) {
  const r = resolve(f.v, inputs, labels);
  // A field that is pure literal and marked 'user' with no template is still user-supplied
  if (f.kind === 'user' && r.state === 'auto') r.state = 'user';
  return r;
}

function nodeHasMissing(n, inputs, labels) {
  return (n.fields || []).some(f => f.req && fieldState(f, inputs, labels).state === 'req');
}

function renderNodeList(list, o) {
  const parts = [];
  list.forEach((n, i) => {
    if (!o.visible(n)) return;
    if (parts.length) parts.push('<div class="line"></div><div class="plus">+</div><div class="line"></div>');
    parts.push(renderNode(n, o));
  });
  return parts.join('');
}

function renderNode(n, o) {
  const sel = o.sel === n.id ? ' sel' : '';
  const warn = nodeHasMissing(n, o.inputs, o.labels) ? '<span class="warnx" title="Required value missing">!</span>' : '';
  const head = `<div class="ic ${n.ic}">${esc(n.g)}</div><span>${esc(n.title)}</span>`;
  if (n.type === 'loop' || n.type === 'scope') {
    const inner = renderNodeList(n.children || [], o) || '<div class="node ghost">+ Add an action</div>';
    return `<div class="box"><div class="hd${sel}" data-node="${n.id}">${warn}${head}<span class="bdg">${n.badge}</span></div>${inner}</div>`;
  }
  if (n.type === 'cond') {
    const y = renderNodeList(n.yes || [], o) || '<div class="node ghost">+ Add an action</div>';
    const no = renderNodeList(n.no || [], o) || '<div class="node ghost">+ Add an action</div>';
    return `<div class="box"><div class="hd${sel}" data-node="${n.id}">${warn}${head}<span class="bdg">${n.badge}</span></div>
      <div class="branches"><div class="branch yes"><div class="bl">TRUE</div>${y}</div><div class="branch no"><div class="bl">FALSE</div>${no}</div></div></div>`;
  }
  if (n.type === 'switch') {   // Switch: one column per case
    const cols = (n.cases || []).map(c => `<div class="branch case"><div class="bl">${esc(c.label)}</div>${renderNodeList(c.nodes || [], o) || '<div class="node ghost">+ Add an action</div>'}</div>`).join('');
    return `<div class="box"><div class="hd${sel}" data-node="${n.id}">${warn}${head}<span class="bdg">${n.badge}</span></div><div class="branches">${cols}</div></div>`;
  }
  return `<div class="node${sel}" data-node="${n.id}">${warn}${head}<span class="bdg">${n.badge}</span></div>`;
}

function renderVal(f, nodeId, inputs, labels, badge) {
  const r = fieldState(f, inputs, labels);
  const cls = r.state === 'req' ? 'st-req' : r.state === 'auto' ? 'st-auto' : 'st-user';
  let inner;
  if (r.state === 'req') inner = `<i>Required: ${esc(r.text)}</i>`;
  else if (f.token) inner = `<span class="tok"><span class="mi">S</span>${esc(f.token)}</span>`;
  else if (f.expr) inner = `<span class="tok fx"><span class="mi">fx</span><span class="mono">${esc(r.text)}</span></span>`;
  else inner = esc(r.text);
  const copy = r.state !== 'req' ? `<button class="cp" data-copy="${esc(r.text)}">📋 copy</button>` : '';
  return `<div class="row" data-field="${nodeId}.${f.id}"><label>${esc(f.label)}${f.req ? ' <i>*</i>' : ''}</label>
    <div class="val ${cls}">${inner}${copy}</div>${f.why ? `<div class="why">${esc(f.why)}</div>` : ''}<span class="bdg">${badge}</span></div>`;
}

function renderPane(n, tab, inputs, labels) {
  if (!n) return `<div class="pane"><div class="pf muted small" style="padding:18px">Click a card on the canvas to see its fields.</div></div>`;
  const letters = 'abcdefghijklmnop';
  const fields = (tab === 'settings' ? (n.settings || []) : (n.fields || []));
  const rows = fields.map((f, i) => renderVal(f, n.id, inputs, labels, n.badge + (tab === 'settings' ? 's' : '') + (fields.length > 1 ? letters[i] : ''))).join('')
    || `<div class="muted small">No ${tab === 'settings' ? 'settings' : 'parameters'} to change on this card.</div>`;
  return `<div class="pane">
    <div class="ph"><div class="ic ${n.ic}">${esc(n.g)}</div><span class="t">${esc(n.title)}</span></div>
    <div class="tabs"><span data-tab="params" class="${tab !== 'settings' ? 'on' : ''}">Parameters</span><span data-tab="settings" class="${tab === 'settings' ? 'on' : ''}">Settings${n.settings ? ' ●' : ''}</span><span>Code view</span><span>About</span></div>
    <div class="pf">${rows}</div>
    ${n.gotcha ? `<div class="gotcha">⚠ <b>Gotcha:</b> ${esc(n.gotcha)}</div>` : ''}
    ${n.settings && tab !== 'settings' ? `<div class="gotcha set">⚙ <b>Settings tab ●</b> has changes too: ${esc(n.settings.map(s => s.label + ': ' + s.v).join(' · '))}</div>` : ''}
    ${n.doc ? `<div class="pf small">📘 ${docLink(n.doc)}</div>` : ''}
  </div>`;
}

function renderAddPane(search, pick, pickConn, icon) {
  return `<div class="pane addpanel"><div class="ph"><span class="t">Add an action</span></div>
    <div class="search">🔍 <span class="type">${esc(search)}</span></div>
    <div class="h">${esc(pickConn || 'Results')}</div>
    <div class="ri hit"><div class="ic ${icon || 'sp'}">${esc((pickConn || 'A')[0])}</div>${esc(pick)}</div>
    <div class="h">Other results</div>
    <div class="ri"><div class="ic ctl">•</div>${esc(search)} (other connector)</div>
    <div class="ri"><div class="ic ctl">•</div>Similar action</div></div>`;
}

// Main designer renderer. opts: { show:['id'|'all'], sel, panel:'params'|'settings'|'add', search, pick, pickConn, flowName, depsOn, compactTop }
export function renderDesigner(recipe, inputs, opts = {}) {
  const labels = Object.fromEntries((recipe.inputs || []).map(i => [i.id, i.label]));
  const show = opts.show || ['all'];
  const visible = n => show.includes('all') || show.includes(n.id) || (n.children || n.yes || n.no || n.cases ? allNodes([n]).some(c => show.includes(c.id)) : false);
  const o = { sel: opts.sel, inputs, labels, visible };
  const canvas = renderNodeList(recipe.nodes, o) || '<div class="node ghost">+ Add a trigger</div>';
  const selNode = allNodes(recipe.nodes).find(n => n.id === opts.sel);
  let pickIc = 'sp';
  if (opts.pickConn) { const m = allNodes(recipe.nodes).find(n => n.conn === opts.pickConn); if (m) pickIc = m.ic; }
  const pane = opts.panel === 'add' ? renderAddPane(opts.search, opts.pick, opts.pickConn, pickIc) : renderPane(selNode, opts.panel, inputs, labels);
  return `<div class="pa">
    <div class="pa-top"><div class="waffle">${'<i></i>'.repeat(9)}</div><b>Power Automate</b><span style="opacity:.6">|</span><span>${opts.guided ? 'what your screen should look like' : 'preview of what you\'ll build'}</span><span class="env">Environment: (default)</span></div>
    <div class="pa-cmd"><span>←</span><span class="name">${esc(opts.flowName || recipe.name + ' – Master')}</span>
      <span class="sp">${opts.guided ? '' : `<button class="depbtn ${opts.depsOn ? 'on' : ''}" data-act="deps">Show dependencies <span class="sw"></span></button>`}
      <span data-cmd="checker">Flow checker</span><span data-cmd="test">Test</span><span>Code view</span><span class="save" data-cmd="save">Save</span></span></div>
    <div class="pa-body"><div class="canvas"><div class="cv-in">${canvas}</div></div>${pane}</div></div>`;
}

// Legend: every field you change, numbered to match badges
export function renderLegend(recipe, inputs) {
  const labels = Object.fromEntries((recipe.inputs || []).map(i => [i.id, i.label]));
  const letters = 'abcdefghijklmnop';
  const rows = [];
  allNodes(recipe.nodes).forEach(n => {
    const grp = (list, sfx) => list.forEach((f, i) => {
      const r = fieldState(f, inputs, labels);
      const cls = r.state === 'req' ? 'st-req' : r.state === 'auto' ? 'st-auto' : 'st-user';
      rows.push(`<tr><td><span class="bdg">${n.badge}${sfx}${list.length > 1 ? letters[i] : ''}</span></td><td>${esc(n.title)} → ${esc(f.label)}${sfx ? ' <span class="tag">Settings</span>' : ''}</td>
        <td><span class="v ${cls}">${esc(r.state === 'req' ? 'Required: ' + r.text : r.text)}</span>${r.state !== 'req' ? ` <button class="cpy" data-copy="${esc(r.text)}">📋</button>` : ''}</td>
        <td>${esc(f.why || '')}</td><td>${n.doc ? docLink(n.doc) : ''}</td></tr>`);
    });
    grp(n.fields || [], '');
    grp(n.settings || [], 's');
  });
  return `<table class="lg"><tr><th style="width:56px">#</th><th style="width:240px">Card → Field</th><th>Enter</th><th style="width:28%">Why</th><th style="width:210px">Learn more</th></tr>${rows.join('')}</table>`;
}

// Dependency arrows. deps: [fromKey, toKey, label]; keys: 'in:id' (wizard input), 'n:node', 'f:node.field'
export function drawDeps(host, deps) {
  host.querySelectorAll('svg.deps').forEach(s => s.remove());
  const NS = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(NS, 'svg');
  svg.setAttribute('class', 'deps');
  svg.setAttribute('width', host.scrollWidth); svg.setAttribute('height', host.scrollHeight);
  svg.innerHTML = '<defs><marker id="ah" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto"><path d="M0,0L10,5L0,10z" fill="#5b2bd6"/></marker></defs>';
  host.appendChild(svg);
  const hr = host.getBoundingClientRect();
  const find = k => {
    const [t, v] = k.split(':');
    if (t === 'in') return host.querySelector(`[data-in="${v}"]`);
    if (t === 'n') return host.querySelector(`[data-node="${v}"]`);
    if (t === 'f') return host.querySelector(`[data-field="${v}"]`) || host.querySelector(`[data-node="${v.split('.')[0]}"]`);
  };
  deps.forEach(([a, b, label]) => {
    const ea = find(a), eb = find(b);
    if (!ea || !eb) return;
    const ra = ea.getBoundingClientRect(), rb = eb.getBoundingClientRect();
    const fromRight = rb.left > ra.right - 20;
    const p = { x: (fromRight ? ra.right : ra.left) - hr.left, y: ra.top + ra.height / 2 - hr.top };
    const q = { x: (fromRight ? rb.left : rb.left) - hr.left, y: rb.top + rb.height / 2 - hr.top };
    const sameCol = Math.abs(ra.left - rb.left) < 40;
    const dx = Math.max(60, Math.abs(q.x - p.x) / 2);
    const c1 = sameCol ? p.x - 70 : p.x + (fromRight ? dx : -dx);
    const c2 = sameCol ? q.x - 70 : q.x - (fromRight ? dx : -dx);
    const path = document.createElementNS(NS, 'path');
    path.setAttribute('d', `M${p.x},${p.y} C${c1},${p.y} ${c2},${q.y} ${q.x},${q.y}`);
    path.setAttribute('fill', 'none'); path.setAttribute('stroke', '#5b2bd6'); path.setAttribute('stroke-width', '2');
    if (a.startsWith('in:')) path.setAttribute('stroke-dasharray', '6 4');
    path.setAttribute('marker-end', 'url(#ah)');
    svg.appendChild(path);
    if (label) {
      const t = document.createElementNS(NS, 'text');
      t.setAttribute('class', 'deptag');
      t.setAttribute('x', p.x + (q.x - p.x) * 0.25 + (sameCol ? -60 : 0));
      t.setAttribute('y', p.y + (q.y - p.y) * 0.25 - 8);
      t.textContent = label;
      const bg = document.createElementNS(NS, 'rect');
      svg.appendChild(bg); svg.appendChild(t);
      const bb = t.getBBox();
      Object.entries({ x: bb.x - 4, y: bb.y - 2, width: bb.width + 8, height: bb.height + 4, rx: 4, fill: '#fff', stroke: '#c9b8f5' }).forEach(([k, v]) => bg.setAttribute(k, v));
    }
  });
}
