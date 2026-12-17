// One-page SOP for a flow: what it does, who owns it, where its pieces live,
// what to do day to day, and how to fix it. Built from the recipe and your Inputs,
// in this tab. Print it or save it as PDF.

const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const md = s => esc(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/\[\[v:(.+?)\]\]/g, '<code>$1</code>');
const fill = (s, inp) => String(s ?? '').replace(/\{\{(\w+)\}\}/g, (_, k) => inp[k] ?? '');

function schedule(trg, inp) {
  const F = id => fill(((trg?.fields || []).find(f => f.id === id) || {}).v, inp).trim();
  const freq = F('freq'), n = F('int') || '1', tz = F('tz');
  if (!freq) return 'Run by hand (button).';
  const unit = { Hour: 'hour', Day: 'day', Week: 'week', Month: 'month', Minute: 'minute' }[freq] || freq.toLowerCase();
  let s = n === '1' ? `Every ${unit}` : `Every ${n} ${unit}s`;
  if (F('wd')) s += ` on ${F('wd')}`;
  if (F('hours')) s += ` at ${F('hours').padStart(2, '0')}${(F('mins') || '0').padStart(2, '0')}`;
  if (F('start') && freq === 'Month') s += ` (same day as ${F('start').slice(0, 10)})`;
  return s + (tz ? ` · ${tz}` : '');
}
const walk = (nodes, out = [], depth = 0) => { (nodes || []).forEach(n => { out.push([n.title, depth, n.conn]); ['children', 'yes', 'no'].forEach(k => n[k] && n[k].length && walk(n[k], out, depth + 1)); (n.cases || []).forEach(c => walk(c.nodes, out, depth + 1)); }); return out; };

// recipe + inputs → SOP spec
export function sopSpec(r, inp0) {
  let inp = inp0;
  const inner = (r.nodes.find(n => n.id === 'try') || {}).children || r.nodes.slice(1);
  const ids = new Set((r.inputs || []).map(i => i.id));
  inp = Object.fromEntries(Object.entries(inp).filter(([k]) => ids.has(k) || /^(every|tz)$/.test(k)));
  const where = [];
  if (inp.site) where.push(['SharePoint / Teams site', inp.site]);
  if (inp.file) where.push(['Workbook', `${inp.lib ? inp.lib : ''}${inp.file}`]);
  if (inp.table) where.push(['Excel table', inp.table]);
  if (inp.calName) where.push(['Calendar', inp.calName]);
  if (inp.notebook) where.push(['OneNote', `${inp.notebook} → ${inp.section || ''}`]);
  if (inp.to) where.push(['Email goes to', inp.to]);
  if (inp.me) where.push(['Failure alerts go to', inp.me]);
  (r.sop?.where || []).forEach(([k, v]) => where.push([k, fill(v, inp)]));
  const conns = [...new Set(walk(inner).map(x => x[2]).filter(c => c && !/Control|Data Operation|Schedule/.test(c)))];
  return {
    title: fill(r.flowName || r.name, inp), purpose: r.summary, schedule: r.sop?.runs ? fill(r.sop.runs, inp) : schedule(r.nodes[0], inp), connectors: conns, where,
    steps: walk(inner).filter(([t]) => !/^(Try|Catch)$/.test(t)).map(([t, d]) => [t, d]),
    daily: (r.sop?.daily || []).map(x => fill(x, inp)), fix: [...(r.sop?.fix || []).map(x => fill(x, inp)), ...GENERIC_FIX], handover: GENERIC_HANDOVER,
  };
}
const GENERIC_FIX = [
  '**Failure email** (subject starts “Flow failed”): open the run link in it. The red step and its error say what broke.',
  'Paste the error into the nerd helper’s **Error Help** for the fix. Then **Resubmit** the run, or wait for the next scheduled run.',
  '**Connection** errors (“Invalid connection”, “Unauthorized”): My flows → the flow → **Edit** → open the red card → pick or re-sign in to the connection. CAC password changes can expire it.',
  '**Flow turned itself off** (no runs for a while): Power Automate turns off flows that keep failing, or whose owner left. Turn it on, then fix the first failed run.',
];
const GENERIC_HANDOVER = [
  'Add a **co-owner** now (flow → Share → add the backup person or the section’s group). Flows stop when their only owner leaves the unit.',
  'Keep a backup: flow → **… → Export → Package (.zip)** after every change. Store it next to this SOP.',
  'Leaving the unit: hand this sheet and the export to the new owner; they add themselves as owner and re-pick connections under their own account.',
];

export function sopHTML(spec, { owner = '', backup = '', date = new Date() } = {}) {
  const line = v => v ? esc(v) : '<span class="blank"></span>';
  const li = a => a.map(x => `<li>${md(x)}</li>`).join('');
  return `<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>SOP: ${esc(spec.title)}</title><style>
  @page { size: letter; margin: 0.5in; }
  body { font: 9.5pt/1.3 Calibri, Arial, sans-serif; color: #111; max-width: 7.5in; margin: 0 auto; }
  h1 { font-size: 16pt; margin: 0 0 2px; } h2 { font-size: 10.5pt; margin: 8px 0 3px; padding: 2px 6px; background: #e7f2ea; border-left: 4px solid #2e7d32; }
  .sub { color: #444; font-size: 9.5pt; margin-bottom: 6px; } table { border-collapse: collapse; width: 100%; }
  td { border: 1px solid #bbb; padding: 2px 6px; vertical-align: top; font-size: 9pt; } td.k { width: 1.7in; background: #f5f5f5; font-weight: 600; }
  ul, ol { margin: 2px 0 2px 18px; padding: 0; } li { margin: 0; } code { font: 9pt Consolas, monospace; background: #f3f3f3; padding: 0 2px; word-break: break-all; }
  .blank { display: inline-block; min-width: 2.4in; border-bottom: 1px solid #555; height: 1em; }
  .cols { display: grid; grid-template-columns: 1fr 1fr; gap: 0 14px; } .step { margin: 0 0 1px; padding-left: 16px; text-indent: -16px; } .step.d1 { margin-left: 16px; } .step.d2 { margin-left: 32px; }
  .foot { margin-top: 8px; font-size: 8.5pt; color: #555; border-top: 1px solid #ccc; padding-top: 3px; }
  @media print { .noprint { display: none; } }
  </style></head><body>
  <div class="noprint" style="background:#fff8d6;padding:6px;margin-bottom:8px;font-size:9.5pt">Print it, or <b>Ctrl+P → Save as PDF</b>. Fill the blank lines by hand or edit them here first (click a line).</div>
  <h1>🟩 SOP: ${esc(spec.title)}</h1>
  <div class="sub">Power Automate cloud flow · DoD environment (make.powerautomate.appsplatform.us) · Updated ${esc(date.toISOString().slice(0, 10))}</div>
  <table>
    <tr><td class="k">What it does</td><td>${md(spec.purpose)}</td></tr>
    <tr><td class="k">Runs</td><td>${esc(spec.schedule)}</td></tr>
    <tr><td class="k">Owner</td><td contenteditable>${line(owner)}</td></tr>
    <tr><td class="k">Backup / co-owner</td><td contenteditable>${line(backup)}</td></tr>
    ${spec.where.map(([k, v]) => `<tr><td class="k">${esc(k)}</td><td><code>${esc(v)}</code></td></tr>`).join('')}
    <tr><td class="k">Connections</td><td>${esc(spec.connectors.join(', ') || 'none')} (each runs as the owner’s account)</td></tr>
  </table>
  <div class="cols"><div>
    <h2>How it works</h2>${(() => { let k = 0; return spec.steps.map(([t, d]) => `<div class="step d${Math.min(d, 2)}">${d ? '–' : `${++k}.`} ${esc(t)}</div>`).join(''); })()}
    ${spec.daily.length ? `<h2>Day to day</h2><ul>${li(spec.daily)}</ul>` : ''}
  </div><div>
    <h2>When something breaks</h2><ul>${li(spec.fix)}</ul>
    <h2>Ownership &amp; hand-over</h2><ul>${li(spec.handover)}</ul>
  </div></div>
  <div class="foot">Made with Kurt's super cool nerd helper. No SSN, DoD ID or other PII belongs in this flow, its workbook or this sheet. Mark this page per your unit's CUI guidance if the locations above are sensitive.</div>
  </body></html>`;
}
