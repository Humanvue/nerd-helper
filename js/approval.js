// Echelon Approval Chain (email version): a SharePoint list item (for example a FIS OML
// nomination submitted through the list's form) is routed FTS POC → Company CDR →
// BN CDR → MSC/BDE CDR. Each approver gets an email with a link to the item and edit
// access to that one item. On the item they set Approver Decision (Approve / Deny),
// write an Approver Comment (required) and, to approve, pick the next approver in the
// next person column, then Save. The save triggers the flow, which checks the edit,
// moves the item on, swaps the item permissions and emails everyone who has touched it.
// Deny returns the item to the Soldier, who fixes it and sets Decision = Resubmit.
//
// Why email: in the Army DoD tenant (Dec 2026) the Teams card actions would not import
// (Post as only Flow bot / PVA; CreateChat and card parameter names differ from the public
// reference), so this uses SharePoint + Office 365 Outlook only. Item permissions are set
// with "Send an HTTP request to SharePoint" (ensureuser + addroleassignment), so the flow
// owner needs Manage Permissions (site owner / Full Control) on the list.
//
// Two flows: the routing flow (SharePoint trigger, event-driven, no waiting) and a small
// daily reminder flow (approvalRemindRecipe).

function numberNodes(nodes) { let nb = 0; const num = list => list.forEach(n => { n.badge = String(++nb); ['children', 'yes', 'no'].forEach(k => n[k] && num(n[k])); (n.cases || []).forEach(c => num(c.nodes)); }); num(nodes); }

const STATUS = { fts: 'Pending FTS POC', co: 'Pending CO CDR', bn: 'Pending BN CDR', msc: 'Pending MSC CDR', ok: 'Approved', back: 'Rejected' };
const DEC = { yes: 'Approve', no: 'Deny', re: 'Resubmit' };

// Person columns can be single or "Allow multiple selections" (then SharePoint sends an
// array). ONE() turns either shape (or blank) into the first person object, without
// selecting a property on an array, so both if() branches are always safe to evaluate.
const ONE = raw => `first(if(startsWith(string(${raw}), '['), json(string(${raw})), json(concat('[', string(${raw}), ']'))))`;

const AUTH = "@parameters('$authentication')";
const host = (conn, op) => ({ connectionName: conn, operationId: op, apiId: `/providers/Microsoft.PowerApps/apis/${conn}` });
function chain(list) {
  const out = {}; let prev = null;
  list.forEach(([name, a]) => { if (!('runAfter' in a)) a.runAfter = prev ? { [prev]: ['Succeeded'] } : {}; out[name] = a; prev = name; });
  return out;
}
const compose = v => ({ type: 'Compose', inputs: v });
const setvar = (n, v) => ({ type: 'SetVariable', inputs: { name: n, value: v } });
const initvar = (n, t, v) => ({ type: 'InitializeVariable', inputs: { variables: [{ name: n, type: t, value: v }] } });
const fv = (f, v) => ({ FieldName: f, FieldValue: v });
const iff = (expr, yes, no = {}) => ({ type: 'If', expression: expr, actions: yes, else: { actions: no } });

export function normalizeListId(s) {
  const t = decodeURIComponent(String(s || '')).trim();
  const m = /([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i.exec(t);
  return m ? m[1].toLowerCase() : '';
}

function common(inp) {
  const site = String(inp.site || '').trim().replace(/\/+$/, '');
  const listId = normalizeListId(inp.listId);
  const g2 = String(inp.g2 || '').trim().toLowerCase();
  const missing = [];
  if (!site) missing.push('SharePoint site URL');
  if (!listId) missing.push('List ID');
  if (!g2 && inp.needG2 !== false) missing.push('Mailbox that gets every status email');
  const C = {
    sm: inp.colSM || 'NominatedSM', fts: inp.colFTS || 'HomeUnitFTSPOC', co: inp.colCO || 'CompanyCDRApprover',
    bn: inp.colBN || 'BNCDRApprover', msc: inp.colMSC || 'MSCCDRApprover', status: inp.colStatus || 'ApprovalStatus',
    sent: inp.colSent || 'ApprovalSentFor', start: inp.colStart || 'LevelStartDate', hist: inp.colHist || 'ApprovalHistory',
    route: inp.colRoute || 'RouteNow', notify: inp.colNotify || 'NotifyList',
    dec: inp.colDecision || 'ApproverDecision', com: inp.colComment || 'ApproverComment',
    mscCh: inp.colMSCChoice || 'MSC', bnCh: inp.colBNChoice || 'BN',
  };
  const tz = inp.tz || 'Central Standard Time';
  const days = Math.max(1, parseInt(inp.remind, 10) || 7);
  const fmt = inp.dateFmt || 'M/d/yyyy h:mm tt';
  const stageMap = {
    [STATUS.fts]: { label: 'Home Unit FTS POC', approverCol: C.fts, nextStatus: STATUS.co, nextCol: C.co, nextField: 'Company CDR Approver', nextLabel: 'Company Commander or delegate', final: false, resubmit: false },
    [STATUS.co]: { label: 'Company Commander', approverCol: C.co, nextStatus: STATUS.bn, nextCol: C.bn, nextField: 'BN CDR Approver', nextLabel: 'Battalion Commander or delegate', final: false, resubmit: false },
    [STATUS.bn]: { label: 'Battalion Commander', approverCol: C.bn, nextStatus: STATUS.msc, nextCol: C.msc, nextField: 'MSC CDR Approver', nextLabel: 'MSC/BDE Commander or delegate', final: false, resubmit: false },
    [STATUS.msc]: { label: 'MSC/BDE Commander', approverCol: C.msc, nextStatus: STATUS.ok, nextCol: '', nextField: '', nextLabel: 'Complete - approved at all echelons', final: true, resubmit: false },
    [STATUS.back]: { label: 'Nominated SM', approverCol: C.sm, nextStatus: STATUS.fts, nextCol: C.fts, nextField: 'Home Unit FTS POC', nextLabel: 'Home Unit FTS POC', final: false, resubmit: true },
    [STATUS.ok]: { label: 'Approved', approverCol: '', nextStatus: '', nextCol: '', nextField: '', nextLabel: 'Complete - approved at all echelons', final: true, resubmit: false },
  };
  return { site, listId, g2, missing, C, tz, days, fmt, stageMap };
}

const spHttp = (method, uri, bodyExpr) => ({ type: 'OpenApiConnection', inputs: { host: host('shared_sharepointonline', 'HttpRequest'), parameters: {
  dataset: "@outputs('Settings')?['siteUrl']", 'parameters/method': method, 'parameters/uri': uri,
  'parameters/headers': { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' },
  ...(bodyExpr ? { 'parameters/body': bodyExpr } : {}) }, authentication: AUTH } });
const ITEM_URI = "_api/web/lists(guid'@{outputs('Settings')?['listId']}')/items(@{triggerOutputs()?['body/ID']})";
const email = (to, subject, html, cc) => {
  const p = { 'emailMessage/To': to, 'emailMessage/Subject': subject, 'emailMessage/Body': html, 'emailMessage/Importance': 'Normal' };
  if (cc) p['emailMessage/Cc'] = cc;
  return { type: 'OpenApiConnection', inputs: { host: host('shared_office365', 'SendEmailV2'), parameters: p, authentication: AUTH } };
};

/* ------------------------------------------------------------------ */
/* Routing flow                                                         */
/* ------------------------------------------------------------------ */
export function buildApprovalFlow(inp) {
  const { site, listId, g2, missing, C, tz, days, fmt, stageMap } = common(inp);
  const T = k => `triggerOutputs()?['body/${k}']`;
  const NOW_LOCAL = `formatDateTime(convertFromUtc(utcNow(),'${tz}'),'${fmt}')`;
  const STAMP = `formatDateTime(convertFromUtc(utcNow(),'${tz}'),'dd MMM yyyy HHmm')`;
  const NL = "decodeUriComponent('%0A')";
  const SM_NAME = `coalesce(${ONE(T(C.sm))}?['DisplayName'], ${T('Title')}, 'Soldier')`;
  const LINK = T('{Link}');
  const TO_ALL = "@{join(variables('varNotify'),';')}";
  const F = 'font-family:Segoe UI,Arial;';
  const SM_EMAIL = `toLower(coalesce(${ONE(T(C.sm))}?['Email'], ${T('Author/Email')}, ''))`;
  const P = 'p style="' + F + 'font-size:13px"';
  const PERSON = col => `toLower(coalesce(${ONE(`triggerOutputs()?['body']?[${col}]`)}?['Email'], ''))`;

  const statusHtml = (statusExpr, actionExpr, histExpr) =>
    `<p style="${F}font-size:14px"><b>Nomination status update</b></p>`
    + `<table style="${F}font-size:13px;border-collapse:collapse" cellpadding="6" border="1">`
    + `<tr><td><b>Soldier</b></td><td>@{${SM_NAME}}</td></tr>`
    + `<tr><td><b>Unit-Last Name</b></td><td>@{${T('Title')}}</td></tr>`
    + `<tr><td><b>MSC / BN</b></td><td>@{${T(C.mscCh + '/Value')}} / @{${T(C.bnCh + '/Value')}}</td></tr>`
    + `<tr><td><b>New status</b></td><td>@{${statusExpr}}</td></tr>`
    + `<tr><td><b>Action</b></td><td>@{${actionExpr}}</td></tr></table>`
    + `<${P}><a href="@{${LINK}}">Open the item in SharePoint</a></p>`
    + `<${P}><b>Approval history (newest first)</b><br>@{replace(${histExpr}, ${NL}, '<br>')}</p>`
    + `<p style="${F}font-size:11px;color:#666">Automated message from the approval flow. You get it because you are the nominee, the submitter, a prior approver, or the tracking mailbox.</p>`;
  const actionHtml = stageExpr =>
    `<p style="${F}font-size:14px"><b>Action required: nomination for @{${SM_NAME}}</b></p>`
    + `@{if(${stageExpr}?['resubmit'], `
    + `'<${P}>The nomination was returned for correction. Read the latest comment in Approval History, fix the item, then:</p><ol style="${F}font-size:13px"><li>Set <b>Approver Decision</b> to <b>${DEC.re}</b>.</li><li>Write an <b>Approver Comment</b> saying what you fixed (required).</li><li><b>Save</b>.</li></ol>', `
    + `concat('<${P}>You are the <b>', ${stageExpr}?['label'], '</b> for this nomination. Open the item, then:</p><ol style="${F}font-size:13px"><li>Set <b>Approver Decision</b> to <b>${DEC.yes}</b> or <b>${DEC.no}</b>.</li><li>Write an <b>Approver Comment</b> (required).</li>', `
    + `if(${stageExpr}?['final'], '', concat('<li>To approve: pick the next approver (', ${stageExpr}?['nextLabel'], ') in <b>', ${stageExpr}?['nextField'], '</b>.</li>')), '<li><b>Save</b>.</li></ol>'))}`
    + `<p style="${F}font-size:14px"><a href="@{${LINK}}">Open the nomination</a></p>`
    + `<p style="${F}font-size:11px;color:#666">You have edit access to this one item until you act. Change only the Approver fields; the flow updates the rest. A reminder comes every ${days} days until you act.</p>`;

  const ensure = (name, emailExpr) => [name, spHttp('POST', '_api/web/ensureuser', `@{string(json(concat('{"logonName":"i:0#.f|membership|', ${emailExpr}, '"}')))}`)];
  const grant = (prefix, emailExpr) => chain([
    ensure(`Ensure_${prefix}`, emailExpr),
    [`Grant_${prefix}`, spHttp('POST', `${ITEM_URI}/roleassignments/addroleassignment(principalid=@{body('Ensure_${prefix}')?['Id']},roledefid=@{body('Get_Contribute_Role')?['Id']})`)],
  ]);

  /* ---- decision branch ---- */
  const problem = `if(equals(outputs('Stage')?['approverCol'], ''), concat('This nomination is ', outputs('Status_Text'), '. Nothing is waiting on a decision.'), `
    + `if(not(contains(outputs('Allowed_Editors'), outputs('Editor_Email'))), concat('Only ', join(outputs('Allowed_Editors'), ' or '), ' can act on this step right now. Your change to Approver Decision was not used.'), `
    + `if(equals(outputs('Comment_Text'), ''), 'An Approver Comment is required. Write one and save again.', `
    + `if(outputs('Stage')?['resubmit'], if(equals(outputs('Decision_Text'), 'resubmit'), '', 'This nomination is waiting for the Soldier to fix it. The Soldier chooses Resubmit when the fixes are done.'), `
    + `if(equals(outputs('Decision_Text'), 'resubmit'), 'Resubmit is only for the Soldier. Choose Approve or Deny.', `
    + `if(and(equals(outputs('Decision_Text'), 'approve'), not(outputs('Stage')?['final']), equals(outputs('Next_Email'), '')), concat('To approve, pick the next approver in ', outputs('Stage')?['nextField'], ' and save again.'), ''))))))`;

  const reject = chain([
    ['Body_Bounce', compose({ formValues: [fv(C.dec, ''), fv(C.route, '0')], bNewDocumentUpdate: false })],
    ['Update_Item_Bounce', spHttp('POST', `${ITEM_URI}/validateUpdateListItem`, "@{string(outputs('Body_Bounce'))}")],
    ['Email_Bounce', email("@{outputs('Editor_Email')}", `Not recorded: nomination for @{${SM_NAME}}`,
      `<p style="${F}font-size:14px"><b>Your change was not recorded.</b></p><${P}>@{outputs('Problem')}</p><${P}><a href="@{${LINK}}">Open the nomination</a></p>`)],
  ]);

  const valid = chain([
    ['New_Status', compose(`@if(equals(outputs('Decision_Text'), 'deny'), '${STATUS.back}', outputs('Stage')?['nextStatus'])`)],
    ['New_Stage', compose("@outputs('Stage_Map')?[outputs('New_Status')]")],
    ['Grantee_Email', compose(`@if(equals(outputs('New_Status'), '${STATUS.ok}'), '', if(equals(outputs('New_Status'), '${STATUS.back}'), ${SM_EMAIL}, if(outputs('Stage')?['resubmit'], ${PERSON(`'${C.fts}'`)}, outputs('Next_Email'))))`)],
    ['Verb', compose(`@if(equals(outputs('Decision_Text'), 'approve'), 'APPROVED', if(equals(outputs('Decision_Text'), 'deny'), 'DENIED / RETURNED to Soldier', 'RESUBMITTED'))`)],
    ['History_Line', compose(`@concat(${STAMP}, ' | ', outputs('Stage')?['label'], ' | ', outputs('Verb'), ' by ', coalesce(${T('Editor/DisplayName')}, outputs('Editor_Email')), if(empty(outputs('Grantee_Email')), '', concat(' | Next: ', outputs('Grantee_Email'))), ' | Comment: ', outputs('Comment_Text'))`)],
    ['New_History', compose(`@concat(outputs('History_Line'), ${NL}, coalesce(${T(C.hist)}, ''))`)],
    ['Notify_Add_Editor', compose("@union(variables('varNotify'), createArray(outputs('Editor_Email')))")],
    ['Set_Notify_Editor', setvar('varNotify', "@outputs('Notify_Add_Editor')")],
    ['Body_Decision', compose({ formValues: [fv(C.status, "@{outputs('New_Status')}"), fv(C.sent, "@{outputs('New_Stage')?['label']}"),
      fv(C.start, `@{${NOW_LOCAL}}`), fv(C.hist, "@{outputs('New_History')}"), fv(C.notify, "@{join(variables('varNotify'), ';')}"),
      fv(C.dec, ''), fv(C.com, ''), fv(C.route, '0')], bNewDocumentUpdate: false })],
    ['Update_Item_Decision', spHttp('POST', `${ITEM_URI}/validateUpdateListItem`, "@{string(outputs('Body_Decision'))}")],
    ['Revoke_Editor', { type: 'Scope', actions: chain([
      ensure('Ensure_Editor', "outputs('Editor_Email')"),
      ['Remove_Editor_Access', spHttp('POST', `${ITEM_URI}/roleassignments/removeroleassignment(principalid=@{body('Ensure_Editor')?['Id']},roledefid=@{body('Get_Contribute_Role')?['Id']})`)],
    ]) }],
    ['Anyone_Next', { ...iff({ and: [{ not: { equals: ["@outputs('Grantee_Email')", ''] } }] }, chain([
      ['Grant_Next_Access', { type: 'Scope', actions: grant('Next', "outputs('Grantee_Email')") }],
      ['Email_Action_Next', { ...email("@{outputs('Grantee_Email')}", `Action required: nomination for @{${SM_NAME}} (@{outputs('New_Status')})`, actionHtml("outputs('New_Stage')")),
        runAfter: { Grant_Next_Access: ['Succeeded', 'Failed'] } }],
    ])), runAfter: { Revoke_Editor: ['Succeeded', 'Failed', 'Skipped'] } }],
    ['Email_Status', email(TO_ALL, `Nomination: @{${SM_NAME}} - @{outputs('New_Status')}`,
      statusHtml("outputs('New_Status')", `concat(outputs('Stage')?['label'], ' ', toLower(outputs('Verb')), ' (', coalesce(${T('Editor/DisplayName')}, outputs('Editor_Email')), '). ', if(empty(outputs('Grantee_Email')), '', concat('Now with ', outputs('New_Stage')?['label'], ': ', outputs('Grantee_Email'), '. ')), 'Comment: ', outputs('Comment_Text'))`, "outputs('New_History')"),
      "@{outputs('Grantee_Email')}")],
  ]);

  const decisionBranch = chain([
    ['Stage', compose(`@coalesce(outputs('Stage_Map')?[outputs('Status_Text')], outputs('Stage_Map')?['${STATUS.ok}'])`)],
    ['Approver_Email', compose(`@if(outputs('Stage')?['resubmit'], ${SM_EMAIL}, if(equals(outputs('Stage')?['approverCol'], ''), '', ${PERSON("outputs('Stage')?['approverCol']")}))`)],
    ['Allowed_Editors', compose(`@if(outputs('Stage')?['resubmit'], union(createArray(${SM_EMAIL}), createArray(toLower(coalesce(${T('Author/Email')}, '')))), createArray(outputs('Approver_Email')))`)],
    ['Next_Email', compose(`@if(or(equals(outputs('Stage')?['nextCol'], ''), outputs('Stage')?['resubmit']), '', ${PERSON("outputs('Stage')?['nextCol']")})`)],
    ['Problem', compose(`@${problem}`)],
    ['Is_Valid', iff({ and: [{ equals: ["@outputs('Problem')", ''] }] }, valid, reject)],
  ]);

  /* ---- new submission / restart ---- */
  const startBranch = chain([
    ['Start_Status', compose(`@if(equals(outputs('Status_Text'), ''), '${STATUS.fts}', outputs('Status_Text'))`)],
    ['Start_Stage', compose(`@coalesce(outputs('Stage_Map')?[outputs('Start_Status')], outputs('Stage_Map')?['${STATUS.ok}'])`)],
    ['Start_Approver', compose(`@if(outputs('Start_Stage')?['resubmit'], ${SM_EMAIL}, if(equals(outputs('Start_Stage')?['approverCol'], ''), '', ${PERSON("outputs('Start_Stage')?['approverCol']")}))`)],
    ['Start_History', compose(`@if(equals(outputs('Status_Text'), ''), concat(${STAMP}, ' | Submitted | Routed to Home Unit FTS POC: ', if(empty(outputs('Start_Approver')), '(none)', outputs('Start_Approver')), ${NL}, coalesce(${T(C.hist)}, '')), coalesce(${T(C.hist)}, ''))`)],
    ['Body_Start', compose({ formValues: [fv(C.status, "@{outputs('Start_Status')}"),
      fv(C.sent, `@{if(equals(outputs('Start_Status'), '${STATUS.ok}'), 'Complete', if(empty(outputs('Start_Approver')), 'PAUSED - approver missing', outputs('Start_Stage')?['label']))}`),
      fv(C.start, `@{${NOW_LOCAL}}`), fv(C.hist, "@{outputs('Start_History')}"), fv(C.notify, "@{join(variables('varNotify'), ';')}"),
      fv(C.dec, ''), fv(C.route, '0')], bNewDocumentUpdate: false })],
    ['Update_Item_Start', spHttp('POST', `${ITEM_URI}/validateUpdateListItem`, "@{string(outputs('Body_Start'))}")],
    ['Approver_Known', iff({ and: [{ not: { equals: ["@outputs('Start_Approver')", ''] } }] }, chain([
      ['Grant_Start_Access', { type: 'Scope', actions: grant('Start', "outputs('Start_Approver')") }],
      ['Email_Action_Start', { ...email("@{outputs('Start_Approver')}", `Action required: nomination for @{${SM_NAME}} (@{outputs('Start_Status')})`, actionHtml("outputs('Start_Stage')")),
        runAfter: { Grant_Start_Access: ['Succeeded', 'Failed'] } }],
      ['Email_Status_Start', email(TO_ALL, `Nomination: @{${SM_NAME}} - @{if(equals(outputs('Status_Text'), ''), 'Submitted', 'Routing restarted')} (@{outputs('Start_Status')})`,
        statusHtml("outputs('Start_Status')", "concat(if(equals(outputs('Status_Text'), ''), 'Submitted. ', 'Routing restarted. '), 'Sent to ', outputs('Start_Stage')?['label'], ': ', outputs('Start_Approver'), '.')", "outputs('Start_History')"))],
    ]), chain([
      ['Is_Paused', iff({ and: [{ not: { equals: ["@outputs('Start_Status')", STATUS.ok] } }] }, chain([
        ['Email_Paused', email(TO_ALL, `Nomination: @{${SM_NAME}} - routing PAUSED (approver missing)`,
          `<p style="${F}font-size:14px">Routing for the nomination of <b>@{${SM_NAME}}</b> is paused at <b>@{outputs('Start_Status')}</b>: the person for that step is empty on the item.</p>`
          + `<${P}>To restart: fill in that person column, then set <b>Route Now</b> to Yes on the item.</p><${P}><a href="@{${LINK}}">Open the item</a></p>`)],
      ]))],
    ]))],
  ]);

  const notifyInit = `@union(createArray(toLower(coalesce(${ONE(T(C.sm))}?['Email'], ''))), createArray(toLower(coalesce(${T('Author/Email')}, ''))), `
    + `createArray(toLower(coalesce(${ONE(T(C.fts))}?['Email'], ''))), createArray(toLower(outputs('Settings')?['g2Mailbox'])), split(toLower(coalesce(${T(C.notify)}, '')), ';'))`;

  const actions = chain([
    ['Settings', compose({ siteUrl: site, listId, g2Mailbox: g2, reminderEveryDays: days })],
    ['Stage_Map', compose(stageMap)],
    ['Init_varNotify', initvar('varNotify', 'array', notifyInit)],
    ['Remove_Blank_Emails', { type: 'Query', inputs: { from: "@variables('varNotify')", where: "@not(equals(trim(item()), ''))" } }],
    ['Set_Notify_Clean', setvar('varNotify', "@body('Remove_Blank_Emails')")],
    ['Status_Text', compose(`@coalesce(${T(C.status + '/Value')}, '')`)],
    ['Decision_Text', compose(`@toLower(coalesce(${T(C.dec + '/Value')}, ''))`)],
    ['Comment_Text', compose(`@trim(coalesce(${T(C.com)}, ''))`)],
    ['Editor_Email', compose(`@toLower(coalesce(${T('Editor/Email')}, ''))`)],
    ['Break_Inheritance', spHttp('POST', `${ITEM_URI}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)`)],
    ['Get_Contribute_Role', { ...spHttp('GET', '_api/web/roledefinitions/getbytype(3)'), runAfter: { Break_Inheritance: ['Succeeded', 'Failed'] } }],
    ['Decision_Or_Start', iff({ and: [{ not: { equals: ["@outputs('Decision_Text')", ''] } }, { not: { equals: ["@outputs('Status_Text')", ''] } }] }, decisionBranch, startBranch)],
  ]);

  const triggers = { When_an_item_is_created_or_modified: {
    type: 'OpenApiConnection', recurrence: { interval: 1, frequency: 'Minute' }, splitOn: "@triggerOutputs()?['body/value']",
    conditions: [{ expression: `@or(equals(triggerOutputs()?['body/${C.route}'], true), not(empty(triggerOutputs()?['body/${C.dec}/Value'])))` }],
    inputs: { host: host('shared_sharepointonline', 'GetOnUpdatedItems'), parameters: { dataset: site, table: listId }, authentication: AUTH } } };

  const notes = [
    'Turn it on, then submit a test nomination. Run history shows one run per save; the flow’s own updates never start a second run.',
    'You (the flow owner) need Manage Permissions on the list (site owner or Full Control): the flow gives each approver edit access to that one item and removes it after they act.',
  ];
  return { triggers, actions, missing, notes };
}

/* ------------------------------------------------------------------ */
/* Reminder flow                                                        */
/* ------------------------------------------------------------------ */
export function buildReminderFlow(inp) {
  const { site, listId, missing, C, tz, days, stageMap } = common({ ...inp, needG2: false });
  const I = "items('For_each_waiting')";
  const F = 'font-family:Segoe UI,Arial;';
  const daysExpr = `div(sub(ticks(utcNow()), ticks(item()?['${C.start}'])), 864000000000)`;
  const waitC = `@and(not(empty(item()?['${C.start}'])), greater(${daysExpr}, 0), equals(mod(${daysExpr}, ${days}), 0))`;
  const who = `@if(equals(${I}?['${C.status}']?['Value'], '${STATUS.back}'), toLower(coalesce(${ONE(`${I}?['${C.sm}']`)}?['Email'], ${I}?['Author']?['Email'], '')), if(empty(outputs('Stage_Map')?[${I}?['${C.status}']?['Value']]?['approverCol']), '', toLower(coalesce(${ONE(`${I}?[outputs('Stage_Map')?[${I}?['${C.status}']?['Value']]?['approverCol']]`)}?['Email'], ''))))`;
  const name = `coalesce(${ONE(`${I}?['${C.sm}']`)}?['DisplayName'], ${I}?['Title'])`;
  const actions = chain([
    ['Stage_Map', compose(stageMap)],
    ['Get_waiting_items', { type: 'OpenApiConnection', inputs: { host: host('shared_sharepointonline', 'GetItems'), parameters: {
      dataset: site, table: listId, $filter: `${C.status} ne '${STATUS.ok}'`, $top: 5000 }, authentication: AUTH } }],
    ['Due_today', { type: 'Query', inputs: { from: "@outputs('Get_waiting_items')?['body/value']", where: waitC } }],
    ['For_each_waiting', { type: 'Foreach', foreach: "@body('Due_today')", actions: chain([
      ['Reminder_To', compose(who)],
      ['Has_person', iff({ and: [{ not: { equals: ["@outputs('Reminder_To')", ''] } }] }, chain([
        ['Send_reminder', email("@{outputs('Reminder_To')}", `REMINDER: nomination waiting on you - @{${name}}`,
          `<p style="${F}font-size:14px">The nomination for <b>@{${name}}</b> has been <b>@{${I}?['${C.status}']?['Value']}</b> since @{formatDateTime(convertFromUtc(${I}?['${C.start}'], '${tz}'), 'dd MMM yyyy')}.</p>`
          + `<p style="${F}font-size:13px">Open it, set <b>Approver Decision</b>, write an <b>Approver Comment</b> (and pick the next approver if you approve), then <b>Save</b>.</p>`
          + `<p style="${F}font-size:14px"><a href="@{${I}?['{Link}']}">Open the nomination</a></p>`)],
      ]))],
    ]) }],
  ]);
  const triggers = { Recurrence: { type: 'Recurrence', recurrence: { frequency: 'Day', interval: 1, timeZone: tz, schedule: { hours: [String(inp.remindHour || '7')] } } } };
  return { triggers, actions, missing, notes: ['Runs every morning; anyone whose step has waited a multiple of ' + days + ' days gets one reminder email.'] };
}

/* ------------------------------------------------------------------ */
/* Recipes                                                              */
/* ------------------------------------------------------------------ */
const TZ_OPTS = [['Eastern Standard Time', 'Eastern'], ['Central Standard Time', 'Central'], ['Mountain Standard Time', 'Mountain'], ['Pacific Standard Time', 'Pacific'], ['Alaskan Standard Time', 'Alaska'], ['Hawaiian Standard Time', 'Hawaii']];
const BASE_INPUTS = [
  { id: 'site', label: 'SharePoint / Teams site URL', req: true, ph: 'https://<tenant>.sharepoint-mil.us/teams/YourTeam', help: 'The site that holds the nomination list, up to /teams/<name> or /sites/<name>.' },
  { id: 'listName', label: 'List name (for the steps and SOP)', req: true, ph: 'MNARNG Federated Intelligence Support (FIS) OML' },
  { id: 'listId', label: 'List ID', req: true, ph: 'Paste the List settings address, or just the ID', help: 'Open List settings and copy the address. It ends with List=%7B…%7D. Paste the whole address; the ID is pulled out of it.' },
  { id: 'chatTopic', label: 'Short name (flow name prefix)', def: 'FIS OML', help: 'The flows are named “<this> Approval Chain” and “<this> Approval Reminders”.' },
  { id: 'remind', label: 'Remind after (days, repeats)', def: '7' },
  { id: 'tz', label: 'Time zone', def: 'Central Standard Time', type: 'select', options: TZ_OPTS },
];
const COL_INPUTS = [
  { id: 'colSM', label: 'Internal name: Nominated SM (Person)', def: 'NominatedSM', help: 'List settings → click the column → the address ends with Field=<internal name>. Check every name below the same way.' },
  { id: 'colFTS', label: 'Internal name: Home Unit FTS POC (Person)', def: 'HomeUnitFTSPOC' },
  { id: 'colCO', label: 'Internal name: Company CDR Approver (Person)', def: 'CompanyCDRApprover' },
  { id: 'colBN', label: 'Internal name: BN CDR Approver (Person)', def: 'BNCDRApprover' },
  { id: 'colMSC', label: 'Internal name: MSC CDR Approver (Person)', def: 'MSCCDRApprover' },
  { id: 'colStatus', label: 'Internal name: Approval Status (Choice)', def: 'ApprovalStatus', help: `Choices must be exactly: ${Object.values(STATUS).join(', ')}.` },
  { id: 'colStart', label: 'Internal name: Level Start Date (date)', def: 'LevelStartDate' },
];

const findA = (acts, name) => { for (const [k, a] of Object.entries(acts || {})) { if (k === name) return a;
  const sub = [a.actions, a.else && a.else.actions, a.default && a.default.actions, ...Object.values(a.cases || {}).map(c => c.actions)];
  for (const x of sub) { const m = x && findA(x, name); if (m) return m; } } return null; };

export function approvalChainRecipe() {
  const inputs = [...BASE_INPUTS.slice(0, 3),
    { id: 'g2', label: 'Mailbox that gets every status email', req: true, ph: 'section.list.mailbox@army.mil', help: 'Your staff section’s group mailbox. It is copied on every status change.' },
    ...BASE_INPUTS.slice(3),
    { id: 'dateFmt', label: 'Level Start Date format (site regional setting)', def: 'M/d/yyyy h:mm tt', help: 'US English sites use M/d/yyyy h:mm tt. Change only if the site uses another regional format.' },
    ...COL_INPUTS,
    { id: 'colDecision', label: 'Internal name: Approver Decision (new Choice)', def: 'ApproverDecision', help: `Choices exactly: ${DEC.yes}, ${DEC.no}, ${DEC.re}. No default value.` },
    { id: 'colComment', label: 'Internal name: Approver Comment (new multi-line, plain)', def: 'ApproverComment' },
    { id: 'colSent', label: 'Internal name: Approval Sent For (text)', def: 'ApprovalSentFor' },
    { id: 'colHist', label: 'Internal name: Approval History (multi-line, plain text)', def: 'ApprovalHistory' },
    { id: 'colRoute', label: 'Internal name: Route Now (new Yes/No, default Yes)', def: 'RouteNow' },
    { id: 'colNotify', label: 'Internal name: Notify List (new multi-line, plain text)', def: 'NotifyList' },
    { id: 'colMSCChoice', label: 'Internal name: MSC (Choice)', def: 'MSC' },
    { id: 'colBNChoice', label: 'Internal name: BN (Choice)', def: 'BN' },
  ];

  const S = (id, label, v, o = {}) => ({ id, label, kind: 'auto', v, ...o });
  const U = (id, label, v, o = {}) => ({ id, label, kind: 'user', v, ...o });
  const SP = (id, title, search, fields, o = {}) => ({ id, title, ic: 'sp', g: 'S', conn: 'SharePoint', doc: 'sharepoint', search, fields, ...o });
  const DO = (id, title, fields, o = {}) => ({ id, title, rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose', fields, ...o });
  const OL = (id, title, fields, o = {}) => ({ id, title, rename: true, ic: 'ol', g: 'O', conn: 'Office 365 Outlook', doc: 'outlook', search: 'Send an email (V2)', fields, ...o });
  const HTTP = (id, title, uri, why) => SP(id, title, 'Send an HTTP request to SharePoint', [S('m', 'Method', 'POST'), S('uri', 'Uri', uri, { why })], { rename: true });
  const COND = (id, title, left, op, right, o = {}) => ({ id, title, rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition', fields: [S('left', 'Choose a value', left, { expr: true }), S('op', 'Operator', op), S('right', 'Choose a value', right)], ...o });
  const SCOPE = (id, title, why) => ({ id, title, rename: true, type: 'scope', ic: 'scope', g: '▤', conn: 'Control', doc: 'scopes', search: 'Scope', fields: why ? [S('w', 'What it holds', why)] : [], children: [] });
  const ITEM = "…/items(@{triggerOutputs()?['body/ID']})";

  const nodes = [
    SP('trg', 'When an item is created or modified', 'When an item is created or modified', [U('site', 'Site Address', '{{site}}', { req: true }), U('list', 'List Name', '{{listName}}', { req: true })],
      { doc: 'spFlowList', settings: [S('tc', 'Trigger conditions', "@or(equals(triggerOutputs()?['body/{{colRoute}}'], true), not(empty(triggerOutputs()?['body/{{colDecision}}/Value'])))", { why: 'Runs only on a new item, a Route Now restart, or when someone sets Approver Decision. The flow clears both, so its own saves never loop.' })] }),
    DO('set', 'Settings', [S('in', 'Inputs', '{"siteUrl": "{{site}}", "listId": "<from List ID>", "g2Mailbox": "{{g2}}"}')]),
    DO('map', 'Stage Map', [S('in', 'Inputs', 'Per status: label, approverCol, nextStatus, nextCol, nextField, nextLabel, final, resubmit (Guided Build has the JSON)', { why: 'One set of actions handles every echelon by looking up the current status here.' })]),
    { id: 'vn', title: 'Init varNotify', rename: true, ic: 'ctl', g: '𝑥', conn: 'Variables', doc: 'variables', search: 'Initialize variable', fields: [S('v', 'varNotify (Array)', 'Nominee, submitter, FTS POC, the mailbox, and everyone in Notify List')] },
    DO('txt', 'Status, Decision, Comment, Editor', [S('in', 'Four Composes', 'Status_Text · Decision_Text · Comment_Text · Editor_Email (who saved the item)')], { rename: false }),
    HTTP('bi', 'Break Inheritance', `${ITEM}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)`, 'Gives the item its own permissions, keeping everyone who already had access.'),
    SP('role', 'Get Contribute Role', 'Send an HTTP request to SharePoint', [S('m', 'Method', 'GET'), S('uri', 'Uri', '_api/web/roledefinitions/getbytype(3)', { why: 'The ID of the Contribute permission level, used to grant and remove edit access.' })], { rename: true }),
    COND('dos', 'Decision Or Start', "outputs('Decision_Text')", 'is not equal to', '(blank), and Status Text is not equal to (blank)', {
      yes: [
        DO('stg', 'Stage, Approver, Next', [S('in', 'Composes', 'Stage · Approver_Email · Allowed_Editors · Next_Email')], { rename: false }),
        DO('prb', 'Problem', [S('in', 'Inputs', 'Blank if the edit is valid; otherwise the reason (wrong person, no comment, no next approver, wrong decision)', { why: 'Only the person whose turn it is can act, and a comment is always required.' })]),
        COND('iv', 'Is Valid', "outputs('Problem')", 'is equal to', '(blank)', {
          yes: [
            DO('ns', 'New Status, Grantee, History', [S('in', 'Composes', 'New_Status · New_Stage · Grantee_Email · Verb · History_Line · New_History')], { rename: false }),
            HTTP('ud', 'Update Item Decision', `${ITEM}/validateUpdateListItem`, 'New status, Sent For, Level Start Date, history, Notify List; clears Decision and Comment.'),
            SCOPE('rv', 'Revoke Editor', 'ensureuser + removeroleassignment: the approver loses edit access to this item.'),
            COND('an', 'Anyone Next', "outputs('Grantee_Email')", 'is not equal to', '(blank)', {
              yes: [SCOPE('gn', 'Grant Next Access', 'ensureuser + addroleassignment for the next person.'), OL('ean', 'Email Action Next', [S('to', 'To', "outputs('Grantee_Email')", { expr: true }), S('b', 'Body', 'What to set on the item + the link')])], no: [] }),
            OL('es', 'Email Status', [S('to', 'To', "join(variables('varNotify'),';')", { expr: true }), S('cc', 'CC', "outputs('Grantee_Email')", { expr: true })]),
          ],
          no: [HTTP('ub', 'Update Item Bounce', `${ITEM}/validateUpdateListItem`, 'Clears Approver Decision so they can try again.'), OL('eb', 'Email Bounce', [S('to', 'To', "outputs('Editor_Email')", { expr: true }), S('b', 'Body', "outputs('Problem')", { expr: true })])] }),
      ],
      no: [
        DO('st', 'Start Status, Approver, History', [S('in', 'Composes', 'Start_Status (blank = Pending FTS POC) · Start_Stage · Start_Approver · Start_History')], { rename: false }),
        HTTP('us', 'Update Item Start', `${ITEM}/validateUpdateListItem`, 'Status, Sent For, date, first history line; Route Now off.'),
        COND('ak', 'Approver Known', "outputs('Start_Approver')", 'is not equal to', '(blank)', {
          yes: [SCOPE('gs', 'Grant Start Access'), OL('eas', 'Email Action Start', [S('to', 'To', "outputs('Start_Approver')", { expr: true })]), OL('ess', 'Email Status Start', [S('to', 'To', "join(variables('varNotify'),';')", { expr: true })])],
          no: [OL('ep', 'Email Paused', [S('to', 'To', "join(variables('varNotify'),';')", { expr: true })])] }),
      ] }),
  ];
  numberNodes(nodes);

  const ph = Object.fromEntries(inputs.map(i => [i.id, `{{${i.id}}}`]));
  const sample = buildApprovalFlow({ ...ph, site: '{{site}}', listId: '00000000-0000-0000-0000-000000000000', g2: '{{g2}}', remind: '7' }).actions;
  const js = name => { const a = findA(sample, name); return typeof a.inputs === 'string' ? a.inputs.replace(/^@/, '') : JSON.stringify(a.inputs); };
  const notifyX = sample.Init_varNotify.inputs.variables[0].value.replace(/^@/, '');

  const chapters = ['Prep the list', 'Create the flow', 'Setup actions', 'Valid decision', 'Bad edit', 'New or restarted', 'Reminders', 'Test & go live'];
  const s = []; const add = o => s.push(o);
  const up = id => upToAll(nodes, id);

  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['Approver Decision', 'Approver Comment', 'Route Now', 'Notify List'], spTypes: [`Choice: ${DEC.yes}, ${DEC.no}, ${DEC.re} · no default`, 'Multiple lines · plain text', 'Yes/No · default Yes', 'Multiple lines · plain text'], target: '.sp-cols', title: 'Add four columns to “{{listName}}”',
    text: 'Approvers act on the item itself: they set Approver Decision, write Approver Comment, pick the next approver, and save.',
    do: [`List settings → **Create column** → [[v:Approver Decision]] · **Choice** · choices [[v:${DEC.yes}]], [[v:${DEC.no}]], [[v:${DEC.re}]] · Default value: **blank**`, '[[v:Approver Comment]] · **Multiple lines of text** · enhanced rich text **off**', '[[v:Route Now]] · **Yes/No** · Default **Yes**', '[[v:Notify List]] · **Multiple lines of text** · plain text', 'Approval History → turn **Use enhanced rich text** off'],
    why: 'Route Now is the on-switch for new items and restarts; Approver Decision is what an approver sets to move the item. The flow clears both after it acts.' });
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['{{colSM}}', '{{colFTS}}', '{{colCO}}', '{{colBN}}', '{{colMSC}}', '{{colStatus}}', '{{colHist}}'], spTypes: ['Person', 'Person', 'Person', 'Person', 'Person', 'Choice', 'Multiple lines'], target: '.sp-cols', title: 'Check internal names and choices',
    do: ['List settings → click each column → the address ends with **Field=<internal name>**. Fix any that differ on the Inputs tab', `Approval Status choices, exactly: [[v:${Object.values(STATUS).join(', ')}]]`, 'Copy the List settings address into **List ID** on the Inputs tab'] });
  add({ ch: 0, screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Form and permissions',
    do: ['List **Forms** editor (the Soldier form): leave the four new columns, the approver columns and the Approval columns **unchecked**. Home Unit FTS POC stays on', 'You (flow owner): site owner or **Full Control** on the list. The flow gives each approver edit access to the one item and removes it afterward', 'The item link opens the list’s normal edit form: make sure Approver Decision, Approver Comment and the approver person columns show there'],
    why: 'Each item gets its own permissions the first time the flow touches it, copied from the list. Then the current approver is added and removed as it moves.' });

  add({ ch: 1, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)', do: ['Go to [[v:https://make.powerautomate.appsplatform.us]] → **+ Create**'], doc: 'usgov' });
  add({ ch: 1, screen: 'pa-home', home: 'tiles', target: '[data-tile="automated"]', title: 'Automated cloud flow', do: ['**Automated cloud flow** → name [[v:{{chatTopic}} Approval Chain]] → trigger [[v:When an item is created or modified]] → **Create**'] });
  add({ ch: 1, screen: 'designer', show: ['trg'], sel: 'trg', panel: 'settings', target: '[data-node="trg"]', title: 'Trigger: site, list, condition',
    do: ['Site Address [[v:{{site}}]] · List Name [[v:{{listName}}]]', "**Settings** → Trigger conditions → **+ Add** → [[v:@or(equals(triggerOutputs()?['body/{{colRoute}}'], true), not(empty(triggerOutputs()?['body/{{colDecision}}/Value'])))]]"], doc: 'trigger' });

  add({ ch: 2, screen: 'designer', show: up('vn'), sel: 'map', panel: 'params', target: '[data-node="map"]', title: 'Settings, Stage Map, notify list',
    do: ['**Compose** [[v:Settings]] → [[v:{"siteUrl":"{{site}}","listId":"<your List ID>","g2Mailbox":"{{g2}}"}]]', `**Compose** [[v:Stage Map]] → paste [[v:${js('Stage_Map')}]]`, `**Initialize variable** [[v:varNotify]] (Array) → fx [[v:${notifyX}]]`, "**Filter array** [[v:Remove Blank Emails]] → From [[v:variables('varNotify')]] → advanced [[v:@not(equals(trim(item()), ''))]] → **Set variable** varNotify = [[v:body('Remove_Blank_Emails')]]"] });
  add({ ch: 2, screen: 'designer', show: up('role'), sel: 'role', panel: 'params', target: '[data-node="role"]', title: 'Read the save, prep permissions',
    do: [`**Compose** x4: [[v:Status Text]] = [[v:${js('Status_Text')}]] · [[v:Decision Text]] = [[v:${js('Decision_Text')}]] · [[v:Comment Text]] = [[v:${js('Comment_Text')}]] · [[v:Editor Email]] = [[v:${js('Editor_Email')}]]`,
      "**Send an HTTP request to SharePoint** [[v:Break Inheritance]] → POST [[v:_api/web/lists(guid'@{outputs('Settings')?['listId']}')/items(@{triggerOutputs()?['body/ID']})/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)]]",
      '**HTTP** [[v:Get Contribute Role]] → GET [[v:_api/web/roledefinitions/getbytype(3)]] → **Settings → Run after**: Break Inheritance successful **or failed**', 'Every HTTP card: Headers [[v:Accept]] and [[v:Content-Type]] = [[v:application/json;odata=nometadata]]'],
    why: 'Editor is whoever saved the item, so the flow can check it was the right person.' });

  add({ ch: 3, screen: 'designer', show: up('prb'), sel: 'prb', panel: 'params', target: '[data-node="prb"]', title: 'Whose turn, and is the edit OK?',
    do: ['**Condition** [[v:Decision Or Start]]: Decision Text is not equal to (blank) **and** Status Text is not equal to (blank)', `Yes: **Compose** [[v:Stage]] = [[v:${js('Stage')}]] · [[v:Approver Email]] = [[v:${js('Approver_Email')}]]`, `[[v:Allowed Editors]] = [[v:${js('Allowed_Editors')}]] · [[v:Next Email]] = [[v:${js('Next_Email')}]]`, `**Compose** [[v:Problem]] → [[v:${js('Problem')}]]`],
    why: 'Only the person in this step’s column (or the Soldier on a returned item) can move it, a comment is always required, and Approve needs the next person picked.' });
  add({ ch: 3, screen: 'designer', show: up('ud'), sel: 'ud', panel: 'params', target: '[data-node="ud"]', title: 'Move it on',
    do: ['**Condition** [[v:Is Valid]]: Problem is equal to (blank)', `Yes: [[v:New Status]] = [[v:${js('New_Status')}]] · [[v:New Stage]] = [[v:${js('New_Stage')}]]`, `[[v:Grantee Email]] = [[v:${js('Grantee_Email')}]] · [[v:Verb]] = [[v:${js('Verb')}]]`, `[[v:History Line]] = [[v:${js('History_Line')}]] · [[v:New History]] = [[v:${js('New_History')}]] · add Editor Email to varNotify`, `**Compose** [[v:Body Decision]] = [[v:${js('Body_Decision')}]] → **HTTP** [[v:Update Item Decision]] POST [[v:…/items(@{triggerOutputs()?['body/ID']})/validateUpdateListItem]] · Body [[v:@{string(outputs('Body_Decision'))}]]`] });
  add({ ch: 3, screen: 'designer', show: up('es'), sel: 'gn', panel: 'params', target: '[data-node="gn"]', title: 'Swap access, send emails',
    do: ["**Scope** [[v:Revoke Editor]]: HTTP [[v:Ensure Editor]] POST [[v:_api/web/ensureuser]] body [[v:{\"logonName\":\"i:0#.f|membership|@{outputs('Editor_Email')}\"}]] → HTTP [[v:Remove Editor Access]] POST [[v:…/items(@{triggerOutputs()?['body/ID']})/roleassignments/removeroleassignment(principalid=@{body('Ensure_Editor')?['Id']},roledefid=@{body('Get_Contribute_Role')?['Id']})]]",
      '**Condition** [[v:Anyone Next]] (run after Revoke Editor: successful, failed or skipped): Grantee Email not blank → **Scope** [[v:Grant Next Access]] (the same two calls with [[v:addroleassignment]]) → **Send an email (V2)** [[v:Email Action Next]] to the grantee (run after the scope: successful or failed)',
      "**Send an email (V2)** [[v:Email Status]] → To [[v:@{join(variables('varNotify'),';')}]] · CC [[v:@{outputs('Grantee_Email')}]]"],
    why: 'Grant and revoke failures never stop the emails, so nobody is left waiting without knowing.' });

  add({ ch: 4, screen: 'designer', show: up('eb'), sel: 'eb', panel: 'params', target: '[data-node="eb"]', title: 'Bad edit: bounce it',
    do: [`Is Valid → No: **Compose** [[v:Body Bounce]] = [[v:${js('Body_Bounce')}]] → **HTTP** [[v:Update Item Bounce]]`, "**Send an email (V2)** [[v:Email Bounce]] → To [[v:@{outputs('Editor_Email')}]] · body includes [[v:@{outputs('Problem')}]] and the item link"],
    why: 'Their Decision is cleared and they get an email saying exactly what to fix. Nothing moves.' });

  add({ ch: 5, screen: 'designer', show: ['all'], sel: 'us', panel: 'params', target: '[data-node="us"]', title: 'New submission or Route Now restart',
    do: [`Decision Or Start → No: [[v:Start Status]] = [[v:${js('Start_Status')}]] · [[v:Start Stage]] = [[v:${js('Start_Stage')}]] · [[v:Start Approver]] = [[v:${js('Start_Approver')}]]`, `[[v:Start History]] = [[v:${js('Start_History')}]]`, `**Compose** [[v:Body Start]] = [[v:${js('Body_Start')}]] → **HTTP** [[v:Update Item Start]]`, '**Condition** [[v:Approver Known]]: Start Approver not blank → Grant Start Access → Email Action Start → Email Status Start. No → Email Paused (unless Approved)'],
    why: 'The same branch restarts a stalled item: fix the person column, set Route Now = Yes, and the current approver gets access and a fresh email.' });

  add({ ch: 6, screen: 'pa-home', home: 'tiles', target: '[data-tile="scheduled"]', title: 'Second flow: reminders',
    do: ['Open the **Approval Chain Reminders** recipe in the Flow Wizard and download its package (or follow its Guided Build)', 'It runs every morning and emails whoever an item has waited on for a multiple of {{remind}} days'] });

  add({ ch: 7, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'Test with two coworkers',
    do: ['**Save** → turn it **On**. Submit a test nomination with a coworker as FTS POC', 'Within a minute: Route Now flips to No, status Pending FTS POC, a “Submitted” email to everyone, and an “Action required” email to the FTS POC', 'FTS POC: save with Approve but no comment (bounce email), then Approve + comment + a Company CDR Approver', 'Company level: Deny → Soldier gets the email → Soldier fixes, sets Resubmit + comment → FTS POC gets a new email. Then walk it to MSC: Approved'] });
  add({ ch: 7, screen: 'run', target: '.runs tr.ok', title: 'Run it day to day',
    do: ['Stalled or wrong approver: change the person column for the current step, set **Route Now = Yes**', 'Approval History has every action, newest first', 'Someone not on the emails? Add their address to Notify List (separate with ;)'],
    check: 'Every status change emails the nominee, submitter, every prior approver and {{g2}}. 🎉' });

  return {
    id: 'approval', name: 'Echelon Approval Chain', icon: '✅', flowName: '{{chatTopic}} Approval Chain',
    summary: 'A list item (like a FIS OML nomination from the list form) goes FTS POC → CO CDR → BN CDR → MSC CDR by email. Each approver gets edit access to that one item, sets Approve/Deny with a required comment and picks the next approver; Deny returns it to the Soldier to fix and resubmit. Status email to everyone who touched it. SharePoint + Outlook only.',
    inputs, nodes, chapters, steps: s,
    deps: [['in:listName', 'f:trg.list', 'your list'], ['n:map', 'f:stg.in', 'whose turn'], ['n:prb', 'f:iv.left', 'valid?']],
    lists2: { label: 'Add these columns to', listInput: 'listName', cols: [`Approver Decision (Choice: ${DEC.yes}, ${DEC.no}, ${DEC.re}; no default)`, 'Approver Comment (Multiple lines, plain text)', 'Route Now (Yes/No, default Yes)', 'Notify List (Multiple lines, plain text)', 'Approval History → plain text'] },
    pkgWhat: 'The whole routing flow (SharePoint trigger, checks, item permissions, emails) in one file. Reminders are a second recipe',
    buildFlow: buildApprovalFlow,
    sop: {
      runs: 'When an item is created, when someone sets Approver Decision, or when Route Now is set to Yes (checks every minute). Reminders: the {{chatTopic}} Approval Reminders flow, every morning.',
      where: [['List', '{{listName}}'], ['Status emails copied to', '{{g2}}']],
      daily: ['Status lives in **Approval Status**; the full trail is in **Approval History** (newest first).', 'Stalled item or wrong approver: fix the person column for the current step, set **Route Now = Yes**.', 'An approver says nothing happened: they get a “Not recorded” email with the reason (wrong person, no comment, no next approver).'],
      fix: ['**Approver can’t edit the item**: check the flow owner still has Full Control on the list, then set Route Now = Yes to re-grant.', '**Column didn’t change** after an Update Item card: open its output; HasException names the column (internal name or date format).'],
    },
  };
}

export function approvalRemindRecipe() {
  const inputs = [...BASE_INPUTS, { id: 'remindHour', label: 'Send reminders at (hour, 0–23)', def: '7' }, ...COL_INPUTS];
  const S = (id, label, v, o = {}) => ({ id, label, kind: 'auto', v, ...o });
  const nodes = [
    { id: 'trg', title: 'Recurrence', ic: 'rec', g: '⏱', conn: 'Schedule', doc: 'schedule', search: 'Recurrence',
      fields: [S('int', 'Interval', '1'), S('freq', 'Frequency', 'Day'), { id: 'tz', label: 'Time zone', kind: 'user', v: '{{tz}}' }, { id: 'hours', label: 'At these hours', kind: 'user', v: '{{remindHour}}' }] },
    { id: 'map', title: 'Stage Map', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose', fields: [S('in', 'Inputs', 'Same JSON as the Approval Chain flow')] },
    { id: 'get', title: 'Get waiting items', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', doc: 'getItems', search: 'Get items',
      fields: [{ id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' }, { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{listName}}' },
        S('filter', 'Filter Query', `{{colStatus}} ne '${STATUS.ok}'`), S('top', 'Top Count', '5000')] },
    { id: 'due', title: 'Due today', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [S('from', 'From', "outputs('Get_waiting_items')?['body/value']", { expr: true }), S('cond', 'Condition (advanced mode)', 'Days since Level Start Date > 0 and a multiple of {{remind}}', { why: 'Reminds on day {{remind}}, 2×{{remind}}, … until the person acts.' })] },
    { id: 'loop', title: 'For each waiting', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', doc: 'applyEach', search: 'For each',
      fields: [S('from', 'Select an output', "body('Due_today')", { expr: true })],
      children: [
        { id: 'to', title: 'Reminder To', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose', fields: [S('in', 'Inputs', 'The person column for the current status (the Soldier when Rejected)')] },
        { id: 'mail', title: 'Send reminder', rename: true, ic: 'ol', g: 'O', conn: 'Office 365 Outlook', doc: 'outlook', search: 'Send an email (V2)', fields: [S('to', 'To', "outputs('Reminder_To')", { expr: true })] },
      ] },
  ];
  numberNodes(nodes);
  const ph = Object.fromEntries(inputs.map(i => [i.id, `{{${i.id}}}`]));
  const sample = buildReminderFlow({ ...ph, site: '{{site}}', listId: '00000000-0000-0000-0000-000000000000', remind: '7' }).actions;
  const chapters = ['Create the flow', 'Find who is waiting', 'Test & go live'];
  const steps = [
    { ch: 0, screen: 'pa-home', home: 'tiles', target: '[data-tile="scheduled"]', title: 'Scheduled cloud flow', do: ['**+ Create → Scheduled cloud flow** → name [[v:{{chatTopic}} Approval Reminders]] → every [[v:1]] [[v:Day]] → **Create**', 'Recurrence → Time zone [[v:{{tz}}]] · At these hours [[v:{{remindHour}}]]'] },
    { ch: 1, screen: 'designer', show: ['trg', 'map', 'get', 'due'], sel: 'due', panel: 'params', target: '[data-node="due"]', title: 'Items due a reminder today',
      do: ['**Compose** [[v:Stage Map]]: the same JSON as the Approval Chain flow', `**Get items** [[v:Get waiting items]] → Filter Query [[v:{{colStatus}} ne '${STATUS.ok}']] · Top Count [[v:5000]]`, `**Filter array** [[v:Due today]] → From [[v:outputs('Get_waiting_items')?['body/value']]] → advanced [[v:${sample.Due_today.inputs.where}]]`] },
    { ch: 1, screen: 'designer', show: ['all'], sel: 'mail', panel: 'params', target: '[data-node="mail"]', title: 'Email each person',
      do: ["**Apply to each** [[v:For each waiting]] → [[v:body('Due_today')]]", `**Compose** [[v:Reminder To]] → [[v:${sample.For_each_waiting.actions.Reminder_To.inputs.replace(/^@/, '')}]]`, '**Condition** [[v:Has person]] (Reminder To not blank) → **Send an email (V2)** [[v:Send reminder]] with the item link'] },
    { ch: 2, screen: 'run', target: '.runs tr.ok', title: 'Test it', do: ['Set one test item’s Level Start Date back {{remind}} days → **Test → Run flow**', 'The person for that step gets one reminder email'], check: 'Reminders go out on day {{remind}}, then every {{remind}} days until the step is done.' },
  ];
  return {
    id: 'approvalRemind', name: 'Approval Chain Reminders', icon: '🔔', flowName: '{{chatTopic}} Approval Reminders',
    summary: 'Companion to Echelon Approval Chain: every morning, anyone a nomination has waited on for a multiple of N days gets one reminder email with the link.',
    inputs, nodes, chapters, steps, buildFlow: buildReminderFlow, pkgWhat: 'The daily reminder flow in one file',
    sop: { runs: 'Every day at {{remindHour}}:00 ({{tz}}).', where: [['List', '{{listName}}']], daily: ['Nothing to do. It reads Approval Status and Level Start Date.'], fix: [] },
  };
}

// Ids from the start of the tree up to and including `id` (walk order), for Guided Build "show".
function upToAll(nodes, id) {
  const out = []; let done = false;
  (function walk(list) { for (const n of list) { if (done) return; out.push(n.id); if (n.id === id) { done = true; return; }
    ['children', 'yes', 'no'].forEach(k => n[k] && walk(n[k])); (n.cases || []).forEach(c => walk(c.nodes)); } })(nodes);
  return out;
}
