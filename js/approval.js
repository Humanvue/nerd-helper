// Echelon Approval Chain: a SharePoint list item (for example a FIS OML nomination
// submitted through the list's form) is routed FTS POC → Company CDR → BN CDR →
// MSC/BDE CDR. Each echelon gets a Teams adaptive card: a comment is required,
// Approve names the next approver, Deny returns it to the Soldier, who fixes the
// item and resubmits (routing restarts at the FTS POC). Status emails go to
// everyone who has touched the item plus a fixed mailbox, with reminders every
// N days.
//
// DoD note: the Teams "Flow bot" poster is not supported in GCC / GCC High / DoD
// (BotNotInConversationRoster), so cards are posted as the flow owner (User) into
// a chat the flow creates with each approver.
//
// Unlike the scheduled recipes, this flow is SharePoint-triggered and long-running,
// so it is not wrapped in Try/Catch and builds its own package (buildFlow).

function numberNodes(nodes) { let nb = 0; const num = list => list.forEach(n => { n.badge = String(++nb); ['children', 'yes', 'no'].forEach(k => n[k] && num(n[k])); (n.cases || []).forEach(c => num(c.nodes)); }); num(nodes); }

const STATUS = { fts: 'Pending FTS POC', co: 'Pending CO CDR', bn: 'Pending BN CDR', msc: 'Pending MSC CDR', ok: 'Approved', back: 'Rejected' };

/* ------------------------------------------------------------------ */
/* Flow definition (package)                                           */
/* ------------------------------------------------------------------ */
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
const fvx = (f, expr) => `setProperty(json('{"FieldName":"${f}"}'), 'FieldValue', ${expr})`;

export function normalizeListId(s) {
  const t = decodeURIComponent(String(s || '')).trim();
  const m = /([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i.exec(t);
  return m ? m[1].toLowerCase() : '';
}

export function buildApprovalFlow(inp) {
  const site = String(inp.site || '').trim().replace(/\/+$/, '');
  const listId = normalizeListId(inp.listId);
  const g2 = String(inp.g2 || '').trim().toLowerCase();
  const missing = [];
  if (!site) missing.push('SharePoint site URL');
  if (!listId) missing.push('List ID');
  if (!g2) missing.push('Mailbox that gets every status email');
  const C = {
    sm: inp.colSM || 'NominatedSM', fts: inp.colFTS || 'HomeUnitFTSPOC', co: inp.colCO || 'CompanyCDRApprover',
    bn: inp.colBN || 'BNCDRApprover', msc: inp.colMSC || 'MSCCDRApprover', status: inp.colStatus || 'ApprovalStatus',
    sent: inp.colSent || 'ApprovalSentFor', start: inp.colStart || 'LevelStartDate', hist: inp.colHist || 'ApprovalHistory',
    route: inp.colRoute || 'RouteNow', notify: inp.colNotify || 'NotifyList',
    rank: inp.colRank || 'CurrentRank', mos: inp.colMOS || 'QualifiedMOS', mscCh: inp.colMSCChoice || 'MSC', bnCh: inp.colBNChoice || 'BN',
  };
  const tz = inp.tz || 'Central Standard Time';
  const days = Math.max(1, parseInt(inp.remind, 10) || 7);
  const fmt = inp.dateFmt || 'M/d/yyyy h:mm tt';
  const NOW_LOCAL = `formatDateTime(convertFromUtc(utcNow(),'${tz}'),'${fmt}')`;
  const STAMP = `formatDateTime(convertFromUtc(utcNow(),'${tz}'),'dd MMM yyyy HHmm')`;
  const NL = "decodeUriComponent('%0A')";
  const GI = "body('Get_item')";
  const SM_NAME = `coalesce(${GI}?['${C.sm}']?['DisplayName'], ${GI}?['Title'], 'Soldier')`;
  const LINK = `${GI}?['{Link}']`;
  const TO_ALL = "@{join(variables('varNotify'),';')}";
  const APPROVER = "outputs('Approver_Email')";
  const F = 'font-family:Segoe UI,Arial;';

  const spUpdate = bodyName => ({ type: 'OpenApiConnection', inputs: { host: host('shared_sharepointonline', 'HttpRequest'), parameters: {
    dataset: "@outputs('Settings')?['siteUrl']", 'parameters/method': 'POST',
    'parameters/uri': "_api/web/lists(guid'@{outputs('Settings')?['listId']}')/items(@{triggerOutputs()?['body/ID']})/validateUpdateListItem",
    'parameters/headers': { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' },
    'parameters/body': `@{string(outputs('${bodyName}'))}` }, authentication: AUTH } });
  const email = (to, subject, html, cc) => {
    const p = { 'emailMessage/To': to, 'emailMessage/Subject': subject, 'emailMessage/Body': html, 'emailMessage/Importance': 'Normal' };
    if (cc) p['emailMessage/Cc'] = cc;
    return { type: 'OpenApiConnection', inputs: { host: host('shared_office365', 'SendEmailV2'), parameters: p, authentication: AUTH } };
  };
  const statusHtml = (statusExpr, actionExpr, histExpr) =>
    `<p style="${F}font-size:14px"><b>Nomination status update</b></p>`
    + `<table style="${F}font-size:13px;border-collapse:collapse" cellpadding="6" border="1">`
    + `<tr><td><b>Soldier</b></td><td>@{${SM_NAME}}</td></tr>`
    + `<tr><td><b>Unit-Last Name</b></td><td>@{${GI}?['Title']}</td></tr>`
    + `<tr><td><b>MSC / BN</b></td><td>@{${GI}?['${C.mscCh}']?['Value']} / @{${GI}?['${C.bnCh}']?['Value']}</td></tr>`
    + `<tr><td><b>New status</b></td><td>@{${statusExpr}}</td></tr>`
    + `<tr><td><b>Action</b></td><td>@{${actionExpr}}</td></tr></table>`
    + `<p style="${F}font-size:13px"><a href="@{${LINK}}">Open the item in SharePoint</a></p>`
    + `<p style="${F}font-size:13px"><b>Approval history (newest first)</b><br>@{replace(${histExpr}, ${NL}, '<br>')}</p>`
    + `<p style="${F}font-size:11px;color:#666">Automated message from the approval flow. You get it because you are the nominee, the submitter, a prior approver, or the tracking mailbox.</p>`;

  const card = mode => {
    const body = [
      { type: 'TextBlock', size: 'Medium', weight: 'Bolder', wrap: true, text: mode === 'approve' ? 'Nomination: action required' : 'Nomination: returned to you' },
      { type: 'TextBlock', wrap: true, color: 'Attention', weight: 'Bolder', text: "@{variables('varCardNote')}", isVisible: "@not(empty(variables('varCardNote')))" },
      { type: 'TextBlock', wrap: true, text: mode === 'approve'
        ? "Your step: @{outputs('Stage')?['label']}. Review the nomination, add a comment, then Approve or Deny."
        : 'Your nomination was returned for correction. Read the comment in the history below, open the item and fix it, then select Resubmit. Routing restarts with your FTS POC.' },
      { type: 'FactSet', facts: [
        { title: 'Soldier', value: `@{${SM_NAME}}` }, { title: 'Rank', value: `@{${GI}?['${C.rank}']?['Value']}` },
        { title: 'Qualified MOS', value: `@{${GI}?['${C.mos}']?['Value']}` },
        { title: 'MSC / BN', value: `@{${GI}?['${C.mscCh}']?['Value']} / @{${GI}?['${C.bnCh}']?['Value']}` },
        { title: 'Unit-Last Name', value: `@{${GI}?['Title']}` }] },
      { type: 'TextBlock', weight: 'Bolder', text: 'Approval history (newest first)', wrap: true },
      { type: 'TextBlock', wrap: true, isSubtle: true, text: `@{coalesce(${GI}?['${C.hist}'], 'No actions yet.')}` },
    ];
    let actions;
    if (mode === 'approve') {
      body.push({ type: 'Input.Text', id: 'comment', label: 'Comment (required)', isMultiline: true, isRequired: true, errorMessage: 'A comment is required.' },
        { type: 'Input.Text', id: 'nextApprover', style: 'Email', label: "Next approver email (required to approve): @{outputs('Stage')?['nextLabel']}",
          placeholder: 'first.m.last.mil@army.mil', isVisible: "@not(outputs('Stage')?['final'])" });
      actions = [{ type: 'Action.OpenUrl', title: 'Open item', url: `@{${LINK}}` },
        { type: 'Action.Submit', id: 'approve', title: 'Approve', style: 'positive', data: { decision: 'approve' } },
        { type: 'Action.Submit', id: 'deny', title: 'Deny / Return', style: 'destructive', data: { decision: 'deny' } }];
    } else {
      body.push({ type: 'Input.Text', id: 'comment', label: 'Comment (required): what did you fix?', isMultiline: true, isRequired: true, errorMessage: 'A comment is required.' });
      actions = [{ type: 'Action.OpenUrl', title: 'Open item to fix', url: `@{${LINK}}` },
        { type: 'Action.Submit', id: 'resubmit', title: 'Resubmit', style: 'positive', data: { decision: 'resubmit' } }];
    }
    return { type: 'AdaptiveCard', $schema: 'http://adaptivecards.io/schemas/adaptive-card.json', version: '1.4', body, actions };
  };
  const createChat = member => ({ type: 'OpenApiConnection', inputs: { host: host('shared_teams', 'CreateChat'),
    parameters: { 'body/members': member, 'body/topic': `${inp.chatTopic || 'Nomination'} - @{${SM_NAME}}` }, authentication: AUTH } });
  const postCard = (chatAction, cardCompose) => ({ type: 'OpenApiConnectionWebhook', inputs: { host: host('shared_teams', 'PostCardAndWaitForResponse'),
    parameters: { poster: 'User', location: 'Group chat', 'body/recipient/groupChatId': `@body('${chatAction}')?['id']`,
      'body/body/messageBody': `@{string(outputs('${cardCompose}'))}`, 'body/body/updateMessage': 'Response recorded. Thank you.', 'body/body/shouldUpdateCard': true },
    authentication: AUTH }, limit: { timeout: `P${days}D` } });
  const resp = (a, k) => `body('${a}')?['data']?['${k}']`;

  /* ---- approval branch ---- */
  const lookup = chain([
    ['Lookup_Next_Approver', { type: 'OpenApiConnection', inputs: { host: host('shared_office365users', 'UserProfile_V2'),
      parameters: { id: `@trim(coalesce(${resp('Post_Approval_Card', 'nextApprover')}, 'missing'))` }, authentication: AUTH } }],
    ['Set_Next_Email', setvar('varNextEmail', "@toLower(coalesce(body('Lookup_Next_Approver')?['mail'], body('Lookup_Next_Approver')?['userPrincipalName']))")],
    ['Set_Responded_After_Lookup', setvar('varResponded', true)],
  ]);
  lookup.Set_Note_Bad_Email = { ...setvar('varCardNote', `@{concat('Could not find ''', coalesce(${resp('Post_Approval_Card', 'nextApprover')}, '(blank)'), ''' in the directory. To approve, enter the next approver''s full email address and try again.')}`),
    runAfter: { Lookup_Next_Approver: ['Failed', 'TimedOut'] } };

  const handle = { type: 'Scope', runAfter: { Post_Approval_Card: ['Succeeded'] }, actions: chain([
    ['Set_Decision', setvar('varDecision', `@toLower(coalesce(${resp('Post_Approval_Card', 'decision')}, body('Post_Approval_Card')?['submitActionId'], ''))`)],
    ['Set_Comment', setvar('varComment', `@trim(coalesce(${resp('Post_Approval_Card', 'comment')}, ''))`)],
    ['Set_Responder', setvar('varResponder', `@coalesce(body('Post_Approval_Card')?['responder']?['displayName'], body('Post_Approval_Card')?['responder']?['email'], ${APPROVER})`)],
    ['Comment_Provided', { type: 'If', expression: { and: [{ not: { equals: ["@variables('varComment')", ''] } }] },
      actions: { Needs_Next_Approver: { type: 'If', runAfter: {},
        expression: { and: [{ equals: ["@variables('varDecision')", 'approve'] }, { equals: ["@outputs('Stage')?['final']", false] }] },
        actions: lookup,
        else: { actions: chain([['Clear_Next_Email', setvar('varNextEmail', '')], ['Set_Responded_No_Lookup', setvar('varResponded', true)]]) } } },
      else: { actions: { Set_Note_Comment: { ...setvar('varCardNote', 'A comment is required. Please respond again.'), runAfter: {} } } } }],
  ]) };

  const waitApprover = chain([['Approval_Card', compose(card('approve'))], ['Post_Approval_Card', postCard('Create_Chat_Approver', 'Approval_Card')]]);
  waitApprover.Send_Approver_Reminder = { ...email("@{outputs('Approver_Email')}", `REMINDER: nomination awaiting your action - @{${SM_NAME}}`,
    `<p style="${F}font-size:14px">The nomination for <b>@{${SM_NAME}}</b> has waited on you (@{outputs('Stage')?['label']}) for another ${days} days. `
    + `A fresh card is in your Teams chat titled <b>${inp.chatTopic || 'Nomination'} - @{${SM_NAME}}</b>. Add a comment and Approve or Deny there.</p>`
    + `<p style="${F}font-size:13px"><a href="@{${LINK}}">Open the item in SharePoint</a></p>`), runAfter: { Post_Approval_Card: ['TimedOut'] } };
  waitApprover.Set_Note_Reminder = { ...setvar('varCardNote', 'Reminder: this nomination is still waiting on you.'), runAfter: { Send_Approver_Reminder: ['Succeeded', 'Failed'] } };
  waitApprover.Handle_Approval_Response = handle;

  const approved = chain([
    ['History_Line_Approve', compose(`@concat(${STAMP}, ' | ', outputs('Stage')?['label'], ' | APPROVED by ', variables('varResponder'), if(outputs('Stage')?['final'], '', concat(' | Next: ', variables('varNextEmail'))), ' | Comment: ', variables('varComment'))`)],
    ['New_History_Approve', compose(`@concat(outputs('History_Line_Approve'), ${NL}, coalesce(${GI}?['${C.hist}'], ''))`)],
    ['Notify_Add_Approver', compose(`@union(variables('varNotify'), createArray(${APPROVER}))`)],
    ['Set_Notify_Approver', setvar('varNotify', "@outputs('Notify_Add_Approver')")],
    ['Body_Approve', compose({ formValues: '@union(createArray('
      + [fvx(C.status, "outputs('Stage')?['nextStatus']"), fvx(C.sent, "outputs('Stage')?['nextLabel']"), fvx(C.start, NOW_LOCAL),
        fvx(C.hist, "outputs('New_History_Approve')"), fvx(C.notify, "join(variables('varNotify'), ';')")].join(',') + '), '
      + "if(outputs('Stage')?['final'], createArray(), createArray(setProperty(setProperty(json('{}'), 'FieldName', outputs('Stage')?['nextCol']), 'FieldValue', concat('[{''Key'':''i:0#.f|membership|', variables('varNextEmail'), '''}]')))))",
      bNewDocumentUpdate: false })],
    ['Update_Item_Approved', spUpdate('Body_Approve')],
    ['Email_Status_Approved', email(TO_ALL, `Nomination: @{${SM_NAME}} - @{outputs('Stage')?['nextStatus']}`,
      statusHtml("outputs('Stage')?['nextStatus']",
        "concat(outputs('Stage')?['label'], ' approved (', variables('varResponder'), '). ', if(outputs('Stage')?['final'], 'Nomination fully approved.', concat('Now with ', outputs('Stage')?['nextLabel'], ': ', variables('varNextEmail'), '.')), ' Comment: ', variables('varComment'))",
        "outputs('New_History_Approve')"),
      "@{if(outputs('Stage')?['final'], '', variables('varNextEmail'))}")],
    ['Is_Final_Approval', { type: 'If', expression: { and: [{ equals: ["@outputs('Stage')?['final']", true] }] },
      actions: { Set_Done_Final: { ...setvar('varDone', true), runAfter: {} } }, else: { actions: {} } }],
  ]);
  const denied = chain([
    ['History_Line_Deny', compose(`@concat(${STAMP}, ' | ', outputs('Stage')?['label'], ' | DENIED / RETURNED to Soldier by ', variables('varResponder'), ' | Comment: ', variables('varComment'))`)],
    ['New_History_Deny', compose(`@concat(outputs('History_Line_Deny'), ${NL}, coalesce(${GI}?['${C.hist}'], ''))`)],
    ['Notify_Add_Denier', compose(`@union(variables('varNotify'), createArray(${APPROVER}))`)],
    ['Set_Notify_Denier', setvar('varNotify', "@outputs('Notify_Add_Denier')")],
    ['Body_Deny', compose({ formValues: [fv(C.status, STATUS.back), fv(C.sent, 'Nominated SM - returned for correction'), fv(C.start, `@{${NOW_LOCAL}}`),
      fv(C.hist, "@{outputs('New_History_Deny')}"), fv(C.notify, "@{join(variables('varNotify'), ';')}")], bNewDocumentUpdate: false })],
    ['Update_Item_Denied', spUpdate('Body_Deny')],
    ['Email_Status_Denied', email(TO_ALL, `Nomination: @{${SM_NAME}} - ${STATUS.back} (returned to Soldier)`,
      statusHtml("'Rejected - returned to the Soldier for correction'", "concat(outputs('Stage')?['label'], ' denied (', variables('varResponder'), '). Comment: ', variables('varComment'))", "outputs('New_History_Deny')"))],
  ]);
  const paused = chain([
    ['Body_Paused', compose({ formValues: [fv(C.sent, "@{concat('PAUSED - no approver in ', outputs('Stage')?['approverCol'])}")], bNewDocumentUpdate: false })],
    ['Update_Item_Paused', spUpdate('Body_Paused')],
    ['Email_Paused', email(TO_ALL, `Nomination: @{${SM_NAME}} - routing PAUSED (approver missing)`,
      `<p style="${F}font-size:14px">Routing for the nomination of <b>@{${SM_NAME}}</b> paused at <b>@{variables('varStatus')}</b>: the approver column <b>@{outputs('Stage')?['approverCol']}</b> is empty on the item.</p>`
      + `<p style="${F}font-size:13px">To restart: fill in that person column, then set <b>${C.route}</b> to Yes on the item.</p><p style="${F}font-size:13px"><a href="@{${LINK}}">Open the item</a></p>`)],
    ['Set_Done_Paused', setvar('varDone', true)],
  ]);
  const approvalBranch = chain([
    ['Stage', compose("@outputs('Stage_Map')?[variables('varStatus')]")],
    ['Approver_Email', compose(`@toLower(coalesce(${GI}?[outputs('Stage')?['approverCol']]?['Email'], ''))`)],
    ['Approver_Present', { type: 'If', expression: { and: [{ not: { equals: ["@outputs('Approver_Email')", ''] } }] },
      actions: chain([
        ['Create_Chat_Approver', createChat("@{outputs('Approver_Email')}")],
        ['Reset_Responded', setvar('varResponded', false)],
        ['Reset_Note', setvar('varCardNote', '')],
        ['Wait_For_Approver', { type: 'Until', expression: "@equals(variables('varResponded'), true)", limit: { count: 60, timeout: 'P30D' }, actions: waitApprover }],
        ['Approved_Or_Denied', { type: 'If', runAfter: { Wait_For_Approver: ['Succeeded', 'Failed'] },
          expression: { and: [{ equals: ["@variables('varDecision')", 'approve'] }] }, actions: approved, else: { actions: denied } }],
      ]),
      else: { actions: paused } }],
  ]);

  /* ---- resubmit branch ---- */
  const waitSoldier = chain([['Resubmit_Card', compose(card('resubmit'))], ['Post_Resubmit_Card', postCard('Create_Chat_Soldier', 'Resubmit_Card')]]);
  waitSoldier.Send_Soldier_Reminder = { ...email("@{outputs('Soldier_Email')}", 'REMINDER: your nomination is waiting for your correction',
    `<p style="${F}font-size:14px">Your nomination was returned for correction and is still waiting on you. Check your Teams chat titled <b>${inp.chatTopic || 'Nomination'} - @{${SM_NAME}}</b>, fix the item, then select Resubmit.</p>`
    + `<p style="${F}font-size:13px"><a href="@{${LINK}}">Open the item</a></p>`), runAfter: { Post_Resubmit_Card: ['TimedOut'] } };
  waitSoldier.Set_Note_Soldier_Reminder = { ...setvar('varCardNote', 'Reminder: your nomination is still waiting for your correction.'), runAfter: { Send_Soldier_Reminder: ['Succeeded', 'Failed'] } };
  waitSoldier.Handle_Resubmit = { type: 'Scope', runAfter: { Post_Resubmit_Card: ['Succeeded'] }, actions: chain([
    ['Set_Comment_Resub', setvar('varComment', `@trim(coalesce(${resp('Post_Resubmit_Card', 'comment')}, ''))`)],
    ['Set_Responder_Resub', setvar('varResponder', "@coalesce(body('Post_Resubmit_Card')?['responder']?['displayName'], outputs('Soldier_Email'))")],
    ['Resub_Comment_Provided', { type: 'If', expression: { and: [{ not: { equals: ["@variables('varComment')", ''] } }] },
      actions: { Set_Responded_Resub: { ...setvar('varResponded', true), runAfter: {} } },
      else: { actions: { Set_Note_Resub_Comment: { ...setvar('varCardNote', 'A comment is required. Please respond again.'), runAfter: {} } } } }],
  ]) };
  const resubmitBranch = chain([
    ['Soldier_Email', compose(`@toLower(coalesce(${GI}?['${C.sm}']?['Email'], ${GI}?['Author']?['Email']))`)],
    ['Create_Chat_Soldier', createChat("@{outputs('Soldier_Email')}")],
    ['Reset_Responded_Resub', setvar('varResponded', false)],
    ['Reset_Note_Resub', setvar('varCardNote', '')],
    ['Wait_For_Soldier', { type: 'Until', expression: "@equals(variables('varResponded'), true)", limit: { count: 60, timeout: 'P30D' }, actions: waitSoldier }],
    ['History_Line_Resub', { ...compose(`@concat(${STAMP}, ' | Nominated SM | RESUBMITTED by ', variables('varResponder'), ' | Comment: ', variables('varComment'))`), runAfter: { Wait_For_Soldier: ['Succeeded', 'Failed'] } }],
    ['New_History_Resub', compose(`@concat(outputs('History_Line_Resub'), ${NL}, coalesce(${GI}?['${C.hist}'], ''))`)],
    ['Body_Resub', compose({ formValues: [fv(C.status, STATUS.fts), fv(C.sent, 'Home Unit FTS POC'), fv(C.start, `@{${NOW_LOCAL}}`),
      fv(C.hist, "@{outputs('New_History_Resub')}"), fv(C.notify, "@{join(variables('varNotify'), ';')}")], bNewDocumentUpdate: false })],
    ['Update_Item_Resubmitted', spUpdate('Body_Resub')],
    ['Email_Status_Resubmitted', email(TO_ALL, `Nomination: @{${SM_NAME}} - Resubmitted (${STATUS.fts})`,
      statusHtml(`'${STATUS.fts}'`, "concat('Soldier resubmitted the nomination. Comment: ', variables('varComment'))", "outputs('New_History_Resub')"))],
  ]);

  const mainLoop = chain([
    ['Get_item', { type: 'OpenApiConnection', inputs: { host: host('shared_sharepointonline', 'GetItem'), parameters: {
      dataset: "@outputs('Settings')?['siteUrl']", table: "@outputs('Settings')?['listId']", id: "@triggerOutputs()?['body/ID']" }, authentication: AUTH } }],
    ['Set_Status', setvar('varStatus', `@coalesce(${GI}?['${C.status}']?['Value'], '${STATUS.fts}')`)],
    ['Route_By_Status', { type: 'Switch', expression: "@variables('varStatus')", cases: {
      Case_Approved: { case: STATUS.ok, actions: { Set_Done_Approved: { ...setvar('varDone', true), runAfter: {} } } },
      Case_Rejected: { case: STATUS.back, actions: resubmitBranch } }, default: { actions: approvalBranch } }],
  ]);

  const stageMap = {
    [STATUS.fts]: { label: 'Home Unit FTS POC', approverCol: C.fts, nextStatus: STATUS.co, nextCol: C.co, nextLabel: 'Company Commander or delegate', final: false },
    [STATUS.co]: { label: 'Company Commander', approverCol: C.co, nextStatus: STATUS.bn, nextCol: C.bn, nextLabel: 'Battalion Commander or delegate', final: false },
    [STATUS.bn]: { label: 'Battalion Commander', approverCol: C.bn, nextStatus: STATUS.msc, nextCol: C.msc, nextLabel: 'MSC/BDE Commander or delegate', final: false },
    [STATUS.msc]: { label: 'MSC/BDE Commander', approverCol: C.msc, nextStatus: STATUS.ok, nextCol: '', nextLabel: 'Complete - approved at all echelons', final: true },
  };
  const T = k => `triggerOutputs()?['body/${k}']`;
  const notifyInit = `@union(createArray(toLower(coalesce(${T(C.sm + '/Email')}, ''))), createArray(toLower(coalesce(${T('Author/Email')}, ''))), `
    + `createArray(toLower(coalesce(${T(C.fts + '/Email')}, ''))), createArray(toLower(outputs('Settings')?['g2Mailbox'])), split(toLower(coalesce(${T(C.notify)}, '')), ';'))`;
  const subName = `coalesce(${T(C.sm + '/DisplayName')}, ${T('Title')})`;

  const actions = chain([
    ['Settings', compose({ siteUrl: site, listId, g2Mailbox: g2, reminderEveryDays: days })],
    ['Stage_Map', compose(stageMap)],
    ['Init_varStatus', initvar('varStatus', 'string', '')],
    ['Init_varDone', initvar('varDone', 'boolean', false)],
    ['Init_varResponded', initvar('varResponded', 'boolean', false)],
    ['Init_varCardNote', initvar('varCardNote', 'string', '')],
    ['Init_varDecision', initvar('varDecision', 'string', '')],
    ['Init_varComment', initvar('varComment', 'string', '')],
    ['Init_varNextEmail', initvar('varNextEmail', 'string', '')],
    ['Init_varResponder', initvar('varResponder', 'string', '')],
    ['Init_varNotify', initvar('varNotify', 'array', notifyInit)],
    ['Remove_Blank_Emails', { type: 'Query', inputs: { from: "@variables('varNotify')", where: "@not(equals(trim(item()), ''))" } }],
    ['Set_Notify_Clean', setvar('varNotify', "@body('Remove_Blank_Emails')")],
    ['Body_Start', compose({ formValues: [fv(C.route, '0'), fv(C.notify, "@{join(variables('varNotify'), ';')}")], bNewDocumentUpdate: false })],
    ['Update_Item_RouteNow_Off', spUpdate('Body_Start')],
    ['Is_New_Submission', { type: 'If', expression: { or: [{ equals: [`@coalesce(${T(C.status + '/Value')}, '')`, ''] }] },
      actions: chain([
        ['History_Line_Submit', compose(`@concat(${STAMP}, ' | Submitted | Routed to Home Unit FTS POC: ', toLower(coalesce(${T(C.fts + '/Email')}, '(none)')))`)],
        ['Body_Submit', compose({ formValues: [fv(C.status, STATUS.fts), fv(C.sent, 'Home Unit FTS POC'), fv(C.start, `@{${NOW_LOCAL}}`),
          fv(C.hist, `@{concat(outputs('History_Line_Submit'), ${NL}, coalesce(${T(C.hist)}, ''))}`)], bNewDocumentUpdate: false })],
        ['Update_Item_Submitted', spUpdate('Body_Submit')],
        ['Email_Status_Submitted', email(TO_ALL, `Nomination: @{${subName}} - Submitted (${STATUS.fts})`,
          `<p style="${F}font-size:14px">A nomination for <b>@{${subName}}</b> was submitted and sent to the Home Unit FTS POC (@{${T(C.fts + '/DisplayName')}}) for approval.</p>`
          + `<p style="${F}font-size:13px"><a href="@{${T('{Link}')}}">Open the item</a></p>`)],
      ]), else: { actions: {} } }],
    ['Route_Until_Complete', { type: 'Until', expression: "@equals(variables('varDone'), true)", limit: { count: 100, timeout: 'P30D' }, actions: mainLoop }],
  ]);

  const triggers = { When_an_item_is_created_or_modified: {
    type: 'OpenApiConnection', recurrence: { interval: 1, frequency: 'Minute' }, splitOn: "@triggerOutputs()?['body/value']",
    conditions: [{ expression: `@equals(triggerOutputs()?['body/${C.route}'], true)` }],
    inputs: { host: host('shared_sharepointonline', 'GetOnUpdatedItems'), parameters: { dataset: site, table: listId }, authentication: AUTH } } };

  const notes = [
    'Post Approval Card, Post Resubmit Card: Post as = User, Post in = Group chat, Group chat = Conversation ID from the Create Chat card above it. If any box is blank after import, pick them again (DoD tenants can map Teams fields differently). Settings → Timeout should read P' + days + 'D.',
    'Create Chat Approver, Create Chat Soldier: Members and Topic should be filled in. If “Create a chat” errors about members, add a second member (a backup admin) separated by ;.',
    `When an item is created or modified: check Site and List, and Settings → Trigger conditions = @equals(triggerOutputs()?['body/${C.route}'], true).`,
  ];
  return { triggers, actions, missing, notes };
}

/* ------------------------------------------------------------------ */
/* Recipe: inputs, preview cards, Guided Build                          */
/* ------------------------------------------------------------------ */
export function approvalChainRecipe() {
  const inputs = [
    { id: 'site', label: 'SharePoint / Teams site URL', req: true, ph: 'https://<tenant>.sharepoint-mil.us/teams/YourTeam', help: 'The site that holds the nomination list, up to /teams/<name> or /sites/<name>.' },
    { id: 'listName', label: 'List name (for the steps and SOP)', req: true, ph: 'MNARNG Federated Intelligence Support (FIS) OML' },
    { id: 'listId', label: 'List ID', req: true, ph: 'Paste the List settings address, or just the ID', help: 'Open List settings and copy the address. It ends with List=%7B…%7D. Paste the whole address; the ID is pulled out of it.' },
    { id: 'g2', label: 'Mailbox that gets every status email', req: true, ph: 'section.list.mailbox@army.mil', help: 'Your staff section’s group mailbox. It is copied on every status change.' },
    { id: 'chatTopic', label: 'Teams chat title prefix', def: 'FIS OML', help: 'Approvers see a chat from you titled “<this> - <Soldier name>”.' },
    { id: 'remind', label: 'Remind an approver after (days)', def: '7', help: 'The card times out, an email reminder goes out, and a fresh card is posted. Repeats until they act.' },
    { id: 'tz', label: 'Time zone for history stamps', def: 'Central Standard Time', type: 'select',
      options: [['Eastern Standard Time', 'Eastern'], ['Central Standard Time', 'Central'], ['Mountain Standard Time', 'Mountain'], ['Pacific Standard Time', 'Pacific'], ['Alaskan Standard Time', 'Alaska'], ['Hawaiian Standard Time', 'Hawaii']] },
    { id: 'dateFmt', label: 'Level Start Date format (site regional setting)', def: 'M/d/yyyy h:mm tt', help: 'US English sites use M/d/yyyy h:mm tt. Change only if the site uses another regional format.' },
    { id: 'colSM', label: 'Internal name: Nominated SM (Person)', def: 'NominatedSM', help: 'List settings → click the column → the address ends with Field=<internal name>. Check every name below the same way.' },
    { id: 'colFTS', label: 'Internal name: Home Unit FTS POC (Person)', def: 'HomeUnitFTSPOC' },
    { id: 'colCO', label: 'Internal name: Company CDR Approver (Person)', def: 'CompanyCDRApprover' },
    { id: 'colBN', label: 'Internal name: BN CDR Approver (Person)', def: 'BNCDRApprover' },
    { id: 'colMSC', label: 'Internal name: MSC CDR Approver (Person)', def: 'MSCCDRApprover' },
    { id: 'colStatus', label: 'Internal name: Approval Status (Choice)', def: 'ApprovalStatus', help: `Choices must be exactly: ${Object.values(STATUS).join(', ')}.` },
    { id: 'colSent', label: 'Internal name: Approval Sent For (text)', def: 'ApprovalSentFor' },
    { id: 'colStart', label: 'Internal name: Level Start Date (date)', def: 'LevelStartDate' },
    { id: 'colHist', label: 'Internal name: Approval History (multi-line, plain text)', def: 'ApprovalHistory' },
    { id: 'colRoute', label: 'Internal name: Route Now (new Yes/No, default Yes)', def: 'RouteNow' },
    { id: 'colNotify', label: 'Internal name: Notify List (new multi-line, plain text)', def: 'NotifyList' },
    { id: 'colRank', label: 'Internal name: Current Rank (Choice, shown on the card)', def: 'CurrentRank' },
    { id: 'colMOS', label: 'Internal name: Qualified MOS (Choice, shown on the card)', def: 'QualifiedMOS' },
    { id: 'colMSCChoice', label: 'Internal name: MSC (Choice)', def: 'MSC' },
    { id: 'colBNChoice', label: 'Internal name: BN (Choice)', def: 'BN' },
  ];

  const S = (id, label, v, o = {}) => ({ id, label, kind: 'auto', v, ...o });
  const U = (id, label, v, o = {}) => ({ id, label, kind: 'user', v, ...o });
  const SP = (id, title, search, fields, o = {}) => ({ id, title, ic: 'sp', g: 'S', conn: 'SharePoint', doc: 'sharepoint', search, fields, ...o });
  const DO = (id, title, search, fields, o = {}) => ({ id, title, rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search, fields, ...o });
  const V = (id, title, fields, o = {}) => ({ id, title, rename: true, ic: 'ctl', g: '𝑥', conn: 'Variables', doc: 'variables', search: 'Set variable', fields, ...o });
  const TM = (id, title, search, fields, o = {}) => ({ id, title, rename: true, ic: 'tm', g: 'T', conn: 'Microsoft Teams', doc: 'teams', search, fields, ...o });
  const OL = (id, title, fields, o = {}) => ({ id, title, rename: true, ic: 'ol', g: 'O', conn: 'Office 365 Outlook', doc: 'outlook', search: 'Send an email (V2)', fields, ...o });
  const HTTP = (id, title, bodyName, why) => SP(id, title, 'Send an HTTP request to SharePoint', [
    S('site', 'Site Address', "outputs('Settings')?['siteUrl']", { expr: true }), S('m', 'Method', 'POST'),
    S('uri', 'Uri', "_api/web/lists(guid'@{outputs('Settings')?['listId']}')/items(@{triggerOutputs()?['body/ID']})/validateUpdateListItem"),
    S('h', 'Headers', 'Accept + Content-Type = application/json;odata=nometadata'),
    S('body', 'Body', `@{string(outputs('${bodyName}'))}`, { why })], { rename: true });
  const cardNote = 'Post as User · Post in Group chat (Flow bot is not supported in DoD)';

  const nodes = [
    SP('trg', 'When an item is created or modified', 'When an item is created or modified', [
      U('site', 'Site Address', '{{site}}', { req: true }), U('list', 'List Name', '{{listName}}', { req: true })],
      { doc: 'spFlowList', settings: [S('tc', 'Trigger conditions', "@equals(triggerOutputs()?['body/{{colRoute}}'], true)", { why: 'Runs only when Route Now = Yes, so the flow’s own updates never start a second run.' })] }),
    DO('set', 'Settings', 'Compose', [S('in', 'Inputs', '{"siteUrl": "{{site}}", "listId": "<from List ID>", "g2Mailbox": "{{g2}}"}', { why: 'One place to change the site, list and mailbox later.' })], { doc: 'expr' }),
    DO('map', 'Stage Map', 'Compose', [S('in', 'Inputs', 'Per status: label, approverCol, nextStatus, nextCol, nextLabel, final (Guided Build has the JSON)', { why: 'One set of cards handles all four echelons by looking up the current status here.' })], { doc: 'expr' }),
    V('vars', 'Initialize variables (x9)', [S('v', 'Variables', 'varStatus, varDone, varResponded, varCardNote, varDecision, varComment, varNextEmail, varResponder (String/Boolean) + varNotify (Array)')], { search: 'Initialize variable', rename: false }),
    DO('clean', 'Remove Blank Emails', 'Filter array', [S('from', 'From', "variables('varNotify')", { expr: true }), S('cond', 'Condition (advanced mode)', "@not(equals(trim(item()), ''))", { expr: true })]),
    HTTP('off', 'Update item RouteNow Off', 'Body_Start', 'Turns Route Now off right away and saves the notify list.'),
    { id: 'isnew', title: 'Is New Submission', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition',
      fields: [S('left', 'Choose a value', "coalesce(triggerOutputs()?['body/{{colStatus}}/Value'], '')", { expr: true }), S('op', 'Operator', 'is equal to'), S('right', 'Choose a value', '(leave blank)')],
      yes: [HTTP('sub', 'Update item Submitted', 'Body_Submit', `Status ${STATUS.fts}, Sent For, Level Start Date, first history line.`),
        OL('subm', 'Email Status Submitted', [S('to', 'To', "join(variables('varNotify'),';')", { expr: true }), S('subj', 'Subject', 'Nomination: <name> - Submitted')])], no: [] },
    { id: 'loop', title: 'Route Until Complete', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', doc: 'limits', search: 'Do until',
      fields: [S('until', 'Loop until', "variables('varDone') is equal to true", { expr: true }), S('lim', 'Change limits', 'Count 100 · Timeout P30D', { why: 'A run can last 30 days at most. Route Now = Yes restarts from the current status.' })],
      children: [
        SP('get', 'Get item', 'Get item', [S('site', 'Site Address', "outputs('Settings')?['siteUrl']", { expr: true }), S('list', 'List Name', "outputs('Settings')?['listId']", { expr: true }), S('id', 'Id', "triggerOutputs()?['body/ID']", { expr: true })]),
        V('ss', 'Set Status', [S('v', 'varStatus', `coalesce(body('Get_item')?['{{colStatus}}']?['Value'], '${STATUS.fts}')`, { expr: true })]),
        { id: 'sw', title: 'Route By Status', rename: true, type: 'switch', ic: 'ctl', g: '⑂', conn: 'Control', doc: 'condition', search: 'Switch',
          fields: [S('on', 'On', "variables('varStatus')", { expr: true })],
          cases: [
            { label: `Case: ${STATUS.ok}`, nodes: [V('done', 'Set Done Approved', [S('v', 'varDone', 'true', { expr: true })], { rename: true })] },
            { label: 'Default (Pending …)', nodes: [
              DO('stg', 'Stage', 'Compose', [S('in', 'Inputs', "outputs('Stage_Map')?[variables('varStatus')]", { expr: true })], { doc: 'expr' }),
              DO('ae', 'Approver Email', 'Compose', [S('in', 'Inputs', "toLower(coalesce(body('Get_item')?[outputs('Stage')?['approverCol']]?['Email'], ''))", { expr: true, why: 'Reads whichever person column belongs to the current step.' })], { doc: 'expr' }),
              { id: 'ap', title: 'Approver Present', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition',
                fields: [S('left', 'Choose a value', "outputs('Approver_Email')", { expr: true }), S('op', 'Operator', 'is not equal to'), S('right', 'Choose a value', '(leave blank)')],
                yes: [
                  TM('ca', 'Create Chat Approver', 'Create a chat', [S('mem', 'Members', "outputs('Approver_Email')", { expr: true }), S('top', 'Topic', '{{chatTopic}} - <Soldier name>')]),
                  { id: 'wa', title: 'Wait For Approver', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', doc: 'limits', search: 'Do until',
                    fields: [S('until', 'Loop until', "variables('varResponded') is equal to true", { expr: true }), S('lim', 'Change limits', 'Count 60 · Timeout P30D')],
                    children: [
                      DO('ac', 'Approval Card', 'Compose', [S('in', 'Inputs', 'Adaptive card JSON (Guided Build step “The approval card”)')], { doc: 'expr' }),
                      TM('pac', 'Post Approval Card', 'Post adaptive card and wait for a response', [S('as', 'Post as / in', cardNote), S('chat', 'Group chat', "body('Create_Chat_Approver')?['id']", { expr: true }),
                        S('msg', 'Adaptive Card', "@{string(outputs('Approval_Card'))}"), S('to', 'Settings → Timeout', 'P{{remind}}D', { why: 'When it times out the reminder runs and the loop posts a fresh card.' })]),
                      OL('arm', 'Send Approver Reminder', [S('ra', 'Run after', 'Post Approval Card has timed out'), S('to', 'To', "outputs('Approver_Email')", { expr: true })]),
                      { id: 'har', title: 'Handle Approval Response', rename: true, type: 'scope', ic: 'scope', g: '▤', conn: 'Control', doc: 'scopes', search: 'Scope',
                        fields: [S('ra', 'Run after', 'Post Approval Card is successful')],
                        children: [
                          V('sd', 'Set Decision', [S('v', 'varDecision', "toLower(coalesce(body('Post_Approval_Card')?['data']?['decision'], body('Post_Approval_Card')?['submitActionId'], ''))", { expr: true })]),
                          V('sc', 'Set Comment', [S('v', 'varComment', "trim(coalesce(body('Post_Approval_Card')?['data']?['comment'], ''))", { expr: true })]),
                          { id: 'lk', title: 'Lookup Next Approver', rename: true, ic: 'us', g: 'U', conn: 'Office 365 Users', doc: 'users', search: 'Get user profile (V2)',
                            fields: [S('id', 'User (UPN)', "trim(coalesce(body('Post_Approval_Card')?['data']?['nextApprover'], 'missing'))", { expr: true, why: 'A bad email fails here and the card comes back with a note. Nothing moves.' })] },
                        ] },
                    ] },
                  { id: 'aod', title: 'Approved Or Denied', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition',
                    fields: [S('left', 'Choose a value', "variables('varDecision')", { expr: true }), S('op', 'Operator', 'is equal to'), S('right', 'Choose a value', 'approve'),
                      S('ra', 'Settings → Run after', 'Wait For Approver is successful + has failed')],
                    yes: [HTTP('ua', 'Update item Approved', 'Body_Approve', 'Next status, Sent For, date, history, and the next approver’s person column.'), OL('ea', 'Email Status Approved', [S('to', 'To', "join(variables('varNotify'),';')", { expr: true }), S('cc', 'CC', 'the next approver')])],
                    no: [HTTP('ud', 'Update item Denied', 'Body_Deny', `Status ${STATUS.back} + history line.`), OL('ed', 'Email Status Denied', [S('to', 'To', "join(variables('varNotify'),';')", { expr: true })])] },
                ],
                no: [HTTP('up', 'Update item Paused', 'Body_Paused', 'Approver column empty: pause and email everyone.')] },
            ] },
            { label: `Case: ${STATUS.back}`, nodes: [
              DO('se', 'Soldier Email', 'Compose', [S('in', 'Inputs', "toLower(coalesce(body('Get_item')?['{{colSM}}']?['Email'], body('Get_item')?['Author']?['Email']))", { expr: true })], { doc: 'expr' }),
              TM('cs', 'Create Chat Soldier', 'Create a chat', [S('mem', 'Members', "outputs('Soldier_Email')", { expr: true }), S('top', 'Topic', '{{chatTopic}} - <Soldier name>')]),
              { id: 'ws', title: 'Wait For Soldier', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', doc: 'limits', search: 'Do until',
                fields: [S('until', 'Loop until', "variables('varResponded') is equal to true", { expr: true })],
                children: [
                  DO('rc', 'Resubmit Card', 'Compose', [S('in', 'Inputs', 'Adaptive card: comment (required) + Resubmit button')], { doc: 'expr' }),
                  TM('prc', 'Post Resubmit Card', 'Post adaptive card and wait for a response', [S('as', 'Post as / in', cardNote), S('chat', 'Group chat', "body('Create_Chat_Soldier')?['id']", { expr: true }), S('to', 'Settings → Timeout', 'P{{remind}}D')]),
                  OL('srm', 'Send Soldier Reminder', [S('ra', 'Run after', 'Post Resubmit Card has timed out')]),
                  { id: 'hr', title: 'Handle Resubmit', rename: true, type: 'scope', ic: 'scope', g: '▤', conn: 'Control', doc: 'scopes', search: 'Scope', fields: [S('ra', 'Run after', 'Post Resubmit Card is successful')] },
                ] },
              HTTP('rs', 'Update item Resubmitted', 'Body_Resub', `Status back to ${STATUS.fts} + history line.`),
              OL('rse', 'Email Status Resubmitted', [S('to', 'To', "join(variables('varNotify'),';')", { expr: true })]),
            ] },          ] },
      ] },
  ];
  numberNodes(nodes);

  // Copy-ready JSON for the hand build, from the same builder as the package ({{…}} fill in from Inputs).
  const ph = Object.fromEntries(inputs.map(i => [i.id, `{{${i.id}}}`]));
  const sample = buildApprovalFlow({ ...ph, site: '{{site}}', listId: '00000000-0000-0000-0000-000000000000', g2: '{{g2}}', remind: '7' }).actions;
  const findA = (acts, name) => { for (const [k, a] of Object.entries(acts || {})) { if (k === name) return a;
    const sub = [a.actions, a.else && a.else.actions, a.default && a.default.actions, ...Object.values(a.cases || {}).map(c => c.actions)];
    for (const x of sub) { const m = x && findA(x, name); if (m) return m; } } return null; };
  const js = name => JSON.stringify(findA(sample, name).inputs);
  const CARD = js('Approval_Card'), RCARD = js('Resubmit_Card'), BODY_APPROVE = js('Body_Approve');

  const chapters = ['Prep the list', 'Create the flow', 'Setup actions', 'Route loop', 'The approval card', 'Approve or deny', 'Return to Soldier', 'Test & go live'];
  const s = []; const add = o => s.push(o);
  const stageJson = '{"Pending FTS POC":{"label":"Home Unit FTS POC","approverCol":"{{colFTS}}","nextStatus":"Pending CO CDR","nextCol":"{{colCO}}","nextLabel":"Company Commander or delegate","final":false},"Pending CO CDR":{"label":"Company Commander","approverCol":"{{colCO}}","nextStatus":"Pending BN CDR","nextCol":"{{colBN}}","nextLabel":"Battalion Commander or delegate","final":false},"Pending BN CDR":{"label":"Battalion Commander","approverCol":"{{colBN}}","nextStatus":"Pending MSC CDR","nextCol":"{{colMSC}}","nextLabel":"MSC/BDE Commander or delegate","final":false},"Pending MSC CDR":{"label":"MSC/BDE Commander","approverCol":"{{colMSC}}","nextStatus":"Approved","nextCol":"","nextLabel":"Complete - approved at all echelons","final":true}}';

  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['Route Now', 'Notify List'], spTypes: ['Yes/No · default Yes', 'Multiple lines · plain text'], target: '.sp-cols', title: 'Add two columns to “{{listName}}”',
    text: 'The flow keeps its own state in two new columns. Nothing else about the list changes.',
    do: ['List settings → **Create column** → [[v:Route Now]] · **Yes/No** · Default **Yes**', '**Create column** → [[v:Notify List]] · **Multiple lines of text** · enhanced rich text **off**', 'Approval History → turn **Use enhanced rich text** off (plain text keeps the line breaks)', 'Forms editor → Form fields: leave both new columns, the approver columns and the Approval columns **unchecked**. Home Unit FTS POC stays on the form.'],
    why: 'Route Now is the on-switch: the flow only starts when it is Yes, flips it to No, and you set it back to Yes to restart a stalled item.' });
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['{{colSM}}', '{{colFTS}}', '{{colCO}}', '{{colBN}}', '{{colMSC}}', '{{colStatus}}', '{{colHist}}'], spTypes: ['Person', 'Person', 'Person', 'Person', 'Person', 'Choice', 'Multiple lines'], target: '.sp-cols', title: 'Check internal names and choices',
    do: ['List settings → click each column → the address ends with **Field=<internal name>**. Fix any that differ on the Inputs tab', `Approval Status choices, exactly: [[v:${Object.values(STATUS).join(', ')}]]`, 'Copy the List settings address into **List ID** on the Inputs tab (the ID is pulled out of it)'],
    why: 'Old-style columns hide spaces as _x0020_ (Nominated_x0020_SM). One wrong name = a blank card field or an update that silently skips.' });
  add({ ch: 0, screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Permissions',
    do: ['You (flow owner): **Edit** on the list + a Teams license. Every card and email comes from your account', 'Soldiers: List settings → Advanced settings → **Create items and edit items that were created by the user**, and Contribute on the list, so they can fix a returned nomination', 'Approvers need nothing on the list to approve. Read access only if they want **Open item**'] });

  add({ ch: 1, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)', do: ['Go to [[v:https://make.powerautomate.appsplatform.us]] → **+ Create**'], doc: 'usgov' });
  add({ ch: 1, screen: 'pa-home', home: 'tiles', target: '[data-tile="automated"]', title: 'Pick “Automated cloud flow”', do: ['Click **Automated cloud flow** → name [[v:{{chatTopic}} Approval Chain]]', 'Trigger: search [[v:When an item is created or modified]] (SharePoint) → **Create**'] });
  add({ ch: 1, screen: 'designer', show: ['trg'], sel: 'trg', panel: 'settings', target: '[data-node="trg"]', title: 'Trigger: site, list, condition',
    do: ['Site Address [[v:{{site}}]] · List Name [[v:{{listName}}]]', "**Settings** → Trigger conditions → **+ Add** → [[v:@equals(triggerOutputs()?['body/{{colRoute}}'], true)]]"],
    why: 'Without the condition every update the flow makes would start another run.', doc: 'trigger' });

  add({ ch: 2, screen: 'designer', show: ['trg', 'set', 'map'], sel: 'map', panel: 'params', target: '[data-node="map"]', title: 'Settings and Stage Map',
    do: ['**Compose** → rename [[v:Settings]] → [[v:{"siteUrl":"{{site}}","listId":"<your List ID>","g2Mailbox":"{{g2}}"}]]', `**Compose** → rename [[v:Stage Map]] → paste [[v:${stageJson}]]`],
    why: 'The Stage Map is why there is one approval card instead of four: each status looks up who approves, which column to fill next, and whether it is the last step.' });
  add({ ch: 2, screen: 'designer', show: ['trg', 'set', 'map', 'vars', 'clean'], sel: 'vars', panel: 'params', target: '[data-node="vars"]', title: 'Nine variables',
    do: ['**Initialize variable** x8: [[v:varStatus]], [[v:varCardNote]], [[v:varDecision]], [[v:varComment]], [[v:varNextEmail]], [[v:varResponder]] (String, blank) · [[v:varDone]], [[v:varResponded]] (Boolean, false)',
      `[[v:varNotify]] (Array) → fx [[v:union(createArray(toLower(coalesce(triggerOutputs()?['body/{{colSM}}/Email'], ''))), createArray(toLower(coalesce(triggerOutputs()?['body/Author/Email'], ''))), createArray(toLower(coalesce(triggerOutputs()?['body/{{colFTS}}/Email'], ''))), createArray(toLower(outputs('Settings')?['g2Mailbox'])), split(toLower(coalesce(triggerOutputs()?['body/{{colNotify}}'], '')), ';'))]]`,
      "**Filter array** → rename [[v:Remove Blank Emails]] → From [[v:variables('varNotify')]] → advanced [[v:@not(equals(trim(item()), ''))]] · then **Set variable** varNotify = [[v:body('Remove_Blank_Emails')]]"],
    why: 'Variables must be created at the top of the flow, never inside a loop.', doc: 'variables' });
  add({ ch: 2, screen: 'designer', show: ['trg', 'set', 'map', 'vars', 'clean', 'off'], sel: 'off', panel: 'params', target: '[data-node="off"]', title: 'Turn Route Now off',
    do: [`**Compose** → rename [[v:Body Start]] → [[v:{"formValues":[{"FieldName":"{{colRoute}}","FieldValue":"0"},{"FieldName":"{{colNotify}}","FieldValue":"@{join(variables('varNotify'),';')}"}],"bNewDocumentUpdate":false}]]`,
      '**Send an HTTP request to SharePoint** → rename [[v:Update item RouteNow Off]] → Method **POST**', "Uri [[v:_api/web/lists(guid'@{outputs('Settings')?['listId']}')/items(@{triggerOutputs()?['body/ID']})/validateUpdateListItem]]",
      'Headers: [[v:Accept]] and [[v:Content-Type]] = [[v:application/json;odata=nometadata]] · Body [[v:@{string(outputs(\'Body_Start\'))}]]'],
    why: 'validateUpdateListItem changes only the columns you name and takes people as emails. Every “Update item …” card in this flow uses these same settings with its own Body compose.' });
  add({ ch: 2, screen: 'designer', show: upToAll(nodes, 'subm'), sel: 'isnew', panel: 'params', target: '[data-node="isnew"]', title: 'First run: mark it submitted',
    do: [`**Condition** → rename [[v:Is New Submission]] → fx [[v:coalesce(triggerOutputs()?['body/{{colStatus}}/Value'], '')]] is equal to (blank)`,
      `True: Body compose sets [[v:${STATUS.fts}]], Sent For [[v:Home Unit FTS POC]], Level Start Date, first history line → **HTTP** [[v:Update item Submitted]]`, "Then **Send an email (V2)** to [[v:@{join(variables('varNotify'),';')}]] : “Submitted”"] });

  add({ ch: 3, screen: 'designer', show: upToAll(nodes, 'sw'), sel: 'loop', panel: 'params', target: '[data-node="loop"]', title: 'The route loop',
    do: ["**Do until** → rename [[v:Route Until Complete]] → [[v:variables('varDone')]] is equal to [[v:true]] → **Change limits**: Count [[v:100]], Timeout [[v:P30D]]", "Inside: **Get item** → Id [[v:triggerOutputs()?['body/ID']]]", `**Set variable** varStatus = [[v:coalesce(body('Get_item')?['{{colStatus}}']?['Value'], '${STATUS.fts}')]]`, "**Switch** → rename [[v:Route By Status]] → On [[v:variables('varStatus')]] → cases [[v:Approved]] and [[v:Rejected]] + Default"],
    why: 'Each pass re-reads the item and does one step. Approved ends the loop; Rejected goes to the Soldier; everything else is an approval.', doc: 'limits' });
  add({ ch: 3, screen: 'designer', show: upToAll(nodes, 'ca'), sel: 'ae', panel: 'params', target: '[data-node="ae"]', title: 'Who approves this step?',
    do: ["Default case: **Compose** [[v:Stage]] → [[v:outputs('Stage_Map')?[variables('varStatus')]]]", "**Compose** [[v:Approver Email]] → [[v:toLower(coalesce(body('Get_item')?[outputs('Stage')?['approverCol']]?['Email'], ''))]]", '**Condition** [[v:Approver Present]]: Approver Email is not equal to (blank). False → Update item Paused + email (fill the column, set Route Now = Yes to restart)', "True: **Create a chat** → rename [[v:Create Chat Approver]] → Members [[v:outputs('Approver_Email')]] · Topic [[v:{{chatTopic}} - (Soldier name)]]"] });

  add({ ch: 4, screen: 'designer', show: upToAll(nodes, 'pac'), sel: 'pac', panel: 'params', target: '[data-node="pac"]', title: 'Post the card and wait',
    do: ['Set [[v:varResponded]] = false and [[v:varCardNote]] = blank, then **Do until** [[v:Wait For Approver]] (varResponded is equal to true · Count 60 · Timeout P30D)', '**Compose** → rename [[v:Approval Card]] → paste [[v:' + CARD + ']] (Approve, Deny, required comment, next-approver box hidden at the MSC step)', "**Post adaptive card and wait for a response** → rename [[v:Post Approval Card]] → Post as **User** · Post in **Group chat** · Group chat [[v:body('Create_Chat_Approver')?['id']]] · card [[v:@{string(outputs('Approval_Card'))}]]", 'Its **Settings → Timeout**: [[v:P{{remind}}D]]'],
    why: 'DoD tenants reject the Flow bot (BotNotInConversationRoster), so the card is posted by you into a chat with the approver. Don’t click the buttons yourself: any chat member can answer.', doc: 'teams' });
  add({ ch: 4, screen: 'designer', show: upToAll(nodes, 'arm'), sel: 'arm', panel: 'settings', target: '[data-node="arm"]', title: 'Reminder when the card times out',
    do: ["**Send an email (V2)** → rename [[v:Send Approver Reminder]] → To [[v:outputs('Approver_Email')]] → **Settings → Run after**: Post Approval Card **has timed out** only", 'Then **Set variable** varCardNote = [[v:Reminder: this nomination is still waiting on you.]] (run after the reminder: successful or failed)'],
    why: 'varResponded is still false, so the loop goes round and posts a fresh card with the reminder line on top.' });
  add({ ch: 4, screen: 'designer', show: upToAll(nodes, 'lk'), sel: 'lk', panel: 'params', target: '[data-node="lk"]', title: 'Read the answer',
    do: ['**Scope** → rename [[v:Handle Approval Response]] → Run after: Post Approval Card **is successful**', "Set varDecision [[v:toLower(coalesce(body('Post_Approval_Card')?['data']?['decision'], body('Post_Approval_Card')?['submitActionId'], ''))]] · varComment [[v:trim(coalesce(body('Post_Approval_Card')?['data']?['comment'], ''))]] · varResponder [[v:coalesce(body('Post_Approval_Card')?['responder']?['displayName'], outputs('Approver_Email'))]]",
      "Comment blank → varCardNote “A comment is required”. Approve and not final → **Get user profile (V2)** [[v:Lookup Next Approver]] on the typed email", "Found → varNextEmail = [[v:toLower(coalesce(body('Lookup_Next_Approver')?['mail'], body('Lookup_Next_Approver')?['userPrincipalName']))]] and varResponded = true. Not found (run after **has failed**) → varCardNote “Could not find …”"],
    why: 'A typo never moves the item. The approver gets the card back with the problem written at the top.', doc: 'users' });

  add({ ch: 5, screen: 'designer', show: upToAll(nodes, 'ea'), sel: 'aod', panel: 'settings', target: '[data-node="aod"]', title: 'Approved: move it up',
    do: ['After the loop: **Condition** [[v:Approved Or Denied]] → varDecision is equal to [[v:approve]] → **Settings → Run after**: Wait For Approver **successful + has failed**', "History line → [[v:concat(<stamp>, ' | ', outputs('Stage')?['label'], ' | APPROVED by ', variables('varResponder'), ' | Next: ', variables('varNextEmail'), ' | Comment: ', variables('varComment'))]]", '**Compose** [[v:New History Approve]] = [[v:concat(outputs(\'History_Line_Approve\'), decodeUriComponent(\'%0A\'), coalesce(body(\'Get_item\')?[\'{{colHist}}\'], \'\'))]] · add the approver to varNotify', '**Compose** [[v:Body Approve]] → paste [[v:' + BODY_APPROVE + ']] → HTTP [[v:Update item Approved]]', 'Email everyone, CC the next approver. If Stage final = true → varDone = true'] });
  add({ ch: 5, screen: 'designer', show: upToAll(nodes, 'ed'), sel: 'ud', panel: 'params', target: '[data-node="ud"]', title: 'Denied: send it back',
    do: [`False branch: Body Deny sets [[v:${STATUS.back}]], Sent For [[v:Nominated SM - returned for correction]], date, history, Notify List → HTTP [[v:Update item Denied]]`, '**Send an email (V2)** to everyone: Rejected, with the comment'],
    why: 'The next pass of the route loop sees Rejected and sends the Soldier the Resubmit card.' });

  add({ ch: 6, screen: 'designer', show: ['all'], sel: 'prc', panel: 'params', target: '[data-node="prc"]', title: 'The Soldier’s Resubmit card',
    do: ["Rejected case: **Compose** [[v:Soldier Email]] → [[v:toLower(coalesce(body('Get_item')?['{{colSM}}']?['Email'], body('Get_item')?['Author']?['Email']))]] → **Create a chat** [[v:Create Chat Soldier]]", 'Same loop pattern: **Do until** [[v:Wait For Soldier]] → **Compose** [[v:Resubmit Card]] = [[v:' + RCARD + ']] → Post Resubmit Card (User · Group chat · Timeout P{{remind}}D) → reminder on timeout → Handle Resubmit scope (comment required)',
      `After the loop (run after successful + failed): history “RESUBMITTED” → status [[v:${STATUS.fts}]] → HTTP [[v:Update item Resubmitted]] → email everyone`],
    why: 'The next loop pass sends a fresh card to the FTS POC. Commanders named last time get named again on the way up.' });

  add({ ch: 7, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'Test with two coworkers',
    do: ['**Save** → turn it **On**. Submit a test nomination with a coworker as FTS POC', 'Within a minute: Route Now flips to No, status Pending FTS POC, a “Submitted” email, and a Teams chat with the card', 'FTS POC: try a blank comment (blocked), a bad email (card comes back), then a real email', 'Deny at company level → Soldier gets Resubmit → resubmit → FTS POC gets a new card. Then walk it to MSC: final status Approved'],
    alt: 'Reminder test: set the card Timeout to PT5M for one run, then back to P{{remind}}D.' });
  add({ ch: 7, screen: 'run', target: '.runs tr.ok', title: 'Run it day to day',
    do: ['Stalled past 30 days or errored: fix it, set **Route Now = Yes**. It resumes at the current status', 'Wrong approver or leave: **Cancel** the run, change the person column for the current step, set Route Now = Yes', 'Only set Route Now = Yes when no run is active for that item (two runs = duplicate cards)'],
    check: 'Every status change emails the nominee, submitter, every prior approver and {{g2}}. 🎉' });

  return {
    id: 'approval', name: 'Echelon Approval Chain', icon: '✅', flowName: '{{chatTopic}} Approval Chain',
    summary: 'A list item (like a FIS OML nomination from the list form) goes FTS POC → CO CDR → BN CDR → MSC CDR on Teams cards. Comment required, each echelon names the next, Deny returns it to the Soldier to fix and resubmit, 7-day reminders, status email to everyone who touched it.',
    inputs, nodes, chapters, steps: s,
    deps: [['in:listName', 'f:trg.list', 'your list'], ['n:map', 'f:stg.in', 'who approves'], ['n:ae', 'f:ca.mem', 'chat with'], ['n:ca', 'f:pac.chat', 'card goes here']],
    lists2: { label: 'Add these columns to', listInput: 'listName', cols: ['Route Now (Yes/No, default Yes)', 'Notify List (Multiple lines, plain text)', 'Approval History → plain text'] },
    pkgWhat: 'The whole approval flow (SharePoint trigger, route loop, Teams cards, emails) in one file',
    buildFlow: buildApprovalFlow,
    sop: {
      runs: 'When an item is created, or changed with Route Now = Yes (checks every minute). One run carries an item through every echelon (30-day limit per run).',
      where: [['List', '{{listName}}'], ['Status emails copied to', '{{g2}}'], ['Teams chats', '{{chatTopic}} - <Soldier name>, from the flow owner']],
      daily: ['Status lives in **Approval Status**; the full trail is in **Approval History** (newest first).', 'Stalled item or wrong approver: cancel its run if one is active, fix the person column, set **Route Now = Yes**.', 'Routing PAUSED email: the approver column for that step is empty. Fill it, then Route Now = Yes.'],
      fix: ['**BotNotInConversationRoster**: a card is set to Flow bot. Post as **User**, Post in **Group chat**.', '**Column didn’t change** after an Update item card: open its output; HasException names the column (internal name or date format).', '**Approval History all on one line**: make the column plain text.'],
    },
  };
}

// Ids from the start of the tree up to and including `id` (walk order), for Guided Build "show".
function upToAll(nodes, id) {
  const out = []; let done = false;
  (function walk(list) { for (const n of list) { if (done) return; out.push(n.id); if (n.id === id) { done = true; return; }
    ['children', 'yes', 'no'].forEach(k => n[k] && walk(n[k])); (n.cases || []).forEach(c => walk(c.nodes)); } })(nodes);
  return out;
}
