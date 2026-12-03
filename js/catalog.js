// Catalog of documentation links and the triggers/actions the tool knows about.
// Availability notes are for an Army 365 (DoD cloud) user with a STANDARD (non-premium) license.
// "verify" = could not confirm DoD availability in Microsoft's published list; check in your tenant.

export const DOCS = {
  usgov:      { t: 'Power Automate US Government (DoD portal URLs)', u: 'https://learn.microsoft.com/power-automate/us-govt' },
  connList:   { t: 'Connector availability by cloud (GCC / GCC High / DoD)', u: 'https://learn.microsoft.com/connectors/connector-reference/connector-reference-powerautomate-connectors' },
  premium:    { t: 'List of Premium connectors', u: 'https://learn.microsoft.com/connectors/connector-reference/connector-reference-premium-connectors' },
  designer:   { t: 'Explore the cloud flows designer', u: 'https://learn.microsoft.com/power-automate/flows-designer' },
  classicNew: { t: 'Classic designer vs. new designer', u: 'https://learn.microsoft.com/power-automate/classic-vs-modern-designer' },
  copyPaste:  { t: 'Code view, notes and copy/paste actions', u: 'https://learn.microsoft.com/power-automate/guidance/coding-guidelines/use-peekcode-addnotes' },
  schedule:   { t: 'Run flows on a schedule', u: 'https://learn.microsoft.com/power-automate/run-scheduled-tasks' },
  sharepoint: { t: 'SharePoint connector reference', u: 'https://learn.microsoft.com/connectors/sharepointonline/' },
  getItems:   { t: 'Get items / Get files in depth (100-item default, Top Count, filters)', u: 'https://learn.microsoft.com/sharepoint/dev/business-apps/power-automate/guidance/working-with-get-items-and-get-files' },
  excel:      { t: 'Excel Online (Business) connector reference', u: 'https://learn.microsoft.com/connectors/excelonlinebusiness/' },
  pagination: { t: 'Turn on Pagination (Settings → Networking)', u: 'https://learn.microsoft.com/power-automate/dataverse/list-rows#turn-on-pagination-to-request-more-than-5,000-rows' },
  dataOps:    { t: 'Data operations: Select, Filter array, Compose, HTML table', u: 'https://learn.microsoft.com/power-automate/data-operations' },
  applyEach:  { t: 'Apply to each (loops)', u: 'https://learn.microsoft.com/power-automate/apply-to-each' },
  condition:  { t: 'Add a condition', u: 'https://learn.microsoft.com/power-automate/add-condition' },
  scopes:     { t: 'Use scopes to organize actions', u: 'https://learn.microsoft.com/power-automate/scopes' },
  errors:     { t: 'Robust error handling (Try/Catch, Run after, retry)', u: 'https://learn.microsoft.com/power-automate/guidance/coding-guidelines/error-handling' },
  errTrain:   { t: 'Training: error handling in flows', u: 'https://learn.microsoft.com/training/modules/error-handling/' },
  expr:       { t: 'Expression functions reference (trim, coalesce, formatDateTime…)', u: 'https://learn.microsoft.com/azure/logic-apps/workflow-definition-language-functions-reference' },
  limits:     { t: 'Limits and configuration', u: 'https://learn.microsoft.com/power-automate/limits-and-config' },
  teams:      { t: 'Microsoft Teams connector', u: 'https://learn.microsoft.com/connectors/teams/' },
  outlook:    { t: 'Office 365 Outlook connector', u: 'https://learn.microsoft.com/connectors/office365/' },
  groups:     { t: 'Office 365 Groups connector', u: 'https://learn.microsoft.com/connectors/office365groups/' },
  users:      { t: 'Office 365 Users connector', u: 'https://learn.microsoft.com/connectors/office365users/' },
  onenote:    { t: 'OneNote (Business) connector', u: 'https://learn.microsoft.com/connectors/onenote/' },
  planner:    { t: 'Planner connector', u: 'https://learn.microsoft.com/connectors/planner/' },
  onedrive:   { t: 'OneDrive for Business connector (Convert file)', u: 'https://learn.microsoft.com/connectors/onedriveforbusiness/' },
  word:       { t: 'Word Online (Business) connector: PREMIUM', u: 'https://learn.microsoft.com/connectors/wordonlinebusiness/' },
  powerbi:    { t: 'Power BI connector', u: 'https://learn.microsoft.com/connectors/powerbi/' },
  forms:      { t: 'Microsoft Forms connector', u: 'https://learn.microsoft.com/connectors/microsoftforms/' },
  approvals:  { t: 'Approvals connector', u: 'https://learn.microsoft.com/connectors/approvals/' },
  scripts:    { t: 'Office Scripts NOT supported in GCC High / DoD', u: 'https://learn.microsoft.com/office/dev/scripts/testing/platform-limits#government-cloud-support' },
  exportImp:  { t: 'Export / import a flow package (.zip)', u: 'https://learn.microsoft.com/power-automate/export-import-flow-non-solution' },
  padRegion:  { t: 'Power Automate for desktop: sign-in region registry (Cloud = 5 for DoD)', u: 'https://learn.microsoft.com/power-automate/desktop-flows/governance#configure-power-automate-for-desktop-to-connect-to-a-region' },
  copilotGov: { t: 'Copilot feature availability in government clouds', u: 'https://learn.microsoft.com/office365/servicedescriptions/office-365-platform-service-description/microsoft-365-copilot#feature-availability' },
  paLearn:    { t: 'Microsoft Learn: Power Automate training', u: 'https://learn.microsoft.com/training/powerplatform/power-automate' },
  trigger:    { t: 'Get started with triggers', u: 'https://learn.microsoft.com/power-automate/triggers-introduction' },
  variables:  { t: 'Store and manage values in variables', u: 'https://learn.microsoft.com/power-automate/create-variable-store-values' },
  spFlowList: { t: 'Create a flow for a list or library in SharePoint', u: 'https://learn.microsoft.com/sharepoint/dev/business-apps/power-automate/sharepoint-connector-actions-triggers' },
};

export const PORTAL = 'https://make.powerautomate.appsplatform.us';

// Avail: ok = standard + listed for DoD; prem = premium (not usable); chk = standard but DoD listing not confirmed.
// fields: what you set on the card. kind 'user' = you supply it; 'auto' = tool supplies it.
export const CATALOG = {
  triggers: [
    { id: 'schedule', label: 'On a schedule', card: 'Recurrence', ic: 'rec', g: '⏱', conn: 'Schedule', search: 'Recurrence', avail: 'ok', doc: 'schedule', flowType: 'Scheduled cloud flow',
      fields: [{ id: 'freq', label: 'Frequency', kind: 'user', ph: 'Day' }, { id: 'int', label: 'Interval', kind: 'auto', v: '1' }, { id: 'hours', label: 'At these hours', kind: 'user', ph: '5' }] },
    { id: 'manual', label: 'When I press a button', card: 'Manually trigger a flow', ic: 'ap', g: '▶', conn: 'Flow button', search: 'Manually trigger', avail: 'ok', doc: 'trigger', flowType: 'Instant cloud flow', fields: [] },
    { id: 'spItem', label: 'A SharePoint list item is created', card: 'When an item is created', ic: 'sp', g: 'S', conn: 'SharePoint', search: 'When an item is created', avail: 'ok', doc: 'sharepoint', flowType: 'Automated cloud flow',
      fields: [{ id: 'site', label: 'Site Address', kind: 'user', ph: 'your SharePoint/Teams site' }, { id: 'list', label: 'List Name', kind: 'user', ph: 'list name' }] },
    { id: 'spItemMod', label: 'A SharePoint list item is created or modified', card: 'When an item is created or modified', ic: 'sp', g: 'S', conn: 'SharePoint', search: 'When an item is created or modified', avail: 'ok', doc: 'sharepoint', flowType: 'Automated cloud flow',
      fields: [{ id: 'site', label: 'Site Address', kind: 'user', ph: 'your site' }, { id: 'list', label: 'List Name', kind: 'user', ph: 'list name' }] },
    { id: 'spFile', label: 'A file is created or modified in a folder', card: 'When a file is created or modified (properties only)', ic: 'sp', g: 'S', conn: 'SharePoint', search: 'When a file is created or modified (properties only)', avail: 'ok', doc: 'sharepoint', flowType: 'Automated cloud flow',
      fields: [{ id: 'site', label: 'Site Address', kind: 'user', ph: 'your site' }, { id: 'lib', label: 'Library Name', kind: 'user', ph: 'Documents' }, { id: 'folder', label: 'Limit Columns by View / Folder', kind: 'user', ph: '/Taskings' }] },
    { id: 'email', label: 'A new email arrives', card: 'When a new email arrives (V3)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', search: 'When a new email arrives', avail: 'ok', doc: 'outlook', flowType: 'Automated cloud flow',
      fields: [{ id: 'folder', label: 'Folder', kind: 'auto', v: 'Inbox' }, { id: 'subj', label: 'Subject Filter', kind: 'user', ph: 'e.g. FRAGORD' }] },
    { id: 'form', label: 'A Microsoft Form response is submitted', card: 'When a new response is submitted', ic: 'fm', g: 'F', conn: 'Microsoft Forms', search: 'When a new response is submitted', avail: 'chk', doc: 'forms',
      flowType: 'Automated cloud flow', fields: [{ id: 'form', label: 'Form Id', kind: 'user', ph: 'pick your form' }] },
    { id: 'teamsMsg', label: 'A message is posted in a Teams channel', card: 'When a new channel message is added', ic: 'tm', g: 'T', conn: 'Microsoft Teams', search: 'When a new channel message is added', avail: 'ok', doc: 'teams',
      flowType: 'Automated cloud flow', fields: [{ id: 'team', label: 'Team', kind: 'user', ph: 'team' }, { id: 'chan', label: 'Channel', kind: 'user', ph: 'channel' }] },
  ],
  gets: [
    { id: 'excelRows', label: 'rows from an Excel table', card: 'List rows present in a table', ic: 'xl', g: 'X', conn: 'Excel Online (Business)', search: 'List rows present in a table', avail: 'ok', doc: 'excel', settings: 'Pagination: On · Threshold 5000 (default is only 256 rows)',
      fields: [{ id: 'loc', label: 'Location', kind: 'user', ph: 'your site' }, { id: 'lib', label: 'Document Library', kind: 'user', ph: 'Documents' }, { id: 'file', label: 'File', kind: 'user', ph: '/folder/file.xlsx' }, { id: 'table', label: 'Table', kind: 'user', ph: 'Table1' }] },
    { id: 'spItems', label: 'items from a SharePoint list', card: 'Get items', ic: 'sp', g: 'S', conn: 'SharePoint', search: 'Get items', avail: 'ok', doc: 'getItems', settings: 'Top Count: 5000 (default is only 100 items)',
      fields: [{ id: 'site', label: 'Site Address', kind: 'user', ph: 'your site' }, { id: 'list', label: 'List Name', kind: 'user', ph: 'list name' }, { id: 'filter', label: 'Filter Query', kind: 'user', ph: "optional, e.g. Status ne 'Complete'", opt: true }] },
    { id: 'spFiles', label: 'files in a SharePoint folder', card: 'Get files (properties only)', ic: 'sp', g: 'S', conn: 'SharePoint', search: 'Get files (properties only)', avail: 'ok', doc: 'getItems',
      fields: [{ id: 'site', label: 'Site Address', kind: 'user', ph: 'your site' }, { id: 'lib', label: 'Library Name', kind: 'user', ph: 'Documents' }, { id: 'folder', label: 'Limit Entries to Folder', kind: 'user', ph: '/Taskings', opt: true }] },
    { id: 'events', label: 'calendar events', card: 'Get calendar view of events (V3)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', search: 'Get calendar view of events', avail: 'ok', doc: 'outlook',
      fields: [{ id: 'cal', label: 'Calendar Id', kind: 'auto', v: 'Calendar' }, { id: 'start', label: 'Start Time', kind: 'auto', v: "utcNow()" , expr: true }, { id: 'end', label: 'End Time', kind: 'auto', v: "addDays(utcNow(),7)", expr: true }] },
    { id: 'onenotePages', label: 'pages in a OneNote section', card: 'Get pages for a specific section', ic: 'on', g: 'N', conn: 'OneNote (Business)', search: 'Get pages for a specific section', avail: 'ok', doc: 'onenote',
      fields: [{ id: 'nb', label: 'Notebook Key', kind: 'user', ph: 'your notebook' }, { id: 'sec', label: 'Notebook section', kind: 'user', ph: 'section' }] },
    { id: 'pbiQuery', label: 'data from a Power BI dataset', card: 'Run a query against a dataset', ic: 'pb', g: 'P', conn: 'Power BI', search: 'Run a query against a dataset', avail: 'chk', doc: 'powerbi',
      fields: [{ id: 'ws', label: 'Workspace', kind: 'user', ph: 'workspace' }, { id: 'ds', label: 'Dataset', kind: 'user', ph: 'dataset' }, { id: 'q', label: 'Query text (DAX)', kind: 'user', ph: "EVALUATE 'Table'" }] },
    { id: 'groupMembers', label: 'members of a Microsoft 365 group', card: 'List group members', ic: 'gr', g: 'G', conn: 'Office 365 Groups', search: 'List group members', avail: 'ok', doc: 'groups',
      fields: [{ id: 'grp', label: 'Group Id', kind: 'user', ph: 'a group you OWN' }] },
  ],
  actions: [
    { id: 'teamsPost', label: 'Post a message in Teams', card: 'Post message in a chat or channel', ic: 'tm', g: 'T', conn: 'Microsoft Teams', search: 'Post message in a chat or channel', avail: 'ok', doc: 'teams',
      fields: [{ id: 'as', label: 'Post as', kind: 'auto', v: 'Flow bot' }, { id: 'in', label: 'Post in', kind: 'auto', v: 'Channel' }, { id: 'team', label: 'Team', kind: 'user', ph: 'team' }, { id: 'chan', label: 'Channel', kind: 'user', ph: 'channel' }, { id: 'msg', label: 'Message', kind: 'user', ph: 'message text + dynamic content' }] },
    { id: 'email', label: 'Send an email', card: 'Send an email (V2)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', search: 'Send an email (V2)', avail: 'ok', doc: 'outlook',
      fields: [{ id: 'to', label: 'To', kind: 'user', ph: 'recipient(s)' }, { id: 'subj', label: 'Subject', kind: 'user', ph: 'subject' }, { id: 'body', label: 'Body', kind: 'user', ph: 'body' }] },
    { id: 'spCreate', label: 'Create a SharePoint list item', card: 'Create item', ic: 'sp', g: 'S', conn: 'SharePoint', search: 'Create item', avail: 'ok', doc: 'sharepoint',
      fields: [{ id: 'site', label: 'Site Address', kind: 'user', ph: 'your site' }, { id: 'list', label: 'List Name', kind: 'user', ph: 'list' }, { id: 'title', label: 'Title (and other columns)', kind: 'user', ph: 'map your columns' }] },
    { id: 'spUpsert', label: 'Create or update a SharePoint item (no duplicates)', card: 'Scope – Upsert', ic: 'scope', g: '▤', conn: 'Control', search: 'Scope', avail: 'ok', doc: 'scopes',
      fields: [{ id: 'list', label: 'List Name', kind: 'user', ph: 'list' }, { id: 'key', label: 'Match on column', kind: 'user', ph: 'unique key column' }] },
    { id: 'excelAdd', label: 'Add a row to an Excel table', card: 'Add a row into a table', ic: 'xl', g: 'X', conn: 'Excel Online (Business)', search: 'Add a row into a table', avail: 'ok', doc: 'excel',
      fields: [{ id: 'loc', label: 'Location', kind: 'user', ph: 'site' }, { id: 'file', label: 'File', kind: 'user', ph: 'file' }, { id: 'table', label: 'Table', kind: 'user', ph: 'table' }] },
    { id: 'planner', label: 'Create a Planner task', card: 'Create a task', ic: 'pl', g: 'P', conn: 'Planner', search: 'Create a task', avail: 'ok', doc: 'planner',
      fields: [{ id: 'grp', label: 'Group Id', kind: 'user', ph: 'group' }, { id: 'plan', label: 'Plan Id', kind: 'user', ph: 'plan' }, { id: 'title', label: 'Title', kind: 'user', ph: 'task title' }, { id: 'due', label: 'Due Date Time', kind: 'user', ph: 'suspense' }] },
    { id: 'event', label: 'Create a calendar event', card: 'Create event (V4)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', search: 'Create event (V4)', avail: 'ok', doc: 'outlook',
      fields: [{ id: 'cal', label: 'Calendar id', kind: 'auto', v: 'Calendar' }, { id: 'subj', label: 'Subject', kind: 'user', ph: 'event name' }, { id: 'start', label: 'Start time', kind: 'user', ph: 'start' }, { id: 'end', label: 'End time', kind: 'user', ph: 'end' }] },
    { id: 'onenotePage', label: 'Create a OneNote page', card: 'Create page in a section', ic: 'on', g: 'N', conn: 'OneNote (Business)', search: 'Create page in a section', avail: 'ok', doc: 'onenote',
      fields: [{ id: 'nb', label: 'Notebook Key', kind: 'user', ph: 'notebook' }, { id: 'sec', label: 'Notebook section', kind: 'user', ph: 'section' }, { id: 'html', label: 'Page Content (HTML)', kind: 'user', ph: '<h1>Title</h1> + HTML table' }] },
    { id: 'groupAdd', label: 'Add someone to a Microsoft 365 group', card: 'Add member to group', ic: 'gr', g: 'G', conn: 'Office 365 Groups', search: 'Add member to group', avail: 'ok', doc: 'groups',
      fields: [{ id: 'grp', label: 'Group Id', kind: 'user', ph: 'a group you OWN' }, { id: 'upn', label: 'User Principal Name', kind: 'user', ph: 'email' }] },
    { id: 'htmlTable', label: 'Make an HTML table (for email/OneNote)', card: 'Create HTML table', ic: 'dop', g: '{}', conn: 'Data Operation', search: 'Create HTML table', avail: 'ok', doc: 'dataOps',
      fields: [{ id: 'from', label: 'From', kind: 'user', ph: 'array from a previous step' }, { id: 'cols', label: 'Columns', kind: 'auto', v: 'Automatic' }] },
    { id: 'approval', label: 'Start an approval', card: 'Start and wait for an approval', ic: 'ap', g: '✓', conn: 'Approvals', search: 'Start and wait for an approval', avail: 'chk', doc: 'approvals',
      fields: [{ id: 'type', label: 'Approval type', kind: 'auto', v: 'Approve/Reject - First to respond' }, { id: 'title', label: 'Title', kind: 'user', ph: 'title' }, { id: 'to', label: 'Assigned to', kind: 'user', ph: 'approver email' }] },
    { id: 'pdf', label: 'Convert a Word file to PDF', card: 'Convert file', ic: 'od', g: 'D', conn: 'OneDrive for Business', search: 'Convert file', avail: 'ok', doc: 'onedrive',
      fields: [{ id: 'file', label: 'File', kind: 'user', ph: 'file id' }, { id: 'type', label: 'Target type', kind: 'auto', v: 'PDF' }] },
    { id: 'wordTpl', label: 'Fill a Word template', card: 'Populate a Microsoft Word template', ic: 'wd', g: 'W', conn: 'Word Online (Business)', search: 'Populate a Microsoft Word template', avail: 'prem', doc: 'word',
      alt: 'Use “Create HTML table” and send it in an email or a OneNote page instead.', fields: [] },
    { id: 'aiExtract', label: 'Read text out of a PDF/Word doc (AI)', card: 'Extract information from documents', ic: 'ai', g: 'AI', conn: 'AI Builder', search: 'Extract information', avail: 'prem', doc: 'premium',
      alt: 'Use an approved GenAI tool to produce a CSV in a fixed format, paste it into an Excel table, and let a flow take it from there.', fields: [] },
    { id: 'http', label: 'Call a web API (HTTP)', card: 'HTTP', ic: 'ht', g: '⇄', conn: 'HTTP', search: 'HTTP', avail: 'prem', doc: 'premium',
      alt: 'Not available on a standard license. Keep data in SharePoint/Excel and use standard connectors.', fields: [] },
  ],
};

export const AVAIL = {
  ok: { cls: 'ok', txt: '✅ Standard · DoD' },
  chk: { cls: 'chk', txt: '⚠ Standard · confirm it shows in your tenant' },
  prem: { cls: 'no', txt: '❌ Premium' },
};

export function findItem(id) {
  for (const k of ['triggers', 'gets', 'actions']) {
    const f = CATALOG[k].find(x => x.id === id);
    if (f) return f;
  }
  return null;
}

// Glossary terms used in guided build coach bubbles
export const GLOSSARY = {
  trigger: { d: 'The event that starts a flow: a schedule, a new file, a new email. A flow has exactly one.', doc: 'trigger' },
  action: { d: 'A step the flow performs after the trigger, like “Get items” or “Send an email”.', doc: 'designer' },
  connector: { d: 'The bridge to an app (SharePoint, Excel, Teams). Each connector offers triggers and actions. Standard = included; Premium = extra license.', doc: 'connList' },
  'dynamic content': { d: 'Values produced by earlier steps that you can insert into later fields. They appear as colored “tokens”.', doc: 'designer' },
  expression: { d: 'A small formula (like trim() or formatDateTime()) typed into the fx box to transform a value.', doc: 'expr' },
  'apply to each': { d: 'A loop: runs the actions inside it once for every item in a list. The new designer calls it “For each”.', doc: 'applyEach' },
  pagination: { d: 'A setting that makes an action keep fetching pages of results instead of stopping at the default limit.', doc: 'pagination' },
  scope: { d: 'A container that groups actions. Useful for Try/Catch error handling.', doc: 'scopes' },
  condition: { d: 'An If/Then. The flow takes the “True” branch or the “False” branch.', doc: 'condition' },
  select: { d: 'Reshapes every row of an array: rename columns, drop columns, clean values. Like a column map.', doc: 'dataOps' },
  upsert: { d: '“Update or insert”: update the record if it already exists, otherwise create it. Prevents duplicates.', doc: 'sharepoint' },
  'code view': { d: 'Shows the JSON behind a card. Great for copying exact IDs and checking what a field really contains.', doc: 'copyPaste' },
};
