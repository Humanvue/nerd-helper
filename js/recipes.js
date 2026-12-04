// Recipes: pre-built flows with wizard inputs, a designer preview, and a guided build.
// Template syntax in values: {{inputId}}. Unfilled required inputs show RED.
// Mini-markup in step text: **bold**, [[v:value]] (value chip + copy), [[t:term]] (glossary), [[d:docId]] (doc link)

// Build the JSON column map for one source from the wizard's map_* inputs
export function columnMap(src, keys) {
  const m = {};
  keys.forEach(k => { const h = (src['map_' + k.id] || '').trim(); if (h) m[k.id] = h; });
  return JSON.stringify(m);
}

// Number cards in canvas order (1, 2, 3 …)
function numberNodes(nodes) { let nb = 0; const num = list => list.forEach(n => { n.badge = String(++nb); ['children', 'yes', 'no'].forEach(k => n[k] && num(n[k])); }); num(nodes); }

// Expression helpers (built once so every recipe uses identical names)
const SRC = "items('For_each_source')";
const col = key => `item()?[coalesce(json(${SRC}?['ColumnMap'])?['${key}'],'_none_')]`;
const clean = key => `trim(string(${col(key)}))`;

/* ------------------------------------------------------------------ */
/* Generic "merge many Excel files into one SharePoint list" recipe     */
/* ------------------------------------------------------------------ */
function mergeRecipe(cfg) {
  const { id, name, icon, summary, srcListDef, masterDef, keys, keyExpr, keyLabel, extraSelect = [], idChoice, drill, updExtra = [] } = cfg;

  const inputs = [
    { id: 'site', label: 'SharePoint / Teams site URL', req: true, ph: 'https://<tenant>.sharepoint-mil.us/sites/YourTeam', help: 'Open the Team → Files → “Open in SharePoint”, then copy the address up to /sites/<name>.' },
    { id: 'srcList', label: 'Name of the “sources” list', def: srcListDef, help: 'One row per Excel file the flow should read.' },
    { id: 'masterList', label: 'Name of the combined list', def: masterDef.name, help: 'The flow writes everything here.' },
    { id: 'hour', label: 'Run every morning at (hour, 0–23)', def: '5' },
  ];

  const srcFields = [
    { id: 'name', label: 'Short name for this source', req: true, ph: 'B Co' },
    { id: 'lib', label: 'Document library', def: 'Documents', help: 'Teams channel files live in “Documents”, inside a folder named after the channel.' },
    { id: 'filePath', label: 'File path inside the library', req: true, ph: '/Personnel/B Co Roster.xlsx', help: 'Start with “/”. Teams: /<Channel name>/<folder>/<file>.xlsx' },
    { id: 'table', label: 'Excel table name', req: true, ph: 'tblRoster', help: 'In Excel: click in the data → Table Design → Table Name. No table yet? Select the data and press Ctrl+T.' },
    ...(idChoice ? [idChoice] : []),
    ...keys.map(k => ({ id: 'map_' + k.id, label: `Column header for “${k.label}”`, req: k.req, ph: k.ph, help: k.help, mapKey: k.id })),
  ];

  // ---------- designer nodes ----------
  const selectFields = [
    ...keys.map(k => ({ id: 'sel_' + k.id, label: `Map → ${k.id}`, kind: 'auto', v: k.expr || clean(k.id), expr: true, why: k.why || `Reads this source's “${k.label}” header (from ColumnMap) and cleans it.` })),
    ...extraSelect,
    { id: 'sel_src', label: 'Map → SourceName', kind: 'auto', v: `${SRC}?['Title']`, expr: true, why: 'Remembers which file each row came from.' },
  ];

  const nodes = [
    { id: 'trg', title: 'Recurrence', ic: 'rec', g: '⏱', conn: 'Schedule', badge: '1', doc: 'schedule', search: 'Recurrence',
      fields: [
        { id: 'int', label: 'Interval', req: true, kind: 'auto', v: '1' },
        { id: 'freq', label: 'Frequency', req: true, kind: 'auto', v: 'Day' },
        { id: 'hours', label: 'At these hours', kind: 'user', v: '{{hour}}', why: 'Runs before the workday starts.' },
      ] },
    { id: 'get', title: 'Get Roster Sources', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '2', doc: 'getItems', search: 'Get items',
      fields: [
        { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' },
        { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{srcList}}' },
        { id: 'top', label: 'Top Count', kind: 'auto', v: '5000', why: 'Default is only 100 items. Also clears the Flow checker warning.' },
      ], gotcha: 'Get items returns only 100 rows unless you set Top Count, so it is set to 5000.' },
    { id: 'loop', title: 'For each source', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', badge: '3', doc: 'applyEach', search: 'For each',
      fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: "outputs('Get_Roster_Sources')?['body/value']", token: 'value', why: 'Loop once per row (= once per Excel file).' }],
      children: [
        { id: 'rows', title: 'List source rows', rename: true, ic: 'xl', g: 'X', conn: 'Excel Online (Business)', badge: '4', doc: 'excel', search: 'List rows present in a table',
          fields: [
            { id: 'loc', label: 'Location', req: true, kind: 'auto', v: `${SRC}?['SiteURL']`, token: 'SiteURL', why: 'Choose “Enter custom value”, then insert the dynamic value.' },
            { id: 'lib', label: 'Document Library', req: true, kind: 'auto', v: `${SRC}?['Library']`, token: 'Library' },
            { id: 'file', label: 'File', req: true, kind: 'auto', v: `${SRC}?['FilePath']`, token: 'FilePath' },
            { id: 'table', label: 'Table', req: true, kind: 'auto', v: `${SRC}?['TableName']`, token: 'TableName' },
            { id: 'dtf', label: 'DateTime Format (advanced)', kind: 'auto', v: 'ISO 8601', why: 'Without this, Excel dates arrive as serial numbers like 45678.' },
          ],
          settings: [{ id: 'pag', label: 'Pagination', kind: 'auto', v: 'On · Threshold 5000', why: 'Default is only 256 rows.' }],
          gotcha: 'Because the file is chosen dynamically, Power Automate cannot show this table\'s columns as dynamic content. That is expected: the Select step reads them through your ColumnMap.' },
        { id: 'sel', title: 'Select standard columns', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '5', doc: 'dataOps', search: 'Select',
          fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('List_source_rows')?['body/value']", expr: true }, ...selectFields] },
        { id: 'each', title: 'For each record', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', badge: '6', doc: 'applyEach', search: 'For each',
          fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: "body('Select_standard_columns')", expr: true }],
          children: [
            { id: 'match', title: 'Get master match', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '7', doc: 'getItems', search: 'Get items',
              fields: [
                { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' },
                { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{masterList}}' },
                { id: 'filter', label: 'Filter Query', kind: 'auto', v: keyExpr, expr: true, why: `Finds the existing record by ${keyLabel}.` },
                { id: 'top', label: 'Top Count', kind: 'auto', v: '1' },
              ] },
            { id: 'cond', title: 'Already in list?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', badge: '8', doc: 'condition', search: 'Condition',
              fields: [
                { id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: "length(outputs('Get_master_match')?['body/value'])", expr: true },
                { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is greater than' },
                { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: '0' },
              ],
              yes: [{ id: 'upd', title: 'Update item', ic: 'sp', g: 'S', conn: 'SharePoint', badge: '9', doc: 'sharepoint', search: 'Update item',
                fields: [
                  { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' },
                  { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{masterList}}' },
                  { id: 'id', label: 'Id', req: true, kind: 'auto', v: "first(outputs('Get_master_match')?['body/value'])?['ID']", expr: true },
                  { id: 'cols', label: 'Columns', kind: 'auto', v: "Each column → items('For_each_record')?['<ColumnName>']", expr: true, why: 'Pick each column from the For each record values.' },
                  { id: 'seen', label: 'LastSeen', kind: 'auto', v: 'utcNow()', expr: true },
                  ...updExtra,
                ] }],
              no: [{ id: 'crt', title: 'Create item', ic: 'sp', g: 'S', conn: 'SharePoint', badge: '10', doc: 'sharepoint', search: 'Create item',
                fields: [
                  { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' },
                  { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{masterList}}' },
                  { id: 'cols', label: 'Columns', kind: 'auto', v: "Same mapping as Update item", why: 'New record: same columns as the update.' },
                  { id: 'seen', label: 'FirstSeen + LastSeen', kind: 'auto', v: 'utcNow()', expr: true, why: 'FirstSeen lets you list “new this month” later.' },
                ] }],
            },
          ] },
      ] },
  ];

  const deps = [
    ['in:site', 'f:get.site', 'your site'], ['in:srcList', 'f:get.list', 'list name'],
    ['f:get.list', 'f:loop.from', 'rows = sources'], ['n:get', 'f:rows.file', 'SiteURL · Library · FilePath · TableName'],
    ['n:rows', 'f:sel.from', 'rows feed Select'], ['n:sel', 'f:each.from', 'clean records'],
    ['in:masterList', 'f:match.list', ''], ['n:match', 'f:cond.left', 'found?'],
  ];

  // ---------- guided build ----------
  const masterCols = masterDef.cols;
  const chapters = ['Prep SharePoint', 'Create the flow', 'Read the sources list', 'Loop through each file', 'Clean & save each record', 'Test & turn on', ...(drill ? ['Drill-down views'] : [])];
  const s = [];
  const add = o => s.push(o);

  // Chapter 0: prep
  add({ ch: 0, screen: 'sp', sp: 'newlist', target: '[data-sp="new"]', title: `Create the “{{srcList}}” list`,
    text: 'Flows need somewhere to keep settings. We will keep the list of Excel files in a SharePoint list so you can add a new file later **without editing the flow**.',
    do: ['Open your site: [[v:{{site}}]]', 'Click **+ New → List → Blank list**', 'Name it [[v:{{srcList}}]] and click **Create**'],
    why: 'Config-driven flows are the trick that keeps you off the premium license: one flow, many files.',
    check: 'You see an empty list with only a “Title” column.' });
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['Title', 'SiteURL', 'Library', 'FilePath', 'TableName', 'ColumnMap'], target: '.sp-cols', title: 'Add the settings columns',
    text: 'Add these columns with **+ Add column**. Type the names exactly, **no spaces**: the flow refers to them by name.',
    do: ['Add **Single line of text** columns: [[v:SiteURL]] [[v:Library]] [[v:FilePath]] [[v:TableName]]', 'Add a **Multiple lines of text** column: [[v:ColumnMap]]'],
    why: 'Names without spaces keep the flow expressions short. A space becomes “_x0020_” behind the scenes.',
    check: 'The list shows Title, SiteURL, Library, FilePath, TableName, ColumnMap.' });
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: masterCols, target: '.sp-cols', title: `Create the “{{masterList}}” list`,
    text: 'Create a second blank list for the combined results, then add its columns.',
    do: [`Create list [[v:{{masterList}}]]`, `Add columns: ${masterCols.filter(c => c !== 'Title').map(c => `[[v:${c}]]`).join(' ')}`, 'Use **Date and time** for dates, **Person** for people (if you have emails), otherwise text.'],
    check: 'Both lists exist on the site.' });
  add({ ch: 0, screen: 'sp', sp: 'grid', target: '[data-sp="grid"]', title: 'Paste your sources into the list',
    text: 'The wizard built one row per Excel file for you.',
    do: [`Open [[v:{{srcList}}]] → **Edit in grid view**`, 'In this site, open the **Review & export** step and click **Copy rows for grid view**', 'Click the first empty cell under Title and press **Ctrl+V** → **Exit grid view**'],
    check: 'One row per file, with the ColumnMap column holding text like {"LastName":"LName"}.',
    alt: 'If paste does nothing, add the rows one at a time with **+ New** and copy each value from the Review step.' });

  // Chapter 1: create
  add({ ch: 1, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)',
    text: 'Army 365 uses the DoD version of Power Automate, which has its own address.',
    do: ['Go to [[v:https://make.powerautomate.appsplatform.us]]', 'Click **+ Create** in the left menu'],
    why: 'Commercial links (make.powerautomate.com) send you to the wrong cloud.', doc: 'usgov' });
  add({ ch: 1, screen: 'pa-home', home: 'tiles', target: '[data-tile="scheduled"]', title: 'Pick “Scheduled cloud flow”',
    text: 'There are three starting types. A [[t:trigger]] decides which one you need. Ours runs on a timer.',
    do: ['Click **Scheduled cloud flow**'], check: 'A “Build a scheduled cloud flow” box opens.' });
  add({ ch: 1, screen: 'dlg', target: '[data-dlg="form"]', title: 'Name it and set the schedule',
    do: [`Flow name: [[v:${name} – Master]]`, 'Repeat every: [[v:1]] [[v:Day]]', 'Click **Create**'],
    check: 'You land on the designer with a **Recurrence** card at the top.' });
  add({ ch: 1, screen: 'designer', show: ['trg'], sel: 'trg', panel: 'params', target: '[data-field="trg.hours"]', title: 'Set the run time',
    text: 'Click the Recurrence card to open its settings pane.',
    do: ['Open **Show all** / advanced options', 'Time zone: pick yours', 'At these hours: [[v:{{hour}}]]'],
    why: 'Running before the workday means the combined list is fresh when you look at it.', doc: 'schedule' });

  // Chapter 2: read the sources list
  add({ ch: 2, screen: 'designer', show: ['trg'], panel: 'add', search: 'Get items', pick: 'Get items', pickConn: 'SharePoint', target: '.addpanel .search', title: 'Add “Get items”',
    text: 'Now add the first [[t:action]]: read the list of files.',
    do: ['Click the **+** under Recurrence → **Add an action**', 'Search [[v:Get items]]', 'Pick **Get items** under **SharePoint**'] });
  add({ ch: 2, screen: 'designer', show: ['trg', 'get'], sel: 'get', panel: 'params', target: '[data-field="get.site"]', title: 'Point it at your sources list',
    do: ['Site Address: [[v:{{site}}]] (pick it, or “Enter custom value”)', 'List Name: [[v:{{srcList}}]]', 'Show all → Top Count: [[v:5000]]'],
    check: 'Fields filled, no red warnings.' });
  add({ ch: 2, screen: 'designer', show: ['trg', 'get'], sel: 'get', panel: 'params', target: '[data-node="get"]', title: 'Rename the card',
    text: 'Names matter: expressions refer to cards by name, with spaces turned into underscores.',
    do: ['Click the card title “Get items”', 'Rename to [[v:Get Roster Sources]]'],
    why: 'Every expression this site gives you assumes these exact names.' });

  // Chapter 3: loop
  add({ ch: 3, screen: 'designer', show: ['trg', 'get'], panel: 'add', search: 'For each', pick: 'For each', pickConn: 'Control', target: '.addpanel .search', title: 'Add a loop',
    text: '[[t:apply to each]] runs the steps inside it once per source file.',
    do: ['**+** under Get Roster Sources → **Add an action**', 'Search [[v:For each]] (Control)', 'Rename it [[v:For each source]]'] });
  add({ ch: 3, screen: 'designer', show: ['trg', 'get', 'loop'], sel: 'loop', panel: 'params', target: '[data-field="loop.from"]', title: 'Loop over the list rows',
    do: ['Click in **Select an output from previous steps**', 'Pick the [[t:dynamic content]] **body/value** (shown as “value”) from Get Roster Sources'] });
  add({ ch: 3, screen: 'designer', show: ['trg', 'get', 'loop'], panel: 'add', search: 'List rows present in a table', pick: 'List rows present in a table', pickConn: 'Excel Online (Business)', target: '.addpanel .ri.hit', title: 'Read the Excel table',
    do: ['Click **+ inside** the For each box → **Add an action**', 'Search [[v:List rows present in a table]] (Excel Online (Business))', 'Rename it [[v:List source rows]]'] });
  add({ ch: 3, screen: 'designer', show: ['trg', 'get', 'loop', 'rows'], sel: 'rows', panel: 'params', target: '[data-field="rows.file"]', title: 'Make the file dynamic',
    text: 'Instead of picking one file, tell it to use whatever file the current source row says.',
    do: ['Location → **Enter custom value** → [[v:SiteURL]] token (or paste the expression)', 'Document Library → [[v:Library]]', 'File → [[v:FilePath]]', 'Table → [[v:TableName]]', 'Show all → DateTime Format: [[v:ISO 8601]]'],
    copies: [['Location', `${SRC}?['SiteURL']`], ['Document Library', `${SRC}?['Library']`], ['File', `${SRC}?['FilePath']`], ['Table', `${SRC}?['TableName']`]],
    why: 'One action reads every file in turn. Add a file later = add a row to the list.',
    alt: 'Run fails with “file not found”? Temporarily pick your first file with the folder icon, open [[t:code view]], and copy the exact **drive** and **file** values into that row\'s Library and FilePath columns.' });
  add({ ch: 3, screen: 'designer', show: ['trg', 'get', 'loop', 'rows'], sel: 'rows', panel: 'settings', target: '[data-field="rows.pag"]', title: 'Turn on pagination',
    text: 'Excel returns only 256 rows by default. [[t:pagination]] makes it keep going.',
    do: ['Settings tab → **Networking**', 'Pagination: **On**', 'Threshold: [[v:5000]]'], doc: 'pagination' });

  // Chapter 4: standardize & save
  add({ ch: 4, screen: 'designer', show: ['trg', 'get', 'loop', 'rows'], panel: 'add', search: 'Select', pick: 'Select', pickConn: 'Data Operation', target: '.addpanel .search', title: 'Add “Select”',
    text: '[[t:select]] renames each file\'s headers to the same standard names.',
    do: ['+ under List source rows (still inside the loop)', 'Search [[v:Select]] (Data Operation)', 'Rename it [[v:Select standard columns]]'] });
  add({ ch: 4, screen: 'designer', show: ['trg', 'get', 'loop', 'rows', 'sel'], sel: 'sel', panel: 'params', target: '[data-field="sel.from"]', title: 'Fill in the Select map',
    text: 'For each row below, type the name on the left (Key) and paste the [[t:expression]] on the right (Value, using the fx box).',
    do: ['From: [[v:' + "outputs('List_source_rows')?['body/value']" + ']]', ...selectFields.map(f => `${f.label.replace('Map → ', 'Key ')}: [[v:${f.v}]]`)],
    why: 'If a file has no such column, the value comes back blank instead of breaking the flow.' });
  add({ ch: 4, screen: 'designer', show: ['trg', 'get', 'loop', 'rows', 'sel', 'each'], sel: 'each', panel: 'params', target: '[data-field="each.from"]', title: 'Loop over the cleaned records',
    do: ['Add **For each** under Select (inside the first loop)', 'Rename [[v:For each record]]', 'Select an output: [[v:' + "body('Select_standard_columns')" + ']]'] });
  add({ ch: 4, screen: 'designer', show: ['trg', 'get', 'loop', 'rows', 'sel', 'each', 'match'], sel: 'match', panel: 'params', target: '[data-field="match.filter"]', title: 'Look for an existing record',
    do: ['Inside For each record: add **Get items** (SharePoint), rename [[v:Get master match]]', 'Site: [[v:{{site}}]] · List: [[v:{{masterList}}]]', `Filter Query: [[v:${keyExpr}]]`, 'Top Count: [[v:1]]'],
    why: `This is the “find” half of an [[t:upsert]]: match on ${keyLabel}.` });
  add({ ch: 4, screen: 'designer', show: ['trg', 'get', 'loop', 'rows', 'sel', 'each', 'match', 'cond'], sel: 'cond', panel: 'params', target: '[data-node="cond"]', title: 'Add the If/Then',
    do: ['Add **Condition** (Control), rename [[v:Already in list?]]', "Left: [[v:length(outputs('Get_master_match')?['body/value'])]]", 'Operator: **is greater than** · Right: [[v:0]]'] });
  add({ ch: 4, screen: 'designer', show: ['all'], sel: 'upd', panel: 'params', target: '[data-node="upd"]', title: 'True → Update · False → Create',
    do: ['In **True**: add **Update item** → Id: [[v:' + "first(outputs('Get_master_match')?['body/value'])?['ID']" + ']]', 'In **False**: add **Create item**', 'In both, map each column to the matching For each record value, and set LastSeen to [[v:utcNow()]]'],
    check: 'The canvas matches the Preview tab of this site.' });
  if (updExtra.length) add({ ch: 4, screen: 'designer', show: ['all'], sel: 'upd', panel: 'params', target: '[data-node="upd"]', title: 'Track rank changes (for the OneNote page)',
    text: 'Two extra columns in **Update item** let the monthly OneNote page list promotions.',
    do: updExtra.map(f => `${f.label}: [[v:${f.v}]]`),
    why: 'They only change when the Rank really changes, so the date shows when the promotion hit the roster.' });

  // Chapter 5: test
  add({ ch: 5, screen: 'designer', show: ['all'], target: '[data-cmd="checker"]', title: 'Save and run Flow checker',
    do: ['Click **Save**', 'Click **Flow checker**: fix anything listed under Errors'], alt: 'Errors you do not understand? Copy the text into this site\'s **Error Help** tab.' });
  add({ ch: 5, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'Test it',
    do: ['Click **Test → Manually → Test → Run flow**', 'Wait for the green checkmarks'] });
  add({ ch: 5, screen: 'run', target: '.runs tr.ok', title: 'Check your first green run',
    do: [`Open [[v:{{masterList}}]]: you should see records from every source`, 'Back in the flow, click **Turn on** if it is off'],
    check: 'Records from every file are in one list. 🎉', why: 'From now on it rebuilds every morning by itself.' });

  if (drill) drill.forEach(d => add({ ch: 6, ...d }));

  const rows = { step: 'Sources', item: 'Source', add: '+ Add another file', listInput: 'srcList',
    header: ['Title', 'SiteURL', 'Library', 'FilePath', 'TableName', 'ColumnMap'],
    tsv: (r, inp) => [r.name || '', inp.site || '', r.lib || 'Documents', r.filePath || '', r.table || '', columnMap(r, keys)] };
  const lists2 = { listInput: 'masterList', label: 'Columns for', cols: masterDef.cols };
  return { id, name, icon, summary, inputs, srcFields, keys, nodes, deps, chapters, steps: s, masterDef, srcListDef, rows, lists2, flowName: name + ' – Master' };
}

/* ------------------------------------------------------------------ */
/* Outlook (Microsoft 365) group sync from the Master Roster            */
/* ------------------------------------------------------------------ */
function groupSyncRecipe() {
  const G = "items('For_each_group')";
  const em = "toLower(coalesce(item()?['mail'], item()?['userPrincipalName']))";
  const filterRoster = `@and(not(empty(item()?['Email'])), or(empty(${G}?['SectionFilter']), equals(toLower(trim(coalesce(item()?['Section'], ''))), toLower(trim(${G}?['SectionFilter'])))))`;
  const toAddCond = "@not(contains(body('Current_emails'), item()))";
  const toRemCond = `@and(not(contains(body('Wanted_emails'), ${em})), not(contains(toLower(coalesce(${G}?['Keep'], '')), ${em})), not(equals(${em}, toLower('{{me}}'))))`;
  const removeGate = `and(equals(${G}?['Mode'], 'Full sync'), lessOrEquals(length(body('To_remove')), int(coalesce(${G}?['MaxRemovals'], '5'))))`;
  const rosterFilter = "LastSeen ge '@{addDays(utcNow(), -{{staleDays}})}'";
  const subject = `Group sync · @{${G}?['Title']} · +@{length(body('To_add'))} / −@{length(body('To_remove'))}`;

  const inputs = [
    { id: 'site', label: 'SharePoint / Teams site URL', req: true, ph: 'https://<tenant>.sharepoint-mil.us/sites/YourTeam', help: 'The same site that holds your Master Roster.' },
    { id: 'rosterList', label: 'Roster list name', def: 'Master Roster', help: 'Built by the Roster Merge recipe. It needs Email, Section and LastSeen columns.' },
    { id: 'mapList', label: 'Name of the group settings list', def: 'Group Sync Map', help: 'One row per group the flow manages.' },
    { id: 'staleDays', label: 'Treat someone as gone after (days off every roster)', def: '3', help: 'Stops one bad roster upload from removing people. Roster Merge updates LastSeen every morning.' },
    { id: 'me', label: 'Your email (gets the summary, never removed)', req: true, ph: 'first.m.last.mil@army.mil' },
    { id: 'hour', label: 'Run every morning at (hour, 0–23)', def: '6', help: 'Set it an hour after Roster Merge.' },
  ];

  const srcFields = [
    { id: 'name', label: 'Group name (for your summary email)', req: true, ph: 'HHC Leaders' },
    { id: 'groupId', label: 'Group ID', req: true, ph: '1a2b3c4d-…-…', help: 'Teams: ••• next to the team → Get link to team → copy the part after groupId=. Outlook-only group: see Guided Build step 2.' },
    { id: 'section', label: 'Only people in this Section (blank = everyone)', ph: 'Blank = whole roster', help: 'Must match the Section values in your Master Roster exactly (capitals do not matter).' },
    { id: 'mode', label: 'What should the flow do?', type: 'select', def: 'Report',
      options: [['Report', 'Report only: email me the changes (start here)'], ['Add only', 'Add new people, never remove'], ['Full sync', 'Add new people and remove people who left']],
      warn: { 'Full sync': '⚠ Removals are capped by “Max removals per run”. Run in Report mode for a week first and check the emails.' } },
    { id: 'keep', label: 'Never remove these emails (separate with ;)', ph: 'cdr@army.mil; attached.soldier@army.mil', help: 'Attachments, civilians, leaders from other units: anyone not on your roster who should stay.' },
    { id: 'maxRem', label: 'Max removals per run', def: '5', help: 'If more people would be removed, the flow removes nobody and just reports. Protects you from an empty or broken roster.' },
  ];

  const nodes = [
    { id: 'trg', title: 'Recurrence', ic: 'rec', g: '⏱', conn: 'Schedule', badge: '1', doc: 'schedule', search: 'Recurrence',
      fields: [
        { id: 'int', label: 'Interval', req: true, kind: 'auto', v: '1' },
        { id: 'freq', label: 'Frequency', req: true, kind: 'auto', v: 'Day' },
        { id: 'hours', label: 'At these hours', kind: 'user', v: '{{hour}}', why: 'After Roster Merge has refreshed the roster.' },
      ] },
    { id: 'map', title: 'Get Group Map', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '2', doc: 'getItems', search: 'Get items',
      fields: [
        { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' },
        { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{mapList}}' },
        { id: 'top', label: 'Top Count', kind: 'auto', v: '5000', why: 'Default is only 100 items. Also clears the Flow checker warning.' },
      ] },
    { id: 'ros', title: 'Get Active Roster', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '3', doc: 'getItems', search: 'Get items',
      fields: [
        { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' },
        { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{rosterList}}' },
        { id: 'filter', label: 'Filter Query', kind: 'auto', v: rosterFilter, why: 'Only people seen on a roster in the last few days count as “in the unit”.' },
        { id: 'top', label: 'Top Count', kind: 'auto', v: '5000', why: 'Default is only 100 items.' },
      ], gotcha: 'Type the Filter Query text, then put the addDays(...) part in with the fx (expression) box so it becomes a purple token.' },
    { id: 'loop', title: 'For each group', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', badge: '4', doc: 'applyEach', search: 'For each',
      fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: "outputs('Get_Group_Map')?['body/value']", expr: true, why: 'Once per row in your group settings list.' }],
      children: [
        { id: 'filt', title: 'Filter roster to group', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '5', doc: 'dataOps', search: 'Filter array',
          fields: [
            { id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_Active_Roster')?['body/value']", expr: true },
            { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: filterRoster, expr: true, why: 'Has an email AND (no Section filter OR Section matches).' },
          ] },
        { id: 'want', title: 'Wanted emails', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '6', doc: 'dataOps', search: 'Select',
          fields: [
            { id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Filter_roster_to_group')", expr: true },
            { id: 'map', label: 'Map (switch to text mode)', req: true, kind: 'auto', v: "toLower(trim(item()?['Email']))", expr: true, why: 'A plain list of lowercase emails: who SHOULD be in the group.' },
          ] },
        { id: 'mem', title: 'List group members', ic: 'gr', g: 'G', conn: 'Office 365 Groups', badge: '7', doc: 'groups', search: 'List group members',
          fields: [
            { id: 'gid', label: 'Group Id', req: true, kind: 'auto', v: `${G}?['GroupId']`, expr: true, why: 'Choose “Enter custom value”, then insert the GroupId token.' },
            { id: 'top', label: 'Top', kind: 'auto', v: '999', why: 'Default is only 100 members.' },
          ] },
        { id: 'have', title: 'Current emails', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '8', doc: 'dataOps', search: 'Select',
          fields: [
            { id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('List_group_members')?['body/value']", expr: true },
            { id: 'map', label: 'Map (switch to text mode)', req: true, kind: 'auto', v: em, expr: true, why: 'Who IS in the group now, in the same lowercase format.' },
          ] },
        { id: 'add', title: 'To add', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '9', doc: 'dataOps', search: 'Filter array',
          fields: [
            { id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Wanted_emails')", expr: true },
            { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: toAddCond, expr: true, why: 'On the roster but not in the group = gains.' },
          ] },
        { id: 'rem', title: 'To remove', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '10', doc: 'dataOps', search: 'Filter array',
          fields: [
            { id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('List_group_members')?['body/value']", expr: true },
            { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: toRemCond, expr: true, why: 'In the group but not on the roster = losses. Skips your Keep list and you.' },
          ] },
        { id: 'cAdd', title: 'Adds allowed?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', badge: '11', doc: 'condition', search: 'Condition',
          fields: [
            { id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: `${G}?['Mode']`, expr: true },
            { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is not equal to' },
            { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: 'Report' },
          ],
          yes: [{ id: 'aLoop', title: 'For each gain', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', badge: '12', doc: 'applyEach', search: 'For each',
            fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: "body('To_add')", expr: true }],
            children: [
              { id: 'find', title: 'Find user', rename: true, ic: 'us', g: 'U', conn: 'Office 365 Users', badge: '13', doc: 'users', search: 'Search for users (V2)',
                fields: [
                  { id: 'term', label: 'Search term', req: true, kind: 'auto', v: 'item()', expr: true },
                  { id: 'top', label: 'Top', kind: 'auto', v: '1' },
                ], gotcha: 'Army email and sign-in name (UPN) are not always the same. This step looks up the real UPN from the email.' },
              { id: 'addm', title: 'Add member to group', ic: 'gr', g: 'G', conn: 'Office 365 Groups', badge: '14', doc: 'groups', search: 'Add member to group',
                fields: [
                  { id: 'gid', label: 'Group Id', req: true, kind: 'auto', v: `${G}?['GroupId']`, expr: true },
                  { id: 'upn', label: 'User Principal Name', req: true, kind: 'auto', v: "first(outputs('Find_user')?['body/value'])?['UserPrincipalName']", expr: true },
                ], settings: [{ id: 'ra', label: 'Run after', kind: 'auto', v: 'Leave default', why: 'If one person fails, the run shows red and the rest still get added next day.' }] },
            ] }],
          no: [] },
        { id: 'cRem', title: 'Safe to remove?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', badge: '15', doc: 'condition', search: 'Condition',
          fields: [
            { id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: removeGate, expr: true, why: 'Full sync mode AND not more than your max removals.' },
            { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is equal to' },
            { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: 'true', expr: true },
          ],
          yes: [{ id: 'rLoop', title: 'For each loss', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', badge: '16', doc: 'applyEach', search: 'For each',
            fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: "body('To_remove')", expr: true }],
            children: [
              { id: 'remm', title: 'Remove member from group', ic: 'gr', g: 'G', conn: 'Office 365 Groups', badge: '17', doc: 'groups', search: 'Remove member from group',
                fields: [
                  { id: 'gid', label: 'Group Id', req: true, kind: 'auto', v: `${G}?['GroupId']`, expr: true },
                  { id: 'upn', label: 'User Principal Name', req: true, kind: 'auto', v: "item()?['userPrincipalName']", expr: true },
                ] },
            ] }],
          no: [] },
        { id: 'tbl', title: 'Losses table', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '18', doc: 'dataOps', search: 'Create HTML table',
          fields: [
            { id: 'from', label: 'From', req: true, kind: 'auto', v: "body('To_remove')", expr: true },
            { id: 'cols', label: 'Columns: Custom', kind: 'auto', v: "Name = item()?['displayName'] · Email = item()?['mail']", why: 'A readable table of who is leaving the group.' },
          ] },
        { id: 'mail', title: 'Send an email (V2)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', badge: '19', doc: 'outlook', search: 'Send an email (V2)',
          fields: [
            { id: 'to', label: 'To', req: true, kind: 'user', v: '{{me}}' },
            { id: 'subj', label: 'Subject', req: true, kind: 'auto', v: subject },
            { id: 'body', label: 'Body', kind: 'auto', v: `Mode: @{${G}?['Mode']}<br>Gains: @{join(body('To_add'), ', ')}<br>Losses: @{body('Losses_table')}` },
          ], gotcha: 'In Full sync, if losses are more than Max removals, nobody was removed. The email is your cue to check the roster.' },
      ] },
  ];

  const deps = [
    ['in:mapList', 'f:map.list', 'settings list'], ['in:rosterList', 'f:ros.list', 'roster'],
    ['n:map', 'f:loop.from', 'one loop per group'], ['n:ros', 'f:filt.from', 'active Soldiers'],
    ['n:filt', 'f:want.from', ''], ['n:mem', 'f:have.from', 'members now'],
    ['n:want', 'f:add.from', 'should be in'], ['n:have', 'f:add.cond', 'are in'], ['n:mem', 'f:rem.from', ''],
    ['n:add', 'f:aLoop.from', 'gains'], ['n:rem', 'f:rLoop.from', 'losses'], ['in:me', 'f:mail.to', 'you'],
  ];

  const chapters = ['Check the group & prep SharePoint', 'Create the flow', 'Read roster & settings', 'Compare roster to group', 'Add & remove', 'Email the summary', 'Test in Report mode'];
  const s = [];
  const add = o => s.push(o);
  const ALL = ['trg', 'map', 'ros', 'loop', 'filt', 'want', 'mem', 'have', 'add', 'rem', 'cAdd', 'aLoop', 'find', 'addm', 'cRem', 'rLoop', 'remm', 'tbl', 'mail'];
  const upTo = id => ALL.slice(0, ALL.indexOf(id) + 1);

  // Chapter 0
  add({ ch: 0, screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Is it the right kind of group?',
    text: 'Flows can only change **Microsoft 365 groups that you own**. Classic distribution lists (the old GAL groups) need Exchange admin, so no flow can touch them.',
    do: ['In Outlook on the web, look in the left pane under **Groups**. If your group is there, it is a Microsoft 365 group ✅', 'Every **Team** in Teams is also a Microsoft 365 group ✅', 'Open the group → **Members**: you must show as **Owner**'],
    why: 'If it is a distribution list, keep Mode = **Report**. You still get a daily “add these / remove these” email to make the changes by hand in Outlook.',
    check: 'The group is a Microsoft 365 group (or Team) and you are an owner.', doc: 'groups' });
  add({ ch: 0, screen: 'pa-home', target: '[data-home="create"]', title: 'Get the Group ID',
    text: 'The flow needs each group\'s ID (a long code). Easiest way depends on the group.',
    do: ['**Team:** in Teams, **•••** next to the team name → **Get link to team** → copy the text between **groupId=** and **&**', '**Outlook-only group:** in any flow, add **List group members**, pick the group from the dropdown, then open **Code view**: copy the **groupId** value', 'Paste it into this site\'s **Groups** step'],
    check: 'You have a code like 1a2b3c4d-5e6f-…' });
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['Title', 'Section', 'Email', 'LastSeen'], spTypes: ['exists already', 'Single line of text', 'Single line of text (add it)', 'Date and time'], target: '.sp-cols', title: 'Make sure the roster has emails',
    text: 'Group sync matches people by **email**.',
    do: ['Open [[v:{{rosterList}}]]. If there is no **Email** column, add a **Single line of text** column named [[v:Email]]', 'In the **Roster Merge** recipe, fill in **Column header for “Email”** for each source that has emails, and update its row in Roster Sources', 'Add **Map → Email** to the Select step of your Roster Merge flow (same pattern as the other columns)'],
    check: 'After the next Roster Merge run, the Email column is filled for most people.' });
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['Title', 'GroupId', 'SectionFilter', 'Mode', 'Keep', 'MaxRemovals'], spTypes: ['exists already', 'Single line of text', 'Single line of text', 'Single line of text', 'Multiple lines of text', 'Number'], target: '.sp-cols', title: 'Create the “{{mapList}}” list',
    do: ['**+ New → List → Blank list** → name it [[v:{{mapList}}]]', 'Single line of text: [[v:GroupId]] [[v:SectionFilter]] [[v:Mode]]', 'Multiple lines of text: [[v:Keep]] · Number: [[v:MaxRemovals]]'],
    why: 'Adding a new group later = one new row. No flow edits.' });
  add({ ch: 0, screen: 'sp', sp: 'grid', target: '[data-sp="grid"]', title: 'Paste your groups',
    do: [`Open [[v:{{mapList}}]] → **Edit in grid view**`, 'Copy the rows from this site\'s **Review & export** step → click the first Title cell → **Ctrl+V** → **Exit grid view**'],
    check: 'One row per group, Mode = Report.' });

  // Chapter 1
  add({ ch: 1, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)',
    do: ['Go to [[v:https://make.powerautomate.appsplatform.us]]', 'Click **+ Create**'], doc: 'usgov' });
  add({ ch: 1, screen: 'pa-home', home: 'tiles', target: '[data-tile="scheduled"]', title: 'Pick “Scheduled cloud flow”', do: ['Click **Scheduled cloud flow**'] });
  add({ ch: 1, screen: 'dlg', target: '[data-dlg="form"]', title: 'Name it and set the schedule',
    do: ['Flow name: [[v:Outlook Group Sync]]', 'Repeat every: [[v:1]] [[v:Day]]', 'Click **Create**'] });
  add({ ch: 1, screen: 'designer', show: ['trg'], sel: 'trg', panel: 'params', target: '[data-field="trg.hours"]', title: 'Run after Roster Merge',
    do: ['Show all → Time zone: yours', 'At these hours: [[v:{{hour}}]]'], doc: 'schedule' });

  // Chapter 2
  add({ ch: 2, screen: 'designer', show: upTo('map'), sel: 'map', panel: 'params', target: '[data-field="map.list"]', title: 'Read the group settings',
    do: ['+ → **Get items** (SharePoint) → rename [[v:Get Group Map]]', 'Site: [[v:{{site}}]] · List: [[v:{{mapList}}]] · Top Count [[v:5000]]'] });
  add({ ch: 2, screen: 'designer', show: upTo('ros'), sel: 'ros', panel: 'params', target: '[data-field="ros.filter"]', title: 'Read the active roster',
    do: ['+ → **Get items** → rename [[v:Get Active Roster]]', 'Site: [[v:{{site}}]] · List: [[v:{{rosterList}}]]', `Show all → Filter Query: [[v:${rosterFilter}]]`, 'Top Count: [[v:5000]]'],
    why: 'People who dropped off every roster for {{staleDays}}+ days are treated as gone.', doc: 'getItems' });
  add({ ch: 2, screen: 'designer', show: upTo('loop'), sel: 'loop', panel: 'params', target: '[data-field="loop.from"]', title: 'Loop over your groups',
    do: ['+ → **For each** (Control) → rename [[v:For each group]]', "Select an output: [[v:outputs('Get_Group_Map')?['body/value']]]"] });

  // Chapter 3
  add({ ch: 3, screen: 'designer', show: upTo('filt'), sel: 'filt', panel: 'params', target: '[data-field="filt.cond"]', title: 'Keep only this group\'s people',
    text: 'Inside the loop: **Filter array** (Data Operation). Click **Edit in advanced mode** and paste the whole condition.',
    do: ['Rename [[v:Filter roster to group]]', "From: [[v:outputs('Get_Active_Roster')?['body/value']]]", `Condition: [[v:${filterRoster}]]`], doc: 'dataOps' });
  add({ ch: 3, screen: 'designer', show: upTo('want'), sel: 'want', panel: 'params', target: '[data-field="want.map"]', title: 'Make a plain list of wanted emails',
    do: ['**Select** → rename [[v:Wanted emails]]', "From: [[v:body('Filter_roster_to_group')]]", 'Click the **T** icon (text mode) next to Map', "Map: [[v:toLower(trim(item()?['Email']))]]"],
    why: 'Text mode makes a simple list of emails instead of a table, so it is easy to compare.' });
  add({ ch: 3, screen: 'designer', show: upTo('mem'), sel: 'mem', panel: 'params', target: '[data-field="mem.gid"]', title: 'Read who is in the group now',
    do: ['**List group members** (Office 365 Groups)', `Group Id → Enter custom value → [[v:${G}?['GroupId']]]`, 'Top: [[v:999]]'], doc: 'groups' });
  add({ ch: 3, screen: 'designer', show: upTo('have'), sel: 'have', panel: 'params', target: '[data-field="have.map"]', title: 'Same format for current members',
    do: ['**Select** → rename [[v:Current emails]]', "From: [[v:outputs('List_group_members')?['body/value']]]", `Text mode Map: [[v:${em}]]`] });
  add({ ch: 3, screen: 'designer', show: upTo('add'), sel: 'add', panel: 'params', target: '[data-field="add.cond"]', title: 'Find the gains',
    do: ['**Filter array** → rename [[v:To add]]', "From: [[v:body('Wanted_emails')]]", `Advanced mode: [[v:${toAddCond}]]`] });
  add({ ch: 3, screen: 'designer', show: upTo('rem'), sel: 'rem', panel: 'params', target: '[data-field="rem.cond"]', title: 'Find the losses',
    do: ['**Filter array** → rename [[v:To remove]]', "From: [[v:outputs('List_group_members')?['body/value']]]", `Advanced mode: [[v:${toRemCond}]]`],
    why: 'It never lists you or anyone in the Keep column.' });

  // Chapter 4
  add({ ch: 4, screen: 'designer', show: upTo('addm'), sel: 'addm', panel: 'params', target: '[data-node="cAdd"]', title: 'Add the gains',
    do: ['**Condition** → rename [[v:Adds allowed?]] → Mode **is not equal to** [[v:Report]]', 'In **True**: **For each** → rename [[v:For each gain]] → [[v:' + "body('To_add')" + ']]', 'Inside: **Search for users (V2)** (Office 365 Users) → rename [[v:Find user]] → Search term [[v:item()]], Top [[v:1]]', "Then **Add member to group** → Group Id [[v:" + `${G}?['GroupId']` + "]] → UPN [[v:first(outputs('Find_user')?['body/value'])?['UserPrincipalName']]]"], doc: 'users' });
  add({ ch: 4, screen: 'designer', show: upTo('remm'), sel: 'cRem', panel: 'params', target: '[data-node="cRem"]', title: 'Remove the losses (safely)',
    do: ['**Condition** → rename [[v:Safe to remove?]]', `Left: [[v:${removeGate}]] · **is equal to** · Right: [[v:true]] (as an expression)`, 'In **True**: **For each** → rename [[v:For each loss]] → [[v:' + "body('To_remove')" + ']]', "Inside: **Remove member from group** → Group Id [[v:" + `${G}?['GroupId']` + "]] → UPN [[v:item()?['userPrincipalName']]]"],
    why: 'Removals only happen in Full sync mode, and never when more than MaxRemovals would go. A half-empty roster cannot wipe your group.' });

  // Chapter 5
  add({ ch: 5, screen: 'designer', show: upTo('tbl'), sel: 'tbl', panel: 'params', target: '[data-field="tbl.cols"]', title: 'Make a table of losses',
    do: ['**Create HTML table** → rename [[v:Losses table]] (after both conditions, still in the loop)', "From: [[v:body('To_remove')]]", "Columns: **Custom** → Name [[v:item()?['displayName']]] · Email [[v:item()?['mail']]]"] });
  add({ ch: 5, screen: 'designer', show: ['all'], sel: 'mail', panel: 'params', target: '[data-field="mail.subj"]', title: 'Email yourself the summary',
    do: ['**Send an email (V2)** (Office 365 Outlook)', 'To: [[v:{{me}}]]', `Subject: [[v:${subject}]]`, `Body: [[v:Mode: @{${G}?['Mode']}<br>Gains: @{join(body('To_add'), ', ')}<br>Losses: @{body('Losses_table')}]]`], doc: 'outlook' });

  // Chapter 6
  add({ ch: 6, screen: 'designer', show: ['all'], target: '[data-cmd="checker"]', title: 'Save, check, test',
    do: ['**Save** → **Flow checker**: fix any errors', '**Test → Manually → Run flow**'], alt: 'Errors? Paste them into **Error Help**.' });
  add({ ch: 6, screen: 'run', target: '.runs tr.ok', title: 'Read the Report email',
    do: ['Check the email: are the gains and losses really right?', 'Wrong people in Losses? Add them to **Keep**, or fix their Section/Email in the roster', 'Run in **Report** mode for about a week'],
    check: 'A week of emails that look right.' });
  add({ ch: 6, screen: 'sp', sp: 'grid', target: '[data-sp="grid"]', title: 'Turn it on for real',
    do: [`In [[v:{{mapList}}]], change Mode to [[v:Add only]] first`, 'After another clean week: [[v:Full sync]]', 'Make sure the flow is **On**'],
    check: 'Gains show up in the group the morning after they hit the roster. 🎉' });

  const rows = { step: 'Groups', item: 'Group', add: '+ Add another group', listInput: 'mapList',
    header: ['Title', 'GroupId', 'SectionFilter', 'Mode', 'Keep', 'MaxRemovals'],
    tsv: (r) => [r.name || '', r.groupId || '', r.section || '', r.mode || 'Report', r.keep || '', r.maxRem || '5'] };
  const lists2 = { listInput: 'rosterList', label: 'Your roster list needs these columns:', cols: ['Email', 'Section', 'LastSeen'] };

  return { id: 'groupsync', name: 'Outlook Group Sync', icon: '👥', flowName: 'Outlook Group Sync',
    summary: 'Keep Microsoft 365 / Teams groups you own matched to the Master Roster: report, add gains, and (safely) remove losses. No admin rights needed.',
    inputs, srcFields, nodes, deps, chapters, steps: s, rows, lists2 };
}

/* ------------------------------------------------------------------ */
/* Master training workbook → Outlook meetings (create/update/cancel)   */
/* ------------------------------------------------------------------ */
function calSyncRecipe() {
  const R = "items('For_each_upcoming_event')";
  const c = h => `${R}?['{{${h}}}']`;
  const cs = h => `coalesce(${c(h)}, '')`;
  const key = `trim(string(${c('colId')}))`;
  const dt = h => `formatDateTime(${c(h)}, 'yyyy-MM-ddTHH:mm:ss')`;
  const audKey = `concat(',', toLower(replace(replace(replace(${cs('colAud')}, ' ', ''), ';', ','), '/', ',')), ',')`;
  const audMatch = `@contains(${audKey}, concat(',', toLower(replace(item()?['Title'], ' ', '')), ','))`;
  const att = `if(not(empty(${c('colAtt')})), ${c('colAtt')}, if(empty(body('Match_audience')), '{{attendees}}', join(body('Audience_emails'), ';')))`;
  const nowLocal = "convertFromUtc(utcNow(), '{{tz}}', 'yyyy-MM-ddTHH:mm:ss')";
  const cancelled = `equals(toLower(trim(${cs('colStatus')})), 'cancelled')`;
  const fp = `concat(${key}, '|', ${cs('colTitle')}, '|', ${dt('colStart')}, '|', ${dt('colEnd')}, '|', ${cs('colLoc')}, '|', ${cs('colOIC')}, '|', ${cs('colUniform')}, '|', ${att}, '|', ${cs('colStatus')})`;
  const body = `concat('<b>OIC:</b> ', ${cs('colOIC')}, '<br><b>Uniform:</b> ', ${cs('colUniform')}, '<br><br><i>Synced from the master training workbook (ID ', ${key}, '). Change the workbook, not this meeting.</i>')`;
  const found = "first(body('Find_in_log'))";
  // Blank Start/End rows (empty table lines, TBD events) are skipped instead of failing formatDateTime.
  const upcoming = `@and(not(empty(item()?['{{colStart}}'])), greaterOrEquals(formatDateTime(if(empty(item()?['{{colEnd}}']), '1900-01-01', item()?['{{colEnd}}']), 'yyyy-MM-ddTHH:mm:ss'), ${nowLocal}))`;
  const isNew = `and(equals(length(body('Find_in_log')), 0), not(${cancelled}))`;
  const changed = `and(greater(length(body('Find_in_log')), 0), not(equals(${found}?['Fingerprint'], outputs('Fingerprint'))))`;
  const removed = `@and(not(contains(body('Current_IDs'), item()?['Title'])), greater(item()?['Start'], ${nowLocal}))`;
  const SITE = { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' };
  const LOG = { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{logList}}' };
  const CAL = { id: 'cal', label: 'Calendar id', req: true, kind: 'auto', v: 'Calendar', why: 'Your own calendar. You are the organizer, so updates and cancellations reach everyone.' };
  const meetingFields = [
    { id: 'subj', label: 'Subject', req: true, kind: 'auto', v: c('colTitle'), expr: true },
    { id: 'start', label: 'Start time', req: true, kind: 'auto', v: dt('colStart'), expr: true, why: 'Plain local time, no “Z”. The Time zone field says which zone.' },
    { id: 'end', label: 'End time', req: true, kind: 'auto', v: dt('colEnd'), expr: true },
    { id: 'tz', label: 'Time zone', req: true, kind: 'user', v: '{{tz}}', why: 'In this card’s dropdown it’s labelled like “(UTC-05:00) Eastern Time (US & Canada)”.' },
    { id: 'att', label: 'Required attendees', kind: 'auto', v: att, expr: true, why: 'The row’s Attendees column, or your default invite list.' },
    { id: 'loc', label: 'Location', kind: 'auto', v: c('colLoc'), expr: true },
    { id: 'body', label: 'Body', kind: 'auto', v: body, expr: true },
    { id: 'resp', label: 'Response requested', kind: 'auto', v: 'No', why: 'Saves you from 120 “Accepted” emails.' },
  ];

  const inputs = [
    { id: 'site', label: 'SharePoint / Teams site URL', req: true, ph: 'https://<tenant>.sharepoint-mil.us/sites/YourTeam' },
    { id: 'lib', label: 'Document library', def: 'Documents' },
    { id: 'file', label: 'Workbook path inside the library', req: true, ph: '/Training/Master Training Workbook.xlsx', help: 'Start with “/”. Teams files: /<Channel>/<folder>/<file>.xlsx' },
    { id: 'table', label: 'Excel table name', def: 'tblTraining', help: 'Excel: click in the table → Table Design → Table Name.' },
    { id: 'colId', label: 'Column: permanent event ID', def: 'EventID', help: 'The cure for duplicates. Every row needs an ID that never changes. See Guided Build step 1.' },
    { id: 'colTitle', label: 'Column: event name', def: 'Event' },
    { id: 'colStart', label: 'Column: start (date + time)', def: 'Start' },
    { id: 'colEnd', label: 'Column: end (date + time)', def: 'End' },
    { id: 'colLoc', label: 'Column: location', def: 'Location' },
    { id: 'colOIC', label: 'Column: OIC / POC', def: 'OIC' },
    { id: 'colUniform', label: 'Column: uniform', def: 'Uniform' },
    { id: 'colStatus', label: 'Column: status (Cancelled = cancel the meeting)', def: 'Status' },
    { id: 'colAud', label: 'Column: audience', def: 'Audience', help: 'Values like “All”, “Leaders”, “1PLT, 2PLT”. Several audiences in one cell work (comma, ; or /).' },
    { id: 'colAtt', label: 'Column: extra attendees (optional override)', def: 'Attendees', help: 'Emails here REPLACE the audience for that one event. Usually leave blank.' },
    { id: 'audList', label: 'Audience map list name', def: 'Audience Map', help: 'One row per audience value → who gets invited.' },
    { id: 'attendees', label: 'Fallback invite list (unknown audience)', req: true, ph: 'your.email@army.mil', help: 'Used when the Audience cell is blank or not in the map. Keep it as YOUR email so you notice typos.' },
    { id: 'tz', label: 'Time zone', def: 'Eastern Standard Time', type: 'select',
      options: [['Eastern Standard Time', 'Eastern'], ['Central Standard Time', 'Central'], ['Mountain Standard Time', 'Mountain'], ['US Mountain Standard Time', 'Arizona'], ['Pacific Standard Time', 'Pacific'], ['Alaskan Standard Time', 'Alaska'], ['Hawaiian Standard Time', 'Hawaii'], ['W. Europe Standard Time', 'Germany / Italy'], ['Korea Standard Time', 'Korea'], ['Tokyo Standard Time', 'Japan']] },
    { id: 'logList', label: 'Sync log list name', def: 'Calendar Sync Log', help: 'The flow’s memory: which Outlook meeting belongs to which event ID.' },
    { id: 'every', label: 'Check the workbook every (hours)', def: '4' },
    { id: 'maxCancel', label: 'Max cancellations per run', def: '5', help: 'If more events vanished from the workbook than this, nothing is cancelled and you get an email instead.' },
    { id: 'me', label: 'Your email (for warnings)', req: true, ph: 'first.m.last.mil@army.mil' },
  ];

  const nodes = [
    { id: 'trg', title: 'Recurrence', ic: 'rec', g: '⏱', conn: 'Schedule', badge: '1', doc: 'schedule', search: 'Recurrence',
      fields: [
        { id: 'int', label: 'Interval', req: true, kind: 'user', v: '{{every}}' },
        { id: 'freq', label: 'Frequency', req: true, kind: 'auto', v: 'Hour' },
      ] },
    { id: 'rows', title: 'List training events', rename: true, ic: 'xl', g: 'X', conn: 'Excel Online (Business)', badge: '2', doc: 'excel', search: 'List rows present in a table',
      fields: [
        { id: 'loc', label: 'Location', req: true, kind: 'user', v: '{{site}}' },
        { id: 'lib', label: 'Document Library', req: true, kind: 'user', v: '{{lib}}' },
        { id: 'file', label: 'File', req: true, kind: 'user', v: '{{file}}', why: 'Pick it with the folder icon.' },
        { id: 'table', label: 'Table', req: true, kind: 'user', v: '{{table}}' },
        { id: 'dtf', label: 'DateTime Format (advanced)', kind: 'auto', v: 'ISO 8601', why: 'Without this, dates arrive as numbers like 46012.5.' },
      ], settings: [{ id: 'pag', label: 'Pagination', kind: 'auto', v: 'On · Threshold 5000', why: 'Default is only 256 rows.' }] },
    { id: 'log', title: 'Get sync log', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '3', doc: 'getItems', search: 'Get items',
      fields: [SITE, LOG, { id: 'top', label: 'Top Count', kind: 'auto', v: '5000', why: 'Default is only 100 items.' }] },
    { id: 'aud', title: 'Get audience map', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '3b', doc: 'getItems', search: 'Get items',
      fields: [SITE, { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{audList}}' }, { id: 'top', label: 'Top Count', kind: 'auto', v: '5000', why: 'Default is only 100 items. Also clears the Flow checker warning.' }] },
    { id: 'up', title: 'Upcoming events', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '4', doc: 'dataOps', search: 'Filter array',
      fields: [
        { id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('List_training_events')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: upcoming, expr: true, why: 'Ignores events that are already over (so the first run does not invite people to last year) and rows with a blank Start or End (empty table lines, TBD events).' },
      ] },
    { id: 'loop', title: 'For each upcoming event', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', badge: '5', doc: 'applyEach', search: 'For each',
      fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: "body('Upcoming_events')", expr: true }],
      settings: [{ id: 'conc', label: 'Concurrency control', kind: 'auto', v: 'Off (one at a time)', why: 'Parallel runs can both decide “new” and create the same meeting twice.' }],
      children: [
        { id: 'ma', title: 'Match audience', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '5a', doc: 'dataOps', search: 'Filter array',
          fields: [
            { id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_audience_map')?['body/value']", expr: true },
            { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: audMatch, expr: true, why: 'Every Audience Map row named in this event’s Audience cell. Ignores spaces and capitals.' },
          ] },
        { id: 'ae', title: 'Audience emails', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '5b', doc: 'dataOps', search: 'Select',
          fields: [
            { id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Match_audience')", expr: true },
            { id: 'map', label: 'Map (switch to text mode)', req: true, kind: 'auto', v: "item()?['Emails']", expr: true },
          ] },
        { id: 'fp', title: 'Fingerprint', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '6', doc: 'dataOps', search: 'Compose',
          fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: fp, expr: true, why: 'Every value that matters, glued together. If it matches the log, nothing changed.' }] },
        { id: 'find', title: 'Find in log', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '7', doc: 'dataOps', search: 'Filter array',
          fields: [
            { id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_sync_log')?['body/value']", expr: true },
            { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: `@equals(item()?['Title'], ${key})`, expr: true, why: 'Looks the ID up in memory. No extra SharePoint calls.' },
          ] },
        { id: 'cNew', title: 'New event?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', badge: '8', doc: 'condition', search: 'Condition',
          fields: [
            { id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: isNew, expr: true, why: 'Not in the log yet, and not marked Cancelled.' },
            { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is equal to' },
            { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: 'true', expr: true },
          ],
          yes: [
            { id: 'crt', title: 'Create meeting', rename: true, ic: 'ol', g: 'O', conn: 'Office 365 Outlook', badge: '9', doc: 'outlook', search: 'Create event (V4)', fields: [CAL, ...meetingFields] },
            { id: 'lnew', title: 'Log new meeting', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '10', doc: 'sharepoint', search: 'Create item',
              fields: [SITE, LOG,
                { id: 'title', label: 'Title', req: true, kind: 'auto', v: key, expr: true },
                { id: 'eid', label: 'EventId', kind: 'auto', v: "outputs('Create_meeting')?['body/id']", expr: true, why: 'The Outlook meeting ID: how the flow finds it again.' },
                { id: 'fpv', label: 'Fingerprint', kind: 'auto', v: "outputs('Fingerprint')", expr: true },
                { id: 'st', label: 'Start', kind: 'auto', v: dt('colStart'), expr: true }] },
          ],
          no: [
            { id: 'cChg', title: 'Changed?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', badge: '11', doc: 'condition', search: 'Condition',
              fields: [
                { id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: changed, expr: true, why: 'In the log, but the fingerprint is different.' },
                { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is equal to' },
                { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: 'true', expr: true },
              ],
              yes: [
                { id: 'cCan', title: 'Cancelled?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', badge: '12', doc: 'condition', search: 'Condition',
                  fields: [
                    { id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: cancelled, expr: true },
                    { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is equal to' },
                    { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: 'true', expr: true },
                  ],
                  yes: [
                    { id: 'del', title: 'Cancel meeting', rename: true, ic: 'ol', g: 'O', conn: 'Office 365 Outlook', badge: '13', doc: 'outlook', search: 'Delete event (V2)',
                      fields: [CAL, { id: 'id', label: 'Id', req: true, kind: 'auto', v: `${found}?['EventId']`, expr: true, why: 'Deleting as organizer sends everyone a cancellation.' }] },
                    { id: 'ldel', title: 'Remove from log', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '14', doc: 'sharepoint', search: 'Delete item',
                      fields: [SITE, LOG, { id: 'id', label: 'Id', req: true, kind: 'auto', v: `${found}?['ID']`, expr: true }] },
                  ],
                  no: [
                    { id: 'upd', title: 'Update meeting', rename: true, ic: 'ol', g: 'O', conn: 'Office 365 Outlook', badge: '15', doc: 'outlook', search: 'Update event (V4)',
                      fields: [CAL, { id: 'id', label: 'Id', req: true, kind: 'auto', v: `${found}?['EventId']`, expr: true }, ...meetingFields.slice(0, 7)] },
                    { id: 'lupd', title: 'Update log', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '16', doc: 'sharepoint', search: 'Update item',
                      fields: [SITE, LOG,
                        { id: 'id', label: 'Id', req: true, kind: 'auto', v: `${found}?['ID']`, expr: true },
                        { id: 'title', label: 'Title', req: true, kind: 'auto', v: key, expr: true },
                        { id: 'fpv', label: 'Fingerprint', kind: 'auto', v: "outputs('Fingerprint')", expr: true },
                        { id: 'st', label: 'Start', kind: 'auto', v: dt('colStart'), expr: true }] },
                  ] },
              ],
              no: [] },
          ] },
      ] },
    { id: 'keys', title: 'Current IDs', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '17', doc: 'dataOps', search: 'Select',
      fields: [
        { id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('List_training_events')?['body/value']", expr: true, why: 'ALL rows, past and future.' },
        { id: 'map', label: 'Map (switch to text mode)', req: true, kind: 'auto', v: "trim(string(item()?['{{colId}}']))", expr: true },
      ] },
    { id: 'orph', title: 'Removed events', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', badge: '18', doc: 'dataOps', search: 'Filter array',
      fields: [
        { id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_sync_log')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: removed, expr: true, why: 'In the log, gone from the workbook, still in the future.' },
      ] },
    { id: 'cOrph', title: 'Safe to cancel?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', badge: '19', doc: 'condition', search: 'Condition',
      fields: [
        { id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: "length(body('Removed_events'))", expr: true },
        { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is less than or equal to' },
        { id: 'right', label: 'Choose a value', req: true, kind: 'user', v: '{{maxCancel}}' },
      ],
      yes: [{ id: 'oLoop', title: 'For each removed event', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', badge: '20', doc: 'applyEach', search: 'For each',
        fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: "body('Removed_events')", expr: true }],
        children: [
          { id: 'odel', title: 'Cancel removed meeting', rename: true, ic: 'ol', g: 'O', conn: 'Office 365 Outlook', badge: '21', doc: 'outlook', search: 'Delete event (V2)',
            fields: [CAL, { id: 'id', label: 'Id', req: true, kind: 'auto', v: "item()?['EventId']", expr: true }] },
          { id: 'olog', title: 'Remove log row', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', badge: '22', doc: 'sharepoint', search: 'Delete item',
            fields: [SITE, LOG, { id: 'id', label: 'Id', req: true, kind: 'auto', v: "item()?['ID']", expr: true }] },
        ] }],
      no: [{ id: 'warn', title: 'Send an email (V2)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', badge: '23', doc: 'outlook', search: 'Send an email (V2)',
        fields: [
          { id: 'to', label: 'To', req: true, kind: 'user', v: '{{me}}' },
          { id: 'subj', label: 'Subject', req: true, kind: 'auto', v: "Calendar sync: @{length(body('Removed_events'))} events vanished from the workbook (nothing cancelled)" },
          { id: 'body', label: 'Body', kind: 'auto', v: "Check the workbook (wrong file? IDs renumbered?). IDs: @{join(body('Current_IDs'), ', ')}" },
        ] }] },
  ];

  // Number the cards in canvas order (1, 2, 3 …)
  numberNodes(nodes);

  const deps = [
    ['in:file', 'f:rows.file', 'workbook'], ['in:logList', 'f:log.list', 'memory'],
    ['n:rows', 'f:up.from', 'all rows'], ['n:up', 'f:loop.from', 'future only'],
    ['n:log', 'f:find.from', 'what we made before'], ['n:fp', 'f:cChg.left', 'compare'],
    ['n:find', 'f:cNew.left', 'found?'], ['n:crt', 'f:lnew.eid', 'meeting ID'],
    ['n:rows', 'f:keys.from', ''], ['n:keys', 'f:orph.cond', 'still in workbook?'], ['in:audList', 'f:aud.list', 'who is who'], ['n:aud', 'f:ma.from', ''], ['n:ma', 'f:ae.from', ''], ['n:ae', 'f:crt.att', 'invitees'],
  ];

  const chapters = ['Prep the workbook & log', 'Create the flow', 'Read workbook & memory', 'Loop safely', 'New → create meeting', 'Changed → update or cancel', 'Clean up removed events', 'Test with only you invited'];
  const s = [];
  const add = o => s.push(o);
  const ALL = ['trg', 'rows', 'log', 'aud', 'up', 'loop', 'ma', 'ae', 'fp', 'find', 'cNew', 'crt', 'lnew', 'cChg', 'cCan', 'del', 'ldel', 'upd', 'lupd', 'keys', 'orph', 'cOrph', 'oLoop', 'odel', 'olog', 'warn'];
  const upTo = id => ALL.slice(0, ALL.indexOf(id) + 1);

  // Ch 0
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['{{colId}}', '{{colTitle}}', '{{colStart}}', '{{colEnd}}', '{{colLoc}}', '{{colOIC}}', '{{colUniform}}', '{{colStatus}}', '{{colAud}}', '{{colAtt}}'], spTypes: ['ID (never changes)', 'Excel column', 'Date + time', 'Date + time', 'Excel column', 'Excel column', 'Excel column', 'Cancelled = cancel', 'Who is invited', 'Optional override'], target: '.sp-cols', title: 'Give every event a permanent ID',
    text: 'This is why your first version made extra events: without an ID that never changes, a flow cannot tell “same event, new time” from “brand-new event”.',
    do: ['Add a [[v:{{colId}}]] column as the **first** column of the table', 'Fill it with IDs like [[v:TRG-0001]]. Never reuse or renumber them', 'Add this to your GenAI prompt: [[v:Keep the EventID column. Reuse the existing EventID for any event that already exists, even if its date, time, or name changed. Give new events the next unused ID. Never renumber.]]'],
    why: 'Moved dates become **updates** that slide on everyone’s calendar, not a second meeting.' });
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['{{colStart}}', '{{colEnd}}'], spTypes: ['Date + time', 'Date + time'], target: '.sp-cols', title: 'Start and End must be date + time',
    do: ['Each Start/End cell must hold the date **and** time (like 12/10/2026 06:30)', 'Separate Date and Time columns? Add a column: [[v:=[@Date]+[@[Start Time]]]] and name it [[v:{{colStart}}]] (same for End)', 'Statuses: type [[v:Cancelled]] in Status to cancel a meeting'],
    check: 'Every upcoming row has an ID, a Start, and an End.' });
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['Title', 'EventId', 'Fingerprint', 'Start'], spTypes: ['exists already (holds the workbook ID)', 'Single line of text', 'Multiple lines of text', 'Single line of text'], target: '.sp-cols', title: 'Create the “{{logList}}” list',
    do: ['On [[v:{{site}}]]: **+ New → List → Blank list** → [[v:{{logList}}]]', 'Single line of text: [[v:EventId]] [[v:Start]]', 'Multiple lines of text: [[v:Fingerprint]]'],
    why: 'Title holds the workbook ID. EventId holds Outlook’s meeting ID. That link is the flow’s memory. Type the names exactly, no spaces: SharePoint keeps the first name you type as the column’s permanent internal name, and the flow looks for that.' });
  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['Title', 'Emails'], spTypes: ['the Audience value, e.g. Leaders', 'Multiple lines of text: group and/or personal emails, separated by ;'], target: '.sp-cols', title: 'Create the “{{audList}}” list',
    text: 'This decides who each event invites, based on its **{{colAud}}** cell.',
    do: ['**+ New → List → Blank list** → [[v:{{audList}}]]', 'Add a **Multiple lines of text** column: [[v:Emails]]', 'Paste your rows from this site’s **Review & export** step (Edit in grid view → Ctrl+V)', 'Title must match the words used in the workbook’s {{colAud}} column (capitals and spaces do not matter)'],
    why: 'New audience later = new row here. The flow does not change. An event for “1PLT, 2PLT” invites both.',
    check: 'One row per audience, each with group emails.' });
  add({ ch: 0, screen: 'pa-home', target: '[data-home="create"]', title: 'Who gets invited?',
    text: 'You will be the meeting **organizer**, so every change you push lands on everyone’s calendar.',
    do: ['In the Audience Map, each Emails cell can mix **Outlook group emails** and **individual emails**, e.g. [[v:unit-leaders@army.mil; john.a.doe.mil@army.mil]]', 'Microsoft 365 group email: events also land on the shared group calendar', 'For the first test, put **only your email** in every Emails cell'],
    why: 'Organizer = owner. If you PCS, hand the flow and meetings off before you leave (re-run with a new organizer).' });

  // Ch 1
  add({ ch: 1, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)', do: ['Go to [[v:https://make.powerautomate.appsplatform.us]] → **+ Create**'], doc: 'usgov' });
  add({ ch: 1, screen: 'pa-home', home: 'tiles', target: '[data-tile="scheduled"]', title: 'Pick “Scheduled cloud flow”', do: ['Click **Scheduled cloud flow**'] });
  add({ ch: 1, screen: 'dlg', repeat: '{{every}} · Hour', target: '[data-dlg="form"]', title: 'Name and schedule', do: ['Flow name: [[v:Training Calendar Sync]]', 'Repeat every [[v:{{every}}]] [[v:Hour]]', '**Create**'],
    alt: 'Your old flow: turn it **Off** now so the two do not fight.' });

  // Ch 2
  add({ ch: 2, screen: 'designer', show: upTo('rows'), sel: 'rows', panel: 'params', target: '[data-field="rows.file"]', title: 'Read the workbook table',
    do: ['+ → **List rows present in a table** (Excel Online (Business)) → rename [[v:List training events]]', 'Location [[v:{{site}}]] · Library [[v:{{lib}}]] · File [[v:{{file}}]] · Table [[v:{{table}}]]', 'Show all → DateTime Format: [[v:ISO 8601]]', 'Settings → Pagination **On**, Threshold [[v:5000]]'], doc: 'excel' });
  add({ ch: 2, screen: 'designer', show: upTo('log'), sel: 'log', panel: 'params', target: '[data-field="log.list"]', title: 'Read the memory',
    do: ['+ → **Get items** (SharePoint) → rename [[v:Get sync log]]', 'Site [[v:{{site}}]] · List [[v:{{logList}}]] · Top Count [[v:5000]]'] });
  add({ ch: 2, screen: 'designer', show: upTo('aud'), sel: 'aud', panel: 'params', target: '[data-node="aud"]', title: 'Read the audience map',
    do: ['+ → **Get items** → rename [[v:Get audience map]]', 'Site [[v:{{site}}]] · List [[v:{{audList}}]] · Top Count [[v:5000]]'] });
  add({ ch: 2, screen: 'designer', show: upTo('up'), sel: 'up', panel: 'params', target: '[data-field="up.cond"]', title: 'Only future events',
    do: ['+ → **Filter array** → rename [[v:Upcoming events]]', "From: [[v:outputs('List_training_events')?['body/value']]]", `Edit in advanced mode: [[v:${upcoming}]]`],
    why: 'Past events stay as they are. Nobody gets an invite to last quarter’s range day.' });

  // Ch 3
  add({ ch: 3, screen: 'designer', show: upTo('loop'), sel: 'loop', panel: 'settings', target: '[data-field="loop.conc"]', title: 'Loop one event at a time',
    do: ['+ → **For each** → rename [[v:For each upcoming event]] → [[v:' + "body('Upcoming_events')" + ']]', 'Its **Settings** tab → **Concurrency control**: leave **Off**'],
    why: 'Second cause of duplicates: parallel branches checking the log at the same moment.' });
  add({ ch: 3, screen: 'designer', show: upTo('ma'), sel: 'ma', panel: 'params', target: '[data-field="ma.cond"]', title: 'Match the event’s audience',
    do: ['Inside the loop: **Filter array** → rename [[v:Match audience]]', "From: [[v:outputs('Get_audience_map')?['body/value']]]", `Advanced mode: [[v:${audMatch}]]`] });
  add({ ch: 3, screen: 'designer', show: upTo('ae'), sel: 'ae', panel: 'params', target: '[data-field="ae.map"]', title: 'Collect their emails',
    do: ['**Select** → rename [[v:Audience emails]]', "From: [[v:body('Match_audience')]]", "Text mode Map: [[v:item()?['Emails']]]"],
    why: 'Create meeting joins these with “;” into its attendee list.' });
  add({ ch: 3, screen: 'designer', show: upTo('fp'), sel: 'fp', panel: 'params', target: '[data-field="fp.in"]', title: 'Fingerprint the row',
    do: ['Inside the loop: **Compose** → rename [[v:Fingerprint]]', `Inputs (fx): [[v:${fp}]]`] });
  add({ ch: 3, screen: 'designer', show: upTo('find'), sel: 'find', panel: 'params', target: '[data-field="find.cond"]', title: 'Look it up in memory',
    do: ['**Filter array** → rename [[v:Find in log]]', "From: [[v:outputs('Get_sync_log')?['body/value']]]", `Advanced mode: [[v:@equals(item()?['Title'], ${key})]]`] });

  // Ch 4
  add({ ch: 4, screen: 'designer', show: upTo('cNew'), sel: 'cNew', panel: 'params', target: '[data-node="cNew"]', title: 'Is it new?',
    do: ['**Condition** → rename [[v:New event?]]', `Left (fx): [[v:${isNew}]] · **is equal to** · Right (fx): [[v:true]]`] });
  add({ ch: 4, screen: 'designer', show: upTo('crt'), sel: 'crt', panel: 'params', target: '[data-node="crt"]', title: 'True → create the meeting',
    do: ['In **True**: **Create event (V4)** (Office 365 Outlook) → rename [[v:Create meeting]]', 'Calendar id: **Calendar**', `Subject [[v:${c('colTitle')}]] · Start [[v:${dt('colStart')}]] · End [[v:${dt('colEnd')}]]`, 'Time zone: pick the dropdown entry for [[v:{{tz}}]], e.g. “(UTC-05:00) Eastern Time (US & Canada)”', `Required attendees [[v:${att}]]`, `Location [[v:${c('colLoc')}]] · Body [[v:${body}]]`, 'Show all → Response requested: **No**'], doc: 'outlook' });
  add({ ch: 4, screen: 'designer', show: upTo('lnew'), sel: 'lnew', panel: 'params', target: '[data-node="lnew"]', title: 'Write it to memory',
    do: ['Under it: **Create item** (SharePoint) → rename [[v:Log new meeting]] → list [[v:{{logList}}]]', `Title [[v:${key}]]`, "EventId [[v:outputs('Create_meeting')?['body/id']]]", "Fingerprint [[v:outputs('Fingerprint')]]", `Start [[v:${dt('colStart')}]]`] });

  // Ch 5
  add({ ch: 5, screen: 'designer', show: upTo('cCan'), sel: 'cChg', panel: 'params', target: '[data-node="cChg"]', title: 'False → did it change?',
    do: ['In **False**: **Condition** → rename [[v:Changed?]]', `Left (fx): [[v:${changed}]] · is equal to · [[v:true]]`, 'Inside its **True**: one more **Condition** → rename [[v:Cancelled?]] → Left [[v:' + cancelled + ']] is equal to [[v:true]]'],
    why: 'Unchanged rows do nothing at all, so no daily “meeting updated” spam.' });
  add({ ch: 5, screen: 'designer', show: upTo('ldel'), sel: 'del', panel: 'params', target: '[data-node="del"]', title: 'Cancelled → cancel it',
    do: ['In Cancelled? **True**: **Delete event (V2)** → rename [[v:Cancel meeting]] → Id [[v:' + `${found}?['EventId']` + ']]', '**Delete item** (SharePoint) → rename [[v:Remove from log]] → Id [[v:' + `${found}?['ID']` + ']]'] });
  add({ ch: 5, screen: 'designer', show: upTo('lupd'), sel: 'upd', panel: 'params', target: '[data-node="upd"]', title: 'Otherwise → update it',
    do: ['In Cancelled? **False**: **Update event (V4)** → rename [[v:Update meeting]] → Id [[v:' + `${found}?['EventId']` + ']] → same fields as Create meeting', '**Update item** (SharePoint) → rename [[v:Update log]] → Id [[v:' + `${found}?['ID']` + ']] → new Fingerprint and Start'],
    why: 'Outlook sends the update, and the meeting moves on every attendee’s calendar.' });

  // Ch 6
  add({ ch: 6, screen: 'designer', show: upTo('orph'), sel: 'orph', panel: 'params', target: '[data-field="orph.cond"]', title: 'Find rows deleted from the workbook',
    do: ['**Outside** the loop (below it): **Select** → rename [[v:Current IDs]] → From [[v:' + "outputs('List_training_events')?['body/value']" + ']] → text mode [[v:' + "trim(string(item()?['{{colId}}']))" + ']]', '**Filter array** → rename [[v:Removed events]] → From [[v:' + "outputs('Get_sync_log')?['body/value']" + ']]', `Advanced mode: [[v:${removed}]]`] });
  add({ ch: 6, screen: 'designer', show: ['all'], sel: 'cOrph', panel: 'params', target: '[data-node="cOrph"]', title: 'Cancel them, with a safety cap',
    do: ['**Condition** → rename [[v:Safe to cancel?]] → [[v:' + "length(body('Removed_events'))" + ']] **is less than or equal to** [[v:{{maxCancel}}]]', 'True: **For each** [[v:' + "body('Removed_events')" + ']] → **Delete event (V2)** Id [[v:' + "item()?['EventId']" + ']] → **Delete item** Id [[v:' + "item()?['ID']" + ']]', 'False: **Send an email (V2)** to [[v:{{me}}]] (subject and body on the Preview tab)'],
    why: 'If the GenAI drops half the table, or someone points the flow at the wrong file, nothing gets cancelled. You get a warning instead.' });

  // Ch 7
  add({ ch: 7, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'First run: only you invited',
    do: ['Every Emails cell in [[v:{{audList}}]] = **your email only**; Attendees column empty', '**Save → Flow checker → Test → Run flow**', 'Check your calendar: one meeting per upcoming row', 'Open a few: the body shows the event ID; a meeting for an unknown audience means a typo in {{colAud}}'], alt: 'Errors? Paste them into **Error Help**.' });
  add({ ch: 7, screen: 'run', target: '.runs tr.ok', title: 'Prove there are no duplicates',
    do: ['Run the test **again** without changing anything: the run should do **nothing** (no new meetings)', 'Change one event’s time in the workbook → run → that one meeting moves', 'Set one Status to [[v:Cancelled]] → run → it disappears'],
    check: 'Second run creates zero meetings. That is the duplicate bug, fixed. 🎉' });
  add({ ch: 7, screen: 'run', target: '.runs tr.ok', title: 'Go live',
    do: ['Put the real group emails in [[v:{{audList}}]]. The next run updates every meeting once and invites the right groups', 'Delete the extra events your old flow made (search your calendar for their names)', 'Leave the flow **On**'] });

  return { id: 'calsync', name: 'Training Calendar Sync', icon: '📅', flowName: 'Training Calendar Sync',
    summary: 'Turn the master training workbook into real Outlook meetings: creates new events, moves changed ones, cancels removed or “Cancelled” ones. No duplicates.',
    inputs, srcFields: [
      { id: 'name', label: 'Audience value (as written in the workbook)', req: true, ph: 'Leaders' },
      { id: 'emails', label: 'Invite these (Outlook groups and/or people, separate with ;)', req: true, ph: 'unit-leaders@army.mil; john.a.doe.mil@army.mil', help: 'Mix freely: Outlook group emails AND individual emails in one cell. For the first test, put only your own email.' },
    ],
    rows: { step: 'Audiences', item: 'Audience', add: '+ Add another audience', listInput: 'audList', header: ['Title', 'Emails'], tsv: r => [r.name || '', r.emails || ''] },
    nodes, deps, chapters, steps: s, lists2: { listInput: 'logList', label: 'Also create the sync log list:', cols: ['Title', 'EventId', 'Fingerprint (multi-line)', 'Start'] } };
}

/* ------------------------------------------------------------------ */
/* Monthly OneNote page: gains, losses, rank changes from the roster    */
/* ------------------------------------------------------------------ */
function oneNoteMonthlyRecipe() {
  const MS = "outputs('Month_start')", ME = "outputs('Month_end')";
  const within = (f, a, b) => `and(not(empty(item()?['${f}'])), greaterOrEquals(ticks(item()?['${f}']), ticks(${a})), less(ticks(item()?['${f}']), ticks(${b})))`;
  const gainsC = `@and(${within('FirstSeen', MS, ME)}, greater(ticks(item()?['FirstSeen']), ticks(addDays('{{goLive}}', 1))))`;
  const lossC = `@${within('LastSeen', `addDays(${MS}, -{{staleDays}})`, `addDays(${ME}, -{{staleDays}})`)}`;
  const promoC = `@${within('RankChanged', MS, ME)}`;
  const nm = "concat(item()?['LastName'], ', ', item()?['FirstName'])";
  const d = f => `formatDateTime(item()?['${f}'], 'dd MMM yyyy')`;
  const tbl = (arr, t) => `if(empty(body('${arr}')), '<p>None</p>', replace(body('${t}'), '<table>', '<table border="1">'))`;
  const html = `<html><head><title>@{outputs('Page_title')}</title></head><body>`
    + `<p><b>Gains:</b> @{length(body('Gains'))} · <b>Losses:</b> @{length(body('Losses'))} · <b>Rank changes:</b> @{length(body('Rank_changes'))}</p>`
    + `<h2>New to the unit</h2>@{${tbl('Gains', 'Gains_table')}}`
    + `<h2>Departed</h2>@{${tbl('Losses', 'Losses_table')}}`
    + `<h2>Promotions / rank changes</h2>@{${tbl('Rank_changes', 'Rank_changes_table')}}`
    + `<p><i>Built from the {{rosterList}} list by Power Automate on @{formatDateTime(utcNow(), 'dd MMM yyyy')}. Names, ranks, sections only.</i></p></body></html>`;
  const next1 = (() => { const n = new Date(); const y = n.getMonth() === 11 ? n.getFullYear() + 1 : n.getFullYear(); const m = (n.getMonth() + 1) % 12 + 1; return `${y}-${String(m).padStart(2, '0')}-01T06:00:00Z`; })();
  const SITE = { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' };

  const inputs = [
    { id: 'site', label: 'SharePoint / Teams site URL', req: true, ph: 'https://<tenant>.sharepoint-mil.us/sites/YourTeam', help: 'Where your Master Roster lives.' },
    { id: 'rosterList', label: 'Roster list name', def: 'Master Roster', help: 'From Roster Merge. Needs FirstSeen, LastSeen, PrevRank, RankChanged.' },
    { id: 'goLive', label: 'Date Roster Merge first ran (yyyy-mm-dd)', req: true, ph: '2026-12-01', help: 'Everyone’s FirstSeen is that day, so it is skipped. Otherwise the first page would list the whole unit as gains.' },
    { id: 'staleDays', label: 'Days off every roster before someone counts as departed', def: '3', help: 'Use the same number as Outlook Group Sync.' },
    { id: 'notebook', label: 'OneNote notebook (training plan)', req: true, ph: 'FY27 Training Plan', help: 'You will pick it from a dropdown. Typing it here labels your build sheet.' },
    { id: 'section', label: 'Section that holds the month pages', req: true, ph: 'FY27 Q2' },
    { id: 'firstRun', label: 'First run (1st of next month, 0600 UTC)', def: next1, help: 'The page for a month is made on the 1st of the following month.' },
  ];

  const nodes = [
    { id: 'trg', title: 'Recurrence', ic: 'rec', g: '⏱', conn: 'Schedule', doc: 'schedule', search: 'Recurrence',
      fields: [
        { id: 'int', label: 'Interval', req: true, kind: 'auto', v: '1' },
        { id: 'freq', label: 'Frequency', req: true, kind: 'auto', v: 'Month' },
        { id: 'start', label: 'Start time', kind: 'user', v: '{{firstRun}}', why: 'Repeats on the same day each month.' },
      ] },
    { id: 'ms', title: 'Month start', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: "startOfMonth(getPastTime(1, 'Month'))", expr: true, why: 'First day of LAST month.' }] },
    { id: 'me', title: 'Month end', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: 'startOfMonth(utcNow())', expr: true, why: 'First day of THIS month (the cut-off).' }] },
    { id: 'ttl', title: 'Page title', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: `concat('Personnel changes – ', formatDateTime(${MS}, 'MMMM yyyy'))`, expr: true }] },
    { id: 'ros', title: 'Get roster', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', doc: 'getItems', search: 'Get items',
      fields: [SITE, { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{rosterList}}' }, { id: 'top', label: 'Top Count', kind: 'auto', v: '5000', why: 'Default is only 100 items.' }] },
    { id: 'gF', title: 'Gains', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_roster')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: gainsC, expr: true, why: 'First seen on a roster last month (not on go-live day).' }] },
    { id: 'lF', title: 'Losses', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_roster')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: lossC, expr: true, why: 'Dropped off every roster during last month. Each person is counted in exactly one month.' }] },
    { id: 'pF', title: 'Rank changes', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_roster')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: promoC, expr: true, why: 'Rank changed last month (Roster Merge stamps RankChanged).' }] },
    { id: 'gT', title: 'Gains table', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Create HTML table',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Gains')", expr: true },
        { id: 'cols', label: 'Columns: Custom', kind: 'auto', v: `Rank = item()?['Rank'] · Name = ${nm} · Section = item()?['Section'] · Arrived = ${d('FirstSeen')}` }] },
    { id: 'lT', title: 'Losses table', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Create HTML table',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Losses')", expr: true },
        { id: 'cols', label: 'Columns: Custom', kind: 'auto', v: `Rank = item()?['Rank'] · Name = ${nm} · Section = item()?['Section'] · Last on roster = ${d('LastSeen')}` }] },
    { id: 'pT', title: 'Rank changes table', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Create HTML table',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Rank_changes')", expr: true },
        { id: 'cols', label: 'Columns: Custom', kind: 'auto', v: `Name = ${nm} · Section = item()?['Section'] · From = item()?['PrevRank'] · To = item()?['Rank'] · Date = ${d('RankChanged')}` }] },
    { id: 'html', title: 'Page HTML', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'onenote', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: html, why: 'The <title> becomes the page title. Empty lists show “None”.' }] },
    { id: 'pg', title: 'Get section pages', rename: true, ic: 'on', g: 'N', conn: 'OneNote (Business)', doc: 'onenote', search: 'Get pages for a specific section',
      fields: [
        { id: 'nb', label: 'Notebook Key', req: true, kind: 'user', v: '{{notebook}}', why: 'Pick from the dropdown. It cannot be typed.' },
        { id: 'sec', label: 'Notebook section', req: true, kind: 'user', v: '{{section}}' },
      ] },
    { id: 'ex', title: 'Already made?', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_section_pages')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: "@equals(item()?['title'], outputs('Page_title'))", expr: true, why: 'Running twice in a month will not make a second page.' }] },
    { id: 'c', title: 'Page missing?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition',
      fields: [
        { id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: "length(body('Already_made'))", expr: true },
        { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is equal to' },
        { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: '0' },
      ],
      yes: [{ id: 'crt', title: 'Create page in a section', ic: 'on', g: 'N', conn: 'OneNote (Business)', doc: 'onenote', search: 'Create page in a section',
        fields: [
          { id: 'nb', label: 'Notebook Key', req: true, kind: 'user', v: '{{notebook}}' },
          { id: 'sec', label: 'Notebook section', req: true, kind: 'user', v: '{{section}}' },
          { id: 'body', label: 'Page Content', req: true, kind: 'auto', v: "outputs('Page_HTML')", expr: true },
        ], gotcha: 'The page is added at the bottom of the section as a normal page. Drag it under the month page and press Ctrl+Alt+] to make it a subpage (the connector cannot indent pages).' }],
      no: [] },
  ];
  numberNodes(nodes);

  const deps = [
    ['in:rosterList', 'f:ros.list', 'roster'], ['n:ms', 'f:gF.cond', 'window'], ['n:me', 'f:lF.cond', ''],
    ['n:ros', 'f:gF.from', ''], ['n:gF', 'f:gT.from', ''], ['n:lF', 'f:lT.from', ''], ['n:pF', 'f:pT.from', ''],
    ['n:ttl', 'f:html.in', 'title'], ['n:pg', 'f:ex.from', 'pages there now'], ['n:html', 'f:crt.body', 'the page'], ['in:goLive', 'f:gF.cond', 'skip go-live'],
  ];

  const chapters = ['Get the roster ready', 'Create the flow', 'Pick the month', 'Sort the roster', 'Build the page', 'Put it in OneNote', 'Test & tidy'];
  const s = []; const add = o => s.push(o);
  const ALL = ['trg', 'ms', 'me', 'ttl', 'ros', 'gF', 'lF', 'pF', 'gT', 'lT', 'pT', 'html', 'pg', 'ex', 'c', 'crt'];
  const upTo = id => ALL.slice(0, ALL.indexOf(id) + 1);

  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['FirstSeen', 'LastSeen', 'PrevRank', 'RankChanged'], spTypes: ['Date and time (Roster Merge)', 'Date and time (Roster Merge)', 'Single line of text (add it)', 'Date and time (add it)'], target: '.sp-cols', title: 'Teach Roster Merge to notice promotions',
    text: 'Gains and losses already come from FirstSeen and LastSeen. Promotions need two new columns.',
    do: ['In [[v:{{rosterList}}]] add: [[v:PrevRank]] (Single line of text) and [[v:RankChanged]] (Date and time)', 'In your **Roster Merge** flow, open **Update item** and fill PrevRank and RankChanged with the expressions from the Roster Merge recipe (Guided Build → “Track rank changes”)'],
    why: 'They only change when the Rank really changes, so the page can say “SPC → SGT, 03 Mar”.', check: 'Both columns exist. Roster Merge still runs green.' });
  add({ ch: 0, screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Open the training plan notebook once',
    do: ['Open [[v:{{notebook}}]] in OneNote for the web (from Teams or SharePoint)', 'Click into section [[v:{{section}}]]'],
    why: 'Power Automate’s notebook dropdown lists **recently opened** notebooks. Opening it once makes it show up.',
    alt: 'Error “the user doesn’t have permissions… UserRemoteAPIs”? Your site owner must give your permission level “Use Remote Interfaces”. Paste the error into Error Help.' });

  add({ ch: 1, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)', do: ['Go to [[v:https://make.powerautomate.appsplatform.us]] → **+ Create**'], doc: 'usgov' });
  add({ ch: 1, screen: 'pa-home', home: 'tiles', target: '[data-tile="scheduled"]', title: 'Pick “Scheduled cloud flow”', do: ['Click **Scheduled cloud flow**'] });
  add({ ch: 1, screen: 'dlg', repeat: '1 · Month', target: '[data-dlg="form"]', title: 'Name it, run monthly', do: ['Flow name: [[v:Monthly Personnel Page]]', 'Starting: the 1st of next month, 06:00', 'Repeat every [[v:1]] [[v:Month]] → **Create**'] });

  add({ ch: 2, screen: 'designer', show: upTo('me'), sel: 'ms', panel: 'params', target: '[data-node="ms"]', title: 'Work out last month',
    do: ['+ → **Compose** → rename [[v:Month start]] → fx [[v:' + "startOfMonth(getPastTime(1, 'Month'))" + ']]', '+ → **Compose** → rename [[v:Month end]] → fx [[v:startOfMonth(utcNow())]]'], doc: 'expr' });
  add({ ch: 2, screen: 'designer', show: upTo('ttl'), sel: 'ttl', panel: 'params', target: '[data-field="ttl.in"]', title: 'Make the page title',
    do: ['**Compose** → rename [[v:Page title]]', `fx: [[v:concat('Personnel changes – ', formatDateTime(${MS}, 'MMMM yyyy'))]]`], check: 'Gives “Personnel changes – November 2026”.' });

  add({ ch: 3, screen: 'designer', show: upTo('ros'), sel: 'ros', panel: 'params', target: '[data-field="ros.list"]', title: 'Read the roster',
    do: ['**Get items** → rename [[v:Get roster]]', 'Site [[v:{{site}}]] · List [[v:{{rosterList}}]] · Top Count [[v:5000]]'] });
  add({ ch: 3, screen: 'designer', show: upTo('gF'), sel: 'gF', panel: 'params', target: '[data-field="gF.cond"]', title: 'Gains',
    do: ['**Filter array** → rename [[v:Gains]] → From [[v:' + "outputs('Get_roster')?['body/value']" + ']]', `Edit in advanced mode: [[v:${gainsC}]]`] });
  add({ ch: 3, screen: 'designer', show: upTo('lF'), sel: 'lF', panel: 'params', target: '[data-field="lF.cond"]', title: 'Losses',
    do: ['**Filter array** → rename [[v:Losses]] → same From', `Advanced mode: [[v:${lossC}]]`],
    why: 'Someone last seen on the 30th is not “gone” until {{staleDays}} days later, so they land on next month’s page. Nobody is counted twice.' });
  add({ ch: 3, screen: 'designer', show: upTo('pF'), sel: 'pF', panel: 'params', target: '[data-field="pF.cond"]', title: 'Rank changes',
    do: ['**Filter array** → rename [[v:Rank changes]] → same From', `Advanced mode: [[v:${promoC}]]`] });

  add({ ch: 4, screen: 'designer', show: upTo('pT'), sel: 'gT', panel: 'params', target: '[data-node="gT"]', title: 'Three tables',
    do: ['**Create HTML table** ×3 → rename [[v:Gains table]], [[v:Losses table]], [[v:Rank changes table]]', 'From: the matching Filter array body', 'Columns: **Custom**, then the headers and values shown on the Preview tab (click each table card)'],
    why: 'No DoD IDs or other PII on the page: rank, name, section, date.' });
  add({ ch: 4, screen: 'designer', show: upTo('html'), sel: 'html', panel: 'params', target: '[data-field="html.in"]', title: 'Assemble the page',
    do: ['**Compose** → rename [[v:Page HTML]]', `Paste into Inputs: [[v:${html}]]`],
    alt: 'Pasting @{…} parts: they turn into purple tokens on their own. If one stays as plain text, re-add it with the fx box.' });

  add({ ch: 5, screen: 'designer', show: upTo('pg'), sel: 'pg', panel: 'params', target: '[data-field="pg.nb"]', title: 'Look at the section first',
    do: ['**Get pages for a specific section** (OneNote (Business)) → rename [[v:Get section pages]]', 'Notebook Key: pick [[v:{{notebook}}]] · Notebook section: pick [[v:{{section}}]]'], doc: 'onenote' });
  add({ ch: 5, screen: 'designer', show: upTo('ex'), sel: 'ex', panel: 'params', target: '[data-field="ex.cond"]', title: 'Skip if the page exists',
    do: ['**Filter array** → rename [[v:Already made?]] → From [[v:' + "outputs('Get_section_pages')?['body/value']" + ']]', "Advanced mode: [[v:@equals(item()?['title'], outputs('Page_title'))]]"] });
  add({ ch: 5, screen: 'designer', show: ['all'], sel: 'crt', panel: 'params', target: '[data-node="crt"]', title: 'Create the page',
    do: ['**Condition** → rename [[v:Page missing?]] → [[v:' + "length(body('Already_made'))" + ']] **is equal to** [[v:0]]', 'In **True**: **Create page in a section** → same notebook and section', "Page Content: [[v:outputs('Page_HTML')]]"] });

  add({ ch: 6, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'Test it now',
    do: ['**Save → Flow checker → Test → Manually → Run flow**', 'Open the section: a page called **Personnel changes – <last month>** is at the bottom'], alt: 'Errors? Paste them into **Error Help**.' });
  add({ ch: 6, screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Make it a subpage',
    do: ['Drag the new page right under that month’s page', 'With it selected, press **Ctrl+Alt+]** (or right-click → **Make Subpage**)'],
    why: 'The connector cannot indent pages, so this one move stays manual. It takes two seconds a month.' });
  add({ ch: 6, screen: 'run', target: '.runs tr.ok', title: 'Sanity-check the numbers',
    do: ['Compare the Gains and Losses with what S1 tracked', 'Someone missing from Gains? Their FirstSeen is in another month or blank', 'Whole unit listed as gains? Fix the go-live date ([[v:{{goLive}}]])', 'Leave the flow **On**: next page appears on the 1st'],
    check: 'A correct page for last month. 🎉' });

  return { id: 'onenote', name: 'Monthly Personnel Page', icon: '🗒️', flowName: 'Monthly Personnel Page',
    summary: 'On the 1st of each month, add a OneNote page to the training plan listing last month’s gains, losses, and promotions from the Master Roster.',
    inputs, nodes, deps, chapters, steps: s, lists2: { listInput: 'rosterList', label: 'Your roster list needs:', cols: ['FirstSeen', 'LastSeen', 'PrevRank', 'RankChanged', 'Rank', 'LastName', 'FirstName', 'Section'] } };
}

/* ------------------------------------------------------------------ */
/* Suspense reminders: Taskings list → per-person digest + leader watch */
/* ------------------------------------------------------------------ */
function suspenseRecipe() {
  const P = "items('For_each_person')";
  const today = "formatDateTime(convertFromUtc(utcNow(), '{{tz}}'), 'yyyy-MM-dd')";
  const odata = "Suspense le '@{addDays(utcNow(), {{window}})}' and LastSeen ge '@{addDays(utcNow(), -{{staleDays}})}'";
  const openC = "@not(contains(concat(',', replace(toLower('{{done}}'), ' ', ''), ','), concat(',', toLower(trim(coalesce(item()?['Status'], ''))), ',')))";
  const days = "div(sub(ticks(convertFromUtc(item()?['Suspense'], '{{tz}}', 'yyyy-MM-dd')), ticks(outputs('Today'))), 864000000000)";
  const email = "toLower(trim(coalesce(item()?['AssignedTo']{{pocType}}, '')))";
  const map = `Task = item()?['Title'] · Section = item()?['Section'] · Email = ${email} · Due = convertFromUtc(item()?['Suspense'], '{{tz}}', 'ddd dd MMM') · Days = ${days} · Status = item()?['Status'] · Link = item()?['DocLink']`;
  const theirsC = `@equals(item()?['Email'], ${P})`;
  const hitsC = "@or(less(item()?['Days'], 0), contains(createArray({{days}}), item()?['Days']))";
  const remind = `and(not(empty(${P})), greater(length(body('Hits_today')), 0))`;
  const when = "if(less(item()?['Days'], 0), concat(string(mul(item()?['Days'], -1)), ' days OVERDUE'), if(equals(item()?['Days'], 0), 'TODAY', concat('in ', string(item()?['Days']), ' days')))";
  const cols = `Due = item()?['Due'] · When = ${when} · Tasking = item()?['Task'] · Section = item()?['Section'] · Status = item()?['Status'] · Link = item()?['Link']`;
  const to = `if(equals('{{test}}', 'Yes'), '{{me}}', ${P})`;
  const imp = "if(contains(string(body('Hits_today')), '\"Days\":-'), 'High', 'Normal')";
  const watchC = "@lessOrEquals(item()?['Days'], {{leadDays}})";
  const SITE = { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' };

  const inputs = [
    { id: 'site', label: 'SharePoint / Teams site URL', req: true, ph: 'https://<tenant>.sharepoint-mil.us/sites/YourTeam' },
    { id: 'taskList', label: 'Taskings list name', def: 'Taskings', help: 'The combined list from the Tasking Tracker recipe.' },
    { id: 'pocType', label: 'AssignedTo column type', def: '', type: 'select', options: [['', 'Single line of text (emails typed in)'], ["?['Email']", 'Person column']], help: 'List settings → click AssignedTo to see its type.' },
    { id: 'done', label: 'Status values that mean finished', def: 'complete,completed,done,closed', help: 'Comma-separated. Anything else, including blank, counts as open.' },
    { id: 'days', label: 'Remind POCs this many days before suspense', def: '7,3,1,0', help: 'Plus every weekday once overdue. 0 = due today.' },
    { id: 'window', label: 'Look-ahead window (days)', def: '14', help: 'At least your biggest reminder number.' },
    { id: 'leadDays', label: 'Leader watch list: overdue + due within (days)', def: '1' },
    { id: 'me', label: 'Your email (leader watch list + test mode)', req: true, ph: 'first.m.last.mil@army.mil' },
    { id: 'cc', label: 'Also send the watch list to (optional, ; between)', ph: 'xo@army.mil; 1sg@army.mil' },
    { id: 'test', label: 'Test mode (all POC emails come to you)', def: 'Yes', type: 'select', options: [['Yes', 'Yes: send everything to me'], ['No', 'No: email the POCs']], help: 'Run a week in test mode before switching to No.' },
    { id: 'staleDays', label: 'Skip taskings gone from every tracker for (days)', def: '3' },
    { id: 'hour', label: 'Send at (hour, 0–23, weekdays)', def: '7' },
    { id: 'tz', label: 'Time zone', def: 'Eastern Standard Time', type: 'select',
      options: [['Eastern Standard Time', 'Eastern'], ['Central Standard Time', 'Central'], ['Mountain Standard Time', 'Mountain'], ['US Mountain Standard Time', 'Arizona'], ['Pacific Standard Time', 'Pacific'], ['Alaskan Standard Time', 'Alaska'], ['Hawaiian Standard Time', 'Hawaii'], ['W. Europe Standard Time', 'Germany / Italy'], ['Korea Standard Time', 'Korea'], ['Tokyo Standard Time', 'Japan']] },
  ];

  const nodes = [
    { id: 'trg', title: 'Recurrence', ic: 'rec', g: '⏱', conn: 'Schedule', doc: 'schedule', search: 'Recurrence',
      fields: [{ id: 'int', label: 'Interval', req: true, kind: 'auto', v: '1' }, { id: 'freq', label: 'Frequency', req: true, kind: 'auto', v: 'Week' },
        { id: 'tz', label: 'Time zone', kind: 'user', v: '{{tz}}' },
        { id: 'wd', label: 'On these days', kind: 'auto', v: 'Monday, Tuesday, Wednesday, Thursday, Friday' }, { id: 'hours', label: 'At these hours', kind: 'user', v: '{{hour}}' }] },
    { id: 'td', title: 'Today', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: today, expr: true, why: 'Today’s date where you are, not in UTC.' }] },
    { id: 'get', title: 'Get taskings due soon', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', doc: 'getItems', search: 'Get items',
      fields: [SITE, { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{taskList}}' },
        { id: 'filter', label: 'Filter Query', kind: 'auto', v: odata, why: 'Due within the window (overdue included) and still on a section tracker.' },
        { id: 'order', label: 'Order By', kind: 'auto', v: 'Suspense asc' }, { id: 'top', label: 'Top Count', kind: 'auto', v: '5000' }] },
    { id: 'open', title: 'Open only', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_taskings_due_soon')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: openC, expr: true, why: 'Drops anything whose Status is on your “finished” list.' }] },
    { id: 'due', title: 'Due list', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Select',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Open_only')", expr: true },
        { id: 'map', label: 'Map (key / value)', req: true, kind: 'auto', v: map, why: 'Days = whole days until suspense (negative = overdue).' }] },
    { id: 'em', title: 'Emails', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Select',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Due_list')", expr: true }, { id: 'map', label: 'Map (switch to text mode)', req: true, kind: 'auto', v: "item()?['Email']", expr: true }] },
    { id: 'ppl', title: 'People', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: "union(body('Emails'), body('Emails'))", expr: true, why: 'union() with itself = each email once.' }] },
    { id: 'loop', title: 'For each person', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', doc: 'applyEach', search: 'For each',
      fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: "outputs('People')", expr: true }],
      children: [
        { id: 'th', title: 'Their taskings', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
          fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Due_list')", expr: true }, { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: theirsC, expr: true }] },
        { id: 'hit', title: 'Hits today', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
          fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Their_taskings')", expr: true },
            { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: hitsC, expr: true, why: 'Overdue, or exactly {{days}} days out. Other days stay quiet.' }] },
        { id: 'c', title: 'Remind?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition',
          fields: [{ id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: remind, expr: true, why: 'Has an email and something hit today.' },
            { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is equal to' }, { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: 'true', expr: true }],
          yes: [
            { id: 'tbl', title: 'Their table', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Create HTML table',
              fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Their_taskings')", expr: true, why: 'All their open taskings in the window, not just today’s hits: one digest.' },
                { id: 'cols', label: 'Columns: Custom', kind: 'auto', v: cols }] },
            { id: 'mail', title: 'Send an email (V2)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', doc: 'outlook', search: 'Send an email (V2)',
              fields: [{ id: 'to', label: 'To', req: true, kind: 'auto', v: to, expr: true, why: 'Test mode sends it to you instead.' },
                { id: 'subj', label: 'Subject', req: true, kind: 'auto', v: "Suspense reminder: @{length(body('Their_taskings'))} open tasking(s)" },
                { id: 'body', label: 'Body', kind: 'auto', v: "@{if(equals('{{test}}', 'Yes'), concat('<p><b>TEST MODE</b>, would go to ', " + P + ", '</p>'), '')}<p>Your open taskings from the {{taskList}} tracker:</p>@{replace(body('Their_table'), '<table>', '<table border=\"1\">')}<p>Done? Set Status to Complete on your section tracker and the reminders stop.</p>" },
                { id: 'imp', label: 'Importance', kind: 'auto', v: imp, expr: true, why: 'High when anything is overdue.' }] },
          ], no: [] },
      ] },
    { id: 'w', title: 'Watch list', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Due_list')", expr: true }, { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: watchC, expr: true, why: 'Overdue or due within {{leadDays}} day(s), unassigned ones included.' }] },
    { id: 'wc', title: 'Anything to watch?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition',
      fields: [{ id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: "length(body('Watch_list'))", expr: true }, { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is greater than' }, { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: '0' }],
      yes: [
        { id: 'wt', title: 'Watch table', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Create HTML table',
          fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Watch_list')", expr: true }, { id: 'cols', label: 'Columns: Custom', kind: 'auto', v: cols.replace(' · Status', " · POC = if(empty(item()?['Email']), 'UNASSIGNED', item()?['Email']) · Status") }] },
        { id: 'wm', title: 'Send an email (V2)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', doc: 'outlook', search: 'Send an email (V2)',
          fields: [{ id: 'to', label: 'To', req: true, kind: 'user', v: '{{me}}' }, { id: 'cc', label: 'CC', kind: 'user', v: '{{cc}}' },
            { id: 'subj', label: 'Subject', req: true, kind: 'auto', v: "Suspense watch: @{length(body('Watch_list'))} overdue or due within {{leadDays}} day(s)" },
            { id: 'body', label: 'Body', kind: 'auto', v: "@{replace(body('Watch_table'), '<table>', '<table border=\"1\">')}" }] },
      ], no: [] },
  ];
  numberNodes(nodes);

  const deps = [['in:taskList', 'f:get.list', 'taskings'], ['n:get', 'f:open.from', ''], ['n:td', 'f:due.map', 'days left'], ['n:open', 'f:due.from', ''],
    ['n:due', 'f:em.from', ''], ['n:ppl', 'f:loop.from', 'each POC'], ['n:due', 'f:th.from', ''], ['n:th', 'f:hit.from', ''], ['n:hit', 'f:c.left', 'anything today?'], ['n:due', 'f:w.from', 'leader view']];

  const chapters = ['Check the tracker', 'Create the flow', 'Find what’s due', 'Who gets an email', 'Remind each POC', 'Leader watch list', 'Test & go live'];
  const s = []; const add = o => s.push(o);
  const ALL = ['trg', 'td', 'get', 'open', 'due', 'em', 'ppl', 'loop', 'th', 'hit', 'c', 'tbl', 'mail', 'w', 'wc', 'wt', 'wm'];
  const upTo = id => ALL.slice(0, ALL.indexOf(id) + 1);

  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['Title', 'Section', 'AssignedTo', 'Suspense', 'Status', 'DocLink', 'LastSeen'],
    spTypes: ['Tasking name', 'Text', 'Email (text or Person)', 'Date and time', 'Single line of text', 'Link / text', 'Date (Tasking Tracker)'], target: '.sp-cols', title: 'Check the “{{taskList}}” list',
    text: 'Reminders read the combined list the Tasking Tracker flow keeps current. Nothing new to build.',
    do: ['Open [[v:{{taskList}}]] → check **AssignedTo** has emails, **Suspense** is a date', 'Note the AssignedTo column type (text or Person) and set it on the Inputs tab', 'Status should be plain text. A Choice column works if you change [[v:Status]] to [[v:Status/Value]] in the expressions'],
    why: 'Blank AssignedTo means nobody gets reminded. Those land on your watch list as UNASSIGNED.' });

  add({ ch: 1, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)', do: ['Go to [[v:https://make.powerautomate.appsplatform.us]] → **+ Create**'], doc: 'usgov' });
  add({ ch: 1, screen: 'pa-home', home: 'tiles', target: '[data-tile="scheduled"]', title: 'Pick “Scheduled cloud flow”', do: ['Click **Scheduled cloud flow**'] });
  add({ ch: 1, screen: 'dlg', repeat: '1 · Week', target: '[data-dlg="form"]', title: 'Name it, run weekdays', do: ['Flow name: [[v:Suspense Reminders]]', 'Repeat every [[v:1]] [[v:Week]] → **On these days**: Mon–Fri → **Create**', 'Recurrence → Time zone [[v:{{tz}}]] · At these hours [[v:{{hour}}]]'] });

  add({ ch: 2, screen: 'designer', show: upTo('get'), sel: 'get', panel: 'params', target: '[data-field="get.filter"]', title: 'Read taskings due soon',
    do: [`**Compose** → rename [[v:Today]] → fx [[v:${today}]]`, '**Get items** → rename [[v:Get taskings due soon]] → list [[v:{{taskList}}]]', `Filter Query: [[v:${odata}]]`, 'Order By [[v:Suspense asc]] · Top Count [[v:5000]]'] });
  add({ ch: 2, screen: 'designer', show: upTo('open'), sel: 'open', panel: 'params', target: '[data-field="open.cond"]', title: 'Drop finished ones',
    do: ['**Filter array** → rename [[v:Open only]] → From [[v:' + "outputs('Get_taskings_due_soon')?['body/value']" + ']]', `Advanced mode: [[v:${openC}]]`] });
  add({ ch: 2, screen: 'designer', show: upTo('due'), sel: 'due', panel: 'params', target: '[data-field="due.map"]', title: 'Days left for each',
    do: ['**Select** → rename [[v:Due list]] → From [[v:' + "body('Open_only')" + ']]', 'Add keys **Task, Section, Email, Due, Days, Status, Link** with the values on the Preview tab', `Days: [[v:${days}]]`] });

  add({ ch: 3, screen: 'designer', show: upTo('ppl'), sel: 'ppl', panel: 'params', target: '[data-field="ppl.in"]', title: 'One email per person',
    do: ['**Select** → rename [[v:Emails]] → From [[v:' + "body('Due_list')" + ']] → text mode [[v:' + "item()?['Email']" + ']]', '**Compose** → rename [[v:People]] → fx [[v:' + "union(body('Emails'), body('Emails'))" + ']]'],
    why: 'Five taskings for one POC = one digest email, not five.' });

  add({ ch: 4, screen: 'designer', show: upTo('hit'), sel: 'hit', panel: 'params', target: '[data-field="hit.cond"]', title: 'Loop the POCs',
    do: ['**For each** → rename [[v:For each person]] → [[v:' + "outputs('People')" + ']]', 'Inside: **Filter array** [[v:Their taskings]] → From Due list → [[v:' + theirsC + ']]', `**Filter array** [[v:Hits today]] → From [[v:body('Their_taskings')]] → [[v:${hitsC}]]`] });
  add({ ch: 4, screen: 'designer', show: upTo('tbl'), sel: 'tbl', panel: 'params', target: '[data-node="tbl"]', title: 'Only when something is due',
    do: [`**Condition** → rename [[v:Remind?]] → fx [[v:${remind}]] is equal to [[v:true]]`, 'True: **Create HTML table** → rename [[v:Their table]] → From [[v:' + "body('Their_taskings')" + ']] → Custom columns from the Preview tab'] });
  add({ ch: 4, screen: 'designer', show: upTo('mail'), sel: 'mail', panel: 'params', target: '[data-node="mail"]', title: 'Send the reminder',
    do: [`**Send an email (V2)** → To fx [[v:${to}]]`, "Subject: [[v:Suspense reminder: @{length(body('Their_taskings'))} open tasking(s)]]", '**Show all** → Importance → **Enter custom value** → fx [[v:' + imp + ']]', 'Body: paste from the Preview tab (code view </> in the body box)'],
    why: 'Test mode = Yes until you trust it. Every email comes to you, marked with who it would have gone to.' });

  add({ ch: 5, screen: 'designer', show: ['all'], sel: 'w', panel: 'params', target: '[data-field="w.cond"]', title: 'Your watch list',
    do: ['**Outside** the loop: **Filter array** → rename [[v:Watch list]] → From Due list', `Advanced mode: [[v:${watchC}]]`, '**Condition** [[v:Anything to watch?]] → True: **Create HTML table** [[v:Watch table]] + **Send an email (V2)** to [[v:{{me}}]] (CC [[v:{{cc}}]])'],
    why: 'Leaders see overdue and next-day items daily, including ones with no POC.' });

  add({ ch: 6, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'Test it',
    do: ['**Save → Flow checker → Test → Run flow**', 'Check your inbox: one TEST MODE email per POC with a hit today + the watch list'], alt: 'Errors? Paste them into **Error Help**.' });
  add({ ch: 6, screen: 'run', target: '.runs tr.ok', title: 'Go live',
    do: ['Let it run a week in test mode. Check the days and names are right', 'Then change **Test mode** to No: To field becomes the POC', 'Tell the sections: “Mark Complete on your tracker and the reminders stop.”'],
    check: 'POCs get a digest 7, 3, 1 and 0 days out and every weekday once overdue. 🎉' });

  return { id: 'suspense', name: 'Suspense Reminders', icon: '⏰', flowName: 'Suspense Reminders',
    summary: 'Every weekday morning: each POC gets one digest of their open taskings when one is 7/3/1/0 days out or overdue, and you get a watch list of overdue and next-day items. Reads the Tasking Tracker list.',
    inputs, nodes, deps, chapters, steps: s,
    clipSrc: { today, odata, openC, days, email, theirsC, hitsC, remind, cols, watchCols: nodes.find(n => n.id === 'wc').yes[0].fields[1].v, to, imp, watchC } };
}

/* ------------------------------------------------------------------ */
/* Monthly training-plan page: workbook table → OneNote page            */
/* ------------------------------------------------------------------ */
function trainingPlanRecipe() {
  const MS = "outputs('Month_start')", ME = "outputs('Month_end')";
  const base = "startOfMonth(convertFromUtc(utcNow(), '{{tz}}'))";
  const msX = `formatDateTime(addToTime(${base}, {{ahead}}, 'Month'), 'yyyy-MM-dd')`;
  const meX = `formatDateTime(addToTime(${base}, add({{ahead}}, 1), 'Month'), 'yyyy-MM-dd')`;
  const day = "formatDateTime(coalesce(item()?['{{colStart}}'], '1900-01-01'), 'yyyy-MM-dd')";
  const evC = `@and(greaterOrEquals(${day}, ${MS}), less(${day}, ${ME}), not(equals(toLower(trim(coalesce(item()?['{{colStatus}}'], ''))), 'cancelled')))`;
  const ttlX = `concat('Training plan – ', formatDateTime(${MS}, 'MMMM yyyy'))`;
  const cols = "Date = formatDateTime(item()?['{{colStart}}'], 'ddd dd MMM')"
    + " · Time = concat(formatDateTime(item()?['{{colStart}}'], 'HHmm'), '–', formatDateTime(item()?['{{colEnd}}'], 'HHmm'))"
    + " · Event = item()?['{{colTitle}}'] · Location = item()?['{{colLoc}}'] · OIC = item()?['{{colOIC}}'] · Uniform = item()?['{{colUniform}}'] · Audience = item()?['{{colAud}}'] · Status = item()?['{{colStatus}}']";
  const html = `<html><head><title>@{outputs('Page_title')}</title></head><body>`
    + `<p><b>@{length(body('Month_events'))} events</b> · @{formatDateTime(${MS}, 'dd MMM')} to @{formatDateTime(addDays(${ME}, -1), 'dd MMM yyyy')}</p>`
    + `@{if(empty(body('Month_events')), '<p>No events in the workbook for this month yet.</p>', replace(body('Plan_table'), '<table>', '<table border="1">'))}`
    + `<p><i>Snapshot of the master training workbook, made @{formatDateTime(convertFromUtc(utcNow(), '{{tz}}'), 'dd MMM yyyy HHmm')}. The Outlook meetings are the live version.</i></p></body></html>`;
  const next20 = (() => { const n = new Date(); let y = n.getFullYear(), m = n.getMonth() + 1; if (n.getDate() >= 20) { m++; if (m > 12) { m = 1; y++; } } return `${y}-${String(m).padStart(2, '0')}-20T12:00:00Z`; })();

  const inputs = [
    { id: 'site', label: 'SharePoint / Teams site URL (where the workbook is)', req: true, ph: 'https://<tenant>.sharepoint-mil.us/sites/YourTeam' },
    { id: 'lib', label: 'Document library', def: 'Documents' },
    { id: 'file', label: 'Workbook path inside the library', req: true, ph: '/Training/Master Training Workbook.xlsx', help: 'Same workbook as Training Calendar Sync.' },
    { id: 'table', label: 'Excel table name', def: 'tblTraining' },
    { id: 'colTitle', label: 'Column: event name', def: 'Event' },
    { id: 'colStart', label: 'Column: start (date + time)', def: 'Start' },
    { id: 'colEnd', label: 'Column: end (date + time)', def: 'End' },
    { id: 'colLoc', label: 'Column: location', def: 'Location' },
    { id: 'colOIC', label: 'Column: OIC / POC', def: 'OIC' },
    { id: 'colUniform', label: 'Column: uniform', def: 'Uniform' },
    { id: 'colAud', label: 'Column: audience', def: 'Audience' },
    { id: 'colStatus', label: 'Column: status (Cancelled rows are left off)', def: 'Status' },
    { id: 'planCols', label: 'Page table columns (Header = value · Header = value)', def: cols, help: 'To copy the layout of your current OneNote page, use the OneNote page → “Match my existing page”.' },
    { id: 'tz', label: 'Time zone', def: 'Eastern Standard Time', type: 'select',
      options: [['Eastern Standard Time', 'Eastern'], ['Central Standard Time', 'Central'], ['Mountain Standard Time', 'Mountain'], ['US Mountain Standard Time', 'Arizona'], ['Pacific Standard Time', 'Pacific'], ['Alaskan Standard Time', 'Alaska'], ['Hawaiian Standard Time', 'Hawaii'], ['W. Europe Standard Time', 'Germany / Italy'], ['Korea Standard Time', 'Korea'], ['Tokyo Standard Time', 'Japan']] },
    { id: 'ahead', label: 'Which month goes on the page', def: '1', type: 'select', options: [['1', 'Next month (publish ahead)'], ['0', 'This month']] },
    { id: 'firstRun', label: 'First run (repeats on this day every month, UTC)', def: next20, help: 'Default: the 20th, so next month’s plan is out ~10 days early.' },
    { id: 'notebook', label: 'OneNote notebook (training plan)', req: true, ph: 'FY27 Training Plan', help: 'Same notebook as the Monthly Personnel Page.' },
    { id: 'section', label: 'Section that holds the month pages', req: true, ph: 'FY27 Q2' },
  ];

  const nodes = [
    { id: 'trg', title: 'Recurrence', ic: 'rec', g: '⏱', conn: 'Schedule', doc: 'schedule', search: 'Recurrence',
      fields: [{ id: 'int', label: 'Interval', req: true, kind: 'auto', v: '1' }, { id: 'freq', label: 'Frequency', req: true, kind: 'auto', v: 'Month' },
        { id: 'start', label: 'Start time', kind: 'user', v: '{{firstRun}}', why: 'Repeats on the same day each month.' }] },
    { id: 'ms', title: 'Month start', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: msX, expr: true, why: 'First day of the plan month, in your time zone.' }] },
    { id: 'me', title: 'Month end', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: meX, expr: true, why: 'First day of the month after (the cut-off).' }] },
    { id: 'ttl', title: 'Page title', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: ttlX, expr: true }] },
    { id: 'rows', title: 'List training events', rename: true, ic: 'xl', g: 'X', conn: 'Excel Online (Business)', doc: 'excel', search: 'List rows present in a table',
      fields: [
        { id: 'loc', label: 'Location', req: true, kind: 'user', v: '{{site}}' },
        { id: 'lib', label: 'Document Library', req: true, kind: 'user', v: '{{lib}}' },
        { id: 'file', label: 'File', req: true, kind: 'user', v: '{{file}}', why: 'Pick it with the folder icon.' },
        { id: 'table', label: 'Table', req: true, kind: 'user', v: '{{table}}' },
        { id: 'ord', label: 'Order By (advanced)', kind: 'auto', v: '{{colStart}} asc', why: 'Rows come out in date order, so the table reads top to bottom.' },
        { id: 'dtf', label: 'DateTime Format (advanced)', kind: 'auto', v: 'ISO 8601', why: 'Without this, dates arrive as numbers like 46012.5.' },
      ], settings: [{ id: 'pag', label: 'Pagination', kind: 'auto', v: 'On · Threshold 5000', why: 'Default is only 256 rows.' }] },
    { id: 'ev', title: 'Month events', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('List_training_events')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: evC, expr: true, why: 'Starts in the plan month and is not Cancelled. Blank dates are skipped, not errors.' }] },
    { id: 'tbl', title: 'Plan table', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Create HTML table',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Month_events')", expr: true },
        { id: 'cols', label: 'Columns: Custom', kind: 'user', v: '{{planCols}}', why: 'Each “Header = value” is one row in Custom columns: header on the left, value with fx on the right.' }] },
    { id: 'html', title: 'Page HTML', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'onenote', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: html, why: 'The <title> becomes the page title.' }] },
    { id: 'pg', title: 'Get section pages', rename: true, ic: 'on', g: 'N', conn: 'OneNote (Business)', doc: 'onenote', search: 'Get pages for a specific section',
      fields: [{ id: 'nb', label: 'Notebook Key', req: true, kind: 'user', v: '{{notebook}}', why: 'Pick from the dropdown. It cannot be typed.' },
        { id: 'sec', label: 'Notebook section', req: true, kind: 'user', v: '{{section}}' }] },
    { id: 'ex', title: 'Already made?', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_section_pages')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: "@equals(item()?['title'], outputs('Page_title'))", expr: true, why: 'A second run in the month will not make a second page.' }] },
    { id: 'c', title: 'Page missing?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition',
      fields: [{ id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: "length(body('Already_made'))", expr: true },
        { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is equal to' }, { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: '0' }],
      yes: [{ id: 'crt', title: 'Create page in a section', ic: 'on', g: 'N', conn: 'OneNote (Business)', doc: 'onenote', search: 'Create page in a section',
        fields: [{ id: 'nb', label: 'Notebook Key', req: true, kind: 'user', v: '{{notebook}}' }, { id: 'sec', label: 'Notebook section', req: true, kind: 'user', v: '{{section}}' },
          { id: 'body', label: 'Page Content', req: true, kind: 'auto', v: "outputs('Page_HTML')", expr: true }],
        gotcha: 'The page lands at the bottom of the section. Drag it under the month page and press Ctrl+Alt+] to make it a subpage.' }],
      no: [] },
  ];
  numberNodes(nodes);

  const deps = [['in:file', 'f:rows.file', 'workbook'], ['n:ms', 'f:ev.cond', 'window'], ['n:me', 'f:ev.cond', ''], ['n:rows', 'f:ev.from', 'all events'],
    ['n:ev', 'f:tbl.from', 'this month'], ['n:ttl', 'f:html.in', 'title'], ['n:tbl', 'f:html.in', 'table'], ['n:pg', 'f:ex.from', 'pages there now'], ['n:html', 'f:crt.body', 'the page']];

  const chapters = ['Get ready', 'Create the flow', 'Pick the month', 'Read the workbook', 'Build the page', 'Put it in OneNote', 'Test & keep current'];
  const s = []; const add = o => s.push(o);
  const ALL = ['trg', 'ms', 'me', 'ttl', 'rows', 'ev', 'tbl', 'html', 'pg', 'ex', 'c', 'crt'];
  const upTo = id => ALL.slice(0, ALL.indexOf(id) + 1);

  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['{{colStart}}', '{{colEnd}}', '{{colTitle}}', '{{colLoc}}', '{{colOIC}}', '{{colUniform}}', '{{colAud}}', '{{colStatus}}'],
    spTypes: ['Date + time', 'Date + time', 'Text', 'Text', 'Text', 'Text', 'Text', 'Text (Cancelled = left off)'], target: '.sp-cols', title: 'Check the workbook headers',
    text: 'This reads the same Excel table as Training Calendar Sync. No new list to build.',
    do: ['Open [[v:{{file}}]] → click in the table → **Table Design → Table Name** = [[v:{{table}}]]', 'Header names must match the Inputs tab exactly (spaces and capitals count)', 'Start/End cells must be real dates (right-aligned), not text'],
    why: 'One source of truth: fix the workbook and both the meetings and next month’s page follow.' });
  add({ ch: 0, screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Open the training plan notebook once',
    do: ['Open [[v:{{notebook}}]] in OneNote for the web → click section [[v:{{section}}]]'],
    why: 'The notebook dropdown in Power Automate only lists recently opened notebooks.', alt: 'Permission error mentioning UserRemoteAPIs? Paste it into Error Help.' });

  add({ ch: 1, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)', do: ['Go to [[v:https://make.powerautomate.appsplatform.us]] → **+ Create**'], doc: 'usgov' });
  add({ ch: 1, screen: 'pa-home', home: 'tiles', target: '[data-tile="scheduled"]', title: 'Pick “Scheduled cloud flow”', do: ['Click **Scheduled cloud flow**'] });
  add({ ch: 1, screen: 'dlg', repeat: '1 · Month', target: '[data-dlg="form"]', title: 'Name it, run monthly', do: ['Flow name: [[v:Monthly Training Plan Page]]', 'Starting: [[v:{{firstRun}}]] (the 20th by default)', 'Repeat every [[v:1]] [[v:Month]] → **Create**'] });

  add({ ch: 2, screen: 'designer', show: upTo('me'), sel: 'ms', panel: 'params', target: '[data-node="ms"]', title: 'Work out the plan month',
    do: [`**Compose** → rename [[v:Month start]] → fx [[v:${msX}]]`, `**Compose** → rename [[v:Month end]] → fx [[v:${meX}]]`],
    why: 'Uses your time zone so an 0600 event on the 1st is not pushed into the wrong month.', doc: 'expr' });
  add({ ch: 2, screen: 'designer', show: upTo('ttl'), sel: 'ttl', panel: 'params', target: '[data-field="ttl.in"]', title: 'Page title',
    do: [`**Compose** → rename [[v:Page title]] → fx [[v:${ttlX}]]`], check: 'Gives “Training plan – January 2027”.' });

  add({ ch: 3, screen: 'designer', show: upTo('rows'), sel: 'rows', panel: 'params', target: '[data-field="rows.ord"]', title: 'Read the workbook in date order',
    do: ['**List rows present in a table** → rename [[v:List training events]] → pick [[v:{{file}}]] and [[v:{{table}}]]', '**Show all** → Order By [[v:{{colStart}} asc]] · DateTime Format [[v:ISO 8601]]', '… → **Settings** → Pagination **On**, threshold [[v:5000]]'], doc: 'excel' });
  add({ ch: 3, screen: 'designer', show: upTo('ev'), sel: 'ev', panel: 'params', target: '[data-field="ev.cond"]', title: 'Keep only this month',
    do: ['**Filter array** → rename [[v:Month events]] → From [[v:' + "outputs('List_training_events')?['body/value']" + ']]', `Edit in advanced mode: [[v:${evC}]]`] });

  add({ ch: 4, screen: 'designer', show: upTo('tbl'), sel: 'tbl', panel: 'params', target: '[data-node="tbl"]', title: 'Make the table',
    do: ['**Create HTML table** → rename [[v:Plan table]] → From [[v:' + "body('Month_events')" + ']]', 'Columns: **Custom**. Add each header and value from the Preview tab, in order'],
    alt: 'Want it to look like your current page? OneNote page → **Match my existing page** sets these columns for you.' });
  add({ ch: 4, screen: 'designer', show: upTo('html'), sel: 'html', panel: 'params', target: '[data-field="html.in"]', title: 'Assemble the page',
    do: ['**Compose** → rename [[v:Page HTML]]', `Paste into Inputs: [[v:${html}]]`], alt: 'An @{…} part stayed plain text? Re-add it with the fx box.' });

  add({ ch: 5, screen: 'designer', show: upTo('pg'), sel: 'pg', panel: 'params', target: '[data-field="pg.nb"]', title: 'Look at the section first',
    do: ['**Get pages for a specific section** → rename [[v:Get section pages]]', 'Pick notebook [[v:{{notebook}}]] and section [[v:{{section}}]] from the dropdowns'], doc: 'onenote' });
  add({ ch: 5, screen: 'designer', show: upTo('ex'), sel: 'ex', panel: 'params', target: '[data-field="ex.cond"]', title: 'Skip if it exists',
    do: ['**Filter array** → rename [[v:Already made?]] → From [[v:' + "outputs('Get_section_pages')?['body/value']" + ']]', "Advanced mode: [[v:@equals(item()?['title'], outputs('Page_title'))]]"] });
  add({ ch: 5, screen: 'designer', show: ['all'], sel: 'crt', panel: 'params', target: '[data-node="crt"]', title: 'Create the page',
    do: ['**Condition** → rename [[v:Page missing?]] → [[v:' + "length(body('Already_made'))" + ']] is equal to [[v:0]]', 'True: **Create page in a section** → same notebook and section', "Page Content: [[v:outputs('Page_HTML')]]"] });

  add({ ch: 6, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'Test it now',
    do: ['**Save → Flow checker → Test → Manually → Run flow**', 'Open the section: **Training plan – <month>** is at the bottom'], alt: 'Errors? Paste them into **Error Help**.' });
  add({ ch: 6, screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Make it a subpage',
    do: ['Drag it under that month’s page → **Ctrl+Alt+]**'], why: 'The connector cannot indent pages. Two seconds a month.' });
  add({ ch: 6, screen: 'run', target: '.runs tr.ok', title: 'When the plan changes',
    do: ['Change the **workbook**, never the page. Calendar Sync updates everyone’s meetings on its next run', 'Want a fresh page? Delete the OneNote page → open this flow → **Run**. It rebuilds from the workbook', 'Leave the flow **On**: the next plan appears on the 20th'],
    check: 'Workbook → meetings + OneNote plan, no retyping. 🎉' });

  return { id: 'trainplan', name: 'Monthly Training Plan Page', icon: '📅', flowName: 'Monthly Training Plan Page',
    summary: 'Each month, turn the master training workbook into a dated OneNote training-plan page (next month by default), cancelled events left off. Same workbook that feeds Training Calendar Sync.',
    inputs, nodes, deps, chapters, steps: s };
}

/* ------------------------------------------------------------------ */
/* Living line & block chart: Positions list kept current from roster   */
/* ------------------------------------------------------------------ */
export const LB_VIEW_JSON = JSON.stringify({
  $schema: 'https://developer.microsoft.com/json-schemas/sp/v2/row-formatting.schema.json',
  hideSelection: true, hideColumnHeader: true,
  rowFormatter: {
    elmType: 'div', style: { 'padding-left': "=([$Level] * 28) + 'px'", 'padding-top': '3px', 'padding-bottom': '3px' },
    children: [{
      elmType: 'div',
      style: { display: 'flex', 'align-items': 'center', border: '1px solid #8a8886', 'border-radius': '4px', padding: '6px 10px', width: '380px', 'background-color': '#ffffff',
        'border-left': "=if([$Status] == 'Filled', '6px solid #107c10', if([$Status] == 'Vacant' || indexOf([$Status], 'Departed') == 0, '6px solid #d13438', '6px solid #ffaa44'))" },
      children: [
        { elmType: 'div', style: { width: '180px' }, children: [
          { elmType: 'div', txtContent: '[$Title]', style: { 'font-weight': '600' } },
          { elmType: 'div', txtContent: "=[$PosID] + ' · ' + [$AuthGrade]", style: { 'font-size': '11px', color: '#605e5c' } }] },
        { elmType: 'div', style: { 'padding-left': '12px' }, children: [
          { elmType: 'div', txtContent: "=if([$Occupant] == '', 'VACANT', [$Occupant])", style: { 'font-weight': "=if([$Occupant] == '', '700', '400')", color: "=if([$Occupant] == '', '#d13438', '#201f1e')" } },
          { elmType: 'div', txtContent: '[$Status]', style: { 'font-size': '11px', color: '#605e5c' } }] },
      ] }],
  },
}, null, 2);

function lineBlockRecipe() {
  const P = "items('For_each_position')";
  const F = "first(body('Find_occupant'))";
  const grades = '{"PVT":"E1","PV1":"E1","PV2":"E2","PFC":"E3","SPC":"E4","CPL":"E4","SGT":"E5","SSG":"E6","SFC":"E7","MSG":"E8","1SG":"E8","SGM":"E9","CSM":"E9","WO1":"W1","CW2":"W2","CW3":"W3","CW4":"W4","CW5":"W5","2LT":"O1","1LT":"O2","CPT":"O3","MAJ":"O4","LTC":"O5","COL":"O6"}';
  const occ = `if(empty(body('Find_occupant')), '', concat(${F}?['Rank'], ' ', ${F}?['LastName'], ', ', ${F}?['FirstName']))`;
  const status = `if(empty(${P}?['DODID']), 'Vacant', if(empty(body('Find_occupant')), 'Departed – reassign', if(equals(outputs('Grade_map')?[toUpper(trim(coalesce(${F}?['Rank'], '')))], toUpper(trim(coalesce(${P}?['AuthGrade'], '')))), 'Filled', concat('Filled – ', coalesce(outputs('Grade_map')?[toUpper(trim(coalesce(${F}?['Rank'], '')))], '?'), ' in ', ${P}?['AuthGrade'], ' slot'))))`;
  const changed = `or(not(equals(coalesce(${P}?['Occupant'], ''), outputs('Occupant'))), not(equals(coalesce(${P}?['Status'], ''), outputs('Status'))))`;
  const findC = `@and(not(empty(${P}?['DODID'])), equals(trim(string(item()?['DODID'])), trim(string(${P}?['DODID']))))`;
  const unslotC = "@and(not(empty(item()?['DODID'])), not(contains(body('Assigned_IDs'), trim(string(item()?['DODID'])))))";
  const SITE = { id: 'site', label: 'Site Address', req: true, kind: 'user', v: '{{site}}' };
  const POS = { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{posList}}' };

  const inputs = [
    { id: 'site', label: 'SharePoint / Teams site URL', req: true, ph: 'https://<tenant>.sharepoint-mil.us/sites/YourTeam' },
    { id: 'rosterList', label: 'Roster list name', def: 'Master Roster' },
    { id: 'posList', label: 'Positions list name', def: 'Positions', help: 'One row per MTOE/TDA slot. You build it once from the document.' },
    { id: 'staleDays', label: 'Days off every roster before someone counts as gone', def: '3', help: 'Same number as Group Sync and the Personnel Page.' },
    { id: 'hour', label: 'Refresh every morning at (hour, 0–23)', def: '6', help: 'After Roster Merge.' },
    { id: 'me', label: 'Your email (Monday “unslotted Soldiers” report)', req: true, ph: 'first.m.last.mil@army.mil' },
  ];

  const nodes = [
    { id: 'trg', title: 'Recurrence', ic: 'rec', g: '⏱', conn: 'Schedule', doc: 'schedule', search: 'Recurrence',
      fields: [{ id: 'int', label: 'Interval', req: true, kind: 'auto', v: '1' }, { id: 'freq', label: 'Frequency', req: true, kind: 'auto', v: 'Day' }, { id: 'hours', label: 'At these hours', kind: 'user', v: '{{hour}}' }] },
    { id: 'ros', title: 'Get active roster', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', doc: 'getItems', search: 'Get items',
      fields: [SITE, { id: 'list', label: 'List Name', req: true, kind: 'user', v: '{{rosterList}}' },
        { id: 'filter', label: 'Filter Query', kind: 'auto', v: "LastSeen ge '@{addDays(utcNow(), -{{staleDays}})}'", why: 'Only people still on a roster.' },
        { id: 'top', label: 'Top Count', kind: 'auto', v: '5000' }] },
    { id: 'pos', title: 'Get positions', rename: true, ic: 'sp', g: 'S', conn: 'SharePoint', doc: 'getItems', search: 'Get items',
      fields: [SITE, POS, { id: 'top', label: 'Top Count', kind: 'auto', v: '5000' }] },
    { id: 'gm', title: 'Grade map', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Compose',
      fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: grades, why: 'Turns rank into pay grade so SGT in an E6 slot gets flagged.' }] },
    { id: 'loop', title: 'For each position', rename: true, type: 'loop', ic: 'ctl', g: '↻', conn: 'Control', doc: 'applyEach', search: 'For each',
      fields: [{ id: 'from', label: 'Select an output from previous steps', req: true, kind: 'auto', v: "outputs('Get_positions')?['body/value']", expr: true }],
      children: [
        { id: 'find', title: 'Find occupant', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
          fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_active_roster')?['body/value']", expr: true },
            { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: findC, expr: true, why: 'The Soldier whose DoD ID is assigned to this slot.' }] },
        { id: 'occ', title: 'Occupant', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
          fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: occ, expr: true, why: '“SSG Doe, John” or blank.' }] },
        { id: 'st', title: 'Status', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
          fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: status, expr: true, why: 'Filled · Filled – E5 in E6 slot · Vacant · Departed – reassign.' }] },
        { id: 'c', title: 'Changed?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition',
          fields: [{ id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: changed, expr: true, why: 'Only write when something changed. Keeps version history clean.' },
            { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is equal to' }, { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: 'true', expr: true }],
          yes: [{ id: 'upd', title: 'Update item', ic: 'sp', g: 'S', conn: 'SharePoint', doc: 'sharepoint', search: 'Update item',
            fields: [SITE, POS,
              { id: 'id', label: 'Id', req: true, kind: 'auto', v: `${P}?['ID']`, expr: true },
              { id: 'title', label: 'Title', req: true, kind: 'auto', v: `${P}?['Title']`, expr: true, why: 'Required field: send it back unchanged.' },
              { id: 'occ', label: 'Occupant', kind: 'auto', v: "outputs('Occupant')", expr: true },
              { id: 'st', label: 'Status', kind: 'auto', v: "outputs('Status')", expr: true }] }],
          no: [] },
      ] },
    { id: 'ids', title: 'Assigned IDs', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Select',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_positions')?['body/value']", expr: true },
        { id: 'map', label: 'Map (switch to text mode)', req: true, kind: 'auto', v: "trim(string(item()?['DODID']))", expr: true }] },
    { id: 'uns', title: 'Unslotted', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
      fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "outputs('Get_active_roster')?['body/value']", expr: true },
        { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: unslotC, expr: true, why: 'On the roster but in no slot: gains to place, or overstrength.' }] },
    { id: 'mon', title: 'Monday?', rename: true, type: 'cond', ic: 'ctl', g: '◇', conn: 'Control', doc: 'condition', search: 'Condition',
      fields: [{ id: 'left', label: 'Choose a value', req: true, kind: 'auto', v: "and(equals(dayOfWeek(utcNow()), 1), greater(length(body('Unslotted')), 0))", expr: true, why: 'One email a week, only when someone needs a slot.' },
        { id: 'op', label: 'Operator', req: true, kind: 'auto', v: 'is equal to' }, { id: 'right', label: 'Choose a value', req: true, kind: 'auto', v: 'true', expr: true }],
      yes: [
        { id: 'tbl', title: 'Unslotted table', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Create HTML table',
          fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "body('Unslotted')", expr: true },
            { id: 'cols', label: 'Columns: Custom', kind: 'auto', v: "Rank = item()?['Rank'] · Name = concat(item()?['LastName'], ', ', item()?['FirstName']) · Section = item()?['Section']" }] },
        { id: 'mail', title: 'Send an email (V2)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', doc: 'outlook', search: 'Send an email (V2)',
          fields: [{ id: 'to', label: 'To', req: true, kind: 'user', v: '{{me}}' },
            { id: 'subj', label: 'Subject', req: true, kind: 'auto', v: "Line & block: @{length(body('Unslotted'))} Soldiers need a slot" },
            { id: 'body', label: 'Body', kind: 'auto', v: "Put their DoD ID on a Positions row:<br>@{body('Unslotted_table')}" }] },
      ], no: [] },
  ];
  numberNodes(nodes);

  const deps = [['in:posList', 'f:pos.list', 'skeleton'], ['in:rosterList', 'f:ros.list', 'people'], ['n:pos', 'f:loop.from', 'each slot'],
    ['n:ros', 'f:find.from', ''], ['n:find', 'f:occ.in', 'who sits here'], ['n:gm', 'f:st.in', 'grade check'], ['n:st', 'f:c.left', ''], ['n:pos', 'f:ids.from', ''], ['n:ids', 'f:uns.cond', 'already placed']];

  const chapters = ['Build the skeleton', 'Create the flow', 'Read roster & slots', 'Fill each slot', 'Catch unslotted Soldiers', 'The living chart', 'Test & share'];
  const s = []; const add = o => s.push(o);
  const ALL = ['trg', 'ros', 'pos', 'gm', 'loop', 'find', 'occ', 'st', 'c', 'upd', 'ids', 'uns', 'mon', 'tbl', 'mail'];
  const upTo = id => ALL.slice(0, ALL.indexOf(id) + 1);

  add({ ch: 0, screen: 'sp', sp: 'cols', spCols: ['Title', 'PosID', 'Level', 'AuthGrade', 'Sort', 'DODID', 'Occupant', 'Status'],
    spTypes: ['Position title, e.g. Platoon Sergeant', 'Para-Line, e.g. 101-03 (text)', 'Number: 0 = CDR, 1 = next tier…', 'Text, e.g. E7', 'Number: chart order', 'Text: who is slotted (S1 fills)', 'Text (flow fills)', 'Text (flow fills)'], target: '.sp-cols', title: 'Create the “{{posList}}” list',
    text: 'This is the skeleton from your MTOE/TDA: one row per slot, whether or not someone fills it.',
    do: ['**+ New → List → Blank list** → [[v:{{posList}}]]', 'Text columns: [[v:PosID]] [[v:AuthGrade]] [[v:DODID]] [[v:Occupant]] [[v:Status]]', 'Number columns: [[v:Level]] [[v:Sort]]'],
    why: 'Slots are permanent; people move. Keeping them apart is what makes the chart “living”.' });
  add({ ch: 0, screen: 'sp', sp: 'grid', target: '[data-sp="grid"]', title: 'Load your slots',
    do: ['Fastest: this site’s **Line & Block** page → **3 · Build the Positions list from your MTOE / TDA** → attach the MTOE Excel → check the Levels → **Copy rows for SharePoint**', 'Open [[v:{{posList}}]] → **Edit in grid view** → click the first Title cell → paste', 'By hand instead: Title, PosID, Level, AuthGrade, with Sort = 10, 20, 30… in chart order'],
    why: 'Level + Sort is all the chart needs: each box hangs under the nearest box above it with a smaller Level.',
    check: 'Every slot is a row. Leave DODID blank for vacant slots.' });

  add({ ch: 1, screen: 'pa-home', target: '[data-home="create"]', title: 'Open Power Automate (DoD)', do: ['Go to [[v:https://make.powerautomate.appsplatform.us]] → **+ Create**'], doc: 'usgov' });
  add({ ch: 1, screen: 'pa-home', home: 'tiles', target: '[data-tile="scheduled"]', title: 'Pick “Scheduled cloud flow”', do: ['Click **Scheduled cloud flow**'] });
  add({ ch: 1, screen: 'dlg', target: '[data-dlg="form"]', title: 'Name it, run daily', do: ['Flow name: [[v:Line and Block Refresh]]', 'Repeat every [[v:1]] [[v:Day]] → **Create**', 'Recurrence → At these hours: [[v:{{hour}}]]'] });

  add({ ch: 2, screen: 'designer', show: upTo('ros'), sel: 'ros', panel: 'params', target: '[data-field="ros.filter"]', title: 'Read the active roster',
    do: ['**Get items** → rename [[v:Get active roster]] → list [[v:{{rosterList}}]]', "Filter Query: [[v:LastSeen ge '@{addDays(utcNow(), -{{staleDays}})}']]", 'Top Count [[v:5000]]'] });
  add({ ch: 2, screen: 'designer', show: upTo('gm'), sel: 'gm', panel: 'params', target: '[data-field="gm.in"]', title: 'Read the slots + grade map',
    do: ['**Get items** → rename [[v:Get positions]] → list [[v:{{posList}}]] · Top Count [[v:5000]]', `**Compose** → rename [[v:Grade map]] → paste: [[v:${grades}]]`] });

  add({ ch: 3, screen: 'designer', show: upTo('find'), sel: 'find', panel: 'params', target: '[data-field="find.cond"]', title: 'Loop the slots, find the occupant',
    do: ['**For each** → rename [[v:For each position]] → [[v:' + "outputs('Get_positions')?['body/value']" + ']]', 'Inside: **Filter array** → rename [[v:Find occupant]] → From [[v:' + "outputs('Get_active_roster')?['body/value']" + ']]', `Advanced mode: [[v:${findC}]]`] });
  add({ ch: 3, screen: 'designer', show: upTo('st'), sel: 'st', panel: 'params', target: '[data-field="st.in"]', title: 'Name and status',
    do: [`**Compose** → rename [[v:Occupant]] → fx [[v:${occ}]]`, `**Compose** → rename [[v:Status]] → fx [[v:${status}]]`] });
  add({ ch: 3, screen: 'designer', show: upTo('upd'), sel: 'upd', panel: 'params', target: '[data-node="upd"]', title: 'Write only what changed',
    do: [`**Condition** → rename [[v:Changed?]] → fx [[v:${changed}]] is equal to [[v:true]]`, 'True: **Update item** → list [[v:{{posList}}]] → Id [[v:' + `${P}?['ID']` + ']] · Title [[v:' + `${P}?['Title']` + ']]', "Occupant [[v:outputs('Occupant')]] · Status [[v:outputs('Status')]]"] });

  add({ ch: 4, screen: 'designer', show: ['all'], sel: 'uns', panel: 'params', target: '[data-field="uns.cond"]', title: 'Who has no slot?',
    do: ['**Outside** the loop: **Select** → rename [[v:Assigned IDs]] → From [[v:' + "outputs('Get_positions')?['body/value']" + ']] → text mode [[v:' + "trim(string(item()?['DODID']))" + ']]', '**Filter array** → rename [[v:Unslotted]] → From the active roster', `Advanced mode: [[v:${unslotC}]]`, '**Condition** [[v:Monday?]] → True: **Create HTML table** + **Send an email (V2)** to [[v:{{me}}]] (Preview tab has the fields)'],
    why: 'New arrivals show up here until S1 types their DoD ID on a slot.' });

  add({ ch: 5, screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Turn the list into a line & block',
    text: 'SharePoint can draw each row as a colored box, indented by Level. It updates the moment the flow writes.',
    do: ['In [[v:{{posList}}]]: view menu → **Create new view → List** → name [[v:Line and Block]]', '**Edit current view**: sort by **Sort** (or PosID if you skipped it), show 100+ items', 'View menu → **Format current view → Advanced mode** → paste the JSON from this site’s **Line & Block** page → **Save**'],
    why: 'Green = filled · amber = grade mismatch · red = vacant or departed.' });
  add({ ch: 5, screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Pin it in Teams',
    do: ['Team channel → **+** → **Lists** → [[v:{{posList}}]] → choose the **Line and Block** view'], check: 'Leaders see the live chart in Teams.' });

  add({ ch: 6, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'Test it',
    do: ['**Save → Flow checker → Test → Run flow**', 'Open the Line and Block view: names and colors appear'], alt: 'Errors? Paste them into **Error Help**.' });
  add({ ch: 6, screen: 'run', target: '.runs tr.ok', title: 'Brief it',
    do: ['For slides: on the government computer, **Export → CSV** from the list', 'Open this site’s **Line & Block** page → load the CSV → **Print / Save as PDF**, or screenshot into PowerPoint', 'Moves = change DODID on the slot. The chart follows the next morning'],
    check: 'A chart that keeps itself current. 🎉' });

  return { id: 'lineblock', name: 'Living Line & Block', icon: '🧩', flowName: 'Line and Block Refresh',
    summary: 'A Positions list (your MTOE/TDA slots) kept filled from the Master Roster every morning, drawn as a color-coded line & block in SharePoint and Teams, printable for briefings.',
    inputs, nodes, deps, chapters, steps: s, lists2: { listInput: 'posList', label: 'Create this list:', cols: ['Title', 'PosID', 'Level (number)', 'AuthGrade', 'Sort (number)', 'DODID', 'Occupant', 'Status'] } };
}

/* ------------------------------------------------------------------ */

/* ------------------------------------------------------------------ */
/* Failure alerts: wrap every recipe in Try / Catch scopes              */
/* (Microsoft's documented pattern: Scope + Run after + result())       */
/* ------------------------------------------------------------------ */
const FLOW = "workflow()?['tags']?['flowDisplayName']";
const FIRST_FAIL = "first(body('Failed_steps'))";
const ERR_MSG = `coalesce(${FIRST_FAIL}?['error']?['message'], ${FIRST_FAIL}?['outputs']?['body']?['error']?['message'], 'Open the run to see the details.')`;
// Outlook's Create/Update event "Time zone" only accepts its dropdown labels, not the
// Windows IDs that Recurrence and convertFromUtc() use (DoD import error, Dec 2026).
export const TZ_LABEL = {
  'Eastern Standard Time': '(UTC-05:00) Eastern Time (US & Canada)', 'Central Standard Time': '(UTC-06:00) Central Time (US & Canada)',
  'Mountain Standard Time': '(UTC-07:00) Mountain Time (US & Canada)', 'US Mountain Standard Time': '(UTC-07:00) Arizona',
  'Pacific Standard Time': '(UTC-08:00) Pacific Time (US & Canada)', 'Alaskan Standard Time': '(UTC-09:00) Alaska',
  'Hawaiian Standard Time': '(UTC-10:00) Hawaii', 'W. Europe Standard Time': '(UTC+01:00) Amsterdam, Berlin, Bern, Rome, Stockholm, Vienna',
  'Korea Standard Time': '(UTC+09:00) Seoul', 'Tokyo Standard Time': '(UTC+09:00) Osaka, Sapporo, Tokyo',
};

export const ALERT = {
  failC: "@or(equals(item()?['status'], 'Failed'), equals(item()?['status'], 'TimedOut'))",
  runLink: "concat('https://make.powerautomate.appsplatform.us/environments/', workflow()?['tags']?['environmentName'], '/flows/', workflow()?['tags']?['logicAppName'], '/runs/', workflow()?['run']?['name'])",
  subj: `Flow failed: @{${FLOW}}`,
  body: `<p><b>@{${FLOW}}</b> failed at @{formatDateTime(utcNow(), 'dd MMM yyyy HHmm')} UTC.</p>`
    + `<p><b>Step that failed:</b> @{replace(coalesce(${FIRST_FAIL}?['name'], 'unknown'), '_', ' ')}<br><b>Error:</b> @{${ERR_MSG}}</p>`
    + `<p><a href="@{outputs('Run_link')}">Open this run</a> to see exactly which action went red.</p>`,
  termMsg: `@{${ERR_MSG}}`,
};

function withAlerts(r) {
  const [trg, ...rest] = r.nodes;
  const tryN = { id: 'try', title: 'Try', rename: true, type: 'scope', ic: 'ctl', g: '▤', conn: 'Control', doc: 'scopes', search: 'Scope', fields: [], children: rest };
  const catchN = { id: 'catch', title: 'Catch', rename: true, type: 'scope', ic: 'ctl', g: '▤', conn: 'Control', doc: 'errors', search: 'Scope', fields: [],
    settings: [{ id: 'ra', label: 'Run after → Try', kind: 'auto', v: 'has failed + has timed out (untick is successful)', why: 'Catch only runs when something inside Try breaks.' }],
    children: [
      { id: 'fail', title: 'Failed steps', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'dataOps', search: 'Filter array',
        fields: [{ id: 'from', label: 'From', req: true, kind: 'auto', v: "result('Try')", expr: true, why: 'Lists every top-level step inside Try with its status and error.' },
          { id: 'cond', label: 'Condition (Edit in advanced mode)', req: true, kind: 'auto', v: ALERT.failC, expr: true, why: 'Keeps only the step(s) that failed or timed out.' }] },
      { id: 'rlink', title: 'Run link', rename: true, ic: 'dop', g: '{}', conn: 'Data Operation', doc: 'expr', search: 'Compose',
        fields: [{ id: 'in', label: 'Inputs', req: true, kind: 'auto', v: ALERT.runLink, expr: true, why: 'A link straight to this run in the DoD Power Automate portal.' }] },
      { id: 'amail', title: 'Send an email (V2)', ic: 'ol', g: 'O', conn: 'Office 365 Outlook', doc: 'outlook', search: 'Send an email (V2)',
        fields: [{ id: 'to', label: 'To', req: true, kind: 'user', v: '{{me}}' },
          { id: 'subj', label: 'Subject', req: true, kind: 'auto', v: ALERT.subj },
          { id: 'body', label: 'Body (code view </>)', kind: 'auto', v: ALERT.body, why: 'Says which step broke, the error, and links to the run.' },
          { id: 'imp', label: 'Importance', kind: 'auto', v: 'High' }] },
      { id: 'term', title: 'Terminate', ic: 'ctl', g: '■', conn: 'Control', doc: 'errors', search: 'Terminate',
        fields: [{ id: 'st', label: 'Status', req: true, kind: 'auto', v: 'Failed', why: 'Without this the run shows green, because Catch “succeeded”.' },
          { id: 'code', label: 'Code', kind: 'auto', v: 'TryFailed' }, { id: 'msg', label: 'Message', kind: 'auto', v: ALERT.termMsg }] },
    ] };
  const nodes = [trg, tryN, catchN];
  numberNodes(nodes);

  const inputs = r.inputs.some(i => i.id === 'me')
    ? r.inputs.map(i => i.id === 'me' ? { ...i, label: i.label.replace(/\)$/, ' + failure alerts)') } : i)
    : [...r.inputs, { id: 'me', label: 'Your email (failure alerts)', req: true, ph: 'first.m.last.mil@army.mil', help: 'If any step fails, the flow emails you which one and why.' }];

  const steps = r.steps.map(s => ({ ...s }));
  const tryStep = { ch: steps[steps.findIndex(s => s.screen === 'designer')].ch, screen: 'designer', show: ['trg', 'try'], sel: 'try', panel: 'params', target: '[data-node="try"]',
    title: 'Add the “Try” box first',
    do: ['Under the trigger: **+** → search [[v:Scope]] → **Scope** → rename [[v:Try]]', 'Build **every** step that follows **inside** Try (use the **+** inside the box)'],
    why: 'If anything inside Try fails, the Catch box you add near the end emails you which step broke. No more silent failures.', doc: 'scopes' };
  steps.splice(steps.findIndex(s => s.screen === 'designer'), 0, tryStep);

  let tc = r.chapters.findIndex(c => /^Test/.test(c)); if (tc < 0) tc = r.chapters.length - 1;
  const chapters = [...r.chapters.slice(0, tc), 'Failure alerts', ...r.chapters.slice(tc)];
  steps.forEach(s => { if (s.ch >= tc) s.ch++; });
  const show = ['all'];
  const catchSteps = [
    { ch: tc, screen: 'designer', show, sel: 'catch', panel: 'settings', target: '[data-node="catch"]', title: 'Add the “Catch” box',
      do: ['Collapse **Try**. Click the **+** **below** it (outside the box) → **Scope** → rename [[v:Catch]]', 'Catch → **Settings** → **Run after** → Try: tick **has failed** and **has timed out**, untick **is successful**'],
      why: 'Catch is skipped on a good day and only runs when something breaks.', doc: 'errors' },
    { ch: tc, screen: 'designer', show, sel: 'fail', panel: 'params', target: '[data-field="fail.cond"]', title: 'Find the step that failed',
      do: ['Inside Catch: **Filter array** → rename [[v:Failed steps]] → From fx [[v:' + "result('Try')" + ']]', `Edit in advanced mode: [[v:${ALERT.failC}]]`, `**Compose** → rename [[v:Run link]] → fx [[v:${ALERT.runLink}]]`],
      why: 'result() reports each top-level step in Try. A failure inside a loop shows as the loop’s name; the run link takes you to the exact red action.' },
    { ch: tc, screen: 'designer', show, sel: 'amail', panel: 'params', target: '[data-node="amail"]', title: 'Email yourself, then mark the run failed',
      do: ['**Send an email (V2)** → To [[v:{{me}}]] · Importance [[v:High]]', `Subject: [[v:${ALERT.subj}]]`, 'Body: code view **</>** → paste [[v:' + ALERT.body + ']]', `**Terminate** → Status [[v:Failed]] · Code [[v:TryFailed]] · Message [[v:${ALERT.termMsg}]]`],
      check: 'Test it once: type a wrong list name in one step, run the flow, and you get the alert email. Then fix the name.',
      alt: 'Want a record too? Add a SharePoint **Create item** into a [[v:Flow Errors]] list (Title = flow name, Step, Error, RunLink) before Terminate.', doc: 'errors' },
  ];
  steps.splice(steps.findIndex(s => s.ch > tc), 0, ...catchSteps);
  return { ...r, inputs, nodes, chapters, steps, deps: [...(r.deps || []), ['n:try', 'f:fail.from', 'result()']] };
}

export const RECIPES = [
  mergeRecipe({
    id: 'roster', name: 'Roster Merge', icon: '🪖',
    summary: 'Combine rosters from many SharePoint / Teams folders into one Master Roster list, matched on DoD ID (or name when a file has no DoD ID).',
    srcListDef: 'Roster Sources',
    masterDef: { name: 'Master Roster', cols: ['Title', 'DODID', 'NameKey', 'LastName', 'FirstName', 'Rank', 'Section', 'Email', 'IPPSAID', 'GCSSID', 'SourceName', 'MatchMethod', 'FirstSeen', 'LastSeen', 'PrevRank', 'RankChanged'] },
    keys: [
      { id: 'DODID', label: 'DoD ID (EDIPI)', ph: 'DODID', help: 'Leave blank if this file has no DoD ID.' },
      { id: 'LastName', label: 'Last name', req: true, ph: 'Last Name', help: 'Only one “LAST, FIRST MI” column? Add two helper columns in Excel: =TRIM(TEXTBEFORE(A2,",")) and =TRIM(TEXTAFTER(A2,","))' },
      { id: 'FirstName', label: 'First name', req: true, ph: 'First Name' },
      { id: 'Rank', label: 'Rank', ph: 'RANK' },
      { id: 'Section', label: 'Section / platoon', ph: 'Section' },
      { id: 'Email', label: 'Email (army.mil)', ph: 'Email', help: 'Needed for the Outlook Group Sync recipe. Leave blank if this file has no emails.' },
      { id: 'IPPSAID', label: 'IPPS-A Employee ID', ph: 'Employee ID' },
      { id: 'GCSSID', label: 'GCSS-A number', ph: 'GCSS' },
    ],
    extraSelect: [
      { id: 'sel_namekey', label: 'Map → NameKey', kind: 'auto', v: `toUpper(concat(${clean('LastName')},'|',${clean('FirstName')}))`, expr: true, why: 'LAST|FIRST in capitals: the fallback match when there is no DoD ID.' },
      { id: 'sel_mm', label: 'Map → MatchMethod', kind: 'auto', v: `if(empty(${clean('DODID')}),'Name - review','DODID')`, expr: true, why: 'Flags records matched only by name so you can double-check them.' },
    ],
    idChoice: { id: 'idType', label: 'Which column identifies a Soldier in this file?', type: 'select', def: 'DODID',
      options: [['DODID', 'DoD ID (EDIPI)'], ['IPPSA', 'IPPS-A Employee ID (matched by name)'], ['GCSS', 'GCSS-A number (matched by name)'], ['NAME', 'Name only'], ['SSN', 'SSN / partial SSN 🔒']],
      help: 'Anything other than DoD ID is matched by NameKey and flagged “Name – review”.',
      warn: { SSN: '🔒 SSN is never mapped or copied. This file will be matched by name and flagged for review. Leave its SSN column out of every mapping.' } },
    updExtra: [
      { id: 'prev', label: 'PrevRank', kind: 'auto', v: "if(and(not(empty(items('For_each_record')?['Rank'])), not(empty(first(outputs('Get_master_match')?['body/value'])?['Rank'])), not(equals(toUpper(first(outputs('Get_master_match')?['body/value'])?['Rank']), toUpper(items('For_each_record')?['Rank'])))), first(outputs('Get_master_match')?['body/value'])?['Rank'], first(outputs('Get_master_match')?['body/value'])?['PrevRank'])", expr: true, why: 'Keeps the old rank when it changes.' },
      { id: 'rchg', label: 'RankChanged', kind: 'auto', v: "if(and(not(empty(items('For_each_record')?['Rank'])), not(empty(first(outputs('Get_master_match')?['body/value'])?['Rank'])), not(equals(toUpper(first(outputs('Get_master_match')?['body/value'])?['Rank']), toUpper(items('For_each_record')?['Rank'])))), utcNow(), first(outputs('Get_master_match')?['body/value'])?['RankChanged'])", expr: true, why: 'Date the new rank first showed up.' },
    ],
    keyLabel: 'DoD ID (or NameKey when the file has no DoD ID)',
    keyExpr: "if(empty(items('For_each_record')?['DODID']), concat('NameKey eq ''', items('For_each_record')?['NameKey'], ''''), concat('DODID eq ''', items('For_each_record')?['DODID'], ''''))",
  }),
  mergeRecipe({
    id: 'tasking', name: 'Tasking Tracker', icon: '📌',
    summary: 'Pull taskings from every section\'s Excel tracker into one SharePoint list. Then drill down by section or by person, with supporting-document links.',
    srcListDef: 'Tasking Sources',
    masterDef: { name: 'Taskings', cols: ['Title', 'TaskKey', 'TaskingNo', 'Section', 'AssignedTo', 'Suspense', 'Status', 'DocLink', 'SourceName', 'FirstSeen', 'LastSeen'] },
    keys: [
      { id: 'TaskName', label: 'Tasking / task name', req: true, ph: 'Task' },
      { id: 'TaskingNo', label: 'Tasking number (if any)', ph: 'Tasking #', help: 'Helps avoid duplicates when two taskings share a name.' },
      { id: 'Section', label: 'Section', ph: 'Section' },
      { id: 'AssignedTo', label: 'Assigned to (email)', ph: 'POC Email', help: 'Emails let SharePoint’s “[Me]” filter show each person their own taskings.' },
      { id: 'Suspense', label: 'Suspense date', req: true, ph: 'Suspense' },
      { id: 'Status', label: 'Status', ph: 'Status' },
      { id: 'DocLink', label: 'Supporting document link', ph: 'Link' },
    ],
    extraSelect: [
      { id: 'sel_taskkey', label: 'Map → TaskKey', kind: 'auto', v: `toUpper(concat(${SRC}?['Title'],'|',coalesce(${clean('TaskingNo')},''),'|',${clean('TaskName')}))`, expr: true, why: 'SOURCE|NUMBER|NAME: a unique ID for each tasking.' },
    ],
    keyLabel: 'TaskKey',
    keyExpr: "concat('TaskKey eq ''', replace(items('For_each_record')?['TaskKey'], '''', ''''''), '''')",
    drill: [
      { screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'View 1: By section',
        text: 'Free drill-down using SharePoint views. No flow needed.',
        do: ['Open [[v:{{masterList}}]] → view menu → **Create new view → List**', 'Name: [[v:By Section]] → **Edit current view**', '**Group By**: Section · **Sort**: Suspense ascending'] },
      { screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'View 2: My taskings',
        do: ['Create a view [[v:My Taskings]]', '**Filter**: AssignedTo **is equal to** [[v:[Me]]]', 'Filter 2: Status **is not equal to** [[v:Complete]]'],
        why: 'Every person sees only their own taskings in the same list. That is the individual drill-down.', check: 'When you open My Taskings, only items assigned to you show.' },
      { screen: 'sp', sp: 'view', target: '[data-sp="view"]', title: 'Pin it in Teams',
        do: ['In your Team channel: **+** (Add a tab) → **Lists** → pick [[v:{{masterList}}]]', 'Optional: format the Suspense column to turn red when overdue'],
        check: 'The section opens Teams and sees the live tracker.' },
    ],
  }),
  suspenseRecipe(),
  groupSyncRecipe(),
  calSyncRecipe(),
  oneNoteMonthlyRecipe(),
  trainingPlanRecipe(),
  lineBlockRecipe(),
].map(withAlerts);

export function getRecipe(id) { return RECIPES.find(r => r.id === id); }
