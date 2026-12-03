// Recipes: pre-built flows with wizard inputs, a designer preview, and a guided build.
// Template syntax in values: {{inputId}}. Unfilled required inputs show RED.
// Mini-markup in step text: **bold**, [[v:value]] (value chip + copy), [[t:term]] (glossary), [[d:docId]] (doc link)

// Build the JSON column map for one source from the wizard's map_* inputs
export function columnMap(src, keys) {
  const m = {};
  keys.forEach(k => { const h = (src['map_' + k.id] || '').trim(); if (h) m[k.id] = h; });
  return JSON.stringify(m);
}

// Expression helpers (built once so every recipe uses identical names)
const SRC = "items('For_each_source')";
const col = key => `item()?[coalesce(json(${SRC}?['ColumnMap'])?['${key}'],'_none_')]`;
const clean = key => `trim(string(${col(key)}))`;

/* ------------------------------------------------------------------ */
/* Generic "merge many Excel files into one SharePoint list" recipe     */
/* ------------------------------------------------------------------ */
function mergeRecipe(cfg) {
  const { id, name, icon, summary, srcListDef, masterDef, keys, keyExpr, keyLabel, extraSelect = [], idChoice, drill } = cfg;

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
      ], gotcha: 'Get items returns only 100 rows unless you set Top Count. Fine here: you will have a handful of sources.' },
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
    do: ['Site Address: [[v:{{site}}]] (pick it, or “Enter custom value”)', 'List Name: [[v:{{srcList}}]]'],
    check: 'Both fields filled, no red warnings.' });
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

  // Chapter 5: test
  add({ ch: 5, screen: 'designer', show: ['all'], target: '[data-cmd="checker"]', title: 'Save and run Flow checker',
    do: ['Click **Save**', 'Click **Flow checker**: fix anything listed under Errors'], alt: 'Errors you do not understand? Copy the text into this site\'s **Error Help** tab.' });
  add({ ch: 5, screen: 'designer', show: ['all'], target: '[data-cmd="test"]', title: 'Test it',
    do: ['Click **Test → Manually → Test → Run flow**', 'Wait for the green checkmarks'] });
  add({ ch: 5, screen: 'run', target: '.runs tr.ok', title: 'Check your first green run',
    do: [`Open [[v:{{masterList}}]]: you should see records from every source`, 'Back in the flow, click **Turn on** if it is off'],
    check: 'Records from every file are in one list. 🎉', why: 'From now on it rebuilds every morning by itself.' });

  if (drill) drill.forEach(d => add({ ch: 6, ...d }));

  return { id, name, icon, summary, inputs, srcFields, keys, nodes, deps, chapters, steps: s, masterDef, srcListDef, outputs: cfg.outputs };
}

/* ------------------------------------------------------------------ */
export const RECIPES = [
  mergeRecipe({
    id: 'roster', name: 'Roster Merge', icon: '🪖',
    summary: 'Combine rosters from many SharePoint / Teams folders into one Master Roster list, matched on DoD ID (or name when a file has no DoD ID).',
    srcListDef: 'Roster Sources',
    masterDef: { name: 'Master Roster', cols: ['Title', 'DODID', 'NameKey', 'LastName', 'FirstName', 'Rank', 'Section', 'IPPSAID', 'GCSSID', 'SourceName', 'MatchMethod', 'FirstSeen', 'LastSeen'] },
    keys: [
      { id: 'DODID', label: 'DoD ID (EDIPI)', ph: 'DODID', help: 'Leave blank if this file has no DoD ID.' },
      { id: 'LastName', label: 'Last name', req: true, ph: 'Last Name', help: 'Only one “LAST, FIRST MI” column? Add two helper columns in Excel: =TRIM(TEXTBEFORE(A2,",")) and =TRIM(TEXTAFTER(A2,","))' },
      { id: 'FirstName', label: 'First name', req: true, ph: 'First Name' },
      { id: 'Rank', label: 'Rank', ph: 'RANK' },
      { id: 'Section', label: 'Section / platoon', ph: 'Section' },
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
];

export function getRecipe(id) { return RECIPES.find(r => r.id === id); }
