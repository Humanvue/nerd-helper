// "Download workbook template": a blank master training workbook (.xlsx) built in this
// browser tab, with the same table, columns, drop-downs, pop-up checks, red/amber/grey/green
// colour rules and ISO formulas the Training Calendar Sync flow expects.
// Same rules as the workbook the helper builds from your own file. Nothing is uploaded.
import { zip } from './flowpkg.js';

const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const L = (n => { let s = ''; for (n++; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; });

export const TEMPLATE_COLS = ['Event_ID', 'Fiscal_Year', 'Training_Period', 'Subject', 'Location', 'Target_Audience_Attendees', 'Event_Type', 'Outlook_Category',
  'Sync_Include', 'Start_Date', 'Start_Time', 'End_Date', 'End_Time', 'Start_DateTime_ISO', 'End_DateTime_ISO', 'Primary_POC_Facilitator', 'POC_Contact_Info',
  'Description_Details', 'Supporting_Links', 'Order_Reference', 'Outlook_Event_ID', 'Sync_Status', 'Sync_Fingerprint', 'Last_Updated', 'Reminder_Minutes', 'Show_As'];
export const DEFAULT_CATS = ['Training', 'Meeting', 'Suspense', 'Unit Event', 'Schools', 'Other'];
const SHOWAS = ['Busy', 'Free', 'Tentative', 'Out of office', 'Working elsewhere'];
const LAST = 1000, T = 'MasterEventsTable';
const tr = c => `${T}[[#This Row],[${c}]]`;
const ISO = (d, t) => `IF(OR(${tr(d)}="",${tr(t)}=""),"",TEXT(${tr(d)},"yyyy-mm-dd")&"T"&TEXT(${tr(t)},"hh:mm")&":00")`;

// Example rows: made-up data only.
function examples(today = new Date()) {
  const d = n => { const x = new Date(today); x.setDate(x.getDate() + n); return x.toISOString().slice(0, 10); };
  const fy = `TY${String((today.getMonth() >= 9 ? today.getFullYear() + 1 : today.getFullYear()) % 100).padStart(2, '0')}`;
  const mon = today.toLocaleString('en-US', { month: 'short' }).toUpperCase();
  return [
    [`${fy}-${mon}-001`, fy, `${mon} IDT`, 'Staff Sync (EXAMPLE: replace me)', 'Bldg 100, Rm 2', '', 'Battle Rhythm / Staff Sync', 'Meeting', 'No', d(7), '08:00', d(7), '09:00',
      null, null, 'MAJ Example', 'example.poc.mil@army.mil', 'Agenda: section updates.', 'https://example.army.mil', 'FRAGO 00-00', '', '', '', null, 15, 'Busy'],
    [`${fy}-${mon}-002`, fy, `${mon} IDT`, 'Task Suspense: Example Roster Due (EXAMPLE)', 'Email to S1', '', 'Suspense / Staff Due Out', 'Suspense', 'No', d(10), '16:00', d(10), '16:30',
      null, null, 'SFC Example', '', '', '', '', '', '', '', null, 1440, 'Free'],
  ];
}

export function templateFiles({ cats = DEFAULT_CATS, today = new Date() } = {}) {
  cats = cats.map(c => String(c).trim()).filter(Boolean);
  const listF = cats.join(',');
  if (listF.length > 250) throw new Error('Category list is too long for an Excel drop-down (max ~250 characters).');
  const C = TEMPLATE_COLS, n = C.length, lastCol = L(n - 1);
  const col = name => L(C.indexOf(name));
  const XF = { hdr: 1, text: 2, date: 3 };
  const DX = { RED: 0, AMBER: 1, GREYTXT: 2, GREYCELL: 3, GREEN: 4 };
  const rows = examples(today);
  const serial = dt => Math.round((Date.UTC(dt.getFullYear(), dt.getMonth(), dt.getDate()) - Date.UTC(1899, 11, 30)) / 864e5);

  // ---- sheet1 cells ----
  const hdr = `<row r="1">${C.map((h, i) => `<c r="${L(i)}1" s="${XF.hdr}" t="inlineStr"><is><t>${esc(h)}</t></is></c>`).join('')}</row>`;
  const body = rows.map((r, ri) => {
    const R = ri + 2;
    return `<row r="${R}">${r.map((v, i) => {
      const ref = `${L(i)}${R}`, name = C[i];
      if (name === 'Start_DateTime_ISO' || name === 'End_DateTime_ISO') {
        const [dc, tc] = name.startsWith('Start') ? [9, 10] : [11, 12];
        return `<c r="${ref}" t="str"><f>${esc(ISO(C[dc], C[tc]))}</f><v>${r[dc]}T${r[tc]}:00</v></c>`;
      }
      if (name === 'Last_Updated') return `<c r="${ref}" s="${XF.date}"><v>${serial(today)}</v></c>`;
      if (v === '' || v === null) return '';
      if (typeof v === 'number') return `<c r="${ref}"><v>${v}</v></c>`;
      const s = /^(Start|End)_(Date|Time)$/.test(name) ? ` s="${XF.text}"` : '';
      return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    }).join('')}</row>`;
  }).join('');
  const nrows = rows.length + 1;

  // ---- data validation ----
  const DV = [];
  const rng = c => c.length === 1 ? `${c}2:${c}${LAST}` : c;
  const dv = (c, type, title, msg, ptitle, prompt, f1, f2, op) => DV.push(`<dataValidation type="${type}"${op ? ` operator="${op}"` : ''} errorStyle="stop" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="${esc(title)}" error="${esc(msg)}" promptTitle="${esc(ptitle)}" prompt="${esc(prompt)}" sqref="${rng(c)}">${f1 != null ? `<formula1>${esc(f1)}</formula1>` : ''}${f2 != null ? `<formula2>${esc(f2)}</formula2>` : ''}</dataValidation>`);
  const ID_OK = 'AND(LEN(A2)<=40,ISERROR(FIND(" ",A2)))';
  const FY_OK = 'AND(LEN(B2)=4,LEFT(B2,2)="TY",ISNUMBER(--RIGHT(B2,2)))';
  const ATT_OK = 'OR(F2="",F2="Organizer",AND(ISERROR(SEARCH(" ",F2)),ISERROR(SEARCH(",",F2)),RIGHT(F2,1)<>";",LEN(F2)-LEN(SUBSTITUTE(F2,"@",""))=LEN(F2)-LEN(SUBSTITUTE(F2,";",""))+1))';
  const DATE = c => `AND(LEN(${c}2)=10,MID(${c}2,5,1)="-",MID(${c}2,8,1)="-",ISNUMBER(DATEVALUE(${c}2)))`;
  const TIME = c => `AND(LEN(${c}2)=5,MID(${c}2,3,1)=":",VALUE(LEFT(${c}2,2))<24,VALUE(RIGHT(${c}2,2))<60)`;
  const inner = f => f.slice(4, -1);
  const SD_OK = DATE('J'), ST_OK = TIME('K');
  const ED_OK = `AND(${inner(DATE('L'))},DATEVALUE(L2)>=DATEVALUE(J2))`;
  const ET_OK = `AND(${inner(TIME('M'))},DATEVALUE(L2)+TIMEVALUE(M2)>DATEVALUE(J2)+TIMEVALUE(K2))`;
  const LINK_OK = 'OR(S2="",LEFT(S2,4)="http")';
  dv('A', 'custom', 'Event_ID format', 'Event_ID must be unique, with no spaces, up to 40 characters (e.g. TY27-DEC-070). This ID may already be used in another row. Never reuse or renumber an ID: the flow tracks the meeting by it.',
    'Event_ID (required)', 'Any unique ID, no spaces (e.g. TY27-DEC-070). Never changes once synced.', `AND(${inner(ID_OK)},COUNTIF($A$2:$A$${LAST},A2)=1)`);
  dv('B', 'custom', 'Fiscal_Year format', 'Use TY + 2 digits, e.g. TY27.', 'Fiscal_Year (required)', 'TY + 2 digits, e.g. TY27.', FY_OK);
  dv('C', 'textLength', 'Training_Period', 'Enter the training period (1-50 characters), e.g. DEC IDT.', 'Training_Period (required)', 'e.g. DEC IDT', '1', '50', 'between');
  dv('D', 'textLength', 'Subject too long', 'Subject is the meeting title: 1-255 characters.', 'Subject (required)', 'Meeting title shown in Outlook. Max 255 characters.', '1', '255', 'between');
  dv('E', 'textLength', 'Location', 'Location: 1-255 characters.', 'Location (required)', 'Room, building or Teams. Shown in the meeting.', '1', '255', 'between');
  dv('F', 'custom', 'Attendee emails', 'Enter email addresses separated by a semicolon, no spaces or commas: a@army.mil;b@army.mil. Leave blank (or Organizer) for the calendar only.',
    'Attendees (optional)', 'Emails separated by ; (no spaces). Group emails OK. Blank = calendar only, no invites.', ATT_OK);
  dv('G', 'textLength', 'Event_Type', 'Event_Type: 1-100 characters.', 'Event_Type (required)', 'e.g. Battle Rhythm / Staff Sync. Start with Suspense for due-outs.', '1', '100', 'between');
  dv('H', 'list', 'Outlook_Category', 'Pick a category from the dropdown list.', 'Outlook_Category (required)', 'Pick from the list.', `"${listF}"`);
  dv('I', 'list', 'Sync_Include', 'Pick Yes or No.', 'Sync_Include (required)', 'Yes = on the calendar. No = keep off (cancels it if it was already sent).', '"Yes,No"');
  dv('J', 'custom', 'Start_Date format', 'Type the date as yyyy-mm-dd, e.g. 2026-12-12.', 'Start_Date (required)', 'yyyy-mm-dd, e.g. 2026-12-12', SD_OK);
  dv('K', 'custom', 'Start_Time format', 'Type 24-hour time as HH:mm, e.g. 08:00 or 13:30.', 'Start_Time (required)', '24-hour HH:mm, e.g. 08:00', ST_OK);
  dv('L', 'custom', 'End_Date', 'Type the date as yyyy-mm-dd, on or after Start_Date. Enter Start_Date first.', 'End_Date (required)', 'yyyy-mm-dd, same day or after Start_Date', ED_OK);
  dv('M', 'custom', 'End_Time', 'Type 24-hour time as HH:mm, after the start. Enter Start_Date, Start_Time and End_Date first.', 'End_Time (required)', '24-hour HH:mm, after the start', ET_OK);
  dv(`N2:O${LAST}`, 'custom', 'Calculated column', 'This column is calculated from the Date and Time columns. Change those instead.', 'Calculated', 'Filled automatically from Date + Time. Do not type here.', '_xlfn.ISFORMULA(N2)');
  dv('P', 'textLength', 'Primary POC', 'Primary POC / facilitator: 1-255 characters.', 'Primary POC (required)', 'Rank Name of the OIC / facilitator.', '1', '255', 'between');
  dv('Q', 'textLength', 'POC contact', 'Max 255 characters.', 'POC contact (optional)', 'Email / phone for the POC. Shown in the meeting body.', '0', '255', 'between');
  dv('R', 'textLength', 'Description', 'Max 8000 characters.', 'Description (optional)', 'Details shown in the meeting body.', '0', '8000', 'between');
  dv('S', 'custom', 'Supporting link', 'Links must start with http:// or https://', 'Links (optional)', 'Full link starting with https://', LINK_OK);
  dv('T', 'textLength', 'Order reference', 'Max 255 characters.', 'Order ref (optional)', 'OPORD / FRAGORD / tasker number.', '0', '255', 'between');
  dv(`U2:W${LAST}`, 'custom', 'Filled by the flow', 'The flow fills this column. Leave it alone. To force a fresh meeting, clear the Outlook_Event_ID cell (Delete key).', 'Flow-owned column', 'Written by the flow. Do not type here.', 'FALSE');
  dv('X', 'date', 'Last_Updated', 'Enter a date on or after 2025-01-01, e.g. 2026-12-04 (Ctrl+; enters today).', 'Last_Updated', 'Date of your last edit. Ctrl+; = today.', '45658', null, 'greaterThanOrEqual');
  dv('Y', 'whole', 'Reminder_Minutes', 'Whole minutes from 0 to 20160 (14 days). 15 = 15 min, 60 = 1 hr, 1440 = 1 day. 0 = no reminder. Blank = 15.',
    'Reminder (optional)', 'Minutes before start. 15, 60, 1440 (1 day), 10080 (1 week). 0 = none. Blank = 15.', '0', '20160', 'between');
  dv('Z', 'list', 'Show_As', 'Pick from the list: Busy, Free, Tentative, Out of office or Working elsewhere.', 'Show_As (optional)', 'How the time shows on calendars. Suspenses = Free. Blank = Busy.', `"${SHOWAS.join(',')}"`);

  // ---- conditional formatting ----
  const USED = 'COUNTA($A2:$M2,$P2:$T2)>0';
  const CF = []; let pr = 1;
  const cf = (sq, f, dx) => CF.push(`<conditionalFormatting sqref="${sq}"><cfRule type="expression" dxfId="${dx}" priority="${++pr}"><formula>${esc(f)}</formula></cfRule></conditionalFormatting>`);
  const R = c => `${c}2:${c}${LAST}`;
  const bad = (c, ok) => `AND(${c}2<>"",NOT(IFERROR(${ok},FALSE)))`;
  cf(`A2:E${LAST} G2:M${LAST} P2:P${LAST}`, `AND(A2="",${USED})`, DX.RED);
  cf(R('A'), bad('A', ID_OK), DX.RED);
  cf(R('B'), bad('B', FY_OK), DX.RED);
  cf(R('D'), 'LEN(D2)>255', DX.RED);
  cf(R('F'), bad('F', ATT_OK), DX.RED);
  cf(R('H'), `AND(H2<>"",NOT(OR(${cats.map(c => `H2="${c.replace(/"/g, '""')}"`).join(',')})))`, DX.RED);
  cf(R('I'), 'AND(I2<>"",I2<>"Yes",I2<>"No")', DX.RED);
  cf(R('J'), bad('J', SD_OK), DX.RED);
  cf(R('K'), bad('K', ST_OK), DX.RED);
  cf(R('L'), bad('L', ED_OK), DX.RED);
  cf(R('M'), bad('M', ET_OK), DX.RED);
  cf(`N2:O${LAST}`, `AND(${USED},OR($N2="",$O2="",$O2<=$N2))`, DX.RED);
  cf(`N2:O${LAST}`, 'AND($N2<>"",$O2>$N2,LEFT($N2,10)<>LEFT($O2,10))', DX.AMBER);
  cf(R('S'), bad('S', LINK_OK), DX.RED);
  cf(R('V'), 'OR(LEFT(V2,5)="Error",LEFT(V2,10)="Not synced")', DX.RED);
  cf(R('V'), 'OR(LEFT(V2,7)="Created",LEFT(V2,7)="Updated")', DX.GREEN);
  cf(`U2:W${LAST}`, USED, DX.GREYCELL);
  cf(R('Y'), 'AND(Y2<>"",NOT(IFERROR(AND(ISNUMBER(Y2),Y2>=0,Y2<=20160,Y2=INT(Y2)),FALSE)))', DX.RED);
  cf(R('Z'), `AND(Z2<>"",NOT(OR(${SHOWAS.map(c => `Z2="${c}"`).join(',')})))`, DX.RED);
  cf(`A2:${lastCol}${LAST}`, '$I2="No"', DX.GREYTXT);

  const W = { Event_ID: 15, Subject: 50, Location: 28, Target_Audience_Attendees: 40, Event_Type: 30, Outlook_Category: 18, Start_DateTime_ISO: 21, End_DateTime_ISO: 21,
    Primary_POC_Facilitator: 26, POC_Contact_Info: 28, Description_Details: 50, Supporting_Links: 30, Order_Reference: 18, Outlook_Event_ID: 22, Sync_Status: 34, Sync_Fingerprint: 18, Last_Updated: 14 };
  const cols = C.map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${W[h] || Math.max(12, h.length + 3)}" customWidth="1"${/^(Start|End)_(Date|Time)$/.test(h) ? ` style="${XF.text}"` : h === 'Last_Updated' ? ` style="${XF.date}"` : ''}/>`).join('');
  const sheet1 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
    + `<dimension ref="A1:${lastCol}${nrows}"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>`
    + `<selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="B2" sqref="B2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>`
    + `<cols>${cols}</cols><sheetData>${hdr}${body}</sheetData>${CF.join('')}<dataValidations count="${DV.length}">${DV.join('')}</dataValidations>`
    + `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`;

  const table = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="${T}" displayName="${T}" ref="A1:${lastCol}${nrows}" totalsRowShown="0">`
    + `<autoFilter ref="A1:${lastCol}${nrows}"/><tableColumns count="${n}">`
    + C.map((h, i) => h === 'Start_DateTime_ISO' || h === 'End_DateTime_ISO'
      ? `<tableColumn id="${i + 1}" name="${h}"><calculatedColumnFormula>${esc(h.startsWith('Start') ? ISO('Start_Date', 'Start_Time') : ISO('End_Date', 'End_Time'))}</calculatedColumnFormula></tableColumn>`
      : `<tableColumn id="${i + 1}" name="${h}"/>`).join('')
    + `</tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;

  const dxf = (bg, fg) => `<dxf>${fg ? `<font><color rgb="FF${fg}"/></font>` : ''}${bg ? `<fill><patternFill patternType="solid"><fgColor rgb="FF${bg}"/><bgColor rgb="FF${bg}"/></patternFill></fill>` : ''}</dxf>`;
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/></numFmts>`
    + `<fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>`
    + `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>`
    + `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
    + `<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>`
    + `<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>`
    + `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>`
    + `<dxfs count="5">${dxf('FFC7CE', '9C0006')}${dxf('FFEB9C', '9C5700')}${dxf(null, '808080')}${dxf('EDEDED', '595959')}${dxf('C6EFCE', '006100')}</dxfs>`
    + `<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`;

  const HOW = [
    ['HOW TO USE THIS WORKBOOK', 1],
    ['The Training Calendar Sync flow reads MasterEventsTable on a schedule and keeps one Outlook calendar in step with it. Built by Kurt\'s super cool nerd helper.', 0],
    ['The two example rows are made up and set to No. Replace them with your events (or delete them before the flow\'s first run).', 0],
    ['', 0], ['ADD AN EVENT', 1],
    ['1. Click the first empty row under the table and start typing: the table grows and the ISO columns fill themselves.', 0],
    ['2. Event_ID = next unused number (TY27-DEC-001, -002 ...). Never reuse or renumber an ID.', 0],
    ['3. Dates yyyy-mm-dd (2026-12-12). Times 24-hour HH:mm (08:00). These columns are formatted as Text so Excel keeps what you type.', 0],
    ['4. Sync_Include = Yes to put it on the calendar.', 0],
    ['5. Reminder_Minutes / Show_As (far right): blank = 15-minute reminder, Busy. For suspenses use Free and 1440 (1 day) so they do not block anyone\'s calendar.', 0],
    ['6. Attendees: emails separated by ; with no spaces (a@army.mil;b@army.mil). Group emails work. Blank or Organizer = calendar only, nobody invited.', 0],
    ['', 0], ['CHANGE OR CANCEL', 1],
    ['Change any detail in the row: the flow updates the meeting on its next run (attendees get an update).', 0],
    ['Cancel: set Sync_Include = No. Do NOT delete the row: a deleted row cannot cancel its meeting.', 0],
    ['', 0], ['COLOURS', 1],
    ['Red = required cell missing or wrong format. Fix before the next run.', 0],
    ['Amber = check it (e.g. event runs past midnight / multi-day).', 0],
    ['Grey text = Sync_Include is No. Grey cells = filled by the flow (Outlook_Event_ID, Sync_Status, Sync_Fingerprint): do not type there.', 0],
    ['Green Sync_Status = created/updated OK. Red Sync_Status = the flow could not sync that row; read the message.', 0],
    ['', 0], ['PASTING', 1], ['Pop-up checks only run when you type. Pasted cells skip them, so look for red after pasting.', 0],
    ['', 0], ['NEVER', 1],
    ['Rename the table, the sheet or any header. Insert columns in the middle (add new ones at the far right). Type in the grey flow columns. Put SSNs or DoD IDs anywhere.', 0],
    ['', 0], ['SAVE IT', 1], ['Save to a SharePoint / Teams document library, then apply your organisation\'s sensitivity label (e.g. CUI) if the events need it.', 0],
  ];
  const sheet2 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>`
    + `<cols><col min="1" max="1" width="150" customWidth="1"/></cols><sheetData>${HOW.map(([t, b], i) => `<row r="${i + 1}">${t ? `<c r="A${i + 1}" t="inlineStr"${b ? ' s="1"' : ''}><is><t xml:space="preserve">${esc(t)}</t></is></c>` : ''}</row>`).join('')}</sheetData></worksheet>`;

  return {
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`
      + `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
      + `<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
      + `<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`
      + `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews>`
      + `<sheets><sheet name="MasterEvents" sheetId="1" r:id="rId1"/><sheet name="How to use" sheetId="2" r:id="rId2"/></sheets><calcPr calcId="191028" fullCalcOnLoad="1"/></workbook>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>`
      + `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': sheet1,
    'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>`,
    'xl/tables/table1.xml': table,
    'xl/styles.xml': styles,
    'xl/worksheets/sheet2.xml': sheet2,
  };
}

export function templateBlob(opts) {
  return new Blob([zip(templateFiles(opts))], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
