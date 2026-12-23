// Saves Plywood Studio applications to the Google Sheet this script is attached to.
// Setup: in the Sheet, open Extensions > Apps Script, paste this file, then
// Deploy > New deployment > Web app, Execute as "Me", Who has access "Anyone".
// Put the web app URL in ENDPOINT at the top of apply.js.

// Tab name -> { column header: form field name }. Columns are found by header,
// so they can be reordered and new ones added, but these headers must keep their names.
const TABS = {
  'Applications': {
    'First name': 'first_name',
    'Last name': 'last_name',
    'Email': 'email',
    'Phone': 'phone',
    'ZIP code': 'zip',
    'Venture name': 'venture',
    'Website or social link': 'website',
    'What it does, and for whom': 'what',
    'Where the venture is today': 'stage',
    'Revenue, last 12 months': 'revenue',
    'Team size': 'team',
    'Impact': 'impact',
    'Goal for the next 6 months': 'goal',
    'Tier of interest': 'tier',
    'Can make Tuesdays': 'tuesdays',
    'Challenge of monthly cost': 'cost',
    'What they could bring': 'offer',
    'How they heard': 'heard',
    'Referred by': 'referrer',
    'Heard elsewhere': 'heard_other'
  },
  'Demographics': {
    'Gender': 'gender',
    'Gender, self-described': 'gender_self',
    'Race or ethnicity': 'race',
    'Race or ethnicity, self-described': 'race_self',
    'Age range': 'age',
    'Veteran': 'veteran',
    'First business': 'first_business'
  }
};

// Revenue, team size, tier, Tuesdays, cost and what they could bring are not on the form right now.
// Their columns stay in the Sheet, blank, and fill in again if the questions return to apply.html.
const REQUIRED = ['application_id', 'first_name', 'last_name', 'email', 'phone', 'zip', 'venture', 'what', 'stage',
  'impact', 'goal', 'heard'];

function doPost(e) {
  const answers = (e && e.parameters) || {};
  const get = name => (answers[name] || []).join(', ').trim().slice(0, 5000);

  if (get('company_fax')) return reply({ ok: true }); // Hidden field that only bots fill in.
  const missing = REQUIRED.filter(name => !get(name));
  if (missing.length) return reply({ ok: false, error: 'Missing: ' + missing.join(', ') });

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const id = get('application_id');
    const now = new Date();
    const book = SpreadsheetApp.getActiveSpreadsheet();
    Object.keys(TABS).forEach(tab => save(book.getSheetByName(tab), TABS[tab], id, now, get));
    SpreadsheetApp.flush();
    return reply({ ok: true });
  } catch (error) {
    console.error(error);
    return reply({ ok: false, error: 'Could not save' });
  } finally {
    lock.releaseLock();
  }
}

function save(sheet, fields, id, now, get) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);
  const absent = ['Application ID', 'Submitted'].concat(Object.keys(fields)).filter(h => !headers.includes(h));
  if (absent.length) throw new Error(sheet.getName() + ' is missing columns: ' + absent.join(', '));

  // The same application sent twice (a retry after a dropped connection) is saved once.
  const last = sheet.getLastRow();
  if (last > 1) {
    const ids = sheet.getRange(2, headers.indexOf('Application ID') + 1, last - 1, 1).getValues();
    if (ids.some(row => String(row[0]) === id)) return;
  }

  // The leading apostrophe keeps every answer as plain text, so nothing can run as a formula.
  const text = value => value ? "'" + value : '';
  const row = headers.map(h =>
    h === 'Application ID' ? text(id) : h === 'Submitted' ? now : fields[h] ? text(get(fields[h])) : '');
  if (last === sheet.getMaxRows()) sheet.insertRowsAfter(last, 100);
  sheet.getRange(last + 1, 1, 1, row.length).setValues([row]);
}

// Opening the web app URL in a browser shows this.
function doGet() {
  return ContentService.createTextOutput('The Plywood Studio application form is connected.');
}

function reply(result) {
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}
