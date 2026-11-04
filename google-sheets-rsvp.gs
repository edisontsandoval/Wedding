/**
 * Mary Lisa & Edison: RSVP collector
 *
 * Saves every RSVP from the wedding website into this Google Sheet.
 *   - Anyone with the website link can reply. Guests type their name however
 *     they normally write it, in any language. Nothing is checked or blocked.
 *   - "RSVPs" tab: one row per reply, with everyone coming (children marked
 *     "(child)") and Headcount, Adults and Children columns for totals.
 *     If someone replies again with the same name, their row is updated
 *     instead of added twice.
 *   - "Guest List" tab (optional): your own list. If a reply's name matches a
 *     name in column A, the "On guest list" column shows it, so you can see who
 *     still hasn't replied. Replies from names not on the list are still saved.
 *
 * After pasting a new version of this script, use Deploy > Manage deployments,
 * edit the existing deployment and pick "New version" so the URL stays the same.
 */

const GUEST_TAB = 'Guest List';
const RSVP_TAB = 'RSVPs';
const GUEST_HEADERS = ['Guest name'];
const RSVP_HEADERS = ['Received', 'Name', 'On guest list', 'Email', 'Attending',
  'Coming with them', 'Dietary needs', 'Song request', 'Note to us', 'Sent from',
  'Headcount', 'Adults', 'Children'];
const MAX_PARTY = 9; // a partner plus up to 8 children

/** Adds the "Wedding RSVPs" menu when the sheet opens. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Wedding RSVPs')
    .addItem('Set up tabs', 'setup')
    .addToUi();
}

/** Run once from the Apps Script editor to create both tabs. Safe to run again. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  makeTab_(ss, GUEST_TAB, GUEST_HEADERS);
  rsvpSheet_();
}

/** Creates the tab if needed and fills in any missing header cells. */
function makeTab_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  const have = sh.getLastRow() === 0 ? [] : sh.getRange(1, 1, 1, headers.length).getValues()[0];
  headers.forEach(function (h, i) {
    if (!have[i]) sh.getRange(1, i + 1).setValue(h).setFontWeight('bold');
  });
  sh.setFrozenRows(1);
  return sh;
}

function rsvpSheet_() {
  const sh = makeTab_(SpreadsheetApp.getActive(), RSVP_TAB, RSVP_HEADERS);
  // Older versions of this sheet used different names for columns C and F
  const renames = { 3: ['Invitation'], 6: ['Plus-one name'] };
  Object.keys(renames).forEach(function (col) {
    const cell = sh.getRange(1, Number(col));
    if (renames[col].indexOf(cell.getValue()) >= 0) cell.setValue(RSVP_HEADERS[col - 1]);
  });
  return sh;
}

/** Lower-case, tidy punctuation, collapse spaces. Works for any alphabet. */
function norm_(s) {
  return String(s || '').toLowerCase().normalize('NFKC')
    .replace(/[^\p{L}\p{N}\s'-]/gu, '')
    .replace(/\s+/g, ' ').trim();
}

/** Trim, cap the length, and stop text from being read as a formula. */
function clean_(s, max) {
  let v = String(s || '').slice(0, max).trim();
  if (/^[=+\-@]/.test(v)) v = "'" + v;
  return v;
}

/** The name as written on the Guest List, if this reply matches one. */
function onList_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(GUEST_TAB);
  if (!sh || sh.getLastRow() < 2) return '';
  const key = norm_(name);
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (const r of rows) if (r[0] && norm_(r[0]) === key) return String(r[0]).trim();
  return '';
}

/** The family list as stored in the sheet: "Anna Lee; Max Lee (child)". */
function partyText_(party) {
  return party.map(function (p) { return p.name + (p.child ? ' (child)' : ''); }).join('; ');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true });
}

/** POST a reply from the website. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.website) return json_({ ok: true }); // hidden field that only bots fill in
    if (!/^(yes|no)$/.test(d.attending)) return json_({ ok: false, error: 'missing' });
    const name = clean_(d.name, 120);
    if (!name) return json_({ ok: false, error: 'missing' });

    const yes = d.attending === 'yes';
    let party = yes && Array.isArray(d.party) ? d.party : [];
    party = party.map(function (p) {
      return { name: clean_(p && p.name, 120).replace(/;/g, ','), child: !!(p && p.child) };
    }).filter(function (p) { return p.name; }).slice(0, MAX_PARTY);
    const kids = party.filter(function (p) { return p.child; }).length;

    const row = [
      new Date(),
      name,
      onList_(name),
      clean_(d.email, 200),
      yes ? 'Yes' : 'No',
      partyText_(party),
      yes ? clean_(d.dietary, 1000) : '',
      yes ? clean_(d.song, 200) : '',
      clean_(d.message, 1000),
      'Website',
      yes ? 1 + party.length : 0,
      yes ? 1 + party.length - kids : 0,
      kids
    ];

    // Same name as an earlier reply: replace that row instead of adding another
    const sh = rsvpSheet_();
    const last = sh.getLastRow();
    const key = norm_(name);
    if (last > 1) {
      const names = sh.getRange(2, 2, last - 1, 1).getValues();
      for (let i = 0; i < names.length; i++) {
        if (norm_(names[i][0]) === key) {
          sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
          return json_({ ok: true, updated: true });
        }
      }
    }
    sh.appendRow(row);
    return json_({ ok: true, updated: false });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}
