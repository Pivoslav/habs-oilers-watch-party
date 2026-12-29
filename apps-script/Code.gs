/**
 * Habs vs Oilers watch party: receives RSVPs from the web page and keeps
 * a guest list with a Paid checkbox for every person.
 *
 * 1. Paste into Apps Script and run "setup" once.
 * 2. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 */

const TITLE = 'Habs vs Oilers Watch Party';
const PRICE = 10; // dollars per person

const RSVP_TAB = 'Website RSVPs';   // every submission, as it came in
const LIST_TAB = 'Guests & payments'; // the tab you use
const HEADERS = ['Timestamp', 'First name', 'Last name', 'Are you coming?', 'Who are you bringing?', 'Cheering for', 'Guests cheering for'];
const YES = "Yes, I'll be there";
const NO = "No, I can't make it";

const TEAMS = ['Habs', 'Oilers'];

const LIST_HEADERS = ['Name', 'Status', 'Team', 'Paid', 'Payment note', 'Guest of', 'Sent their own RSVP', 'Check', 'ID'];
const HEADER_ROW = 6;
const FIRST_ROW = HEADER_ROW + 1;
const MAX_GUESTS = 50;

/** Run this once. Running it again is safe. */
function setup() {
  const props = PropertiesService.getScriptProperties();
  const ss = getSheet_() || SpreadsheetApp.create(TITLE);
  props.setProperty('SHEET_ID', ss.getId());

  rsvpTab_(ss);

  // The earlier version of this script made a "Guest list" tab that is now replaced.
  const old = ss.getSheetByName('Guest list');
  if (old && old.getRange('C4').getValue() === 'Filled out the form') ss.deleteSheet(old);

  refreshGuestList();
  console.log('Your guest list: ' + ss.getUrl());
  console.log('Next: Deploy > New deployment > Web app. Execute as Me, access Anyone.');
}

/** Opening the web app address in a browser shows this. */
function doGet() {
  return ContentService.createTextOutput('The RSVP service is running.');
}

/** Receives one RSVP from the web page. */
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    if (data.website) return reply_({ ok: true }); // hidden field that only bots fill in

    const person = fullName_(data.first, data.last);
    if (!person) return reply_({ ok: false, error: 'Enter your first and last name.' });
    if (typeof data.coming !== 'boolean') return reply_({ ok: false, error: "Choose whether you're coming." });

    const guests = data.coming && Array.isArray(data.guests) ? data.guests : [];
    if (guests.length > MAX_GUESTS) return reply_({ ok: false, error: 'That is more than ' + MAX_GUESTS + ' guests. Contact the organizer.' });
    const names = guests.map(g => fullName_(g && g.first, g && g.last));
    if (names.some(n => !n)) return reply_({ ok: false, error: 'Enter a first and last name for every guest.' });

    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const ss = getSheet_();
      rsvpTab_(ss).appendRow([
        new Date(), person.first, person.last,
        data.coming ? YES : NO,
        names.map(n => n.first + ' ' + n.last).join('\n'),
        data.coming ? team_(data.team) : '',
        guests.map(g => team_(g.team) || '-').join('\n') // one line per guest, same order
      ]);
      SpreadsheetApp.flush();
      // The RSVP is saved by now, so a hiccup here must not tell the guest it failed.
      try { updateList_(ss); } catch (err) { console.error(err); }
    } finally {
      lock.releaseLock();
    }
    return reply_({ ok: true });
  } catch (err) {
    console.error(err);
    return reply_({ ok: false, error: "Your RSVP wasn't saved. Try again in a minute." });
  }
}

/** Finds the RSVP tab, creating it or adding newer column headings if needed. */
function rsvpTab_(ss) {
  const tab = ss.getSheetByName(RSVP_TAB) || ss.insertSheet(RSVP_TAB);
  const headings = tab.getRange(1, 1, 1, HEADERS.length);
  if (headings.getValues()[0].join() !== HEADERS.join()) {
    headings.setValues([HEADERS]).setFontWeight('bold');
    tab.setFrozenRows(1);
  }
  return tab;
}

/** Only accepts a team on the list. Anything else means no pick. */
function team_(value) {
  return TEAMS.includes(value) ? value : '';
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Adds a "Watch party" menu, if the script is attached to the sheet. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Watch party')
    .addItem('Refresh guest list', 'refreshGuestList').addToUi();
}

/** Updates the guest list. Only needed after you edit the RSVP tab by hand. */
function refreshGuestList() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSheet_();
    if (!ss) throw new Error('Run setup first.');
    updateList_(ss);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/** The sheet setup made or used, else the one this script is attached to, else null. */
function getSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

/* ---------- Who is coming ---------- */

/** Reads the web page RSVPs, plus any that came in through the earlier Google Form. */
function readAllRsvps_(ss) {
  return ss.getSheets()
    .filter(s => s.getName() === RSVP_TAB || s.getFormUrl())
    .flatMap(readRsvps_)
    .sort((a, b) => a.time - b.time);
}

function readRsvps_(sheet) {
  const [header, ...rows] = sheet.getDataRange().getValues();
  const [, first, last, coming, guests, team, guestTeams] = HEADERS.map(h => header.indexOf(h));
  if ([first, last, coming, guests].some(i => i < 0)) {
    throw new Error('A column heading is missing from the "' + sheet.getName() + '" tab.');
  }
  return rows.map(r => ({
    time: r[0] instanceof Date ? r[0].getTime() : 0,
    first: r[first], last: r[last], coming: r[coming] === YES, guests: r[guests],
    team: team_(r[team]), guestTeams: r[guestTeams] // blank for RSVPs sent before teams were added
  }));
}

/**
 * The rules:
 *  1. Same first + last name = one person. Their newest RSVP counts.
 *  2. If a guest also sends an RSVP, their own answer decides.
 *  3. A guest named by several people is counted once.
 *  4. A person's own team pick beats one made for them by whoever is bringing them.
 */
function buildGuestList(rsvps) {
  const own = new Map();
  rsvps.forEach(r => {
    const name = cleanName_(r.first + ' ' + r.last);
    const key = nameKey_(name);
    if (key) own.set(key, { name: name, coming: r.coming, guests: splitGuests_(r.guests), team: r.team || '', guestTeams: guestTeams_(r) });
  });

  const people = new Map();
  own.forEach((p, key) => {
    people.set(key, { key: key, name: p.name, coming: p.coming, rsvped: true, hosts: [], note: '', team: p.team });
  });

  own.forEach((host, hostKey) => {
    if (!host.coming) return;
    host.guests.forEach(guest => {
      let key = nameKey_(guest);
      if (!key || key === hostKey) return;
      const fullName = key.includes(' ');
      // A lone first name can't be matched safely, so keep it tied to its host.
      if (!fullName) key = hostKey + '|' + key;
      if (!people.has(key)) {
        people.set(key, {
          key: key, name: guest, coming: true, rsvped: false, hosts: [], team: '',
          note: fullName ? '' : 'Last name missing'
        });
      }
      const person = people.get(key);
      if (!person.hosts.includes(host.name)) person.hosts.push(host.name);
      if (!person.team) person.team = host.guestTeams.get(nameKey_(guest)) || '';
    });
  });
  return [...people.values()];
}

/** Matches each guest on an RSVP to the team picked for them. */
function guestTeams_(r) {
  const names = String(r.guests || '').split('\n');
  const picks = String(r.guestTeams || '').split('\n');
  return new Map(names.map((n, i) => [nameKey_(cleanName_(n)), team_(picks[i])]));
}

function splitGuests_(text) {
  return String(text || '')
    .split(/[\n\r,;&+]|\s+and\s+/i)
    .map(cleanName_)
    .filter(n => n && !/^(none|no|no one|nobody|n\/?a|just me|only me|myself|me)$/i.test(n));
}

/** Tidies one submitted name, or returns null if either half is missing. */
function fullName_(first, last) {
  const tidy = t => cleanName_(String(t == null ? '' : t).slice(0, 60).replace(/[,;&+]/g, ' '));
  const name = { first: tidy(first), last: tidy(last) };
  return name.first && name.last ? name : null;
}

/** Tidies spacing, and drops leading bullets, numbering and symbols such as "=". */
function cleanName_(text) {
  return String(text).normalize('NFC')
    .replace(/^[^\p{L}]+/u, '').replace(/\s+/g, ' ').trim();
}

/** Ignores capitals, accents, punctuation and spacing when comparing names. */
function nameKey_(name) {
  return String(name).normalize('NFD').toLowerCase()
    .replace(/\p{M}/gu, '')
    .replace(/['’‘`.]/g, '')
    .replace(/[^\p{L}\p{N}]+/gu, ' ')
    .trim();
}

/* ---------- The guest list tab ---------- */

/**
 * Updates people in place. Rows are never moved or deleted, and the Paid and
 * Payment note columns are never rewritten, so a tick always stays with its person.
 */
function updateList_(ss) {
  const sheet = ss.getSheetByName(LIST_TAB) || createList_(ss);
  addTeamColumn_(sheet);
  const people = new Map(buildGuestList(readAllRsvps_(ss)).map(p => [p.key, p]));

  const count = Math.max(0, sheet.getLastRow() - HEADER_ROW);
  if (count) {
    const left = [];
    const right = [];
    sheet.getRange(FIRST_ROW, 1, count, LIST_HEADERS.length).getValues().forEach(row => {
      const savedKey = String(row[8]);
      const key = savedKey || nameKey_(row[0]);
      const person = key && people.get(key);
      if (person) {
        people.delete(key);
        left.push([person.name, status_(person), person.team || row[2]]);
        right.push(details_(person, row[3] === true));
      } else if (savedKey) {
        left.push([row[0], 'Removed', row[2]]);
        right.push(['', '', row[3] === true ? 'Paid, but no longer on the list' : '', savedKey]);
      } else { // someone you typed in yourself
        left.push([row[0], row[1], row[2]]);
        right.push([row[5], row[6], row[7], '']);
      }
    });
    sheet.getRange(FIRST_ROW, 1, count, 3).setValues(left);
    sheet.getRange(FIRST_ROW, 6, count, 4).setValues(right);
  }

  const added = [...people.values()];
  if (added.length) {
    const start = FIRST_ROW + count;
    const missing = start + added.length - 1 - sheet.getMaxRows();
    if (missing > 0) sheet.insertRowsAfter(sheet.getMaxRows(), missing);
    sheet.getRange(start, 1, added.length, 3).setValues(added.map(p => [p.name, status_(p), p.team]));
    sheet.getRange(start, 4, added.length, 1).insertCheckboxes();
    sheet.getRange(start, 6, added.length, 4).setValues(added.map(p => details_(p, false)));
  }
}

function status_(p) { return p.coming ? 'Coming' : 'Not coming'; }

function details_(p, paid) {
  const note = !p.coming && paid ? 'Paid, but not coming' : p.note;
  return [p.hosts.join(', '), p.rsvped ? 'Yes' : 'No', note, p.key];
}

function createList_(ss) {
  const sheet = ss.insertSheet(LIST_TAB, 0);
  sheet.setFrozenRows(HEADER_ROW);
  sheet.hideColumns(LIST_HEADERS.length);
  formatList_(sheet);
  return sheet;
}

/** Upgrades a list made before teams existed. Ticks and notes move along with their rows. */
function addTeamColumn_(sheet) {
  if (sheet.getRange(HEADER_ROW, 3).getValue() !== 'Paid') return;
  sheet.insertColumnAfter(2);
  formatList_(sheet);
}

function formatList_(sheet) {
  const col = c => '$' + c + '$' + FIRST_ROW + ':$' + c;
  const coming = col('B') + ',"Coming"';
  sheet.getRange('A1:B4').setValues([
    ['People coming', '=COUNTIF(' + coming + ')'],
    ['Paid, of those coming', '=COUNTIFS(' + coming + ',' + col('D') + ',TRUE)'],
    ['Collected', '=COUNTIF(' + col('D') + ',TRUE)*' + PRICE],
    ['Still owed', '=(B1-B2)*' + PRICE]
  ]).setFontSize(12);
  sheet.getRange('B1:B4').setFontWeight('bold').setHorizontalAlignment('left');
  sheet.getRange('B3:B4').setNumberFormat('$#,##0');
  sheet.getRange('E1:F3').setValues([
    ['Habs fans coming', '=COUNTIFS(' + coming + ',' + col('C') + ',"Habs")'],
    ['Oilers fans coming', '=COUNTIFS(' + coming + ',' + col('C') + ',"Oilers")'],
    ['No team picked', '=B1-F1-F2']
  ]).setFontSize(12);
  sheet.getRange('F1:F3').setFontWeight('bold').setHorizontalAlignment('left');

  sheet.getRange(HEADER_ROW, 1, 1, LIST_HEADERS.length).setValues([LIST_HEADERS])
    .setFontWeight('bold').setBackground('#041e42').setFontColor('#ffffff');
  [210, 100, 80, 60, 220, 200, 150, 220].forEach((w, i) => sheet.setColumnWidth(i + 1, w));

  const rule = (formula, range) => SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula.replace(/#/g, FIRST_ROW))
    .setRanges([sheet.getRange(range + FIRST_ROW + ':' + (range === 'A' ? 'H' : range))]);
  sheet.setConditionalFormatRules([
    rule('=OR($B#="Not coming",$B#="Removed")', 'A').setFontColor('#8a94a0').build(),
    rule('=$C#="Habs"', 'C').setBackground('#af1e2d').setFontColor('#ffffff').build(),
    rule('=$C#="Oilers"', 'C').setBackground('#041e42').setFontColor('#ffffff').build(),
    rule('=AND($D#=TRUE,$B#="Coming")', 'A').setBackground('#dff3e4').build()
  ]);
}
