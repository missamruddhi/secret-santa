/**
 * Secret Santa - Google Apps Script backend.
 *
 * The "Employee Details" tab is the source of truth. Add or remove a name in the
 * Names column and the web app follows; codes and status fill in by themselves.
 * Who drew whom shows in the Giftee column; the hidden "Draws" tab is the master record,
 * so typing over a giftee does not change a draw.
 * The budget, exchange date and round details come from the "Settings" tab.
 * An earlier round is kept in a hidden tab, so nobody draws the same giftee twice.
 */
const CONFIG = {
  SPREADSHEET_ID: 'PASTE_YOUR_GOOGLE_SHEET_ID',
  PEOPLE_SHEET: 'Employee Details',
  DRAWS_SHEET: 'Draws',
  SETTINGS_SHEET: 'Settings',
  PREVIOUS_SHEET: 'Draws - Previous Round',
  REMOTE_SHEET: 'Remote Team',
  TITLE: 'Secret Santa',
  MAX_WRONG_CODES: 5,
  LOCKOUT_SECONDS: 600
};

const HEADERS = { name: 'Names', code: 'Access Code', status: 'Status', drawnAt: 'Drawn At', giftee: 'Giftee' };

/* ---------- Run these from the editor ---------- */

/** Run once: creates the codes, the status columns and the hidden Draws tab. */
function setup() {
  const data = withLock_(sync_);
  console.log('Ready. ' + data.people.length + ' participants have access codes.');
}

/**
 * Run once to begin the final round. Saves the first round in a hidden tab, then
 * clears the draws of everyone except the people listed under "Keep giftee" in Settings.
 */
function startFinalRound() {
  const kept = withLock_(function () {
    const book = getBook_();
    if (book.getSheetByName(CONFIG.PREVIOUS_SHEET)) {
      fail_('The final round has already started. Nothing was changed.');
    }
    const rows = keptRows_(sync_(), true);
    getDrawsSheet_(book).copyTo(book).setName(CONFIG.PREVIOUS_SHEET).hideSheet();
    SpreadsheetApp.flush();
    replaceDraws_(rows);
    return rows.length;
  });
  console.log('Final round started. Giftees kept: ' + kept + '. Everyone else can draw again.');
}

/** Clears this round so it can be drawn again. "Keep giftee" people keep theirs; codes stay the same. */
function resetAllDraws() {
  withLock_(function () {
    replaceDraws_(keptRows_(sync_(), false));
  });
  console.log('Draws cleared, except the people listed under "Keep giftee".');
}

/** Draw rows of the "Keep giftee" people. In strict mode a missing person or draw stops everything. */
function keptRows_(data, strict) {
  const rows = [];
  readSettings_().keep.forEach(function (key) {
    const person = data.people.filter(function (p) { return p.key === key; })[0];
    const giftee = person && gifteeName_(data, person);
    if (giftee) rows.push([data.pairs[key].at, person.name, giftee]);
    else if (strict) fail_('"' + key + '" is listed under Keep giftee but has no draw. Check the spelling in Settings.');
  });
  return rows;
}

function replaceDraws_(rows) {
  const sheet = getDrawsSheet_(getBook_());
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).clearContent();
  if (rows.length) sheet.getRange(2, 1, rows.length, 3).setValues(rows);
  SpreadsheetApp.flush();
  sync_();
}

/* ---------- Web app ---------- */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(CONFIG.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Requests from the public site. Only the functions listed here can be called. */
function doPost(e) {
  const api = {
    getLobby: getLobby, signIn: signIn, drawGiftee: drawGiftee,
    remoteLobby: remoteLobby, remoteSignIn: remoteSignIn, remoteDraw: remoteDraw
  };
  let result = { ok: false, message: 'That request was not understood. Refresh the page and try again.' };
  try {
    const request = JSON.parse(e.postData.contents);
    if (api.hasOwnProperty(request.fn)) result = api[request.fn].apply(null, request.args || []);
  } catch (err) {
    console.error(err);
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

/** Names and progress for the first screen. Never returns codes or pairs. */
function getLobby() {
  return respond_(function () {
    const data = withLock_(sync_);
    const settings = readSettings_();
    return {
      budget: settings.budget,
      exchangeDate: settings.exchangeDate,
      exchangeText: settings.exchangeText,
      round: settings.round,
      previousRound: settings.previousRound,
      names: data.people.map(function (p) { return p.name; }),
      drawn: Object.keys(data.pairs).length
    };
  });
}

/** Checks the code. Returns the giftee only if this person has already drawn. */
function signIn(name, code) {
  return respond_(function () {
    const data = withLock_(sync_);
    const me = authenticate_(data, name, code);
    return {
      name: me.name,
      giftee: gifteeName_(data, me),
      kept: readSettings_().keep.indexOf(me.key) >= 0,
      wheel: data.people
        .filter(function (p) { return p.key !== me.key; })
        .map(function (p) { return p.name; })
    };
  });
}

/** The one draw. Calling it again returns the same giftee, never a new one. */
function drawGiftee(name, code, agreed) {
  return respond_(function () {
    return withLock_(function () {
      const data = sync_();
      const me = authenticate_(data, name, code);

      const existing = gifteeName_(data, me);
      if (existing) return { giftee: existing, alreadyDrawn: true };

      if (agreed !== true) fail_('Agree to the rules before you draw.');
      const giftee = pickGiftee_(data.people, data.pairs, me.key, readPrevious_());
      if (!giftee) {
        fail_('No valid name is left for you. Ask the organiser to add another participant or reset the draw.');
      }

      getDrawsSheet_(getBook_()).appendRow([new Date(), me.name, giftee.name]);
      SpreadsheetApp.flush();
      sync_();
      return { giftee: giftee.name, alreadyDrawn: false };
    });
  });
}

/* ---------- Remote team ----------
 * A separate group with its own link and its own tab. The organiser fills in the
 * Giftee column, and the app only reveals it. Nothing here touches the main draw.
 * To let someone reveal again, clear their "Drawn At" cell.
 */

function remoteLobby() {
  return respond_(function () {
    const people = withLock_(syncRemote_).people;
    return {
      names: people.map(function (p) { return p.name; }),
      drawn: people.filter(function (p) { return p.drawnAt && p.giftee; }).length
    };
  });
}

function remoteSignIn(name, code) {
  return respond_(function () {
    const data = withLock_(syncRemote_);
    const me = authenticate_(data, name, code);
    return {
      name: me.name,
      giftee: me.drawnAt && me.giftee ? me.giftee : null,
      wheel: data.people
        .filter(function (p) { return p.key !== me.key; })
        .map(function (p) { return p.name; })
    };
  });
}

function remoteDraw(name, code, agreed) {
  return respond_(function () {
    return withLock_(function () {
      const data = syncRemote_();
      const me = authenticate_(data, name, code);
      if (!me.giftee) fail_('Your giftee is not set up correctly yet. Please tell the organiser.');
      if (me.drawnAt) return { giftee: me.giftee, alreadyDrawn: true };
      if (agreed !== true) fail_('Agree to the rules before you draw.');
      data.sheet.getRange(me.row + 2, 4).setNumberFormat('dd-mmm-yyyy hh:mm').setValue(new Date());
      SpreadsheetApp.flush();
      syncRemote_();
      return { giftee: me.giftee, alreadyDrawn: false };
    });
  });
}

/** Columns: Names, Access Code, Status, Drawn At, Giftee. Adds missing codes and checks every pair. */
function syncRemote_() {
  const sheet = getBook_().getSheetByName(CONFIG.REMOTE_SHEET);
  if (!sheet || sheet.getLastRow() < 2) fail_('The remote team list is not ready yet.');
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  const clean = function (v) { return String(v).trim().replace(/\s+/g, ' '); };

  const byKey = {};
  const usedCodes = {};
  const chosen = {};
  const people = [];
  rows.forEach(function (r, i) {
    const name = clean(r[0]);
    const key = name.toLowerCase();
    if (!name || byKey[key]) return;
    const code = clean(r[1]);
    const valid = /^\d{4}$/.test(code) && !usedCodes[code];
    if (valid) usedCodes[code] = true;
    byKey[key] = { name: name, key: key, row: i, code: valid ? code : '', drawnAt: r[3], wants: clean(r[4]).toLowerCase() };
    people.push(byKey[key]);
    chosen[byKey[key].wants] = (chosen[byKey[key].wants] || 0) + 1;
  });

  const codes = rows.map(function () { return ''; });
  const status = rows.map(function (r) { return clean(r[0]) ? 'Duplicate name - make it unique' : ''; });
  people.forEach(function (p) {
    if (!p.code) p.code = newCode_(usedCodes);
    const target = byKey[p.wants];
    p.giftee = target && target !== p && chosen[p.wants] === 1 ? target.name : '';
    codes[p.row] = p.code;
    status[p.row] = !p.giftee ? 'Check giftee - blank, repeated or not in this list' : p.drawnAt ? 'Drawn' : 'Not drawn yet';
  });
  writeIfChanged_(sheet, 2, rows.map(function (r) { return clean(r[1]); }), codes, '@');
  writeIfChanged_(sheet, 3, rows.map(function (r) { return String(r[2]); }), status, null);
  return { sheet: sheet, people: people };
}

/* ---------- Matching ---------- */

/**
 * Random giftee who is not the drawer, is not taken, and still leaves every
 * remaining person someone other than themselves to draw. Last round's giftee is
 * avoided too, and only allowed if there is no other way to complete the round.
 */
function pickGiftee_(people, pairs, myKey, previous) {
  const taken = {};
  Object.keys(pairs).forEach(function (k) { taken[pairs[k].giftee] = true; });

  const pool = people.filter(function (p) { return !taken[p.key]; });
  const waiting = people
    .filter(function (p) { return !pairs[p.key] && p.key !== myKey; })
    .map(function (p) { return p.key; });

  const options = shuffle_(pool.filter(function (p) { return p.key !== myKey; }));
  const fresh = options.filter(function (p) { return p.key !== previous[myKey]; });
  const attempts = [[fresh, previous], [fresh, {}], [options, {}]];
  for (let a = 0; a < attempts.length; a++) {
    const choices = attempts[a][0];
    for (let i = 0; i < choices.length; i++) {
      const rest = pool
        .filter(function (p) { return p.key !== choices[i].key; })
        .map(function (p) { return p.key; });
      if (everyoneCanDraw_(waiting, rest, attempts[a][1])) return choices[i];
    }
  }
  // A leaver can make a full match impossible; still give this person a valid name.
  return options[0] || null;
}

/** Bipartite matching: can each giver get a different receiver who isn't them or in "avoid"? */
function everyoneCanDraw_(givers, receivers, avoid) {
  const matchedTo = {};
  function place(giver, seen) {
    for (let i = 0; i < receivers.length; i++) {
      const r = receivers[i];
      if (r === giver || r === avoid[giver] || seen[r]) continue;
      seen[r] = true;
      if (matchedTo[r] === undefined || place(matchedTo[r], seen)) {
        matchedTo[r] = giver;
        return true;
      }
    }
    return false;
  }
  return givers.every(function (g) { return place(g, {}); });
}

function shuffle_(list) {
  const a = list.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const t = a[i]; a[i] = a[j]; a[j] = t;
  }
  return a;
}

/* ---------- Sheet ---------- */

function getBook_() {
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

function getDrawsSheet_(book) {
  let sheet = book.getSheetByName(CONFIG.DRAWS_SHEET);
  if (!sheet) {
    sheet = book.insertSheet(CONFIG.DRAWS_SHEET, book.getSheets().length);
    sheet.getRange(1, 1, 1, 3).setValues([['Drawn At', 'Santa', 'Giftee']]).setFontWeight('bold');
    sheet.getRange('A2:A').setNumberFormat('dd-mmm-yyyy hh:mm');
    sheet.setFrozenRows(1);
    sheet.hideSheet();
  }
  return sheet;
}

/** Who drew whom in the previous round, as { santa: giftee }. Empty when there was none. */
function readPrevious_() {
  const sheet = getBook_().getSheetByName(CONFIG.PREVIOUS_SHEET);
  const previous = {};
  if (sheet && sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues().forEach(function (r) {
      previous[String(r[1]).trim().toLowerCase()] = String(r[2]).trim().toLowerCase();
    });
  }
  return previous;
}

/** Everything in Settings is optional; the app uses general wording when a value is blank. */
function readSettings_() {
  const book = getBook_();
  let sheet = book.getSheetByName(CONFIG.SETTINGS_SHEET);
  if (!sheet) {
    sheet = book.insertSheet(CONFIG.SETTINGS_SHEET, book.getSheets().length);
    sheet.getRange(1, 1, 3, 3).setValues([
      ['Setting', 'Value', 'How to fill it'],
      ['Gift budget', '', 'Example: 500'],
      ['Exchange date', '', 'Example: 25-Dec-2026']
    ]);
    sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
  }
  const found = {};
  sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), 2).getValues().forEach(function (r) {
    found[String(r[0]).trim().toLowerCase()] = r[1];
  });
  const value = function (label) { return found[label] === undefined ? '' : found[label]; };
  const budget = value('gift budget');
  const date = value('exchange date');
  const zone = book.getSpreadsheetTimeZone();
  const isDate = date instanceof Date;
  return {
    round: String(value('round name')).trim(),
    previousRound: String(value('previous round')).trim(),
    keep: String(value('keep giftee')).split(',')
      .map(function (n) { return n.trim().replace(/\s+/g, ' ').toLowerCase(); }).filter(String),
    budget: typeof budget === 'number' ? '\u20B9' + budget.toLocaleString('en-IN') : String(budget).trim(),
    exchangeDate: isDate ? Utilities.formatDate(date, zone, 'yyyy-MM-dd') : '',
    exchangeText: isDate ? Utilities.formatDate(date, zone, 'EEEE, d MMMM') : ''
  };
}

/**
 * Reads people and draws, gives new names a code, and refreshes the status
 * columns. Only writes when something changed. Call it inside withLock_.
 */
function sync_() {
  const book = getBook_();
  const sheet = book.getSheetByName(CONFIG.PEOPLE_SHEET);
  if (!sheet) fail_('The "' + CONFIG.PEOPLE_SHEET + '" tab is missing from the sheet.');

  const cols = getColumns_(sheet);
  const rowCount = Math.max(sheet.getLastRow() - 1, 0);
  if (!rowCount) return { people: [], pairs: {} };

  const read = function (col) {
    return sheet.getRange(2, col, rowCount, 1).getValues().map(function (r) { return r[0]; });
  };
  const names = read(cols.name);
  const codes = read(cols.code).map(function (c) { return String(c).trim(); });
  const oldStatus = read(cols.status).map(String);
  const oldDates = read(cols.drawnAt);
  const oldGiftees = read(cols.giftee).map(String);

  // Unique names only; a repeated name is flagged in the sheet rather than guessed at.
  const people = [];
  const byKey = {};
  const usedCodes = {};
  const duplicateRow = {};
  const newCodes = names.map(function (raw, i) {
    const name = String(raw).trim().replace(/\s+/g, ' ');
    if (!name) return '';
    const key = name.toLowerCase();
    if (byKey[key]) { duplicateRow[i] = true; return ''; }
    const person = { name: name, key: key, row: i, code: '' };
    byKey[key] = person;
    people.push(person);
    if (/^\d{4}$/.test(codes[i]) && !usedCodes[codes[i]]) {
      person.code = codes[i];
      usedCodes[codes[i]] = true;
    }
    return person.code;
  });
  people.forEach(function (p) {
    if (!p.code) {
      p.code = newCode_(usedCodes);
      newCodes[p.row] = p.code;
    }
  });

  const pairs = readPairs_(getDrawsSheet_(book), byKey);

  const newStatus = names.map(function () { return ''; });
  const newDates = names.map(function () { return ''; });
  const newGiftees = names.map(function () { return ''; });
  Object.keys(duplicateRow).forEach(function (i) {
    newStatus[i] = 'Duplicate name - make it unique';
  });
  const taken = {};
  Object.keys(pairs).forEach(function (k) { taken[pairs[k].giftee] = true; });
  const free = people.filter(function (p) { return !taken[p.key]; });
  people.forEach(function (p) {
    const pair = pairs[p.key];
    const stuck = !pair && !free.some(function (f) { return f.key !== p.key; });
    newStatus[p.row] = pair ? 'Drawn' : stuck ? 'Added too late - no name left' : 'Not drawn yet';
    newDates[p.row] = pair ? pair.at : '';
    newGiftees[p.row] = pair ? byKey[pair.giftee].name : '';
  });

  writeIfChanged_(sheet, cols.code, codes, newCodes, '@');
  writeIfChanged_(sheet, cols.status, oldStatus, newStatus, null);
  writeIfChanged_(sheet, cols.drawnAt, oldDates, newDates, 'dd-mmm-yyyy hh:mm');
  writeIfChanged_(sheet, cols.giftee, oldGiftees, newGiftees, null);

  return { people: people, pairs: pairs };
}

/** Latest draw per person, ignoring draws where either person has left the list. */
function readPairs_(sheet, byKey) {
  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues() : [];
  const latest = {};
  rows.forEach(function (r) {
    const santa = String(r[1]).trim().toLowerCase();
    if (santa) latest[santa] = { giftee: String(r[2]).trim().toLowerCase(), at: r[0] };
  });
  const pairs = {};
  const taken = {};
  Object.keys(latest).forEach(function (santa) {
    const giftee = latest[santa].giftee;
    if (byKey[santa] && byKey[giftee] && !taken[giftee]) {
      pairs[santa] = latest[santa];
      taken[giftee] = true;
    }
  });
  return pairs;
}

/** Finds columns by header, adding any that are missing at the right. */
function getColumns_(sheet) {
  const width = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, width).getValues()[0]
    .map(function (h) { return String(h).trim().toLowerCase(); });
  const cols = {};
  let next = width + 1;
  Object.keys(HEADERS).forEach(function (k) {
    let at = headers.indexOf(HEADERS[k].toLowerCase());
    if (at < 0 && k === 'name') at = headers.indexOf('name');
    if (at >= 0) { cols[k] = at + 1; return; }
    if (k === 'name') fail_('Add a "Names" heading in the first row of the sheet.');
    sheet.getRange(1, next).setValue(HEADERS[k]);
    cols[k] = next++;
  });
  return cols;
}

function writeIfChanged_(sheet, col, before, after, format) {
  const same = function (a, b) {
    if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime();
    return a === b;
  };
  if (after.every(function (v, i) { return same(before[i], v); })) return;
  const range = sheet.getRange(2, col, after.length, 1);
  if (format) range.setNumberFormat(format);
  range.setValues(after.map(function (v) { return [v]; }));
}

function newCode_(used) {
  let code;
  do {
    code = String(1000 + (parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 9000));
  } while (used[code]);
  used[code] = true;
  return code;
}

/* ---------- Access, locking, errors ---------- */

function authenticate_(data, name, code) {
  const key = String(name || '').trim().replace(/\s+/g, ' ').toLowerCase();
  const person = data.people.filter(function (p) { return p.key === key; })[0];
  if (!person) fail_('That name is not on the list any more. Refresh the page and choose again.');

  const cache = CacheService.getScriptCache();
  const cacheKey = 'wrong_' + Utilities.base64EncodeWebSafe(key, Utilities.Charset.UTF_8).slice(0, 200);
  const wrong = Number(cache.get(cacheKey) || 0);
  if (wrong >= CONFIG.MAX_WRONG_CODES) {
    fail_('Too many wrong codes for this name. Try again in 10 minutes.');
  }
  if (String(code || '').trim() !== person.code) {
    cache.put(cacheKey, String(wrong + 1), CONFIG.LOCKOUT_SECONDS);
    fail_('That code does not match ' + person.name + '. Check it and try again.');
  }
  cache.remove(cacheKey);
  return person;
}

function gifteeName_(data, me) {
  const pair = data.pairs[me.key];
  if (!pair) return null;
  return data.people.filter(function (p) { return p.key === pair.giftee; })[0].name;
}

/** One request at a time, so two people can never draw the same name. */
function withLock_(work) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) fail_('Lots of people are drawing right now. Try again in a few seconds.');
  try {
    const result = work();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function fail_(message) {
  const e = new Error(message);
  e.forUser = true;
  throw e;
}

function respond_(work) {
  try {
    return { ok: true, data: work() };
  } catch (e) {
    if (!e.forUser) console.error(e.stack || e);
    return { ok: false, message: e.forUser ? e.message : 'The sheet could not be reached. Try again in a moment.' };
  }
}
