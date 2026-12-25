/**
 * Workout app <-> Google Sheet bridge.
 *
 * This runs on Google's servers, attached to the workout spreadsheet. The phone app
 * calls it over HTTPS to read the history and to save workouts. It only ever touches
 * the spreadsheet it is attached to.
 *
 * Set-up (once per spreadsheet):
 *   1. Open the spreadsheet > Extensions > Apps Script. Replace the editor contents with this file.
 *   2. Change SECRET below to a long random string. Keep it out of GitHub.
 *   3. Deploy > New deployment > type "Web app".
 *        Execute as: Me        Who has access: Anyone
 *      Approve the permission prompt, then copy the web app URL (it ends in /exec).
 *   4. In the app: Sheet > Connect a sheet, and paste the URL and the SECRET.
 *
 * After editing this file later: Deploy > Manage deployments > edit > Version "New version".
 * (That keeps the same URL. "New deployment" would create a different one.)
 *
 * Sheet layout it expects, one tab per workout:
 *   A1 = "Date"; each exercise name in row 1 heads a block of 3 columns (B, E, H, ...).
 *   Each later row is one session: date in column A, then cells like "135x8". A set that was skipped is "-" (anything that is not weight x reps reads as skipped).
 * Tabs whose A1 is not "Date" are ignored.
 */

const SECRET = 'CHANGE-ME';
const SETS = 3;

function doGet(e) {
  return respond_(function () {
    check_(e.parameter.key);
    return { workouts: readAll_() };
  });
}

function doPost(e) {
  return respond_(function () {
    const req = JSON.parse(e.postData.contents);
    check_(req.key);
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (req.action === 'saveSession') saveSession_(req);
      else if (req.action === 'deleteSession') deleteSession_(req);
      else if (req.action === 'createWorkout') createWorkout_(req.name, req.exercises);
      else throw new Error('Unknown action: ' + req.action);
    } finally {
      lock.releaseLock();
    }
    return {};
  });
}

function respond_(fn) {
  let out;
  try {
    out = Object.assign({ ok: true }, fn());
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function check_(key) {
  if (SECRET === 'CHANGE-ME') throw new Error('Set SECRET in the Apps Script first, then deploy a new version.');
  if (key !== SECRET) throw new Error('Wrong key.');
}

/* ---------- reading ---------- */

function isDate_(v) {
  return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v);
}

function isWorkoutSheet_(sh) {
  return String(sh.getRange(1, 1).getDisplayValue()).trim().toLowerCase() === 'date';
}

/** Exercise names in row 1 with the column where each 3-set block starts. */
function exercises_(sh) {
  const lastCol = sh.getLastColumn();
  if (lastCol < 2) return [];
  const row = sh.getRange(1, 2, 1, lastCol - 1).getDisplayValues()[0];
  const out = [];
  row.forEach(function (v, i) {
    const name = String(v).trim();
    if (name) out.push({ name: name, col: i + 2 });
  });
  return out;
}

function parseSet_(text) {
  const m = /^(\d+(?:\.\d+)?)\s*x\s*(\d+)$/i.exec(String(text).trim());
  return m ? [Number(m[1]), Number(m[2])] : null;
}

function readAll_() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  return ss.getSheets().filter(isWorkoutSheet_).map(function (sh) {
    const ex = exercises_(sh);
    const lastRow = sh.getLastRow();
    const sessions = [];
    if (lastRow >= 2 && ex.length) {
      const width = Math.min(ex[ex.length - 1].col + SETS - 1, sh.getMaxColumns());
      const dates = sh.getRange(2, 1, lastRow - 1, 1).getValues();
      const cells = sh.getRange(2, 1, lastRow - 1, width).getDisplayValues();
      dates.forEach(function (d, r) {
        if (!isDate_(d[0])) return;
        const sets = {};
        ex.forEach(function (e) {
          sets[e.name] = [];
          for (let i = 0; i < SETS; i++) {
            const v = cells[r][e.col - 1 + i];
            sets[e.name].push(v === undefined ? null : parseSet_(v));
          }
        });
        sessions.push({ date: Utilities.formatDate(d[0], tz, 'yyyy-MM-dd'), sets: sets });
      });
    }
    sessions.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    return { name: sh.getName(), exercises: ex.map(function (e) { return e.name; }), sessions: sessions };
  });
}

/* ---------- writing ---------- */

/** Writes one exercise header (merged across its 3 set columns), matching the first header's look. */
function writeHeader_(sh, col, name) {
  const need = col + SETS - 1;
  if (need > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  const range = sh.getRange(1, col, 1, SETS);
  if (col > 2) sh.getRange(1, 2, 1, SETS).copyTo(range, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  range.merge().setValue(name).setHorizontalAlignment('center');
}

/** Adds a tab for a new workout. Safe to call twice: an existing workout tab is left alone. */
function createWorkout_(name, exercises) {
  name = String(name || '').trim();
  if (!name) throw new Error('The workout needs a name.');
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (sh) {
    if (!isWorkoutSheet_(sh)) throw new Error('The sheet already has a tab called "' + name + '" that is not a workout.');
    return sh;
  }
  if (!exercises || !exercises.length) throw new Error('The workout needs at least one exercise.');

  // Copy an existing workout tab so the new one inherits its fonts, widths and colours.
  const template = ss.getSheets().filter(isWorkoutSheet_)[0];
  if (template) {
    sh = template.copyTo(ss).setName(name);
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart().clearContent();
  } else {
    sh = ss.insertSheet(name, ss.getNumSheets());
    sh.getRange(1, 1, 1, 1 + exercises.length * SETS).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  sh.getRange(1, 1).setValue('Date');
  exercises.forEach(function (ex, i) { writeHeader_(sh, 2 + i * SETS, String(ex).trim()); });
  return sh;
}

/** Saves one session. A row with the same date is overwritten, so a retried request cannot duplicate it. */
function saveSession_(req) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(req.date))) throw new Error('Bad date.');
  if (!req.sets || typeof req.sets !== 'object') throw new Error('No sets sent.');
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const names = Object.keys(req.sets);
  const sh = ss.getSheetByName(req.workout) || createWorkout_(req.workout, names);
  if (!isWorkoutSheet_(sh)) throw new Error('"' + req.workout + '" is not a workout tab.');

  const ex = exercises_(sh);
  names.forEach(function (name) {
    if (ex.some(function (e) { return e.name === name; })) return;
    const col = ex.length ? ex[ex.length - 1].col + SETS : 2;
    writeHeader_(sh, col, name);
    ex.push({ name: name, col: col });
  });

  const dates = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  let row = 0, lastDateRow = 0;
  dates.forEach(function (d, i) {
    if (!isDate_(d[0])) return;
    lastDateRow = i + 1;
    if (Utilities.formatDate(d[0], tz, 'yyyy-MM-dd') === req.date) row = i + 1;
  });

  if (!row) {
    row = lastDateRow ? lastDateRow + 1 : 3;
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    if (lastDateRow) {
      sh.getRange(lastDateRow, 1, 1, sh.getMaxColumns())
        .copyTo(sh.getRange(row, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    }
    sh.getRange(row, 1).setValue(req.date); // Sheets turns the yyyy-MM-dd text into a real date
  }

  ex.forEach(function (e) {
    const sets = req.sets[e.name];
    if (!sets) return;
    const values = [];
    for (let i = 0; i < SETS; i++) values.push(sets[i] ? sets[i][0] + 'x' + sets[i][1] : '-');
    sh.getRange(row, e.col, 1, SETS).setValues([values]);
  });
}

/** Deletes the row for one session. Safe to call twice: a date that is not there is ignored. */
function deleteSession_(req) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(req.date))) throw new Error('Bad date.');
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName(req.workout);
  if (!sh) return;
  if (!isWorkoutSheet_(sh)) throw new Error('"' + req.workout + '" is not a workout tab.');
  const dates = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = dates.length - 1; i >= 1; i--) { // bottom up, so deleting a row does not shift the ones still to check
    if (!isDate_(dates[i][0]) || Utilities.formatDate(dates[i][0], tz, 'yyyy-MM-dd') !== req.date) continue;
    // Sheets refuses to delete the last row below the frozen header, so that one is emptied instead.
    if (sh.getMaxRows() - sh.getFrozenRows() > 1) sh.deleteRow(i + 1);
    else sh.getRange(i + 1, 1, 1, sh.getMaxColumns()).clearContent();
  }
}
