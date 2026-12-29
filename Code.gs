/**
 * Quick Fish River — Google Apps Script Backend
 * Bind this script to a Google Spreadsheet (Extensions -> Apps Script).
 * Serves "index.html" during the active season and automatically locks over to
 * "construction.html" at the end of the month.
 */

var SHEET_LEADERBOARD = 'Leaderboard';
var SHEET_ROWBOAT = 'RowboatLeaderboard';
var SHEET_CATCH_LOG = 'CatchLog';

// June season: automatically locks at midnight on July 1, 2027 (spreadsheet timezone).
// Set FORCE_CONSTRUCTION = true anytime to preview or lock immediately.
var SEASON_LOCK_AFTER = '2027-07-01T00:00:00';
var FORCE_CONSTRUCTION = false;

function isSeasonLocked_() {
  if (FORCE_CONSTRUCTION) return true;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = (ss && ss.getSpreadsheetTimeZone()) || Session.getScriptTimeZone() || 'America/Los_Angeles';
  var nowLocal = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss");
  return nowLocal >= SEASON_LOCK_AFTER;
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function getActiveUserEmail() {
  try {
    return normalizeEmail_(Session.getActiveUser().getEmail());
  } catch (err) {
    return '';
  }
}

function toIsoDate_(val) {
  if (val instanceof Date) return val.toISOString();
  return String(val || '');
}

function toTimeMs_(val) {
  if (val instanceof Date) return val.getTime();
  var t = Date.parse(String(val || ''));
  return isNaN(t) ? 0 : t;
}

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action === 'userEmail') {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, email: getActiveUserEmail() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (action === 'leaderboard') {
    var rows = getLeaderboard();
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, locked: isSeasonLocked_(), leaderboard: rows }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (action === 'rowboatLeaderboard') {
    var rbRows = getRowboatLeaderboard();
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, locked: isSeasonLocked_(), leaderboard: rbRows }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  var preview = e && e.parameter && e.parameter.preview;
  if (preview === 'construction' || isSeasonLocked_()) {
    return HtmlService.createHtmlOutputFromFile('construction')
      .setTitle('Quick Fish River — See You Next Season')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Quick Fish River')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    if (isSeasonLocked_()) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: false, locked: true, error: 'Season closed for the month.' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (payload.action === 'submitScore' && payload.entry) {
      var updated = submitScore(payload.entry);
      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, leaderboard: updated }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (payload.action === 'submitRowboatScore' && payload.entry) {
      var rbUpdated = submitRowboatScore(payload.entry);
      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, leaderboard: rbUpdated }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: 'Unknown action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function ensureSheets_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var lb = ss.getSheetByName(SHEET_LEADERBOARD);
  if (!lb) {
    lb = ss.insertSheet(SHEET_LEADERBOARD);
    lb.appendRow([
      'Run ID',
      'Player Name',
      'Score',
      'Fish Caught',
      'Total Weight (lbs)',
      'Best Catch',
      'Best Weight (lbs)',
      'Best Rarity',
      'Played At',
      'Email'
    ]);
    lb.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#EFE9DC');
    lb.setFrozenRows(1);
  } else if (lb.getLastColumn() < 10) {
    lb.getRange(1, 10).setValue('Email').setFontWeight('bold').setBackground('#EFE9DC');
  }

  var rb = ss.getSheetByName(SHEET_ROWBOAT);
  if (!rb) {
    rb = ss.insertSheet(SHEET_ROWBOAT);
    rb.appendRow([
      'Run ID',
      'Player Name',
      'Score',
      'Crossings',
      'Played At',
      'Email'
    ]);
    rb.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#EFE9DC');
    rb.setFrozenRows(1);
  } else if (rb.getLastColumn() < 6) {
    rb.getRange(1, 6).setValue('Email').setFontWeight('bold').setBackground('#EFE9DC');
  }

  var log = ss.getSheetByName(SHEET_CATCH_LOG);
  if (!log) {
    log = ss.insertSheet(SHEET_CATCH_LOG);
    log.appendRow([
      'Timestamp',
      'Player Name',
      'Species',
      'Rarity',
      'Weight (lbs)',
      'Points',
      'Lure Used',
      'Email'
    ]);
    log.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#EFE9DC');
    log.setFrozenRows(1);
  } else if (log.getLastColumn() < 8) {
    log.getRange(1, 8).setValue('Email').setFontWeight('bold').setBackground('#EFE9DC');
  }

  return { lb: lb, rb: rb, log: log };
}

function submitScore(entry) {
  if (isSeasonLocked_()) {
    throw new Error('This month\'s fishing season has closed.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try {
    var sheets = ensureSheets_();
    var playerName = String(entry.playerName || 'Desk Angler').slice(0, 40);
    var userEmail = normalizeEmail_(getActiveUserEmail() || entry.email || '');

    sheets.lb.appendRow([
      String(entry.id || Utilities.getUuid()),
      playerName,
      Number(entry.score || 0),
      Number(entry.fishCount || 0),
      Number(entry.totalWeightLbs || 0),
      String(entry.bestCatchName || 'None'),
      Number(entry.bestCatchWeightLbs || 0),
      String(entry.bestRarity || 'Common'),
      String(entry.playedAt || new Date().toISOString()),
      userEmail
    ]);

    if (entry.catches && entry.catches.length) {
      var rows = [];
      for (var i = 0; i < entry.catches.length; i++) {
        var c = entry.catches[i];
        rows.push([
          String(c.timestamp || entry.playedAt || new Date().toISOString()),
          playerName,
          String(c.speciesName || ''),
          String(c.rarity || 'Common'),
          Number(c.weightLbs || 0),
          Number(c.points || 0),
          String(c.lureUsed || ''),
          userEmail
        ]);
      }
      if (rows.length > 0) {
        var startRow = sheets.log.getLastRow() + 1;
        sheets.log.getRange(startRow, 1, rows.length, 8).setValues(rows);
      }
    }

    return getLeaderboard();
  } finally {
    lock.releaseLock();
  }
}

function submitRowboatScore(entry) {
  if (isSeasonLocked_()) {
    throw new Error('This month\'s fishing season has closed.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try {
    var sheets = ensureSheets_();
    var userEmail = normalizeEmail_(getActiveUserEmail() || entry.email || '');
    sheets.rb.appendRow([
      String(entry.id || Utilities.getUuid()),
      String(entry.playerName || 'Desk Angler').slice(0, 40),
      Number(entry.score || 0),
      Number(entry.crossings || 0),
      String(entry.playedAt || new Date().toISOString()),
      userEmail
    ]);
    return getRowboatLeaderboard();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Groups runs by normalized email address (keeping each person's single highest
 * Personal Best run) and strips email addresses before returning display rows.
 */
function getLeaderboard() {
  var sheets = ensureSheets_();
  var lb = sheets.lb;
  var lastRow = lb.getLastRow();
  if (lastRow < 2) return [];

  var values = lb.getRange(2, 1, lastRow - 1, 10).getValues();
  var bestByKey = {};

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[1]) continue;

    var playerName = String(row[1]).trim();
    var normEmail = normalizeEmail_(row[9]);
    var groupKey = normEmail
      ? 'e:' + normEmail
      : 'n:' + (playerName.toLowerCase() || String(row[0] || i));

    var score = Number(row[2]) || 0;
    var timeMs = toTimeMs_(row[8]);
    var candidate = {
      id: String(row[0]),
      playerName: playerName,
      score: score,
      fishCount: Number(row[3]) || 0,
      totalWeightLbs: Number(row[4]) || 0,
      bestCatchName: String(row[5]),
      bestCatchWeightLbs: Number(row[6]) || 0,
      bestRarity: String(row[7] || 'Common'),
      playedAt: toIsoDate_(row[8]),
      source: 'sheet',
      _timeMs: timeMs
    };

    var existing = bestByKey[groupKey];
    if (
      !existing ||
      candidate.score > existing.score ||
      (candidate.score === existing.score && candidate._timeMs > existing._timeMs)
    ) {
      bestByKey[groupKey] = candidate;
    }
  }

  var entries = [];
  for (var k in bestByKey) {
    if (Object.prototype.hasOwnProperty.call(bestByKey, k)) {
      var item = bestByKey[k];
      delete item._timeMs;
      entries.push(item);
    }
  }

  entries.sort(function (a, b) {
    if (b.score !== a.score) return b.score - a.score;
    return toTimeMs_(b.playedAt) - toTimeMs_(a.playedAt);
  });

  return entries;
}

/**
 * Groups rowboat runs by normalized email address (keeping each person's single
 * highest Personal Best run) and strips email addresses before returning display rows.
 */
function getRowboatLeaderboard() {
  var sheets = ensureSheets_();
  var rb = sheets.rb;
  var lastRow = rb.getLastRow();
  if (lastRow < 2) return [];

  var values = rb.getRange(2, 1, lastRow - 1, 6).getValues();
  var bestByKey = {};

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[1]) continue;

    var playerName = String(row[1]).trim();
    var normEmail = normalizeEmail_(row[5]);
    var groupKey = normEmail
      ? 'e:' + normEmail
      : 'n:' + (playerName.toLowerCase() || String(row[0] || i));

    var score = Number(row[2]) || 0;
    var timeMs = toTimeMs_(row[4]);
    var candidate = {
      id: String(row[0]),
      playerName: playerName,
      score: score,
      crossings: Number(row[3]) || 0,
      playedAt: toIsoDate_(row[4]),
      source: 'sheet',
      _timeMs: timeMs
    };

    var existing = bestByKey[groupKey];
    if (
      !existing ||
      candidate.score > existing.score ||
      (candidate.score === existing.score && candidate._timeMs > existing._timeMs)
    ) {
      bestByKey[groupKey] = candidate;
    }
  }

  var entries = [];
  for (var k in bestByKey) {
    if (Object.prototype.hasOwnProperty.call(bestByKey, k)) {
      var item = bestByKey[k];
      delete item._timeMs;
      entries.push(item);
    }
  }

  entries.sort(function (a, b) {
    if (b.score !== a.score) return b.score - a.score;
    return toTimeMs_(b.playedAt) - toTimeMs_(a.playedAt);
  });

  return entries;
}
