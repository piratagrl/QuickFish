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

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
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
      'Played At'
    ]);
    lb.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#EFE9DC');
    lb.setFrozenRows(1);
  }

  var rb = ss.getSheetByName(SHEET_ROWBOAT);
  if (!rb) {
    rb = ss.insertSheet(SHEET_ROWBOAT);
    rb.appendRow([
      'Run ID',
      'Player Name',
      'Score',
      'Crossings',
      'Played At'
    ]);
    rb.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#EFE9DC');
    rb.setFrozenRows(1);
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
      'Lure Used'
    ]);
    log.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#EFE9DC');
    log.setFrozenRows(1);
  }

  return { lb: lb, rb: rb, log: log };
}

function toIsoDate_(val) {
  if (val instanceof Date) return val.toISOString();
  return String(val || '');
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

    sheets.lb.appendRow([
      String(entry.id || Utilities.getUuid()),
      playerName,
      Number(entry.score || 0),
      Number(entry.fishCount || 0),
      Number(entry.totalWeightLbs || 0),
      String(entry.bestCatchName || 'None'),
      Number(entry.bestCatchWeightLbs || 0),
      String(entry.bestRarity || 'Common'),
      String(entry.playedAt || new Date().toISOString())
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
          String(c.lureUsed || '')
        ]);
      }
      if (rows.length > 0) {
        var startRow = sheets.log.getLastRow() + 1;
        sheets.log.getRange(startRow, 1, rows.length, 7).setValues(rows);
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
    sheets.rb.appendRow([
      String(entry.id || Utilities.getUuid()),
      String(entry.playerName || 'Desk Angler').slice(0, 40),
      Number(entry.score || 0),
      Number(entry.crossings || 0),
      String(entry.playedAt || new Date().toISOString())
    ]);
    return getRowboatLeaderboard();
  } finally {
    lock.releaseLock();
  }
}

function getLeaderboard() {
  var sheets = ensureSheets_();
  var lb = sheets.lb;
  var lastRow = lb.getLastRow();
  if (lastRow < 2) return [];

  var values = lb.getRange(2, 1, lastRow - 1, 9).getValues();
  var entries = values
    .filter(function (row) { return row[1]; })
    .map(function (row) {
      return {
        id: String(row[0]),
        playerName: String(row[1]),
        score: Number(row[2]) || 0,
        fishCount: Number(row[3]) || 0,
        totalWeightLbs: Number(row[4]) || 0,
        bestCatchName: String(row[5]),
        bestCatchWeightLbs: Number(row[6]) || 0,
        bestRarity: String(row[7] || 'Common'),
        playedAt: toIsoDate_(row[8]),
        source: 'sheet'
      };
    });

  entries.sort(function (a, b) { return b.score - a.score; });
  return entries.slice(0, 25);
}

function getRowboatLeaderboard() {
  var sheets = ensureSheets_();
  var rb = sheets.rb;
  var lastRow = rb.getLastRow();
  if (lastRow < 2) return [];

  var values = rb.getRange(2, 1, lastRow - 1, 5).getValues();
  var entries = values
    .filter(function (row) { return row[1]; })
    .map(function (row) {
      return {
        id: String(row[0]),
        playerName: String(row[1]),
        score: Number(row[2]) || 0,
        crossings: Number(row[3]) || 0,
        playedAt: toIsoDate_(row[4]),
        source: 'sheet'
      };
    });

  entries.sort(function (a, b) { return b.score - a.score; });
  return entries.slice(0, 25);
}
