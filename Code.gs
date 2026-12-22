/**
 * MK Alchemy: Mini Kitchen Concoctions (August 2028)
 * Google Apps Script Backend — Zero External Dependencies
 *
 * Sheet Tab: MKProgress
 * Columns: Email | Avatar | DiscoveredJSON | UnlockedStations | LastUpdated | DiscoveryCount
 */

var PROGRESS_TAB_NAME = 'MKProgress';
var WRAP_UP_CUTOFF = new Date('2028-08-31T23:59:59-07:00');

function doGet(e) {
  var forceConstruction = e && e.parameter && e.parameter.page === 'construction';
  var isExpired = new Date().getTime() > WRAP_UP_CUTOFF.getTime();
  var fileName = (forceConstruction || isExpired) ? 'construction' : 'index';

  return HtmlService.createHtmlOutputFromFile(fileName)
    .setTitle('MK Alchemy: Mini Kitchen Concoctions')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getOrCreateSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('This script must be bound to a Google Spreadsheet.');
  }
  var sheet = ss.getSheetByName(PROGRESS_TAB_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(PROGRESS_TAB_NAME);
    sheet.appendRow([
      'Email',
      'Avatar',
      'DiscoveredJSON',
      'UnlockedStations',
      'LastUpdated',
      'DiscoveryCount'
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getPlayerEmail_() {
  try {
    var email = Session.getActiveUser().getEmail();
    return email ? String(email).toLowerCase().trim() : 'anonymous@local';
  } catch (err) {
    return 'anonymous@local';
  }
}

function computeUnlockedStations_(count) {
  var list = [1];
  if (count >= 5) list.push(2);
  if (count >= 14) list.push(3);
  return list;
}

function loadProgress() {
  var email = getPlayerEmail_();
  var sheet = getOrCreateSheet_();
  var data = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    var rowEmail = String(data[i][0] || '').toLowerCase().trim();
    if (rowEmail === email) {
      var discovered = [];
      try {
        var parsed = JSON.parse(data[i][2] || '[]');
        if (Array.isArray(parsed)) discovered = parsed;
      } catch (e) {
        discovered = [];
      }
      var avatar = 'witch';
      return JSON.stringify({
        email: email,
        avatar: avatar,
        discovered: discovered,
        unlockedStations: computeUnlockedStations_(discovered.length)
      });
    }
  }

  return JSON.stringify({
    email: email,
    avatar: 'witch',
    discovered: [],
    unlockedStations: [1]
  });
}

function saveProgress(payloadJson) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Could not acquire script lock. Please try again in a moment.');
  }

  try {
    var payload = typeof payloadJson === 'string' ? JSON.parse(payloadJson) : payloadJson;
    var email = getPlayerEmail_();
    var avatar = 'witch';
    var discovered = (payload && Array.isArray(payload.discovered))
      ? payload.discovered.filter(function (v, idx, arr) {
          return typeof v === 'string' && arr.indexOf(v) === idx;
        })
      : [];
    var unlocked = computeUnlockedStations_(discovered.length);
    var nowIso = new Date().toISOString();

    var sheet = getOrCreateSheet_();
    var data = sheet.getDataRange().getValues();
    var targetRow = -1;

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || '').toLowerCase().trim() === email) {
        targetRow = i + 1;
        break;
      }
    }

    var rowValues = [
      email,
      avatar,
      JSON.stringify(discovered),
      JSON.stringify(unlocked),
      nowIso,
      discovered.length
    ];

    if (targetRow > 0) {
      sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    return JSON.stringify({
      ok: true,
      email: email,
      discoveryCount: discovered.length,
      unlockedStations: unlocked
    });
  } finally {
    lock.releaseLock();
  }
}
