// Lucky Little Worlds — Google Apps Script Backend
// Serves shamrock.html and stores contest entries & votes in the attached Google Sheet ("ContestEntries").

var CONTEST_SHEET_NAME = 'ContestEntries';
var CONTEST_HEADERS = [
  'id',
  'creatorName',
  'terrariumTitle',
  'imageDataUrl',
  'votes',
  'createdAt',
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('shamrock')
    .setTitle('Lucky Little Worlds — St. Patrick’s Day Terrarium Contest')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getOrCreateContestSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('No spreadsheet is bound to this Apps Script project.');
  }

  var sheet = ss.getSheetByName(CONTEST_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONTEST_SHEET_NAME);
    sheet.getRange(1, 1, 1, CONTEST_HEADERS.length).setValues([CONTEST_HEADERS]);
    sheet.setFrozenRows(1);
    sheet.getRange('A:D').setNumberFormat('@');
    sheet.getRange('F:F').setNumberFormat('@');
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, CONTEST_HEADERS.length).setValues([CONTEST_HEADERS]);
    sheet.setFrozenRows(1);
  }

  return sheet;
}

function cleanContestString_(value, maxLen) {
  if (typeof value !== 'string') return '';
  return value.replace(/[\r\n\t]+/g, ' ').trim().slice(0, maxLen);
}

function sanitizeSheetText_(value) {
  var str = String(value || '');
  if (/^[=+\-@]/.test(str)) {
    return "'" + str;
  }
  return str;
}

function getContestEntries() {
  var sheet = getOrCreateContestSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }

  var values = sheet.getRange(2, 1, lastRow - 1, CONTEST_HEADERS.length).getValues();
  var entries = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var id = String(row[0] || '').trim();
    var imageDataUrl = String(row[3] || '').trim();
    if (!id || !/^data:image\/(jpeg|webp|png);base64,/.test(imageDataUrl)) {
      continue;
    }

    entries.push({
      id: id,
      creatorName: String(row[1] || 'Coworker'),
      terrariumTitle: String(row[2] || 'Lucky Little Jar'),
      imageDataUrl: imageDataUrl,
      votes: Math.max(0, Number(row[4]) || 0),
      createdAt: String(row[5] || ''),
    });
  }

  entries.sort(function (a, b) {
    return new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime();
  });

  return entries;
}

function submitContestEntry(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Invalid contest entry payload.');
  }

  var creatorName = cleanContestString_(payload.creatorName, 60);
  if (!creatorName) {
    throw new Error('Please enter your name before submitting.');
  }

  var terrariumTitle = cleanContestString_(payload.terrariumTitle, 80) || 'Lucky Little Jar';
  var imageDataUrl = typeof payload.imageDataUrl === 'string' ? payload.imageDataUrl.trim() : '';

  if (
    !imageDataUrl ||
    imageDataUrl.length > 49500 ||
    !/^data:image\/(jpeg|webp|png);base64,[A-Za-z0-9+/=]+$/.test(imageDataUrl)
  ) {
    throw new Error('Invalid or oversized terrarium image for spreadsheet storage.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var sheet = getOrCreateContestSheet_();
    var id = 'jar_' + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    var createdAt = new Date().toISOString();

    var nextRow = sheet.getLastRow() + 1;
    var rowRange = sheet.getRange(nextRow, 1, 1, CONTEST_HEADERS.length);
    sheet.getRange(nextRow, 1, 1, 4).setNumberFormat('@');
    sheet.getRange(nextRow, 6, 1, 1).setNumberFormat('@');

    rowRange.setValues([[
      id,
      sanitizeSheetText_(creatorName),
      sanitizeSheetText_(terrariumTitle),
      imageDataUrl,
      0,
      createdAt,
    ]]);

    return {
      id: id,
      creatorName: creatorName,
      terrariumTitle: terrariumTitle,
      imageDataUrl: imageDataUrl,
      votes: 0,
      createdAt: createdAt,
    };
  } finally {
    lock.releaseLock();
  }
}

function voteContestEntry(entryId, delta) {
  var safeId = typeof entryId === 'string' ? entryId.trim() : '';
  if (!/^[a-zA-Z0-9_-]{4,64}$/.test(safeId)) {
    throw new Error('Invalid contest entry identifier.');
  }

  var step = delta === -1 ? -1 : 1;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var sheet = getOrCreateContestSheet_();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      throw new Error('Contest entry not found.');
    }

    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    var targetRowIndex = -1;
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || '').trim() === safeId) {
        targetRowIndex = i + 2;
        break;
      }
    }

    if (targetRowIndex === -1) {
      throw new Error('Contest entry not found.');
    }

    var rowValues = sheet.getRange(targetRowIndex, 1, 1, CONTEST_HEADERS.length).getValues()[0];
    var nextVotes = Math.max(0, (Number(rowValues[4]) || 0) + step);
    sheet.getRange(targetRowIndex, 5).setValue(nextVotes);

    return {
      id: String(rowValues[0] || safeId),
      creatorName: String(rowValues[1] || 'Coworker'),
      terrariumTitle: String(rowValues[2] || 'Lucky Little Jar'),
      imageDataUrl: String(rowValues[3] || ''),
      votes: nextVotes,
      createdAt: String(rowValues[5] || ''),
    };
  } finally {
    lock.releaseLock();
  }
}
