/**
 * Collects answers from the Blackout Bible look survey into this spreadsheet.
 * "Responses" gets one row per person (sending again updates their row);
 * "Summary" counts favourites and averages each look's rating.
 * Ratings: 5 Love it, 4 Like it, 3 It's okay, 2 Not really, 1 Not for me.
 */
var LOOKS = [
  ['A', 'Marker'], ['B', 'Memory cards'], ['C', 'Pocket Testament'],
  ['D', 'Red Letter'], ['E', 'Standard iPhone'], ['F', 'Poster (current app)'],
];

function headers_() {
  var h = ['When', 'Respondent', 'Name', 'Favourite'];
  LOOKS.forEach(function (look) { h.push(look[1] + ' rating', look[1] + ' comment'); });
  return h.concat(['Why / mix and match', 'Order shown', 'Device']);
}

// Text from the web is stored as text, never as a formula.
function clean_(value, max) {
  var s = value === undefined || value === null ? '' : String(value).slice(0, max || 1000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function nameOf_(id) {
  for (var i = 0; i < LOOKS.length; i++) if (LOOKS[i][0] === id) return LOOKS[i][1];
  return '';
}

function sheets_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var responses = ss.getSheetByName('Responses');
  if (!responses) {
    responses = ss.insertSheet('Responses', 0);
    responses.appendRow(headers_());
    responses.setFrozenRows(1);
    responses.getRange(1, 1, 1, headers_().length).setFontWeight('bold');
  }
  if (!ss.getSheetByName('Summary')) buildSummary_(ss);
  return responses;
}

function buildSummary_(ss) {
  var sum = ss.insertSheet('Summary', 0);
  sum.getRange('A1:E1').setValues([['Look', 'Picked as favourite', 'Average rating (1 to 5)', 'Loved it', 'Not for me']]).setFontWeight('bold');
  LOOKS.forEach(function (look, i) {
    var row = i + 2;
    var col = columnLetter_(5 + i * 2); // that look's rating column on Responses
    sum.getRange(row, 1, 1, 5).setFormulas([[
      '="' + look[1] + '"',
      '=COUNTIF(Responses!D:D,"' + look[1] + '")',
      '=IFERROR(ROUND(AVERAGE(Responses!' + col + '2:' + col + '),2),"")',
      '=COUNTIF(Responses!' + col + '2:' + col + ',5)',
      '=COUNTIF(Responses!' + col + '2:' + col + ',1)',
    ]]);
  });
  sum.getRange(LOOKS.length + 3, 1, 1, 2).setFormulas([['="People who answered"', '=MAX(0,COUNTA(Responses!B:B)-1)']]);
  sum.getRange(LOOKS.length + 4, 1).setValue('Ratings: 5 Love it, 4 Like it, 3 It’s okay, 2 Not really, 1 Not for me.');
  sum.setFrozenRows(1);
  sum.autoResizeColumns(1, 5);
}

function columnLetter_(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var data = JSON.parse(e.postData.contents);
    var sheet = sheets_();
    var ratings = data.ratings || {};
    var comments = data.comments || {};
    var row = [new Date(), clean_(data.id, 80), clean_(data.name, 80), clean_(nameOf_(data.favourite), 40)];
    LOOKS.forEach(function (look) {
      var r = Number(ratings[look[0]]);
      row.push(r >= 1 && r <= 5 ? r : '', clean_(comments[look[0]]));
    });
    var order = String(data.order || '').split('').map(nameOf_).filter(String).join(', ');
    row.push(clean_(data.why), clean_(order, 200), clean_(data.device, 200));

    // One row per person: sending again replaces their earlier answers.
    var last = sheet.getLastRow();
    var found = -1;
    if (last > 1) {
      var ids = sheet.getRange(2, 2, last - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) if (ids[i][0] === row[1]) { found = i + 2; break; }
    }
    if (found > 0) sheet.getRange(found, 1, 1, row.length).setValues([row]);
    else sheet.appendRow(row);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// Opening the web app's link in a browser shows this, which confirms it is working.
function doGet() {
  sheets_();
  return ContentService.createTextOutput('The Blackout Bible survey is connected to this sheet.');
}
