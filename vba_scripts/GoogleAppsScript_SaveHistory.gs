/**
 * GoogleAppsScript_SaveHistory.gs — Optional 1-Click Helper for Google Sheets Edition & Mobile Portrait
 * Vocabulary Tracker for Everyone by Dyu (English International Edition — 4 Clean Sheets, 1-Tap Checkboxes, 2-Way Sync & Dice Roll)
 *
 * Quick Setup (10 seconds):
 *   1. Open your workbook in Google Sheets -> Extensions -> Apps Script.
 *   2. Paste this code -> Save -> Run `setupVocabTracker()` once.
 *   3. Menu "🐾 Dyu Vocab" appears with: 🎲 Roll Dice (Random 10 due words), Enable 1-Tap Checkboxes, Save & Load Date!
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🐾 Dyu Vocab')
    .addItem('🎲 Roll Dice (10 Random Words)', 'rollDiceRandomWords')
    .addItem('✨ Enable 1-Tap Checkboxes', 'setupVocabTracker')
    .addItem('💾 Save Today to Vocab Bank', 'syncDashboardToVocab')
    .addItem('📅 Load Selected Date from Vocab Bank', 'loadSelectedDateFromVocab')
    .addToUi();
}

function setupVocabTracker() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheets()[1];
  var isMobile = String(dash.getRange('B33').getValue() || '').trim() === 'Done';

  if (isMobile) {
    dash.getRange('B34:B43').insertCheckboxes();
  } else {
    dash.getRange('F16:F25').insertCheckboxes();
    dash.getRange('B30:B35').insertCheckboxes();
  }
  ss.toast('1-tap checkboxes & 🎲 Roll Dice menu enabled!', '🐾 Dyu Vocab', 4);
}

function _fisherYates(arr) {
  for (var i = arr.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var tmp = arr[i];
    arr[i] = arr[j];
    arr[j] = tmp;
  }
  return arr;
}

function _autoPromoteNewWords(voc) {
  var lastR = Math.max(8, voc.getLastRow());
  var words = voc.getRange(8, 3, lastR - 7, 1).getValues();
  var levels = voc.getRange(8, 10, lastR - 7, 1).getValues();
  var reviewing = 0;
  for (var i = 0; i < words.length; i++) {
    if (words[i][0] && String(levels[i][0]).trim() === 'Reviewing') reviewing++;
  }
  if (reviewing > 0) return 0;
  var promoted = 0;
  for (var j = 0; j < words.length && promoted < 10; j++) {
    if (words[j][0] && String(levels[j][0]).trim() === 'New') {
      voc.getRange(8 + j, 10).setValue('Reviewing');
      promoted++;
    }
  }
  return promoted;
}

function rollDiceRandomWords() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheets()[1];
  var voc = ss.getSheets()[2];
  var isMobile = String(dash.getRange('B33').getValue() || '').trim() === 'Done';

  var chkCol = isMobile ? 2 : 6;
  var wordCol = isMobile ? 3 : 7;
  var startRow = isMobile ? 34 : 16;
  var target = Number(dash.getRange(isMobile ? 'D9' : 'J8').getValue()) || 8;

  var doneCnt = 0;
  var kept = {};
  var slots = [];
  for (var i = 0; i < 10; i++) {
    var r = startRow + i;
    var w = String(dash.getRange(r, wordCol).getValue() || '').trim();
    var c = dash.getRange(r, chkCol).getValue() === true;
    if (w && c) doneCnt++;
  }
  var isPartial = doneCnt > 0 && doneCnt < target;
  for (var i2 = 0; i2 < 10; i2++) {
    var r2 = startRow + i2;
    var w2 = String(dash.getRange(r2, wordCol).getValue() || '').trim();
    var c2 = dash.getRange(r2, chkCol).getValue() === true;
    if (isPartial && w2 && c2) {
      kept[w2.toLowerCase()] = true;
    } else {
      slots.push(r2);
    }
  }

  var lastR = Math.max(8, voc.getLastRow());
  var rows = voc.getRange(8, 3, lastR - 7, 8).getValues();
  var poolA = [], poolB = [], poolC = [];
  rows.forEach(function (row) {
    var w = String(row[0] || '').trim();
    if (!w || kept[w.toLowerCase()]) return;
    var lvl = String(row[7] || '').trim();
    if (lvl === 'Reviewing') poolA.push(w);
    else if (lvl === 'New') poolB.push(w);
    else poolC.push(w);
  });

  var picked = _fisherYates(poolA).concat(_fisherYates(poolB), _fisherYates(poolC));
  slots.forEach(function (r3, idx) {
    dash.getRange(r3, chkCol).setValue(false);
    dash.getRange(r3, wordCol).setValue(idx < picked.length ? picked[idx] : '');
  });

  ss.toast(
    isPartial
      ? '🎲 Kept checked words & rolled new unchecked slots!'
      : '🎲 Rolled 10 random words to practice — click again for a new mix!',
    '🐾 Dyu Vocab',
    4
  );
}

function onEdit(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  var ss = e.source;
  if (sh.getIndex() !== 2) return;

  var isMobile = String(sh.getRange('B33').getValue() || '').trim() === 'Done';
  var r = e.range.getRow();
  var c = e.range.getColumn();
  var voc = ss.getSheets()[2];
  var curDt = sh.getRange(isMobile ? 'D8' : 'G8').getValue() || new Date();

  var chkCol = isMobile ? 2 : 6;
  var wordCol = isMobile ? 3 : 7;
  var startRow = isMobile ? 34 : 16;
  if (c === chkCol && r >= startRow && r < startRow + 10) {
    var word = String(sh.getRange(r, wordCol).getValue() || '').trim();
    if (!word) return;
    var checked = e.value === 'TRUE' || e.range.getValue() === true;
    var lastR = Math.max(8, voc.getLastRow());
    var words = voc.getRange(8, 3, lastR - 7, 1).getValues();
    for (var i = 0; i < words.length; i++) {
      if (String(words[i][0] || '').trim().toLowerCase() === word.toLowerCase()) {
        var vr = 8 + i;
        if (checked) {
          voc.getRange(vr, 10).setValue('Mastered');
          voc.getRange(vr, 11).setValue((Number(voc.getRange(vr, 11).getValue()) || 0) + 1);
          voc.getRange(vr, 15).setValue(curDt);
          var promo = _autoPromoteNewWords(voc);
          if (promo > 0) ss.toast('🌱 Batch complete! Promoted ' + promo + ' New word(s) to Reviewing!', '🐾 Dyu Vocab', 4);
        } else {
          voc.getRange(vr, 10).setValue('Reviewing');
        }
        break;
      }
    }
    return;
  }

  if (!isMobile && c === 2 && r >= 30 && r <= 35 && (e.value === 'TRUE' || e.range.getValue() === true)) {
    var wordSrs = String(sh.getRange(r, 3).getValue() || '').trim();
    if (!wordSrs) { e.range.setValue(false); return; }
    var lastR2 = Math.max(8, voc.getLastRow());
    var words2 = voc.getRange(8, 3, lastR2 - 7, 1).getValues();
    for (var j = 0; j < words2.length; j++) {
      if (String(words2[j][0] || '').trim().toLowerCase() === wordSrs.toLowerCase()) {
        var vr2 = 8 + j;
        var rev = (Number(voc.getRange(vr2, 11).getValue()) || 0) + 1;
        var curLvl = String(voc.getRange(vr2, 10).getValue() || '').trim();
        var nextLvl = curLvl === 'New' ? 'Reviewing' : (rev >= 3 ? 'Mastered' : 'Reviewing');
        voc.getRange(vr2, 10).setValue(nextLvl);
        voc.getRange(vr2, 11).setValue(rev);
        voc.getRange(vr2, 15).setValue(curDt);
        if (nextLvl === 'Mastered') _autoPromoteNewWords(voc);
        break;
      }
    }
    e.range.setValue(false);
    ss.toast('★ Review logged (+1) & next SRS date updated!', '🐾 Dyu Vocab', 3);
  }
}

function syncDashboardToVocab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheets()[1];
  var voc = ss.getSheets()[2];
  var isMobile = String(dash.getRange('B33').getValue() || '').trim() === 'Done';

  var curDt = dash.getRange(isMobile ? 'D8' : 'G8').getValue() || new Date();
  var lastR = Math.max(8, voc.getLastRow());
  var existing = voc.getRange(8, 3, lastR - 7, 1).getValues().map(function (x) { return String(x[0] || '').trim().toLowerCase(); });

  for (var i = 0; i < 10; i++) {
    var chk = dash.getRange(isMobile ? 34 + i : 16 + i, isMobile ? 2 : 6).getValue() === true;
    var word = String(dash.getRange(isMobile ? 34 + i : 16 + i, isMobile ? 3 : 7).getValue() || '').trim();
    if (!word) continue;
    var idx = existing.indexOf(word.toLowerCase());
    if (idx !== -1) {
      var vr = 8 + idx;
      voc.getRange(vr, 10).setValue(chk ? 'Mastered' : 'Reviewing');
      if (chk) {
        voc.getRange(vr, 15).setValue(curDt);
        if (Number(voc.getRange(vr, 11).getValue()) < 1) voc.getRange(vr, 11).setValue(1);
      }
    }
  }
  _autoPromoteNewWords(voc);
  ss.toast('💾 Saved today\'s progress to 📚 Vocab Bank!', '🐾 Dyu Vocab', 3);
}

function loadSelectedDateFromVocab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheets()[1];
  var voc = ss.getSheets()[2];
  var isMobile = String(dash.getRange('B33').getValue() || '').trim() === 'Done';

  var targetDt = dash.getRange(isMobile ? 'D8' : 'G8').getValue();
  if (!(targetDt instanceof Date)) return;
  var tz = ss.getSpreadsheetTimeZone();
  var key = Utilities.formatDate(targetDt, tz, 'yyyy-MM-dd');

  var lastR = Math.max(8, voc.getLastRow());
  var data = voc.getRange(8, 3, lastR - 7, 9).getValues();
  var slot = 0;
  for (var i = 0; i < data.length && slot < 10; i++) {
    var dt = data[i][6];
    if (data[i][0] && dt instanceof Date && Utilities.formatDate(dt, tz, 'yyyy-MM-dd') === key) {
      var rr = isMobile ? 34 + slot : 16 + slot;
      dash.getRange(rr, isMobile ? 2 : 6).setValue(data[i][7] === 'Mastered');
      dash.getRange(rr, isMobile ? 3 : 7).setValue(data[i][0]);
      slot++;
    }
  }
  while (slot < 10) {
    var rr2 = isMobile ? 34 + slot : 16 + slot;
    dash.getRange(rr2, isMobile ? 2 : 6).setValue(false);
    dash.getRange(rr2, isMobile ? 3 : 7).setValue('');
    slot++;
  }
  ss.toast('📅 Loaded entries for ' + key, '🐾 Dyu Vocab', 3);
}
