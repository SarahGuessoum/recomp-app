/**
 * Recomp Logbook – Google Sheet connector
 * Paste this whole file into Extensions > Apps Script of your Google Sheet,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Run setup() in the editor first; use the generated private access key in the app.
 */
var TABS = {
  Daily: ['Date', 'Plan day', 'Session', 'Done', 'Sets', 'Volume kg', 'kcal', 'Protein g', 'Carbs g', 'Fat g', 'Sleep h', 'Weight kg', 'Waist cm', 'Chest cm', 'Bicep cm', 'Note'],
  Sets: ['Date', 'Plan day', 'Session', 'Exercise', 'Set', 'kg', 'Reps', 'Reps left'],
  Food: ['Date', 'Time', 'Item', 'kcal', 'Protein g', 'Carbs g', 'Fat g'],
  _store: ['Key', 'JSON', 'Updated']
};

function doGet() {
  return json_({ok:false, error:'Authenticated POST required'});
}

function doPost(e) {
  var lock;
  try {
    var p = JSON.parse(e.postData.contents);
    var props = PropertiesService.getScriptProperties();
    var token = props.getProperty('RECOMP_TOKEN');
    if (!token || typeof p.token !== 'string' || p.token !== token) {
      return json_({ok:false, error:'Unauthorized'});
    }
    var id = props.getProperty('RECOMP_SHEET_ID');
    if (!id) return json_({ok:false, error:'Run setup first'});
    if (p.action === 'ping') return json_({ok:true, app:'Recomp Logbook', version:4});
    if (p.action !== 'all' && p.action !== 'save') return json_({ok:false, error:'Invalid action'});
    lock = LockService.getScriptLock();
    lock.waitLock(25000);
    var ss = SpreadsheetApp.openById(id);
    ensureTabs_(ss);
    if (p.action === 'all') return json_(readAll_(ss));
    var list = p.days || [];
    if (!Array.isArray(list) || list.length > 15 || list.some(function(d) {
      return !d || !/^\d{4}-\d{2}-\d{2}$/.test(d.date) || !d.raw;
    })) return json_({ok:false,error:'Invalid days'});
    if (p.settings) putStore_(ss, 'settings', p.settings);
    for (var i = 0; i < list.length; i++) writeDay_(ss, list[i]);
    SpreadsheetApp.flush();
    return json_({ok:true, saved:list.length});
  } catch (err) {
    return json_({ok:false,error:'Request failed'});
  } finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

/** Run in the Sheet's Apps Script editor. Copy the private key from Execution log. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Run setup from the Sheet-bound Apps Script editor.');
  var props = PropertiesService.getScriptProperties();
  props.setProperty('RECOMP_SHEET_ID', ss.getId());
  if (!props.getProperty('RECOMP_TOKEN')) {
    props.setProperty('RECOMP_TOKEN', (Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,''));
  }
  ensureTabs_(ss);
  console.log('Private access key: ' + props.getProperty('RECOMP_TOKEN'));
}

function writeDay_(ss, p) {
  putStore_(ss, 'd' + p.date, p.raw || {});
  replaceRows_(ss, 'Daily', p.date, p.daily ? [p.daily] : [], [{ column: 1 }]);
  replaceRows_(ss, 'Sets', p.date, p.sets || [], [{ column: 1 }, { column: 4 }, { column: 5 }]);
  replaceRows_(ss, 'Food', p.date, p.food || [], [{ column: 1 }, { column: 2 }]);
}

function replaceRows_(ss, name, date, rows, sortSpec) {
  var sh = ss.getSheetByName(name);
  var tz = ss.getSpreadsheetTimeZone();
  var last = sh.getLastRow();
  if (last > 1) {
    var vals = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = vals.length - 1; i >= 0; i--) {
      if (key_(vals[i][0], tz) === date) sh.deleteRow(i + 2);
    }
  }
  if (rows.length) {
    var width = TABS[name].length;
    var data = rows.map(function (r) {
      var row = [toDate_(r[0], tz)].concat(r.slice(1).map(function(v) { return typeof v === 'string' && /^[=+@-]/.test(v) ? "'" + v : v; }));
      while (row.length < width) row.push('');
      return row.slice(0, width);
    });
    sh.getRange(sh.getLastRow() + 1, 1, data.length, width).setValues(data);
  }
  var n = sh.getLastRow();
  if (n > 2) sh.getRange(2, 1, n - 1, TABS[name].length).sort(sortSpec);
  sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).setNumberFormat('ddd d mmm yyyy');
}

function putStore_(ss, k, obj) {
  var sh = ss.getSheetByName('_store');
  var last = sh.getLastRow();
  var text = JSON.stringify(obj);
  if (last > 1) {
    var keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === k) {
        sh.getRange(i + 2, 2, 1, 2).setValues([[text, new Date()]]);
        return;
      }
    }
  }
  sh.appendRow([k, text, new Date()]);
}

function readAll_(ss) {
  ensureTabs_(ss);
  var sh = ss.getSheetByName('_store');
  var out = { ok: true, settings: null, days: {} };
  var last = sh.getLastRow();
  if (last < 2) return out;
  var vals = sh.getRange(2, 1, last - 1, 2).getValues();
  vals.forEach(function (r) {
    var k = String(r[0]);
    try {
      var v = JSON.parse(r[1]);
      if (k === 'settings') out.settings = v;
      else if (k.charAt(0) === 'd') out.days[k.slice(1)] = v;
    } catch (e) {}
  });
  return out;
}

function ensureTabs_(ss) {
  Object.keys(TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) {
      var blank = ss.getSheetByName('Sheet1');
      if (blank && blank.getLastRow() === 0 && name === 'Daily') { blank.setName(name); sh = blank; }
      else sh = ss.insertSheet(name);
      sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
      if (name === '_store') sh.hideSheet();
    }
  });
}

function key_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return String(v);
}
function toDate_(s, tz) {
  return /^\d{4}-\d{2}-\d{2}$/.test(String(s)) ? Utilities.parseDate(String(s), tz, 'yyyy-MM-dd') : s;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
