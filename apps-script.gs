/* ═══════════════════════════════════════════════════════════
   دعوة غلا ومحمد · حفظ الردود
   هذا السكربت يستقبل الردود من الصفحة ويحفظها بجدول Google
   ═══════════════════════════════════════════════════════════ */

// ⚠️ غيّري هذي الكلمة لأي شي تختارينه — هي مفتاح صفحة القائمة
var ADMIN_KEY = 'CHANGE_ME';

var FILE_NAME  = 'ردود دعوة غلا ومحمد';
var SHEET_NAME = 'ردود الدعوة';

/* ───── المداخل ───── */

function doPost(e) {
  var d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) {}
  return json_(save_(d));
}

function doGet(e) {
  var p = (e && e.parameter) || {};

  if (p.save) {
    return json_(save_({ name: p.name, going: p.going === '1', count: p.count }));
  }
  if (p.list) {
    if (String(p.list) !== ADMIN_KEY) return json_({ ok: false, msg: 'مفتاح غير صحيح' });
    return json_({ ok: true, rows: readAll_(), stats: stats_(), sheet: sheetUrl_() });
  }
  return json_({ ok: true, msg: 'يعمل' });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ───── الحفظ ───── */

function save_(d) {
  d = d || {};
  var name = String(d.name || '').trim().replace(/\s+/g, ' ').slice(0, 80);
  if (name.length < 2) return { ok: false, msg: 'الاسم ناقص' };

  var going = !!d.going;
  var count = going ? Math.max(1, Math.min(15, parseInt(d.count, 10) || 1)) : 0;

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, msg: 'ازدحام، جرّب بعد ثانية' }; }

  try {
    var sh = sheet_();
    var vals = sh.getDataRange().getValues();
    var row = [new Date(), name, going ? 'حاضر' : 'معتذر', count];

    for (var i = 1; i < vals.length; i++) {
      if (String(vals[i][1]).trim() === name) {
        sh.getRange(i + 1, 1, 1, 4).setValues([row]);
        return { ok: true, updated: true };
      }
    }
    sh.appendRow(row);
    return { ok: true };
  } catch (err) {
    return { ok: false, msg: 'ما انحفظ، جرّب مرة ثانية' };
  } finally {
    lock.releaseLock();
  }
}

/* ───── الجدول ───── */

function sheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SS_ID');
  var ss = null;

  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create(FILE_NAME); props.setProperty('SS_ID', ss.getId()); }

  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

  if (sh.getLastRow() === 0) {
    sh.appendRow(['الوقت', 'الاسم', 'الحالة', 'عدد الحضور']);
    sh.setFrozenRows(1);
    sh.getRange('A1:D1').setFontWeight('bold').setBackground('#F6E7D0').setFontColor('#655723');
    sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 220);
    try { sh.setRightToLeft(true); } catch (err) {}
  }
  return sh;
}

function sheetUrl_() {
  try { return sheet_().getParent().getUrl(); } catch (err) { return ''; }
}

function readAll_() {
  var v = sheet_().getDataRange().getValues(), out = [], tz = Session.getScriptTimeZone();
  for (var i = 1; i < v.length; i++) {
    if (!v[i][1]) continue;
    out.push({
      t: v[i][0] ? Utilities.formatDate(new Date(v[i][0]), tz, 'dd/MM · HH:mm') : '',
      n: String(v[i][1]),
      s: String(v[i][2]),
      c: Number(v[i][3]) || 0
    });
  }
  return out.reverse();
}

function stats_() {
  var r = readAll_(), yes = 0, no = 0, heads = 0;
  for (var i = 0; i < r.length; i++) {
    if (r[i].s === 'حاضر') { yes++; heads += r[i].c; } else { no++; }
  }
  return { yes: yes, no: no, heads: heads, total: r.length };
}
