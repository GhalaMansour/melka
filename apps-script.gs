/* ═══════════════════════════════════════════════════════════
   دعوة غلا ومحمد · حفظ الردود
   يستقبل الردود من الصفحة ويحفظها بجدول Google، ويرسل لك إشعار
   ═══════════════════════════════════════════════════════════ */

// ⚠️ غيّري هذي الكلمة — هي مفتاح صفحة «من جاي»
var ADMIN_KEY = 'CHANGE_ME';

// إشعار بكل رد على إيميلك؟ خليها false لو ما تبغين
var NOTIFY = true;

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
    return json_(save_({ name: p.name, going: p.going === '1', wth: p.wth, rid: p.rid }));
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

  var rid   = String(d.rid || '').trim().slice(0, 40);
  var going = !!d.going;
  var wth   = going ? String(d.wth || '').trim().slice(0, 300) : '';
  var count = going ? 1 + countNames_(wth) : 0;

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, msg: 'ازدحام، جرّب بعد ثانية' }; }

  try {
    var sh = sheet_();
    var vals = sh.getDataRange().getValues();
    /* لا نستبدل أي رد أبدًا — كل رد صفّ جديد.
       ونعلّم التكرار حتى تراجعه غلا بنفسها. */
    var sameDev = 0, otherDev = 0;
    for (var i = 1; i < vals.length; i++) {
      if (String(vals[i][1] || '').trim() !== name) continue;
      if (rid && String(vals[i][5] || '').trim() === rid) sameDev++;
      else otherDev++;
    }

    var note = '';
    if (sameDev)      note = 'تعديل من نفس الجهاز — الأحدث هو المعتمد';
    else if (otherDev) note = 'اسم مكرر من جهاز آخر — راجعيه';

    sh.appendRow([new Date(), name, going ? 'حاضر' : 'معتذر', wth, count, rid, note]);

    if (note) {
      try {
        sh.getRange(sh.getLastRow(), 1, 1, 7)
          .setBackground(sameDev ? '#FFF4D6' : '#FBE3E0');
      } catch (err) {}
    }

    notify_(name, going, wth, count, note);
    return { ok: true, dup: note };
  } catch (err) {
    return { ok: false, msg: 'ما انحفظ، جرّب مرة ثانية' };
  } finally {
    lock.releaseLock();
  }
}

function countNames_(s) {
  if (!s) return 0;
  return s.split(/[،,\n]+|\s+و\s+/)
          .map(function (x) { return x.trim(); })
          .filter(function (x) { return x.length > 1; }).length;
}

/* ───── الإشعار ───── */

function notify_(name, going, wth, count, note) {
  if (!NOTIFY) return;
  try {
    var to = Session.getEffectiveUser().getEmail();
    if (!to) return;
    var st = going ? 'أكّد الحضور ✅' : 'اعتذر';
    var body = name + ' ' + st + '\n';
    if (going) {
      body += 'العدد: ' + count + '\n';
      if (wth) body += 'ومعه: ' + wth + '\n';
    }
    if (note) body += '⚠ ' + note + '\n';
    body += '\nالمجموع المؤكد الآن: ' + stats_().heads + ' شخص\n' + sheetUrl_();

    MailApp.sendEmail(to, 'رد جديد على الدعوة — ' + name, body);
  } catch (err) {}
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
    sh.appendRow(['الوقت', 'الاسم', 'الحالة', 'المرافقون', 'العدد', 'معرّف', 'ملاحظة']);
    sh.setFrozenRows(1);
    sh.getRange('A1:G1').setFontWeight('bold').setBackground('#F6E7D0').setFontColor('#655723');
    sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 200); sh.setColumnWidth(4, 280); sh.setColumnWidth(7, 260);
    try { sh.hideColumns(6); } catch (err) {}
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
      w: String(v[i][3] || ''),
      c: Number(v[i][4]) || 0,
      d: String(v[i][6] || '')
    });
  }
  return out.reverse();
}

function stats_() {
  /* readAll_ يرجع الأحدث أولًا. نحسب أحدث رد لكل اسم فقط،
     حتى لا يضخّم التكرار العدد — والتكرارات تُعدّ على حدة لتراجعيها. */
  var r = readAll_(), seen = {}, yes = 0, no = 0, heads = 0, dups = 0;
  for (var i = 0; i < r.length; i++) {
    var k = String(r[i].n || '').trim();
    if (seen[k]) { dups++; continue; }
    seen[k] = true;
    if (r[i].s === 'حاضر') { yes++; heads += r[i].c; } else { no++; }
  }
  return { yes: yes, no: no, heads: heads, total: r.length, dups: dups };
}
