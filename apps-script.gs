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
    return json_(save_({ name: p.name, going: p.going === '1', wth: p.wth, sub: p.sub }));
  }
  if (p.list) {
    /* حارس: ما دام المفتاح على قيمته الافتراضية أو قصيرًا، لا نكشف
       أسماء الضيوف لأحد — حتى لو نُسي تغييره. */
    if (ADMIN_KEY === 'CHANGE_ME' || String(ADMIN_KEY).length < 6) {
      return json_({ ok: false, msg: 'غيّري ADMIN_KEY في السكربت أولًا (٦ أحرف فأكثر)' });
    }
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

/* نص الضيوف يُحفظ حرفيًا: ما يبدأ بـ = + - @ تفسّره Sheets كصيغة. */
function safe_(t) {
  t = String(t == null ? '' : t);
  return /^[=+\-@\t\r]/.test(t) ? "'" + t : t;
}

function save_(d) {
  d = d || {};
  var name = String(d.name || '').trim().replace(/\s+/g, ' ').slice(0, 80);
  if (name.length < 2) return { ok: false, msg: 'الاسم ناقص' };

  var sub = String(d.sub || '').trim().slice(0, 48);
  if (!/^[A-Za-z0-9_-]{6,48}$/.test(sub)) return { ok: false, msg: 'رمز الإرسال ناقص' };

  /* نوع صريح: نص "false" أو أي قيمة غريبة لا تُعدّ حضورًا */
  var going = (d.going === true || d.going === 1 || d.going === '1');
  var wth   = going ? String(d.wth || '').trim().slice(0, 300) : '';
  var count = going ? 1 + countNames_(wth) : 0;

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, msg: 'ازدحام، جرّب بعد ثانية' }; }

  var saved = false;
  try {
    var sh = sheet_();
    var vals = sh.getDataRange().getValues();
    /* سجلّ ردود فقط: كل إرسال صفّ جديد، بلا حذف ولا استبدال ولا دمج.
       الاستثناء الوحيد: نفس عملية الإرسال لو تكرّرت لسبب تقني
       (انقطع النت قبل وصول التأكيد فأعادت الصفحة المحاولة)
       نتعرّف عليها برمزها ولا نسجّلها مرتين. */
    if (sub) {
      for (var i = 1; i < vals.length; i++) {
        if (String(vals[i][5] || '').trim() === sub) {
          return { ok: true, repeat: true };
        }
      }
    }

    sh.appendRow([new Date(), safe_(name), going ? 'حاضر' : 'معتذر', safe_(wth), count, sub]);
    SpreadsheetApp.flush();   /* تثبيت الكتابة قبل تحرير القفل */
    saved = true;
  } catch (err) {
    return { ok: false, msg: 'ما انحفظ، جرّب مرة ثانية' };
  } finally {
    lock.releaseLock();
  }

  /* الإشعار بعد تحرير القفل: إرسال البريد يستغرق وقتًا،
     ولا يصح أن يعطّل ردود بقية الضيوف. وفشله لا يمسّ الصف المحفوظ. */
  if (saved) notify_(name, going, wth, count);
  return { ok: true };
}

function countNames_(s) {
  if (!s) return 0;
  return s.split(/[،,\n]+|\s+و\s+/)
          .map(function (x) { return x.trim(); })
          .filter(function (x) { return x.length > 1; }).length;
}

/* ───── الإشعار ───── */

function notify_(name, going, wth, count) {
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
    body += '\nعدد الردود الآن: ' + stats_().total + '\n' + sheetUrl_();

    MailApp.sendEmail(to, 'رد جديد على الدعوة — ' + name, body);
  } catch (err) {}
}

/* ───── الجدول ───── */

function sheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SS_ID');
  var ss = null;

  /* جدول واحد للأبد: إذا كانت الهوية محفوظة وتعذّر فتحها فهذا خطأ
     مؤقت، لا سبب لإنشاء ملف جديد تتوزّع عليه الردود. */
  if (id) {
    ss = SpreadsheetApp.openById(id);   /* يرمي خطأً واضحًا عند الفشل */
  } else {
    ss = SpreadsheetApp.create(FILE_NAME);
    props.setProperty('SS_ID', ss.getId());
  }

  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

  if (sh.getLastRow() === 0) {
    sh.appendRow(['الوقت', 'الاسم', 'الحالة', 'المرافقون', 'العدد', 'رمز الإرسال']);
    sh.setFrozenRows(1);
    sh.getRange('A1:F1').setFontWeight('bold').setBackground('#F6E7D0').setFontColor('#655723');
    sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 200); sh.setColumnWidth(4, 280);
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
      c: Number(v[i][4]) || 0
    });
  }
  return out.reverse();
}

function stats_() {
  /* عدّ الردود فقط — لا إجمالي حضور تلقائي.
     جمع المرافقين عبر الردود قد يحسب الشخص مرتين،
     فالمراجعة والاعتماد لغلا وحدها. */
  var r = readAll_(), yes = 0, no = 0;
  for (var i = 0; i < r.length; i++) {
    if (r[i].s === 'حاضر') yes++; else no++;
  }
  return { yes: yes, no: no, total: r.length };
}
