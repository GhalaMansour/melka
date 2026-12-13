/* ═══════════════════════════════════════════════════════════
   دعوة غلا ومحمد · حفظ الردود
   ورقتان: «ردود الدعوة» للرابط العام، و«الدعوات بالاسم»
   لمن أرسلتِ لهم رابطاً خاصاً — صفّ ينتظر ردّهم ثم يتعبّأ.
   ═══════════════════════════════════════════════════════════ */

// ⚠️ غيّري هذي الكلمة — مفتاحك أنتِ وماما، يفتح كل شيء
var ADMIN_KEY = 'CHANGE_ME';

/* أم العريس بلا مفتاح: روابطها تنتهي بـ ?side=g
   تجهّز دعواتها وترى معازيمها فقط، ولا ترى شيئاً من عندكم. */

// إشعار بكل رد على إيميلك؟ خليها false لو ما تبغين
var NOTIFY = true;

var FILE_NAME   = 'ردود دعوة غلا ومحمد';
var SHEET_NAME  = 'ردود الدعوة';
var INVITE_NAME = 'الدعوات بالاسم';
var PENDING     = 'بانتظار الرد';
var BRIDE       = 'أهل العروس';

// أقصى عدد مرافقين تختاره الضيفة من العدّاد (هي وهم = ٥)
var MAX_WITH    = 4;
var GROOM       = 'أهل العريس';
var TIME_FMT    = 'yyyy/MM/dd  hh:mm:ss am/pm';

/* ───── المداخل ───── */

function doPost(e) {
  var d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) {}
  return json_(save_(d));
}

function doGet(e) {
  var p = (e && e.parameter) || {};

  if (p.save) {
    return json_(save_({
      name: p.name, going: p.going === '1', wth: p.wth, num: p.num,
      sub: p.sub, inv: p.inv
    }));
  }
  /* الاسم لم يعد في الرابط: الصفحة تسأل عنه بالرمز.
     لا يكشف شيئاً سوى اسم من بيده الدعوة أصلاً. */
  if (p.who) {
    return json_(who_(p.who));
  }
  if (p.invite) {
    /* side=g دعوة من أم العريس — بلا مفتاح بطلب غلا */
    var who = (p.side === 'g') ? GROOM : side_(p.key);
    if (!who) return json_(keyMsg_());
    return json_(invite_(p.name, p.allow === '1', who, p.rid));
  }
  /* تسجيل أن الدعوة أُرسلت — نفس بوابة التجهيز */
  if (p.sent) {
    var sw = (p.side === 'g') ? GROOM : side_(p.key);
    if (!sw) return json_(keyMsg_());
    return json_(stamp_(p.sent, sw));
  }
  /* حذف صفّ الدعوة، والتراجع عنه — نفس بوابة التجهيز */
  if (p.drop) {
    var dw = (p.side === 'g') ? GROOM : side_(p.key);
    if (!dw) return json_(keyMsg_());
    return json_(drop_(p.drop, dw));
  }
  if (p.undrop) {
    var uw = (p.side === 'g') ? GROOM : side_(p.key);
    if (!uw) return json_(keyMsg_());
    return json_(undrop_(p.undrop, uw));
  }
  /* قائمة أم العريس: معازيمها وحدها، بلا مفتاح */
  if (p.glist) {
    var g = readAll_(GROOM);
    return json_({ ok: true, side: GROOM, all: false, rows: [],
                   invites: g.invites,
                   stats: stats_({ rows: [], invites: g.invites }), sheet: '' });
  }
  if (p.list) {
    if (!side_(p.list)) return json_(keyMsg_());
    var all = readAll_('');
    return json_({ ok: true, side: BRIDE, all: true,
                   rows: all.rows, invites: all.invites,
                   stats: stats_(all), sheet: sheetUrl_() });
  }
  return json_({ ok: true, msg: 'يعمل' });
}

/* حارس المفتاح: يرفض الافتراضي والقصير حتى لو نُسي تغييره.
   يُرجع الجهة صاحبة المفتاح، أو '' إن لم يكن مفتاحاً. */
function usable_(k) {
  return k && k !== 'CHANGE_ME' && String(k).length >= 6;
}
function side_(k) {
  k = String(k || '');
  if (!k) return '';
  return (usable_(ADMIN_KEY) && k === ADMIN_KEY) ? BRIDE : '';
}
function keyOk_(k) { return side_(k) !== ''; }

function keyMsg_() {
  if (!usable_(ADMIN_KEY)) {
    return { ok: false, msg: 'غيّري ADMIN_KEY في السكربت أولاً (٦ أحرف فأكثر)' };
  }
  return { ok: false, msg: 'مفتاح غير صحيح' };
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

/* نص الضيوف يُحفظ حرفياً: ما يبدأ بـ = + - @ تفسّره Sheets كصيغة. */
function safe_(t) {
  t = String(t == null ? '' : t);
  return /^[=+\-@\t\r]/.test(t) ? "'" + t : t;
}

function clean_(t, max) {
  return String(t == null ? '' : t).trim().replace(/\s+/g, ' ').slice(0, max);
}

/* ───── دعوة باسم ───── */

function who_(code) {
  code = String(code || '').trim().slice(0, 48);
  if (!/^[A-Za-z0-9_-]{6,48}$/.test(code)) return { ok: false };
  try {
    var v = invSheet_().getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][7] || '').trim() === code) {
        return { ok: true, name: String(v[i][1] || '').replace(/^'/, '') };
      }
    }
  } catch (err) {}
  return { ok: false };
}

/* صفّ بانتظار الرد ورمز دعوة خاص بهذا الشخص.
   الرمز هو ما يربط الرد بصفّه، فلا تختلط الأسماء المتشابهة.
   وأوّل حرف فيه يحمل إذن المرافقين: m يسمح، i لا يسمح —
   فلا يحتاج الرابط أن يحمل شيئاً غير الرمز. */
function invite_(rawName, allow, who, rid) {
  var name = clean_(rawName, 80);
  if (name.length < 2) return { ok: false, msg: 'الاسم ناقص' };
  who = (who === GROOM) ? GROOM : BRIDE;

  /* رمز العملية يأتي من الصفحة: ضغطة ثانية بعد انقطاع الشبكة
     تحمله نفسه، فنجد الصفّ ولا نُنشئ دعوة ثانية. وإن لم يصل
     رمز صالح وَلَّدناه هنا كما كان. */
  rid = String(rid || '').trim();
  var inv = (allow ? 'm' : 'i') +
            (/^[a-z0-9]{10,30}$/.test(rid)
              ? rid
              : Date.now().toString(36) + Math.random().toString(36).slice(2, 10));

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, msg: 'ازدحام، جرّب بعد ثانية' }; }
  try {
    var sh = invSheet_(), v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][7] || '').trim() === inv) {
        /* العملية نفسها وصلت مرتين: الصفّ موجود فلا يُكرَّر */
        return { ok: true, inv: inv, name: String(v[i][1] || name), repeat: true };
      }
    }
    sh.appendRow([new Date(), safe_(name), PENDING, '', '', '', '', inv, who, '']);
    SpreadsheetApp.flush();
  } catch (err) {
    return { ok: false, msg: 'ما انحفظ، جرّب مرة ثانية' };
  } finally {
    lock.releaseLock();
  }
  return { ok: true, inv: inv, name: name };
}

/* علامة الإرسال في الجدول لا في الجهاز: «تذكير» تبقى «تذكير»
   ولو فُتحت الصفحة من جوال آخر. تُكتب كل مرة، فتحمل آخر إرسال. */
function stamp_(code, who) {
  code = String(code || '').trim().slice(0, 48);
  if (!/^[A-Za-z0-9_-]{6,48}$/.test(code)) return { ok: false, msg: 'رمز غير صالح' };

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, msg: 'ازدحام، جرّب بعد ثانية' }; }
  try {
    var sh = invSheet_(), v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][7] || '').trim() === code) {
        /* أم العريس تسجّل لمعازيمها وحدهم، فلا تمسّ قائمة غلا */
        var g = String(v[i][8] || '').trim() || BRIDE;
        if (who === GROOM && g !== GROOM) return { ok: false, msg: 'ما لقينا الدعوة' };
        sh.getRange(i + 1, 10).setValue(new Date()).setNumberFormat(TIME_FMT);
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    return { ok: false, msg: 'ما لقينا الدعوة' };
  } catch (err) {
    return { ok: false, msg: 'ما انحفظ' };
  } finally {
    lock.releaseLock();
  }
}

/* ───── الحذف والتراجع ───── */

/* الصفّ المحذوف يُحفظ عند الخادم عشر دقائق، فالتراجع يُعيده
   كما كان: نفس الرمز ونفس الردّ، فيعود رابط الضيفة للعمل. */
var KEEP_MS = 600000;

function stash_() { return PropertiesService.getScriptProperties(); }

/* التاريخ لا ينجو من JSON، فنحفظه رقماً ونعيده تاريخاً */
function cell_(x)   { return (x instanceof Date) ? { d: x.getTime() } : x; }
function uncell_(x) { return (x && typeof x === 'object' && x.d) ? new Date(x.d) : x; }

function drop_(code, who) {
  code = String(code || '').trim().slice(0, 48);
  if (!/^[A-Za-z0-9_-]{6,48}$/.test(code)) return { ok: false, msg: 'رمز غير صالح' };

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, msg: 'ازدحام، جرّب بعد ثانية' }; }
  try {
    var sh = invSheet_(), v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][7] || '').trim() === code) {
        var g = String(v[i][8] || '').trim() || BRIDE;
        /* كلٌّ يحذف من قائمته: غلا لا تمسّ صفوف أم العريس من
           الصفحة، وأم العريس لا تمسّ صفوف غلا. والشيت يبقى
           ملك غلا تحذف منه ما شاءت بيدها. */
        if (g !== who) return { ok: false, msg: 'ما لقينا الدعوة' };
        var nm = String(v[i][1] || '');
        try {
          stash_().setProperty('del_' + code, JSON.stringify(
            { t: Date.now(), g: g, r: v[i].map(cell_) }));
        } catch (e1) {}
        sh.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { ok: true, gone: true, name: nm };
      }
    }
    return { ok: false, msg: 'ما لقينا الدعوة' };
  } catch (err) {
    return { ok: false, msg: 'ما انحذف، جرّب مرة ثانية' };
  } finally {
    lock.releaseLock();
  }
}

function undrop_(code, who) {
  code = String(code || '').trim().slice(0, 48);
  if (!/^[A-Za-z0-9_-]{6,48}$/.test(code)) return { ok: false, msg: 'رمز غير صالح' };

  var key = 'del_' + code, raw = null;
  try { raw = stash_().getProperty(key); } catch (e1) {}
  var box = null;
  if (raw) { try { box = JSON.parse(raw); } catch (e2) {} }
  if (!box || !box.r || (Date.now() - box.t) > KEEP_MS) {
    try { stash_().deleteProperty(key); } catch (e3) {}
    return { ok: false, msg: 'فات وقت التراجع' };
  }
  if (box.g !== who) return { ok: false, msg: 'ما لقينا الدعوة' };

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, msg: 'ازدحام، جرّب بعد ثانية' }; }
  try {
    var sh = invSheet_(), v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      /* رجع بطريق آخر: لا نُضاعفه */
      if (String(v[i][7] || '').trim() === code) {
        try { stash_().deleteProperty(key); } catch (e4) {}
        return { ok: true, done: true, back: true };
      }
    }
    sh.appendRow(box.r.map(uncell_));
    var n = sh.getLastRow();
    [6, 10].forEach(function (c) {
      try { sh.getRange(n, c).setNumberFormat(TIME_FMT); } catch (e5) {}
    });
    SpreadsheetApp.flush();
    try { stash_().deleteProperty(key); } catch (e6) {}
    return { ok: true, done: true };
  } catch (err) {
    return { ok: false, msg: 'ما رجع، جرّب مرة ثانية' };
  } finally {
    lock.releaseLock();
  }
}

/* ───── الحفظ ───── */

function save_(d) {
  d = d || {};
  var name = clean_(d.name, 80);
  if (name.length < 2) return { ok: false, msg: 'الاسم ناقص' };

  var sub = String(d.sub || '').trim().slice(0, 48);
  if (!/^[A-Za-z0-9_-]{6,48}$/.test(sub)) return { ok: false, msg: 'رمز الإرسال ناقص' };

  var inv = String(d.inv || '').trim().slice(0, 48);
  if (inv && !/^[A-Za-z0-9_-]{6,48}$/.test(inv)) inv = '';

  /* نوع صريح: نص "false" أو أي قيمة غريبة لا تُعدّ حضوراً */
  var going = (d.going === true || d.going === 1 || d.going === '1');
  var wth   = going ? clean_(d.wth, 300) : '';
  /* الإذن من الرمز نفسه لا من الطلب: رمز يبدأ بـ i دعوة منفردة،
     فأي مرافق يصل من خارج الصفحة يُهمَل. الرموز القديمة بلا
     هذه البادئة تبقى على حالها، والرابط العام يسمح. */
  var extra = 0;
  if (going && inv.charAt(0) !== 'i') {
    /* الصفحة ترسل رقماً من العدّاد؛ ونسخة قديمة قد ترسل أسماء. */
    var n = numOf_(d.num);
    if (n === null) extra = countNames_(wth);
    else { extra = n; wth = n ? String(n) : ''; }
  } else {
    wth = '';
  }
  var count = going ? 1 + extra : 0;

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, msg: 'ازدحام، جرّب بعد ثانية' }; }

  var saved = false;
  try {
    var sh   = inv ? invSheet_() : sheet_();
    var tok  = inv ? 6 : 5;              /* عمود رمز الإرسال */
    var vals = sh.getDataRange().getValues();

    /* نفس عملية الإرسال لو تكرّرت لسبب تقني: لا تُسجَّل مرتين. */
    for (var i = 1; i < vals.length; i++) {
      if (String(vals[i][tok] || '').trim() === sub) return { ok: true, repeat: true };
    }

    var filled = false, hasRow = false, keepName = '', keepSide = '';
    if (inv) {
      /* الاسم الذي كتبته غلا هو المعتمد، فلا يغيّره أحد من الرابط. */
      for (var j = 1; j < vals.length; j++) {
        if (String(vals[j][7] || '').trim() === inv) {
          hasRow   = true;
          keepName = String(vals[j][1] || '').trim();
          keepSide = String(vals[j][8] || '').trim();
          if (String(vals[j][2] || '').trim() === PENDING) {
            name = String(vals[j][1] || name);
            sh.getRange(j + 1, 3, 1, 5).setValues([[
              going ? 'حاضر' : 'معتذر', safe_(wth), count, new Date(), sub
            ]]);
            /* تنسيق صريح، لا منسوخ: نسخ تنسيق خانة أخرى قد
               يعيد تنسيقاً فارغاً فلا تعرض الخانة شيئاً. */
            try {
              sh.getRange(j + 1, 6).setNumberFormat(TIME_FMT);
            } catch (e2) {}
            filled = true;
          }
          break;   /* ردّت على هذه الدعوة من قبل: رأي جديد = صفّ جديد */
        }
      }
      /* رمز بلا صفّ: دعوة حُذفت، أو رمز مختلق. لا يُسجَّل شيء —
         وإلا عاد الرابط المحذوف يعمل تحت اسم يكتبه صاحبه. */
      if (!hasRow) return { ok: false, msg: 'هذه الدعوة لم تعد موجودة' };

      if (!filled) {
        /* رأي ثانٍ = صفّ جديد بطلب غلا، لكن باسم الضيفة وجهتها
           كما كتبتهما غلا في دعوتها، لا كما جاءا في الطلب. */
        if (keepName) name = keepName;
        sh.appendRow([new Date(), safe_(name), going ? 'حاضر' : 'معتذر',
                      safe_(wth), count, new Date(), sub, inv,
                      (hasRow && keepSide) || BRIDE, '']);
      }
    } else {
      sh.appendRow([new Date(), safe_(name), going ? 'حاضر' : 'معتذر', safe_(wth), count, sub]);
    }

    SpreadsheetApp.flush();   /* تثبيت الكتابة قبل تحرير القفل */
    saved = true;
  } catch (err) {
    return { ok: false, msg: 'ما انحفظ، جرّب مرة ثانية' };
  } finally {
    lock.releaseLock();
  }

  /* الإشعار بعد تحرير القفل: إرسال البريد يستغرق وقتاً،
     ولا يصح أن يعطّل ردود بقية الضيوف. وفشله لا يمسّ الصف المحفوظ. */
  if (saved) notify_(name, going, wth, count);
  return { ok: true };
}

/* رقم العدّاد: صفر فأكثر، مقصوص على الحدّ مهما وصل من الطلب.
   وغير الرقم يعني أن الصفحة لم ترسل عدّاداً أصلاً. */
function numOf_(v) {
  if (v === null || v === undefined || v === '') return null;
  var s = String(v).trim();
  if (!/^[0-9]{1,2}$/.test(s)) return null;
  return Math.min(parseInt(s, 10), MAX_WITH);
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
      if (wth) body += 'المرافقون: ' + wth + '\n';
    }
    var s = stats_();
    body += '\nالردود: ' + s.total + '  ·  بانتظار الرد: ' + s.pending + '\n' + sheetUrl_();

    MailApp.sendEmail(to, 'رد جديد على الدعوة — ' + name, body);
  } catch (err) {}
}

/* ───── الجدول ───── */

function book_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SS_ID');

  /* جدول واحد للأبد: إذا كانت الهوية محفوظة وتعذّر فتحها فهذا خطأ
     مؤقت، لا سبب لإنشاء ملف جديد تتوزّع عليه الردود. */
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.create(FILE_NAME);
  props.setProperty('SS_ID', ss.getId());
  return ss;
}

function head_(sh, cols, hide) {
  if (sh.getLastRow() !== 0) return sh;
  sh.appendRow(cols);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, cols.length)
    .setFontWeight('bold').setBackground('#F6E7D0').setFontColor('#655723');
  sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 200); sh.setColumnWidth(4, 280);
  try { sh.hideColumns(hide[0], hide[1]); } catch (err) {}
  try { sh.setRightToLeft(true); } catch (err) {}
  return sh;
}

function sheet_() {
  var ss = book_();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  return head_(sh, ['الوقت', 'الاسم', 'الحالة', 'المرافقون', 'العدد', 'رمز الإرسال'], [6, 1]);
}

function invSheet_() {
  var ss = book_();
  var sh = ss.getSheetByName(INVITE_NAME) || ss.insertSheet(INVITE_NAME);
  sh = head_(sh, ['وقت الدعوة', 'الاسم', 'الحالة', 'المرافقون', 'العدد',
                  'وقت الرد', 'رمز الإرسال', 'رمز الدعوة', 'الجهة',
                  'وقت الإرسال'], [7, 2]);
  /* أوراق أُنشئت قبل عمود الجهة أو قبل عمود وقت الإرسال */
  [['I1', 'الجهة'], ['J1', 'وقت الإرسال']].forEach(function (c) {
    if (!String(sh.getRange(c[0]).getValue() || '').trim()) {
      sh.getRange(c[0]).setValue(c[1])
        .setFontWeight('bold').setBackground('#F6E7D0').setFontColor('#655723');
    }
  });
  /* «وقت الرد» و«وقت الإرسال» يُكتبان في خانات فارغة،
     فنثبّت تنسيق العمودين مرة واحدة. */
  try {
    ['F2:F', 'J2:J'].forEach(function (a) {
      var r = sh.getRange(a);
      if (r.getNumberFormat() !== TIME_FMT) r.setNumberFormat(TIME_FMT);
    });
  } catch (err) {}
  return sh;
}

function sheetUrl_() {
  try { return book_().getUrl(); } catch (err) { return ''; }
}

function rows_(sh, timeCol, only) {
  var v = sh.getDataRange().getValues(), out = [], tz = Session.getScriptTimeZone();
  var fmt = function (d) {
    return d ? Utilities.formatDate(new Date(d), tz, 'dd/MM · HH:mm') : '';
  };
  for (var i = 1; i < v.length; i++) {
    if (!v[i][1]) continue;
    /* صفوف قديمة بلا جهة هي من أهل العروس */
    var g = timeCol ? (String(v[i][8] || '').trim() || BRIDE) : BRIDE;
    if (only && g !== only) continue;
    out.push({
      t: fmt(v[i][timeCol]),
      it: timeCol ? fmt(v[i][0]) : '',
      n: String(v[i][1]),
      s: String(v[i][2]),
      w: String(v[i][3] || ''),
      c: Number(v[i][4]) || 0,
      k: timeCol ? String(v[i][7] || '') : '',
      x: timeCol ? fmt(v[i][9]) : '',
      g: g
    });
  }
  return out.reverse();
}

function readAll_(only) {
  return {
    rows:    only ? [] : rows_(sheet_(), 0),
    invites: rows_(invSheet_(), 5, only || '')
  };
}

function stats_(all) {
  /* عدّ الردود فقط — لا إجمالي حضور تلقائي.
     جمع المرافقين عبر الردود قد يحسب الشخص مرتين،
     فالمراجعة والاعتماد لغلا وحدها. */
  all = all || readAll_();
  var r = all.rows.concat(all.invites), yes = 0, no = 0, wait = 0;
  for (var i = 0; i < r.length; i++) {
    if (r[i].s === 'حاضر') yes++;
    else if (r[i].s === PENDING) wait++;
    else no++;
  }
  var bride = 0, groom = 0;
  for (var j = 0; j < all.invites.length; j++) {
    if (all.invites[j].g === GROOM) groom++; else bride++;
  }
  return { yes: yes, no: no, pending: wait, total: yes + no,
           invited: all.invites.length, bride: bride, groom: groom };
}
