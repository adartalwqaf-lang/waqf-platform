/**
 * منصة إدارة الأوقاف — خدمة Google للجمعية
 * 1) حفظ سندات القبض والمرفقات في Google Drive برابط يُفتح على الويب.
 * 2) إرسال نسخة احتياطية كاملة إلى بريد الجمعية كل أسبوع، وحفظ نسخة منها في Drive.
 * لا تعدّل شيئًا في هذا الملف.
 */
var PROJECT = 'waqf-laith';
var API_KEY = 'AIzaSyAic1Fp1TTVlvU5rrbaocx_yKcjzpzAhgU';
var OWNERS = ['adartalwqaf@gmail.com'];
var PLATFORM = 'https://adartalwqaf-lang.github.io/waqf-platform/';
var COLS = ['waqfs', 'units', 'tenants', 'contracts', 'payments', 'expenses', 'msgs', 'imports', 'roles', 'members', 'invites', 'access', 'issued', 'follows', 'audit', 'maint', 'budgets', 'files'];
var NAMES = { waqfs: 'الأوقاف', units: 'الوحدات', tenants: 'المستأجرون', contracts: 'العقود', payments: 'سندات القبض', expenses: 'المصروفات', follows: 'متابعات التحصيل', maint: 'بلاغات الصيانة' };
var FOLDER_FILES = 'منصة الأوقاف — السندات والمرفقات';
var FOLDER_BACKUPS = 'منصة الأوقاف — النسخ الاحتياطية';
var KEEP_BACKUPS = 12;
var DOCS = 'https://firestore.googleapis.com/v1/projects/' + PROJECT + '/databases/(default)/documents/';

/* ===== التشغيل لأول مرة: اختر setup ثم اضغط «تشغيل» ===== */
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'weeklyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('weeklyBackup').timeBased().everyWeeks(1).onWeekDay(ScriptApp.WeekDay.THURSDAY).atHour(21).create();
  folder_(FOLDER_FILES);
  weeklyBackup();
  Logger.log('تم: النسخة الاحتياطية الأولى أُرسلت إلى بريدك، والإرسال الأسبوعي مفعّل كل خميس مساءً.');
}

/* ===== النسخة الاحتياطية الأسبوعية ===== */
function weeklyBackup() {
  var data = {}, counts = [];
  COLS.forEach(function (c) { data[c] = listCol_(c); });
  var cfgDoc = getDoc_('config', 'main');
  var cfg = cfgDoc || {};
  var at = new Date();
  var snap = { type: 'waqf-backup', v: 1, at: at.toISOString(), org: cfg.org || '', by: null, cfg: cfg, data: data, auto: 'weekly-email' };
  var day = Utilities.formatDate(at, 'Asia/Riyadh', 'yyyy-MM-dd');
  var name = 'نسخة احتياطية - منصة الأوقاف - ' + day + '.json';
  var blob = Utilities.newBlob(JSON.stringify(snap), 'application/json', name);
  Object.keys(NAMES).forEach(function (c) { counts.push(NAMES[c] + ': ' + (data[c] || []).length); });
  var f = folder_(FOLDER_BACKUPS);
  f.createFile(blob.copyBlob().setName(name));
  var old = [], it = f.getFiles();
  while (it.hasNext()) old.push(it.next());
  old.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  old.slice(KEEP_BACKUPS).forEach(function (x) { x.setTrashed(true); });
  var me = Session.getEffectiveUser().getEmail();
  var body = 'السلام عليكم ورحمة الله وبركاته،\n\n' +
    'مرفق النسخة الاحتياطية الأسبوعية لمنصة إدارة الأوقاف' + (cfg.org ? ' — ' + cfg.org : '') + '.\n\n' +
    'تاريخ النسخة: ' + Utilities.formatDate(at, 'Asia/Riyadh', 'dd/MM/yyyy — HH:mm') + '\n' +
    'محتواها: ' + counts.join('، ') + '\n\n' +
    'للاستعادة عند الحاجة: افتح المنصة ← الإعدادات والصلاحيات ← النسخ الاحتياطي ← «استعادة من ملف»، واختر الملف المرفق.\n' +
    'وتُحفظ نسخة من كل أسبوع أيضًا في Google Drive في مجلد «' + FOLDER_BACKUPS + '».\n\n' +
    'رابط المنصة: ' + PLATFORM + '\n\n— رسالة آلية من منصة إدارة الأوقاف';
  MailApp.sendEmail({ to: me, subject: 'النسخة الاحتياطية الأسبوعية — منصة إدارة الأوقاف — ' + day, body: body, attachments: [blob], name: 'منصة إدارة الأوقاف' });
}

/* ===== استقبال الملفات من المنصة ===== */
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents);
    var u = verify_(q.token);
    if (q.action === 'upload') out = upload_(q, u);
    else if (q.action === 'delete') out = remove_(q);
    else if (q.action === 'ping') out = { ok: true };
    else throw new Error('bad_action');
  } catch (err) {
    out = { error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, service: 'waqf-files' })).setMimeType(ContentService.MimeType.JSON);
}
function upload_(q, u) {
  var type = String(q.type || '');
  if (!/^(application\/pdf|image\/)/.test(type)) throw new Error('bad_type');
  var bytes = Utilities.base64Decode(String(q.data || ''));
  if (!bytes.length || bytes.length > 16 * 1024 * 1024) throw new Error('bad_size');
  var name = String(q.name || 'ملف').replace(/[\\\/:*?"<>|]+/g, '-').slice(0, 120);
  var file = folder_(FOLDER_FILES).createFile(Utilities.newBlob(bytes, type, name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  file.setDescription('رُفع من منصة إدارة الأوقاف بواسطة ' + u.email);
  return { id: file.getId(), url: 'https://drive.google.com/file/d/' + file.getId() + '/view', sizeBytes: bytes.length, contentType: type };
}
function remove_(q) {
  var file = DriveApp.getFileById(String(q.id || ''));
  var inFolder = false, ps = file.getParents();
  while (ps.hasNext()) if (ps.next().getName() === FOLDER_FILES) inFolder = true;
  if (!inFolder) throw new Error('not_ours');
  file.setTrashed(true);
  return { ok: true };
}

/* ===== التحقق من أن الطلب من موظف في المنصة ===== */
function verify_(token) {
  if (!token) throw new Error('no_token');
  var r = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + API_KEY, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify({ idToken: token }), muteHttpExceptions: true
  });
  var j = JSON.parse(r.getContentText() || '{}');
  var u = j.users && j.users[0];
  if (!u || !u.email || u.emailVerified !== true) throw new Error('not_signed_in');
  var email = String(u.email).toLowerCase();
  if (OWNERS.indexOf(email) >= 0) return { email: email, uid: u.localId };
  var inv = getDoc_('invites', email), rol = getDoc_('roles', u.localId);
  if ((inv && inv.off !== true) || (rol && rol.off !== true)) return { email: email, uid: u.localId };
  throw new Error('not_staff');
}

/* ===== قراءة قاعدة البيانات ===== */
function headers_() { return { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }; }
function getDoc_(col, id) {
  var r = UrlFetchApp.fetch(DOCS + col + '/' + encodeURIComponent(id), { headers: headers_(), muteHttpExceptions: true });
  if (r.getResponseCode() === 404) return null;
  if (r.getResponseCode() !== 200) throw new Error('db_' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
  return fromFields_(JSON.parse(r.getContentText()).fields || {});
}
function listCol_(col) {
  var out = [], tok = '';
  do {
    var r = UrlFetchApp.fetch(DOCS + col + '?pageSize=300' + (tok ? '&pageToken=' + encodeURIComponent(tok) : ''), { headers: headers_(), muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('db_' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
    var j = JSON.parse(r.getContentText());
    (j.documents || []).forEach(function (d) {
      var o = fromFields_(d.fields || {});
      o.id = decodeURIComponent(d.name.split('/').pop());
      out.push(o);
    });
    tok = j.nextPageToken || '';
  } while (tok);
  return out;
}
function fromFields_(f) { var o = {}; Object.keys(f).forEach(function (k) { o[k] = val_(f[k]); }); return unwrap_(o); }
function val_(v) {
  if ('stringValue' in v) return v.stringValue;
  if ('integerValue' in v) return Number(v.integerValue);
  if ('doubleValue' in v) return Number(v.doubleValue);
  if ('booleanValue' in v) return v.booleanValue;
  if ('nullValue' in v) return null;
  if ('timestampValue' in v) return v.timestampValue;
  if ('arrayValue' in v) return (v.arrayValue.values || []).map(val_);
  if ('mapValue' in v) return fromFields_(v.mapValue.fields || {});
  if ('referenceValue' in v) return v.referenceValue;
  if ('geoPointValue' in v) return v.geoPointValue;
  if ('bytesValue' in v) return v.bytesValue;
  return null;
}
function unwrap_(v) {
  if (Array.isArray(v)) return v.map(unwrap_);
  if (v && typeof v === 'object') {
    var ks = Object.keys(v);
    if (ks.length === 1 && ks[0] === '__na') return unwrap_(v.__na);
    var o = {}; ks.forEach(function (k) { o[k] = unwrap_(v[k]); }); return o;
  }
  return v;
}
function folder_(name) {
  var it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}
