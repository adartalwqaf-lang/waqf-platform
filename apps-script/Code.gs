/**
 * منصة إدارة الأوقاف — خدمة Google للجمعية
 * 1) حفظ سندات القبض والمرفقات في Google Drive برابط يُفتح على الويب.
 * 2) إرسال نسخة احتياطية كاملة إلى بريد الجمعية كل أسبوع، وحفظ نسخة منها في Drive،
 *    ومعها ملف Excel شامل لكل بيانات المنصة للاطلاع.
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

/* ===== منصة الخطة التشغيلية: اختر setupPlan ثم اضغط «تشغيل» مرة واحدة ===== */
function setupPlan() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'planDaily') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('planDaily').timeBased().everyDays(1).atHour(7).create();
  var D = planData_(), T = planToday_(), me = Session.getEffectiveUser().getEmail();
  var L = D.people.filter(function (p) { return !p.off; }).map(function (p) { return p.name + (p.email ? '' : ' (بلا بريد)'); });
  planBackup_(D, T);
  MailApp.sendEmail({ to: me, name: PLAN_NAME, subject: 'تم تفعيل التذكير — ' + PLAN_NAME,
    body: 'فُعّل التذكير بالبريد، ويُرسل صباح أيام العمل لمن لديه ما يستحق التذكير.\n\nالموظفون:\n- ' + L.join('\n- ') + '\n\nيصل التذكير لمن أُضيف بريده في الإعدادات.\n\n' + PLAN_URL });
  Logger.log('تم: التذكير مفعّل، ووصلتك رسالة تأكيد على بريد الجمعية.');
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
  var files = [], rep = null;
  try {
    var prof = [];
    try { prof = listCol_('profiles'); } catch (e) { }
    rep = report_(data, cfg, at, prof);
    files.push(xlsx_(rep.sheets, 'التقرير الشامل - منصة الأوقاف - ' + day + '.xlsx'));
  } catch (err) {
    Logger.log('تعذر إنشاء ملف Excel: ' + (err && err.stack || err));
  }
  files.push(blob);
  var body = 'السلام عليكم ورحمة الله وبركاته،\n\n' +
    'مرفق التقرير الأسبوعي والنسخة الاحتياطية لمنصة إدارة الأوقاف' + (cfg.org ? ' — ' + cfg.org : '') + '.\n\n' +
    'تاريخ التقرير: ' + Utilities.formatDate(at, 'Asia/Riyadh', 'dd/MM/yyyy — HH:mm') + '\n\n' +
    (rep ? 'ملخص الأسبوع:\n' + rep.lines.map(function (l) { return '• ' + l; }).join('\n') + '\n\n' : '') +
    'المرفقات:\n' +
    (rep ? '1) ملف Excel «التقرير الشامل»: كل بيانات المنصة للاطلاع والطباعة — الأوقاف، والوحدات مع عدادات الكهرباء والمياه، والمستأجرون، والعقود، وجدول الدفعات، وسندات القبض، والمصروفات، والصيانة، ومتابعات التحصيل.\n2) ' : 'تعذر هذا الأسبوع إنشاء ملف Excel، والنسخة الاحتياطية سليمة ومرفقة.\n') +
    'ملف النسخة الاحتياطية (JSON): لا يُفتح للقراءة، ويُستخدم للاستعادة فقط عند الحاجة: افتح المنصة ← الإعدادات والصلاحيات ← النسخ الاحتياطي ← «استعادة من ملف»، واختر الملف.\n\n' +
    'محتوى النسخة: ' + counts.join('، ') + '\n' +
    'وتُحفظ نسخة من كل أسبوع أيضًا في Google Drive في مجلد «' + FOLDER_BACKUPS + '».\n\n' +
    'رابط المنصة: ' + PLATFORM + '\n\n— رسالة آلية من منصة إدارة الأوقاف';
  MailApp.sendEmail({ to: me, subject: 'التقرير الأسبوعي والنسخة الاحتياطية — منصة إدارة الأوقاف — ' + day, body: body, attachments: files, name: 'منصة إدارة الأوقاف' });
}

/* ===== التقرير الشامل (نفس حسابات المنصة) ===== */
var FREQ_ = { m: ['شهري', 1], q: ['ربع سنوي', 3], h: ['نصف سنوي', 6], y: ['سنوي', 12], o: ['دفعة واحدة', 0] };
var CST_ = { active: 'نشط', future: 'لم يبدأ', ended: 'منتهي', term: 'مفسوخ' };
var UST_ = { rented: 'مؤجرة', vacant: 'شاغرة', maint: 'تحت الصيانة', reserved: 'محجوزة' };
var FUT_ = { call: 'اتصال هاتفي', visit: 'زيارة', msg: 'رسالة', promise: 'وعد بالسداد', notice: 'خطاب إنذار', note: 'ملاحظة' };
var MST_ = { 'new': 'جديد', prog: 'قيد التنفيذ', done: 'منجز', cancel: 'ملغى' };
var MPR_ = { n: 'عادي', u: 'عاجل' };
var RDN_ = { renew: 'تجديد بنفس الإيجار', raise: 'تجديد بإيجار جديد', vacate: 'إخلاء الوحدة', pending: 'لم يُحسم' };
var ISL_ = { paid: 'مسددة', late: 'متأخرة', soon: 'قريبة الاستحقاق', next: 'قادمة' };
function r2_(n) { return Math.round((+n || 0) * 100) / 100; }
function pad_(n) { return (n < 10 ? '0' : '') + n; }
function ymd_(d) { return d.getFullYear() + '-' + pad_(d.getMonth() + 1) + '-' + pad_(d.getDate()); }
function pd_(s) { var a = String(s).split('-').map(Number); return new Date(a[0], (a[1] || 1) - 1, a[2] || 1); }
function addD_(s, n) { var d = pd_(s); d.setDate(d.getDate() + n); return ymd_(d); }
function dd_(a, b) { return Math.round((pd_(b) - pd_(a)) / 864e5); }
function isD_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(s || ''); }
function sum_(a, f) { return r2_(a.reduce(function (s, x) { return s + (+(typeof f === 'function' ? f(x) : x[f]) || 0); }, 0)); }
function byAr_(f) { return function (a, b) { return String(f(a) || '').localeCompare(String(f(b) || ''), 'ar', { numeric: true }); }; }
function dmy_(s) { return isD_(s) ? s.slice(8) + '/' + s.slice(5, 7) + '/' + s.slice(0, 4) : ''; }
function cU_(c) { return Array.isArray(c.unitIds) && c.unitIds.length ? c.unitIds : [c.unitId]; }

function compute_(D, cfg, T) {
  var g = +cfg.grace || 0, up = +cfg.up || 7;
  var W = new Map(D.waqfs.map(function (x) { return [x.id, x]; })), U = new Map(D.units.map(function (x) { return [x.id, x]; })), TN = new Map(D.tenants.map(function (x) { return [x.id, x]; }));
  var payBy = new Map();
  D.payments.forEach(function (p) { if (!payBy.has(p.contractId)) payBy.set(p.contractId, []); payBy.get(p.contractId).push(p); });
  var cmp = function (k) { return function (a, b) { return a[k] < b[k] ? -1 : a[k] > b[k] ? 1 : 0; }; };
  var CS = new Map();
  D.contracts.forEach(function (c) {
    var eEnd = c.term || c.end;
    var st = c.term && c.term < T ? 'term' : eEnd < T ? 'ended' : c.start > T ? 'future' : 'active';
    var items = (c.schedule || []).filter(function (i) { return isD_(i.d) && (!c.term || i.d <= c.term); }).map(function (i) { return { d: i.d, a: r2_(i.a) }; }).sort(cmp('d'));
    var pays = (payBy.get(c.id) || []).slice().sort(cmp('date'));
    var paid = sum_(pays, 'amount'), L = paid, over = 0, rem = 0;
    items.forEach(function (it) {
      it.p = r2_(Math.min(it.a, Math.max(L, 0))); L = r2_(L - it.p); it.r = r2_(it.a - it.p);
      var late = dd_(it.d, T);
      if (it.r <= 0.004) { it.r = 0; it.s = 'paid'; }
      else if (late > g) { it.s = 'late'; it.late = late; over += it.r; }
      else { it.s = dd_(T, it.d) <= up ? 'soon' : 'next'; }
      rem += it.r;
    });
    var ul = cU_(c).map(function (i) { return U.get(i); }).filter(Boolean), u0 = U.get(c.unitId) || ul[0];
    var u = ul.length > 1 && u0 ? Object.assign({}, u0, { no: ul.map(function (x) { return x.no; }).join('، ') }) : u0;
    CS.set(c.id, { c: c, t: TN.get(c.tenantId), u: u, ul: ul, w: W.get(u ? u.waqfId : c.waqfId), items: items, pays: pays, paid: paid, total: sum_(items, 'a'), over: r2_(over), rem: r2_(rem), st: st, eEnd: eEnd });
  });
  var byUnit = new Map();
  CS.forEach(function (x) { cU_(x.c).forEach(function (i) { if (!byUnit.has(i)) byUnit.set(i, []); byUnit.get(i).push(x); }); });
  var US = new Map();
  D.units.forEach(function (u) {
    var cs = (byUnit.get(u.id) || []).sort(function (a, b) { return a.c.start < b.c.start ? 1 : -1; });
    var act = cs.filter(function (x) { return x.st === 'active'; })[0], fut = cs.filter(function (x) { return x.st === 'future'; })[0];
    var st = act ? 'rented' : u.maint ? 'maint' : fut ? 'reserved' : 'vacant';
    var ends = cs.filter(function (x) { return x.eEnd < T; }).map(function (x) { return x.eEnd; }).sort();
    US.set(u.id, { u: u, w: W.get(u.waqfId), act: act, st: st, since: ends.length ? addD_(ends[ends.length - 1], 1) : '' });
  });
  var WS = new Map();
  D.waqfs.forEach(function (w) { WS.set(w.id, { w: w, units: [], rented: 0, annual: 0, over: 0, rem: 0 }); });
  US.forEach(function (us) {
    var a = WS.get(us.u.waqfId); if (!a) return; a.units.push(us);
    if (us.st === 'rented') { a.rented++; if (us.act.c.unitId === us.u.id || cU_(us.act.c).indexOf(us.act.c.unitId) < 0) a.annual += +us.act.c.rent || 0; }
  });
  CS.forEach(function (x) { var a = x.w && WS.get(x.w.id); if (a) { a.over = r2_(a.over + x.over); a.rem = r2_(a.rem + x.rem); } });
  return { W: W, U: U, CS: CS, US: US, WS: WS, all: Array.from(CS.values()) };
}

function report_(data, cfg, at, prof) {
  var D = {}; ['waqfs', 'units', 'tenants', 'contracts', 'payments', 'expenses', 'follows', 'maint', 'members', 'invites'].forEach(function (k) { D[k] = data[k] || []; });
  var T = Utilities.formatDate(at, 'Asia/Riyadh', 'yyyy-MM-dd'), Y = T.slice(0, 4);
  var X = compute_(D, cfg, T), all = X.all, us = Array.from(X.US.values());
  var wName = function (id) { var w = X.W.get(id); return w ? w.name : ''; };
  var who = function (id) {
    if (!id) return '';
    var m = D.members.filter(function (x) { return x.id === id; })[0]; if (m && m.owner) return cfg.ownerName || 'مدير النظام';
    var iv = D.invites.filter(function (x) { return x.uid === id; })[0]; if (iv && iv.name) return iv.name;
    var p = (prof || []).filter(function (x) { return x.id === id; })[0]; return p ? (p.name || p.email || '') : '';
  };
  var nm = function (v) { return v === '' || v == null ? '' : r2_(+v || 0); };
  var S = [];
  var sheet = function (name, title, cols, rows, foot) { S.push({ name: name, title: title, cols: cols, rows: rows, foot: foot || null }); };

  var payW = new Map();
  D.payments.filter(function (p) { return String(p.date).slice(0, 4) === Y; }).forEach(function (p) {
    var x = X.CS.get(p.contractId), w = x && x.w && x.w.id; if (w) payW.set(w, r2_((payW.get(w) || 0) + (+p.amount || 0)));
  });
  var wsum = Array.from(X.WS.values()).sort(byAr_(function (a) { return a.w.name; })).map(function (a) {
    return [a.w.name, a.w.type || '', a.w.city || '', a.units.length, a.rented, a.units.filter(function (u) { return u.st === 'vacant'; }).length, a.units.filter(function (u) { return u.st === 'maint'; }).length, nm(a.annual), nm(payW.get(a.w.id) || 0), nm(a.over), nm(a.rem)];
  });
  sheet('الملخص', 'ملخص الأوقاف', [['الوقف'], ['النوع'], ['المدينة'], ['الوحدات', 'i'], ['المؤجرة', 'i'], ['الشاغرة', 'i'], ['تحت الصيانة', 'i'], ['الإيجار السنوي للعقود السارية', 'n'], ['المحصّل في ' + Y, 'n'], ['المتأخرات', 'n'], ['المتبقي على العقود', 'n']], wsum, [3, 4, 5, 6, 7, 8, 9, 10]);

  sheet('الأوقاف', 'بيانات الأوقاف', [['اسم الوقف'], ['النوع'], ['المدينة'], ['الحي / الموقع'], ['رقم الصك'], ['مصرف الوقف'], ['ناظر الوقف'], ['عدد الوحدات', 'i'], ['رابط الموقع'], ['ملاحظات']],
    D.waqfs.slice().sort(byAr_(function (w) { return w.name; })).map(function (w) { var a = X.WS.get(w.id); return [w.name, w.type || '', w.city || '', w.district || '', w.deed || '', w.benef || '', w.nazir || '', a ? a.units.length : 0, w.map || '', w.notes || '']; }));

  sheet('الوحدات', 'بيانات الوحدات والعدادات', [['الوقف'], ['الوحدة'], ['النوع'], ['المساحة (م²)', 'i'], ['عداد الكهرباء'], ['عداد المياه'], ['الحالة'], ['المستأجر الحالي'], ['رقم العقد'], ['الإيجار السنوي', 'n'], ['نهاية العقد', 'd'], ['شاغرة منذ', 'd'], ['ملاحظات']],
    us.slice().sort(function (a, b) { return byAr_(function (x) { return x.w && x.w.name; })(a, b) || byAr_(function (x) { return x.u.no; })(a, b); }).map(function (u) {
      var a = u.act; return [u.w ? u.w.name : '', u.u.no || '', u.u.type || '', nm(u.u.area), u.u.elec || '', u.u.water || '', UST_[u.st] || '', a && a.t ? a.t.name : '', a ? a.c.no || '' : '', a ? nm(a.c.rent) : '', a ? a.eEnd : '', u.st === 'vacant' && u.since ? u.since : '', u.u.notes || ''];
    }));

  var tAgg = new Map();
  all.forEach(function (x) { var a = tAgg.get(x.c.tenantId) || { n: 0, act: 0, over: 0, rem: 0, paid: 0 }; a.n++; if (x.st === 'active') a.act++; a.over = r2_(a.over + x.over); a.rem = r2_(a.rem + x.rem); a.paid = r2_(a.paid + x.paid); tAgg.set(x.c.tenantId, a); });
  var tPlace = function (t) {
    var cur = all.filter(function (y) { return y.c.tenantId === t.id && (y.st === 'active' || y.st === 'future'); });
    if (cur.length) {
      var uq = function (a) { return a.filter(function (v, i) { return v && a.indexOf(v) === i; }); };
      return [uq(cur.map(function (y) { return y.w ? y.w.name : ''; })).join('، '), uq([].concat.apply([], cur.map(function (y) { return y.ul.map(function (u) { return u.no; }); }))).join('، ')];
    }
    var w = t.waqfId && X.W.get(t.waqfId);
    if (w) return [w.name, (t.unitIds || []).filter(function (i) { var u = X.U.get(i); return u && u.waqfId === w.id; }).map(function (i) { return X.U.get(i).no; }).join('، ')];
    var x = all.filter(function (y) { return y.c.tenantId === t.id; }).sort(function (a, b) { return a.c.start < b.c.start ? 1 : -1; })[0];
    return x ? [x.w ? x.w.name : '', x.u ? x.u.no : ''] : ['', ''];
  };
  sheet('المستأجرون', 'بيانات المستأجرين', [['الاسم'], ['النوع'], ['رقم الهوية / السجل'], ['الجوال'], ['جوال إضافي'], ['الوقف · الوحدة'], ['عدد العقود', 'i'], ['العقود السارية', 'i'], ['المدفوع', 'n'], ['المتأخرات', 'n'], ['المتبقي', 'n'], ['ملاحظات']],
    D.tenants.slice().sort(byAr_(function (t) { return t.name; })).map(function (t) {
      var a = tAgg.get(t.id) || { n: 0, act: 0, over: 0, rem: 0, paid: 0 }, p = tPlace(t);
      return [t.name, t.kind === 'o' ? 'منشأة' : 'فرد', t.idNo || '', t.phone || '', t.phone2 || '', p.filter(Boolean).join(' · '), a.n, a.act, a.paid, a.over, a.rem, t.notes || ''];
    }), [8, 9, 10]);

  var cs = all.slice().sort(function (a, b) { return byAr_(function (x) { return x.w && x.w.name; })(a, b) || byAr_(function (x) { return x.t && x.t.name; })(a, b); });
  sheet('العقود', 'بيانات العقود', [['رقم العقد'], ['رقم عقد إيجار'], ['التحقق في إيجار'], ['المستأجر'], ['رقم الهوية'], ['الجوال'], ['الوقف'], ['الوحدة'], ['البداية', 'd'], ['النهاية', 'd'], ['أول استحقاق', 'd'], ['دورية السداد'], ['الإيجار السنوي', 'n'], ['قيمة العقد', 'n'], ['المدفوع', 'n'], ['المتأخرات', 'n'], ['المتبقي', 'n'], ['الحالة'], ['قرار التجديد'], ['ملاحظات']],
    cs.map(function (x) {
      var c = x.c, t = x.t || {};
      return [c.no || '', c.ejar || '', c.ejV === 'ok' ? 'متحقق' : c.ejV ? 'اختلاف' : 'لم يُتحقق', t.name || '', t.idNo || '', t.phone || '', x.w ? x.w.name : '', x.u ? x.u.no : '', c.start, x.eEnd, isD_(c.due) ? c.due : '', (FREQ_[c.freq] || ['مخصص'])[0], nm(c.rent), nm(x.total), nm(x.paid), nm(x.over), nm(x.rem), CST_[x.st] || '', c.rdec ? (RDN_[c.rdec.d] || '') : '', c.notes || ''];
    }), [13, 14, 15, 16]);

  var inst = [];
  cs.forEach(function (x) { x.items.forEach(function (it, k) { inst.push([x.c.no || '', x.t ? x.t.name : '', x.w ? x.w.name : '', x.u ? x.u.no : '', k + 1, it.d, nm(it.a), nm(it.p), nm(it.r), ISL_[it.s] || '', it.s === 'late' ? it.late : '']); }); });
  sheet('جدول الدفعات', 'جدول استحقاقات العقود', [['رقم العقد'], ['المستأجر'], ['الوقف'], ['الوحدة'], ['رقم الدفعة', 'i'], ['تاريخ الاستحقاق', 'd'], ['المبلغ', 'n'], ['المسدد منها', 'n'], ['المتبقي منها', 'n'], ['الحالة'], ['أيام التأخير', 'i']], inst, [6, 7, 8]);

  sheet('سندات القبض', 'سندات القبض (الدفعات المستلمة)', [['رقم السند'], ['التاريخ', 'd'], ['المستأجر'], ['رقم العقد'], ['الوقف'], ['الوحدة'], ['المبلغ', 'n'], ['طريقة الدفع'], ['ملاحظات'], ['سجّلها']],
    D.payments.slice().sort(function (a, b) { return a.date < b.date ? 1 : -1; }).map(function (p) {
      var x = X.CS.get(p.contractId);
      return [p.receipt || '', p.date, x && x.t ? x.t.name : '', x ? x.c.no || '' : '', x && x.w ? x.w.name : '', x && x.u ? x.u.no : '', nm(p.amount), p.method || '', p.note || '', who(p.by)];
    }), [6]);

  var MT = new Map(D.maint.map(function (m) { return [m.id, m]; }));
  sheet('المصروفات', 'المصروفات', [['التاريخ', 'd'], ['الوقف'], ['البند'], ['المبلغ', 'n'], ['الوصف'], ['رقم الفاتورة / المرجع'], ['بلاغ الصيانة']],
    D.expenses.slice().sort(function (a, b) { return a.date < b.date ? 1 : -1; }).map(function (e) { var m = MT.get(e.maintId); return [e.date, wName(e.waqfId), e.category || '', nm(e.amount), e.desc || '', e.ref || '', m ? m.title || '' : '']; }), [3]);

  var mCost = function (m) { return sum_(D.expenses.filter(function (e) { return e.maintId === m.id; }), 'amount'); };
  sheet('الصيانة', 'بلاغات الصيانة', [['تاريخ البلاغ', 'd'], ['الوقف'], ['الوحدة'], ['البلاغ'], ['الأولوية'], ['الحالة'], ['المنفذ'], ['التكلفة التقديرية', 'n'], ['التكلفة الفعلية', 'n'], ['تاريخ الإنجاز', 'd'], ['التفاصيل']],
    D.maint.slice().sort(function (a, b) { return (a.opened || '') < (b.opened || '') ? 1 : -1; }).map(function (m) {
      var u = m.unitId && X.U.get(m.unitId);
      return [m.opened || '', wName(m.waqfId), m.unitId ? (u ? u.no || '' : '') : 'الوقف كاملًا', m.title || '', MPR_[m.pri] || '', MST_[m.status] || '', m.vendor || '', nm(m.est), nm(mCost(m)), m.closed || '', m.desc || ''];
    }), [7, 8]);

  var prSt = function (f, x) {
    if (!f || f.type !== 'promise' || !x) return '';
    var paid = x.pays.filter(function (p) { return p.date >= f.date; }).reduce(function (s, p) { return s + (+p.amount || 0); }, 0);
    if (paid >= (+f.pAmt || 0) - 0.009) return 'وُفي به'; if (f.pDate < T) return 'لم يُوفَ به'; if (f.pDate === T) return 'موعده اليوم'; return 'موعده ' + dmy_(f.pDate);
  };
  sheet('متابعات التحصيل', 'متابعات التحصيل', [['التاريخ', 'd'], ['المستأجر'], ['رقم العقد'], ['نوع المتابعة'], ['المبلغ الموعود', 'n'], ['موعد السداد', 'd'], ['حالة الوعد'], ['التفاصيل'], ['سجّلها']],
    D.follows.slice().sort(function (a, b) { return (a.date || '') < (b.date || '') ? 1 : -1; }).map(function (f) {
      var x = X.CS.get(f.contractId), pr = f.type === 'promise';
      return [f.date || '', x && x.t ? x.t.name : '', x ? x.c.no || '' : '', FUT_[f.type] || f.type || '', pr ? nm(f.pAmt) : '', pr ? f.pDate || '' : '', prSt(f, x), f.note || '', who(f.by)];
    }));

  var wk = addD_(T, -7), money = function (n) { var p = r2_(n).toFixed(2).split('.'); return p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (p[1] === '00' ? '' : '.' + p[1]) + ' ر.س'; };
  var act = all.filter(function (x) { return x.st === 'active'; }), late = all.filter(function (x) { return x.over > 0; });
  var cnt = function (k) { return us.filter(function (u) { return u.st === k; }).length; };
  var exp = act.filter(function (x) { var d = dd_(T, x.eEnd); return d >= 0 && d <= (+cfg.exp || 90); }).length;
  var lines = [
    'الأوقاف: ' + D.waqfs.length + ' · الوحدات: ' + us.length + ' (المؤجرة ' + cnt('rented') + '، الشاغرة ' + cnt('vacant') + '، تحت الصيانة ' + cnt('maint') + ')',
    'العقود السارية: ' + act.length + (exp ? ' · تنتهي خلال ' + (+cfg.exp || 90) + ' يومًا: ' + exp : ''),
    'المتأخرات حتى اليوم: ' + money(sum_(all, 'over')) + (late.length ? ' على ' + (late.length === 1 ? 'عقد واحد' : late.length === 2 ? 'عقدين' : late.length + (late.length <= 10 ? ' عقود' : ' عقدًا')) : ''),
    'المحصّل خلال آخر 7 أيام: ' + money(sum_(D.payments.filter(function (p) { return p.date > wk && p.date <= T; }), 'amount')),
    'المحصّل منذ بداية ' + Y + ': ' + money(sum_(D.payments.filter(function (p) { return String(p.date).slice(0, 4) === Y; }), 'amount')),
    'بلاغات الصيانة المفتوحة: ' + D.maint.filter(function (m) { return m.status === 'new' || m.status === 'prog'; }).length
  ];
  var sub = [cfg.org || '', 'منصة إدارة الأوقاف' + (cfg.license ? ' · ترخيص رقم ' + cfg.license : ''), 'بتاريخ ' + dmy_(T)].filter(Boolean).join(' · ');
  S.forEach(function (x) { x.sub = sub; });
  return { sheets: S, lines: lines };
}

/* ===== كتابة ملف Excel (بدون أي خدمة إضافية) ===== */
function xe_(v) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function colL_(n) { var s = ''; n++; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function serial_(s) { var a = s.split('-').map(Number); return (Date.UTC(a[0], a[1] - 1, a[2]) - Date.UTC(1899, 11, 30)) / 864e5; }
function xmlBlob_(name, xml) { return Utilities.newBlob('', 'application/xml', name).setDataFromString('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml, 'UTF-8'); }
function xlsx_(sheets, fileName) {
  var NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  // الأنماط: 0 عادي، 1 عنوان، 2 سطر فرعي، 3 رأس الجدول، 4-7 خلايا (نص/مبلغ/عدد/تاريخ)، 8-11 نفسها مظللة، 12-15 سطر الإجمالي
  var styles = '<styleSheet xmlns="' + NS + '"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts>' +
    '<fonts count="6"><font><sz val="11"/><color rgb="FF1D2B2A"/><name val="Arial"/></font><font><b/><sz val="15"/><color rgb="FF0D6B68"/><name val="Arial"/></font><font><sz val="10"/><color rgb="FF6F807F"/><name val="Arial"/></font>' +
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><sz val="11"/><color rgb="FF1D2B2A"/><name val="Arial"/></font><font><b/><sz val="11"/><color rgb="FF8A5A14"/><name val="Arial"/></font></fonts>' +
    '<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0D6B68"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF3F8F8"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFBF3E6"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FFE1EBEA"/></bottom><diagonal/></border><border><left/><right/><top style="medium"><color rgb="FFD99B4C"/></top><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="16">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="right" vertical="center" readingOrder="2"/></xf>' +
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="right" vertical="center" readingOrder="2"/></xf>' +
    '<xf numFmtId="0" fontId="3" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>';
  [0, 3].forEach(function (fill) {
    styles += '<xf numFmtId="0" fontId="4" fillId="' + fill + '" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>' +
      '<xf numFmtId="4" fontId="4" fillId="' + fill + '" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="3" fontId="4" fillId="' + fill + '" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="164" fontId="4" fillId="' + fill + '" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>';
  });
  styles += '<xf numFmtId="0" fontId="5" fillId="4" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" readingOrder="2"/></xf>' +
    '<xf numFmtId="4" fontId="5" fillId="4" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    '<xf numFmtId="3" fontId="5" fillId="4" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
    '<xf numFmtId="0" fontId="5" fillId="4" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>' +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  var KI = { t: 0, n: 1, i: 2, d: 3 };
  var blobs = [], wbSheets = '', wbRels = '', ctypes = '', names = '', used = {};
  sheets.forEach(function (S, si) {
    var n = S.cols.length, last = colL_(n - 1), rows = '', r = 1, widths = S.cols.map(function (c) { return Math.max(8, Math.min(40, c[0].length * 1.15 + 3)); });
    var cell = function (ci, rr, v, k, st) {
      var ref = colL_(ci) + rr;
      if (v === '' || v == null) return '<c r="' + ref + '" s="' + st + '"/>';
      if ((k === 'n' || k === 'i') && typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '" s="' + st + '"><v>' + v + '</v></c>';
      if (k === 'd' && isD_(v)) return '<c r="' + ref + '" s="' + st + '"><v>' + serial_(v) + '</v></c>';
      return '<c r="' + ref + '" s="' + st + '" t="inlineStr"><is><t xml:space="preserve">' + xe_(v) + '</t></is></c>';
    };
    rows += '<row r="1" ht="26" customHeight="1">' + cell(0, 1, S.title, 't', 1) + '</row>';
    rows += '<row r="2" ht="18" customHeight="1">' + cell(0, 2, S.sub, 't', 2) + '</row>';
    rows += '<row r="3" ht="34" customHeight="1">' + S.cols.map(function (c, i) { return cell(i, 3, c[0], 't', 3); }).join('') + '</row>';
    r = 4;
    var data = S.rows.length ? S.rows : [['لا توجد بيانات مسجلة']];
    data.forEach(function (row, k) {
      var base = k % 2 ? 8 : 4;
      rows += '<row r="' + r + '">' + S.cols.map(function (c, i) {
        var kind = c[1] || 't', v = row[i];
        var L = kind === 'n' && v !== '' ? 14 : kind === 'd' ? 11 : String(v == null ? '' : v).length;
        if (L * 1.1 + 3 > widths[i]) widths[i] = Math.min(45, L * 1.1 + 3);
        return cell(i, r, S.rows.length ? v : (i ? '' : v), kind, base + KI[kind]);
      }).join('') + '</row>';
      r++;
    });
    var lastData = r - 1;
    if (S.foot && S.rows.length) {
      rows += '<row r="' + r + '" ht="22" customHeight="1">' + S.cols.map(function (c, i) {
        if (!i) return cell(0, r, 'الإجمالي', 't', 12);
        if (S.foot.indexOf(i) >= 0) return cell(i, r, r2_(S.rows.reduce(function (s, row) { return s + (+row[i] || 0); }, 0)), c[1] || 'n', c[1] === 'i' ? 14 : 13);
        return cell(i, r, '', 't', 15);
      }).join('') + '</row>';
      r++;
    }
    var nmS = S.name.replace(/[\\\/?*\[\]:]/g, ' ').slice(0, 31), base = nmS, j = 2;
    while (used[nmS]) nmS = base.slice(0, 28) + ' ' + (j++);
    used[nmS] = 1;
    var sheetXml = '<worksheet xmlns="' + NS + '" xmlns:r="' + RNS + '"><sheetPr><tabColor rgb="FF0D6B68"/><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:' + last + (r - 1) + '"/>' +
      '<sheetViews><sheetView rightToLeft="1"' + (si ? '' : ' tabSelected="1"') + ' workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A4" sqref="A4"/></sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="20" customHeight="1"/><cols>' + widths.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w.toFixed(1) + '" customWidth="1"/>'; }).join('') + '</cols>' +
      '<sheetData>' + rows + '</sheetData><autoFilter ref="A3:' + last + lastData + '"/>' +
      '<mergeCells count="2"><mergeCell ref="A1:' + last + '1"/><mergeCell ref="A2:' + last + '2"/></mergeCells>' +
      '<printOptions horizontalCentered="1"/><pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>';
    blobs.push(xmlBlob_('xl/worksheets/sheet' + (si + 1) + '.xml', sheetXml));
    wbSheets += '<sheet name="' + xe_(nmS) + '" sheetId="' + (si + 1) + '" r:id="rId' + (si + 1) + '"/>';
    wbRels += '<Relationship Id="rId' + (si + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (si + 1) + '.xml"/>';
    ctypes += '<Override PartName="/xl/worksheets/sheet' + (si + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
    names += '<definedName name="_xlnm._FilterDatabase" localSheetId="' + si + '" hidden="1">' + xe_("'" + nmS.replace(/'/g, "''") + "'") + '!$A$3:$' + last + '$' + lastData + '</definedName>';
  });
  var k = sheets.length;
  blobs.push(xmlBlob_('xl/workbook.xml', '<workbook xmlns="' + NS + '" xmlns:r="' + RNS + '"><workbookPr/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000" activeTab="0"/></bookViews><sheets>' + wbSheets + '</sheets><definedNames>' + names + '</definedNames><calcPr calcId="191029"/></workbook>'));
  blobs.push(xmlBlob_('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + wbRels + '<Relationship Id="rId' + (k + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'));
  blobs.push(xmlBlob_('xl/styles.xml', styles));
  blobs.push(xmlBlob_('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'));
  blobs.push(xmlBlob_('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + ctypes + '</Types>'));
  return Utilities.zip(blobs, fileName).setContentType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}

/* ===== تجربة يدوية: اختر testReport ثم «تشغيل» لتصلك رسالة التقرير الآن ===== */
function testReport() { weeklyBackup(); }

/* ===== استقبال الملفات من المنصة ===== */
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents);
    if (q.app === 'plan') {
      var pu = planVerify_(q.token);
      if (q.action === 'upload') out = upload_(q, pu, PLAN_FILES);
      else if (q.action === 'ping') out = { ok: true, plan: true, mail: ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'planDaily'; }) };
      else throw new Error('bad_action');
      return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
    }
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
function upload_(q, u, dir) {
  var type = String(q.type || '');
  if (!/^(application\/pdf|image\/)/.test(type)) throw new Error('bad_type');
  var bytes = Utilities.base64Decode(String(q.data || ''));
  if (!bytes.length || bytes.length > 16 * 1024 * 1024) throw new Error('bad_size');
  var name = String(q.name || 'ملف').replace(/[\\\/:*?"<>|]+/g, '-').slice(0, 120);
  var file = folder_(dir || FOLDER_FILES).createFile(Utilities.newBlob(bytes, type, name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  file.setDescription('جمعية تحفيظ القرآن الكريم بالليث');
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
  var u = signed_(token), email = u.email;
  if (OWNERS.indexOf(email) >= 0) return u;
  var inv = getDoc_('invites', email), rol = getDoc_('roles', u.uid);
  if ((inv && inv.off !== true) || (rol && rol.off !== true)) return u;
  throw new Error('not_staff');
}
function planVerify_(token) {
  var u = signed_(token);
  if (OWNERS.indexOf(u.email) >= 0) return u;
  var a = getDoc_('plan/main/access', u.email);
  if (a && a.off !== true && a.role !== 'viewer') return u;
  throw new Error('not_staff');
}
function signed_(token) {
  if (!token) throw new Error('no_token');
  var r = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + API_KEY, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify({ idToken: token }), muteHttpExceptions: true
  });
  var j = JSON.parse(r.getContentText() || '{}');
  var u = j.users && j.users[0];
  if (!u || !u.email || u.emailVerified !== true) throw new Error('not_signed_in');
  var email = String(u.email).toLowerCase();
  return { email: email, uid: u.localId };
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

/* =====================================================================
   منصة الخطة التشغيلية: التذكير اليومي والنسخة الاحتياطية الأسبوعية
   ===================================================================== */
var PLAN_NAME = 'منصة الخطة التشغيلية';
var PLAN_URL = PLATFORM + 'plan/';
var PLAN_FILES = 'منصة الخطة — الشواهد';
var PLAN_BACKUPS = 'منصة الخطة — النسخ الاحتياطية';
var PLAN_COLS = ['cfg', 'years', 'depts', 'people', 'goals', 'guide', 'ops', 'kpis', 'reads', 'inits', 'tasks', 'meets'];
function planDays_(n) { return n === 1 ? 'يومًا واحدًا' : n === 2 ? 'يومين' : n % 100 >= 3 && n % 100 <= 10 ? n + ' أيام' : n + ' يومًا'; }
function planToday_() { return Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd'); }
function planData_() { var D = {}; PLAN_COLS.forEach(function (c) { D[c] = listCol_('plan/main/' + c); }); return D; }

function planDaily() {
  var T = planToday_(), D = planData_(), dow = pd_(T).getDay();
  if (dow === 4) try { planBackup_(D, T); } catch (e) { Logger.log('النسخة الاحتياطية: ' + e); }
  planMails_(D, T).forEach(function (m) {
    try { MailApp.sendEmail({ to: m.to, subject: m.subject, body: m.body, name: PLAN_NAME }); } catch (e) { Logger.log(m.to + ': ' + e); }
  });
}
function planBackup_(D, T) {
  var o = { type: 'plan-backup', v: 1, at: T }; PLAN_COLS.forEach(function (c) { o[c] = D[c]; });
  var name = 'نسخة احتياطية - منصة الخطة - ' + T + '.json', f = folder_(PLAN_BACKUPS);
  var blob = Utilities.newBlob(JSON.stringify(o), 'application/json', name);
  f.createFile(blob.copyBlob().setName(name));
  var old = [], it = f.getFiles(); while (it.hasNext()) old.push(it.next());
  old.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  old.slice(KEEP_BACKUPS).forEach(function (x) { x.setTrashed(true); });
}

/* فترات القياس (نفس حساب المنصة) */
function planPeriods_(f, y) {
  var n = { monthly: 12, quarter: 4, third: 3, half: 2, year: 1 }[f] || 12, len = 12 / n;
  var pre = { quarter: 'Q', third: 'T', half: 'H', year: 'Y' }[f], out = [];
  for (var i = 0; i < n; i++) { var e = (i + 1) * len; out.push({ k: y + '-' + (pre ? pre + (i + 1) : pad_(i + 1)), e: ymd_(new Date(y, e, 0)) }); }
  return out;
}
/* ما الذي يستحق التذكير اليوم؟ لا تُرسل رسالة لمن لا جديد لديه، ويوم الأحد ملخص الأسبوع */
function planMails_(D, T) {
  var c = D.cfg.filter(function (x) { return x.id === 'main'; })[0] || {}, dow = pd_(T).getDay();
  var off = c.weekend || [5, 6]; if (off.indexOf(dow) >= 0) return [];
  var remind = +c.remind || 0, grace = +c.grace || 0, esc = +c.esc || 0, sunday = dow === 0;
  var hz = dow === 4 ? 3 : 1, back = sunday ? 3 : 1;   // الخميس يشمل نهاية الأسبوع، والأحد يستدركها
  var by = {}; ['people', 'depts', 'kpis', 'ops', 'years'].forEach(function (k) { by[k] = {}; D[k].forEach(function (x) { by[k][x.id] = x; }); });
  var box = {}; D.people.forEach(function (p) { box[p.id] = { late: [], due: [], reads: [], appr: [], ret: [], team: [], go: false }; });
  var put = function (id, sec, txt, go) { if (!box[id]) return; box[id][sec].push(txt); if (go) box[id].go = true; };
  var boss = function (dept, owner) { var m = (by.depts[dept] || {}).managerId; if (m && m !== owner && by.people[m]) return m; var x = D.people.filter(function (p) { return p.role === 'exec' && !p.off; })[0]; return x && x.id !== owner ? x.id : ''; };
  var nm = function (id) { return (by.people[id] || {}).name || 'بلا مسؤول'; };
  var team = function (dept, owner, days, txt) { if (days < esc) return; var b = boss(dept, owner); if (b) put(b, 'team', txt + '، ' + nm(owner), days - esc < back); };
  D.tasks.forEach(function (t) {
    if (t.rec) {
      if (!t.start || t.start > T || (t.due && t.due < T)) return;
      var wk = addD_(T, -dow), key = t.rec === 'daily' ? T : t.rec === 'weekly' ? wk : T.slice(0, 7);
      if ((t.log || {})[key]) return;
      put(t.ownerId, 'due', t.title + ' (' + { daily: 'اليوم', weekly: 'هذا الأسبوع', monthly: 'هذا الشهر' }[t.rec] + ')', t.rec === 'weekly' && dow === 4); return;
    }
    if (t.done || !t.due) return; var d = dd_(T, t.due);
    if (d < 0) { put(t.ownerId, 'late', t.title + ' (متأخرة ' + planDays_(-d) + ')', -d <= back); team(t.deptId, t.ownerId, -d, 'مهمة: ' + t.title + ' (متأخرة ' + planDays_(-d) + ')'); }
    else if (d <= (sunday ? 7 : hz)) put(t.ownerId, 'due', t.title + ' (' + (d === 0 ? 'اليوم' : dmy_(t.due)) + ')', d <= hz);
  });
  D.kpis.forEach(function (k) {
    var y = by.years[String(k.year)]; if (!y || y.state !== 'approved') return;
    var dept = (by.ops[k.opId] || {}).deptId, P = planPeriods_(k.freq, +k.year);
    for (var i = 0; i < P.length; i++) {
      var p = P[i]; if (p.e < (y.from || k.year + '-01-01')) continue;
      var r = D.reads.filter(function (x) { return x.kpiId === k.id && x.period === p.k; })[0];
      if (r && (r.status === 'submitted' || r.status === 'approved')) continue;
      var open = addD_(p.e, -remind); if (open > T) break;
      if (r && r.status === 'returned') break;
      var lim = addD_(p.e, grace), n = dd_(T, lim), late = n < 0, own = by.people[k.ownerId] ? k.ownerId : '', mg = (by.depts[dept] || {}).managerId;
      var txt = k.name + (late ? ' (متأخرة ' + planDays_(-n) + ')' : ' (آخر موعد ' + dmy_(lim) + ')');
      var go = dd_(open, T) < back || (n >= 0 && n <= hz) || (late && -n <= back);
      if (own) put(own, 'reads', txt, go); if (mg && mg !== own) put(mg, 'reads', txt, go);
      if (late) team('', mg || own, -n, 'قراءة: ' + txt);
      break;
    }
  });
  D.reads.forEach(function (r) {
    var k = by.kpis[r.kpiId]; if (!k) return; var h = (r.hist || [])[(r.hist || []).length - 1] || {}, fresh = dd_(h.at || r.at || T, T) <= back;
    if (r.status === 'submitted') D.people.forEach(function (p) { if (p.role === 'quality') put(p.id, 'appr', k.name, fresh); });
    if (r.status === 'returned') { var mg = (by.depts[(by.ops[k.opId] || {}).deptId] || {}).managerId; [k.ownerId, mg].filter(function (x, i, a) { return x && a.indexOf(x) === i; }).forEach(function (x) { put(x, 'ret', k.name + (r.review ? ': ' + r.review : ''), fresh); }); }
  });
  var S = [['late', 'متأخر'], ['due', 'مطلوب'], ['reads', 'قراءات مؤشرات مستحقة'], ['ret', 'قراءات معادة للتصحيح'], ['appr', 'قراءات بانتظار اعتمادك'], ['team', 'تأخر يحتاج متابعتك']], out = [];
  D.people.forEach(function (p) {
    var b = box[p.id], to = p.email || (p.id === c.adminId ? OWNERS[0] : ''); if (!to || p.off) return;
    var n = 0, body = []; S.forEach(function (s) { var L = b[s[0]]; if (!L.length) return; n += L.length; body.push(s[1] + ' (' + L.length + '):\n' + L.slice(0, 15).map(function (x) { return '- ' + x; }).join('\n') + (L.length > 15 ? '\n- وغيرها ' + (L.length - 15) : '')); });
    if (!n || !(b.go || sunday)) return;
    out.push({ to: to, subject: (sunday ? 'ملخص الأسبوع' : 'تذكير') + ': الخطة التشغيلية، ' + dmy_(T), body: p.name + '\n\n' + body.join('\n\n') + '\n\nافتح «مهامي»: ' + PLAN_URL + '#mine\n\nرسالة آلية من ' + PLAN_NAME });
  });
  return out;
}
