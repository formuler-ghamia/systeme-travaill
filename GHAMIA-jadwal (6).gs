/* GHAMIA & CO — الربط بين التطبيق و « جدول المواعيد »
   1. حل الجدول ← Extensions ← Apps Script ← مسح كلشي و لصق هاد الكود
   2. الرمز السري ديجا مكتوب، غير دير Enregistrer
   3. ختار الدالة « autoriser » ← Exécuter ← عطي الإذن (مرة وحدة)
   4. Déployer ← Nouveau déploiement ← Application Web ← Exécuter : Moi ← Accès : Tout le monde */
const TOKEN = 'gh-ed86b9e28a69';
const SH_R = 'المواعيد', SH_C = 'الزبناء', SH_S = '_slots', TZ = 'Africa/Casablanca', AHEAD = 21;
const AM = 'الصباح', PM = 'العشية', FREE = 'خاوي', BUSY = 'عامر', NEWC = 'NEW CLIENT', NO = 'ممنوع';
const DN = ['الأحد', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
const DAYF = 'CHOOSE(WEEKDAY(B{r}),"الأحد","الإثنين","الثلاثاء","الأربعاء","الخميس","الجمعة","السبت")';

const SSID = '1ANzTgFkcUU5y-Oo8qHOZlVHKayCPSz8kQhpSJKbUrFo';
function ss_() { return SpreadsheetApp.openById(SSID); }
/* كنلقاو الصفحات بالرقم ديالها، ماشي بالسمية */
function sh_(nm) {
  const ss = ss_(), id = nm === SH_R ? 0 : nm === SH_C ? 1 : -1;
  if (id >= 0) { const f = ss.getSheets().filter(function (x) { return x.getSheetId() === id; })[0]; if (f) return f; }
  return ss.getSheetByName(nm);
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function iso_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function today_() { return iso_(new Date()); }
/* 12 ساعة قبل الموعد كيوصلك تذكير باش تعيط للزبون و تفيكسي معاه الساعة */
const MIN_H = 12;
function start_(ds, h) { return Utilities.parseDate(ds + (h === 'pm' ? ' 15:00' : ' 10:00'), TZ, 'yyyy-MM-dd HH:mm'); }
function soon_(ds, h) { return start_(ds, h).getTime() - Date.now() < MIN_H * 36e5; }
function label_(d, h) { return DN[d.getDay()] + ' ' + Utilities.formatDate(d, TZ, 'dd/MM/yyyy') + ' · ' + (h === 'pm' ? PM : AM); }
function parse_(s) {
  const m = String(s || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4}).*?(الصباح|العشية)/);
  if (!m) return null;
  return { d: m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2), h: m[4] === PM ? 'pm' : 'am' };
}
function cols_(sh) {
  const H = sh.getRange(2, 1, 1, sh.getLastColumn()).getValues()[0], f = function (t) {
    for (let i = 0; i < H.length; i++) if (String(H[i]).indexOf(t) === 0) return i; return -1; };
  return { at: f('تاريخ'), name: f('الاسم'), phone: f('التيليفون'), city: f('المدينة'), nbw: f('عدد'),
    st: f('الحالة'), slot: f('الموعد'), note: f('ملاحظات'), comm: f('الكوميسيون'), loc: f('📍'), tries: f('📞'), n: H.length };
}
function rows_() {
  const sh = sh_(SH_C), C = cols_(sh), last = sh.getLastRow(), out = [];
  if (last < 3) return { sh: sh, C: C, list: out };
  sh.getRange(3, 1, last - 2, C.n).getValues().forEach(function (r, i) {
    const name = String(r[C.name] || '').trim();
    if (!name || /^مثال/.test(name)) return;
    out.push({ row: i + 3, r: r, name: name, phone: String(r[C.phone] || '').trim(),
      st: String(r[C.st] || '').trim(), slot: parse_(r[C.slot]) });
  });
  return { sh: sh, C: C, list: out };
}

/* ===== التطبيق كيجيب الزبناء لي كتبات الدرية ===== */
function doGet(e) {
  if (!e || !e.parameter || e.parameter.token !== TOKEN) return out_({ ok: false, error: 'token' });
  const R = rows_(), C = R.C;
  const rows = R.list.map(function (x) {
    const r = x.r;
    return { row: x.row, at: r[C.at] instanceof Date ? iso_(r[C.at]) : String(r[C.at] || ''), name: x.name,
      phone: x.phone, city: String(r[C.city] || '').trim(), nbw: +r[C.nbw] || 0, status: x.st,
      date: x.slot ? x.slot.d : '', half: x.slot ? (x.slot.h === 'pm' ? PM : AM) : '', note: String(C.note >= 0 ? r[C.note] || '' : '').trim(), loc: String(C.loc >= 0 ? r[C.loc] || '' : '').trim() };
  });
  return out_({ ok: true, v: 3, rows: rows });
}

/* ===== التطبيق كيصيفط المواعيد ديالو (قياس، تبضع، تركيب) ===== */
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'json' }); }
  if (b.token !== TOKEN) return out_({ ok: false, error: 'token' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (b.action !== 'busy') return out_({ ok: false, error: 'action' });
    const app = {};
    (b.items || []).forEach(function (it) { if (/^\d{4}-\d{2}-\d{2}$/.test(it.d || '')) app[it.d + '|' + (it.h === 'pm' ? 'pm' : 'am')] = 1; });
    PropertiesService.getScriptProperties().setProperty('APP', JSON.stringify(app));
    const r = render_();
    r.comm = comm_(b.comm || []);
    return out_(r);
  } finally { lock.releaseLock(); }
}

/* ===== كنعمرو صفحة المواعيد : خاوي / عامر / NEW CLIENT ===== */
function render_() {
  const sh = sh_(SH_R), td = today_();
  const app = JSON.parse(PropertiesService.getScriptProperties().getProperty('APP') || '{}');
  const book = {}, used = [];
  rows_().list.forEach(function (x) {
    if (!x.slot || /ملغي/.test(x.st)) return;
    const k = x.slot.d + '|' + x.slot.h;
    if (!book[k]) book[k] = x.name;
  });
  let far = iso_(new Date(Date.now() + AHEAD * 864e5));
  Object.keys(app).concat(Object.keys(book)).forEach(function (k) { const d = k.split('|')[0]; if (d > far) far = d; });
  /* نزيدو النهارات لي ناقصين */
  const B = sh.getRange(4, 2, sh.getMaxRows() - 3, 1).getValues();
  let n = 0; while (n < B.length && B[n][0] instanceof Date) n++;
  let lastD = n ? B[n - 1][0] : new Date();
  while (n === 0 || iso_(lastD) < far) {
    const r = 4 + n, d = n ? new Date(lastD.getTime() + 864e5) : lastD;
    if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 30);
    sh.getRange(r, 1).setFormula('=' + DAYF.replace('{r}', r));
    sh.getRange(r, 2).setValue(d);
    lastD = d; n++;
  }
  const v = sh.getRange(4, 2, n, 1).getValues(), outv = [], free = [];
  v.forEach(function (r) {
    const d = r[0], ds = iso_(d), row = [];
    ['am', 'pm'].forEach(function (h) {
      const k = ds + '|' + h;
      let s, nm = '';
      if (h === 'am' && d.getDay() === 5) s = NO;
      else if (book[k]) { s = NEWC; nm = book[k]; }
      else if (app[k]) s = BUSY;
      else s = FREE;
      row.push(s, nm);
      if (ds >= td && s === FREE) free.push(label_(d, h));
      if (ds >= td && s === NEWC) used.push(label_(d, h));
    });
    outv.push(row);
  });
  sh.getRange(4, 3, n, 4).setValues(outv);
  /* الليستة ديال البلايص الخاويين (للدرية) */
  let S = sh_(SH_S);
  if (!S) { S = ss_().insertSheet(SH_S); S.hideSheet(); }
  const L = free.concat(used);
  S.getRange(1, 1, Math.max(S.getMaxRows(), 1), 1).clearContent();
  if (S.getMaxRows() < L.length) S.insertRowsAfter(S.getMaxRows(), L.length - S.getMaxRows() + 10);
  if (L.length) S.getRange(1, 1, L.length, 1).setValues(L.map(function (x) { return [x]; }));
  return { ok: true, free: free.length, days: n };
}

/* ===== ملي الدرية كتختار موعد : كنتأكدو أنه خاوي، و كنصيفطو ليك إيميل ===== */
/* الحالة و التاريخ كيتعمرو بوحدهم : عندو موعد = تأكد، ما عندوش = في الانتظار */
function auto_(R) {
  const C = R.C, sh = R.sh, td = Utilities.formatDate(new Date(), 'Africa/Casablanca', 'dd/MM/yyyy');
  R.list.forEach(function (x) {
    /* الحالة : عندو موعد = تأكد · 4 د المحاولات بلا جواب (ولا « ملغي » ف ملاحظات) = ملغي · 1-3 = ما جاوبش · والو = في الانتظار */
    if (C.st >= 0) {
      const n = C.tries >= 0 ? +(String(x.r[C.tries] || '').match(/\d/) || [0])[0] : 0, nt = C.note >= 0 ? String(x.r[C.note] || '') : '';
      const want = x.slot ? 'تأكد' : (n >= 4 || /ملغي/.test(nt)) ? 'ملغي' : n >= 1 ? 'ما جاوبش' : 'في الانتظار';
      if (x.st !== want) { sh.getRange(x.row, C.st + 1).setValue(want); x.st = want; }
    }
    if (C.at >= 0 && !x.r[C.at]) sh.getRange(x.row, C.at + 1).setValue(td);
  });
}
function onEditX(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  if (sh.getSheetId() !== 1 || e.range.getRow() < 3) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const R = rows_(), C = R.C, app = JSON.parse(PropertiesService.getScriptProperties().getProperty('APP') || '{}'), td = today_();
    const P = PropertiesService.getDocumentProperties();
    const r0 = e.range.getRow(), r1 = r0 + e.range.getNumRows() - 1, taken = {};
    R.list.forEach(function (x) {
      if (!x.slot || /ملغي/.test(x.st)) return;
      const k = x.slot.d + '|' + x.slot.h, cell = sh.getRange(x.row, C.slot + 1);
      const bad = x.slot.d < td || app[k] || taken[k] || (x.slot.h === 'am' && new Date(x.slot.d + 'T12:00:00').getDay() === 5);
      if (bad && x.row >= r0 && x.row <= r1) {
        cell.clearContent();
        ss_().toast('هاد البلاصة عامرة، ختاري وحدة خاوية من الليستة', 'GHAMIA', 6);
        return;
      }
      taken[k] = x.row;
      /* إيميل ليك على كل زبون جديد عندو موعد */
      /* notification وحدة ف كل زبون : غير ملي كيكونو السمية + التيليفون + الموعد */
      const ph9 = x.phone.replace(/\D/g, '').slice(-9);
      if (ph9.length < 9) return;
      const id = 'N|' + ph9 + '|' + k;
      if (!P.getProperty('NV2')) { R.list.forEach(function (y) { const p9 = y.phone.replace(/\D/g, '').slice(-9); if (y.slot && p9.length === 9 && (y.row < r0 || y.row > r1)) P.setProperty('N|' + p9 + '|' + y.slot.d + '|' + y.slot.h, '1'); }); P.setProperty('NV2', '1'); }
      if (!P.getProperty(id)) {
        P.setProperty(id, '1');
        try {
          const r = x.r;
          try {
            const sl = String(r[C.slot] || '').replace(/\/\d{4}/, '');
            push_('✅ تأكد · ' + x.name,
              '📞 خاصك تعيط ليه : ' + x.phone + '\n📍 ' + (String(r[C.city] || '').trim() || '—') + '  ·  🪟 ' + (r[C.nbw] || '?') + ' شراجم\n📅 ' + sl);
          } catch (er) {}
        } catch (err) {}
      }
    });
    /* 📞 المحاولات : 4 د المرات، و بين كل محاولة و محاولة 2 سوايع. الرابعة بلا جواب = ملغي */
    if (C.tries >= 0) R.list.forEach(function (x) {
      if (x.row < r0 || x.row > r1) return;
      const cell = sh.getRange(x.row, C.tries + 1), v = String(x.r[C.tries] || ''), n = +(v.match(/\d/) || [0])[0];
      const key = 'A|' + x.phone.replace(/\D/g, '').slice(-9), prev = JSON.parse(P.getProperty(key) || '{"n":0,"t":0}'), now = Date.now();
      if (n === prev.n) return;
      const back = function (msg) { cell.setValue(prev.n ? 'ما جاوبش ' + prev.n : ''); ss_().toast(msg, 'GHAMIA', 8); };
      if (n < prev.n) { if (!n) { P.deleteProperty(key); cell.clearNote(); } else { P.setProperty(key, JSON.stringify({ n: n, t: prev.t })); } return; }
      if (n !== prev.n + 1) return back('ختاري المحاولة ' + (prev.n + 1) + ' (وحدة ب وحدة)');
      if (prev.n && now - prev.t < 2 * 36e5) return back('مازال ما دازوش 2 سوايع : عاودي عيطي من ' + Utilities.formatDate(new Date(prev.t + 2 * 36e5), TZ, 'HH:mm'));
      P.setProperty(key, JSON.stringify({ n: n, t: now }));
      if (n < 4) cell.setNote('المحاولة ' + (n + 1) + ' : من ' + Utilities.formatDate(new Date(now + 2 * 36e5), TZ, 'HH:mm'));
      else { cell.setNote('4 د المحاولات : ملغي'); push_('📵 ما كيجاوبش · ' + x.name, '4 د المحاولات و ما جاوبش · ملغي\n☎ ' + x.phone + '  ·  📍 ' + (String(x.r[C.city] || '').trim() || '—')); }
    });
    try { auto_(rows_()); } catch (er) {}
    render_();
  } finally { lock.releaseLock(); }
}

/* ===== الإشعار ف التيليفون باللوغو (OneSignal) =====
   الـ key ما كتكتبش هنا : حل الجدول ← المينيو « 📅 GHAMIA » ← « 🔑 الـ key ديال OneSignal » */
function osKey_() { return PropertiesService.getScriptProperties().getProperty('OS_KEY') || ''; }
function setOsKey() {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt('🔑 OneSignal', 'لصق هنا الـ REST API Key (كيبدا ب os_v2_app_…)', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const k = r.getResponseText().trim().replace(/^['"]|['"]$/g, '');
  if (k.indexOf('os_') !== 0) { ui.alert('هاد الـ key ماشي صحيح، خاصو يبدا ب os_'); return; }
  PropertiesService.getScriptProperties().setProperty('OS_KEY', k);
  const res = push_('🆕 GHAMIA & CO', 'تجربة : الإشعار باللوغو خدام ✅');
  ui.alert('✅ تحفظ الـ key.\n\nالجواب ديال OneSignal :\n' + String(res).slice(0, 300));
}
const OS_APP = '6f640b0c-6c63-4edd-b70c-058466eb57d1';
function push_(title, body) {
  const OS_KEY = osKey_();
  if (!OS_KEY || OS_KEY.indexOf('os_') !== 0) return 'ما كاينش الـ key';
  try {
    /* كيتصيفط لكل الأجهزة لي فعّلو الإشعارات (غير التيليفون ديالك) */
    const r = UrlFetchApp.fetch('https://api.onesignal.com/notifications', { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Key ' + OS_KEY },
      payload: JSON.stringify({ app_id: OS_APP, target_channel: 'push', priority: 10, ios_interruption_level: 'time_sensitive', included_segments: ['Total Subscriptions'],
        headings: { en: title, ar: title }, contents: { en: body, ar: body }, url: 'https://formuler-ghamia.github.io/systeme-travaill/' }) });
    const t = r.getResponseCode() + ' ' + r.getContentText();
    Logger.log(t);
    return t;
  } catch (e) { Logger.log(String(e)); return String(e); }
}
function testPush() { Logger.log(push_('🆕 GHAMIA & CO', 'تجربة : الإشعار باللوغو خدام ✅')); }

/* ===== الإيميل باللوغو ديال GHAMIA & CO ===== */
const LOGO = 'https://formuler-ghamia.github.io/systeme-travaill/icon-192.png';
function esc_(t) { return String(t == null ? '' : t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function mail_(subject, title, color, rows, phone, footer) {
  const ph = String(phone || '').replace(/\D/g, '').slice(-9);
  const tr = rows.map(function (r) { return '<tr><td style="padding:9px 12px;color:#6B7280;font-size:14px;white-space:nowrap">' + esc_(r[0]) + '</td><td style="padding:9px 12px;font-size:15px;font-weight:bold;color:#111">' + esc_(r[1]) + '</td></tr>'; }).join('');
  const btn = function (href, txt, bg, fg) { return '<a href="' + href + '" style="display:inline-block;margin:4px;padding:12px 18px;border-radius:12px;background:' + bg + ';color:' + fg + ';font-weight:bold;font-size:15px;text-decoration:none">' + txt + '</a>'; };
  const html = '<div dir="rtl" style="background:#F3F4F6;padding:18px 10px;font-family:Arial,sans-serif"><div style="max-width:520px;margin:auto;background:#fff;border-radius:18px;overflow:hidden;border:1px solid #E5E7EB">'
    + '<div style="background:#0B0B0C;padding:18px;text-align:center"><img src="' + LOGO + '" width="64" height="64" alt="GHAMIA & CO" style="border-radius:14px;display:block;margin:0 auto 8px"><div style="color:#C8FF00;font-size:20px;font-weight:bold;letter-spacing:1px">GHAMIA &amp; CO</div><div style="color:#9CA3AF;font-size:12px">ستائر حسب المقاس</div></div>'
    + '<div style="background:' + color + ';color:#fff;text-align:center;padding:12px;font-size:18px;font-weight:bold">' + esc_(title) + '</div>'
    + '<table style="width:100%;border-collapse:collapse">' + tr + '</table>'
    + (ph ? '<div style="text-align:center;padding:14px 10px 6px">' + btn('tel:0' + ph, '📞 عيط ليه', '#C8FF00', '#0B0B0C') + btn('https://wa.me/212' + ph, '💬 واتساب', '#25D366', '#fff') + '</div>' : '')
    + '<div style="text-align:center;color:#6B7280;font-size:13px;padding:8px 14px 18px">' + esc_(footer || '') + '</div></div></div>';
  const text = title + '\n\n' + rows.map(function (r) { return r[0] + ' : ' + r[1]; }).join('\n') + (ph ? '\n\nواتساب : https://wa.me/212' + ph : '') + '\n\n' + (footer || '');
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: 'GHAMIA & CO · ' + subject, body: text, htmlBody: html, name: 'GHAMIA & CO' });
  /* كنحطو الإيميل ف الدوسي « GHAMIA » ف Gmail بوحدو */
  try {
    Utilities.sleep(1500);
    const lb = GmailApp.getUserLabelByName('GHAMIA') || GmailApp.createLabel('GHAMIA');
    GmailApp.search('subject:"GHAMIA & CO" -label:GHAMIA newer_than:2d').forEach(function (t) { t.addLabel(lb); });
  } catch (e) {}
}

/* ===== الكوميسيون ديال الدرية ===== */
function comm_(list) {
  const R = rows_(), C = R.C;
  if (C.comm < 0 || !list.length || !R.list.length) return 0;
  const want = {}, nb = {}; list.forEach(function (x) { want[x.k] = x.v; if (+x.nb > 0) nb[x.k] = +x.nb; });
  let c = 0;
  R.list.forEach(function (x) {
    const k = x.phone.replace(/\D/g, '').slice(-9) + '|' + x.name;
    if (want[k] != null && want[k] !== x.r[C.comm]) { R.sh.getRange(x.row, C.comm + 1).setValue(want[k]); c++; }
    /* عدد الشراجم : لي ف الدوفي ديال التطبيق هو الصحيح */
    if (nb[k] && C.nbw >= 0 && +x.r[C.nbw] !== nb[k]) { R.sh.getRange(x.row, C.nbw + 1).setValue(nb[k]); c++; }
  });
  return c;
}

function tick() { const l = LockService.getScriptLock(); l.waitLock(20000); try { try { auto_(rows_()); } catch (er) {} render_(); } finally { l.releaseLock(); } }

/* ===== تذكير ليك 12 ساعة قبل كل موعد ديال الدرية ===== */
function remind_() {
  const R = rows_(), C = R.C, P = PropertiesService.getDocumentProperties(), now = Date.now();
  R.list.forEach(function (x) {
    if (!x.slot || /ملغي/.test(x.st)) return;
    const t = start_(x.slot.d, x.slot.h).getTime(), left = t - now;
    if (left <= 0 || left > MIN_H * 36e5) return;
    const id = 'R|' + x.phone.replace(/\D/g, '').slice(-9) + '|' + x.name + '|' + x.slot.d + '|' + x.slot.h;
    if (P.getProperty(id)) return;
    P.setProperty(id, '1');
    const r = x.r;
    try {
      mail_('⏰ عيط ل ' + x.name + ' · ' + r[C.slot], '⏰ عيط دابا للزبون', '#EA580C',
        [['الاسم', x.name], ['التيليفون', x.phone], ['المدينة / الحي', r[C.city] || ''], ['عدد الشراجم', r[C.nbw] || ''], ['الموعد', r[C.slot]], ['ملاحظات', C.note >= 0 ? r[C.note] || '' : '']],
        x.phone, 'فيكسي معاه الساعة بالضبط، و من بعد ورك « ✓ هضرت معاه » ف التطبيق.');
    } catch (e) {}
  });
}

/* ===== اللون الخضر ديال الدوسي GHAMIA ف Gmail =====
   خاص تزيد « Gmail API » ف Services (+) ف اليسار، من بعد ختار couleurGHAMIA ← Exécuter */
function couleurGHAMIA() {
  GmailApp.getUserLabelByName('GHAMIA') || GmailApp.createLabel('GHAMIA');
  const L = Gmail.Users.Labels.list('me').labels.filter(function (l) { return l.name === 'GHAMIA'; })[0];
  Gmail.Users.Labels.patch({ color: { backgroundColor: '#16a765', textColor: '#ffffff' } }, 'me', L.id);
}

/* ===== البوطونة ديال الدرية : « أقرب موعد خاوي » ف المينيو GHAMIA ===== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('📅 GHAMIA').addItem('أقرب موعد خاوي', 'nearest').addSeparator().addItem('🔑 الـ key ديال OneSignal', 'setOsKey').addToUi();
}
function nearest() {
  const S = sh_(SH_S), n = S ? S.getLastRow() : 0;
  const L = n ? S.getRange(1, 1, Math.min(n, 6), 1).getValues().map(function (r) { return String(r[0]); }).filter(String) : [];
  const td = today_();
  const ok = L.filter(function (x) { const p = parse_(x); return p && p.d >= td; }).slice(0, 4);
  const html = '<div dir="rtl" style="font-family:Arial;padding:6px">' + (ok.length
    ? '<p style="margin:0 0 10px;color:#555">قولي للزبون :</p>' + ok.map(function (x, i) {
      return '<div style="padding:12px 14px;margin-bottom:8px;border-radius:12px;font-size:17px;font-weight:bold;background:' + (i ? '#F3F4F6' : '#D1FADF') + ';color:' + (i ? '#111' : '#166534') + '">' + (i ? '' : '⭐ ') + x + '</div>';
    }).join('') + '<p style="margin:10px 0 0;color:#777;font-size:13px">من بعد ختاري نفس الموعد ف « الموعد » ف الزبناء.</p>'
    : '<p style="font-size:16px">ما كاين حتى موعد خاوي دابا.</p>') + '</div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(380).setHeight(360), 'أقرب موعد خاوي');
}

/* ===== مرة وحدة : الإذن، الحماية، الليستة، و الـ trigger ===== */
function autoriser() {
  try { UrlFetchApp.fetch('https://api.onesignal.com/', { muteHttpExceptions: true }); } catch (e) {}
  try { GmailApp.getUserLabelByName('GHAMIA') || GmailApp.createLabel('GHAMIA'); } catch (e) {}
  const ss = ss_(), me = Session.getEffectiveUser();
  render_();
  /* الدرية ما تقدرش تبدل صفحة المواعيد، غير تشوفها */
  [SH_R, SH_S].forEach(function (nm) {
    const sh = sh_(nm);
    sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
    const p = sh.protect().setDescription('GHAMIA : غير التطبيق كيبدل هنا');
    p.addEditor(me); p.removeEditors(p.getEditors().filter(function (u) { return u.getEmail() !== me.getEmail(); }));
    if (p.canDomainEdit()) p.setDomainEdit(false);
  });
  /* الموعد : غير من الليستة ديال البلايص الخاويين */
  const C = sh_(SH_C), K = cols_(C);
  const rule = SpreadsheetApp.newDataValidation().requireValueInRange(sh_(SH_S).getRange('A1:A1000'), true)
    .setAllowInvalid(false).setHelpText('ختاري موعد خاوي من الليستة').build();
  C.getRange(3, K.slot + 1, 298, 1).setDataValidation(rule);
  /* الدرية كتبدل غير : الموعد، عدد الشراجم، ملاحظات، اللوكاليزاسيون. الباقي محمي */
  C.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) { p.remove(); });
  const lock_ = function (rg, d) { const p = rg.protect().setDescription('GHAMIA : ' + d);
    p.addEditor(me); p.removeEditors(p.getEditors().filter(function (u) { return u.getEmail() !== me.getEmail(); }));
    if (p.canDomainEdit()) p.setDomainEdit(false); };
  lock_(C.getRange(1, 1, 2, C.getMaxColumns()), 'العناوين');
  [[K.at, 'التاريخ كيجي بوحدو'], [K.name, 'السمية كتجي من الفورمولير'], [K.phone, 'التيليفون كيجي من الفورمولير'], [K.city, 'المدينة كتجي من الفورمولير'],
   [K.st, 'الحالة كتبدل بوحدها'], [K.comm, 'الكوميسيون كيتعمر بوحدو']].forEach(function (x) { if (x[0] >= 0) lock_(C.getRange(3, x[0] + 1, 298, 1), x[1]); });
  /* الـ trigger ديال التعديل */
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'onEditX') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onEditX').forSpreadsheet(ss).onEdit().create();
  /* كل ساعة : كتتحين الليستة ديال البلايص */
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'tick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyHours(1).create();
  /* كل دقيقة : الزبناء الجداد من الفورمولير كيدخلو ل « الزبناء » */
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'leads') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('leads').timeBased().everyMinutes(1).create();
  leads();
  MailApp.getRemainingDailyQuota();
}


/* ===== الفورمولير → الجدول ديال الدرية =====
   كل زبون جديد كيعمر الفورمولير (Google Sheet « Ghamia&Co » ← Zbayn) كيتزاد هنا ف « الزبناء » :
   التاريخ، السمية، التيليفون، المدينة، و السؤال ف « ملاحظات ». الزبناء القدام ما كيتزادوش. */
const LEADS_ID = '1wzNsO_RbikoFVtBkARZpciNCNS7JtitlvHTZ2R-YNqg', LEADS_SHEET_ID = 0;
function leads() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;
  try {
    const src = SpreadsheetApp.openById(LEADS_ID).getSheets().filter(function (x) { return x.getSheetId() === LEADS_SHEET_ID; })[0];
    if (!src) return;
    const SP = PropertiesService.getScriptProperties(), last = src.getLastRow();
    let done = +SP.getProperty('LEAD_ROW') || 0;
    if (!done) { SP.setProperty('LEAD_ROW', String(last)); return; }   /* أول مرة : كنبداو من دابا */
    if (last <= done) return;
    const H = src.getRange(1, 1, 1, src.getLastColumn()).getValues()[0].map(String),
      f = function (re) { for (let i = 0; i < H.length; i++) if (re.test(H[i])) return i; return -1; },
      iD = f(/^date/i), iN = f(/smiya|nom|name/i), iP = f(/tele|phone/i), iC = f(/mdina|ville|city/i), iQ = f(/^soal$/i), iT = f(/toub/i), iS = f(/seka/i), iM = f(/mesures/i);
    const rows = src.getRange(done + 1, 1, last - done, H.length).getValues();
    const R = rows_(), C = R.C, have = {};
    R.list.forEach(function (x) { have[x.phone.replace(/\D/g, '').slice(-9)] = 1; });
    const out = [];
    rows.forEach(function (r) {
      const name = String(r[iN] || '').trim(), ph = String(r[iP] || '').trim(), p9 = ph.replace(/\D/g, '').slice(-9);
      if (!name || p9.length < 9 || have[p9]) return;
      have[p9] = 1;
      const d = r[iD] instanceof Date ? r[iD] : null, dt = d ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy') : (String(r[iD] || '').slice(0, 10) || Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy'));
      const note = [iQ >= 0 && r[iQ] ? 'سؤال : ' + r[iQ] : '', iT >= 0 && r[iT] ? 'التوب : ' + r[iT] : '', iS >= 0 && r[iS] ? 'السكة : ' + r[iS] : '', iM >= 0 && r[iM] ? 'المقاسات : ' + r[iM] : ''].filter(String).join(' · ');
      const row = new Array(C.n).fill('');
      row[C.at] = dt; row[C.name] = name; row[C.phone] = (p9.length === 9 && !/^\+/.test(ph) ? '0' + p9 : ph);
      if (C.city >= 0) row[C.city] = String(r[iC] || '').trim();
      if (C.st >= 0) row[C.st] = 'في الانتظار';
      if (C.note >= 0) row[C.note] = note;
      out.push(row);
    });
    if (out.length) {
      out.forEach(function (row) { try { push_('📝 طلب جديد · ' + row[C.name], '📍 ' + (row[C.city] || '—') + '\nالدرية غادي تعيط ليه'); } catch (er) {} });
      const sh = R.sh, start = Math.max(sh.getLastRow() + 1, 3);
      sh.getRange(start, 1, out.length, C.n).setNumberFormat('@').setValues(out);
      if (C.slot >= 0) sh.getRange(start, C.slot + 1, out.length, 1).setNumberFormat('General');
    }
    SP.setProperty('LEAD_ROW', String(last));
  } finally { lock.releaseLock(); }
}
