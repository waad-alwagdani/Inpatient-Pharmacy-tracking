/**
 * Medication error reports (Just Culture, non-punitive) — Pharmacy Tracker by WaadAlwagdani
 * Standalone project of the QUALITY department — bound to the quality spreadsheet, separate from the inpatient
 * pharmacy project. Public form = this project's /exec link. Reports (with patient MRN) stay in this spreadsheet only.
 * Files: Code (this file) + MedError (HTML). Run setupQuality() once from the editor.
 */
const MER = {
  TAB: 'Medication Error Reports', STAFF_TAB: 'Staff_Directory', FORM_TAB: 'Formulary',
  HEAD: ['Ref', 'Timestamp', 'Incident Date', 'Location / Unit', 'Reporter Serial', 'Reporter Name', 'Reporter Specialty', 'Patient MRN', 'Age Group',
    'Process Stage', 'Involved Discipline (auto)', 'Medication', 'Route (auto)', 'Error Category', 'Specific Error Type', 'Action Taken', 'Other Action', 'Patient Gender', 'Pregnant', 'Notes', 'Detected By'],
  UNITS: ['Outpatient Pharmacy', 'Inpatient Pharmacy', 'ER', 'ICU', 'CCU', 'NICU', 'Burn Unit', 'MMW', 'FMW', 'MSW', 'FSW', 'IV Room', 'Clinical Pharmacy'],
  AGES: ['Neonate <28d', 'Pediatric 1m–12y', 'Adolescent 13–17y', 'Adult 18–64y', 'Geriatric ≥65y'],
  STAGES: { 'Ordering / Prescribing': 'Medical (Physician)', 'Transcribing / Verifying': 'Pharmacy / Nursing', 'Dispensing / Delivering': 'Pharmacy', 'Administering': 'Nursing', 'Monitoring / Reporting': 'Multidisciplinary' },
  DETECTORS: ['Physician', 'Pharmacist', 'Assistant Pharmacist', 'Nurse', 'Patient / Caregiver', 'Technologist / Radiologist', 'Other'],
  SPECIALTIES: ['Physician', 'Nurse', 'Pharmacist', 'Pharmacy technician', 'Other'],
  ERRORS: {"Ordering / Prescribing": [["Improper Drug Selection", "اختيار دواء غير مناسب للحالة"], ["Wrong Dose: Overdose / Underdose", "جرعة زائدة أو ناقصة"], ["Contraindicated / Allergy", "وصف دواء يسبب حساسية للمريض"], ["Drug-Drug Interaction", "وجود تعارض دوائي خطير"], ["Duplicate Therapy", "تكرار علاج من نفس الفئة الدوائية"], ["Illegible / Unapproved Abbreviation", "استخدام اختصارات غير معتمدة أو خط غير واضح"], ["Other", "أخرى"]], "Transcribing / Verifying": [["Wrong Drug/Strength Entry", "خطأ في إدخال اسم الدواء أو تركيزه في النظام"], ["Wrong Dose/Frequency Entry", "خطأ في إدخال الجرعة أو عدد مرات الإعطاء"], ["Duplicate Order Entry", "تكرار إدخال الوصفة مرتين"], ["Overriding System Alerts", "تجاهل تنبيهات النظام حول الحساسية أو التعارضات"], ["Misinterpretation of Verbal Order", "سوء فهم الأوامر الشفهية أو الهاتفية"], ["Other", "أخرى"]], "Dispensing / Delivering": [["LASA Error", "الخلط بين أدوية متشابهة في الشكل أو الاسم"], ["Compounding / Dilution Error", "خطأ في تحضير أو تخفيف المحاليل والجرعات"], ["Labeling Error", "خطأ في الملصق التعريفي أو تبديل أدوية المرضى"], ["Expired / Improper Storage", "صرف دواء منتهي الصلاحية أو محفوظ بطريقة خاطئة"], ["Wrong Quantity Dispensed", "صرف كمية زائدة أو ناقصة"], ["Delayed Delivery", "تأخير في توصيل الدواء للقسم"], ["Other", "أخرى"]], "Administering": [["Wrong Patient", "إعطاء الدواء للمريض الخطأ"], ["Wrong Medication", "إعطاء دواء خاطئ"], ["Wrong Dose", "إعطاء جرعة زائدة أو ناقصة"], ["Wrong Time", "إعطاء الدواء في توقيت خاطئ"], ["Wrong Route", "الإعطاء بطريقة خاطئة، مثل وريدي بدل عضلي"], ["Omission Error", "نسيان أو إغفال إعطاء الجرعة"], ["Wrong IV Rate", "ضبط سرعة مضخة المحاليل الوريدية بشكل خاطئ"], ["Documentation Error", "عدم توثيق إعطاء الدواء في الملف"], ["Other", "أخرى"]], "Monitoring / Reporting": [["Failure to Order/Review Labs", "عدم طلب أو مراجعة التحاليل المخبرية اللازمة"], ["Delayed ADR Recognition", "التأخر في رصد الأعراض الجانبية أو التسمم الدوائي"], ["Failure to Act on Results", "عدم إيقاف أو تعديل الدواء رغم ظهور نتائج حرجة"], ["Failure to Report Error / Near Miss", "عدم الإبلاغ عن خطأ دوائي أو خطأ وشيك"], ["Other", "أخرى"]]},   // per stage: [English, Arabic]
  ACTIONS: ['Notify physician / Corrected', 'Staff awareness', 'Medication area arrangement', 'Near miss intercepted', 'Other'],
  RATE: 40   // max reports per 10 minutes (whole form) — stops floods from the public link
};

function merTxt_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n).replace(/^[=+\-@]/, "'$&"); }
function merRoute_(name, form) {
  const u = (String(name) + ' ' + String(form || '')).toUpperCase();
  if (/OPHTH|EYE|INTRAOCULAR|GTT\. ?OPH/.test(u)) return 'Ophthalmic';
  if (/\bOTIC|EAR\b/.test(u)) return 'Otic';
  if (/NASAL/.test(u)) return 'Nasal';
  if (/INHAL|NEBUL|\bINH\b|\bNEB\b/.test(u)) return 'Inhalation';
  if (/SUPP|RECTAL/.test(u)) return 'Rectal';
  if (/CREAM|\bCR\.|GEL|OINT|LOTION|TOPICAL|PATCH/.test(u)) return 'Topical';
  if (/PEN\b|SC\b|SUBCUT|PREFILLED/.test(u)) return 'Subcutaneous';
  if (/INJ|INFUSION|\bIV\b|VIAL|AMP/.test(u)) return 'Intravenous';
  if (/TAB|CAP|SYR|SUSP|ORAL|SOL\.|DROPS? ORAL|SACHET|POWDER/.test(u)) return 'Oral';
  return 'Formulary derived';
}
function merQualSheet_() { return SpreadsheetApp.getActive(); }   // this project lives in the quality sheet itself

/** Public: everything the form needs (no patient data, no staff list). */
function merConfig() {
  const ss = SpreadsheetApp.getActive(), drugs = [], units = MER.UNITS.slice();
  const f = ss.getSheetByName(MER.FORM_TAB);
  if (f && f.getLastRow() > 1) f.getRange(2, 1, f.getLastRow() - 1, 2).getValues().forEach(function (r) { const n = String(r[0]).trim(); if (n) drugs.push({ n: n, r: String(r[1]).trim() || merRoute_(n) }); });
  const u = ss.getSheetByName('Units');
  if (u && u.getLastRow() > 1) u.getRange(2, 1, u.getLastRow() - 1, 1).getValues().forEach(function (r) { const x = String(r[0]).trim(); if (x && units.indexOf(x) === -1) units.push(x); });
  const seen = {};
  return { ready: true, units: units, ages: MER.AGES, stages: Object.keys(MER.STAGES), specialties: MER.SPECIALTIES, errors: MER.ERRORS, actions: MER.ACTIONS, detectors: MER.DETECTORS,
    drugs: drugs.filter(function (d) { const k = d.n.toUpperCase(); if (seen[k]) return false; seen[k] = 1; return true; }).sort(function (a, b) { return a.n < b.n ? -1 : 1; }) };
}

/** Public: badge/serial → name & specialty, from the quality sheet's Staff_Directory tab (Serial_No, Employee_Name, Department, Specialty). */
function merStaff(serial) {
  serial = String(serial || '').trim(); if (!/^[A-Za-z0-9-]{1,20}$/.test(serial)) return null;
  try {
    const s = merQualSheet_().getSheetByName(MER.STAFF_TAB); if (!s || s.getLastRow() < 2) return null;
    const r = s.getRange(2, 1, s.getLastRow() - 1, 4).getValues().filter(function (x) { return String(x[0]).trim() === serial; })[0];
    return r ? { name: String(r[1]).trim(), dept: String(r[2]).trim(), specialty: String(r[3]).trim() } : null;
  } catch (e) { return null; }
}

/** Public: staff of one unit (name + specialty only), from Staff_Directory (Serial_No, Employee_Name, Department, Specialty). */
function merUnitStaff(unit) {
  unit = String(unit || '').trim(); if (!unit) return [];
  try {
    const s = merQualSheet_().getSheetByName(MER.STAFF_TAB); if (!s || s.getLastRow() < 2) return [];
    const seen = {};
    return s.getRange(2, 1, s.getLastRow() - 1, 4).getValues()
      .filter(function (r) { return String(r[1]).trim() && String(r[2]).split(/[,،]/).map(function (x) { return x.trim().toLowerCase(); }).indexOf(unit.toLowerCase()) > -1; })
      .map(function (r) { return { name: String(r[1]).trim(), specialty: String(r[3]).trim() }; })
      .filter(function (x) { if (seen[x.name]) return false; seen[x.name] = 1; return true; })
      .sort(function (a, b) { return a.name.localeCompare(b.name); });
  } catch (e) { return []; }
}

/** Public: submit a report. submissionId makes a retry safe. */
function merSubmit(p) {
  p = p || {};
  const errs = [], need = function (k, ok) { if (!ok) errs.push(k); };
  const allowed = (MER.ERRORS[p.stage] || []).map(function (x) { return x[0]; });
  const errs2 = Array.isArray(p.errors) ? p.errors.filter(function (e, i, a) { return allowed.indexOf(e) > -1 && a.indexOf(e) === i; }) : [];
  const errOther = merTxt_(p.errOther, 200);
  const date = String(p.incidentDate || '');
  need('incidentDate', /^\d{4}-\d{2}-\d{2}$/.test(date) && new Date(date + 'T00:00:00') <= new Date());
  need('location', merTxt_(p.location, 60).length > 0);
  need('mrn', /^[A-Za-z0-9-]{3,20}$/.test(String(p.mrn || '').trim()));
  need('name', merTxt_(p.name, 80).length > 1);
  const roster = merUnitStaff(p.location);
  if (roster.length) need('name', roster.some(function (x) { return x.name === String(p.name || '').trim(); }));   // must be picked from the unit's list
  need('gender', ['Male', 'Female'].indexOf(p.gender) > -1);
  need('age', MER.AGES.indexOf(p.age) > -1);
  need('stage', !!MER.STAGES[p.stage]);
  need('detected', MER.DETECTORS.indexOf(p.detected) > -1);
  need('medication', merTxt_(p.medication, 120).length > 1);
  need('error', errs2.length > 0);
  need('errOther', errs2.indexOf('Other') === -1 || errOther.length > 1);
  const acts = Array.isArray(p.actions) ? p.actions.filter(function (a, i, x) { return MER.ACTIONS.indexOf(a) > -1 && x.indexOf(a) === i; }) : [];
  need('actions', acts.length > 0);
  need('other', acts.indexOf('Other') === -1 || merTxt_(p.other, 200).length > 1);
  if (errs.length) throw new Error('VALIDATION:' + errs.join(','));

  const cache = CacheService.getScriptCache(), sub = String(p.submissionId || '').slice(0, 64);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (sub) { const prev = cache.get('mer.sub.' + sub); if (prev) return JSON.parse(prev); }
    const n = Number(cache.get('mer.rate') || 0); if (n >= MER.RATE) throw new Error('TOO_MANY');
    cache.put('mer.rate', String(n + 1), 600);
    const ss = merQualSheet_();
    let sh = ss.getSheetByName(MER.TAB);
    if (!sh) { sh = ss.insertSheet(MER.TAB); sh.getRange(1, 1, 1, MER.HEAD.length).setValues([MER.HEAD]).setFontWeight('bold').setBackground('#1c1c1c').setFontColor('#ffffff'); sh.setFrozenRows(1); }
    if (sh.getLastColumn() < MER.HEAD.length) sh.getRange(1, 1, 1, MER.HEAD.length).setValues([MER.HEAD]).setFontWeight('bold').setBackground('#1c1c1c').setFontColor('#ffffff');
    const now = new Date(), ref = 'ME-' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 90 + 10);
    const med = merTxt_(p.medication, 120);
    sh.appendRow([ref, now, date, merTxt_(p.location, 60), '', merTxt_(p.name, 80), (roster.filter(function (x) { return x.name === String(p.name || '').trim(); })[0] || {}).specialty || '', merTxt_(p.mrn, 20), p.age,
      p.stage, MER.STAGES[p.stage], med, merTxt_(p.route, 40) || merRoute_(med), p.stage, errs2.map(function (e) { return e === 'Other' ? 'Other: ' + errOther : e; }).join('; '), acts.join(', '), merTxt_(p.other, 200), p.gender,
      p.gender === 'Female' && /^(Adult|Geriatric)/.test(p.age) && p.pregnant === true ? 'Yes' : '', merTxt_(p.note, 1000), p.detected]);
    const res = { ok: true, ref: ref };
    if (sub) cache.put('mer.sub.' + sub, JSON.stringify(res), 21600);
    return res;
  } finally { lock.releaseLock(); }
}


/* ------------------------------ web app + one-time setup ------------------------------ */
/** Writes this form's public link into the quality sheet (page "Settings") so the platform shows it automatically. */
function saveFormLink_() {
  const url = ScriptApp.getService().getUrl(); if (!url) return '';
  const ss = SpreadsheetApp.getActive(); let sh = ss.getSheetByName('Settings');
  if (!sh) { sh = ss.insertSheet('Settings'); sh.getRange(1, 1, 1, 2).setValues([['Key', 'Value']]).setFontWeight('bold'); }
  const n = sh.getLastRow(), keys = n > 1 ? sh.getRange(2, 1, n - 1, 2).getValues() : [];
  const i = keys.map(function (r) { return r[0]; }).indexOf('FORM_URL');
  if (i === -1) sh.appendRow(['FORM_URL', url]); else if (keys[i][1] !== url) sh.getRange(i + 2, 2).setValue(url);
  return url;
}
function doGet() {
  try { if (!CacheService.getScriptCache().get('formLinkSaved')) { saveFormLink_(); CacheService.getScriptCache().put('formLinkSaved', '1', 21600); } } catch (e) {}
  // the form page may have been saved under any of these names
  let page = null;
  ['MedError', 'QualityApp_MedError', 'QualityApp MedError', 'QualityApp_MedError.html'].some(function (n) { try { const t = HtmlService.createTemplateFromFile(n); t.boot = merBoot_(); page = t.evaluate(); return true; } catch (e) { return false; } });
  if (!page) return HtmlService.createHtmlOutput('<p style="font-family:Arial;padding:30px">Form page file is missing — add an HTML file named MedError.</p>');
  return page.setTitle('Medication Safety Report · بلاغ خطأ دوائي')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/** Everything the form needs, embedded in the page (no extra round trips) and cached for 10 minutes. */
function merBoot_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('mer.boot');
  if (hit) return hit;
  const staff = {};
  try {
    const s = merQualSheet_().getSheetByName(MER.STAFF_TAB);
    if (s && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 4).getValues().forEach(function (r) {
      const name = String(r[1]).trim(); if (!name) return;
      String(r[2]).split(/[,،]/).map(function (x) { return x.trim().toLowerCase(); }).filter(String).forEach(function (u) {
        const l = staff[u] || (staff[u] = []); if (!l.some(function (x) { return x.name === name; })) l.push({ name: name, specialty: String(r[3]).trim() }); });
    });
    Object.keys(staff).forEach(function (u) { staff[u].sort(function (a, b) { return a.name.localeCompare(b.name); }); });
  } catch (e) {}
  const out = JSON.stringify({ c: merConfig(), s: staff }).replace(/</g, '\\u003c');
  try { if (out.length < 95000) cache.put('mer.boot', out, 600); } catch (e) {}
  return out;
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Medication safety · السلامة الدوائية')
    .addItem('Send form link to all departments · إرسال الرابط لكل الأقسام', 'sendFormToAll')
    .addItem('Send form link to an email · إرسال الرابط لبريد', 'sendFormToEmail')
    .addSeparator()
    .addItem('Setup / refresh dashboard · إعداد وتحديث اللوحة', 'setupQuality').addToUi();
}

/** Run once (and any time to rebuild the Dashboard tab). */
function setupQuality() {
  const ss = SpreadsheetApp.getActive();
  const mk = function (name, head) {
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1c1c1c').setFontColor('#ffffff'); sh.setFrozenRows(1); }
    return sh;
  };
  mk(MER.TAB, MER.HEAD); mk(MER.FORM_TAB, ['Medication_Name', 'Route']); mk(MER.STAFF_TAB, ['Serial_No', 'Employee_Name', 'Department', 'Specialty']); mk('Units', ['Unit']); mk('Distribution', ['Department', 'Emails (comma separated)', 'Last sent']); mk('Distribution Log', ['Time', 'To', 'Department', 'Result']);
  saveFormLink_();
  let d = ss.getSheetByName('Dashboard'); if (d) ss.deleteSheet(d); d = ss.insertSheet('Dashboard', 0);
  const R = "'" + MER.TAB + "'!A:Q";
  const blocks = [['By stage · حسب المرحلة', 'J'], ['By error category · حسب فئة الخطأ', 'N'], ['By unit · حسب القسم', 'D'], ['By reporter specialty · حسب التخصص', 'G'], ['By month · حسب الشهر', null]];
  d.getRange('A1').setValue('Medication error dashboard · لوحة الأخطاء الدوائية').setFontWeight('bold').setFontSize(14);
  d.getRange('A2').setFormula('="Total reports: "&COUNTA(\'' + MER.TAB + '\'!A2:A)&"   ·   Near misses: "&COUNTIF(\'' + MER.TAB + '\'!P2:P,"*Near miss*")');
  blocks.forEach(function (b, i) {
    const col = 1 + i * 4;
    d.getRange(4, col).setValue(b[0]).setFontWeight('bold');
    d.getRange(5, col).setFormula(b[1]
      ? '=QUERY(' + R + ',"select ' + b[1] + ', count(A) where A is not null group by ' + b[1] + ' order by count(A) desc label count(A) \'Reports\'",1)'
      : '=QUERY({ARRAYFORMULA(IF(\'' + MER.TAB + '\'!C2:C="",,LEFT(TEXT(\'' + MER.TAB + '\'!C2:C,"yyyy-mm-dd"),7))),\'' + MER.TAB + '\'!A2:A},"select Col1, count(Col2) where Col2 is not null group by Col1 order by Col1 label Col1 \'Month\', count(Col2) \'Reports\'",0)');
    d.setColumnWidth(col, 230);
    d.insertChart(d.newChart().setChartType(b[1] ? Charts.ChartType.BAR : Charts.ChartType.COLUMN).addRange(d.getRange(5, col, 30, 2))
      .setPosition(38 + Math.floor(i / 2) * 20, 1 + (i % 2) * 6, 0, 0).setOption('title', b[0]).setOption('legend', { position: 'none' })
      .setOption('colors', ['#1c1c1c']).setNumHeaders(1).build());
  });
  return 'ok';
}

/* ------------------------------ sending the form link to departments / emails ------------------------------ */
function formUrl_() {
  const u = ScriptApp.getService().getUrl();
  if (!u) throw new Error('يُرجى نشر النموذج أولاً (Deploy → New deployment → Web app) · The web app is to be deployed first');
  return u;
}
function mailBody_(url, dept) {
  const qr = 'https://quickchart.io/qr?size=220&margin=1&text=' + encodeURIComponent(url);
  return '<div dir="rtl" style="font-family:Arial,sans-serif;font-size:15px;color:#1c1c1c;line-height:1.7">' +
    '<p>إلى: ' + (dept || 'الأقسام المعنية') + '</p>' +
    '<p>يُعمَّم رابط <b>نموذج بلاغات الأخطاء الدوائية</b> لاستخدامه في الإبلاغ عن الأخطاء الدوائية والأخطاء الوشيكة. البلاغ غير عقابي وفق مبدأ ثقافة العدالة (Just Culture).</p>' +
    '<p><a href="' + url + '" style="display:inline-block;background:#1c1c1c;color:#fff;padding:10px 18px;border-radius:10px;text-decoration:none;font-weight:bold">فتح النموذج · Open the form</a></p>' +
    '<p>رمز QR للنموذج (يُطبع ويُثبَّت في القسم):</p><p><img src="' + qr + '" width="220" height="220" alt="QR"></p>' +
    '<p dir="ltr" style="text-align:left;color:#6b6862;font-size:13px">Medication Safety Report — non-punitive, Just Culture.<br>' + url + '</p>' +
    '<p>قسم الجودة</p></div>';
}
function cleanEmails_(txt) {
  return String(txt || '').split(/[,;\s]+/).map(function (e) { return e.trim(); }).filter(function (e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); });
}
function sendTo_(emails, dept) {
  const url = formUrl_(), log = SpreadsheetApp.getActive().getSheetByName('Distribution Log') || SpreadsheetApp.getActive().insertSheet('Distribution Log');
  let ok = 0;
  emails.forEach(function (e) {
    let r = 'sent';
    try { MailApp.sendEmail({ to: e, subject: 'نموذج بلاغات الأخطاء الدوائية · Medication Safety Report', htmlBody: mailBody_(url, dept), name: 'Quality Department · قسم الجودة' }); ok++; }
    catch (x) { r = 'failed: ' + x.message; }
    log.appendRow([new Date(), e, dept || '', r]);
  });
  return ok;
}
/** Menu: every row of the Distribution tab (Department | Emails). */
function sendFormToAll() {
  const ui = SpreadsheetApp.getUi(), sh = SpreadsheetApp.getActive().getSheetByName('Distribution');
  if (!sh || sh.getLastRow() < 2) { ui.alert('تُضاف الأقسام وبريدها في تبويب Distribution أولاً، ويُشغَّل الإعداد إن لم يكن موجودًا · Departments and their emails are to be added in the Distribution tab first.'); return; }
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  const total = rows.reduce(function (n, r) { return n + cleanEmails_(r[1]).length; }, 0);
  if (!total) { ui.alert('لا يوجد بريد صحيح في تبويب Distribution · No valid email in the Distribution tab'); return; }
  if (ui.alert('إرسال رابط النموذج إلى ' + total + ' بريد؟', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  let sent = 0;
  rows.forEach(function (r, i) { const em = cleanEmails_(r[1]); if (!em.length) return; sent += sendTo_(em, String(r[0]).trim()); sh.getRange(i + 2, 3).setValue(new Date()); });
  ui.alert('تم الإرسال إلى ' + sent + ' من ' + total + ' بريد. التفاصيل في تبويب Distribution Log. (الحد اليومي لحساب Gmail نحو 100 بريد)');
}
/** Menu: one or more emails typed in. */
function sendFormToEmail() {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt('إرسال رابط النموذج', 'البريد (يمكن أكثر من بريد مفصول بفاصلة):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const em = cleanEmails_(r.getResponseText());
  if (!em.length) { ui.alert('لا يوجد بريد صحيح · No valid email'); return; }
  ui.alert('تم الإرسال إلى ' + sendTo_(em, '') + ' من ' + em.length + '.');
}