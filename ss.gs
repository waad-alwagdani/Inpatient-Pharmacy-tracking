/**
 * Supabase ⇄ Google Sheets — Pharmacy Tracker by WaadAlwagdani
 * The sheets stay a full working copy of the platform data (backup + emergency mode).
 *
 * One-time setup (Project Settings ⚙️ → Script Properties):
 *   SUPABASE_URL          https://igsmbbztuozbsirpuvlk.supabase.co
 *   SUPABASE_SERVICE_KEY  the "service_role" secret key (Supabase → Project Settings → API keys)
 * Then run supaImportAll once, and supaInstallTriggers once.
 */
const SUPA = {
  ITEM_SHEETS: [{ name: 'Unit Dose', group: 'unit' }, { name: 'Pharmacy Items', group: 'other' }],
  STATUSES: ['متوفر', 'كمية محدودة', 'غير متوفر']
};

function supaCfg_() {
  const p = PropertiesService.getScriptProperties();
  const url = String(p.getProperty('SUPABASE_URL') || '').replace(/\/+$/, ''), key = String(p.getProperty('SUPABASE_SERVICE_KEY') || '');
  if (!/^https:\/\/[a-z0-9]+\.supabase\.co$/.test(url) || key.length < 40) throw new Error('Supabase is not configured: add SUPABASE_URL and SUPABASE_SERVICE_KEY in Script Properties.');
  return { url: url, key: key };
}

function supaReq_(method, path, body, prefer) {
  const c = supaCfg_();
  const r = UrlFetchApp.fetch(c.url + '/rest/v1/' + path, {
    method: method, muteHttpExceptions: true, contentType: 'application/json',
    headers: { apikey: c.key, Authorization: 'Bearer ' + c.key, Prefer: prefer || 'return=minimal' },
    payload: body === undefined ? undefined : JSON.stringify(body)
  });
  const code = r.getResponseCode(), txt = r.getContentText();
  if (code >= 300) throw new Error('Supabase ' + method + ' ' + path + ' → ' + code + ': ' + txt.slice(0, 300));
  return txt ? JSON.parse(txt) : null;
}

function supaUpsert_(table, rows, conflict) {
  for (let i = 0; i < rows.length; i += 200)
    supaReq_('post', table + '?on_conflict=' + conflict, rows.slice(i, i + 200), 'resolution=merge-duplicates,return=minimal');
}

const dash_ = function (v) { v = String(v == null ? '' : v).trim(); return /^(—|-+)$/.test(v) ? '' : v; };

/** Sheets → Supabase: items (with their fixed serials), employees, departments. Safe to run again. */
function supaImportAll() {
  const ss = SpreadsheetApp.getActive(), status = {};
  const f = ss.getSheetByName('Formulary');
  if (f && f.getLastRow() > 1) f.getRange(2, 1, f.getLastRow() - 1, 6).getDisplayValues().forEach(function (r) { if (r[0]) status[String(r[0]).trim()] = String(r[5]).trim(); });
  const items = [], seen = {};
  SUPA.ITEM_SHEETS.forEach(function (d) {
    const sh = ss.getSheetByName(d.name); if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow() - 1, 10).getDisplayValues().forEach(function (r) {
      const no = String(r[0]).trim(), name = String(r[1]).trim(); if (!no || !name || seen[no]) return; seen[no] = 1;
      const al = String(r[6] || ''), st = SUPA.STATUSES.indexOf(status[no]) > -1 ? status[no] : 'متوفر';
      items.push({ serial: no, name: name, strength: dash_(r[3]), form: String(r[4]).trim(), label_form: String(r[7]).trim(), item_group: d.group,
        expiry: dash_(r[2]), status: st, lasa: /LASA/i.test(al), high_alert: /High Alert/i.test(al), hazardous: /Hazardous/i.test(al),
        edu: String(r[8] || '').trim(), edu_ar: d.group === 'unit' ? String(r[9] || '').trim() : '' });
    });
  });
  supaUpsert_('items', items, 'serial');

  const e = ss.getSheetByName('Employees'), emps = [];
  if (e && e.getLastRow() > 1) e.getRange(2, 1, e.getLastRow() - 1, 3).getDisplayValues().forEach(function (r) {
    if (String(r[0]).trim() && String(r[1]).trim()) emps.push({ emp_no: String(r[1]).trim(), full_name: String(r[0]).trim(), department: String(r[2] || '').trim() });
  });
  supaUpsert_('employees', emps, 'emp_no');

  const dp = ss.getSheetByName('Departments'), deps = [];
  if (dp && dp.getLastRow() > 1) dp.getRange(2, 1, dp.getLastRow() - 1, 1).getDisplayValues().forEach(function (r, i) { if (String(r[0]).trim()) deps.push({ name: String(r[0]).trim(), sort_order: i }); });
  supaUpsert_('departments', deps, 'name');

  const msg = 'Imported to Supabase: ' + items.length + ' items, ' + emps.length + ' employees, ' + deps.length + ' departments.';
  Logger.log(msg); return msg;
}
