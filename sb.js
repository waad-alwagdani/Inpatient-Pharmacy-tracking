/* Pharmacy Tracker by WaadAlwagdani — Supabase client shared by the new pages */
(function () {
  var URL_ = 'https://igsmbbztuozbsirpuvlk.supabase.co';
  var KEY_ = 'sb_publishable_VgAgofJgfCzVxdZIte9nVA_5HzsGF6U';
  var DOMAIN_ = 'staff.pharmacytracker.app';   // internal sign-in address only, never shown or e-mailed
  var client = window.supabase.createClient(URL_, KEY_, { auth: { persistSession: true, storageKey: 'pt.sb.auth' } });

  var ERR = {
    EMPLOYEE_NOT_FOUND: 'الرقم الوظيفي والاسم غير متطابقين مع سجل الموظفين',
    ALREADY_REGISTERED: 'يوجد حساب مسجّل مسبقاً لهذا الرقم الوظيفي',
    'User already registered': 'اسم المستخدم مستخدم مسبقاً',
    'Invalid login credentials': 'اسم المستخدم أو كلمة المرور غير صحيحة',
    'Password should be at least 10 characters': 'كلمة المرور ١٠ أحرف على الأقل'
  };
  function errText(e) {
    var m = String((e && (e.message || e.error_description)) || e || '');
    for (var k in ERR) if (m.indexOf(k) > -1) return ERR[k];
    if (/Database error saving new user/i.test(m)) return 'الرقم الوظيفي والاسم غير متطابقين مع سجل الموظفين، أو يوجد حساب مسجّل مسبقاً لهذا الرقم';
    if (/rate limit|too many/i.test(m)) return 'محاولات كثيرة، يُرجى الانتظار قليلاً';
    if (/Failed to fetch|NetworkError/i.test(m)) return 'تعذّر الاتصال، يُرجى المحاولة مرة أخرى';
    return 'تعذّر تنفيذ الطلب';
  }
  function cleanUser(u) { return String(u || '').trim().toLowerCase(); }
  function emailOf(u) { return cleanUser(u) + '@' + DOMAIN_; }

  window.PT = {
    sb: client,
    errText: errText,
    validUsername: function (u) { return /^[a-z0-9._-]{3,30}$/.test(cleanUser(u)); },
    signIn: function (username, password) {
      return client.auth.signInWithPassword({ email: emailOf(username), password: password }).then(function (r) { if (r.error) throw r.error; return r.data; });
    },
    signUp: function (empNo, fullName, username, password) {
      return client.auth.signUp({ email: emailOf(username), password: password, options: { data: { emp_no: String(empNo).trim(), full_name: String(fullName).trim() } } })
        .then(function (r) { if (r.error) throw r.error; return client.auth.signOut().then(function () { return r.data; }); });
    },
    signOut: function () { return client.auth.signOut(); },
    profile: function () {
      return client.auth.getUser().then(function (r) {
        if (!r.data || !r.data.user) return null;
        return client.from('profiles').select('*').eq('id', r.data.user.id).maybeSingle().then(function (p) { if (p.error) throw p.error; return p.data; });
      });
    }
  };
})();
