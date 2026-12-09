/**
 * CBT NUSANTARA - Backend (Google Apps Script Web App)
 * Optimasi 200+ Siswa Serentak (Tanpa Antrean Lock Global & Tanpa Heartbeat)
 */

const SS_ID = '1aYsogguasQCUQwNbbsHNS6ASU3calR6_XdZvxMxSHTQ';
const SH = { SISWA: 'Siswa', ADMIN: 'Guru / Admin', EXAM: 'Pengaturan Ujian', LOG: 'Log Ujian' };
const TZ = 'Asia/Jakarta', TZ_LABEL = 'WIB';
const SESSION_TTL = 6 * 60 * 60;   // 6 jam
const MAX_FAIL = 5;
const FAIL_WINDOW = 300;

const LOG_HEADERS = ['ID Ujian', 'Nama Sekolah', 'Nomor Peserta', 'Nama Siswa', 'Kelas', 'Mulai',
  'Batas Selesai', 'Pelanggaran', 'Status', 'Pelanggaran Terakhir', 'Terakhir Aktif', 'Riwayat', 'Tambahan (menit)'];
const L = { ID: 0, SCHOOL: 1, NO: 2, NAME: 3, CLASS: 4, START: 5, END: 6, VIO: 7, STATUS: 8, LAST: 9, SEEN: 10, HIST: 11, EXTRA: 12 };

/* ===================== ENTRY POINTS ===================== */

function doGet(e) {
  try {
    const a = (e && e.parameter && e.parameter.action) || 'ping';
    if (a === 'ping') return out_({ ok: true, service: 'CBT NUSANTARA', time: Date.now() });
    if (a === 'schools') return out_({ ok: true, schools: schools_() });
    return out_({ ok: false, error: 'Aksi GET tidak dikenal' });
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = ACTIONS[req.action];
    if (!fn) return out_({ ok: false, error: 'Aksi tidak dikenal' });
    return out_(fn(req));
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
}

const ACTIONS = {
  loginSiswa: loginSiswa_, getExams: getExams_, startExam: startExam_, checkStatus: checkStatus_,
  violation: violation_, finish: finish_,
  loginAdmin: loginAdmin_, adminMeta: adminMeta_, adminGetExams: adminGetExams_,
  adminSaveExam: adminSaveExam_, adminDeleteExam: adminDeleteExam_,
  adminGetLogs: adminGetLogs_, adminUnlock: adminUnlock_, adminAddTime: adminAddTime_
};

/* ===================== UTIL ===================== */

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
let _ss = null;
function ss_() { return _ss || (_ss = SpreadsheetApp.openById(SS_ID)); }
function norm_(s) { return String(s).toLowerCase().replace(/[^a-z0-9]/g, ''); }
function str_(v) { return String(v === undefined || v === null ? '' : v).trim(); }
function same_(a, b) { return str_(a).toLowerCase() === str_(b).toLowerCase(); }

function table_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('Sheet tidak ditemukan: ' + name);
  const v = sh.getDataRange().getValues();
  const headers = (v[0] || []).map(norm_);
  const rows = v.slice(1).map(function (r, i) {
    const o = { _row: i + 2 };
    headers.forEach(function (h, j) { o[h] = r[j]; });
    return o;
  }).filter(function (o) { return headers.some(function (h) { return str_(o[h]) !== ''; }); });
  return { sh: sh, headers: headers, rows: rows };
}

function sha256_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function passOk_(stored, input) {
  stored = str_(stored); input = String(input === undefined ? '' : input);
  if (!stored) return false;
  if (stored.indexOf('sha256:') === 0) return stored.slice(7).toLowerCase() === sha256_(input);
  return stored === input;
}

function throttle_(key) {
  const c = CacheService.getScriptCache(), k = 'fail_' + key;
  if (Number(c.get(k) || 0) >= MAX_FAIL) throw new Error('Terlalu banyak percobaan. Coba lagi dalam beberapa menit.');
}
function fail_(key) {
  const c = CacheService.getScriptCache(), k = 'fail_' + key;
  c.put(k, String(Number(c.get(k) || 0) + 1), FAIL_WINDOW);
}
function clearFail_(key) { CacheService.getScriptCache().remove('fail_' + key); }

function newSession_(data) {
  const t = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  CacheService.getScriptCache().put('tok_' + t, JSON.stringify(data), SESSION_TTL);
  return t;
}
function session_(token, role) {
  const raw = token && CacheService.getScriptCache().get('tok_' + token);
  if (!raw) throw new Error('Sesi berakhir. Silakan login kembali.');
  const s = JSON.parse(raw);
  if (role && s.role !== role) throw new Error('Akses ditolak.');
  return s;
}

function withAdminLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ===================== CACHE DATA SISWA (UNTUK 200+ LOGIN SERENTAK) ===================== */

function findSiswaFast_(sekolah, no) {
  const c = CacheService.getScriptCache();
  const skKey = str_(sekolah).toLowerCase() + '|' + str_(no);
  const n = Number(c.get('sidx_n') || 0);
  if (n > 0) {
    const keys = [];
    for (let i = 0; i < n; i++) keys.push('sidx_' + i);
    const parts = c.getAll(keys);
    let raw = '', ok = true;
    for (let i = 0; i < n; i++) {
      if (!parts['sidx_' + i]) { ok = false; break; }
      raw += parts['sidx_' + i];
    }
    if (ok && raw) {
      const map = JSON.parse(raw);
      if (map[skKey]) {
        const hit = map[skKey];
        return { namasiswa: hit[0], kelas: hit[1], namasekolah: hit[2], password: hit[3] };
      }
    }
  }
  const rows = table_(SH.SISWA).rows;
  const map = {};
  rows.forEach(function (r) {
    const sk = str_(r.namasekolah), np = str_(r.nomorpeserta);
    if (sk && np) map[sk.toLowerCase() + '|' + np] = [str_(r.namasiswa), str_(r.kelas), sk, str_(r.password)];
  });
  try {
    const json = JSON.stringify(map), CHUNK = 85000, total = Math.ceil(json.length / CHUNK);
    const batch = { sidx_n: String(total) };
    for (let i = 0; i < total; i++) batch['sidx_' + i] = json.slice(i * CHUNK, (i + 1) * CHUNK);
    c.putAll(batch, 300);
  } catch (e) { }
  const hit = map[skKey];
  return hit ? { namasiswa: hit[0], kelas: hit[1], namasekolah: hit[2], password: hit[3] } : null;
}

/* ===================== PENGATURAN UJIAN ===================== */

function canonExamHeader_(h) {
  if (/^id/.test(h)) return 'idujian';
  if (h.indexOf('sekolah') > -1 && h.indexOf('jadwal') < 0) return 'namasekolah';
  if (h.indexOf('link') > -1 || h.indexOf('form') > -1) return 'linkgoogleform';
  if (h.indexOf('batas') > -1 || h.indexOf('pelanggaran') > -1) return 'bataspelanggaran';
  if (h.indexOf('kelas') > -1) return 'kelas';
  if (h.indexOf('mulai') > -1) return 'jadwalmulai';
  if (h.indexOf('selesai') > -1) return 'jadwalselesai';
  if (h.indexOf('token') > -1) return 'token';
  if (h.indexOf('durasi') > -1 || h.indexOf('menit') > -1 || h.indexOf('waktu') > -1) return 'durasimenit';
  if (h.indexOf('status') > -1) return 'statusaktifnonaktif';
  if (h.indexOf('ujian') > -1 || h.indexOf('nama') > -1) return 'namaujian';
  return h;
}

function examTable_() {
  const t = table_(SH.EXAM);
  const map = {};
  t.headers.forEach(function (h) { map[h] = canonExamHeader_(h); });
  t.rows = t.rows.map(function (r) {
    const o = { _row: r._row };
    t.headers.forEach(function (h) { o[map[h]] = r[h]; });
    return o;
  });
  t.headers = t.headers.map(function (h) { return map[h]; });
  return t;
}

const EXAM_CACHE_TTL = 45;
function examRows_() {
  const c = CacheService.getScriptCache(), hit = c.get('exams');
  if (hit) return JSON.parse(hit);
  const rows = examTable_().rows;
  try { c.put('exams', JSON.stringify(rows), EXAM_CACHE_TTL); } catch (e) { }
  return rows;
}
function bustExams_() { CacheService.getScriptCache().remove('exams'); }

function isActive_(o) { return str_(o.statusaktifnonaktif).toLowerCase() === 'aktif'; }
function tzOffsetMs_() {
  const z = Utilities.formatDate(new Date(), TZ, 'Z');
  return (z.charAt(0) === '-' ? -1 : 1) * (parseInt(z.slice(1, 3), 10) * 60 + parseInt(z.slice(3, 5), 10)) * 60000;
}
function parseSched_(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') { const t = v.getTime(); return isNaN(t) ? null : t; }
  const x = String(v).trim();
  if (/Z$/.test(x)) { const t = Date.parse(x); return isNaN(t) ? null : t; }
  const m = x.match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2})/);
  return m ? Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]) - tzOffsetMs_() : null;
}
function fmtSched_(ms) { return ms === null || ms === undefined ? '' : Utilities.formatDate(new Date(ms), TZ, 'yyyy-MM-dd HH:mm'); }

function examState_(o, now) {
  if (!isActive_(o)) return 'Nonaktif';
  const a = parseSched_(o.jadwalmulai), b = parseSched_(o.jadwalselesai);
  if (a === null && b === null) return 'Aktif';
  if (a !== null && now < a) return 'Terjadwal';
  if (b !== null && now > b) return 'Selesai';
  return 'Berlangsung';
}
function examPublic_(o) {
  const a = parseSched_(o.jadwalmulai), b = parseSched_(o.jadwalselesai);
  return {
    id: str_(o.idujian), sekolah: str_(o.namasekolah), nama: str_(o.namaujian),
    batas: Number(o.bataspelanggaran) || 3, durasi: Number(o.durasimenit) || 60,
    status: isActive_(o) ? 'Aktif' : 'Nonaktif', state: examState_(o, Date.now()),
    mulaiMs: a, selesaiMs: b, perluToken: str_(o.token) !== '', kelas: str_(o.kelas)
  };
}
function examFull_(o) {
  const e = examPublic_(o);
  e.link = str_(o.linkgoogleform); e.token = str_(o.token);
  e.mulai = fmtSched_(e.mulaiMs).replace(' ', 'T'); e.selesai = fmtSched_(e.selesaiMs).replace(' ', 'T');
  return e;
}

function normalizeFormUrl_(raw) {
  let u = str_(raw);
  const m = u.match(/src\s*=\s*["']([^"']+)["']/i);
  if (m) u = m[1];
  u = u.replace(/&amp;/g, '&');
  if (!/^https:\/\/(docs\.google\.com\/forms\/|forms\.gle\/)/i.test(u))
    throw new Error('Link harus berupa Google Form (https://docs.google.com/forms/... atau https://forms.gle/...)');
  if (/\/viewform/i.test(u) && !/[?&]embedded=true/i.test(u)) u += (u.indexOf('?') > -1 ? '&' : '?') + 'embedded=true';
  return u;
}

const ROMAN_ = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10, XI: 11, XII: 12, XIII: 13 };
function kelasTokens_(v) {
  const t = String(v === undefined || v === null ? '' : v).toUpperCase()
    .replace(/(\d)([A-Z])/g, '$1 $2').replace(/([A-Z])(\d)/g, '$1 $2')
    .replace(/[^A-Z0-9]+/g, ' ').trim().split(' ').filter(Boolean);
  if (t.length && ROMAN_[t[0]]) t[0] = String(ROMAN_[t[0]]);
  return t;
}
function kelasMatch_(examKelas, siswaKelas) {
  const entries = String(examKelas === undefined || examKelas === null ? '' : examKelas).split(/[,;\n]+/).map(kelasTokens_).filter(function (t) { return t.length; });
  if (!entries.length) return true;
  const sk = kelasTokens_(siswaKelas);
  return entries.some(function (en) { return en.length <= sk.length && en.every(function (tok, i) { return tok === sk[i]; }); });
}

function siswaMeta_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('siswaMeta');
  if (hit) return JSON.parse(hit);
  const sc = {}, kl = {};
  table_(SH.SISWA).rows.forEach(function (r) {
    const sk = str_(r.namasekolah); if (!sk) return;
    sc[sk] = 1;
    const k = str_(r.kelas); if (k) { (kl[sk] = kl[sk] || {})[k] = 1; }
  });
  const meta = { schools: Object.keys(sc).sort(), kelas: {} };
  Object.keys(kl).forEach(function (sk) { meta.kelas[sk] = Object.keys(kl[sk]).sort(); });
  try { cache.put('siswaMeta', JSON.stringify(meta), 300); } catch (e) { }
  return meta;
}
function schools_() { return siswaMeta_().schools; }

/* ===================== LOG UJIAN ===================== */

function logSheet_() {
  let sh = ss_().getSheetByName(SH.LOG);
  if (!sh) {
    sh = ss_().insertSheet(SH.LOG);
    sh.appendRow(LOG_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, LOG_HEADERS.length).setFontWeight('bold').setBackground('#E0E7FF');
  } else {
    const c = CacheService.getScriptCache();
    if (!c.get('logHdrOk')) {
      LOG_HEADERS.forEach(function (h, i) { if (!str_(sh.getRange(1, i + 1).getValue())) sh.getRange(1, i + 1).setValue(h); });
      c.put('logHdrOk', '1', 21600);
    }
  }
  return sh;
}

function stateKey_(idUjian, no) { return 'xst_' + idUjian + '_' + no; }

function saveExamCache_(idUjian, no, obj) {
  try {
    CacheService.getScriptCache().put(stateKey_(idUjian, no), JSON.stringify(obj), SESSION_TTL);
  } catch (e) { }
}

function findLog_(sh, idUjian, no) {
  const c = CacheService.getScriptCache(), key = 'row_' + idUjian + '_' + no, w = LOG_HEADERS.length;
  const hint = Number(c.get(key)) || 0;
  if (hint > 1 && hint <= sh.getLastRow()) {
    const vals = sh.getRange(hint, 1, 1, w).getValues()[0];
    if (str_(vals[L.ID]) === idUjian && str_(vals[L.NO]) === no) return { row: hint, vals: vals };
  }
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++)
    if (str_(v[i][L.ID]) === idUjian && str_(v[i][L.NO]) === no) { c.put(key, String(i + 1), 21600); return { row: i + 1, vals: v[i] }; }
  return null;
}

function stamp_() { return Utilities.formatDate(new Date(), TZ, 'dd/MM HH:mm:ss'); }
function effEndMs_(endMs, extra, selesaiMs) {
  let end = endMs;
  if (!extra && selesaiMs !== null && selesaiMs !== undefined && selesaiMs < end) end = selesaiMs;
  return end;
}
function effEnd_(vals, selesaiMs) {
  return effEndMs_(new Date(vals[L.END]).getTime(), Number(vals[L.EXTRA]) || 0, selesaiMs);
}
function logState_(vals, selesaiMs) {
  return {
    status: str_(vals[L.STATUS]), violations: Number(vals[L.VIO]) || 0,
    remainingSec: Math.max(0, Math.floor((effEnd_(vals, selesaiMs) - Date.now()) / 1000))
  };
}

function getStudentExamState_(idUjian, no, selesaiMs) {
  const c = CacheService.getScriptCache();
  const raw = c.get(stateKey_(idUjian, no));
  if (raw) {
    const st = JSON.parse(raw);
    const rem = Math.max(0, Math.floor((effEndMs_(st.endMs, st.extra || 0, selesaiMs) - Date.now()) / 1000));
    return { status: st.status, violations: st.vio || 0, remainingSec: rem, endMs: st.endMs, extra: st.extra || 0 };
  }
  const lg = findLog_(logSheet_(), idUjian, no);
  if (!lg) return null;
  const ls = logState_(lg.vals, selesaiMs);
  const obj = {
    status: ls.status, vio: ls.violations,
    endMs: new Date(lg.vals[L.END]).getTime(), extra: Number(lg.vals[L.EXTRA]) || 0
  };
  saveExamCache_(idUjian, no, obj);
  return { status: ls.status, violations: ls.violations, remainingSec: ls.remainingSec, endMs: obj.endMs, extra: obj.extra };
}

/* ===================== SISWA ===================== */

function loginSiswa_(req) {
  const sekolah = str_(req.sekolah), no = str_(req.nomor), key = 's_' + no;
  throttle_(key);
  const s = findSiswaFast_(sekolah, no);
  if (!s || !passOk_(s.password, req.password)) { fail_(key); throw new Error('Nomor peserta atau password salah.'); }
  clearFail_(key);
  const user = { role: 'siswa', nama: str_(s.namasiswa), kelas: str_(s.kelas), sekolah: str_(s.namasekolah), nomor: no };
  return { ok: true, token: newSession_(user), user: user, exams: examsForStudent_(user), serverNow: Date.now(), tz: TZ, tzLabel: TZ_LABEL };
}

function examsForStudent_(u) {
  const c = CacheService.getScriptCache(), out = [];
  examRows_().forEach(function (r) {
    if (!same_(r.namasekolah, u.sekolah) || !isActive_(r) || !kelasMatch_(r.kelas, u.kelas)) return;
    const e = examPublic_(r);
    if (e.state === 'Selesai') {
      if (c.get('ext_' + e.id + '_' + u.nomor)) {
        const st = getStudentExamState_(e.id, u.nomor, e.selesaiMs);
        if (st && st.status === 'Sedang Mengerjakan' && st.remainingSec > 0) { e.lanjut = true; e.state = 'Berlangsung'; out.push(e); }
      }
      return;
    }
    out.push(e);
  });
  return out;
}

function getExams_(req) {
  const u = session_(req.token, 'siswa');
  return { ok: true, exams: examsForStudent_(u), serverNow: Date.now(), tz: TZ, tzLabel: TZ_LABEL };
}

/* Tanpa antrean lock global: 200+ siswa langsung masuk ujian */
function startExam_(req) {
  const u = session_(req.token, 'siswa');
  const row = examRows_().find(function (r) { return str_(r.idujian) === str_(req.idUjian); });
  if (!row || !same_(row.namasekolah, u.sekolah)) throw new Error('Ujian tidak ditemukan.');
  const ex = examFull_(row);
  if (ex.state === 'Nonaktif') throw new Error('Ujian sedang dinonaktifkan oleh admin.');
  if (ex.state === 'Terjadwal') throw new Error('Ujian belum dibuka. Jadwal mulai: ' + fmtSched_(ex.mulaiMs) + ' ' + TZ_LABEL + '.');

  const c = CacheService.getScriptCache();
  let st = getStudentExamState_(ex.id, u.nomor, ex.selesaiMs);

  if (!st) {
    if (ex.state === 'Selesai') throw new Error('Waktu ujian sudah ditutup.');
    if (!kelasMatch_(ex.kelas, u.kelas)) throw new Error('Ujian ini bukan untuk kelas Anda.');
    if (ex.token) {
      if (!str_(req.tokenUjian)) throw new Error('Token ujian diperlukan.');
      const tk = 'tok_' + u.nomor;
      throttle_(tk);
      if (!same_(ex.token, req.tokenUjian)) { fail_(tk); throw new Error('Token ujian salah.'); }
      clearFail_(tk);
    }

    const initKey = 'init_' + ex.id + '_' + u.nomor;
    if (c.get(initKey)) {
      Utilities.sleep(350);
      st = getStudentExamState_(ex.id, u.nomor, ex.selesaiMs);
    }
    if (!st) {
      c.put(initKey, '1', 15);
      const now = new Date();
      const cap = ex.selesaiMs === null ? Infinity : ex.selesaiMs;
      const endMs = Math.min(now.getTime() + ex.durasi * 60000, cap);
      const end = new Date(endMs);
      const sh = logSheet_();
      // Kolom Terakhir Aktif (indeks 10) dibiarkan kosong ('') - tidak pernah ditulis ulang
      sh.appendRow([ex.id, u.sekolah, "'" + u.nomor, u.nama, u.kelas, now, end, 0, 'Sedang Mengerjakan', '', '', '', 0]);
      const obj = { status: 'Sedang Mengerjakan', vio: 0, endMs: endMs, extra: 0 };
      saveExamCache_(ex.id, u.nomor, obj);
      st = { status: 'Sedang Mengerjakan', violations: 0, remainingSec: Math.max(0, Math.floor((endMs - Date.now()) / 1000)), endMs: endMs, extra: 0 };
    }
  }

  let status = st.status;
  if (status === 'Sedang Mengerjakan' && st.remainingSec <= 0) {
    status = 'Selesai (Waktu Habis)';
    saveExamCache_(ex.id, u.nomor, { status: status, vio: st.violations, endMs: st.endMs, extra: st.extra });
    const lg = findLog_(logSheet_(), ex.id, u.nomor);
    if (lg) logSheet_().getRange(lg.row, L.STATUS + 1).setValue(status);
  }

  const res = {
    ok: true, status: status, violations: st.violations, remainingSec: st.remainingSec,
    batas: ex.batas, exam: { id: ex.id, nama: ex.nama, sekolah: ex.sekolah, durasi: ex.durasi }
  };
  if (status === 'Sedang Mengerjakan') res.link = normalizeFormUrl_(ex.link);
  return res;
}

/* Cek status manual (hanya dipakai saat siswa terkunci / waktu habis menekan tombol cek) */
function checkStatus_(req) {
  const u = session_(req.token, 'siswa');
  const idUjian = str_(req.idUjian);
  const row = examRows_().find(function (r) { return str_(r.idujian) === idUjian; });
  if (!row) throw new Error('Sesi ujian tidak ditemukan.');
  const ex = examPublic_(row);
  const st = getStudentExamState_(idUjian, u.nomor, ex.selesaiMs);
  if (!st) throw new Error('Sesi ujian tidak ditemukan.');
  return {
    ok: true, status: st.status, violations: st.violations,
    remainingSec: st.remainingSec, batas: ex.batas
  };
}

function violation_(req) {
  const u = session_(req.token, 'siswa');
  const idUjian = str_(req.idUjian);
  const row = examRows_().find(function (r) { return str_(r.idujian) === idUjian; });
  if (!row) throw new Error('Sesi ujian tidak ditemukan.');
  const ex = examPublic_(row);
  const sh = logSheet_(), lg = findLog_(sh, ex.id, u.nomor);
  if (!lg) throw new Error('Sesi ujian tidak ditemukan.');

  let vio = Number(lg.vals[L.VIO]) || 0, status = str_(lg.vals[L.STATUS]);
  if (status !== 'Sedang Mengerjakan') return { ok: true, status: status, violations: vio, batas: ex.batas };

  const client = Number(req.clientViolations) || 0;
  const next = client > 0 ? Math.max(vio, client) : vio + 1;
  if (next === vio) return { ok: true, status: status, violations: vio, batas: ex.batas };

  vio = next;
  if (vio >= ex.batas) status = 'Terkunci';
  const type = str_(req.type).slice(0, 80) || 'Pelanggaran';
  const hist = (str_(lg.vals[L.HIST]) + '\n' + stamp_() + ' - ' + type).trim().slice(-4000);

  sh.getRange(lg.row, L.VIO + 1).setValue(vio);
  sh.getRange(lg.row, L.STATUS + 1).setValue(status);
  sh.getRange(lg.row, L.LAST + 1).setValue(type);
  sh.getRange(lg.row, L.HIST + 1).setValue(hist);

  saveExamCache_(ex.id, u.nomor, {
    status: status, vio: vio,
    endMs: new Date(lg.vals[L.END]).getTime(), extra: Number(lg.vals[L.EXTRA]) || 0
  });
  return { ok: true, status: status, violations: vio, batas: ex.batas };
}

function finish_(req) {
  const u = session_(req.token, 'siswa');
  const idUjian = str_(req.idUjian);
  const sh = logSheet_(), lg = findLog_(sh, idUjian, u.nomor);
  if (!lg) throw new Error('Sesi ujian tidak ditemukan.');
  let status = str_(lg.vals[L.STATUS]);
  if (status === 'Sedang Mengerjakan') {
    status = req.reason === 'timeout' ? 'Selesai (Waktu Habis)' : 'Selesai';
    sh.getRange(lg.row, L.STATUS + 1).setValue(status);
    saveExamCache_(idUjian, u.nomor, {
      status: status, vio: Number(lg.vals[L.VIO]) || 0,
      endMs: new Date(lg.vals[L.END]).getTime(), extra: Number(lg.vals[L.EXTRA]) || 0
    });
  }
  return { ok: true, status: status };
}

/* ===================== ADMIN / GURU ===================== */

function loginAdmin_(req) {
  const un = str_(req.username), key = 'a_' + un;
  throttle_(key);
  const a = table_(SH.ADMIN).rows.find(function (r) { return same_(r.usernamenip, un); });
  if (!a || !passOk_(a.password, req.password)) { fail_(key); throw new Error('Username/NIP atau password salah.'); }
  clearFail_(key);
  const scope = /^(semua|\*|all)$/i.test(str_(a.namasekolah)) ? '*' : str_(a.namasekolah);
  const user = { role: 'admin', nama: str_(a.namaguru), username: un, sekolah: scope };
  return { ok: true, token: newSession_(user), user: user };
}

function allowed_(u, sekolah) { return u.sekolah === '*' || same_(u.sekolah, sekolah); }

function schoolsFor_(u) {
  const set = {};
  schools_().concat(examRows_().map(function (r) { return str_(r.namasekolah); })).forEach(function (x) { if (x) set[x] = 1; });
  const list = Object.keys(set).sort().filter(function (x) { return allowed_(u, x); });
  if (u.sekolah !== '*' && list.indexOf(u.sekolah) < 0) list.push(u.sekolah);
  return list;
}
function adminList_(u, rows) {
  return rows.filter(function (r) { return allowed_(u, r.namasekolah); }).map(examFull_);
}
function adminMeta_(req) {
  const u = session_(req.token, 'admin');
  return { ok: true, schools: schoolsFor_(u) };
}

function adminGetExams_(req) {
  const u = session_(req.token, 'admin');
  const km = siswaMeta_().kelas, kp = {};
  Object.keys(km).forEach(function (sk) { if (allowed_(u, sk)) kp[sk] = km[sk]; });
  return { ok: true, exams: adminList_(u, examRows_()), schools: schoolsFor_(u), kelasPerSekolah: kp, serverNow: Date.now(), tz: TZ, tzLabel: TZ_LABEL };
}

function adminSaveExam_(req) {
  const u = session_(req.token, 'admin');
  const e = req.exam || {};
  const sekolah = str_(e.sekolah), nama = str_(e.nama);
  if (!sekolah || !nama) throw new Error('Nama sekolah dan nama ujian wajib diisi.');
  if (!allowed_(u, sekolah)) throw new Error('Anda tidak berhak mengelola sekolah ini.');
  let id = str_(e.id);
  if (id && !/^[A-Za-z0-9_-]{3,40}$/.test(id)) throw new Error('ID ujian tidak valid.');
  const batas = Math.max(1, parseInt(e.batas, 10) || 3), durasi = Math.max(1, parseInt(e.durasi, 10) || 60);
  const link = normalizeFormUrl_(e.link);
  const status = /^aktif$/i.test(str_(e.status)) ? 'Aktif' : 'Nonaktif';
  const mulai = str_(e.mulai) ? parseSched_(str_(e.mulai)) : null, selesai = str_(e.selesai) ? parseSched_(str_(e.selesai)) : null;
  if ((str_(e.mulai) && mulai === null) || (str_(e.selesai) && selesai === null)) throw new Error('Format jadwal tidak valid.');
  if (mulai !== null && selesai !== null && selesai <= mulai) throw new Error('Jadwal selesai harus setelah jadwal mulai.');
  const token = str_(e.token).toUpperCase().replace(/\s+/g, '');
  if (token && !/^[A-Z0-9]{3,12}$/.test(token)) throw new Error('Token harus 3 sampai 12 karakter, hanya huruf dan angka.');
  const kelas = str_(e.kelas).replace(/\s+/g, ' ');
  if (kelas.length > 200) throw new Error('Daftar kelas terlalu panjang (maksimal 200 karakter).');
  return withAdminLock_(function () {
    const t = examTable_();
    [['jadwalmulai', 'Jadwal Mulai'], ['jadwalselesai', 'Jadwal Selesai'], ['token', 'Token'], ['kelas', 'Kelas']].forEach(function (c) {
      if (t.headers.indexOf(c[0]) < 0) { t.sh.getRange(1, t.headers.length + 1).setValue(c[1]); t.headers.push(c[0]); }
    });
    const existing = id ? t.rows.find(function (r) { return str_(r.idujian) === id; }) : null;
    if (existing && !allowed_(u, existing.namasekolah)) throw new Error('Akses ditolak.');
    if (!id) id = 'UJ-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-' + Utilities.getUuid().slice(0, 4).toUpperCase();
    const values = { idujian: id, namasekolah: sekolah, namaujian: nama, linkgoogleform: link,
      bataspelanggaran: batas, durasimenit: durasi, statusaktifnonaktif: status,
      jadwalmulai: fmtSched_(mulai), jadwalselesai: fmtSched_(selesai), token: token, kelas: kelas };
    const line = t.headers.map(function (h) { return values[h] !== undefined ? values[h] : ''; });
    const target = existing ? existing._row : t.sh.getLastRow() + 1;
    t.headers.forEach(function (h, i) {
      if (h === 'jadwalmulai' || h === 'jadwalselesai' || h === 'token' || h === 'kelas') t.sh.getRange(target, i + 1).setNumberFormat('@');
    });
    t.sh.getRange(target, 1, 1, line.length).setValues([line]);
    const rec = Object.assign({ _row: target }, values);
    const rows = existing ? t.rows.map(function (r) { return r._row === target ? rec : r; }) : t.rows.concat([rec]);
    bustExams_();
    return { ok: true, id: id, exams: adminList_(u, rows) };
  });
}

function adminDeleteExam_(req) {
  const u = session_(req.token, 'admin');
  return withAdminLock_(function () {
    const t = examTable_();
    const r = t.rows.find(function (x) { return str_(x.idujian) === str_(req.id); });
    let rows = t.rows;
    if (r) {
      if (!allowed_(u, r.namasekolah)) throw new Error('Akses ditolak.');
      t.sh.deleteRow(r._row);
      rows = t.rows.filter(function (x) { return x._row !== r._row; });
      bustExams_();
    }
    return { ok: true, exams: adminList_(u, rows) };
  });
}

function adminGetLogs_(req) {
  const u = session_(req.token, 'admin');
  const v = logSheet_().getDataRange().getValues().slice(1);
  const now = Date.now(), cap = {};
  examRows_().forEach(function (r) { cap[str_(r.idujian)] = parseSched_(r.jadwalselesai); });
  const logs = v.filter(function (r) {
    return allowed_(u, r[L.SCHOOL]) && (!req.idUjian || str_(r[L.ID]) === str_(req.idUjian));
  }).map(function (r) {
    const idUjian = str_(r[L.ID]), status = str_(r[L.STATUS]);
    const sisa = status === 'Sedang Mengerjakan' ? Math.max(0, Math.floor((effEnd_(r, cap[idUjian]) - now) / 1000)) : null;
    return { idUjian: idUjian, sekolah: str_(r[L.SCHOOL]), nomor: str_(r[L.NO]), nama: str_(r[L.NAME]),
      kelas: str_(r[L.CLASS]), pelanggaran: Number(r[L.VIO]) || 0, status: status,
      terakhir: str_(r[L.LAST]), sisaSec: sisa, tambahan: Number(r[L.EXTRA]) || 0 };
  });
  return { ok: true, logs: logs };
}

function adminAddTime_(req) {
  const u = session_(req.token, 'admin');
  const menit = parseInt(req.menit, 10);
  if (!(menit >= 1 && menit <= 240)) throw new Error('Tambahan waktu harus 1 sampai 240 menit.');
  const alasan = str_(req.alasan).slice(0, 80);
  return withAdminLock_(function () {
    const sh = logSheet_(), idUjian = str_(req.idUjian), nomor = str_(req.nomor), lg = findLog_(sh, idUjian, nomor);
    if (!lg) throw new Error('Data peserta tidak ditemukan.');
    if (!allowed_(u, lg.vals[L.SCHOOL])) throw new Error('Akses ditolak.');
    const row = examRows_().find(function (r) { return str_(r.idujian) === idUjian; });
    if (!row) throw new Error('Ujian tidak ditemukan.');
    const ex = examPublic_(row);
    const newEnd = Math.max(effEnd_(lg.vals, ex.selesaiMs), Date.now()) + menit * 60000;
    const extra = (Number(lg.vals[L.EXTRA]) || 0) + menit;
    let status = str_(lg.vals[L.STATUS]);
    const dibuka = /^Selesai/.test(status);
    if (dibuka) status = 'Sedang Mengerjakan';
    const hist = (str_(lg.vals[L.HIST]) + '\n' + stamp_() + ' - tambah waktu ' + menit + ' menit oleh ' + u.nama + (alasan ? ' (' + alasan + ')' : '')).trim().slice(-4000);
    sh.getRange(lg.row, L.END + 1).setValue(new Date(newEnd));
    sh.getRange(lg.row, L.STATUS + 1).setValue(status);
    sh.getRange(lg.row, L.HIST + 1).setValue(hist);
    sh.getRange(lg.row, L.EXTRA + 1).setValue(extra);
    saveExamCache_(idUjian, nomor, { status: status, vio: Number(lg.vals[L.VIO]) || 0, endMs: newEnd, extra: extra });
    CacheService.getScriptCache().put('ext_' + idUjian + '_' + nomor, '1', 21600);
    let peringatan = '';
    if (status === 'Terkunci') peringatan = 'Peserta masih terkunci. Buka kunci agar bisa melanjutkan.';
    else if (ex.state === 'Nonaktif') peringatan = 'Ujian sedang Nonaktif. Aktifkan agar peserta bisa melanjutkan.';
    return { ok: true, status: status, tambahan: extra, dibuka: dibuka, peringatan: peringatan,
      sisaSec: Math.max(0, Math.floor((newEnd - Date.now()) / 1000)) };
  });
}

function adminUnlock_(req) {
  const u = session_(req.token, 'admin');
  return withAdminLock_(function () {
    const sh = logSheet_(), idUjian = str_(req.idUjian), nomor = str_(req.nomor), lg = findLog_(sh, idUjian, nomor);
    if (!lg) throw new Error('Data tidak ditemukan.');
    if (!allowed_(u, lg.vals[L.SCHOOL])) throw new Error('Akses ditolak.');
    const hist = (str_(lg.vals[L.HIST]) + '\n' + stamp_() + ' - dibuka oleh ' + u.nama).trim().slice(-4000);
    sh.getRange(lg.row, L.VIO + 1).setValue(0);
    sh.getRange(lg.row, L.STATUS + 1).setValue('Sedang Mengerjakan');
    sh.getRange(lg.row, L.HIST + 1).setValue(hist);
    saveExamCache_(idUjian, nomor, { status: 'Sedang Mengerjakan', vio: 0, endMs: new Date(lg.vals[L.END]).getTime(), extra: Number(lg.vals[L.EXTRA]) || 0 });
    return { ok: true };
  });
}
