/**
 * 1Ringlet — SJK (T) Ringlet: Kehadiran, RMT, Makluman, Jadual, Tempahan (Google Sheets + Apps Script)
 * Semua data disimpan dalam Google Sheet ini.
 * Langkah pertama: jalankan fungsi setupMock() SEKALI sahaja.
 */
const TZ = 'Asia/Kuala_Lumpur';
const SH = { murid: 'Murid', isian: 'Isian', sah: 'Pengesahan', kal: 'Kalendar', tet: 'Tetapan', guru: 'Guru' };
const HARI = ['Ahad', 'Isnin', 'Selasa', 'Rabu', 'Khamis', 'Jumaat', 'Sabtu'];

/* ---------- Web app ---------- */
/* Untuk muka depan app di GitHub Pages: app hantar {fn, a}, pelayan pulang {ok} atau {err}.
 * Hanya fungsi dalam senarai ini boleh dipanggil; semakan log masuk tetap sama. */
const API = ['getInit', 'login', 'mula', 'bukaPeranti', 'ikatPeranti', 'lepasPeranti', 'getSemua', 'getDay', 'getHari', 'getJadual', 'kemasJadual', 'getPhotos', 'setPhoto', 'saveAbsent', 'confirmDay', 'setMenu',
  'getFeed', 'addPost', 'deletePost', 'react', 'tanda', 'reply', 'deleteReply', 'uploadFile', 'getTempahan', 'bookRoom', 'cancelBooking', 'getRelief', 'tukarRelief', 'addUrusan', 'cancelUrusan', 'getProgram', 'addProgram', 'cancelProgram', 'laporan',
  'adminData', 'adminImport', 'adminRemoveStudent', 'adminRemoveTeacher', 'adminSaveStudent', 'adminSaveTeacher', 'adminSegerakJadual', 'adminSetBy', 'adminSetPin'];
function doPost(e) {
  let o;
  try {
    const q = JSON.parse(e.postData.contents);
    if (API.indexOf(q.fn) < 0) throw new Error('Permintaan tidak dikenali.');
    const r = globalThis[q.fn].apply(null, q.a || []);
    o = { ok: r === undefined ? null : r };
  } catch (x) { o = { err: String(x && x.message || x) }; }
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  const out = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('1Ringlet')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes');
  /* Ikon tab/skrin utama: isi LOGO_URL (pautan PNG awam, cth. dari Drive) dalam Tetapan */
  try {
    /* dibaca dari Script Properties, bukan spreadsheet, supaya halaman keluar terus */
    const p = PropertiesService.getScriptProperties();
    let u = p.getProperty('LOGO');
    if (u === null) { u = setting_('LOGO_URL'); p.setProperty('LOGO', u); }
    /* Terima pautan share Drive biasa dan tukar kepada pautan gambar terus */
    const m = u.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?.*id=)([\w-]{20,})/);
    if (m) u = 'https://drive.google.com/uc?id=' + m[1] + '&export=download&format=png';
    if (u) out.setFaviconUrl(u);
  } catch (e) {}
  return out;
}

/* ---------- Helpers ---------- */
/* ID Google Sheet "RMT 2027". Tukar jika guna spreadsheet lain. */
const SHEET_ID = '1gpXUTtan2buEv1ZTBA2DdPBpZAL3Ic9f1vs4WRNKw1s';
let SS_CACHE = null;
function ss_() {
  if (SS_CACHE) return SS_CACHE;
  let s = null;
  try { s = SpreadsheetApp.getActive(); } catch (e) {}
  if (!s || (SHEET_ID && s.getId() !== SHEET_ID)) s = SpreadsheetApp.openById(SHEET_ID);
  return (SS_CACHE = s);
}
function sh_(n) {
  const s = ss_().getSheetByName(n);
  if (!s) throw new Error('Tab "' + n + '" tiada. Jalankan setupMock() dahulu.');
  return s;
}
let RC = {};
/* Helaian yang jarang berubah disimpan dalam cache supaya setiap panggilan lebih laju. semakNoti menyegarkannya setiap 5 minit (5 pagi - 10 malam).
   Cache dibuang serta-merta bila app menulis atau bila spreadsheet diedit (onEdit). */
const STATIK = ['Murid', 'Guru', 'Kalendar', 'Tetapan', 'Minggu', 'Menu', 'Waktu', 'Jadual'];
let CW = null;
/* Data harian juga disimpan dalam cache, dilabel dengan "versi". Setiap tulisan menukar versi, jadi salinan lama terus tidak sah. */
const DINAMIK = ['Isian', 'Pengesahan', 'Relief', 'UrusanPenting', 'Program', 'Makluman', 'Reaksi', 'Balasan', 'Semakan', 'Tempahan'];
let DALAM_KUNCI = 0;   /* sedang menulis: baca terus dari spreadsheet */
const UMUR_CACHE = 21600;
function pek_(t) { return t.length > 60000 ? 'z:' + Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(t, 'text/plain', 'a')).getBytes()) : t; }
function buka_(t) { return t.slice(0, 2) === 'z:' ? Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(t.slice(2)), 'application/x-gzip', 'a.gz')).getDataAsString() : t; }
function muatCW_() {
  if (CW) return;
  try { CW = CacheService.getScriptCache().getAll(['ver'].concat(STATIK, DINAMIK).map(function (k) { return 't1:' + k; })) || {}; } catch (e) { CW = {}; }
  if (!CW['t1:ver']) versiBaru_();
}
function versiBaru_() {
  const v = Utilities.getUuid().slice(0, 13); CW = CW || {}; CW['t1:ver'] = v;
  try { CacheService.getScriptCache().put('t1:ver', v, UMUR_CACHE); } catch (e) { try { CacheService.getScriptCache().remove('t1:ver'); } catch (x) {} }
}
function cacheGet_(n) {
  const st = STATIK.indexOf(n) >= 0;
  if (!st && (DALAM_KUNCI || DINAMIK.indexOf(n) < 0)) return null;
  muatCW_();
  let t = CW['t1:' + n]; if (!t) return null;
  try {
    if (!st) { const p = t.indexOf('|'); if (t.slice(0, p) !== CW['t1:ver']) return null; t = t.slice(p + 1); }
    return JSON.parse(buka_(t));
  } catch (e) { return null; }
}
function cachePut_(n, v) {
  const st = STATIK.indexOf(n) >= 0;
  if (!st && (DALAM_KUNCI || DINAMIK.indexOf(n) < 0)) return;
  muatCW_();
  try { CacheService.getScriptCache().put('t1:' + n, (st ? '' : CW['t1:ver'] + '|') + pek_(JSON.stringify(v)), UMUR_CACHE); } catch (e) {}
}
function readTab_(n, need) {
  if (RC[n]) return RC[n];
  let v = cacheGet_(n);
  if (!v) {
    const s = need ? sh_(n) : ss_().getSheetByName(n);
    v = s ? s.getDataRange().getDisplayValues() : []; v.shift();
    cachePut_(n, v);
  }
  return (RC[n] = v);
}
function rows_(n) { return readTab_(n, true); }
/* baca semula semua helaian ke dalam cache: guru yang buka app tidak perlu tunggu spreadsheet */
function hangat_() {
  RC = {}; CW = {}; versiBaru_();
  STATIK.concat(DINAMIK).forEach(function (n) { try { readTab_(n); } catch (e) {} });
  const p = PropertiesService.getScriptProperties(), u = setting_('LOGO_URL');
  if (p.getProperty('LOGO') !== u) p.setProperty('LOGO', u);
}
function dirty_(n) {
  delete RC[n];
  if (STATIK.indexOf(n) >= 0) { if (CW) delete CW['t1:' + n]; try { CacheService.getScriptCache().remove('t1:' + n); } catch (e) {} }
  else if (!DALAM_KUNCI && DINAMIK.indexOf(n) >= 0) { try { SpreadsheetApp.flush(); } catch (e) {} versiBaru_(); }
}
function onEdit(e) { try { dirty_(e.range.getSheet().getName()); } catch (x) {} }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function split_(v) { return String(v || '').split(',').map(function (x) { return x.trim(); }).filter(String); }
function normDate_(v) {
  v = String(v || '').trim();
  let m = v.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return '';
}
function setting_(k) {
  const r = rows_(SH.tet).filter(function (x) { return x[0].trim() === k; })[0];
  return r ? String(r[1]).trim() : '';
}
function students_() {
  return rows_(SH.murid).filter(function (r) { return r[0].trim() && String(r[5] || '').trim().toUpperCase() !== 'TIDAK'; }).map(function (r) {
    return { id: r[0].trim(), y: Number(r[1]), c: r[2].trim(), nm: r[3].trim(), rmt: /^(YA|Y|YES|TRUE|1)$/i.test(r[4].trim()) };
  });
}
function upsert_(n, match, row) {
  const s = sh_(n), v = s.getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) {
    if (match(v[i])) { s.getRange(i + 1, 1, 1, row.length).setValues([row]); v[i] = row.map(String); dirty_(n); v.shift(); RC[n] = v; return; }
  }
  s.appendRow(row);
  dirty_(n); v.shift(); v.push(row.map(String)); RC[n] = v;
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  DALAM_KUNCI++;
  DINAMIK.forEach(function (n) { delete RC[n]; });
  try { return fn(); } finally {
    try { SpreadsheetApp.flush(); } catch (e) {}
    DINAMIK.forEach(function (n) { delete RC[n]; });   /* salinan yang dibaca sebelum menulis tidak boleh dipakai lagi */
    DALAM_KUNCI--; versiBaru_();
    lock.releaseLock();
  }
}
function absIds_(d) {
  let out = [];
  rows_(SH.isian).forEach(function (r) { if (normDate_(r[0]) === d) out = out.concat(split_(r[2])); });
  return out;
}

/* ---------- Kalendar: hari persekolahan ---------- */
function dayInfo_(d) {
  const kal = {};
  rows_(SH.kal).forEach(function (r) {
    const k = normDate_(r[0]);
    if (k) kal[k] = { jenis: String(r[1]).trim().toUpperCase(), nota: String(r[2] || '').trim() };
  });
  const p = d.split('-').map(Number);
  const wd = new Date(p[0], p[1] - 1, p[2]).getDay();
  const e = kal[d];
  if (e && e.jenis.indexOf('CUTI') === 0) return { sekolah: false, label: 'Cuti' + (e.nota ? ': ' + e.nota : '') };
  if (e && e.jenis.indexOf('GANTI') === 0) return { sekolah: true, label: 'Sekolah ganti' + (e.nota ? ': ' + e.nota : '') };
  if (wd === 0 || wd === 6) return { sekolah: false, label: 'Hujung minggu' };
  return { sekolah: true, label: '' };
}

/* Untuk kalendar dalam app: { '2027-01-01': [0, 'Tahun Baharu'] } ; 1 = hari sekolah, 0 = cuti */
function kal_() {
  const o = {};
  rows_(SH.kal).forEach(function (r) {
    const d = normDate_(r[0]), j = String(r[1]).trim().toUpperCase(), nota = String(r[2] || '').trim();
    if (d && j.indexOf('CUTI') === 0) o[d] = [0, nota || 'Cuti'];
    else if (d && j.indexOf('GANTI') === 0) o[d] = [1, 'Sekolah ganti' + (nota ? ': ' + nota : '')];
  });
  return o;
}

/* ---------- Dipanggil oleh halaman web ---------- */
function getInit() {
  return { today: today_(), teachers: teachers_(), kunci: staff_().filter(function (t) { return secret_(t); }).map(function (t) { return t.nm; }) };
}
/* Tab Guru: Nama guru | Jawatan | Akses (GURU / HEM / RMT / GPK) | Kata laluan
 * Kata laluan yang ditetapkan dalam app disimpan sebagai kod hash (tidak boleh dibaca semula).
 * Jika taip terus dalam spreadsheet, teks biasa pun diterima. */
const GURU_HEAD = ['Nama guru', 'Jawatan', 'Akses (GURU/HEM/RMT/GPK)', 'Kata laluan', 'Guru kelas'];
const JAW_DEF = { hem: 'GPK HEM', rmt: 'Penyelaras RMT', gpk: 'GPK Pentadbiran', guru: 'Guru' };
function nk_(v) { return String(v || '').replace(/\s+/g, ' ').trim().toUpperCase(); }
function staff_() {
  return readTab_(SH.guru).filter(function (r) { return String(r[0]).trim(); }).map(function (r) {
    const a = nk_(r[2]);
    return { nm: String(r[0]).trim(), jaw: String(r[1] || '').trim(), role: a === 'HEM' ? 'hem' : a === 'RMT' ? 'rmt' : a === 'GPK' ? 'gpk' : 'guru', kl: String(r[3] || '').trim(), kelas: String(r[4] || '').trim() };
  });
}
function teachers_() { return staff_().map(function (t) { return t.nm; }); }
function findStaff_(name) { const k = nk_(name); return staff_().filter(function (t) { return nk_(t.nm) === k; })[0] || null; }
function jawPapar_(t, asal) { return t.jaw || (t.role !== 'guru' ? JAW_DEF[t.role] : t.kelas ? 'Guru Kelas ' + t.kelas : asal); }
function jawatan_() { const o = {}; staff_().forEach(function (t) { const j = jawPapar_(t, ''); if (j) o[t.nm] = j; }); return o; }
/* Rahsia log masuk: kata laluan sendiri; HEM/RMT tanpa kata laluan guna PIN dalam Tetapan; guru biasa tanpa kata laluan: tiada */
function secret_(t) { return t.kl || (t.role === 'hem' ? setting_('PIN_HEM') || '-' : t.role === 'rmt' ? setting_('PIN_RMT') || '-' : t.role === 'gpk' ? setting_('PIN_GPK') || '-' : ''); }
function hash_(pw, salt) {
  salt = salt || uid_();
  return 'h1:' + salt + ':' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8));
}
/* Semak rahsia; selepas 8 kali salah, nama itu dikunci 5 minit */
function semakRahsia_(name, given, real) {
  const c = CacheService.getScriptCache(), k = 'salah:' + nk_(name), n = Number(c.get(k) || 0);
  if (n >= 8) throw new Error('Terlalu banyak cubaan. Cuba lagi selepas 5 minit.');
  given = String(given || '').trim();
  const ok = !!given && (/^t1:/.test(given) ? given === token_(name, real) : /^h1:/.test(real) ? hash_(given, real.split(':')[1]) === real : given === real);
  if (!ok && given) c.put(k, String(n + 1), 300);
  return ok;
}

/* Kod sesi untuk "Terus masuk pada peranti ini". Tidak sama dengan kata laluan dan terbatal sendiri bila kata laluan ditukar. */
function token_(name, real) {
  const p = PropertiesService.getScriptProperties();
  let g = p.getProperty('SESI');
  if (!g) { g = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SESI', g); }
  return 't1:' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, g + '|' + nk_(name) + '|' + real, Utilities.Charset.UTF_8));
}
/* Buka app semula tanpa log masuk: semua data dalam satu panggilan */
function mula(a, d) {
  const u = auth_(a), t = u.admin ? null : findStaff_(u.name);
  if (!t && !u.admin) throw new Error('Sesi tamat. Sila log masuk semula.');
  const r = bekal_(u.admin ? { name: 'Admin', role: 'admin', jaw: '' } : { name: t.nm, role: t.role, jaw: jawPapar_(t, JAW_DEF.guru), kelas: t.kelas });
  r.semua = getSemua(a, d);
  return r;
}
/* iPhone: Safari memadam simpanan app setiap kali ditutup. Ikon skrin utama membawa kunci peranti (?k=...),
 * dan pelayan ingat siapa log masuk pada peranti itu. Log keluar atau tukar kata laluan memadam ingatan ini. */
function kunciPeranti_(k) {
  k = String(k || '');
  if (!/^[a-f0-9]{48}$/.test(k)) throw new Error('Kunci peranti tidak sah.');
  return 'P:' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, k, Utilities.Charset.UTF_8));
}
function tokKini_(name) {
  if (nk_(name) === 'ADMIN') return token_('ADMIN', setting_('PIN_ADMIN') || '-');
  const t = findStaff_(name); if (!t) return null;
  const sec = secret_(t); return sec ? token_(t.nm, sec) : '';
}
function ikatPeranti(a, k) {
  const u = auth_(a);
  PropertiesService.getScriptProperties().setProperty(kunciPeranti_(k), JSON.stringify([u.name, tokKini_(u.name)]));
  return true;
}
function lepasPeranti(k) { PropertiesService.getScriptProperties().deleteProperty(kunciPeranti_(k)); return true; }
function bukaPeranti(k, d) {
  const p = PropertiesService.getScriptProperties(), key = kunciPeranti_(k), v = JSON.parse(p.getProperty(key) || 'null');
  if (!v) return null;
  const tok = tokKini_(v[0]);
  if (tok === null || tok !== v[1]) { p.deleteProperty(key); return null; }
  const admin = nk_(v[0]) === 'ADMIN', t = admin ? null : findStaff_(v[0]);
  const r = mula({ name: v[0], role: admin ? 'admin' : t.role, pin: tok }, d);
  r.tok = tok;
  return r;
}
function login(name, pin) {
  const r = login_(name, pin);
  if (!r.error) {
    const t = r.role === 'admin' ? null : findStaff_(r.name), sec = t ? secret_(t) : '';
    r.tok = t ? (sec ? token_(t.nm, sec) : '') : r.role === 'admin' ? token_('ADMIN', setting_('PIN_ADMIN')) : '';
    bekal_(r);
    try { r.semua = getSemua({ name: r.name, role: r.role, pin: r.tok || pin }, today_()); } catch (e) {}
  }
  return r;
}
function bekal_(r) {
  r.day = getDay_(today_()); r.students = students_(); r.menu = menu_(); r.weeks = weeks_(); r.kal = kal_();
  r.teachers = teachers_(); r.jawatan = jawatan_(); r.photoVer = photoVer_();
  return r;
}
function login_(name, pin) {
  name = String(name || '').trim().slice(0, 60);
  if (!name) return { error: 'Sila tulis nama.' };
  try {
    const u = nk_(name);
    if (u === 'ADMIN') return semakRahsia_('ADMIN', pin, setting_('PIN_ADMIN') || '-') ? { name: 'Admin', role: 'admin', jaw: '' } : { error: 'PIN salah.', kunci: true };
    const t = findStaff_(name);
    if (t) {
      const sec = secret_(t);
      if (sec && !semakRahsia_(t.nm, pin, sec)) return { error: String(pin || '').trim() ? 'Kata laluan salah.' : 'Sila masukkan kata laluan.', kunci: true };
      return { name: t.nm, role: t.role, jaw: jawPapar_(t, JAW_DEF.guru), kelas: t.kelas };
    }
    /* HEM / RMT lama: hanya selagi Admin belum pilih siapa HEM / RMT */
    if (u === 'HEM' || u === 'RMT') {
      const who = staff_().filter(function (x) { return x.role === u.toLowerCase(); });
      if (who.length) return { error: 'Sila log masuk guna nama anda: ' + who.map(function (x) { return x.nm; }).join(' atau ') + '.' };
      return semakRahsia_(u, pin, setting_('PIN_' + u) || '-') ? { name: JAW_DEF[u.toLowerCase()], role: u.toLowerCase(), jaw: JAW_DEF[u.toLowerCase()] } : { error: 'PIN salah.', kunci: true };
    }
  } catch (e) { return { error: e.message }; }
  return { error: teachers_().length ? 'Nama tiada dalam senarai guru. Sila hubungi Admin.' : 'Senarai guru masih kosong. Admin perlu tambah nama guru dahulu.' };
}

/* Dipanggil oleh app (pengguna mesti log masuk) */
function getDay(a, d) { auth_(a); return getDay_(d); }
function getDay_(d) {
  d = normDate_(d);
  if (!d) throw new Error('Tarikh tidak sah.');
  const abs = {};
  let last = '';
  rows_(SH.isian).forEach(function (r) {
    if (normDate_(r[0]) !== d) return;
    abs[r[1]] = { ids: split_(r[2]), by: r[4], at: r[5] };
    if (r[5] > last) last = r[5];
  });
  let conf = null;
  rows_(SH.sah).forEach(function (r) {
    if (normDate_(r[0]) === d) conf = { ids: split_(r[1]), seen: split_(r[2]), by: r[7], at: r[8], teks: r[9] };
  });
  if (conf) conf.stale = last > conf.at;
  return { abs: abs, conf: conf, info: dayInfo_(d), date: d };
}

function saveAbsent(a, kelas, ids) {
  const by = auth_(a).name;
  const d = today_();
  const st = students_().filter(function (s) { return s.c === kelas; });
  if (!st.length) throw new Error('Kelas tidak dijumpai.');
  const ok = {};
  st.forEach(function (s) { ok[s.id] = s; });
  ids = (ids || []).filter(function (id) { return ok[id]; });
  const names = ids.map(function (id) { return ok[id].nm; }).join(', ');
  withLock_(function () {
    upsert_(SH.isian, function (r) { return normDate_(r[0]) === d && r[1] === kelas; }, [d, kelas, ids.join(','), names, by, now_()]);
  });
  markDaily_(d);
  return getDay_(d);
}

function confirmDay(a, d, ids) {
  const u = auth_(a);
  if (u.role !== 'hem') throw new Error('Hanya GPK HEM boleh sahkan kehadiran.');
  const by = u.name === JAW_DEF.hem ? u.name : u.name + ' (GPK HEM)';
  d = normDate_(d);
  if (!d) throw new Error('Tarikh tidak sah.');
  const st = students_(), map = {};
  st.forEach(function (s) { map[s.id] = s; });
  ids = (ids || []).filter(function (id) { return map[id]; });
  withLock_(function () {
    const seen = absIds_(d);
    const rTot = st.filter(function (s) { return s.rmt; }).length;
    const rHadir = rTot - ids.filter(function (id) { return map[id].rmt; }).length;
    const teks = teks_(d, ids, map, st, rHadir);
    upsert_(SH.sah, function (r) { return normDate_(r[0]) === d; },
      [d, ids.join(','), seen.join(','), ids.length, st.length - ids.length, rHadir, rTot, by, now_(), teks]);
    try { tg_(setting_('TG_CHAT_GROUP'), teks); } catch (e) { console.warn(e); }
  });
  markDaily_(d);
  return getDay_(d);
}

function teks_(d, ids, map, st, rHadir) {
  const p = d.split('-');
  const wd = new Date(+p[0], +p[1] - 1, +p[2]).getDay();
  let t = p[2] + '/' + p[1] + '/' + p[0] + ' ' + HARI[wd] + '\n\n';
  const years = [];
  st.forEach(function (s) { if (years.indexOf(s.y) < 0) years.push(s.y); });
  years.sort(function (a, b) { return a - b; }).forEach(function (y) {
    const ns = ids.map(function (id) { return map[id]; }).filter(function (s) { return s.y === y; }).map(function (s) { return s.nm; });
    t += 'Tahun ' + y + ': ' + (ns.length ? ns.join(', ') : 'semua hadir') + '\n';
  });
  return t + '\nRMT: ' + rHadir;
}

/* ---------- Sediakan Sheet (jalankan sekali) ---------- */
function setupMock() {
  const ss = ss_();
  [SH.isian, SH.sah, SH.murid].forEach(function (n) {
    const x = ss.getSheetByName(n);
    if (x && x.getLastRow() > 1) throw new Error('Tab "' + n + '" sudah ada data. setupMock() dibatalkan supaya data tidak terpadam.');
  });
  function make(n, head, color) {
    let s = ss.getSheetByName(n) || ss.insertSheet(n);
    s.clear();
    s.getRange('A:Z').setNumberFormat('@');
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(color);
    s.setFrozenRows(1);
    return s;
  }
  const FN = ['Muhammad Aiman','Nur Aisyah','Ahmad Danish','Siti Hajar','Tan Wei Ling','Lim Jia Hao','Kavitha a/p Rajan','Arjun a/l Kumar','Nurul Izzah','Muhammad Haziq','Wong Mei Xin','Priya a/p Suresh','Adam Rayyan','Aina Sofea','Chong Kai Wen','Harith Iskandar','Nur Damia','Danial Hakimi','Lee Xin Yi','Deepa a/p Muthu','Irfan Zikri','Alya Maisarah','Ng Jun Kai','Qistina Humaira','Rizqi Aqil','Sharvin a/l Ganesan','Hana Batrisyia','Amir Hamzah','Goh Yi Ting','Thivya a/p Mohan','Luqman Hakim','Sofia Irdina','Ong Zhi Hao','Nur Hidayah','Faris Aqmal','Yap Shu Qi','Kishen a/l Ravi','Batrisya Ilyana','Zafran Haikal','Chan Li Wen','Nur Afiqah','Aqil Fahmi','Tharani a/p Selvam','Mikhail Arif','Liew Jia Yi','Ain Najwa','Hafiy Rayqal','Teo Kah Seng','Puteri Balqis','Rayyan Aidid','Sangeetha a/p Raju','Iman Zahra','Khairul Azim','Low Hui Min','Dhia Arissa','Syafiq Hazwan','Yogeswaran a/l Siva','Nurin Aleesya','Haikal Firdaus','Koh Wen Jie'];
  const RMT = [6, 5, 5, 6, 5, 5];
  const rows = [];
  let k = 0;
  for (let y = 1; y <= 6; y++) {
    for (let i = 0; i < 10; i++) {
      rows.push(['M' + ('00' + (k + 1)).slice(-3), String(y), y + ' Kamban', FN[k], (i * 7) % 10 < RMT[y - 1] ? 'YA' : 'TIDAK', 'YA']);
      k++;
    }
  }
  const m = make(SH.murid, ['ID', 'Tahun', 'Kelas', 'Nama', 'RMT (YA/TIDAK)', 'Aktif (YA/TIDAK)'], '#ffe9d6');
  m.getRange(2, 1, rows.length, 6).setValues(rows);
  const g = make(SH.guru, ['Nama guru'], '#e8f3ff');
  g.getRange(2, 1, 3, 1).setValues([['Cikgu Aminah'], ['Cikgu Ravi'], ['Cikgu Lim']]);
  make(SH.isian, ['Tarikh', 'Kelas', 'ID tidak hadir', 'Nama tidak hadir', 'Diisi oleh', 'Masa'], '#e8f3ff');
  make(SH.sah, ['Tarikh', 'ID tidak hadir', 'ID disemak', 'Bil tidak hadir', 'Bil hadir', 'RMT hadir', 'RMT jumlah', 'Disahkan oleh', 'Masa', 'Teks group'], '#e3f7f4');
  const kal = make(SH.kal, ['Tarikh (yyyy-mm-dd atau dd/mm/yyyy)', 'Jenis (GANTI / CUTI)', 'Catatan'], '#f3ebff');
  kal.getRange(2, 1, 2, 3).setValues([['12/12/2026', 'GANTI', 'Contoh sekolah ganti'], ['25/12/2026', 'CUTI', 'Hari Krismas']]);
  const t = make(SH.tet, ['Kunci', 'Nilai'], '#fff6cc');
  t.getRange(2, 1, 6, 2).setValues([['PIN_HEM', '1111'], ['PIN_RMT', '2222'], ['PIN_ADMIN', '9999'], ['EMAIL_RMT', ''], ['MASA_GURU', '08:00'], ['MASA_HEM', '08:30']]);
  t.getRange(8, 1, 5, 2).setValues([['EMAIL_HEM', ''], ['TG_TOKEN', ''], ['TG_CHAT_HEM', ''], ['TG_CHAT_RMT', ''], ['TG_CHAT_GROUP', '']]);
  ss.getSheets().forEach(function (s) {
    if (Object.keys(SH).map(function (k) { return SH[k]; }).indexOf(s.getName()) < 0 && s.getLastRow() === 0 && ss.getSheets().length > 5) ss.deleteSheet(s);
  });
  ss.setActiveSheet(m);
}

/* ---------- Notifikasi (emel) ----------
 * 8:00  — kelas yang belum diisi → emel kepada GPK HEM
 * 8:30  — HEM belum sahkan        → emel kepada RMT
 * Hanya pada hari persekolahan (ikut tab Kalendar). Sekali sehari sahaja.
 * Jalankan setupNoti() SEKALI selepas isi EMAIL_HEM dan EMAIL_RMT dalam tab Tetapan.
 */
function setupNoti() {
  const t = sh_(SH.tet), have = rows_(SH.tet).map(function (r) { return r[0].trim(); });
  [['PIN_ADMIN', '9999'], ['EMAIL_HEM', ''], ['EMAIL_RMT', ''], ['MASA_GURU', '08:00'], ['MASA_HEM', '08:30'],
   ['TG_TOKEN', ''], ['TG_CHAT_HEM', ''], ['TG_CHAT_RMT', ''], ['TG_CHAT_GROUP', ''], ['SHEET_HARIAN', ''], ['DUET_URL', '']].forEach(function (p) {
    if (have.indexOf(p[0]) < 0) t.appendRow(p);
  });
  dirty_(SH.tet);
  ScriptApp.getProjectTriggers().forEach(function (tr) {
    if (tr.getHandlerFunction() === 'semakNoti') ScriptApp.deleteTrigger(tr);
  });
  ScriptApp.newTrigger('semakNoti').timeBased().everyMinutes(5).create();
}

function semakNoti() {
  const d = today_();
  const hm = Utilities.formatDate(new Date(), TZ, 'HH:mm');
  if (hm >= '05:00' && hm <= '22:00') try { hangat_(); } catch (e) { console.warn('Cache: ' + e); }
  if (hm < '06:00' || hm > '18:00') return;
  syncDaily_();
  try { segerakJadual_(true); } catch (e) { console.warn('Jadual: ' + e); }
  try { prosesTertunggak_(); } catch (e) { console.warn('Relief: ' + e); }
  if (hm > '13:00') return;
  if (!dayInfo_(d).sekolah) return;
  try { if (!dayBook_().getSheetByName(dayName_(d))) buildDaily_(d); } catch (e) { console.warn('Helaian harian: ' + e); }
  const props = PropertiesService.getScriptProperties();
  const url = ScriptApp.getService().getUrl() || '';
  const tarikh = d.split('-').reverse().join('/');

  // 1. Guru belum isi → HEM
  const tGuru = setting_('MASA_GURU') || '08:00';
  if (hm >= tGuru && props.getProperty('notiGuru') !== d) {
    const filled = {};
    rows_(SH.isian).forEach(function (r) { if (normDate_(r[0]) === d) filled[r[1]] = 1; });
    const kelas = [];
    students_().forEach(function (s) { if (!filled[s.c] && kelas.indexOf(s.c) < 0) kelas.push(s.c); });
    if (kelas.length) {
      hantar_('HEM', 'Kehadiran ' + tarikh + ': ' + kelas.length + ' kelas belum diisi',
        'Assalamualaikum dan salam sejahtera,\n\nSehingga ' + tGuru + ', kelas berikut belum mengisi murid tidak hadir:\n\n- ' +
        kelas.join('\n- ') + '\n\nSila ingatkan guru kelas berkenaan.\n\n' + url);
    }
    props.setProperty('notiGuru', d);
  }

  // 2. HEM belum sahkan → RMT
  const tHem = setting_('MASA_HEM') || '08:30';
  if (hm >= tHem && props.getProperty('notiHem') !== d) {
    const day = getDay_(d);
    if (!day.conf || day.conf.stale) {
      hantar_('RMT', 'RMT ' + tarikh + ': GPK HEM belum ' + (day.conf ? 'sahkan semula' : 'sahkan'),
        'Sehingga ' + tHem + ', senarai tidak hadir hari ini ' + (day.conf ? 'ada isian baru yang belum disahkan semula' : 'belum disahkan oleh GPK HEM') +
        '.\nBilangan RMT belum muktamad.\n\n' + url);
    }
    props.setProperty('notiHem', d);
  }
}

/* Hantar kepada peranan 'HEM' atau 'RMT': emel (jika ada) + Telegram (jika ada) */
function hantar_(role, subject, body) {
  const to = setting_('EMAIL_' + role);
  if (to) MailApp.sendEmail(to, subject, body);
  tg_(setting_('TG_CHAT_' + role), '🔔 ' + subject + '\n\n' + body);
}

/* ---------- Telegram ---------- */
function tg_(chat, text) {
  const tok = setting_('TG_TOKEN');
  if (!tok || !chat) return;
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + tok + '/sendMessage', {
    method: 'post', payload: { chat_id: String(chat), text: text, disable_web_page_preview: 'true' }, muteHttpExceptions: true
  });
  if (r.getResponseCode() !== 200) console.warn('Telegram gagal: ' + r.getContentText());
}

/* Selepas tambah bot ke group dan hantar /start di sana (atau chat peribadi dengan bot),
   jalankan ini. ID chat yang dijumpai akan ditulis di bawah tab Tetapan. */
function cariChatId() {
  const tok = setting_('TG_TOKEN');
  if (!tok) throw new Error('Isi TG_TOKEN dalam tab Tetapan dahulu.');
  const res = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + tok + '/getUpdates', { muteHttpExceptions: true }).getContentText());
  if (!res.ok) throw new Error('Token salah atau Telegram tidak dapat dihubungi.');
  const seen = {};
  res.result.forEach(function (u) {
    const m = u.message || u.channel_post || u.my_chat_member || {};
    const c = m.chat;
    if (c) seen[c.id] = c.title || [c.first_name, c.last_name].filter(Boolean).join(' ') || c.username || '';
  });
  const ids = Object.keys(seen);
  if (!ids.length) throw new Error('Tiada chat dijumpai. Hantar /start dalam group atau chat bot, kemudian cuba lagi.');
  const t = sh_(SH.tet);
  ids.forEach(function (id) { t.appendRow(['(dijumpai) ' + seen[id], id]); });
}

/* Uji Telegram: hantar mesej contoh ke semua chat yang diisi */
function ujiTelegram() {
  ['TG_CHAT_HEM', 'TG_CHAT_RMT', 'TG_CHAT_GROUP'].forEach(function (k) {
    tg_(setting_(k), '✅ Ujian bot kehadiran (' + k.replace('TG_CHAT_', '') + ') berjaya.');
  });
}

/* Uji: hantar emel contoh kepada kedua-dua alamat sekarang */
function ujiNoti() {
  hantar_('HEM', '[Ujian] Notifikasi kehadiran', 'Ini mesej ujian untuk GPK HEM.');
  hantar_('RMT', '[Ujian] Notifikasi RMT', 'Ini mesej ujian untuk penyelaras RMT.');
}

/* Uji: anggap sekarang 8:35 pagi dan GPK HEM belum sahkan → hantar emel sebenar kepada EMAIL_RMT */
function ujiRmt835() {
  if (!setting_('EMAIL_RMT') && !setting_('TG_CHAT_RMT')) throw new Error('Isi EMAIL_RMT atau TG_CHAT_RMT dalam tab Tetapan dahulu.');
  const d = today_(), tarikh = d.split('-').reverse().join('/');
  const day = getDay_(d);
  const url = ScriptApp.getService().getUrl() || '(URL web app akan keluar selepas Deploy)';
  hantar_('RMT', '[Ujian 8:35] RMT ' + tarikh + ': GPK HEM belum ' + (day.conf ? 'sahkan semula' : 'sahkan'),
    'Sehingga ' + (setting_('MASA_HEM') || '08:30') + ', senarai tidak hadir hari ini ' +
    (day.conf ? 'ada isian baru yang belum disahkan semula' : 'belum disahkan oleh GPK HEM') +
    '.\nBilangan RMT belum muktamad.\n\n' + url);
}

/* ---------- Admin ---------- */
function admin_(pin) {
  const real = setting_('PIN_ADMIN'), g = String(pin || '');
  if (!real || (g !== real && g !== token_('ADMIN', real))) throw new Error('PIN Admin salah.');
}
function adminData(pin) {
  admin_(pin);
  let ji = {}; try { ji = JSON.parse(PropertiesService.getScriptProperties().getProperty('jadualInfo') || '{}'); } catch (e) {}
  return { students: students_(), teachers: teachers_(), jawatan: jawatan_(), jadualInfo: ji,
    guru: staff_().map(function (t) { return { nm: t.nm, jaw: t.jaw, role: t.role, kunci: !!t.kl, kelas: t.kelas }; }) };
}
/* ---------- Laporan kehadiran ----------
 * jenis 'semua': guru kelas (kelas sendiri), GPK HEM dan Admin (semua kelas)
 * jenis 'rmt' (murid RMT & susu): Penyelaras RMT, GPK HEM dan Admin
 * x = {jenis, dari, hingga}. Pulang setiap hari: x = selepas pengesahan GPK HEM, i = isian asal guru {kelas: [id]} */
function laporan(a, x) {
  const u = auth_(a), t = u.admin ? null : findStaff_(u.name); x = x || {};
  const rmt = x.jenis === 'rmt', semua = u.admin || u.role === 'hem' || (rmt && u.role === 'rmt');
  if (!semua && (rmt || !t || !t.kelas)) throw new Error(rmt ? 'Hanya Penyelaras RMT, GPK HEM atau Admin boleh lihat laporan RMT dan susu.' : 'Hanya guru kelas, GPK HEM atau Admin boleh lihat laporan ini.');
  const dari = normDate_(x.dari), had = normDate_(x.hingga), kini = today_(), hingga = had > kini ? kini : had;
  if (!dari || !had) throw new Error('Tarikh tidak sah.');
  const murid = students_().filter(function (s) { return (semua || s.c === t.kelas) && (!rmt || s.rmt); }), ada = {}, kls = {}, sah = {}, isi = {}, hari = [], gk = {};
  murid.forEach(function (s) { ada[s.id] = 1; kls[s.c] = 1; });
  rows_(SH.sah).forEach(function (r) { const d = normDate_(r[0]); if (d >= dari && d <= hingga) sah[d] = split_(r[1]).filter(function (id) { return ada[id]; }); });
  rows_(SH.isian).forEach(function (r) { const d = normDate_(r[0]); if (d >= dari && d <= hingga && kls[r[1]]) (isi[d] = isi[d] || {})[r[1]] = split_(r[2]).filter(function (id) { return ada[id]; }); });
  const p = dari.split('-').map(Number), c = new Date(p[0], p[1] - 1, p[2]);
  for (let i = 0; i < 45; i++, c.setDate(c.getDate() + 1)) {
    const d = c.getFullYear() + '-' + ('0' + (c.getMonth() + 1)).slice(-2) + '-' + ('0' + c.getDate()).slice(-2);
    if (d > hingga) break;
    if (dayInfo_(d).sekolah || sah[d] || isi[d]) hari.push({ d: d, sah: !!sah[d], x: sah[d] || [], i: isi[d] || {} });
  }
  staff_().forEach(function (s) { if (s.kelas) gk[s.kelas] = s.nm; });
  return { murid: murid.map(function (s) { return { id: s.id, nm: s.nm, c: s.c }; }), hari: hari, gk: gk, kelas: semua ? '' : t.kelas };
}

/* st = {id?, y, c, nm, rmt} ; tanpa id = murid baharu */
function adminSaveStudent(pin, st) {
  admin_(pin);
  const nm = String(st.nm || '').trim().slice(0, 80), c = String(st.c || '').trim().slice(0, 30), y = Number(st.y);
  if (!nm || !c || !(y >= 1 && y <= 6)) throw new Error('Nama, Tahun (1-6) dan Kelas diperlukan.');
  withLock_(function () {
    const s = sh_(SH.murid), v = s.getDataRange().getDisplayValues();
    const row = [String(y), c, nm, st.rmt ? 'YA' : 'TIDAK', 'YA'];
    if (st.id) {
      for (let i = 1; i < v.length; i++) if (v[i][0].trim() === st.id) { s.getRange(i + 1, 2, 1, 5).setValues([row]); return; }
      throw new Error('Murid tidak dijumpai.');
    }
    let max = 0;
    v.slice(1).forEach(function (r) { const n = parseInt(String(r[0]).replace(/\D/g, ''), 10); if (n > max) max = n; });
    s.appendRow(['M' + ('00' + (max + 1)).slice(-3)].concat(row));
  });
  dirty_(SH.murid);
  return adminData(pin);
}
function adminRemoveStudent(pin, id) {
  admin_(pin);
  withLock_(function () {
    const s = sh_(SH.murid), v = s.getDataRange().getDisplayValues();
    for (let i = 1; i < v.length; i++) if (v[i][0].trim() === id) { s.getRange(i + 1, 6).setValue('TIDAK'); return; }
  });
  dirty_(SH.murid);
  return adminData(pin);
}
/* g = {nm, jaw, role: 'guru'|'hem'|'rmt'|'gpk', kl: kata laluan baharu (kosong = kekal), buang: true untuk buang kata laluan} */
function adminSaveTeacher(pin, oldName, g) {
  admin_(pin);
  g = g || {};
  const nm = String(g.nm || '').replace(/\s+/g, ' ').trim().slice(0, 60), kl = String(g.kl || '').trim();
  if (!nm) throw new Error('Nama guru diperlukan.');
  if (['HEM', 'RMT', 'GPK', 'ADMIN'].indexOf(nk_(nm)) >= 0) throw new Error('Nama ini dikhaskan. Tulis nama sebenar guru.');
  if (kl && (kl.length < 4 || kl.length > 30)) throw new Error('Kata laluan mesti 4 hingga 30 aksara.');
  withLock_(function () {
    let s = ss_().getSheetByName(SH.guru);
    if (!s) s = ss_().insertSheet(SH.guru);
    if (s.getMaxColumns() < 5) s.insertColumnsAfter(s.getMaxColumns(), 5 - s.getMaxColumns());
    s.getRange('A:E').setNumberFormat('@');
    s.getRange(1, 1, 1, 5).setValues([GURU_HEAD]).setFontWeight('bold');
    const v = s.getDataRange().getDisplayValues();
    let at = -1;
    for (let i = 1; i < v.length; i++) {
      if (oldName && nk_(v[i][0]) === nk_(oldName)) at = i;
      else if (nk_(v[i][0]) === nk_(nm)) throw new Error('Nama ' + nm + ' sudah ada dalam senarai.');
    }
    if (oldName && at < 0) throw new Error('Guru tidak dijumpai.');
    const lama = at > 0 ? String(v[at][3] || '') : '';
    const row = [nm, String(g.jaw || '').trim().slice(0, 40), g.role === 'hem' ? 'HEM' : g.role === 'rmt' ? 'RMT' : g.role === 'gpk' ? 'GPK' : 'GURU', kl ? hash_(kl) : g.buang ? '' : lama, g.kelas == null ? (at > 0 ? String(v[at][4] || '') : '') : String(g.kelas).trim().slice(0, 40)];
    /* satu kelas, seorang guru kelas: kelas berpindah kepada guru ini */
    if (row[4]) for (let i = 1; i < v.length; i++) if (i !== at && String(v[i][4] || '').trim() === row[4]) s.getRange(i + 1, 5).setValue('');
    if (at > 0) s.getRange(at + 1, 1, 1, 5).setValues([row]); else s.appendRow(row);
    if (at > 0 && String(v[at][0]).trim() !== nm) tukarNama_(String(v[at][0]).trim(), nm);
  });
  dirty_(SH.guru);
  return adminData(pin);
}
/* Bila nama guru ditukar, jadual, relief, urusan, tempahan, makluman dan gambar ikut nama baharu */
function tukarNama_(lama, baru) {
  [['Jadual', 1], ['Jadual', 7], ['Relief', 5], ['Relief', 6], ['UrusanPenting', 3], ['Tempahan', 5], ['Makluman', 3], ['Balasan', 4], ['Program', 8], ['Reaksi', 2], ['Semakan', 3], [FOTO, 1]].forEach(function (x) {
    const s = ss_().getSheetByName(x[0]), n = s ? s.getLastRow() : 0;
    if (n < 2) return;
    const from = x[0] === FOTO ? 'G:' + lama : lama, to = x[0] === FOTO ? 'G:' + baru : baru;
    const r = s.getRange(2, x[1], n - 1, 1), v = r.getDisplayValues();
    let ada = false;
    v.forEach(function (c) { if (nk_(c[0]) === nk_(from)) { c[0] = to; ada = true; } });
    if (ada) { r.setValues(v); dirty_(x[0]); if (x[0] === FOTO) PropertiesService.getScriptProperties().setProperty('photoVer', String(Date.now())); }
  });
}
function adminRemoveTeacher(pin, name) {
  admin_(pin);
  withLock_(function () {
    const s = ss_().getSheetByName(SH.guru);
    if (!s) return;
    const v = s.getDataRange().getDisplayValues();
    for (let i = v.length - 1; i >= 1; i--) if (v[i][0].trim() === name) s.deleteRow(i + 1);
  });
  dirty_(SH.guru);
  return adminData(pin);
}
/* Betulkan nama guru yang mengisi kehadiran bagi satu kelas pada satu tarikh */
function adminSetBy(pin, d, kelas, by) {
  admin_(pin);
  d = normDate_(d); by = String(by || '').trim().slice(0, 60);
  if (!d || !by) throw new Error('Tarikh dan nama guru diperlukan.');
  withLock_(function () {
    const s = sh_(SH.isian), v = s.getDataRange().getDisplayValues();
    for (let i = 1; i < v.length; i++) if (normDate_(v[i][0]) === d && v[i][1] === kelas) { s.getRange(i + 1, 5).setValue(by); return; }
    throw new Error('Isian tidak dijumpai.');
  });
  dirty_(SH.isian);
  return getDay_(d);
}

/* Import senarai murid dari fail (dibaca di telefon/komputer, dihantar sebagai senarai)
   list = [{nm, y, c, rmt}], teachers = [nama] (pilihan), mode = 'ganti' | 'tambah' */
function adminImport(pin, list, teachers, mode) {
  admin_(pin);
  list = (list || []).filter(function (x) { return x && String(x.nm || '').trim() && Number(x.y) >= 1 && Number(x.y) <= 6; });
  if (!list.length) throw new Error('Tiada murid dijumpai dalam fail.');
  const norm = function (v) { return String(v || '').replace(/\s+/g, ' ').trim().toUpperCase(); };
  const res = { tambah: 0, kemaskini: 0, nyahaktif: 0, guru: 0 };
  withLock_(function () {
    const s = sh_(SH.murid), v = s.getDataRange().getDisplayValues(), head = v.shift();
    const rows = v.map(function (r) { const x = r.slice(0, 6); while (x.length < 6) x.push(''); return x; });
    const idx = {};
    let max = 0;
    rows.forEach(function (r, i) {
      idx[norm(r[3]) + '|' + norm(r[2])] = i;
      const n = parseInt(String(r[0]).replace(/\D/g, ''), 10); if (n > max) max = n;
      if (mode === 'ganti' && String(r[5]).toUpperCase() !== 'TIDAK') { r[5] = 'TIDAK'; r._off = 1; }
    });
    const add = [];
    list.forEach(function (x) {
      const nm = String(x.nm).trim().slice(0, 80), c = String(x.c || x.y).trim().slice(0, 30), y = String(Number(x.y));
      const k = norm(nm) + '|' + norm(c);
      if (idx[k] !== undefined) {
        const r = rows[idx[k]];
        r[1] = y; r[2] = c; r[3] = nm; r[4] = x.rmt ? 'YA' : 'TIDAK'; r[5] = 'YA'; delete r._off; res.kemaskini++;
      } else {
        max++; add.push(['M' + ('00' + max).slice(-3), y, c, nm, x.rmt ? 'YA' : 'TIDAK', 'YA']); idx[k] = -1; res.tambah++;
      }
    });
    rows.forEach(function (r) { if (r._off) res.nyahaktif++; delete r._off; });
    if (head.length < 6) s.getRange(1, 6).setValue('Aktif (YA/TIDAK)');
    if (rows.length) s.getRange(2, 1, rows.length, 6).setValues(rows);
    if (add.length) s.getRange(rows.length + 2, 1, add.length, 6).setNumberFormat('@').setValues(add);
    (teachers || []).forEach(function (t) {
      t = String(t || '').trim().slice(0, 60);
      if (t && teachers_().map(norm).indexOf(norm(t)) < 0) {
        let g = ss_().getSheetByName(SH.guru);
        if (!g) { g = ss_().insertSheet(SH.guru); g.getRange('A:A').setNumberFormat('@'); g.getRange(1, 1).setValue('Nama guru').setFontWeight('bold'); }
        g.appendRow([t]); dirty_(SH.guru); res.guru++;
      }
    });
  });
  dirty_(SH.murid); dirty_(SH.guru);
  const out = adminData(pin);
  out.hasil = res;
  return out;
}

/* ---------- Helaian harian (satu tab setiap hari + infografik) ----------
 * Lajur: TAHUN | NAMA MURID | RMT | KEHADIRAN (GURU) | KEHADIRAN (SELEPAS PENGESAHAN HEM)
 * Dicipta automatik jam 6 pagi (hari persekolahan) atau semasa isian pertama.
 * Dikemas kini setiap kali guru hantar dan bila HEM sahkan.
 * Pilihan: isi SHEET_HARIAN (ID spreadsheet lain) dalam Tetapan untuk simpan tab harian di fail lain.
 */
const YRCOL = ['#ffe3e3', '#ffefd9', '#fff6cc', '#dcf7f3', '#e1ecff', '#efe3ff'];
function dayBook_() { const id = setting_('SHEET_HARIAN'); return id ? SpreadsheetApp.openById(id) : ss_(); }
function dayName_(d) { const p = d.split('-'); return p[2] + '-' + p[1] + '-' + p[0] + ' (' + HARI[new Date(+p[0], +p[1] - 1, +p[2]).getDay()] + ')'; }
function sortedStudents_() {
  return students_().sort(function (a, b) { return a.y - b.y || a.c.localeCompare(b.c) || a.nm.localeCompare(b.nm); });
}
function dailyRows_(day, st) {
  return st.map(function (s) {
    const r = day.abs[s.c];
    const g = r ? (r.ids.indexOf(s.id) >= 0 ? 'TIDAK HADIR' : 'HADIR') : 'BELUM DIISI';
    const h = day.conf ? (day.conf.ids.indexOf(s.id) >= 0 ? 'TIDAK HADIR' : 'HADIR') : '';
    return [g, h];
  });
}
function dailyStatus_(day, st) {
  const kelas = {};
  st.forEach(function (s) { kelas[s.c] = 1; });
  const nK = Object.keys(kelas).length, nF = Object.keys(day.abs).filter(function (k) { return kelas[k]; }).length;
  return 'Isian guru: ' + nF + '/' + nK + ' kelas  ·  Pengesahan HEM: ' +
    (day.conf ? 'Disahkan ' + String(day.conf.at).slice(11, 16) + ' oleh ' + day.conf.by + (day.conf.stale ? ' (ada isian baru selepas pengesahan)' : '') : 'Belum disahkan') +
    (function () { try { const mf = menuFor_(day.date || today_()); return mf.menu ? '  ·  ' + (mf.minggu ? 'Minggu ' + mf.minggu + '  ·  ' : '') + 'Menu: ' + mf.menu + ' (Set ' + mf.set + ')' : ''; } catch (e) { return ''; } })() +
    '  ·  Dikemas kini ' + now_().slice(11, 16);
}

function buildDaily_(d) {
  d = normDate_(d);
  const book = dayBook_(), name = dayName_(d), st = sortedStudents_(), day = getDay_(d);
  let sh = book.getSheetByName(name);
  if (sh) book.deleteSheet(sh);
  const baseCount = Object.keys(SH).filter(function (k) { return book.getSheetByName(SH[k]); }).length;
  sh = book.insertSheet(name, baseCount);
  const N = st.length, H = 3, first = H + 1, last = H + Math.max(N, 1);
  const p = d.split('-'), tarikh = p[2] + '/' + p[1] + '/' + p[0], hari = HARI[new Date(+p[0], +p[1] - 1, +p[2]).getDay()];
  sh.setHiddenGridlines(true);
  sh.setColumnWidth(1, 70); sh.setColumnWidth(2, 280); sh.setColumnWidth(3, 80); sh.setColumnWidth(4, 170); sh.setColumnWidth(5, 230);
  sh.setColumnWidth(6, 30); sh.setColumnWidth(7, 110); sh.setColumnWidth(8, 70);
  sh.getRange('A1:E1').merge().setValue('KEHADIRAN MURID & RMT  ·  ' + hari + ', ' + tarikh)
    .setFontSize(16).setFontWeight('bold').setFontColor('#1d2340').setVerticalAlignment('middle');
  sh.setRowHeight(1, 40);
  sh.getRange('A2:E2').merge().setValue(dailyStatus_(day, st)).setFontColor('#5c6480').setFontStyle('italic');
  sh.getRange(H, 1, 1, 5).setValues([['TAHUN', 'NAMA MURID', 'RMT', 'KEHADIRAN (GURU)', 'KEHADIRAN (SELEPAS PENGESAHAN HEM)']])
    .setFontWeight('bold').setBackground('#1d2340').setFontColor('#ffffff').setWrap(true)
    .setVerticalAlignment('middle').setHorizontalAlignment('center');
  sh.setRowHeight(H, 44);
  if (N) {
    sh.getRange(first, 1, N, 1).setValues(st.map(function (s) { return [s.y]; }));
    sh.getRange(first, 2, N, 4).setNumberFormat('@');
    sh.getRange(first, 2, N, 2).setValues(st.map(function (s) { return [s.nm, s.rmt ? 'YA' : 'TIDAK']; }));
    sh.getRange(first, 4, N, 2).setValues(dailyRows_(day, st));
    sh.getRange(first, 1, N, 5).setBorder(true, true, true, true, false, true, '#e4e8f2', SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(first, 1, N, 1).setHorizontalAlignment('center').setFontWeight('bold');
    sh.getRange(first, 3, N, 3).setHorizontalAlignment('center');
  }
  sh.getRange('A3').setNote(st.map(function (s) { return s.id; }).join(','));
  sh.setFrozenRows(H);

  const A_ = 'A' + first + ':A' + last, C_ = 'C' + first + ':C' + last, D_ = 'D' + first + ':D' + last, E_ = 'E' + first + ':E' + last;
  const rules = [];
  for (let y = 1; y <= 6; y++) rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(y).setBackground(YRCOL[y - 1]).setRanges([sh.getRange(A_)]).build());
  const de = sh.getRange('D' + first + ':E' + last);
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('TIDAK HADIR').setBackground('#ffe1e4').setFontColor('#c62828').setBold(true).setRanges([de]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('HADIR').setFontColor('#16a05a').setRanges([de]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('BELUM DIISI').setFontColor('#8b93ad').setItalic(true).setRanges([de]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('YA').setFontColor('#ff7a00').setBold(true).setRanges([sh.getRange(C_)]).build());

  /* ---- Infografik ---- */
  const r0 = last + 3;
  sh.getRange(r0, 1, 1, 5).merge().setValue('INFOGRAFIK KEHADIRAN  ·  ' + hari + ', ' + tarikh)
    .setBackground('#3a86ff').setFontColor('#ffffff').setFontWeight('bold').setFontSize(13).setVerticalAlignment('middle').setHorizontalAlignment('center');
  sh.setRowHeight(r0, 34);
  const conf = 'COUNTA(' + E_ + ')>0';
  sh.getRange(r0 + 1, 1, 1, 5).setValues([['JUMLAH MURID', 'HADIR (GURU)', 'HADIR (DISAHKAN HEM)', 'MURID RMT HADIR', '% KEHADIRAN']])
    .setFontSize(9).setFontWeight('bold').setFontColor('#5c6480').setHorizontalAlignment('center').setWrap(true);
  sh.getRange(r0 + 2, 1, 1, 5).setFormulas([[
    '=COUNTA(B' + first + ':B' + last + ')',
    '=COUNTIF(' + D_ + ',"HADIR")',
    '=IF(' + conf + ',COUNTIF(' + E_ + ',"HADIR"),"Belum")',
    '=IF(' + conf + ',COUNTIFS(' + C_ + ',"YA",' + E_ + ',"HADIR"),"-")&" / "&COUNTIF(' + C_ + ',"YA")',
    '=IFERROR(IF(' + conf + ',COUNTIF(' + E_ + ',"HADIR"),COUNTIF(' + D_ + ',"HADIR"))/COUNTA(B' + first + ':B' + last + '),0)'
  ]]).setFontSize(22).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(r0 + 2, 5).setNumberFormat('0.0%');
  sh.setRowHeight(r0 + 2, 48);
  ['#eef2fb', '#e1ecff', '#dcf7f3', '#ffefd9', '#efe3ff'].forEach(function (c, i) { sh.getRange(r0 + 1, i + 1, 2, 1).setBackground(c); });
  ['#1d2340', '#3a86ff', '#16a05a', '#ff7a00', '#8338ec'].forEach(function (c, i) { sh.getRange(r0 + 2, i + 1).setFontColor(c); });

  const t0 = r0 + 4;
  sh.getRange(t0, 1, 1, 5).setValues([['TAHUN', 'JUMLAH MURID', 'HADIR (GURU)', 'HADIR (DISAHKAN HEM)', 'RMT HADIR (HEM)']])
    .setFontWeight('bold').setBackground('#1d2340').setFontColor('#ffffff').setHorizontalAlignment('center').setWrap(true);
  const tbl = [];
  for (let y = 1; y <= 6; y++) {
    tbl.push(['Tahun ' + y,
      '=COUNTIF(' + A_ + ',' + y + ')',
      '=COUNTIFS(' + A_ + ',' + y + ',' + D_ + ',"HADIR")',
      '=COUNTIFS(' + A_ + ',' + y + ',' + E_ + ',"HADIR")',
      '=IF(' + conf + ',COUNTIFS(' + A_ + ',' + y + ',' + C_ + ',"YA",' + E_ + ',"HADIR"),"-")&" / "&COUNTIFS(' + A_ + ',' + y + ',' + C_ + ',"YA")']);
  }
  tbl.push(['JUMLAH', '=SUM(B' + (t0 + 1) + ':B' + (t0 + 6) + ')', '=SUM(C' + (t0 + 1) + ':C' + (t0 + 6) + ')', '=SUM(D' + (t0 + 1) + ':D' + (t0 + 6) + ')',
    '=IF(' + conf + ',COUNTIFS(' + C_ + ',"YA",' + E_ + ',"HADIR"),"-")&" / "&COUNTIF(' + C_ + ',"YA")']);
  sh.getRange(t0 + 1, 1, 7, 5).setFormulas(tbl.map(function (r) { return r.map(String); }));
  sh.getRange(t0 + 1, 1, 7, 5).setHorizontalAlignment('center').setBorder(true, true, true, true, true, true, '#e4e8f2', SpreadsheetApp.BorderStyle.SOLID);
  for (let y = 1; y <= 6; y++) sh.getRange(t0 + y, 1).setBackground(YRCOL[y - 1]).setFontWeight('bold');
  sh.getRange(t0 + 7, 1, 1, 5).setFontWeight('bold').setBackground('#eef2fb');

  // data carta pai (lajur G:H)
  sh.getRange(t0, 7, 3, 2).setValues([['Data carta', ''], ['Hadir', ''], ['Tidak hadir', '']]);
  sh.getRange(t0 + 1, 8, 2, 1).setFormulas([
    ['=IF(' + conf + ',COUNTIF(' + E_ + ',"HADIR"),COUNTIF(' + D_ + ',"HADIR"))'],
    ['=IF(' + conf + ',COUNTIF(' + E_ + ',"TIDAK HADIR"),COUNTIF(' + D_ + ',"TIDAK HADIR"))']]);
  sh.getRange(t0, 7, 3, 2).setFontColor('#8b93ad').setFontSize(9);

  // teks group
  const g0 = t0 + 9;
  sh.getRange(g0, 1, 1, 5).merge().setValue('TEKS UNTUK GROUP (selepas pengesahan HEM)').setFontWeight('bold').setFontColor('#8338ec');
  sh.getRange(g0 + 1, 1, 1, 5).merge().setValue(day.conf && day.conf.teks ? day.conf.teks : 'Belum disahkan oleh GPK HEM.')
    .setWrap(true).setVerticalAlignment('top').setBackground('#f7f3ff').setBorder(true, true, true, true, false, false, '#d6c4ff', SpreadsheetApp.BorderStyle.DASHED);
  sh.setRowHeight(g0 + 1, 190);

  // carta
  const c0 = g0 + 3;
  sh.insertChart(sh.newChart().asColumnChart()
    .addRange(sh.getRange(t0, 1, 7, 4))
    .setNumHeaders(1)
    .setOption('title', 'Kehadiran mengikut Tahun')
    .setOption('colors', ['#c9d2e6', '#3a86ff', '#2ec4b6'])
    .setOption('legend', { position: 'bottom' })
    .setOption('width', 420).setOption('height', 300)
    .setPosition(c0, 1, 0, 0).build());
  sh.insertChart(sh.newChart().asPieChart()
    .addRange(sh.getRange(t0 + 1, 7, 2, 2))
    .setOption('title', 'Hadir vs Tidak hadir')
    .setOption('pieHole', 0.55)
    .setOption('colors', ['#16a05a', '#e63946'])
    .setOption('legend', { position: 'bottom' })
    .setOption('width', 380).setOption('height', 300)
    .setPosition(c0, 4, 0, 0).build());

  sh.setConditionalFormatRules(rules);
  return sh;
}

function updateDaily_(d) {
  d = normDate_(d);
  const book = dayBook_(), sh = book.getSheetByName(dayName_(d));
  const st = sortedStudents_();
  if (!sh || String(sh.getRange('A3').getNote()) !== st.map(function (s) { return s.id; }).join(',')) return buildDaily_(d);
  const day = getDay_(d), N = st.length, first = 4, last = 3 + Math.max(N, 1);
  if (N) sh.getRange(first, 4, N, 2).setValues(dailyRows_(day, st));
  sh.getRange('A2').setValue(dailyStatus_(day, st));
  sh.getRange(last + 3 + 4 + 9 + 1, 1).setValue(day.conf && day.conf.teks ? day.conf.teks : 'Belum disahkan oleh GPK HEM.');
  return sh;
}

/* Jalankan sendiri untuk cipta/bina semula tab hari ini */
function buatHelaianHariIni() { buildDaily_(today_()); }

/* ---------- Kelajuan: tab harian dikemas kini di belakang (setiap 5 minit) ---------- */
function markDaily_(d) {
  try {
    const p = PropertiesService.getScriptProperties(), cur = (p.getProperty('harianDirty') || '').split(',').filter(String);
    if (cur.indexOf(d) < 0) { cur.push(d); p.setProperty('harianDirty', cur.join(',')); }
  } catch (e) { console.warn(e); }
}
function syncDaily_() {
  const p = PropertiesService.getScriptProperties(), list = (p.getProperty('harianDirty') || '').split(',').filter(String);
  if (!list.length) return;
  p.deleteProperty('harianDirty');
  list.forEach(function (d) { try { updateDaily_(d); } catch (e) { console.warn('Helaian harian ' + d + ': ' + e); markDaily_(d); } });
}

/* ---------- Admin: tukar PIN ---------- */
function adminSetPin(pin, role, newPin) {
  admin_(pin);
  role = String(role || '').toUpperCase();
  if (['HEM', 'RMT', 'GPK', 'ADMIN'].indexOf(role) < 0) throw new Error('Peranan tidak sah.');
  newPin = String(newPin || '').trim();
  if (!/^\d{4,6}$/.test(newPin)) throw new Error('PIN mesti 4 hingga 6 digit nombor.');
  withLock_(function () {
    upsert_(SH.tet, function (r) { return r[0].trim() === 'PIN_' + role; }, ['PIN_' + role, newPin]);
  });
  return { ok: true };
}

/* ---------- Gambar profil (murid oleh guru, guru oleh admin) ---------- */
const FOTO = 'Foto';
function photoVer_() { return PropertiesService.getScriptProperties().getProperty('photoVer') || '0'; }
function getPhotos(a) {
  auth_(a);
  const s = ss_().getSheetByName(FOTO), out = {};
  if (s && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0] && r[1]) out[r[0]] = r[1]; });
  return { ver: photoVer_(), photos: out };
}
/* kind: 'S' (murid, key = ID, oleh sesiapa yang log masuk) atau 'G' (guru, key = nama, oleh Admin) */
function setPhoto(a, kind, key, dataUrl) {
  const u = auth_(a);
  if (kind === 'G' && !u.admin) throw new Error('Hanya Admin boleh tukar gambar guru.');
  dataUrl = String(dataUrl || '');
  if (dataUrl && (!/^data:image\/(jpeg|png|webp);base64,/.test(dataUrl) || dataUrl.length > 45000)) throw new Error('Gambar tidak sah atau terlalu besar.');
  const k = kind + ':' + key;
  withLock_(function () {
    let s = ss_().getSheetByName(FOTO);
    if (!s) { s = ss_().insertSheet(FOTO); s.getRange(1, 1, 1, 2).setValues([['Kunci', 'Gambar (data)']]).setFontWeight('bold'); s.hideSheet(); }
    const n = s.getLastRow(), keys = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return r[0]; }) : [];
    const i = keys.indexOf(k);
    if (i >= 0) { if (dataUrl) s.getRange(i + 2, 2).setValue(dataUrl); else s.deleteRow(i + 2); }
    else if (dataUrl) s.appendRow([k, dataUrl]);
    PropertiesService.getScriptProperties().setProperty('photoVer', String(Date.now()));
  });
  return { ver: photoVer_() };
}

/* ---------- Sandaran mingguan (Jumaat malam) ---------- */
function sandaran() {
  const f = DriveApp.getFileById(SHEET_ID);
  const name = f.getName() + ' - Sandaran ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  f.makeCopy(name);
}
function setupSandaran() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'sandaran') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sandaran').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(20).inTimezone(TZ).create();
}

/* ---------- Menu RMT: 2 set berselang minggu (A, B, A, B...) dalam tab "Menu" ----------
 * Tab Menu: baris 2-7 = Isnin..Sabtu, lajur B = Set A, lajur C = Set B.
 * Sel B9 = tarikh Isnin bagi satu minggu Set A (rujukan giliran).
 */
const MENU_TAB = 'Menu';
const MENU_DEF = ['', 'Nasi Lemak', 'Nasi Ayam', 'Roti Canai', 'Bun + Kari Ayam / Kari Ikan Tenggiri', 'Bihun Goreng Putih', ''];
function mondayOf_(d) { const p = d.split('-').map(Number), x = new Date(p[0], p[1] - 1, p[2]); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return Utilities.formatDate(x, TZ, 'yyyy-MM-dd'); }
function menuSheet_() {
  let s = ss_().getSheetByName(MENU_TAB);
  if (s) return s;
  s = ss_().insertSheet(MENU_TAB);
  s.getRange('A:C').setNumberFormat('@');
  const old = function (i) { return setting_('MENU_' + i) || MENU_DEF[i]; };
  const rows = [['Hari', 'Set A', 'Set B']];
  for (let i = 1; i <= 6; i++) rows.push([HARI[i], old(i), '']);
  s.getRange(1, 1, 7, 3).setValues(rows);
  s.getRange(9, 1, 2, 2).setValues([['Minggu Set A bermula (Isnin)', mondayOf_(today_())], ['Nota', 'Set A dan Set B bergilir setiap minggu. Edit melalui app (RMT > Edit menu).']]);
  s.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#dcf7f3');
  s.getRange(9, 1).setFontWeight('bold');
  s.setColumnWidth(1, 210); s.setColumnWidth(2, 300); s.setColumnWidth(3, 300);
  s.setFrozenRows(1);
  return s;
}
function menu_() {
  let v = readTab_(MENU_TAB);
  if (!v.length) { menuSheet_(); dirty_(MENU_TAB); v = readTab_(MENU_TAB); }
  const c = function (i, k) { return String((v[i] || [])[k] || '').trim(); }, m = { A: {}, B: {}, mula: normDate_(c(7, 1)) || mondayOf_(today_()) };
  for (let i = 1; i <= 6; i++) { m.A[i] = c(i - 1, 1); m.B[i] = c(i - 1, 2); }
  return m;
}
/* Jadual minggu persekolahan (tab "Minggu"): Minggu | Isnin | Jumaat. Minggu ganjil = Set A, genap = Set B. */
function weeks_() {
  const out = {};
  readTab_('Minggu').forEach(function (r) { const n = parseInt(r[0], 10), d = normDate_(r[1]); if (n && d) out[mondayOf_(d)] = n; });
  return out;
}
function menuFor_(d, m, w) {
  m = m || menu_(); w = w || weeks_();
  const p = d.split('-').map(Number), wd = new Date(p[0], p[1] - 1, p[2]).getDay();
  const n = w[mondayOf_(d)];
  let set;
  if (n) set = n % 2 === 1 ? 'A' : 'B';
  else {
    const weeks = Math.round((new Date(mondayOf_(d)) - new Date(mondayOf_(m.mula))) / 604800000);
    set = ((weeks % 2) + 2) % 2 === 0 ? 'A' : 'B';
  }
  return { set: set, minggu: n || null, menu: wd >= 1 && wd <= 6 ? m[set][wd] : '' };
}
/* data = {A:{1..6}, B:{1..6}, mula:'yyyy-mm-dd'} ; hanya Penyelaras RMT atau Admin */
function setMenu(a, data) {
  const u = auth_(a);
  if (u.role !== 'rmt' && !u.admin) throw new Error('Hanya Penyelaras RMT atau Admin boleh tukar menu.');
  data = data || {};
  const mula = normDate_(data.mula);
  if (!mula) throw new Error('Tarikh giliran tidak sah.');
  withLock_(function () {
    const s = menuSheet_(), rows = [];
    for (let i = 1; i <= 6; i++) rows.push([String((data.A || {})[i] || '').slice(0, 80), String((data.B || {})[i] || '').slice(0, 80)]);
    s.getRange(2, 2, 6, 2).setValues(rows);
    s.getRange(9, 2).setValue(mondayOf_(mula));
  });
  dirty_(MENU_TAB);
  return menu_();
}

/* =====================================================================
 * 1Ringlet: Pengesahan pengguna, Makluman, Jadual, Urusan Penting, Tempahan
 * ===================================================================== */
/* a = {name, role, pin} dari app. Akses sebenar diambil dari tab Guru, bukan dari telefon. */
let AUTHC = {};
function auth_(a) { const k = JSON.stringify(a || {}); return AUTHC[k] || (AUTHC[k] = sah_(a)); }
function sah_(a) {
  a = a || {};
  const role = String(a.role || ''), tamat = new Error('Sesi tamat. Sila log masuk semula.');
  if (role === 'admin') {
    if (!semakRahsia_('ADMIN', a.pin, setting_('PIN_ADMIN') || '-')) throw tamat;
    return { name: 'Admin', role: 'admin', admin: true };
  }
  const t = findStaff_(a.name);
  if (t) {
    const sec = secret_(t);
    if (sec && !semakRahsia_(t.nm, a.pin, sec)) throw tamat;
    return { name: t.nm, role: t.role, admin: false };
  }
  if ((role === 'hem' || role === 'rmt') && a.name === JAW_DEF[role] && !staff_().some(function (x) { return x.role === role; }) &&
    semakRahsia_(role, a.pin, setting_('PIN_' + role.toUpperCase()) || '-')) return { name: JAW_DEF[role], role: role, admin: false };
  throw tamat;
}
function tab_(name, head) {
  let s = ss_().getSheetByName(name);
  if (!s) {
    s = ss_().insertSheet(name);
    s.getRange('A:Z').setNumberFormat('@');
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#e8f3ff');
    s.setFrozenRows(1);
  }
  return s;
}
function uid_() { return Utilities.getUuid().slice(0, 8); }
function findRow_(s, col, val) {
  const n = s.getLastRow(); if (n < 2) return -1;
  const v = s.getRange(2, col, n - 1, 1).getDisplayValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(val)) return i + 2;
  return -1;
}

/* ---------- Makluman (seperti Google Classroom) ---------- */
const MK = { post: ['ID', 'Masa', 'Oleh', 'Tajuk', 'Teks', 'Fail (JSON)', 'Status', 'Senarai semak (JSON)'], reak: ['Post ID', 'Oleh', 'Emoji', 'Masa'], bal: ['ID', 'Post ID', 'Masa', 'Oleh', 'Teks', 'Status'], semak: ['Post ID', 'Perkara', 'Oleh', 'Masa'] };
const EMOJI = ['👍', '❤️', '👏', '✅', '❌'];
function feedFolder_() {
  const id = PropertiesService.getScriptProperties().getProperty('mkFolder');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('1Ringlet Makluman (fail)');
  PropertiesService.getScriptProperties().setProperty('mkFolder', f.getId());
  return f;
}
function getFeed(a) {
  auth_(a);
  const posts = readTab_('Makluman').filter(function (r) { return r[0] && r[6] !== 'PADAM'; }).map(function (r) {
    let f = [], q = []; try { f = JSON.parse(r[5] || '[]'); } catch (e) {} try { q = JSON.parse(r[7] || '[]'); } catch (e) {}
    return { id: r[0], at: r[1], by: r[2], tajuk: r[3], teks: r[4], fail: f, reaksi: {}, balasan: [], semak: q.map(function (t) { return { t: String(t), by: [] }; }) };
  }).reverse().slice(0, 40);
  const map = {}; posts.forEach(function (p) { map[p.id] = p; });
  readTab_('Reaksi').forEach(function (r) { const p = map[r[0]]; if (p) (p.reaksi[r[2]] = p.reaksi[r[2]] || []).push(r[1]); });
  readTab_('Balasan').forEach(function (r) { const p = map[r[1]]; if (p && r[5] !== 'PADAM') p.balasan.push({ id: r[0], at: r[2], by: r[3], teks: r[4] }); });
  if (posts.some(function (p) { return p.semak.length; })) readTab_('Semakan').forEach(function (r) { const p = map[r[0]], q = p && p.semak[Number(r[1]) - 1]; if (q) q.by.push({ n: r[2], at: r[3] }); });
  return posts;
}
/* f = {name, mime, data(base64)} ; had 10 MB ; gambar & fail sahaja (tiada video) */
function uploadFile(a, f) {
  const u = auth_(a);
  if (!f || !f.data) throw new Error('Fail kosong.');
  if (/^video\//.test(f.mime || '')) throw new Error('Video tidak dibenarkan. Kongsi pautan YouTube/Drive dalam teks.');
  const bytes = Utilities.base64Decode(f.data);
  if (bytes.length > 10 * 1024 * 1024) throw new Error('Fail melebihi 10 MB.');
  const file = feedFolder_().createFile(Utilities.newBlob(bytes, f.mime || 'application/octet-stream', String(f.name || 'fail').slice(0, 120)));
  try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) {} }
  file.setDescription('Dimuat naik oleh ' + u.name + ' melalui 1Ringlet');
  return { id: file.getId(), name: file.getName(), mime: file.getMimeType(), size: bytes.length };
}
function addPost(a, p) {
  const u = auth_(a);
  p = p || {};
  const tajuk = String(p.tajuk || '').trim().slice(0, 120), teks = String(p.teks || '').trim().slice(0, 5000);
  const semak = (p.semak || []).map(function (x) { return String(x || '').trim().slice(0, 120); }).filter(String).slice(0, 20);
  if (!tajuk && !teks && !(p.fail || []).length && !semak.length) throw new Error('Tulis tajuk, teks, senarai semak atau lampirkan fail.');
  const fail = (p.fail || []).slice(0, 8).map(function (x) { return { id: String(x.id), name: String(x.name), mime: String(x.mime || ''), size: Number(x.size || 0) }; });
  withLock_(function () {
    const s = tab_('Makluman', MK.post);
    if (s.getRange(1, 8).getDisplayValue() !== MK.post[7]) s.getRange(1, 8).setValue(MK.post[7]).setFontWeight('bold');
    s.appendRow([uid_(), now_(), u.name, tajuk, teks, JSON.stringify(fail), 'AKTIF', semak.length ? JSON.stringify(semak) : '']);
  });
  return getFeed(a);
}
function deletePost(a, id) {
  const u = auth_(a), s = tab_('Makluman', MK.post), r = findRow_(s, 1, id);
  if (r < 0) throw new Error('Makluman tidak dijumpai.');
  const row = s.getRange(r, 1, 1, 7).getDisplayValues()[0];
  if (row[2] !== u.name && !u.admin) throw new Error('Hanya penulis atau Admin boleh padam.');
  s.getRange(r, 7).setValue('PADAM'); dirty_('Makluman');
  try { JSON.parse(row[5] || '[]').forEach(function (f) { DriveApp.getFileById(f.id).setTrashed(true); }); } catch (e) {}
  return getFeed(a);
}
function react(a, id, emoji) {
  const u = auth_(a);
  if (EMOJI.indexOf(emoji) < 0) throw new Error('Reaksi tidak sah.');
  withLock_(function () {
    const s = tab_('Reaksi', MK.reak), n = s.getLastRow();
    const v = n > 1 ? s.getRange(2, 1, n - 1, 3).getDisplayValues() : [];
    for (let i = v.length - 1; i >= 0; i--) if (v[i][0] === id && v[i][1] === u.name && v[i][2] === emoji) { s.deleteRow(i + 2); return; }
    s.appendRow([id, u.name, emoji, now_()]);
  });
  return getFeed(a);
}
/* Tanda / buang tanda satu perkara dalam senarai semak (n bermula 1). Direkod: siapa dan bila. */
function tanda(a, id, n) {
  const u = auth_(a), ps = tab_('Makluman', MK.post), r = findRow_(ps, 1, id);
  let q = []; try { q = r > 0 ? JSON.parse(ps.getRange(r, 8).getDisplayValue() || '[]') : []; } catch (e) {}
  n = Number(n);
  if (!(n >= 1 && n <= q.length)) throw new Error('Senarai semak tidak dijumpai.');
  withLock_(function () {
    const s = tab_('Semakan', MK.semak), L = s.getLastRow(), v = L > 1 ? s.getRange(2, 1, L - 1, 3).getDisplayValues() : [];
    for (let i = v.length - 1; i >= 0; i--) if (v[i][0] === id && Number(v[i][1]) === n && v[i][2] === u.name) { s.deleteRow(i + 2); return; }
    s.appendRow([id, String(n), u.name, now_()]);
  });
  dirty_('Semakan');
  return getFeed(a);
}
function reply(a, id, teks) {
  const u = auth_(a); teks = String(teks || '').trim().slice(0, 2000);
  if (!teks) throw new Error('Balasan kosong.');
  withLock_(function () { tab_('Balasan', MK.bal).appendRow([uid_(), id, now_(), u.name, teks, 'AKTIF']); });
  return getFeed(a);
}
function deleteReply(a, rid) {
  const u = auth_(a), s = tab_('Balasan', MK.bal), r = findRow_(s, 1, rid);
  if (r < 0) throw new Error('Balasan tidak dijumpai.');
  if (s.getRange(r, 4).getDisplayValue() !== u.name && !u.admin) throw new Error('Hanya penulis atau Admin boleh padam.');
  s.getRange(r, 6).setValue('PADAM'); dirty_('Balasan');
  return getFeed(a);
}

/* ---------- Jadual waktu & relief ----------
 * Tab Waktu:  No | Mula | Tamat
 * Tab Jadual: Guru | Hari | Waktu | Subjek | Kelas   (kelas bergabung: "5 Kamban + 6 Kamban", atau baris berasingan pada waktu sama)
 * Tab Relief: Tarikh | Waktu | Kelas | Subjek | Guru asal | Guru ganti | Catatan
 */
function waktu_() {
  return readTab_('Waktu').filter(function (r) { return r[0]; }).map(function (r) { return { n: Number(r[0]), mula: r[1], tamat: r[2] }; });
}
/* ===== Jadual sebenar =====
 * Sumber: spreadsheet JADUAL, tab "Jadual" (Kelas | Hari | Waktu | Masa | Subjek | Guru | Guru ke-2 serentak).
 * App hanya MEMBACA sumber itu. Salinannya ditulis ke tab Jadual dalam spreadsheet ini supaya app laju
 * dan masih berfungsi jika sumber tidak dapat dibuka. Jangan edit salinan; edit di spreadsheet JADUAL. */
const JADUAL_URL = 'https://docs.google.com/spreadsheets/d/1ALe0cqfkiUT7lC7GVFs6pzALR2-kwiPfettVfC_yiUU/edit';
const JD_HEAD = ['Guru', 'Hari', 'Waktu', 'Subjek', 'Kelas', 'Masa', 'Guru serentak'];
function tanpaGelaran_(v) { return nk_(v).replace(/^((PN|PUAN|CIK|EN|ENCIK|TN|TUAN|CIKGU|CG|DR|HJ|HJH|MR|MRS|MS|MDM)\.?\s+)+/, ''); }
/* "Pn. Rajammah" -> Rajammah ; "Guru Besar" -> guru yang jawatannya Guru Besar */
function padanGuru_(nama, staf) {
  const k = nk_(nama), b = tanpaGelaran_(nama), f = b.split(' ')[0];
  const cari = function (fn) { const h = staf.filter(fn); return h.length === 1 ? h[0].nm : ''; };
  return cari(function (t) { return nk_(t.nm) === k; }) || cari(function (t) { return tanpaGelaran_(t.nm) === b; }) ||
    cari(function (t) { return t.jaw && nk_(t.jaw) === k; }) || cari(function (t) { return tanpaGelaran_(t.nm).split(' ')[0] === f; });
}
function segerakJadual_(paksa) {
  const cache = CacheService.getScriptCache(), props = PropertiesService.getScriptProperties();
  if (!paksa && cache.get('jsync')) return;
  cache.put('jsync', '1', 600);
  const info = { at: now_(), n: 0, tiada: [], ralat: '' };
  try {
    const url = setting_('JADUAL_URL') || JADUAL_URL, id = (url.match(/[-\w]{25,}/) || [])[0];
    const src = SpreadsheetApp.openById(id).getSheetByName('Jadual');
    if (!src) throw new Error('Tab "Jadual" tiada dalam spreadsheet sumber.');
    const v = src.getDataRange().getDisplayValues(), h = v.shift().map(function (x) { return String(x).trim().toLowerCase(); });
    const c = { kelas: h.indexOf('kelas'), hari: h.indexOf('hari'), waktu: h.indexOf('waktu'), masa: h.indexOf('masa'), subjek: h.indexOf('subjek'), guru: h.indexOf('guru'), g2: h.findIndex(function (x) { return x.indexOf('guru ke-2') === 0; }) };
    if (c.kelas < 0 || c.hari < 0 || c.waktu < 0 || c.subjek < 0 || c.guru < 0) throw new Error('Lajur Kelas, Hari, Waktu, Subjek atau Guru tidak dijumpai.');
    const staf = staff_(), kls = {}, map = {}, out = [], tiada = {};
    students_().forEach(function (s) { (kls[s.y] = kls[s.y] || {})[s.c] = 1; });
    const namaKelas = function (k) { const m = String(k).trim().match(/^tahun\s*(\d)$/i), a = m ? Object.keys(kls[m[1]] || {}) : []; return a.length === 1 ? a[0] : String(k).trim(); };
    const namaGuru = function (g) { g = String(g || '').trim(); if (!g) return ''; const p = padanGuru_(g, staf); if (!p) tiada[g] = 1; return p || g; };
    v.forEach(function (r) {
      const hari = String(r[c.hari]).trim(), w = String(r[c.waktu]).trim(), g1 = namaGuru(r[c.guru]), g2 = c.g2 < 0 ? '' : namaGuru(r[c.g2]);
      if (!hari || !w || !g1) return;
      [[g1, g2], [g2, g1]].forEach(function (p) {
        if (!p[0]) return;
        /* guru sama, hari dan waktu sama, kelas lain = kelas bergabung */
        const k = nk_(p[0]) + '|' + hari + '|' + w, kl = namaKelas(r[c.kelas]);
        if (map[k]) { if (map[k][4].split(' + ').indexOf(kl) < 0) map[k][4] += ' + ' + kl; return; }
        out.push(map[k] = [p[0], hari, w, String(r[c.subjek]).trim(), kl, c.masa < 0 ? '' : String(r[c.masa]).trim(), p[1]]);
      });
    });
    if (!out.length) throw new Error('Tab "Jadual" dalam spreadsheet sumber masih kosong.');
    info.n = out.length; info.tiada = Object.keys(tiada);
    const lama = readTab_('Jadual').map(function (r) { return JD_HEAD.map(function (x, i) { return String(r[i] || ''); }); }).filter(function (r) { return r[0]; });
    if (JSON.stringify(lama) !== JSON.stringify(out)) {
      withLock_(function () {
        const s = tab_('Jadual', JD_HEAD), n = s.getLastRow();
        if (s.getMaxColumns() < 7) s.insertColumnsAfter(s.getMaxColumns(), 7 - s.getMaxColumns());
        if (s.getMaxRows() < out.length + 1) s.insertRowsAfter(s.getMaxRows(), out.length + 1 - s.getMaxRows());
        s.getRange('A:G').setNumberFormat('@');
        s.getRange(1, 1, 1, 7).setValues([JD_HEAD]);
        s.getRange(2, 1, out.length, 7).setValues(out);
        if (n > out.length + 1) s.getRange(out.length + 2, 1, n - out.length - 1, 7).clearContent();
      });
      dirty_('Jadual');
    }
  } catch (e) {
    /* sumber gagal dibuka: app terus guna salinan terakhir */
    info.ralat = e.message; cache.put('jsync', '1', 120); console.warn('Jadual: ' + e);
  }
  props.setProperty('jadualInfo', JSON.stringify(info));
}
/* Dipanggil oleh app di belakang tabir selepas dibuka. Pulang jadual baharu, atau null jika tiada perubahan. */
function kemasJadual(a) {
  auth_(a);
  if (CacheService.getScriptCache().get('jsync')) return null;
  const lama = JSON.stringify(readTab_('Jadual'));
  segerakJadual_(false);
  return JSON.stringify(readTab_('Jadual')) === lama ? null : getJadual(a);
}
function adminSegerakJadual(pin) { admin_(pin); segerakJadual_(true); return adminData(pin); }

/* Waktu ikut hari (Isnin mula lebih lewat): { 1: [{n, mula, tamat}], ... } */
function masaHari_() {
  const o = {}, H = HARI.map(function (h) { return h.toLowerCase(); });
  readTab_('Jadual').forEach(function (r) {
    const h = H.indexOf(String(r[1]).trim().toLowerCase()), n = Number(r[2]), t = String(r[5] || '').match(/(\d{1,2}[:.]\d{2})\D+(\d{1,2}[:.]\d{2})/);
    if (h < 0 || !n || !t) return;
    (o[h] = o[h] || {})[n] = { n: n, mula: t[1].replace('.', ':'), tamat: t[2].replace('.', ':') };
  });
  Object.keys(o).forEach(function (h) { o[h] = Object.keys(o[h]).map(Number).sort(function (a, b) { return a - b; }).map(function (n) { return o[h][n]; }); });
  return o;
}
function waktuHari_(d) { const p = d.split('-'), m = masaHari_()[new Date(+p[0], +p[1] - 1, +p[2]).getDay()]; return m && m.length ? m : waktu_(); }
/* Waktu bukan PdP. Boleh ditukar dalam Tetapan (WAKTU_KHAS), format: "Semua 10:15-10:45 Rehat; Isnin 7:30-8:00 Perhimpunan" */
const WAKTU_KHAS = 'Isnin 7:30-8:00 Perhimpunan; Semua 10:00-10:15 PK/N; Semua 10:15-10:45 Rehat';
function waktuKhas_() {
  const H = HARI.map(function (h) { return h.toLowerCase(); });
  return (setting_('WAKTU_KHAS') || WAKTU_KHAS).split(';').map(function (x) {
    const m = x.trim().match(/^(\S+)\s+(\d{1,2}[:.]\d{2})\s*[-–]\s*(\d{1,2}[:.]\d{2})\s+(.+)$/), h = m ? H.indexOf(m[1].toLowerCase()) : -1;
    return m && (h >= 0 || /^semua$/i.test(m[1])) ? { h: h, mula: m[2].replace('.', ':'), tamat: m[3].replace('.', ':'), nama: m[4].trim() } : null;
  }).filter(Boolean);
}
/* Jadual penuh semua guru, sekali muat: baris = [guru, hari 1-5 (6 = Sabtu), waktu, subjek, [kelas], guru serentak] */
function getJadual(a) {
  auth_(a);
  if (!readTab_('Jadual').length) segerakJadual_(false);   /* pemasangan baharu */
  const map = {}, out = [], H = HARI.map(function (h) { return h.toLowerCase(); });
  readTab_('Jadual').forEach(function (r) {
    const g = String(r[0]).trim(), h = H.indexOf(String(r[1]).trim().toLowerCase());
    if (!g || h < 0) return;
    expandWaktu_(r[2]).forEach(function (w) {
      const k = g.toUpperCase() + '|' + h + '|' + w;
      if (!map[k]) { map[k] = [g, h, w, String(r[3]).trim(), [], String(r[6] || '').trim()]; out.push(map[k]); }
      String(r[4] || '').split('+').map(function (x) { return x.trim(); }).filter(String).forEach(function (c) { if (map[k][4].indexOf(c) < 0) map[k][4].push(c); });
    });
  });
  return { waktu: waktu_(), masa: masaHari_(), khas: waktuKhas_(), baris: out, teachers: teachers_() };
}
/* Relief + urusan penting bagi satu tarikh */
function getHari(a, d) {
  const u = auth_(a);
  d = normDate_(d) || today_();
  const relief = reliefSemua_().filter(function (r) { return r.tarikh === d && r.status === 'LULUS' && r.ganti; })
    .map(function (r) { return { waktu: r.waktu, kelas: r.kelas, subjek: r.subjek, asal: r.asal, ganti: r.ganti, catatan: r.catatan }; });
  const t = today_(), semua = urusanSemua_();
  return { tarikh: d, relief: relief, program: programSemua_().filter(function (p) { return p.tarikh === d; }), urusan: semua.filter(function (x) { return x.tarikh === d; }),
    saya: semua.filter(function (x) { return x.guru === u.name && x.tarikh >= t && x.status !== 'BATAL'; }) };
}
/* Satu panggilan selepas log masuk supaya semua tab terus terbuka tanpa menunggu */
function getSemua(a, d) {
  const u = auth_(a), o = { jadual: getJadual(a), hari: getHari(a, d), feed: getFeed(a), tempahan: getTempahan(a, d) };
  if (hakRelief_(u)) o.gpk = getRelief(a);
  return o;
}
function expandWaktu_(v) {
  v = String(v || '').trim(); const m = v.match(/^(\d+)\s*-\s*(\d+)$/);
  if (m) { const out = []; for (let i = +m[1]; i <= +m[2]; i++) out.push(i); return out; }
  return v.split(/[,&]/).map(function (x) { return Number(x.trim()); }).filter(function (x) { return x > 0; });
}

/* ---------- Urusan Penting & Relief ----------
 * Aliran: guru hantar notis -> sistem terus susun guru ganti dan masuk jadual guru (LULUS). Tiada kelulusan.
 *         Penyelaras RMT dan Admin boleh tukar guru ganti bila-bila masa.
 * Tab Relief, lajur Status: LULUS | BATAL. Baris tanpa status dikira LULUS. */
const UR_HEAD = ['ID', 'Tarikh', 'Guru', 'Waktu dari', 'Waktu hingga', 'Jenis', 'Catatan', 'Status', 'Dibuat', 'Dibatal', 'Diisi oleh', 'Catatan GPK', 'Diputuskan'];
const RL_HEAD = ['Tarikh', 'Waktu', 'Kelas', 'Subjek', 'Guru asal', 'Guru ganti', 'Catatan', 'Status', 'ID urusan', 'Dikemas kini'];
function tabLebar_(name, head) {
  const s = tab_(name, head);
  if (s.getMaxColumns() < head.length) s.insertColumnsAfter(s.getMaxColumns(), head.length - s.getMaxColumns());
  if (s.getRange(1, head.length).getDisplayValue() !== head[head.length - 1]) {
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    s.getRange(2, 1, Math.max(1, s.getMaxRows() - 1), head.length).setNumberFormat('@');
  }
  return s;
}
function urusanSemua_() {
  return readTab_('UrusanPenting').map(function (r, i) {
    return { id: r[0], tarikh: normDate_(r[1]), guru: r[2], dari: Number(r[3]), hingga: Number(r[4]), jenis: r[5], catatan: r[6], status: r[7] === 'AKTIF' ? 'MENUNGGU' : r[7], dibuat: r[8], dibatal: r[9], oleh: r[10] || '', nota: r[11] || '', putus: r[12] || '', _r: i + 2 };
  }).filter(function (u) { return u.id; });
}
function urusanList_(d) { return urusanSemua_().filter(function (u) { return u.tarikh === d; }); }
function getUrusan(a, d) { auth_(a); return urusanList_(normDate_(d) || today_()); }
function reliefSemua_() {
  const out = [];
  readTab_('Relief').forEach(function (r, i) {
    const d = normDate_(r[0]); if (!d) return;
    expandWaktu_(r[1]).forEach(function (w) {
      out.push({ _r: i + 2, tarikh: d, waktu: w, kelas: String(r[2]).trim(), subjek: String(r[3]).trim(), asal: String(r[4]).trim(), ganti: String(r[5]).trim(), catatan: String(r[6] || ''), status: String(r[7] || '').trim() || 'LULUS', uid: String(r[8] || '') });
    });
  });
  return out.filter(function (r) { return r.status !== 'BATAL'; });
}
/* tulis baris relief satu notis; waktu yang tiada dalam senarai dibatalkan */
function tulisRelief_(u, list, status) {
  const s = tabLebar_('Relief', RL_HEAD), ada = {}, now = now_(), tambah = [];
  dirty_('Relief');
  reliefSemua_().forEach(function (r) { if (r.uid === u.id) ada[r.waktu] = r; });
  list.forEach(function (x) {
    const row = [u.tarikh, String(x.waktu), x.kelas, x.subjek, u.guru, x.ganti || '', u.jenis, status, u.id, now];
    if (ada[x.waktu]) { s.getRange(ada[x.waktu]._r, 1, 1, 10).setValues([row]); delete ada[x.waktu]; } else tambah.push(row);
  });
  Object.keys(ada).forEach(function (w) { s.getRange(ada[w]._r, 8).setValue('BATAL'); });
  if (tambah.length) {
    const at = s.getLastRow() + 1;
    if (s.getMaxRows() < at + tambah.length) s.insertRowsAfter(s.getMaxRows(), tambah.length + 50);
    s.getRange(at, 1, tambah.length, 10).setNumberFormat('@').setValues(tambah);
  }
  dirty_('Relief');
}
function setUrusan_(u, status, nota) {
  tabLebar_('UrusanPenting', UR_HEAD).getRange(u._r, 8).setValue(status);
  const s = ss_().getSheetByName('UrusanPenting');
  if (status === 'BATAL') s.getRange(u._r, 10).setValue(now_()); else s.getRange(u._r, 12, 1, 2).setValues([[nota || '', now_()]]);
  dirty_('UrusanPenting');
}
function cariUrusan_(id) {
  dirty_('UrusanPenting'); dirty_('Relief');
  const u = urusanSemua_().filter(function (x) { return x.id === id; })[0];
  if (!u) throw new Error('Notis tidak dijumpai.');
  return u;
}
function simpanUrusan_(row) { tabLebar_('UrusanPenting', UR_HEAD).appendRow(row); dirty_('UrusanPenting'); }
function tukarBaris_(r, ganti, status) { const s = ss_().getSheetByName('Relief'); s.getRange(r._r, 6).setValue(ganti); s.getRange(r._r, 8).setValue(status); dirty_('Relief'); }
/* Tab Program: diumumkan oleh mana-mana GPK / Guru Besar. Kelas: SEMUA atau "5 Kamban, 6 Kamban" */
const PG_HEAD = ['ID', 'Tarikh', 'Waktu dari', 'Waktu hingga', 'Program', 'Kelas', 'Catatan', 'Oleh', 'Status', 'Dibuat'];
function programSemua_() {
  return readTab_('Program').filter(function (r) { return r[0] && r[8] !== 'BATAL'; }).map(function (r) {
    return { id: r[0], tarikh: normDate_(r[1]), dari: Number(r[2]), hingga: Number(r[3]), nama: r[4], kelas: r[5], catatan: r[6], oleh: r[7] };
  });
}
function simpanProgram_(row) { tab_('Program', PG_HEAD).appendRow(row); dirty_('Program'); }
function buangProgram_(id) { const s = tab_('Program', PG_HEAD), r = findRow_(s, 1, id); if (r > 0) s.getRange(r, 9).setValue('BATAL'); dirty_('Program'); }
function umumMakluman_(oleh, tajuk, teks) { tab_('Makluman', MK.post).appendRow([uid_(), now_(), oleh, tajuk, teks, '[]', 'AKTIF', '']); dirty_('Makluman'); }
function buangRelief_(list) { const s = tabLebar_('Relief', RL_HEAD); list.forEach(function (r) { s.getRange(r._r, 8).setValue('BATAL'); }); dirty_('Relief'); }
/*KONGSI-MULA: bahagian ini turut digunakan oleh versi mock*/
function hariKe_(d) { const p = d.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]).getDay(); }
/* semua slot mengajar pada tarikh d: [{guru, waktu, subjek, kelas, masa, rakan}] */
function slotHari_(d) {
  const h = HARI[hariKe_(d)].toLowerCase(), out = [];
  readTab_('Jadual').forEach(function (r) {
    if (String(r[1]).trim().toLowerCase() !== h) return;
    expandWaktu_(r[2]).forEach(function (w) { out.push({ guru: String(r[0]).trim(), waktu: w, subjek: r[3], kelas: r[4], masa: r[5] || '', rakan: String(r[6] || '').trim() }); });
  });
  return out;
}
const HAD_SEHARI = 2;   /* sistem cuba 1 relief sehari; 2 jika terpaksa; lebih hanya jika kelas itu langsung tiada guru lain */
const TIDAK_HADIR = { MENUNGGU: 1, DITERIMA: 1, LULUS: 1 };
/* Keadaan satu hari: siapa mengajar, siapa tiada, kiraan relief hari / minggu / bulan */
function keadaan_(d) {
  const k = { d: d, slot: slotHari_(d), relief: reliefSemua_(), tiada: urusanSemua_().filter(function (u) { return u.tarikh === d && TIDAK_HADIR[u.status]; }), staf: staff_(), program: programSemua_().filter(function (p) { return p.tarikh === d; }), adaJadual: {}, kelasHari: {}, hari: {}, minggu: {}, bulan: {} };
  readTab_('Jadual').forEach(function (r) { k.adaJadual[nk_(r[0])] = 1; });
  k.slot.forEach(function (x) { const g = nk_(x.guru); k.kelasHari[g] = (k.kelasHari[g] || 0) + 1; });
  const mg = mondayOf_(d), bl = d.slice(0, 7);
  k.relief.forEach(function (r) {
    if (!r.ganti) return; const g = nk_(r.ganti);
    if (r.tarikh === d) k.hari[g] = (k.hari[g] || 0) + 1;
    if (mondayOf_(r.tarikh) === mg) k.minggu[g] = (k.minggu[g] || 0) + 1;
    if (r.tarikh.slice(0, 7) === bl) k.bulan[g] = (k.bulan[g] || 0) + 1;
  });
  return k;
}
function tiada_(k, g, w) { return k.tiada.some(function (u) { return nk_(u.guru) === g && w >= u.dari && w <= u.hingga; }); }
/* Calon guru ganti pada waktu w:
 * - kosong ikut jadual. auto=false: hanya Penyelaras RMT boleh pilih sendiri (Guru Besar, guru tanpa jadual)
 * - gabung: sedang mengajar / sudah relief kelas lain. Tidak dipilih oleh sistem; Penyelaras RMT boleh gabungkan kelas. */
function calon_(k, w, uid) {
  return k.staf.filter(function (t) { return !tiada_(k, nk_(t.nm), w); }).map(function (t) {
    const g = nk_(t.nm), gb = nk_(t.jaw) === 'GURU BESAR', ada = [];
    k.slot.forEach(function (x) { if (x.waktu === w && nk_(x.guru) === g) ada.push(x.kelas); });
    k.relief.forEach(function (r) { if (r.tarikh === k.d && r.waktu === w && nk_(r.ganti) === g && r.uid !== uid) ada.push(r.kelas); });
    return { n: t.nm, gabung: ada.join(' + '), auto: !ada.length && !gb && !!k.adaJadual[g], hari: k.hari[g] || 0, minggu: k.minggu[g] || 0, bulan: k.bulan[g] || 0, kelas: k.kelasHari[g] || 0 };
  }).sort(function (a, b) { return (!!a.gabung - !!b.gabung) || (b.auto - a.auto) || (a.hari - b.hari) || (a.bulan - b.bulan) || (a.minggu - b.minggu) || (a.kelas - b.kelas) || a.n.localeCompare(b.n); });
}
/* Waktu yang perlu diganti untuk satu notis. Dua guru serentak: jika rakan ada, tidak perlu relief. */
function perluGanti_(k, u) {
  const g = nk_(u.guru);
  return k.slot.filter(function (x) { return nk_(x.guru) === g && x.waktu >= u.dari && x.waktu <= u.hingga; }).sort(function (a, b) { return a.waktu - b.waktu; })
    .map(function (x) { return { waktu: x.waktu, subjek: x.subjek, kelas: x.kelas, masa: x.masa, rakan: x.rakan, program: programKelas_(k.program, x.waktu, x.kelas), perlu: true }; })
    .map(function (x) { if (x.program || (x.rakan && !tiada_(k, nk_(x.rakan), x.waktu))) x.perlu = false; return x; });
}
/* Agihan adil: setiap waktu dapat seorang guru kosong dengan jumlah "kos" paling rendah untuk seluruh hari.
 * Kos: relief kedua pada hari sama (elak) > jumlah bulan ini > jumlah minggu ini > bilangan kelas hari itu. */
function agih_(k, waktu, uid) {
  const org = {}, slot = [];
  const C = waktu.map(function (w) { const o = {}; calon_(k, w, uid).forEach(function (c) { if (c.auto) { o[c.n] = c; org[c.n] = c; } }); return o; });
  Object.keys(org).sort().forEach(function (n) { for (let i = org[n].hari; i < HAD_SEHARI; i++) slot.push({ n: n, ke: i, tambah: i - org[n].hari }); });
  waktu.forEach(function () { slot.push({ n: '', ke: 0, tambah: 0 }); });   /* tiada guru kosong */
  const N = waktu.length, M = slot.length, INF = 1e12;
  if (!N) return [];
  const kos = function (i, j) {
    const x = slot[j]; if (!x.n) return 1e8; const c = C[i][x.n]; if (!c) return 1e10;
    return x.ke * 1e6 + (c.bulan + x.tambah) * 1e4 + (c.minggu + x.tambah) * 100 + c.kelas;
  };
  /* Kaedah Hungarian: pilihan terbaik untuk semua waktu serentak */
  const U = new Array(N + 1).fill(0), V = new Array(M + 1).fill(0), P = new Array(M + 1).fill(0), way = new Array(M + 1).fill(0);
  for (let i = 1; i <= N; i++) {
    P[0] = i; let j0 = 0; const mv = new Array(M + 1).fill(INF), used = new Array(M + 1).fill(false);
    do {
      used[j0] = true; const i0 = P[j0]; let dl = INF, j1 = 0;
      for (let j = 1; j <= M; j++) if (!used[j]) {
        const c = kos(i0 - 1, j - 1) - U[i0] - V[j];
        if (c < mv[j]) { mv[j] = c; way[j] = j0; }
        if (mv[j] < dl) { dl = mv[j]; j1 = j; }
      }
      for (let j = 0; j <= M; j++) if (used[j]) { U[P[j]] += dl; V[j] -= dl; } else mv[j] -= dl;
      j0 = j1;
    } while (P[j0] !== 0);
    do { const j1 = way[j0]; P[j0] = P[j1]; j0 = j1; } while (j0);
  }
  const out = waktu.map(function () { return ''; });
  for (let j = 1; j <= M; j++) if (P[j]) out[P[j] - 1] = slot[j - 1].n;
  /* masih tiada orang: lebih baik guru kosong ambil relief ketiga daripada kelas dibiarkan tanpa guru */
  out.forEach(function (n, i) {
    if (n) return;
    const kira = function (c) { return c.hari + out.filter(function (x) { return x === c.n; }).length; };
    const l = Object.keys(C[i]).map(function (k) { return C[i][k]; }).sort(function (a, b) { return kira(a) - kira(b) || a.bulan - b.bulan || a.minggu - b.minggu || a.n.localeCompare(b.n); });
    if (l.length) out[i] = l[0].n;
  });
  return out;
}
/* Susun guru ganti untuk notis ini, dan susun semula relief lain hari itu yang bergantung pada guru ini. Pulang teks untuk group. */
function susunRelief_(u) {
  const g = nk_(u.guru), bergantung = {}, teks = [];
  reliefSemua_().forEach(function (r) { if (r.tarikh === u.tarikh && r.uid && r.uid !== u.id && nk_(r.ganti) === g && r.waktu >= u.dari && r.waktu <= u.hingga) (bergantung[r.uid] = bergantung[r.uid] || []).push(r); });
  let k = keadaan_(u.tarikh);
  const p = perluGanti_(k, u).filter(function (x) { return x.perlu; });
  /* kiraan sendiri (draf lama notis ini) tidak dikira */
  k.relief.filter(function (r) { return r.uid === u.id && r.ganti; }).forEach(function (r) { const n = nk_(r.ganti); ['hari', 'minggu', 'bulan'].forEach(function (f) { k[f][n] = Math.max(0, (k[f][n] || 0) - 1); }); });
  const pilih = agih_(k, p.map(function (x) { return x.waktu; }), u.id);
  tulisRelief_(u, p.map(function (x, i) { return { waktu: x.waktu, kelas: x.kelas, subjek: x.subjek, ganti: pilih[i] }; }), 'LULUS');
  setUrusan_(u, 'LULUS', '');
  teks.push(teksRelief_(u, p.map(function (x, i) { return { waktu: x.waktu, masa: x.masa, kelas: x.kelas, subjek: x.subjek, ganti: pilih[i] }; })));
  Object.keys(bergantung).forEach(function (id) {
    const o = urusanSemua_().filter(function (x) { return x.id === id; })[0]; if (!o) return;
    k = keadaan_(u.tarikh);
    const w = bergantung[id].map(function (r) { return r.waktu; }), baru = agih_(k, w, id);
    bergantung[id].forEach(function (r, i) { tukarBaris_(r, baru[i], 'LULUS'); });
    setUrusan_(o, 'LULUS', 'Disusun semula kerana ' + u.guru + ' juga tiada.');
    teks.push('Perubahan: ' + teksRelief_(o, bergantung[id].map(function (r, i) { return { waktu: r.waktu, kelas: r.kelas, subjek: r.subjek, ganti: baru[i] }; })));
  });
  const isi = isiKosong_(u.tarikh); if (isi) teks.push(isi);
  return teks.join('\n\n');
}
/* kelas yang tadi tiada guru ganti: cuba lagi, mungkin kini ada guru yang kosong */
function isiKosong_(d) {
  const ada = {}, teks = [];
  reliefSemua_().forEach(function (r) { if (r.tarikh === d && r.uid && !r.ganti) (ada[r.uid] = ada[r.uid] || []).push(r); });
  Object.keys(ada).forEach(function (id) {
    const o = urusanSemua_().filter(function (x) { return x.id === id && x.status === 'LULUS'; })[0]; if (!o) return;
    const baru = agih_(keadaan_(d), ada[id].map(function (r) { return r.waktu; }), id), l = [];
    ada[id].forEach(function (r, i) { if (baru[i]) { tukarBaris_(r, baru[i], 'LULUS'); l.push({ waktu: r.waktu, kelas: r.kelas, subjek: r.subjek, ganti: baru[i] }); } });
    if (l.length) teks.push('Perubahan: ' + teksRelief_(o, l));
  });
  return teks.join('\n\n');
}
function teksRelief_(u, list) {
  return 'Relief ' + u.tarikh.split('-').reverse().join('/') + ' (' + HARI[hariKe_(u.tarikh)] + ')\n' + u.guru + ' tiada di kelas.\n\n' + (list.length ?
    list.map(function (x) { return 'Waktu ' + x.waktu + (x.masa ? ' (' + x.masa + ')' : '') + ': ' + x.kelas + ', ' + x.subjek + ' - ' + (x.ganti || 'belum ada guru ganti') + (x.gabung ? ' (gabung dengan ' + x.gabung + ')' : ''); }).join('\n') : 'Tiada kelas yang perlu diganti.');
}
function umumRelief_(teks) { try { tg_(setting_('TG_CHAT_GROUP'), '🔔 ' + teks); } catch (e) {} }
/* Notis lama yang masih menunggu kelulusan (sebelum versi ini): susun terus */
function prosesTertunggak_() {
  const t = today_(), l = urusanSemua_().filter(function (u) { return u.tarikh >= t && (u.status === 'MENUNGGU' || u.status === 'DITERIMA'); });
  if (l.length) withLock_(function () { l.forEach(function (x) { const u = cariUrusan_(x.id); if (u.status === 'MENUNGGU' || u.status === 'DITERIMA') susunRelief_(u); }); });
}
function hakRelief_(u) { return !!u.admin || u.role === 'rmt'; }
function bolehRelief_(a) { const u = auth_(a); if (!hakRelief_(u)) throw new Error('Hanya Penyelaras RMT atau Admin boleh tukar relief.'); return u; }
/* Data untuk skrin Urusan Relief */
function getRelief(a) {
  bolehRelief_(a); prosesTertunggak_();
  const t = today_(), K = {}, kk = function (d) { return K[d] = K[d] || keadaan_(d); }, rel = reliefSemua_();
  const list = urusanSemua_().filter(function (u) { return u.tarikh >= t && u.status === 'LULUS'; }).sort(function (x, y) { return x.tarikh.localeCompare(y.tarikh) || x.dibuat.localeCompare(y.dibuat); }).map(function (u) {
    const k = kk(u.tarikh);
    const slot = perluGanti_(k, u).map(function (x) {
      const r = rel.filter(function (q) { return q.uid === u.id && q.waktu === x.waktu; })[0];
      x.ganti = r ? r.ganti : ''; if (r && !x.program) x.perlu = true;
      /* dua guru serentak, kedua-duanya tiada: satu relief sudah cukup */
      if (!r && x.perlu && x.rakan) { const q = rel.filter(function (q) { return q.tarikh === u.tarikh && q.waktu === x.waktu && q.kelas === x.kelas && q.uid !== u.id && q.ganti; })[0]; if (q) { x.perlu = false; x.dgn = q.ganti; } }
      if (x.perlu) x.calon = calon_(k, x.waktu, u.id);
      return x;
    });
    return { id: u.id, tarikh: u.tarikh, guru: u.guru, dari: u.dari, hingga: u.hingga, jenis: u.jenis, catatan: u.catatan, status: u.status, dibuat: u.dibuat, oleh: u.oleh, nota: u.nota, putus: u.putus, slot: slot };
  });
  const k0 = kk(t), mg = {}, bl = {}, m0 = mondayOf_(t);
  rel.forEach(function (r) { if (r.status !== 'LULUS' || !r.ganti) return; const g = nk_(r.ganti); if (mondayOf_(r.tarikh) === m0) mg[g] = (mg[g] || 0) + 1; if (r.tarikh.slice(0, 7) === t.slice(0, 7)) bl[g] = (bl[g] || 0) + 1; });
  return { list: list, kira: k0.staf.map(function (s) { const g = nk_(s.nm); return { n: s.nm, minggu: mg[g] || 0, bulan: bl[g] || 0, auto: nk_(s.jaw) !== 'GURU BESAR' && !!k0.adaJadual[g] }; }) };
}
/* Tukar guru ganti. pilih = { waktu: nama guru ganti atau '' } */
function tukarRelief(a, id, pilih) {
  bolehRelief_(a); pilih = pilih || {};
  let teks = '';
  withLock_(function () {
    const u = cariUrusan_(id); if (u.status !== 'LULUS') throw new Error('Notis ini sudah dibatalkan. Muat semula.');
    const k = keadaan_(u.tarikh), ada = {};
    k.relief.forEach(function (r) { if (r.uid === u.id) ada[r.waktu] = 1; });
    const list = perluGanti_(k, u).filter(function (x) { return !x.program && (x.perlu || ada[x.waktu]); }).map(function (x) {
      const n = String(pilih[x.waktu] == null ? '' : pilih[x.waktu]).trim();
      const calon = calon_(k, x.waktu, u.id);
      if (n && !calon.some(function (c) { return c.n === n; })) throw new Error(n + ' tiada pada waktu ' + x.waktu + '. Muat semula dan pilih guru lain.');
      const c = calon.filter(function (y) { return y.n === n; })[0];
      return { waktu: x.waktu, kelas: x.kelas, subjek: x.subjek, ganti: n, masa: x.masa, gabung: c ? c.gabung : '' };
    });
    tulisRelief_(u, list, 'LULUS'); setUrusan_(u, 'LULUS', '');
    teks = 'Perubahan: ' + teksRelief_(u, list);
  });
  umumRelief_(teks);
  return getRelief(a);
}

/* Guru isi notis sendiri; Penyelaras RMT / Admin boleh isi untuk guru lain. GPK HEM, Penyelaras RMT dan Admin tiada had masa. Relief terus disusun. */
function addUrusan(a, x) {
  const u = auth_(a); x = x || {};
  const bos = hakRelief_(u);
  const d = normDate_(x.tarikh), t = today_(), hm = Utilities.formatDate(new Date(), TZ, 'HH:mm');
  if (!d) throw new Error('Tarikh tidak sah.');
  if (d < t) throw new Error('Tarikh sudah lepas.');
  if (!dayInfo_(d).sekolah) throw new Error('Bukan hari persekolahan.');
  const cut = (function (v) { const m = String(v || '').match(/(\d{1,2}):(\d{2})/); return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '07:00'; })(setting_('MASA_URUSAN'));
  if (!bos && u.role !== 'hem' && d === t && hm >= cut) throw new Error('Selepas ' + cut + ' pagi, urusan baharu untuk hari ini tidak boleh ditambah. Sila hubungi Penyelaras RMT.');
  const st = bos && x.guru ? findStaff_(x.guru) : null;
  if (bos && x.guru && !st) throw new Error('Guru tidak dijumpai.');
  const guru = st ? st.nm : u.name;
  if (guru === 'Admin') throw new Error('Pilih guru.');
  const dari = Number(x.dari) || 1, hingga = Math.max(dari, Number(x.hingga) || dari);
  const jenis = String(x.jenis || 'Lain-lain').slice(0, 40), cat = String(x.catatan || '').slice(0, 300), id = uid_();
  let teks = '';
  withLock_(function () {
    dirty_('UrusanPenting'); dirty_('Relief');
    if (urusanList_(d).some(function (o) { return o.guru === guru && TIDAK_HADIR[o.status] && dari <= o.hingga && hingga >= o.dari; })) throw new Error('Sudah ada notis untuk ' + guru + ' pada waktu itu.');
    simpanUrusan_([id, d, guru, String(dari), String(hingga), jenis, cat, 'LULUS', now_(), '', u.name, '', now_()]);
    teks = susunRelief_(cariUrusan_(id));
  });
  umumRelief_(teks);
  try { hantar_('GPK1', 'Notis tidak hadir: ' + guru + ' (' + d.split('-').reverse().join('/') + ')', guru + ' tiada di kelas, waktu ' + dari + (hingga > dari ? '-' + hingga : '') + '.\nJenis: ' + jenis + (cat ? '\nCatatan: ' + cat : '') + '\n\nUntuk makluman sahaja. ' + teks); } catch (e) {}
  return x_(a, d, bos);
}
/* Batal oleh guru sendiri (atau Penyelaras RMT / Admin): relief yang sudah disusun turut dibatalkan */
function cancelUrusan(a, id) {
  const u = auth_(a), bos = hakRelief_(u);
  let o, isi = '';
  withLock_(function () {
    o = cariUrusan_(id);
    if (o.guru !== u.name && !bos) throw new Error('Hanya guru berkenaan, Penyelaras RMT atau Admin boleh batal.');
    tulisRelief_(o, [], 'BATAL'); setUrusan_(o, 'BATAL', '');
    isi = isiKosong_(o.tarikh);
  });
  if (o.status !== 'DITOLAK') umumRelief_('Relief DIBATALKAN: ' + o.tarikh.split('-').reverse().join('/') + '\n' + o.guru + ' kini ada di sekolah untuk waktu ' + o.dari + (o.hingga !== o.dari ? '-' + o.hingga : '') + '.' + (isi ? '\n\n' + isi : ''));
  return x_(a, o.tarikh, bos);
}
/* ---------- Program ---------- */
/* nama program jika SEMUA kelas dalam slot itu terlibat */
function programKelas_(list, w, kelas) {
  const k = String(kelas || '').split('+').map(function (x) { return x.trim(); }).filter(String);
  const p = list.filter(function (p) { const s = p.kelas.split(',').map(function (x) { return x.trim(); }); return w >= p.dari && w <= p.hingga && (p.kelas === 'SEMUA' || (k.length && k.every(function (x) { return s.indexOf(x) >= 0; }))); })[0];
  return p ? p.nama : '';
}
function bolehProgram_(a) {
  const u = auth_(a), t = u.admin ? null : findStaff_(u.name);
  if (!u.admin && u.role !== 'gpk' && u.role !== 'hem' && !(t && /^(GPK|GURU BESAR)\b/.test(nk_(t.jaw)))) throw new Error('Hanya GPK, Guru Besar atau Admin boleh umum program.');
  return u;
}
function getProgram(a) {
  bolehProgram_(a); const t = today_();
  return { list: programSemua_().filter(function (p) { return p.tarikh >= t; }).sort(function (x, y) { return x.tarikh.localeCompare(y.tarikh) || x.dari - y.dari; }) };
}
function addProgram(a, x) {
  const u = bolehProgram_(a); x = x || {};
  const d = normDate_(x.tarikh), nama = String(x.nama || '').trim().slice(0, 60), cat = String(x.catatan || '').trim().slice(0, 300);
  if (!nama) throw new Error('Tulis nama program.');
  if (!d || d < today_()) throw new Error('Tarikh sudah lepas.');
  if (!dayInfo_(d).sekolah) throw new Error('Bukan hari persekolahan.');
  const dari = Number(x.dari) || 1, hingga = Math.max(dari, Number(x.hingga) || dari), pilih = (x.kelas || []).map(String).filter(String), kelas = pilih.length ? pilih.join(', ') : 'SEMUA';
  const id = uid_();
  withLock_(function () {
    dirty_('Program'); dirty_('Relief');
    simpanProgram_([id, d, String(dari), String(hingga), nama, kelas, cat, u.name, 'AKTIF', now_()]);
    /* kelas yang terlibat tidak perlu relief lagi */
    const pg = programSemua_().filter(function (p) { return p.id === id; });
    const buang = reliefSemua_().filter(function (r) { return r.tarikh === d && r.uid && programKelas_(pg, r.waktu, r.kelas); });
    if (buang.length) buangRelief_(buang);
    if (x.umum) umumMakluman_(u.name, 'Program: ' + nama, teksProgram_(pg[0]));
  });
  try { tg_(setting_('TG_CHAT_GROUP'), '📣 Program: ' + nama + '\n' + teksProgram_({ tarikh: d, dari: dari, hingga: hingga, kelas: kelas, catatan: cat })); } catch (e) {}
  return getProgram(a);
}
function teksProgram_(p) {
  const m = slotHari_(p.tarikh), a = m.filter(function (x) { return x.waktu === p.dari && x.masa; })[0], b = m.filter(function (x) { return x.waktu === p.hingga && x.masa; })[0];
  return p.tarikh.split('-').reverse().join('/') + ' (' + HARI[hariKe_(p.tarikh)] + ')\nWaktu ' + p.dari + (p.hingga > p.dari ? '-' + p.hingga : '') + (a && b ? ' (' + a.masa.split('–')[0] + '–' + b.masa.split('–')[1] + ')' : '') + '\nKelas: ' + (p.kelas === 'SEMUA' ? 'Semua kelas' : p.kelas) + (p.catatan ? '\n' + p.catatan : '');
}
function cancelProgram(a, id) {
  bolehProgram_(a);
  withLock_(function () {
    dirty_('Program'); dirty_('Relief'); dirty_('UrusanPenting');
    const p = programSemua_().filter(function (x) { return x.id === id; })[0];
    if (!p) throw new Error('Program tidak dijumpai.');
    buangProgram_(id);
    /* kelas berjalan semula: notis guru yang tiada pada waktu itu perlu relief semula */
    urusanSemua_().filter(function (u) { return u.tarikh === p.tarikh && u.status === 'LULUS' && u.dari <= p.hingga && u.hingga >= p.dari; }).forEach(function (u) {
      const perlu = perluGanti_(keadaan_(u.tarikh), u).some(function (x) { return x.perlu && x.waktu >= p.dari && x.waktu <= p.hingga && programKelas_([p], x.waktu, x.kelas); });
      if (perlu) umumRelief_(susunRelief_(u));
    });
  });
  return getProgram(a);
}
/*KONGSI-TAMAT*/
function x_(a, d, bos) { const h = getHari(a, d); if (bos) h.gpk = getRelief(a); return h; }

/* ---------- Tempahan bilik khas (ikut waktu) ----------
 * Tab Tempahan: ID | Tarikh | Bilik | Waktu | Guru | Kelas | Tujuan | Status | Dibuat
 * Senarai bilik: Tetapan BILIK_KHAS (dipisah koma), lalai: Makmal Komputer, Bilik Seminar, Perpustakaan
 */
const TP_HEAD = ['ID', 'Tarikh', 'Bilik', 'Waktu', 'Guru', 'Kelas', 'Tujuan', 'Status', 'Dibuat'];
function bilik_() { const v = setting_('BILIK_KHAS'); return v ? v.split(',').map(function (x) { return x.trim(); }).filter(String) : ['Makmal Komputer', 'Bilik Seminar', 'Perpustakaan']; }
function tempahanList_(d) {
  return readTab_('Tempahan').filter(function (r) { return normDate_(r[1]) === d && r[7] !== 'BATAL'; })
    .map(function (r) { return { id: r[0], bilik: r[2], waktu: Number(r[3]), guru: r[4], kelas: r[5], tujuan: r[6] }; });
}
function getTempahan(a, d) { auth_(a); d = normDate_(d) || today_(); return { tarikh: d, bilik: bilik_(), waktu: waktuHari_(d), list: tempahanList_(d), info: dayInfo_(d) }; }
function bookRoom(a, x) {
  const u = auth_(a); x = x || {};
  const d = normDate_(x.tarikh);
  if (!d || d < today_()) throw new Error('Tarikh sudah lepas.');
  if (!dayInfo_(d).sekolah) throw new Error('Bukan hari persekolahan.');
  if (bilik_().indexOf(x.bilik) < 0) throw new Error('Bilik tidak sah.');
  const dari = Number(x.dari), hingga = Math.max(dari, Number(x.hingga) || dari);
  if (!dari) throw new Error('Pilih waktu.');
  withLock_(function () {
    const busy = tempahanList_(d).filter(function (b) { return b.bilik === x.bilik && b.waktu >= dari && b.waktu <= hingga; });
    if (busy.length) throw new Error(x.bilik + ' sudah ditempah pada waktu ' + busy.map(function (b) { return b.waktu; }).join(', ') + ' oleh ' + busy[0].guru + '.');
    const s = tab_('Tempahan', TP_HEAD);
    for (let w = dari; w <= hingga; w++) s.appendRow([uid_(), d, x.bilik, String(w), u.name, String(x.kelas || '').slice(0, 40), String(x.tujuan || '').slice(0, 200), 'AKTIF', now_()]);
  });
  return getTempahan(a, d);
}
function cancelBooking(a, id) {
  const u = auth_(a), s = tab_('Tempahan', TP_HEAD), r = findRow_(s, 1, id);
  if (r < 0) throw new Error('Tempahan tidak dijumpai.');
  const row = s.getRange(r, 1, 1, 9).getDisplayValues()[0];
  if (row[4] !== u.name && !u.admin) throw new Error('Hanya guru yang menempah atau Admin boleh batal.');
  s.getRange(r, 8).setValue('BATAL'); dirty_('Tempahan');
  return getTempahan(a, normDate_(row[1]));
}
