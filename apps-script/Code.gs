/**
 * SURYA 2026 — API Jadual Liputan (Pasukan Coverage, Media Sosial JKR Sarawak)
 * Google Apps Script web app. Data disimpan dalam Google Sheet "SURYA 2026 – Data Website Liputan".
 *
 * Langkah sekali sahaja:
 *   1. Jalankan fungsi setup() (pilih "setup" di bar atas, tekan Run, benarkan akses).
 *   2. Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone".
 * Tukar PIN admin: Project Settings > Script Properties > ADMIN_PIN.
 */

const TZ = 'Asia/Kuching';
const TRACKER_ID = '1LF_vh6iH4Neonb03dem6qecFUjv_iTDd'; /* MASTER TRACKER_ACCOMODATION FOR SURYA 2026.xlsx (Google Drive) */
const CAL_ID = '1oCk8kpTn8oA915lK4tl7YkPQ1TXjOWmD-f6Y7wsK0cw'; /* SURYA_2026_Master_Game_Calendar V4 (latest) (Google Sheet) */
const CAL_GID = 875702125; /* tab "Summarised Week" */
const SLOT_RE = /^[\w-]{1,80}$/;
const ID_RE = /^[\w-]{1,40}$/;
const HEADERS = {
  Petugas: ['id', 'nama', 'telefon', 'peranan', 'urutan', 'foto', 'avail', 'unit', 'kamera', 'status'],
  Tugasan: ['slot_id', 'slot', 'petugas_id', 'petugas_nama'],
  Publisiti: ['id', 'sukan', 'tajuk', 'tarikh', 'masa', 'lokasi_fail', 'pautan_facebook', 'remark', 'oleh', 'dikemas_kini'],
  Status: ['slot_id', 'slot', 'drive', 'drive_oleh', 'drive_masa', 'publisiti', 'publisiti_oleh', 'publisiti_masa', 'nota', 'nota_oleh', 'nota_masa', 'tiada_publisiti', 'tiada_publisiti_oleh', 'tiada_publisiti_masa', 'priority', 'priority_oleh', 'priority_masa', 'ubah', 'ubah_oleh', 'ubah_masa', 'ubah_sebab', 'ubah_nota', 'tiada_liputan', 'tiada_liputan_oleh', 'tiada_liputan_masa', 'bukan_priority', 'bukan_priority_oleh', 'bukan_priority_masa']
};
/* ubah tarikh/masa oleh admin di website Coverage — jadual: d=2;t0=08:00;t1=09:30 · ketibaan: date=2026-11-30;t=09:40 */
const UBAH_J = /^d=([1-5]);t0=([01]\d|2[0-3]):([0-5]\d);t1=([01]\d|2[0-3]):([0-5]\d)$/;
const UBAH_A = /^date=2026-1[12]-(0[1-9]|[12]\d|3[01]);t=([01]\d|2[0-3]):[0-5]\d$/;
const UBAH_R = ['', 'delay', 'awal', 'tukar', 'lain']; /* sebab; ubah = 'keep' → masa ikut sumber, hanya sebab/catatan (cth. delay belum disahkan) */

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_PIN')) props.setProperty('ADMIN_PIN', '(ditetapkan dalam Script Properties)');
  const ss = ss_();
  Logger.log('Google Sheet data: ' + ss.getUrl());
}

/* ---------------- sheet helpers ---------------- */
function ss_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* recreate below */ }
  }
  const ss = SpreadsheetApp.create('SURYA 2026 – Data Website Liputan');
  Object.keys(HEADERS).forEach(function (name) {
    const sh = ss.insertSheet(name);
    sh.getRange('A:Z').setNumberFormat('@');
    sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  ss.getSheets().forEach(function (sh) { if (!HEADERS[sh.getName()]) ss.deleteSheet(sh); });
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}
function sheet_(name) { return ss_().getSheetByName(name); }
function rows_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const h = HEADERS[name];
  return sh.getRange(2, 1, last - 1, h.length).getValues()
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) { const o = {}; h.forEach(function (k, i) { o[k] = String(r[i]); }); return o; });
}
function findRow_(name, key) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === key) return i + 2;
  return -1;
}
function upsert_(name, key, obj) {
  const sh = sheet_(name), h = HEADERS[name];
  let row = findRow_(name, key);
  let cur = {};
  if (row > 0) {
    const v = sh.getRange(row, 1, 1, h.length).getValues()[0];
    h.forEach(function (k, i) { cur[k] = String(v[i]); });
  } else {
    row = Math.max(sh.getLastRow(), 1) + 1;
  }
  Object.keys(obj).forEach(function (k) { cur[k] = obj[k]; });
  cur[h[0]] = key;
  sh.getRange(row, 1, 1, h.length).setNumberFormat('@').setValues([h.map(function (k) { return cur[k] == null ? '' : String(cur[k]); })]);
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'd/M/yyyy HH:mm'); }
function bump_(key) { PropertiesService.getScriptProperties().setProperty(key, String(Date.now())); }
function rev_(key) { return PropertiesService.getScriptProperties().getProperty(key) || '0'; }
function str_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').slice(0, max); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------------- read ---------------- */
function petugasData_() {
  return rows_('Petugas').map(function (r) {
    return { id: r.id, nama: r.nama, telefon: r.telefon, peranan: r.peranan, urutan: Number(r.urutan) || 0, foto: /^data:image\/(jpeg|png|webp);base64,/.test(r.foto) ? r.foto : '', avail: r.avail || '', unit: r.unit || '', kamera: r.kamera || '', status: r.status === 'tak' ? 'tak' : '' };
  });
}
function slotData_() {
  const tug = {}, st = {};
  rows_('Tugasan').forEach(function (r) { tug[r.slot_id] = r.petugas_id ? r.petugas_id.split(',').filter(String) : []; });
  rows_('Status').forEach(function (r) {
    st[r.slot_id] = {
      drive: r.drive ? { by: r.drive_oleh, at: r.drive_masa } : null,
      publisiti: r.publisiti ? { by: r.publisiti_oleh, at: r.publisiti_masa } : null,
      nota: r.nota ? { t: r.nota, by: r.nota_oleh, at: r.nota_masa } : null,
      tiada_publisiti: r.tiada_publisiti ? { by: r.tiada_publisiti_oleh, at: r.tiada_publisiti_masa } : null,
      priority: r.priority ? { by: r.priority_oleh, at: r.priority_masa } : null,
      tiada_liputan: r.tiada_liputan ? { by: r.tiada_liputan_oleh, at: r.tiada_liputan_masa } : null, /* slot jadual: Tiada liputan */
      bukan_priority: r.bukan_priority ? { by: r.bukan_priority_oleh, at: r.bukan_priority_masa } : null, /* admin untick PRIORITY automatik (JKR Sarawak) */
      ubah: r.ubah ? { v: r.ubah, by: r.ubah_oleh, at: r.ubah_masa, r: r.ubah_sebab || '', n: r.ubah_nota || '' } : null
    };
  });
  return { tugasan: tug, status: st };
}
function readAll_(haveRev, havePrev, haveArev, haveJrev, haveFrev, havePbrev) {
  const rev = rev_('REV'), prev = rev_('PREV'), arev = rev_('AREV'), jrev = rev_('JREV'), frev = rev_('FREV'), pbrev = rev_('PBREV');
  const res = { ok: true, rev: rev, prev: prev, arev: arev, jrev: jrev, frev: frev, pbrev: pbrev };
  if (havePbrev != null && havePbrev !== pbrev) { try { res.pub = { list: pubData_() }; } catch (e) { /* jangan ganggu data lain */ } } /* laporan publisiti — klien lama (tanpa pbrev) tidak dihantar */
  if (haveFrev != null && haveFrev !== frev && frev !== '0') res.fix = fixData_();
  if (haveArev !== arev && arev !== '0') res.arr = arrData_();
  if (haveJrev !== null && haveJrev !== jrev && jrev !== '0') res.jad = jadData_(); /* klien lama (tanpa jrev) tidak dihantar jadual */
  const cache = CacheService.getScriptCache();
  if (haveRev !== rev) {
    let d = cache.get('d' + rev);
    if (d) d = JSON.parse(d); else { d = slotData_(); try { cache.put('d' + rev, JSON.stringify(d), 600); } catch (e) {} }
    res.tugasan = d.tugasan; res.status = d.status;
  }
  if (havePrev !== prev) res.petugas = petugasData_();
  return res;
}

/* ---------------- write ---------------- */
function checkPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pinfail') || 0);
  if (fails >= 10) throw new Error('locked');
  const ok = String(pin || '') !== '' && String(pin) === PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!ok) cache.put('pinfail', String(fails + 1), 600);
  return ok;
}
function requirePin_(pin) { if (!checkPin_(pin)) throw new Error('pin'); }
/* tukar PIN admin dari website — perlu PIN lama; PIN baharu 4–12 digit */
function setPin_(b) {
  const np = String(b.np || '');
  if (!/^\d{4,12}$/.test(np)) throw new Error('bad');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('ADMIN_PIN', np);
  props.setProperty('ADMIN_PIN_DIUBAH', str_(b.by, 60) + ' · ' + now_());
  CacheService.getScriptCache().remove('pinfail');
  return { ok: true };
}

function tick_(b) {
  if (!SLOT_RE.test(b.slot) || ['drive', 'publisiti', 'tiada_publisiti', 'priority', 'tiada_liputan', 'bukan_priority'].indexOf(b.key) < 0) throw new Error('bad');
  ensureHeader_('Status');
  const o = { slot: str_(b.label, 200) };
  o[b.key] = b.on ? '✓' : '';
  o[b.key + '_oleh'] = b.on ? str_(b.by, 60) : '';
  o[b.key + '_masa'] = b.on ? now_() : '';
  upsert_('Status', b.slot, o);
  bump_('REV');
  return { ok: true };
}
function nota_(b) {
  if (!SLOT_RE.test(b.slot)) throw new Error('bad');
  const t = str_(b.t, 2000);
  upsert_('Status', b.slot, { slot: str_(b.label, 200), nota: t, nota_oleh: t ? str_(b.by, 60) : '', nota_masa: t ? now_() : '' });
  bump_('REV');
  return { ok: true };
}
function ubah_(b) {
  if (!SLOT_RE.test(b.slot)) throw new Error('bad');
  const v = String(b.v || ''), isArr = /^arr-/.test(b.slot);
  const why = UBAH_R.indexOf(String(b.r || '')) >= 0 ? String(b.r || '') : '', note = str_(b.n, 200).trim();
  if (v === 'keep') { if (!why && !note) throw new Error('bad'); }
  else if (v) {
    const m = (isArr ? UBAH_A : UBAH_J).exec(v);
    if (!m || (!isArr && Number(m[4]) * 60 + Number(m[5]) <= Number(m[2]) * 60 + Number(m[3]))) throw new Error('bad');
  }
  ensureHeader_('Status');
  upsert_('Status', b.slot, { slot: str_(b.label, 200), ubah: v, ubah_oleh: v ? str_(b.by, 60) : '', ubah_masa: v ? now_() : '', ubah_sebab: v ? why : '', ubah_nota: v ? note : '' });
  bump_('REV');
  return { ok: true };
}
/* ---------------- laporan publisiti (tab Publisiti) ---------------- */
const PUB_ID = /^pb-[\w-]{1,40}$/;
function pubSheet_(create) {
  const ss = ss_();
  let sh = ss.getSheetByName('Publisiti');
  if (!sh && create) {
    const h = HEADERS.Publisiti;
    sh = ss.insertSheet('Publisiti');
    sh.getRange('A:J').setNumberFormat('@');
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function pubData_() {
  if (!pubSheet_(false)) return [];
  return rows_('Publisiti').map(function (r) {
    return { id: r.id, s: r.sukan, tajuk: r.tajuk, tarikh: r.tarikh, masa: r.masa, fail: r.lokasi_fail, fb: r.pautan_facebook, remark: r.remark, by: r.oleh, at: r.dikemas_kini };
  });
}
function savePub_(b) {
  const tajuk = str_(b.tajuk, 200).trim(), fb = str_(b.fb, 500).trim();
  if (!PUB_ID.test(String(b.id || '')) || !/^[a-z-]{2,30}$/.test(String(b.s || '')) || !tajuk) throw new Error('bad');
  if (!/^2026-1[12]-(0[1-9]|[12]\d|3[01])$/.test(String(b.tarikh || '')) || !/^([01]\d|2[0-3]):[0-5]\d$/.test(String(b.masa || ''))) throw new Error('bad');
  if (fb && !/^https?:\/\/\S+$/i.test(fb)) throw new Error('bad');
  pubSheet_(true);
  upsert_('Publisiti', String(b.id), { sukan: String(b.s), tajuk: tajuk, tarikh: String(b.tarikh), masa: String(b.masa), lokasi_fail: str_(b.fail, 500).trim(), pautan_facebook: fb, remark: str_(b.remark, 1000).trim(), oleh: str_(b.by, 60), dikemas_kini: now_() });
  bump_('PBREV');
  return { ok: true };
}
function delPub_(b) {
  if (!PUB_ID.test(String(b.id || '')) || !pubSheet_(false)) throw new Error('bad');
  const row = findRow_('Publisiti', String(b.id));
  if (row > 0) sheet_('Publisiti').deleteRow(row);
  bump_('PBREV');
  return { ok: true };
}
/* ---------------- Tanya AI (Google Gemini) — admin sahaja ----------------
 * Kunci API: Google AI Studio > Get API key. Simpan dalam Project Settings > Script Properties
 * sebagai GEMINI_API_KEY. Pilihan: GEMINI_MODEL untuk tukar model. */
const AI_MODELS = ['gemini-3.8-flash', 'gemini-3.7-flash', 'gemini-2.5-flash'];
const AI_SYS = 'Anda pembantu AI untuk Pasukan Coverage (Media Sosial, Unit Komunikasi Korporat JKR Sarawak) bagi SURYA 2026 — Sukan JKR Se-Malaysia di Sarawak, 3–5 Disember 2026. '
  + 'Jawab dalam Bahasa Melayu yang ringkas, jelas dan mesra. Untuk soalan tentang jadual, perlawanan, ketibaan pasukan, petugas, status liputan dan laporan publisiti, guna HANYA DATA WEBSITE di bawah. '
  + 'Jika maklumat tiada dalam data, katakan ia tidak dinyatakan dalam website — jangan reka nama, masa atau keputusan. Masa ialah waktu Kuching, format 24 jam. '
  + 'Bila menyenaraikan beberapa perkara, guna senarai pendek (satu baris setiap item, mula dengan "• "). Boleh guna *tebal* gaya WhatsApp. '
  + 'Anda juga boleh membantu menulis kapsyen, hebahan atau mesej ringkas jika diminta, berdasarkan data yang ada.';
function tanya_(b) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('nokey');
  const q = str_(b.q, 1000).trim();
  if (!q) throw new Error('bad');
  const cache = CacheService.getScriptCache(), slot = 'ai' + Math.floor(Date.now() / 60000), used = Number(cache.get(slot) || 0);
  if (used >= 15) throw new Error('airate');
  cache.put(slot, String(used + 1), 120);
  const contents = [];
  (Array.isArray(b.h) ? b.h.slice(-8) : []).forEach(function (m) {
    const t = str_(m && m.t, 4000).trim();
    if (t) contents.push({ role: m.r === 'a' ? 'model' : 'user', parts: [{ text: t }] });
  });
  while (contents.length && contents[0].role !== 'user') contents.shift();
  contents.push({ role: 'user', parts: [{ text: q }] });
  const body = JSON.stringify({
    systemInstruction: { parts: [{ text: AI_SYS + '\n\n=== DATA WEBSITE (dikemas kini semasa soalan dihantar) ===\n' + str_(b.ctx, 150000) }] },
    contents: contents,
    generationConfig: { temperature: 0.3 }
  });
  const custom = String(props.getProperty('GEMINI_MODEL') || '').trim();
  const models = (/^[\w.-]{3,60}$/.test(custom) ? [custom] : []).concat(AI_MODELS.filter(function (m) { return m !== custom; }));
  let last = 'ai';
  for (let i = 0; i < models.length; i++) {
    const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: body, muteHttpExceptions: true
    });
    const code = r.getResponseCode(), txt = r.getContentText();
    if (code === 200) {
      let j; try { j = JSON.parse(txt); } catch (e) { last = 'ai'; continue; }
      const c = j.candidates && j.candidates[0], parts = (c && c.content && c.content.parts) || [];
      const a = parts.filter(function (p) { return p && typeof p.text === 'string' && !p.thought; }).map(function (p) { return p.text; }).join('').trim();
      if (a) return { ok: true, a: a.slice(0, 12000), m: models[i] };
      last = 'aiempty'; continue;
    }
    if (code === 400 && /API key|API_KEY/i.test(txt)) throw new Error('aikey');
    if (code === 401 || code === 403) throw new Error('aikey');
    if (code === 429) { last = 'aiquota'; continue; }
    if (code === 404 || code >= 500) { last = code === 404 ? last : 'aibusy'; continue; }
    last = 'ai';
  }
  throw new Error(last);
}
function ensureHeader_(name) {
  const sh = sheet_(name), h = HEADERS[name];
  const cur = sh.getRange(1, 1, 1, h.length).getValues()[0].map(String);
  if (cur.join('|') !== h.join('|')) sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
}
function ensurePetugasHeader_() {
  const sh = sheet_('Petugas'), h = HEADERS.Petugas;
  const cur = sh.getRange(1, 1, 1, h.length).getValues()[0].map(String);
  if (cur.join('|') !== h.join('|')) sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
}
function putPetugas_(p) {
  if (!p || !ID_RE.test(p.id)) throw new Error('bad');
  const foto = /^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+/=]+$/.test(p.foto || '') && p.foto.length <= 48000 ? p.foto : '';
  const keep = !foto && p.keepFoto ? (rows_('Petugas').filter(function (r) { return r.id === p.id; })[0] || {}).foto || '' : '';
  const avail = /^([1-5]=(ada|pagi|petang|tiada)?;?){0,5}$/.test(p.avail || '') ? String(p.avail || '') : '';
  const o = { nama: str_(p.nama, 80), telefon: str_(p.telefon, 20), peranan: str_(p.peranan, 40), urutan: String(Number(p.urutan) || Date.now()), foto: foto || keep, avail: avail, unit: str_(p.unit, 80), kamera: str_(p.kamera, 120) };
  if (p.status !== undefined) o.status = p.status === 'tak' ? 'tak' : ''; // status keseluruhan: '' = Available, 'tak' = Tak available
  upsert_('Petugas', p.id, o);
}
function savePetugas_(p) {
  ensurePetugasHeader_();
  putPetugas_(p);
  relabel_();
  bump_('PREV'); bump_('REV');
  return { ok: true };
}
function bulkPetugas_(list) {
  if (!Array.isArray(list) || list.length > 80) throw new Error('bad');
  ensurePetugasHeader_();
  list.forEach(putPetugas_);
  relabel_();
  bump_('PREV'); bump_('REV');
  return { ok: true, n: list.length };
}
function delPetugas_(id) {
  if (!ID_RE.test(id)) throw new Error('bad');
  const row = findRow_('Petugas', id);
  if (row > 0) sheet_('Petugas').deleteRow(row);
  rows_('Tugasan').forEach(function (r) {
    const ids = r.petugas_id.split(',').filter(String);
    if (ids.indexOf(id) >= 0) upsert_('Tugasan', r.slot_id, { petugas_id: ids.filter(function (x) { return x !== id; }).join(',') });
  });
  relabel_();
  bump_('PREV'); bump_('REV');
  return { ok: true };
}
function assign_(slots, ids, labels) {
  if (!Array.isArray(slots) || !Array.isArray(ids) || slots.length > 120) throw new Error('bad');
  ids = ids.filter(function (x) { return ID_RE.test(x); });
  slots.forEach(function (s, i) {
    if (!SLOT_RE.test(s)) return;
    upsert_('Tugasan', s, { slot: str_((labels || [])[i], 200), petugas_id: ids.join(',') });
  });
  relabel_();
  bump_('REV');
  return { ok: true };
}
function relabel_() {
  const names = {};
  rows_('Petugas').forEach(function (r) { names[r.id] = r.nama; });
  const sh = sheet_('Tugasan'), last = sh.getLastRow();
  if (last < 2) return;
  const rng = sh.getRange(2, 3, last - 1, 2), v = rng.getValues();
  rng.setValues(v.map(function (r) { return [r[0], String(r[0]).split(',').filter(String).map(function (id) { return names[id] || ''; }).filter(String).join(', ')]; }));
}

/* ---------------- endpoints ---------------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.a === 'all') {
    try { return out_(readAll_(String(p.rev || ''), String(p.prev || ''), String(p.arev || ''), p.jrev == null ? null : String(p.jrev), p.frev == null ? null : String(p.frev), p.pbrev == null ? null : String(p.pbrev))); }
    catch (err) { return out_({ ok: false, err: String(err.message || err) }); }
  }
  return out_({ ok: true, app: 'SURYA 2026 Jadual Liputan API' });
}
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad_json' }); }
  if (b && b.a === 'tanya') { /* Tanya AI — tidak pegang lock supaya tick/assign lain tidak tersekat */
    try { requirePin_(b.pin); return out_(tanya_(b)); } catch (err) { return out_({ ok: false, err: String(err.message || err) }); }
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out_({ ok: false, err: 'busy' });
  try {
    switch (b.a) {
      case 'tick': requirePin_(b.pin); return out_(tick_(b));
      case 'nota': requirePin_(b.pin); return out_(nota_(b));
      case 'pin': return out_({ ok: checkPin_(b.pin) });
      case 'setPin': requirePin_(b.pin); return out_(setPin_(b));
      case 'savePetugas': requirePin_(b.pin); return out_(savePetugas_(b.p));
      case 'bulkPetugas': requirePin_(b.pin); return out_(bulkPetugas_(b.list));
      case 'delPetugas': requirePin_(b.pin); return out_(delPetugas_(b.id));
      case 'assign': requirePin_(b.pin); return out_(assign_(b.slots, b.ids, b.labels));
      case 'ubah': requirePin_(b.pin); return out_(ubah_(b)); /* tukar tarikh/masa slot jadual atau ketibaan */
      case 'savePub': requirePin_(b.pin); return out_(savePub_(b)); /* laporan publisiti: tambah / edit entri */
      case 'delPub': requirePin_(b.pin); return out_(delPub_(b)); /* laporan publisiti: padam entri */
      case 'syncArr': return out_(syncArrLimited_(b.by)); /* terbuka kepada semua — baca sahaja, had sekali seminit */
      case 'syncJad': return out_(syncJadLimited_(b.by)); /* terbuka kepada semua — baca sahaja, had sekali seminit */
      case 'syncFix': return out_(syncFixLimited_(b.by)); /* terbuka kepada semua — baca Fixtures SURYA26, had sekali seminit */
    }
    return out_({ ok: false, err: 'unknown' });
  } catch (err) {
    return out_({ ok: false, err: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- ketibaan: sync dari MASTER TRACKER ---------------- */
/* Jalankan authorizeDrive() sekali dari editor untuk memberi kebenaran membaca Google Drive. */
function authorizeDrive() { Logger.log('Fail tracker: ' + DriveApp.getFileById(trackerId_()).getName()); }
function trackerId_() { return PropertiesService.getScriptProperties().getProperty('TRACKER_ID') || TRACKER_ID; }
function arrSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName('Ketibaan');
  if (!sh) {
    sh = ss.insertSheet('Ketibaan');
    sh.getRange('A:F').setNumberFormat('@');
    sh.getRange(1, 1, 1, 6).setValues([['json', 'disegerak', 'oleh', 'tracker_dikemas_kini', 'isu', 'ringkasan']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function arrData_() {
  const sh = arrSheet_();
  if (sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, 1, 6).getValues()[0].map(String);
  let list = [];
  try { list = JSON.parse(v[0] || '[]'); } catch (e) { list = []; }
  return { list: list, at: v[1], by: v[2], mod: v[3], issues: v[4] ? v[4].split('\n') : [] };
}
function moveSlot_(name, from, to) {
  const row = findRow_(name, from);
  if (row < 0 || findRow_(name, to) > 0) return false;
  sheet_(name).getRange(row, 1).setNumberFormat('@').setValue(to);
  return true;
}
function syncArrLimited_(by) {
  const cache = CacheService.getScriptCache(), last = cache.get('arrSync');
  if (last) { const o = JSON.parse(last); o.recent = true; return o; }
  const r = syncArr_(by);
  try { cache.put('arrSync', JSON.stringify(r), 60); } catch (e) {}
  return r;
}
function syncArr_(by) {
  const file = DriveApp.getFileById(trackerId_());
  const zip = Utilities.newBlob(file.getBlob().getBytes(), 'application/zip', 'tracker.zip');
  const files = {};
  Utilities.unzip(zip).forEach(function (b) {
    const n = b.getName();
    if (/^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|styles\.xml|worksheets\/[^/]+\.xml)$/.test(n)) files[n] = b.getDataAsString('UTF-8');
  });
  const res = arrBuild_(xlsxRead_(files, ARR_ZONES.concat([ARR_ORDER])));
  if (res.list.length < 5) throw new Error('Hanya ' + res.list.length + ' ketibaan ditemui — struktur fail tracker mungkin berubah. Data lama dikekalkan.');
  /* pindah tugasan/status ketibaan yang masanya berubah (kontinjen sama) */
  const ids = {}; res.list.forEach(function (a) { ids[a.id] = a; });
  const used = {}; rows_('Tugasan').concat(rows_('Status')).forEach(function (r) { used[r.slot_id] = 1; });
  const moved = [], orphan = [];
  Object.keys(used).forEach(function (old) {
    if (old.indexOf('arr-') !== 0 || ids[old]) return;
    const slug = old.split('-').slice(3).join('-');
    const cands = res.list.filter(function (a) { return a.id.split('-').slice(3).join('-') === slug && !used[a.id]; });
    const sameDay = cands.filter(function (a) { return a.id.split('-')[1] === old.split('-')[1]; });
    const to = sameDay.length === 1 ? sameDay[0] : cands.length === 1 ? cands[0] : null;
    if (!to) { orphan.push(old); return; }
    const a = moveSlot_('Tugasan', old, to.id), b = moveSlot_('Status', old, to.id);
    if (a || b) { used[to.id] = 1; moved.push(old + ' → ' + to.id); } else orphan.push(old);
  });
  const at = now_(), mod = Utilities.formatDate(file.getLastUpdated(), TZ, 'd/M/yyyy HH:mm');
  const pax = res.list.reduce(function (t, a) { return t + (a.pax || 0); }, 0);
  const sh = arrSheet_();
  sh.getRange(2, 1, 1, 6).setNumberFormat('@').setValues([[JSON.stringify(res.list), at, str_(by || 'Admin', 60), mod, res.issues.join('\n'), res.list.length + ' ketibaan, ' + pax + ' peserta']]);
  bump_('AREV');
  if (moved.length) bump_('REV');
  return { ok: true, n: res.list.length, pax: pax, at: at, mod: mod, issues: res.issues, moved: moved, orphan: orphan };
}
/* ================= KETIBAAN: baca MASTER TRACKER (xlsx) ================= */
/* Sumber: tab "ARRIVAL (TIME IN ORDER)" (masa, peserta, sukan) + tab zon (no. penerbangan, semakan percanggahan). */
const ARR_SPORT = {'BOLA SEPAK': 'bola-sepak', 'BOLA JARING': 'bola-jaring', 'BOLA TAMPAR': 'bola-tampar', 'BADMINTON': 'badminton',
  'PING PONG': 'ping-pong', 'DART': 'dart', 'BOWLING': 'tenpin', 'TENPIN BOWLING': 'tenpin', 'PICKLEBOL': 'pickleball', 'PICKLEBALL': 'pickleball',
  'E-SPORT': 'esport', 'E-SPORTS': 'esport', 'ESPORT': 'esport', 'ESPORTS': 'esport', 'GOLF': 'golf'};
const ARR_SPN = {'bola-sepak': 'Bola Sepak', 'bola-jaring': 'Bola Jaring', 'bola-tampar': 'Bola Tampar', 'badminton': 'Badminton', 'ping-pong': 'Ping Pong',
  'dart': 'Dart', 'tenpin': 'Tenpin Bowling', 'pickleball': 'Pickleball', 'esport': 'E-Sport', 'golf': 'Golf'};
const ARR_KONT = {'JKR MALAYSIA': 'JKR Malaysia', 'TERENGGANU': 'JKR Terengganu', 'SABAH': 'JKR Sabah', 'NEGERI SEMBILAN': 'JKR Negeri Sembilan',
  'KEDAH': 'JKR Kedah', 'JOHOR': 'JKR Johor', 'LABUAN': 'JKR W.P. Labuan', 'PAHANG': 'JKR Pahang', 'KADER': 'JKR KADER', 'KELANTAN': 'JKR Kelantan',
  'PERAK': 'JKR Perak', 'SELANGOR': 'JKR Selangor', 'PERLIS': 'JKR Perlis', 'CREATE': 'JKR CREATE', 'W.P KUALA LUMPUR': 'JKR W.P. Kuala Lumpur',
  'PULAU PINANG': 'JKR Pulau Pinang', 'MELAKA': 'JKR Melaka'};
const ARR_ZONES = ['ZON UTARA', 'ZON TENGAH', 'TIMUR', 'SELATAN', 'BORNEO'];
const ARR_ORDER = 'ARRIVAL (TIME IN ORDER)';

function xEnt_(s) {
  return String(s).replace(/&#x([0-9a-f]+);/gi, function (m, h) { return String.fromCharCode(parseInt(h, 16)); })
    .replace(/&#(\d+);/g, function (m, d) { return String.fromCharCode(Number(d)); })
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}
function xCol_(letters) { let n = 0; for (let i = 0; i < letters.length; i++) n = n * 26 + letters.charCodeAt(i) - 64; return n; }
function xAddr_(a) { const m = /^([A-Z]+)(\d+)$/.exec(a); return [Number(m[2]), xCol_(m[1])]; }
function xAttr_(attrs, name) { const m = new RegExp('\\b' + name + '="([^"]*)"').exec(attrs); return m ? xEnt_(m[1]) : null; }

/* files: { 'xl/workbook.xml': '<…>', … } → { sheet name: { cells: {"r,c": {k,s|n,d}}, merge: {"r,c": "ar,ac"}, maxRow } } */
function xlsxRead_(files, wanted) {
  const wbx = files['xl/workbook.xml'], rels = files['xl/_rels/workbook.xml.rels'] || '';
  const target = {};
  rels.replace(/<Relationship\b([^>]*)\/?>/g, function (m, a) { target[xAttr_(a, 'Id')] = xAttr_(a, 'Target'); return m; });
  const sst = [];
  (files['xl/sharedStrings.xml'] || '').replace(/<si>([\s\S]*?)<\/si>/g, function (m, inner) {
    let t = ''; inner.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, function (m2, x) { t += xEnt_(x); return m2; });
    sst.push(t); return m;
  });
  const fmts = {}, xfDate = [];
  const sty = files['xl/styles.xml'] || '';
  sty.replace(/<numFmt\b([^>]*)\/?>/g, function (m, a) { fmts[xAttr_(a, 'numFmtId')] = xAttr_(a, 'formatCode'); return m; });
  const cx = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(sty);
  if (cx) cx[1].replace(/<xf\b([^>]*?)\/?>/g, function (m, a) {
    const id = Number(xAttr_(a, 'numFmtId') || 0);
    let isD = (id >= 14 && id <= 22) || (id >= 45 && id <= 47);
    if (!isD && fmts[id]) isD = /[dmyhs]/i.test(fmts[id].replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, ''));
    xfDate.push(isD); return m;
  });
  const out = {};
  wbx.replace(/<sheet\b([^>]*)\/?>/g, function (m, a) {
    const name = xAttr_(a, 'name'), rid = xAttr_(a, 'r:id');
    if (wanted && wanted.indexOf(name) < 0) return m;
    let path = target[rid] || ''; path = path.charAt(0) === '/' ? path.slice(1) : 'xl/' + path;
    const xml = files[path]; if (!xml) return m;
    const cells = {}, merge = {}; let maxRow = 0;
    xml.replace(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, function (m2, ca, inner) {
      const ref = xAttr_(ca, 'r'); if (!ref || !inner) return m2;
      const rc = xAddr_(ref), t = xAttr_(ca, 't'), s = Number(xAttr_(ca, 's') || 0);
      const v = /<v>([\s\S]*?)<\/v>/.exec(inner);
      let cell = null;
      if (t === 's') { if (v) cell = {k: 's', s: sst[Number(v[1])] || ''}; }
      else if (t === 'inlineStr') { let x = ''; inner.replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, function (m3, y) { x += xEnt_(y); return m3; }); cell = {k: 's', s: x}; }
      else if (t === 'str' || t === 'e') { if (v) cell = {k: 's', s: xEnt_(v[1])}; }
      else if (t === 'b') { if (v) cell = {k: 's', s: v[1] === '1' ? 'TRUE' : 'FALSE'}; }
      else if (v && v[1] !== '') cell = {k: 'n', n: Number(v[1]), d: !!xfDate[s]};
      if (cell && !(cell.k === 's' && cell.s.trim() === '')) { cells[rc[0] + ',' + rc[1]] = cell; if (rc[0] > maxRow) maxRow = rc[0]; }
      return m2;
    });
    xml.replace(/<mergeCell ref="([A-Z]+\d+):([A-Z]+\d+)"\s*\/>/g, function (m2, a1, a2) {
      const p = xAddr_(a1), q = xAddr_(a2);
      for (let r = p[0]; r <= q[0]; r++) for (let c = p[1]; c <= q[1]; c++) merge[r + ',' + c] = p[0] + ',' + p[1];
      return m2;
    });
    out[name] = {cells: cells, merge: merge, maxRow: maxRow};
    return m;
  });
  return out;
}
function xGet_(sh, r, c) { const k = sh.merge[r + ',' + c] || (r + ',' + c); return {v: sh.cells[k] || null, a: k}; }
function xStr_(v) { return !v ? '' : v.k === 's' ? v.s.trim() : String(v.n); }

const P2_ = function (x) { return (x < 10 ? '0' : '') + x; };
function arrSerial_(n) { const d = new Date(Math.round((n - 25569) * 86400000)); return {y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), min: Math.round((n - Math.floor(n)) * 1440)}; }
function arrMkDate_(m, d) { return (m === 11 || m === 12) && d >= 1 && d <= 31 ? '2026-' + P2_(m) + '-' + P2_(d) : null; }
/* tarikh: nombor bersiri (dengan pembetulan hari/bulan tertukar) atau teks "1.12.2026", "01 DIS 2026", "30/11/2026" */
function arrDate_(v, fix) {
  if (!v) return null;
  if (v.k === 'n') {
    if (v.n < 1) return null;
    const x = arrSerial_(v.n);
    if (x.m === 11 || x.m === 12) return arrMkDate_(x.m, x.d);
    if (fix && (x.d === 11 || x.d === 12)) return arrMkDate_(x.d, x.m);
    return null;
  }
  const s = v.s.toUpperCase();
  const m = /(\d{1,2})\s*[./\- ]\s*(\d{1,2}|NOV|DIS|DEC)\b/.exec(s);
  if (!m) return null;
  const mo = /^\d+$/.test(m[2]) ? Number(m[2]) : m[2] === 'NOV' ? 11 : 12;
  return arrMkDate_(mo, Number(m[1]));
}
/* masa: pecahan hari atau teks "4.20 Ptg", "0910 AM", "12:40:00 PM", "11.15". Lebih daripada satu masa → null */
function arrTimeStr_(s) {
  s = String(s).toUpperCase();
  const re = /(?<![\d.\/])(\d{1,2})[:.](\d{2})(?::\d{2})?(?![.\/]\d)|\b(\d{3,4})\b(?=\s*(?:A\.?\s?M|P\.?\s?M|PG|PTG|PAGI|PETANG|MALAM|MLM))/g;
  const all = []; let m;
  while ((m = re.exec(s))) all.push(m);
  if (all.length !== 1) return null;
  m = all[0];
  let h, mi;
  if (m[3]) { h = Number(m[3].slice(0, -2)); mi = Number(m[3].slice(-2)); } else { h = Number(m[1]); mi = Number(m[2]); }
  const tail = s.slice(m.index + m[0].length, m.index + m[0].length + 12);
  const pm = /^\s*(P\.?\s?M|PTG|PETANG|MALAM|MLM)/.test(tail), am = /^\s*(A\.?\s?M|PG|PAGI)/.test(tail);
  if (pm && h < 12) h += 12; if (am && h === 12) h = 0;
  return h < 24 && mi < 60 ? P2_(h) + ':' + P2_(mi) : null;
}
function arrTime_(v) {
  if (!v) return null;
  if (v.k === 'n') {
    if (!v.d && v.n >= 1 && v.n < 24) return arrTimeStr_(v.n.toFixed(2)); /* 11.15 ditaip sebagai nombor */
    if (!v.d && v.n === 0) return null;
    const x = v.n - Math.floor(v.n), t = Math.round(x * 1440); return P2_(Math.floor(t / 60) % 24) + ':' + P2_(t % 60);
  }
  return arrTimeStr_(v.s);
}
const ARR_FL_RE = /\b([A-Z]{2}|[A-Z]\d|\d[A-Z])\s?(\d{3,4})\b/g;
function arrLines_(s) { return String(s || '').split(/\n+|;/).map(function (x) { return x.trim(); }).filter(String); }
function arrTimesIn_(s) {
  const o = [];
  arrLines_(s).forEach(function (ln) {
    const t = arrTimeStr_(ln); if (!t) return;
    const rest = ln.replace(/(\d{1,2})[:.](\d{2})(?::\d{2})?\s*(?:A\.?\s?M\.?|P\.?\s?M\.?|PG|PTG|PAGI|PETANG|MALAM|MLM)?/i, '').replace(/^[\s*=:\-–,]+|[\s*=:\-–,]+$/g, '').replace(/\s+/g, ' ');
    o.push({t: t, rest: rest});
  });
  return o;
}
function arrJoin_(items) { /* [{l: 'Golf', x: '8.40 malam'}] → "8.40 malam (Golf, Dart)"; sukan digugurkan jika semua sama */
  const by = {}, order = [];
  items.forEach(function (it) { if (!by[it.x]) { by[it.x] = []; order.push(it.x); } if (by[it.x].indexOf(it.l) < 0) by[it.x].push(it.l); });
  return order.map(function (x) { return x + ' (' + by[x].join(', ') + ')'; }).join('; ');
}
function arrFlights_(s) { const o = []; String(s || '').toUpperCase().replace(ARR_FL_RE, function (m, a, b) { if (o.indexOf(a + b) < 0) o.push(a + b); return m; }); return o; }
function arrMins_(t) { const p = t.split(':'); return Number(p[0]) * 60 + Number(p[1]); }
function arrFmtD_(ds) { if (!ds) return ''; const p = ds.split('-'); return Number(p[2]) + (p[1] === '11' ? ' Nov' : ' Dis'); }
function arrFmtT_(t) { if (!t) return ''; const m = arrMins_(t), h = Math.floor(m / 60), mi = m % 60, h12 = h % 12 || 12; return h12 + '.' + P2_(mi) + (h < 12 ? ' pagi' : h < 19 ? ' petang' : ' malam'); }
function arrSport_(s) {
  const u = String(s || '').toUpperCase().replace(/\s+/g, ' ').trim();
  if (ARR_SPORT[u]) return ARR_SPORT[u];
  if (/[,&]| DAN /.test(u)) return null; /* gabungan beberapa sukan = baris catatan */
  const fz = [['PICKLE', 'pickleball'], ['BOWLING', 'tenpin'], ['PING PONG', 'ping-pong'], ['BADMINTON', 'badminton'], ['E-SPORT', 'esport'], ['ESPORT', 'esport']];
  for (let i = 0; i < fz.length; i++) if (u.indexOf(fz[i][0]) >= 0) return fz[i][1];
  return null;
}
function arrKont_(k) { k = String(k || '').toUpperCase().replace(/\s+/g, ' ').trim(); return ARR_KONT[k] || ('JKR ' + k.toLowerCase().replace(/\b\w/g, function (c) { return c.toUpperCase(); })); }
function arrSlug_(s) { return s.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, ''); }

function arrBuild_(wb) {
  const issues = [];
  /* 1. tab zon */
  const zone = {};
  ARR_ZONES.forEach(function (zn) {
    const sh = wb[zn]; if (!sh) { issues.push('Tab ' + zn + ' tiada'); return; }
    for (let r = 5; r <= sh.maxRow; r++) {
      const sp = arrSport_(xStr_(xGet_(sh, r, 3).v)); if (!sp) continue;
      const kr = xStr_(xGet_(sh, r, 2).v).toUpperCase().replace(/\s+/g, ' ').trim(); if (!kr || kr === 'SARAWAK') continue;
      const fl = xGet_(sh, r, 11).v, dv = xGet_(sh, r, 12).v, tv = xGet_(sh, r, 13).v, pv = xGet_(sh, r, 5).v;
      zone[kr + '|' + sp] = {kr: kr, sp: sp, pax: pv && pv.k === 'n' ? pv.n : Number(xStr_(pv)) || 0,
        flRaw: xStr_(fl), dRaw: dv && dv.k === 's' ? dv.s.trim() : '', tRaw: tv && tv.k === 's' ? tv.s.trim() : '',
        date: arrDate_(dv, true), time: arrTime_(tv), u: xStr_(xGet_(sh, r, 21).v)};
      const z = zone[kr + '|' + sp];
      z.times = z.time ? [{t: z.time, line: ''}] : arrTimesIn_(z.tRaw);
      z.codes = arrFlights_(z.flRaw);
      z.uTimes = arrTimesIn_(z.u).map(function (x) { return x.t; });
      if (!z.date && z.dRaw) z.date = arrDate_({k: 's', s: z.dRaw}, true);
    }
  });
  /* 2. tab ARRIVAL (TIME IN ORDER) */
  const sh = wb[ARR_ORDER]; if (!sh) throw new Error('Tab ' + ARR_ORDER + ' tiada dalam fail');
  const rows = []; let lastDate = null;
  for (let r = 3; r <= sh.maxRow; r++) {
    const cr = xStr_(xGet_(sh, r, 3).v); if (!cr) continue;
    const sp = arrSport_(cr); if (!sp) { issues.push('Baris ' + r + ' dilangkau: "' + cr.replace(/\s+/g, ' ') + '"'); continue; }
    const kr = xStr_(xGet_(sh, r, 2).v).toUpperCase().replace(/\s+/g, ' ').trim(); if (!kr) { issues.push('Baris ' + r + ': tiada nama kontinjen'); continue; }
    const z = zone[kr + '|' + sp];
    let date = arrDate_(xGet_(sh, r, 1).v, false) || (z && z.date) || lastDate;
    if (!date) { issues.push('Baris ' + r + ': tiada tarikh'); continue; }
    lastDate = date;
    const pc = xGet_(sh, r, 4), tc = xGet_(sh, r, 6);
    const pax = pc.v ? (pc.v.k === 'n' ? pc.v.n : Number(pc.v.s) || 0) : 0;
    const traw = tc.v && tc.v.k === 's' ? tc.v.s : '';
    const parts = []; let pm; const pre = /(\d+)\s*ORANG\s*[-–:]?\s*([^,;*]+)/gi;
    while ((pm = pre.exec(traw))) { const t = arrTimeStr_(pm[2]); if (t) parts.push({pax: Number(pm[1]), t: t}); }
    if (parts.length > 1) { parts.forEach(function (p, i) { rows.push({r: r, kr: kr, sp: sp, date: date, t: p.t, pax: p.pax, pa: pc.a + '#' + i, split: true}); }); continue; }
    const t = arrTime_(tc.v);
    if (!t) { issues.push('Baris ' + r + ' (' + kr + ', ' + ARR_SPN[sp] + '): masa tidak dapat dibaca "' + traw + '"'); continue; }
    rows.push({r: r, kr: kr, sp: sp, date: date, t: t, pax: pax, pa: pc.a});
  }
  /* sel bercampur ("1 orang 10:55, 16 orang 4.50 ptg"): jika masa itu sudah ada baris sendiri, guna baris itu */
  rows.filter(function (x) { return x.split; }).forEach(function (x) {
    const twin = rows.filter(function (y) { return !y.split && y.kr === x.kr && y.sp === x.sp && y.date === x.date && y.t === x.t; })[0];
    if (twin) { twin.pax = x.pax; twin.pa = twin.pa + '*'; x.drop = true; }
  });
  const R = rows.filter(function (x) { return !x.drop; });
  /* 3. pasukan dalam tab zon tetapi tiada dalam senarai ikut masa */
  const have = {}; R.forEach(function (x) { have[x.kr + '|' + x.sp] = 1; });
  Object.keys(zone).forEach(function (key) {
    if (have[key]) return;
    const z = zone[key], date = z.date || arrDate_({k: 's', s: z.dRaw + ' ' + z.flRaw + ' ' + z.u}, true);
    const t = z.times.length ? z.times[0].t : null;
    if (!date || !t) { issues.push(arrKont_(z.kr) + ' (' + ARR_SPN[z.sp] + '): tiada dalam ARRIVAL (TIME IN ORDER) dan masa dalam tab zon tidak jelas'); return; }
    R.push({r: 0, kr: z.kr, sp: z.sp, date: date, t: t, pax: z.pax, pa: 'z:' + key, fromZone: true});
  });
  /* 4. kumpul ikut tarikh + masa + kontinjen */
  const G = {};
  R.forEach(function (x) {
    const key = x.date + ' ' + x.t + ' ' + x.kr;
    const g = G[key] || (G[key] = {date: x.date, t: x.t, kr: x.kr, s: [], pax: 0, seen: {}, fl: [], notes: [], zone: false});
    if (g.s.indexOf(x.sp) < 0) g.s.push(x.sp);
    if (!g.seen[x.pa]) { g.seen[x.pa] = 1; g.pax += Number(x.pax) || 0; }
    if (x.fromZone) g.zone = true;
  });
  /* 5. no. penerbangan & semakan tab zon */
  const list = Object.keys(G).sort().map(function (key) {
    const g = G[key], k = arrKont_(g.kr), diffs = [], minor = [], uNotes = [];
    let confirm = false;
    g.s.forEach(function (sp) {
      const z = zone[g.kr + '|' + sp]; if (!z) return;
      const lbl = ARR_SPN[sp], codes = z.codes;
      const near = function (t) { return Math.abs(arrMins_(t) - arrMins_(g.t)) <= 15; };
      const idx = z.date === g.date ? z.times.findIndex(function (x) { return near(x.t); }) : -1;
      if (idx >= 0) {
        const code = codes.length === z.times.length ? codes[idx] : codes.length === 1 ? codes[0] : '';
        if (code && g.fl.indexOf(code) < 0) g.fl.push(code);
        if (z.times[idx].t !== g.t) minor.push({l: lbl, x: arrFmtT_(z.times[idx].t)});
        z.times.forEach(function (x, i) {
          if (i === idx) return;
          const other = Object.keys(G).some(function (k2) { const h = G[k2]; return h !== g && h.kr === g.kr && h.s.indexOf(sp) >= 0 && h.t === x.t; });
          if (!other) minor.push({l: lbl, x: 'juga ' + arrFmtT_(x.t) + (x.rest ? ' · ' + x.rest : '') + (codes.length === z.times.length ? ' · ' + codes[i] : '')});
        });
        return;
      }
      if (z.uTimes.indexOf(g.t) >= 0) return; /* catatan zon menyebut masa yang sama */
      if (z.date === g.date && !z.times.length && !z.tRaw) { if (codes.length === 1 && g.fl.indexOf(codes[0]) < 0) g.fl.push(codes[0]); return; }
      if (z.date || z.times.length) {
        const tt = z.times.length === 1 ? arrFmtT_(z.times[0].t) : z.tRaw.replace(/\s+/g, ' ');
        diffs.push({l: lbl, x: [z.date && z.date !== g.date ? arrFmtD_(z.date) : '', tt, codes.join('/')].filter(String).join(', ')});
        confirm = true;
        if (z.u && /\d/.test(z.u)) uNotes.push(z.u.replace(/\s+/g, ' ').slice(0, 200));
      } else if (z.flRaw || z.tRaw) {
        diffs.push({l: lbl, x: '"' + [z.flRaw, z.dRaw, z.tRaw].filter(String).join(' · ').replace(/\s+/g, ' ').slice(0, 140) + '"'});
      }
    });
    const notes = [];
    if (g.zone) notes.push('Tiada dalam ARRIVAL (TIME IN ORDER) — diambil daripada tab zon');
    if (minor.length) notes.push('Tab zon: ' + arrJoin_(minor));
    if (diffs.length) notes.push('Tab zon berbeza: ' + arrJoin_(diffs) + (uNotes.length ? '. Catatan zon: ' + uNotes.filter(function (d, i, a) { return a.indexOf(d) === i; }).join(' / ') : '') + (confirm ? ' — sila sahkan' : ''));
    return {id: 'arr-' + g.date.replace(/-/g, '') + '-' + g.t.replace(':', '') + '-' + arrSlug_(k), date: g.date, t: g.t, k: k, s: g.s, pax: g.pax, f: g.fl.join(' / '), n: notes.join('. ')};
  });
  return {list: list, issues: issues};
}

/* ---------------- jadual: sync dari Master Game Calendar (tab Summarised Week) ---------------- */
function calId_() { return PropertiesService.getScriptProperties().getProperty('CAL_ID') || CAL_ID; }
function jadSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName('Jadual');
  if (!sh) {
    sh = ss.insertSheet('Jadual');
    sh.getRange('A:Z').setNumberFormat('@');
    sh.getRange(1, 1, 1, 7).setValues([['json', 'disegerak', 'oleh', 'sumber_dikemas_kini', 'isu', 'ringkasan', 'json_sambungan']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function jadData_() {
  const sh = jadSheet_();
  if (sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, 1, Math.max(7, sh.getLastColumn())).getValues()[0].map(String);
  let list = [];
  try { list = JSON.parse(v[0] + v.slice(6).join('')); } catch (e) { list = []; }
  return { list: list, at: v[1], by: v[2], mod: v[3], issues: v[4] ? v[4].split('\n') : [] };
}
function syncJadLimited_(by) {
  const cache = CacheService.getScriptCache(), last = cache.get('jadSync');
  if (last) { const o = JSON.parse(last); o.recent = true; return o; }
  const r = syncJad_(by);
  try { cache.put('jadSync', JSON.stringify(r), 60); } catch (e) {}
  return r;
}
/* id jadual: j{hari}-{HHMM}-{sukan}-{label} */
function jadKey_(id) {
  const m = /^j([1-5])-(\d{4})-(.+)$/.exec(id); if (!m) return null;
  const s = Object.keys(JAD_DEFV).filter(function (k) { return m[3] === k || m[3].indexOf(k + '-') === 0; })[0];
  return s ? { d: m[1], t: Number(m[2].slice(0, 2)) * 60 + Number(m[2].slice(2)), s: s, l: m[3].slice(s.length + 1) } : null;
}
function syncJad_(by) {
  const ss = SpreadsheetApp.openById(calId_());
  const sw = ss.getSheets().filter(function (x) { return x.getSheetId() === CAL_GID; })[0] || ss.getSheetByName('Summarised Week');
  if (!sw) throw new Error('Tab "Summarised Week" tidak ditemui dalam Master Game Calendar.');
  const rk = ss.getSheetByName('Ringkasan Kejohanan');
  const res = jadBuild_(sw.getDataRange().getDisplayValues(), rk ? rk.getDataRange().getDisplayValues() : []);
  if (res.list.length < 20) throw new Error('Hanya ' + res.list.length + ' slot ditemui — struktur tab Summarised Week mungkin berubah. Jadual lama dikekalkan.');
  /* pindah tugasan/status slot yang masanya berubah (hari, sukan & acara sama) */
  const ids = {}; res.list.forEach(function (e) { ids[e.id] = e; });
  const used = {}; rows_('Tugasan').concat(rows_('Status')).forEach(function (r) { used[r.slot_id] = 1; });
  const moved = [], orphan = [];
  Object.keys(used).forEach(function (old) {
    if (ids[old]) return;
    const k = jadKey_(old); if (!k) return;
    const free = res.list.filter(function (e) { const x = jadKey_(e.id); return x && !used[e.id] && x.d === k.d && x.s === k.s; });
    let cands = free.filter(function (e) { return jadKey_(e.id).l === k.l; });
    if (!cands.length) cands = free.filter(function (e) { return jadKey_(e.id).t === k.t; });
    cands.sort(function (a, b) { return Math.abs(jadKey_(a.id).t - k.t) - Math.abs(jadKey_(b.id).t - k.t); });
    const to = cands[0];
    if (!to) { orphan.push(old); return; }
    const a = moveSlot_('Tugasan', old, to.id), b = moveSlot_('Status', old, to.id);
    if (a || b) { used[to.id] = 1; moved.push(old + ' → ' + to.id); } else orphan.push(old);
  });
  const at = now_(), mod = Utilities.formatDate(DriveApp.getFileById(calId_()).getLastUpdated(), TZ, 'd/M/yyyy HH:mm');
  const json = JSON.stringify(res.list), chunks = [];
  for (let i = 0; i < json.length; i += 45000) chunks.push(json.slice(i, i + 45000));
  const sh = jadSheet_();
  sh.getRange(2, 1, 1, Math.max(7, sh.getLastColumn())).clearContent();
  const row = [chunks[0], at, str_(by || 'Admin', 60), mod, res.issues.join('\n'), res.list.length + ' slot', chunks.slice(1).join('') ? chunks[1] : ''].concat(chunks.slice(2));
  sh.getRange(2, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  bump_('JREV');
  if (moved.length) bump_('REV');
  return { ok: true, n: res.list.length, at: at, mod: mod, issues: res.issues, moved: moved, orphan: orphan };
}
/* ================= JADUAL: baca tab "Summarised Week" (Master Game Calendar) ================= */
/* Grid: lajur A = masa mula, lajur B–F = 1–5 Dis (Selasa–Sabtu). Setiap sel boleh ada beberapa acara (baris baharu).
   Acara yang sama berulang (cth. Tenpin setiap jam) digabung menjadi satu blok masa.
   Tambahan daripada tab "Ringkasan Kejohanan": Majlis rasmi, dan sukan yang langsung tiada dalam Summarised Week pada tarikh itu. */
const JAD_SPORTS = [
  ['bola-sepak', /bola\s*sepak|padang\s+cascara/i],
  ['bola-tampar', /bola\s*tampar/i],
  ['bola-jaring', /bola\s*jaring|netball/i],
  ['badminton', /badminton/i],
  ['ping-pong', /ping\s*-?\s*pong|table\s+tennis/i],
  ['tenpin', /tenpin|bowling/i],
  ['dart', /\bdart/i],
  ['pickleball', /pickle\s*ball/i],
  ['golf', /\bgolf\b/i],
  ['esport', /\be-?\s?sports?\b|double\s*elim/i],
  ['majlis', /^\s*majlis/i]
];
/* nama sukan yang dibuang daripada label (venue dibuang berasingan) */
const JAD_SNAME = {'bola-sepak': /\bbola\s*sepak\b/ig, 'bola-tampar': /\bbola\s*tampar\b/ig, 'bola-jaring': /\bbola\s*jaring\b/ig, 'badminton': /\bbadminton\b/ig,
  'ping-pong': /\bping\s*-?\s*pong\b/ig, 'tenpin': /\btenpin(\s+bowling)?\b/ig, 'dart': /\bdart\b/ig, 'pickleball': /\bpickle\s*ball\b/ig, 'golf': /\bgolf\b/ig,
  'esport': /\be-?\s?sports?\b/ig, 'majlis': /$^/g};
const JAD_VENUES = [
  ['padang-unimas', /padang\s*a\s*unimas(,?\s*(kota\s+)?samarahan)?/i],
  ['cascara', /cascara\s+arena(,?\s*kuching)?/i],
  ['kawada', /stadium\s+datuk\s+kawada(,?\s*kuching)?/i],
  ['stadium-samarahan', /stadium\s+tertutup(\s+kota)?\s+samarahan/i],
  ['reset', /\breset\s+spr?o?r?t?s?\s*(plex|complex)(,\s*batu\s+kawa)?(,\s*kuching)?/i],
  ['extreme-tt', /extreme\s+table\s+tennis(\s+professional)?\s+centre(,?\s*kuching)?/i],
  ['pavilion', /student\s+pavill?ion(,?\s*unimas)?(,?\s*samarahan)?/i],
  ['megalanes', /megalanes(\s+sarawak)?(,?\s*batu\s+kawa)?(,?\s*kuching)?/i],
  ['picklepro', /picklepro(\s+reserve)?(,?\s*kuching)?/i],
  ['golf', /samarahan\s+golf\s+club/i],
  ['centexs', /centexs(\s+santubong)?(,?\s*kuching)?/i],
  ['waterfront', /waterfront(,?\s*kuching)?/i],
  ['wisma-melayu', /wisma\s+melayu(,?\s*petra\s+jaya)?(,?\s*kuching)?/i]
];
const JAD_DEFV = {'bola-sepak': 'cascara', 'bola-tampar': 'kawada', 'bola-jaring': 'stadium-samarahan', 'badminton': 'reset', 'ping-pong': 'extreme-tt',
  'dart': 'pavilion', 'tenpin': 'megalanes', 'pickleball': 'picklepro', 'golf': 'golf', 'esport': 'centexs', 'majlis': 'waterfront'};
const JAD_DUR = {'bola-sepak': 90, 'bola-jaring': 40, 'esport': 90};
const JAD_TYPO = [[/\bpentandingan\b/ig, 'Pertandingan'], [/\bperlawatan\b/ig, 'Perlawanan'], [/^3\s*\/\s*4$/, 'Penentuan tempat ke-3 & 4'], [/^bermula$/i, 'Perlawanan bermula']];
const JAD_SKIP = /\b(rest|lunch\s*break|rehat)\b/i;
const JAD_NOTE_RK = 'Tiada dalam Summarised Week — diambil daripada tab Ringkasan Kejohanan';

function jadP2_(x) { return (x < 10 ? '0' : '') + x; }
function jadHM_(m) { m = Math.max(0, Math.min(1439, m)); return jadP2_(Math.floor(m / 60)) + ':' + jadP2_(m % 60); }
function jadMin_(t) { const p = String(t).split(':'); return Number(p[0]) * 60 + Number(p[1]); }
function jadSlug_(s) { return String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, ''); }
function jadTime_(s) { const m = /^\s*(\d{1,2})[:.](\d{2})\s*$/.exec(String(s || '')); return m && Number(m[1]) < 24 ? jadP2_(Number(m[1])) + ':' + m[2] : null; }
function jadSport_(t) { for (let i = 0; i < JAD_SPORTS.length; i++) if (JAD_SPORTS[i][1].test(t)) return JAD_SPORTS[i][0]; return null; }
function jadKind_(s, t) {
  if (s === 'majlis') return 'majlis';
  if (/pengujian|pendaftaran|taklimat|technical|persediaan|latihan|mesyuarat|test\s*lane|checking/i.test(t)) return 'prep';
  if (/hadiah|prize|closing|penutupan/i.test(t)) return 'award';
  if (/\b(grand\s+)?final\b|\bakhir\b/i.test(t) && !/semi|separuh|suku|quarter/i.test(t)) return 'final';
  return 'match';
}
function jadTidy_(t) {
  JAD_TYPO.forEach(function (x) { t = t.replace(x[0], x[1]); });
  t = t.replace(/\[([^\]]*)\]?/g, '$1').replace(/\]/g, '').replace(/\(\s*-?\s*\)/g, '').replace(/\s+/g, ' ');
  t = t.replace(/^[\s\-–:,.;]+|[\s\-–:,.;]+$/g, '');
  if (/^\(.*\)$/.test(t) && t.indexOf(')') === t.length - 1) t = t.slice(1, -1).trim();
  JAD_TYPO.forEach(function (x) { t = t.replace(x[0], x[1]); });
  return t.charAt(0).toUpperCase() + t.slice(1);
}
/* satu baris teks → {s, v, label, k, t0o (masa mula dibetulkan)} */
function jadItem_(raw) {
  let t = String(raw).replace(/\s+/g, ' ').trim();
  const s = jadSport_(t);
  if (!s) return null;
  let v = '';
  JAD_VENUES.forEach(function (x) { if (!v && x[1].test(t)) v = x[0]; t = t.replace(x[1], ' '); });
  t = t.replace(/\bdi\s+dewan(\s+badminton)?\s+unimas(,?\s*kota\s+samarahan)?/ig, ' ').replace(/\bdi\s*(?=[,)\-]|$)/ig, ' ');
  let t0o = null;
  t = t.replace(/\(?\s*start(s)?\s+at\s+(\d{1,2})[:.](\d{2})\s*(am|pm)?\s*\)?/i, function (m, a, h, mi, ap) {
    h = Number(h); if (ap && /pm/i.test(ap) && h < 12) h += 12; t0o = jadP2_(h) + ':' + mi; return ' ';
  });
  t = t.replace(JAD_SNAME[s], ' ');
  const label = jadTidy_(t.replace(/\(\s*\)/g, ' '));
  return {s: s, v: v || JAD_DEFV[s], label: label, k: jadKind_(s, label), t0o: t0o, raw: String(raw).replace(/\s+/g, ' ').trim()};
}
/* "08:00 – 11:00\n18:30 – 22:00" → [[480,660],[1110,1320]] */
function jadRanges_(s) {
  const o = [];
  String(s || '').split(/\n+/).forEach(function (ln) {
    const m = /(\d{1,2}):?(\d{2})\s*[–\-]\s*(\d{1,2}):?(\d{2})/.exec(ln);
    if (m) { const a = Number(m[1]) * 60 + Number(m[2]), b = Number(m[3]) * 60 + Number(m[4]); if (b > a) o.push([a, b]); }
  });
  return o;
}
/* tab Ringkasan Kejohanan → [{d, s, sport, stage, ranges, venue}] */
function jadRingkasan_(rows) {
  const out = []; let d = 0;
  (rows || []).forEach(function (r) {
    const c0 = String(r[0] || ''), m = /(\d{1,2})\/12\/2026/.exec(c0);
    if (m) d = Number(m[1]);
    const sp = String(r[1] || '').trim();
    if (!d || d > 5 || !sp || /jenis\s+sukan/i.test(sp)) return;
    const s = jadSport_(sp);
    if (!s) return;
    out.push({d: d, s: s, sport: sp.replace(/\s+/g, ' '), stage: String(r[2] || '').replace(/\s+/g, ' ').trim(), ranges: jadRanges_(r[3]), venue: String(r[4] || '')});
  });
  return out;
}
/* lajur → hari: cari baris tajuk dengan tarikh/hari; jika tiada, B–F = 1–5 Dis */
function jadCols_(grid, firstRow) {
  const HR = {selasa: 1, rabu: 2, khamis: 3, jumaat: 4, sabtu: 5, tuesday: 1, wednesday: 2, thursday: 3, friday: 4, saturday: 5};
  for (let r = 0; r < firstRow; r++) {
    const map = {}; let n = 0;
    (grid[r] || []).forEach(function (c, i) {
      const t = String(c || '').toLowerCase(), m = /\b([1-5])\s*(?:\/\s*12|dis|dec)/.exec(t);
      let d = m ? Number(m[1]) : 0;
      if (!d) Object.keys(HR).forEach(function (k) { if (!d && t.indexOf(k) >= 0) d = HR[k]; });
      if (d && i > 0) { map[i] = d; n++; }
    });
    if (n >= 3) return map;
  }
  return {1: 1, 2: 2, 3: 3, 4: 4, 5: 5};
}
function jadBuild_(grid, rkRows) {
  const issues = [], items = [];
  let first = -1;
  for (let r = 0; r < grid.length; r++) if (jadTime_(grid[r][0])) { first = r; break; }
  if (first < 0) return {list: [], issues: ['Tiada lajur masa ditemui dalam Summarised Week.']};
  const cols = jadCols_(grid, first);
  for (let r = first; r < grid.length; r++) {
    const tm = jadTime_(grid[r][0]);
    if (!tm) continue;
    Object.keys(cols).forEach(function (ci) {
      const d = cols[ci], cell = String(grid[r][ci] || '');
      let prev = null;
      cell.split(/\n|\s{3,}/).map(function (x) { return x.trim(); }).filter(function (x) { return x && !/^[-–—.]+$/.test(x); }).forEach(function (ln) {
        if (JAD_SKIP.test(ln) && !/pengujian|final|akhir/i.test(ln)) { prev = null; return; }
        const it = jadItem_(ln);
        if (!it) {
          if (prev) { prev.label = jadTidy_((prev.label ? prev.label + ' — ' : '') + ln); prev.raw += ' ' + ln; prev.k = jadKind_(prev.s, prev.label); }
          else issues.push(d + ' Dis ' + tm + ': "' + ln + '" — sukan tidak dikenal pasti, tidak dimasukkan.');
          return;
        }
        it.d = d; it.t = it.t0o || tm; it.row = tm;
        items.push(it); prev = it;
      });
    });
  }
  /* gabung acara sama berulang (jurang ≤ 90 minit) */
  const groups = {};
  items.forEach(function (it) { const k = it.d + '|' + it.s + '|' + it.v + '|' + jadSlug_(it.label); (groups[k] = groups[k] || []).push(it); });
  const blocks = [];
  Object.keys(groups).forEach(function (k) {
    const g = groups[k].sort(function (a, b) { return jadMin_(a.t) - jadMin_(b.t); });
    let cur = null;
    g.forEach(function (it) {
      const m = jadMin_(it.t);
      if (cur && m - cur.last <= 90 && m !== cur.last) { cur.last = m; cur.n++; return; }
      if (cur && m === cur.last) return; /* pendua pada masa yang sama */
      cur = {d: it.d, s: it.s, v: it.v, label: it.label, k: it.k, a: m, last: m, n: 1};
      blocks.push(cur);
    });
  });
  /* masa tamat: blok terakhir + tempoh lazim; laras dengan julat Ringkasan Kejohanan */
  const rk = jadRingkasan_(rkRows);
  const rkRange = function (d, s, a) { let o = null; rk.forEach(function (x) { if (x.d === d && x.s === s) x.ranges.forEach(function (r) { if (!o && r[0] <= a && a < r[1]) o = r; }); }); return o; };
  const rkStage = function (d, s, a) { let o = null; rk.forEach(function (x) { if (x.d === d && x.s === s && x.ranges.some(function (r) { return r[0] <= a && a <= r[1]; })) o = o || x; }); return o; };
  blocks.forEach(function (b) {
    /* acara tanpa peringkat (cth. "Tenpin Bowling (Megalanes)") → guna peringkat daripada Ringkasan Kejohanan */
    if (!b.label) { const x = rkStage(b.d, b.s, b.a); if (x && x.stage) { b.label = jadTidy_(x.stage); b.k = jadKind_(b.s, b.label); } }
    const dur = b.k === 'prep' ? 60 : (JAD_DUR[b.s] || 60);
    b.b = Math.min(1439, b.last + dur);
    const r = rkRange(b.d, b.s, b.a);
    if (r) {
      const solo = blocks.filter(function (x) { return x.d === b.d && x.s === b.s && x.a >= r[0] && x.a < r[1]; }).length === 1;
      if (b.b > r[1] && b.last <= r[1] && b.a < r[1]) b.b = Math.max(r[1], b.last);
      else if (solo && b.n === 1 && b.a === r[0] && r[1] > b.b) b.b = r[1];
    }
  });
  /* tambahan daripada Ringkasan: majlis + sukan yang tiada langsung dalam Summarised Week pada tarikh itu */
  const have = {}; blocks.forEach(function (b) { have[b.d + '|' + b.s] = 1; });
  rk.forEach(function (x) {
    if (x.s !== 'majlis' && have[x.d + '|' + x.s]) return;
    let v = ''; JAD_VENUES.forEach(function (y) { if (!v && y[1].test(x.venue)) v = y[0]; });
    const label = x.s === 'majlis' ? x.stage || x.sport : jadTidy_(x.stage);
    if (!x.ranges.length) { issues.push(x.d + ' Dis ' + x.sport + ': masa tidak dapat dibaca dalam Ringkasan Kejohanan.'); return; }
    x.ranges.forEach(function (r) {
      blocks.push({d: x.d, s: x.s, v: v || JAD_DEFV[x.s], label: label, k: jadKind_(x.s, label), a: r[0], last: r[0], b: r[1], n: 1,
        st: x.s === 'majlis' ? x.sport.replace(/\s+SURYA\s+2026/i, '') : '', note: x.s === 'majlis' ? '' : JAD_NOTE_RK});
    });
  });
  /* senarai akhir + id stabil: j{hari}-{HHMM}-{sukan}-{label} */
  blocks.sort(function (a, b) { return a.d - b.d || a.a - b.a || (a.s < b.s ? -1 : a.s > b.s ? 1 : 0); });
  const seen = {}, list = [];
  blocks.forEach(function (b) {
    const label = b.label || (b.k === 'prep' ? 'Persediaan' : 'Perlawanan');
    const vs = /^(.*?\bvs\b.*?)(?:\s*[-–]\s*(.+))?$/i.exec(label);
    const ti = vs ? vs[1].trim() : label, st = b.st || (vs && vs[2] ? jadTidy_(vs[2]) : label);
    let id = ('j' + b.d + '-' + jadHM_(b.a).replace(':', '') + '-' + b.s + '-' + jadSlug_(label)).slice(0, 72).replace(/-+$/, '');
    seen[id] = (seen[id] || 0) + 1; if (seen[id] > 1) id += '-' + seen[id];
    list.push({id: id, d: b.d, s: b.s, t0: jadHM_(b.a), t1: jadHM_(b.b), st: st, v: b.v, ti: ti, no: '', k: b.k, n: b.note || '', m: []});
  });
  return {list: list, issues: issues};
}

/* ---------------- fixtures: sync dari sistem SURYA26 (SEMS) ---------------- */
function fixSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName('Fixtures');
  if (!sh) {
    sh = ss.insertSheet('Fixtures');
    sh.getRange('A:Z').setNumberFormat('@');
    sh.getRange(1, 1, 1, 5).setValues([['json', 'disegerak', 'oleh', 'ringkasan', 'json_sambungan']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function fixData_() {
  const sh = fixSheet_();
  if (sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, 1, Math.max(5, sh.getLastColumn())).getValues()[0].map(String);
  let list = [];
  try { list = JSON.parse(v[0] + v.slice(4).join('')); } catch (e) { list = []; }
  return { list: list, at: v[1], by: v[2], sum: v[3] };
}
function syncFixLimited_(by) {
  const cache = CacheService.getScriptCache(), last = cache.get('fixSync');
  if (last) { const o = JSON.parse(last); o.recent = true; return o; }
  const r = syncFix_(by);
  try { cache.put('fixSync', JSON.stringify(r), 60); } catch (e) {}
  return r;
}
function syncFix_(by) {
  const jar = {};
  semsLogin_(jar);
  const list = semsFixtures_(jar);
  if (list.length < 10) throw new Error('Hanya ' + list.length + ' perlawanan ditemui dalam Fixtures SURYA26 — struktur halaman mungkin berubah. Data lama dikekalkan.');
  /* pindah tugasan/status slot tambahan (x…) jika masa perlawanan berubah */
  const nid = {}; list.forEach(function (f) { nid[semsXid_(f)] = f; });
  const used = {}; rows_('Tugasan').concat(rows_('Status')).forEach(function (r) { used[r.slot_id] = 1; });
  const moved = [];
  Object.keys(used).forEach(function (old) {
    const m = /^x([1-5])-(\d{4})-(.+)$/.exec(old); if (!m || nid[old]) return;
    const to = Object.keys(nid).filter(function (id) { const k = /^x([1-5])-(\d{4})-(.+)$/.exec(id); return k[1] === m[1] && k[3] === m[3] && !used[id]; })[0];
    if (!to) return;
    const a = moveSlot_('Tugasan', old, to), b = moveSlot_('Status', old, to);
    if (a || b) { used[to] = 1; moved.push(old + ' → ' + to); }
  });
  const at = now_(), json = JSON.stringify(list), chunks = [];
  for (let i = 0; i < json.length; i += 45000) chunks.push(json.slice(i, i + 45000));
  const sh = fixSheet_();
  sh.getRange(2, 1, 1, Math.max(5, sh.getLastColumn())).clearContent();
  const row = [chunks[0], at, str_(by || 'Admin', 60), list.length + ' perlawanan', chunks[1] || ''].concat(chunks.slice(2));
  sh.getRange(2, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  bump_('FREV');
  if (moved.length) bump_('REV');
  return { ok: true, n: list.length, at: at, moved: moved };
}
/* Jalankan dari editor untuk menyemak sambungan ke SURYA26 (kata laluan tidak dilog). */
function semsDebug() {
  const jar = {};
  const pg = semsReq_(jar, SEMS_BASE + '/login');
  const html = pg.text, formTag = (/<form\b[^>]*>/i.exec(html) || [''])[0];
  Logger.log('login HTTP ' + pg.code + ' url ' + pg.url + ' | form: ' + formTag.replace(/value="[^"]*"/g, 'value="…"').slice(0, 300));
  Logger.log('inputs: ' + (html.match(/<input\b[^>]*>/gi) || []).map(function (t) { return t.replace(/value="[^"]*"/g, 'value="…"'); }).join(' ').slice(0, 800));
  Logger.log('livewire: ' + /livewire/i.test(html) + ' | wire:snapshot: ' + /wire:snapshot/.test(html) + ' | csrf meta: ' + /name="csrf-token"/.test(html) + ' | captcha: ' + /recaptcha|turnstile|hcaptcha/i.test(html));
  const lg = semsLogin_(jar);
  Logger.log('log masuk: ' + JSON.stringify(lg) + ' | kuki: ' + Object.keys(jar).join(', '));
  const fx = semsFixtures_(jar);
  Logger.log('fixtures: ' + fx.length + ' | contoh: ' + JSON.stringify(fx.slice(0, 2)));
}
/* ================= FIXTURES: sistem SURYA26 (SEMS) — surya26.sarawak.gov.my ================= */
/* Log masuk dengan akaun dalam Script Properties: SEMS_EMAIL dan SEMS_PASSWORD (diisi sendiri oleh pemilik skrip).
   Kata laluan tidak pernah dihantar ke website, tidak direkod dalam log dan tidak disimpan dalam Google Sheet. */
const SEMS_BASE = 'https://surya26.sarawak.gov.my';
const SEMS_VEN = [['padang-unimas', /padang\s*a\s*unimas/i], ['cascara', /cascara/i], ['kawada', /kawada/i], ['stadium-samarahan', /samarahan\s+indoor|tertutup/i],
  ['reset', /\breset\b/i], ['extreme-tt', /extreme/i], ['pavilion', /pavill?ion/i], ['megalanes', /megalanes/i], ['picklepro', /picklepro/i],
  ['golf', /samarahan\s+(country|golf)/i], ['centexs', /centexs/i], ['waterfront', /waterfront/i], ['wisma-melayu', /wisma\s+melayu/i]];
const SEMS_MON = {jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12, dis: 12};

function semsEnt_(s) {
  return String(s).replace(/&quot;/g, '"').replace(/&#0?39;|&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, ' ')
    .replace(/&#x([0-9a-f]+);/gi, function (m, h) { return String.fromCharCode(parseInt(h, 16)); })
    .replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(Number(n)); }).replace(/&amp;/g, '&');
}
function semsLines_(h) {
  return semsEnt_(String(h).replace(/<(script|style|svg)[\s\S]*?<\/\1>/gi, ' ').replace(/<br\s*\/?>|<\/(div|p|li|h\d|tr|td)>/gi, '\n').replace(/<[^>]+>/g, ' '))
    .split('\n').map(function (s) { return s.replace(/\s+/g, ' ').trim(); }).filter(String);
}
function semsCookies_(jar, r) {
  const h = r.getAllHeaders();
  Object.keys(h).filter(function (k) { return k.toLowerCase() === 'set-cookie'; }).forEach(function (k) {
    [].concat(h[k]).forEach(function (c) {
      const m = /^\s*([^=;\s]+)=([^;]*)/.exec(c);
      if (!m) return;
      if (m[2] === '' || m[2] === 'deleted' || /expires=[^;]*1970/i.test(c)) delete jar[m[1]]; else jar[m[1]] = m[2];
    });
  });
}
function semsHdr_(r, name) {
  const h = r.getAllHeaders(), k = Object.keys(h).filter(function (x) { return x.toLowerCase() === name.toLowerCase(); })[0];
  const v = k ? h[k] : ''; return Array.isArray(v) ? v[0] : v;
}
function semsAbs_(u) { u = semsEnt_(u); return /^https?:/i.test(u) ? u : SEMS_BASE + (u.charAt(0) === '/' ? '' : '/') + u; }
/* permintaan HTTP dengan kuki sesi; ikut redirect secara manual supaya kuki disimpan */
function semsReq_(jar, url, opt) {
  opt = opt || {};
  const head = function (extra) {
    const o = {'User-Agent': 'Mozilla/5.0 (compatible; JadualLiputanSURYA/1.0; Google Apps Script)', 'Accept': 'text/html,application/xhtml+xml,application/json;q=0.9,*/*;q=0.8'};
    Object.keys(extra || {}).forEach(function (k) { o[k] = extra[k]; });
    const ck = Object.keys(jar).map(function (k) { return k + '=' + jar[k]; }).join('; ');
    if (ck) o.Cookie = ck;
    return o;
  };
  const p = {method: opt.method || 'get', headers: head(opt.headers), followRedirects: false, muteHttpExceptions: true};
  if (opt.payload != null) p.payload = opt.payload;
  if (opt.contentType) p.contentType = opt.contentType;
  let r = UrlFetchApp.fetch(url, p), hops = 0;
  semsCookies_(jar, r);
  while ([301, 302, 303, 307, 308].indexOf(r.getResponseCode()) >= 0 && hops++ < 6) {
    const loc = semsHdr_(r, 'Location'); if (!loc) break;
    url = semsAbs_(loc);
    r = UrlFetchApp.fetch(url, {method: 'get', headers: head(), followRedirects: false, muteHttpExceptions: true});
    semsCookies_(jar, r);
  }
  return {code: r.getResponseCode(), text: r.getContentText(), url: url};
}
function semsIsLogin_(r) { return /\/login(\?|$)/.test(r.url) || (/type="password"/i.test(r.text) && !/<tbody/i.test(r.text)); }
/* log masuk: borang Laravel biasa atau komponen Livewire */
function semsLogin_(jar) {
  const pr = PropertiesService.getScriptProperties();
  const email = pr.getProperty('SEMS_EMAIL') || '', pass = pr.getProperty('SEMS_PASSWORD') || '';
  if (!email || !pass) throw new Error('Akaun SURYA26 belum ditetapkan. Pemilik skrip perlu isi SEMS_EMAIL dan SEMS_PASSWORD dalam Project Settings → Script Properties.');
  const pg = semsReq_(jar, SEMS_BASE + '/login');
  if (pg.code >= 500) throw new Error('Laman SURYA26 tidak dapat dibuka (HTTP ' + pg.code + ').');
  if (!semsIsLogin_(pg)) return {mode: 'sesi'};
  const html = pg.text;
  const tok = semsEnt_((/<meta[^>]+name="csrf-token"[^>]+content="([^"]*)"/i.exec(html) || /<meta[^>]+content="([^"]*)"[^>]+name="csrf-token"/i.exec(html) || /name="_token"[^>]*value="([^"]*)"/i.exec(html) || [])[1] || '');
  if (/g-recaptcha|cf-turnstile|h-captcha/i.test(html)) throw new Error('Laman log masuk SURYA26 menggunakan captcha — sync automatik tidak dapat log masuk.');
  const fm = /<form\b[^>]*>[\s\S]*?<\/form>/i.exec(html), form = fm ? fm[0] : html, formTag = (/<form\b[^>]*>/i.exec(form) || [''])[0];
  const wire = (/wire:submit(?:\.[\w.]+)?="([^"]+)"/i.exec(formTag) || [])[1];
  if (wire) {
    const snaps = []; html.replace(/wire:snapshot="([^"]+)"/g, function (m, s) { snaps.push(semsEnt_(s)); return m; });
    const snap = snaps.filter(function (s) { return /login|auth|sign/i.test(s); })[0] || snaps[0];
    if (!snap) throw new Error('Borang log masuk SURYA26 tidak dikenali (Livewire tanpa snapshot).');
    const models = []; form.replace(/wire:model(?:\.[\w.]+)?="([^"]+)"/g, function (m, n) { models.push(n); return m; });
    const fE = models.filter(function (n) { return /email|user|login/i.test(n); })[0] || 'email';
    const fP = models.filter(function (n) { return /pass/i.test(n); })[0] || 'password';
    const fR = models.filter(function (n) { return /remember/i.test(n); })[0];
    const upd = {}; upd[fE] = email; upd[fP] = pass; if (fR) upd[fR] = true;
    const uri = (/data-update-uri="([^"]+)"/i.exec(html) || [])[1] || '/livewire/update';
    const res = semsReq_(jar, semsAbs_(uri), {method: 'post', contentType: 'application/json',
      payload: JSON.stringify({_token: tok, components: [{snapshot: snap, updates: upd, calls: [{path: '', method: wire.replace(/\(.*$/, '').trim(), params: []}]}]}),
      headers: {'X-Livewire': 'true', 'X-CSRF-TOKEN': tok, 'Accept': 'application/json', 'Referer': SEMS_BASE + '/login'}});
    let redirect = '';
    try { (JSON.parse(res.text).components || []).forEach(function (c) { const ef = c.effects || {}; if (ef.redirect) redirect = ef.redirect; }); } catch (e) {}
    if (redirect) semsReq_(jar, semsAbs_(redirect));
    return {mode: 'livewire', code: res.code};
  }
  const action = (/action="([^"]*)"/i.exec(formTag) || [])[1] || '/login';
  const inputs = {}, hidden = {};
  form.replace(/<input\b[^>]*>/gi, function (t) {
    const n = (/name="([^"]+)"/i.exec(t) || [])[1], ty = ((/type="([^"]+)"/i.exec(t) || [])[1] || 'text').toLowerCase();
    if (!n) return t;
    inputs[n] = ty;
    if (ty === 'hidden') hidden[n] = semsEnt_((/value="([^"]*)"/i.exec(t) || [])[1] || '');
    return t;
  });
  const names = Object.keys(inputs);
  const fE = names.filter(function (n) { return inputs[n] === 'email'; })[0] || names.filter(function (n) { return /email|user|login/i.test(n); })[0] || 'email';
  const fP = names.filter(function (n) { return inputs[n] === 'password'; })[0] || 'password';
  const payload = {}; Object.keys(hidden).forEach(function (k) { payload[k] = hidden[k]; });
  if (!payload._token) payload._token = tok;
  payload[fE] = email; payload[fP] = pass;
  if (inputs.remember) payload.remember = 'on';
  const res = semsReq_(jar, semsAbs_(action || '/login'), {method: 'post', payload: payload, headers: {'X-CSRF-TOKEN': tok, 'Referer': SEMS_BASE + '/login', 'Origin': SEMS_BASE}});
  return {mode: 'borang', code: res.code};
}
/* satu baris jadual Fixtures → objek perlawanan */
function semsRow_(cells) {
  if (cells.length < 5) return null;
  const txt = cells.map(function (c) { return c.join(' '); });
  const no = Number((/\d+/.exec(txt[0]) || [])[0] || 0);
  let teams = cells[1][0] || '', stage = cells[1].slice(1).join(' ');
  if (!stage) { const m = /^(.*?)\s+((?:KESELURUHAN|\d+\s+SEBELAH|TERBUKA\s+BERPASUKAN)\b.*)$/i.exec(teams) || /^(.*?(?:\bvs\b\s+\S+(?:\s+(?!\S+\s*•)\S+)*?))\s+(\S+\s*•.*)$/.exec(teams); if (m) { teams = m[1]; stage = m[2]; } }
  const s = jadSport_(txt[2]);
  const dm = /(\d{1,2})\s+([A-Za-z]{3})[a-z]*\s+(\d{4})/.exec(txt[3]), tm = /(\d{1,2}):(\d{2})/.exec(txt[3].replace(/\d{4}/, ''));
  if (!s || !dm || !tm) return null;
  const mon = SEMS_MON[dm[2].toLowerCase()], d = Number(dm[1]);
  if (Number(dm[3]) !== 2026 || mon !== 12 || d < 1 || d > 5) return null;
  let h = Number(tm[1]); if (/pm/i.test(txt[3]) && h < 12) h += 12; if (/am/i.test(txt[3]) && h === 12) h = 0;
  const vn = txt[4].trim();
  let v = ''; SEMS_VEN.forEach(function (x) { if (!v && x[1].test(vn)) v = x[0]; });
  const st = stage.replace(/^(KESELURUHAN|\d+\s+SEBELAH)\s*•?\s*/i, '').replace(/^TERBUKA BERPASUKAN$/i, 'Terbuka berpasukan').trim();
  return {no: no, d: d, s: s, t: jadP2_(h) + ':' + tm[2], teams: teams.trim(), st: st || stage.trim(), v: v || JAD_DEFV[s], vn: vn,
    status: (txt[5] || '').trim(), result: (txt[6] || '').replace(/^[—-]$/, '').trim()};
}
function semsRows_(html) {
  const tb = (/<tbody[^>]*>([\s\S]*?)<\/tbody>/i.exec(html) || [])[1] || '';
  const out = [];
  tb.split(/<tr\b/i).slice(1).forEach(function (tr) {
    const cells = tr.split(/<td\b/i).slice(1).map(function (td) { return semsLines_(td.replace(/^[^>]*>/, '')); });
    const r = semsRow_(cells);
    if (r) out.push(r);
  });
  return out;
}
function semsFixtures_(jar) {
  const all = [], seen = {};
  for (let page = 1; page <= 8; page++) {
    const r = semsReq_(jar, SEMS_BASE + '/fixtures?perPage=100' + (page > 1 ? '&page=' + page : ''));
    if (semsIsLogin_(r)) throw new Error('Log masuk SURYA26 gagal — semak SEMS_EMAIL dan SEMS_PASSWORD dalam Script Properties.');
    if (r.code >= 400) throw new Error('Halaman Fixtures SURYA26 tidak dapat dibuka (HTTP ' + r.code + ').');
    const rows = semsRows_(r.text);
    let fresh = 0;
    rows.forEach(function (x) { const k = [x.d, x.t, x.s, x.teams, x.st].join('|'); if (!seen[k]) { seen[k] = 1; all.push(x); fresh++; } });
    if (rows.length < 100 || !fresh) break;
  }
  return all;
}
/* id slot tambahan (perlawanan yang tiada dalam Summarised Week) — sama seperti dalam website */
function semsXid_(f) { return ('x' + f.d + '-' + f.t.replace(':', '') + '-' + f.s + '-' + jadSlug_(f.st || String(f.no))).slice(0, 72); }
