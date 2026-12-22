/**
 * Form Penilaian Mitra – backend (Google Apps Script)
 *
 * SETUP:
 * 1. Project Settings > Script Properties, tambah:
 *      NOTION_TOKEN      secret dari Notion integration (dipakai sync mitra/proyek & sync jawaban)
 *      NOTION_DB_ID      ID database Notion tujuan JAWABAN penilaian
 *      SHEET_ID          (opsional) hanya kalau script TIDAK dibuat dari Extensions > Apps Script di Sheet-nya
 *      SHEET_NAME        (opsional) nama tab daftar mitra, default "Mitra"
 *      AUTO_SYNC_NOTION  (opsional) isi "ya" untuk langsung kirim jawaban ke Notion setiap ada submit
 * 2. Jalankan setupSheet() sekali -> membuat tab Mitra, Proyek, Properti, Pertanyaan, Sinkron,
 *    Jawaban (hasil submit), dan Peta Kolom. Setelah pertanyaan/properti diubah, jalankan generateKolom().
 * 3. Form menyimpan jawaban ke tab Jawaban. Jawaban dikirim ke Notion oleh syncJawaban() (SyncJawaban.gs):
 *    dari menu Sheet, trigger terjadwal, atau otomatis kalau AUTO_SYNC_NOTION = ya.
 * 4. Deploy > Web app.
 *
 * Perubahan di Sheet muncul di form maksimal 5 menit (cache). Jalankan clearCache() untuk langsung.
 */

const TAB_PROPERTI = 'Properti';
const TAB_PERTANYAAN = 'Pertanyaan';
const TAB_PROYEK = 'Proyek';
const TAB_JAWABAN = 'Jawaban';
const TAB_PETA = 'Peta Kolom';
const COL_STATUS = 'Status Notion';
const COL_PAGE = 'ID Halaman Notion';

const CONFIG = {
  NOTION_VERSION: '2022-06-28',

  // Pilihan lokasi proyek (dropdown)
  LOKASI: ['Jakarta', 'Bandung'],

  // Baris template yang sudah tersedia di daftar mitra. Semuanya opsional: baris yang nama & telp-nya
  // dikosongkan dilewati. Pakai {} untuk baris kosong tanpa jenis.
  // Tipe/jenis yang sudah diisi di template DIKUNCI di form. Tambahkan locked: false untuk membukanya.
  TEMPLATE_MITRA: [
    { tipe: 'Mandor' },
    { tipe: 'Vendor', jenis: 'Furnitur' },
    { tipe: 'Vendor', jenis: 'Las Besi' },
    { tipe: 'Vendor', jenis: 'Kusen Aluminium' }
  ]
  // Daftar proyek ada di tab "Proyek" di Sheet.
};

// Ambil nilai dari Script Properties. required=true -> error jelas kalau belum diisi.
function getProp_(key, required) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  if (required && !v) throw new Error(key + ' belum diisi di Script Properties.');
  return v ? v.trim() : '';
}

function doGet(e) {
  // Mode API (untuk form yang dihosting di luar Apps Script): ?action=config -> JSON
  if (e && e.parameter && e.parameter.action === 'config') return json_(() => getConfig());
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Form Penilaian Mitra')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

// Mode API: POST {action:'submit', payload:{...}} (Content-Type text/plain agar tidak memicu preflight CORS)
function doPost(e) {
  return json_(() => {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'submit') return submitPenilaian(req.payload);
    throw new Error('Aksi tidak dikenal.');
  });
}

function json_(fn) {
  let out;
  try { out = { ok: true, data: fn() }; }
  catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function getConfig() {
  let mitraRef = [], mitraErr = '';
  try { mitraRef = getMitraRef_(); } catch (e) { mitraErr = e.message; console.error('getMitraRef_: ' + e.message); }
  return {
    jenis: getJenisVendor_(),
    lokasi: CONFIG.LOKASI,
    template: CONFIG.TEMPLATE_MITRA,
    mitraRef: mitraRef,
    mitraErr: mitraErr,
    projects: getProyek_(),
    form: getSchema_().form
  };
}

function clearCache() {
  CacheService.getScriptCache().removeAll(['schema', 'mitraRef', 'proyek', 'jenisVendorRole', 'jenisVendorRoleV2']);
}

/* ---------- Baca Sheet ---------- */

// Script terikat ke Spreadsheet (Extensions > Apps Script) -> pakai Sheet itu. Kalau tidak, pakai SHEET_ID.
function openSpreadsheet_() {
  const id = getProp_('SHEET_ID');
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Spreadsheet tidak ditemukan. Buat script dari Extensions > Apps Script di dalam Sheet, atau isi SHEET_ID.');
  return ss;
}

function openSheet_(name) {
  const sh = openSpreadsheet_().getSheetByName(name);
  if (!sh) throw new Error('Tab "' + name + '" tidak ada di Sheet. Jalankan setupSheet() atau buat tabnya.');
  return sh;
}

// Baris pertama = header (huruf kecil). Return array objek {header: nilai}. Baris kosong dilewati.
function readTab_(name) {
  const rows = openSheet_(name).getDataRange().getDisplayValues();
  const head = rows.shift().map(x => String(x).trim().toLowerCase());
  return rows.filter(r => r.some(x => String(x).trim())).map(r => {
    const o = {};
    head.forEach((k, i) => { if (k) o[k] = String(r[i]).trim(); });
    return o;
  });
}

// Daftar proyek (tab Proyek: Nama Proyek | Lokasi | Status Include).
// Status "Not" menyembunyikan proyek dari form saja; data Sheet/Notion tetap utuh.
// Kosong atau selain "Not" dianggap Include agar proyek lama tetap tampil.
function getProyek_() {
  try {
    const cache = CacheService.getScriptCache();
    const hit = cache.get('proyek');
    if (hit) return JSON.parse(hit);
    const out = readTab_(TAB_PROYEK).map(r => ({
      nama: r['nama proyek'] || r['proyek'] || r['nama'] || '',
      lokasi: r['lokasi'] || '',
      statusInclude: r['status include'] || ''
    })).filter(r => r.nama && String(r.statusInclude).trim().toLowerCase() !== 'not')
      .map(r => ({ nama: r.nama, lokasi: r.lokasi }));
    try { cache.put('proyek', JSON.stringify(out), 60); } catch (e) {}
    return out;
  } catch (e) {
    console.error('getProyek_: ' + e.message);
    return [];
  }
}

// Daftar nama mitra/mandor. Error dilempar ke getConfig (form tetap jalan dengan input nama manual).
function getMitraRef_() {
  try {
    const cache = CacheService.getScriptCache();
    const hit = cache.get('mitraRef');
    if (hit) return JSON.parse(hit);

    const out = readTab_(getProp_('SHEET_NAME') || 'Mitra').map(r => ({
      nama: r['nama'] || r['nama mitra'] || '',
      tipe: r['tipe'] || r['jenis mitra'] || '',
      jenis: r['jenis vendor'] || '',
      lokasi: r['lokasi'] || '',
      telp: r['no telp'] || r['telp'] || r['no hp'] || ''
    })).filter(r => r.nama && r.tipe);
    try { cache.put('mitraRef', JSON.stringify(out), 300); } catch (e) {}
    return out;
  } catch (e) {
    throw e;
  }
}

function normalizeRoleLabel_(value) {
  const acronyms = { ac: 'AC', cctv: 'CCTV', kwh: 'KWH', pln: 'PLN', pvc: 'PVC', pbg: 'PBG', rb: 'RB' };
  return String(value || '').trim().toLocaleLowerCase('id')
    .replace(/(^|[\s(/-])([a-z])/g, (all, sep, ch) => sep + ch.toUpperCase())
    .replace(/\b(ac|cctv|kwh|pln|pvc|pbg|rb)\b/gi, word => acronyms[word.toLowerCase()] || word);
}
function roleLocationFromTitle_(title) {
  const s = String(title || '').trim();
  let m = s.match(/\s+-\s+([^-]+)$/);
  if (!m) m = s.match(/\s+(bdg|jkt|bandung|jakarta)$/i);
  if (!m) return '';
  const raw = String(m[1] || '').trim().toLowerCase();
  if (/^(bdg|bandung)$/.test(raw)) return 'Bandung';
  if (/^(jkt|jakarta)$/.test(raw)) return 'Jakarta';
  return '';
}
function roleDisplayLabel_(title) {
  const s = String(title || '').trim(), loc = roleLocationFromTitle_(s);
  let base = s;
  if (loc) base = base.replace(/\s+-\s+[^-]+$/, '').replace(/\s+(bdg|jkt|bandung|jakarta)$/i, '');
  return normalizeRoleLabel_(base);
}
function getJenisVendor_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('jenisVendorRoleV2');
  if (hit) return JSON.parse(hit);
  const token = getProp_('NOTION_TOKEN', true), databaseId = '406fcff5-17f1-806b-ac3e-ea75d6165f19';
  let results = [], hasMore = true, startCursor = null;
  while (hasMore) {
    const body = { page_size: 100 };
    if (startCursor) body.start_cursor = startCursor;
    const response = UrlFetchApp.fetch('https://api.notion.com/v1/databases/' + databaseId + '/query', {
      method: 'post', contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token, 'Notion-Version': CONFIG.NOTION_VERSION },
      payload: JSON.stringify(body), muteHttpExceptions: true
    });
    const status = response.getResponseCode(), data = JSON.parse(response.getContentText());
    if (status < 200 || status >= 300) throw new Error('Gagal mengambil Role dari Notion (' + status + '): ' + (data.message || response.getContentText()));
    results = results.concat(data.results || []);
    hasMore = !!data.has_more; startCursor = data.next_cursor;
  }
  let roleMap = null;
  try {
    const mitraGroup = readSinkron_().find(g => g.tujuan === 'mitra');
    roleMap = mitraGroup && mitraGroup.maps.find(m => String(m.col).toLowerCase() === 'jenis vendor');
  } catch (e) {}
  const seen = {};
  const roles = results.map(page => {
    const title = page.properties && page.properties.Name && page.properties.Name.title;
    const name = (title || []).map(item => item.plain_text || '').join('').trim();
    if (!name || /^mandor\s+sipil(?:\s|$)/i.test(name) || /^zz\s+test\b/i.test(name)) return null;
    const baseLabel = roleDisplayLabel_(name);
    const label = roleMap ? applyOne_(roleMap, baseLabel) : normalizeRoleLabel_(baseLabel);
    return { id: page.id, name: name, label: label, lokasi: roleLocationFromTitle_(name) };
  }).filter(Boolean).filter(role => {
    if (seen[role.id]) return false;
    seen[role.id] = true; return true;
  }).sort((a, b) => a.label.localeCompare(b.label, 'id') || a.lokasi.localeCompare(b.lokasi, 'id'));
  cache.put('jenisVendorRoleV2', JSON.stringify(roles), 300);
  return roles;
}

const KUNCI = ['submission_id', 'nama', 'penilai', 'proyek', 'lokasi', 'tipe', 'jenis', 'telp', 'catatan'];
// Submission ID menjadi satu-satunya Title. Seluruh properti data lainnya Rich Text.
const TIPE_DEFAULT = { submission_id: 'title', nama: 'rich_text', penilai: 'rich_text', proyek: 'rich_text', lokasi: 'rich_text', tipe: 'rich_text', jenis: 'rich_text', telp: 'rich_text', catatan: 'rich_text' };

function splitOpts_(s) {
  return String(s || '').split(/\n|\|/).map(x => x.trim()).filter(Boolean);
}

function targets_(s) {
  const v = String(s || '').toLowerCase();
  if (!v || v === 'semua' || v === 'all') return ['Mandor', 'Vendor'];
  return ['Mandor', 'Vendor'].filter(t => v.indexOf(t.toLowerCase()) > -1);
}

// Mapping properti (tab Properti) + daftar pertanyaan (tab Pertanyaan).
function getSchema_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('schema');
  if (hit) return JSON.parse(hit);

  const props = {};
  const propRows = readTab_(TAB_PROPERTI);
  propRows.forEach(r => {
    const k = (r['kunci'] || '').toLowerCase();
    if (k && r['kolom notion']) {
      props[k] = { name: r['kolom notion'], type: TIPE_DEFAULT[k] || 'rich_text' };
    }
  });
  const miss = KUNCI.filter(k => !props[k]);
  if (miss.length) {
    const baca = propRows.length ? 'header terbaca [' + Object.keys(propRows[0]).join(', ') + '], ' + propRows.length + ' baris' : 'tidak ada baris data';
    throw new Error('Tab ' + TAB_PROPERTI + ' belum punya kunci: ' + miss.join(', ') + '. Baris 1 harus berisi header "Kunci | Kolom Notion | Tipe Notion". Saat ini: ' + baca + '. Ganti nama/hapus tab itu lalu jalankan setupSheet() lagi.');
  }

  const form = { Mandor: [], Vendor: [] };
  readTab_(TAB_PERTANYAAN).forEach(r => {
    if (!r['kolom notion'] || !r['label']) return;
    const jenis = (r['jenis pertanyaan'] || '').toLowerCase();
    const type = (jenis === 'skala' || jenis === 'scale') ? 'scale' : 'choice';
    const q = {
      id: r['kolom notion'],
      label: r['label'],
      desc: r['deskripsi'] || '',
      type: type,
      hint: r['hint skala'] || '',
      options: type === 'choice' ? splitOpts_(r['opsi']) : [],
      notionType: 'rich_text'
    };
    if (type === 'choice' && !q.options.length) throw new Error('Pertanyaan "' + q.label + '" bertipe pilihan tapi kolom Opsi kosong.');
    targets_(r['tipe mitra']).forEach(t => form[t].push(q));
  });
  if (!form.Mandor.length && !form.Vendor.length) throw new Error('Tab ' + TAB_PERTANYAAN + ' kosong.');

  const out = { props: props, form: form };
  try { cache.put('schema', JSON.stringify(out), 300); } catch (e) {}
  return out;
}

/* ---------- Tab Jawaban + Peta Kolom ---------- */

// Urutan kolom di tab Jawaban (nama kolom = nama properti dari tab Properti / Kolom Notion dari tab Pertanyaan).
function kolomList_() {
  const s = getSchema_(), P = s.props;
  const cols = ['Timestamp', P.submission_id.name, P.penilai.name, P.proyek.name, P.lokasi.name, P.nama.name, P.tipe.name, P.jenis.name, P.telp.name];
  const seen = {};
  cols.forEach(x => { seen[x] = 1; });
  ['Mandor', 'Vendor'].forEach(t => s.form[t].forEach(q => { if (!seen[q.id]) { seen[q.id] = 1; cols.push(q.id); } }));
  [P.catatan.name, COL_STATUS, COL_PAGE].forEach(x => { if (!seen[x]) { seen[x] = 1; cols.push(x); } });
  return cols;
}

// Pastikan tab Jawaban ada dan header-nya memuat semua kolom (kolom baru ditambah di kanan, data lama aman).
function ensureJawaban_() {
  const ss = openSpreadsheet_();
  const sh = ss.getSheetByName(TAB_JAWABAN) || ss.insertSheet(TAB_JAWABAN);
  const last = sh.getLastColumn();
  const head = last ? sh.getRange(1, 1, 1, last).getValues()[0].map(x => String(x).trim()).filter(Boolean) : [];
  kolomList_().forEach(x => { if (head.indexOf(x) < 0) head.push(x); });
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return { sh: sh, head: head };
}

function appendJawaban_(payload, mitra, schema) {
  const P = schema.props;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const t = ensureJawaban_(), sh = t.sh, head = t.head;
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const rows = mitra.map(m => {
      const rec = {};
      rec['Timestamp'] = stamp;
      rec[P.submission_id.name] = 'SUB-' + Utilities.getUuid().toUpperCase();
      rec[P.penilai.name] = payload.penilai;
      rec[P.proyek.name] = payload.proyek;
      rec[P.lokasi.name] = payload.lokasi;
      rec[P.nama.name] = m.nama;
      rec[P.tipe.name] = m.tipe;
      rec[P.jenis.name] = m.tipe === 'Mandor'? 'Mandor Sipil': (m.jenis || '');
      rec[P.telp.name] = m.telp;
      rec[P.catatan.name] = m.catatan || '';
      rec[COL_STATUS] = 'PENDING';
      rec[COL_PAGE] = '';
      (schema.form[m.tipe] || []).forEach(q => {
        const v = (m.skor || {})[q.id];
        if (v === undefined || v === '') return;
        rec[q.id] = v;
      });
      return head.map(h => rec[h] === undefined ? '' : rec[h]);
    });
    const start = sh.getLastRow() + 1;
    const telpCol = head.indexOf(P.telp.name) + 1;
    if (telpCol > 0) sh.getRange(start, telpCol, rows.length, 1).setNumberFormat('@'); // jaga angka 0 di depan nomor telp
    sh.getRange(start, 1, rows.length, head.length).setValues(rows);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Buat/perbarui tab Jawaban (header) dan Peta Kolom (daftar: kolom Sheet <- sumber data form).
 * Jalankan lagi setiap kali tab Properti atau Pertanyaan diubah.
 */
function generateKolom() {
  clearCache();
  const s = getSchema_(), P = s.props;
  const cols = ensureJawaban_().head;

  const info = {};
  info['Timestamp'] = ['Otomatis', 'Semua', 'Waktu pengiriman', 'Teks'];
  info[P.submission_id.name] = ['Otomatis', 'Semua', 'ID unik untuk setiap penilaian mitra', 'Teks (Title Notion)'];
  info[P.penilai.name] = ['Halaman 1', 'Semua', 'Nama Anda', 'Teks'];
  info[P.proyek.name] = ['Halaman 1', 'Semua', 'Nama proyek', 'Teks'];
  info[P.lokasi.name] = ['Halaman 1', 'Semua', 'Lokasi proyek', 'Pilihan'];
  info[P.nama.name] = ['Daftar mitra', 'Semua', 'Nama mitra / mandor', 'Teks'];
  info[P.tipe.name] = ['Daftar mitra', 'Semua', 'Jenis mitra', 'Vendor / Mandor'];
  info[P.jenis.name] = ['Daftar mitra', 'Vendor', 'Jenis vendor', 'Pilihan / custom'];
  info[P.telp.name] = ['Daftar mitra', 'Semua', 'No telp/HP mitra', 'Teks'];
  info[P.catatan.name] = ['Halaman penilaian', 'Semua', 'Catatan lainnya', 'Teks'];
  info[COL_STATUS] = ['Otomatis (sync Notion)', 'Semua', 'OK = sudah terkirim ke Notion; ERROR = gagal, dicoba ulang di sync berikutnya', 'Teks'];
  info[COL_PAGE] = ['Otomatis (sync Notion)', 'Semua', 'ID halaman yang dibuat di Notion', 'Teks'];
  ['Mandor', 'Vendor'].forEach(t => s.form[t].forEach(q => {
    const cur = info[q.id];
    if (cur && cur[0] === 'Halaman penilaian') { if (cur[1].indexOf(t) < 0) cur[1] = 'Mandor, Vendor'; return; }
    info[q.id] = ['Halaman penilaian', t, q.label, q.type === 'scale' ? 'Skala 1-5 / X' : 'Pilihan (' + q.options.length + ' opsi)'];
  }));

  const ss = openSpreadsheet_();
  const peta = ss.getSheetByName(TAB_PETA) || ss.insertSheet(TAB_PETA);
  peta.clear();
  const rows = [['Kolom di tab ' + TAB_JAWABAN, 'Asal data', 'Berlaku untuk', 'Teks di form', 'Tipe jawaban']]
    .concat(cols.map(h => [h].concat(info[h] || ['(kolom tambahan)', '', '', ''])));
  peta.getRange(1, 1, rows.length, 5).setValues(rows).setVerticalAlignment('top');
  peta.getRange(1, 1, 1, 5).setFontWeight('bold');
  peta.setFrozenRows(1);
  return TAB_JAWABAN + ' & ' + TAB_PETA + ': diperbarui (' + cols.length + ' kolom)';
}

/* ---------- Konversi nilai ke format properti Notion ---------- */

function notionValue_(type, v) {
  v = (v === undefined || v === null) ? '' : String(v);
  switch (type) {
    case 'title':        return { title: [{ text: { content: v.slice(0, 2000) } }] };
    case 'select':       return { select: v ? { name: v.replace(/,/g, ' ').slice(0, 100) } : null }; // select Notion tidak boleh koma
    case 'number':       { const n = Number(v); return { number: (v === '' || isNaN(n)) ? null : n }; }
    case 'status':       return { status: v ? { name: v.slice(0, 100) } : null };
    case 'date':         return { date: v ? { start: v.replace(' ', 'T'), time_zone: Session.getScriptTimeZone() } : null };
    case 'phone_number': return { phone_number: v || null };
    default:             return { rich_text: [{ text: { content: v.slice(0, 2000) } }] };
  }
}

/**
 * payload = { penilai, proyek, lokasi, mitra: [{ nama, tipe, jenis, telp, skor:{kolom:jawaban}, catatan, sheetDone? }] }.
 * Setiap baris mitra memperoleh Submission ID unik saat disimpan ke Sheet.
 * Jawaban disimpan ke tab Jawaban. Pengiriman ke Notion dikerjakan syncJawaban() (SyncJawaban.gs).
 * Return { ok: n, failed: [], queued, queueError } — ok berarti sudah tersimpan di Sheet.
 */
function submitPenilaian(payload) {
  if (!payload || !payload.penilai || !payload.proyek || !payload.lokasi || !payload.mitra || !payload.mitra.length) throw new Error('Data belum lengkap.');
  const schema = getSchema_(), baru = payload.mitra.filter(m => !m.sheetDone);
  if (baru.length) appendJawaban_(payload, baru, schema);
  let masterAppendError = '';
  try { appendSubmissionMitraRows_(payload); } catch (e) { masterAppendError = e.message; console.error('Gagal menyiapkan master Mitra: ' + e.message); }
  const autoSync = /^(ya|y|yes|true|1)$/i.test(getProp_('AUTO_SYNC_NOTION'));
  let queued = false, queueError = '';
  if (autoSync) {
    try { ensureSubmissionWorkerTrigger_(); queued = !masterAppendError; if (masterAppendError) queueError = 'Jawaban sudah tersimpan, tetapi antrean master gagal disiapkan: ' + masterAppendError; }
    catch (e) { queueError = 'Jawaban sudah tersimpan, tetapi worker otomatis belum dapat dijadwalkan: ' + e.message; console.error(queueError); }
  } else queueError = 'Jawaban sudah tersimpan, tetapi AUTO_SYNC_NOTION belum aktif.';
  return { ok: payload.mitra.length, failed: [], queued: queued, queueError: queueError };
}

/* ---------- Setup awal: buat tab contoh (tidak menimpa tab yang sudah ada) ---------- */

function setupSheet() {
  const ss = openSpreadsheet_();
  const log = [];
  // must = header wajib (huruf kecil). Tab lama yang formatnya tidak cocok diganti namanya, bukan ditimpa.
  const make = (name, rows, must) => {
    let sh = ss.getSheetByName(name);
    if (sh) {
      const head = sh.getLastRow() ? sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(x => String(x).trim().toLowerCase()) : [];
      if (must.every(k => head.indexOf(k) > -1)) { log.push(name + ': sudah ada, dilewati'); return; }
      if (sh.getLastRow() > 0) {
        let alt = name + ' (lama)', n = 2;
        while (ss.getSheetByName(alt)) alt = name + ' (lama ' + n++ + ')';
        sh.setName(alt);
        log.push(name + ': formatnya tidak cocok, tab lama diganti nama jadi "' + alt + '"');
        sh = null;
      }
    }
    if (!sh) sh = ss.insertSheet(name);
    const w = rows[0].length;
    const range = sh.getRange(1, 1, rows.length, w);
    range.setValues(rows).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP).setVerticalAlignment('top');
    sh.getRange(1, 1, 1, w).setFontWeight('bold');
    sh.setFrozenRows(1);
    log.push(name + ': dibuat');
  };

  make(getProp_('SHEET_NAME') || 'Mitra', [['Nama', 'Tipe', 'Jenis Vendor', 'Lokasi', 'No Telp']], ['nama', 'tipe']);

  make(TAB_PROYEK, [['Nama Proyek', 'Lokasi']], ['nama proyek']);

  make(TAB_PROPERTI, [
    ['Kunci', 'Kolom Notion', 'Tipe Notion', 'Keterangan'],
    ['submission_id', 'Submission ID', 'title', 'ID unik setiap penilaian mitra'],
    ['nama', 'Nama Mitra', 'rich_text', 'Nama mitra / mandor'],
    ['penilai', 'Penilai', 'rich_text', 'Nama pengisi form'],
    ['proyek', 'Proyek', 'rich_text', ''],
    ['lokasi', 'Lokasi Proyek', 'rich_text', ''],
    ['tipe', 'Jenis Mitra', 'rich_text', 'Vendor / Mandor'],
    ['jenis', 'Jenis Vendor', 'rich_text', 'Hanya terisi untuk Vendor'],
    ['telp', 'No Telp', 'rich_text', ''],
    ['catatan', 'Catatan Lainnya', 'rich_text', 'Catatan lainnya']
  ], ['kunci', 'kolom notion']);

  const status = ['Selesai', 'Berhenti (Karena mengundurkan diri)', 'Berhenti (Karena diberhentikan dan secara baik-baik)', 'Berhenti (Kabur/Cara yang tidak Baik - Pelanggaran)'];
  const tidakTahu = 'Tidak Tahu / Ingat';
  const tanggung = ['(1) Sulit Dihubungi; Tidak Bersedia bahkan cenderung menghindar untuk perbaikan', '(2) Harus sering diingatkan dan perbaikan cenderung tidak langsung selesai', '(3) Perlu beberapa kali diingatkan untuk menyelesaikan perbaikan', '(4) Menyelesaikan perbaikan dengan baik dan sesekali perlu diingatkan', '(5) Menyelesaikan perbaikan dengan baik dan memiliki inisiatif', tidakTahu];
  const j = a => a.join('\n');

  make(TAB_PERTANYAAN, [
    ['Tipe Mitra', 'Kolom Notion', 'Label', 'Deskripsi', 'Jenis Pertanyaan', 'Opsi', 'Hint Skala', 'Tipe Notion'],
    ['Semua', 'Status Penyelesaian', 'Status Penyelesaian Proyek', '', 'pilihan', j(status), '', 'select'],
    ['Mandor', 'Ketepatan Waktu', 'Ketepatan Waktu', 'Perbandingan Waktu Selesai pelaksanaan dibanding kontrak', 'pilihan', j(['Lewat durasi >10 hari', 'Lewat durasi < 10 hari', 'Pas: Selesai = Waktu akhir kontrak', 'Lebih Cepat: < 1 bulan dari kontrak', 'Lebih Cepat: > 1 bulan dari kontrak', tidakTahu]), '', 'select'],
    ['Vendor', 'Ketepatan Waktu', 'Ketepatan Waktu', 'Perbandingan Waktu Selesai pelaksanaan dibanding kontrak', 'pilihan', j(['Lewat durasi > 7 hari', 'Lewat durasi: 4 ≤ 7 hari', 'Lewat Durasi: 1 - 3 Hari dari Kontrak', 'Pas: Selesai = Waktu akhir kontrak', 'Lebih Cepat ≤ Seminggu dari Kontrak', tidakTahu]), '', 'select'],
    ['Mandor', 'Rework', 'Rework / Perbaikan', 'Banyaknya perbaikan yang disebabkan oleh kesalahan pekerjaan (Mandor), yang diasumsikan dengan nominal', 'pilihan', j(['Di atas 15 juta', '5 ≤ 15 juta', '2 ≤ 5 juta', '1 ≤ 2 juta', '0 ≤ 1 juta', tidakTahu]), '', 'select'],
    ['Semua', 'Tanggung Jawab', 'Tanggung Jawab', 'Bagaimana tanggung jawab mandor/vendor dalam menyelesaikan perbaikan yang menjadi tanggung jawabnya', 'pilihan', j(tanggung), '', 'select'],
    ['Semua', 'Komunikasi dan Respons', 'Komunikasi dan Respons', 'Bagaimana cara komunikasi dengan tim RB', 'skala', '', '1 = sulit dipahami, sulit memahami Instruksi, slow response; 5 = mudah dipahami ; cepat memahami instruksi, responsif; X = tidak tahu/ingat', 'rich_text'],
    ['Mandor', 'Efisiensi Material', 'Efisiensi Penggunaan Material', 'Seberapa Efisien penggunaan Material dibandingkan dengan kebutuhan Material aktual', 'skala', '', '1 = Boros dan melewati kebutuhan aktual; 3 = Sesuai Kebutuhan; 5 = Hemat, efektif, dan efisien; X = tidak tahu/ingat', 'rich_text'],
    ['Mandor', 'Manajemen Alat', 'Manajemen Penggunaan Alat', 'Cara Mandor mengatur, meyimpan, dan menggunakan alat', 'skala', '', '1 = Jorok, alat sering rusak/hilang; 5 = Apik, dapat menjaga; X = tidak tahu/ingat', 'rich_text'],
    ['Mandor', 'Manajemen Dana', 'Manajemen Pengelolaan Dana', 'Perbandingan pengeluaran RAP dan aktual', 'skala', '', '1 = Selalu kurang, tidak bisa menyimpan, menolak nego; 5 = Lebih, bisa menyimpan, minim nego; X = tidak tahu/ingat', 'rich_text'],
    ['Mandor', 'Kerapihan dan Kualitas', 'Kerapihan dan Kualitas Hasil Pekerjaan', 'Penilaian kerapihan dan kualitas hasil pekerjaan Mandor', 'skala', '', '1 = Buruk (banyak catatan); 5 = Sangat baik (minim catatan); X = tidak tahu/ingat', 'rich_text'],
    ['Vendor', 'Kerapihan dan Kualitas', 'Kerapihan dan Kualitas Hasil Pekerjaan', 'Penilaian kerapihan dan kualitas hasil pekerjaan Vendor', 'skala', '', '1 = Buruk (banyak catatan); 5 = Sangat baik (minim catatan); X = tidak tahu/ingat', 'rich_text']
  ], ['kolom notion', 'label']);

  if (typeof setupSinkron_ === 'function') log.push(setupSinkron_());
  clearCache();
  log.push(generateKolom());
  Logger.log(log.join('\n'));
  return log.join('\n');
}
