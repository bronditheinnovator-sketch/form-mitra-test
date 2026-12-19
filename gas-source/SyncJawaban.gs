/**
 * SyncJawaban.gs – kirim isi tab Jawaban ke database Notion (satu halaman Notion per baris).
 *
 * - Baris yang kolom "Status Notion"-nya sudah OK dilewati, jadi aman dijalankan berulang (tidak membuat duplikat).
 * - Baris yang gagal diberi status "ERROR: ..." dan dicoba lagi di sync berikutnya.
 * - Pemetaan kolom memakai tab Properti dan Pertanyaan (kolom "Kolom Notion" & "Tipe Notion").
 * - Butuh Script Properties NOTION_TOKEN dan NOTION_DB_ID, dan integration harus di-Connect ke database itu.
 * - Jangan menghapus atau mengubah kolom "Status Notion" dan "ID Halaman Notion" di tab Jawaban.
 */

const MAX_MS = 270000; // berhenti sebelum batas 6 menit Apps Script; sisanya dikirim di sync berikutnya

function syncJawaban() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return 'Sync jawaban sedang berjalan, dilewati.';
  try { return syncJawaban_(); } finally { lock.releaseLock(); }
}

function rowToProps_(row, head, schema) {
  const P = schema.props, props = {};
  const get = name => {
    const i = head.indexOf(name);
    const v = i < 0 ? '' : row[i];
    return (v === null || v === undefined) ? '' : String(v).trim();
  };
  const put = (key, v) => { props[P[key].name] = notionValue_(P[key].type, v); };

  put('submission_id', get(P.submission_id.name));
  put('nama', get(P.nama.name));
  put('penilai', get(P.penilai.name));
  put('proyek', get(P.proyek.name));
  put('lokasi', get(P.lokasi.name));
  put('tipe', get(P.tipe.name));
  if (get(P.jenis.name)) put('jenis', get(P.jenis.name));
  put('telp', get(P.telp.name));
  put('catatan', get(P.catatan.name));
  if (P.timestamp) put('timestamp', get('Timestamp')); // opsional: tambah kunci "timestamp" di tab Properti

  (schema.form[get(P.tipe.name)] || []).forEach(q => {
    const v = get(q.id);
    if (v !== '') props[q.id] = notionValue_('rich_text', v);
  });
  return props;
}

function syncJawaban_() {
  getProp_('NOTION_TOKEN', true);
  const dbId = getProp_('NOTION_DB_ID', true);
  const schema = getSchema_(), P = schema.props;
  const t = ensureJawaban_(), sh = t.sh, head = t.head;
  const last = sh.getLastRow();
  if (last < 2) return 'Tab ' + TAB_JAWABAN + ' belum berisi data.';

  const values = sh.getRange(2, 1, last - 1, head.length).getValues();
  const iStatus = head.indexOf(COL_STATUS) + 1, iPage = head.indexOf(COL_PAGE) + 1, iNama = head.indexOf(P.submission_id.name);
  const started = Date.now();
  let ok = 0, fail = 0, skip = 0, tertunda = 0;
  const errors = [];

  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    if (String(row[iStatus - 1]).trim() === 'OK') { skip++; continue; }
    if (!String(row[iNama]).trim()) continue;
    if (Date.now() - started > MAX_MS) { tertunda++; continue; }
    try {
      const page = notion_('post', 'pages', { parent: { database_id: dbId }, properties: rowToProps_(row, head, schema) });
      sh.getRange(r + 2, iStatus).setValue('OK');
      sh.getRange(r + 2, iPage).setValue(page.id);
      ok++;
    } catch (e) {
      sh.getRange(r + 2, iStatus).setValue('ERROR: ' + String(e.message).slice(0, 300));
      if (errors.length < 3) errors.push('baris ' + (r + 2) + ': ' + e.message);
      fail++;
    }
    Utilities.sleep(350); // batas Notion ~3 permintaan/detik
  }

  let out = 'Terkirim: ' + ok + ', gagal: ' + fail + ', sudah terkirim sebelumnya: ' + skip;
  if (tertunda) out += ', tertunda (lanjut di sync berikutnya): ' + tertunda;
  if (errors.length) out += '\n' + errors.join('\n');
  return out;
}

/** Bandingkan kolom yang dibutuhkan (dari tab Properti & Pertanyaan) dengan database Notion tujuan. */
function cekKolomNotion() {
  const db = notion_('get', 'databases/' + getProp_('NOTION_DB_ID', true));
  const have = {};
  Object.keys(db.properties).forEach(k => { have[k] = db.properties[k].type; });

  const schema = getSchema_(), P = schema.props, want = {};
  Object.keys(P).forEach(k => { want[P[k].name] = P[k].type; });
  ['Mandor', 'Vendor'].forEach(t => schema.form[t].forEach(q => { want[q.id] = 'rich_text'; }));

  const issues = [];
  Object.keys(want).forEach(n => {
    if (!(n in have)) issues.push('Kolom "' + n + '" (' + want[n] + ') belum ada di Notion');
    else if (have[n] !== want[n]) issues.push('Kolom "' + n + '": di Notion bertipe ' + have[n] + ', di Sheet ' + want[n] + ' (ubah Tipe Notion di tab Properti/Pertanyaan atau tipe kolom di Notion)');
  });
  return issues.length
    ? 'Perlu diperbaiki:\n- ' + issues.join('\n- ')
    : 'Semua ' + Object.keys(want).length + ' kolom cocok dengan database Notion.';
}

function syncJawabanMenu() {
  const ui = SpreadsheetApp.getUi();
  try { ui.alert('Sync jawaban', syncJawaban(), ui.ButtonSet.OK); }
  catch (e) { ui.alert('Sync jawaban gagal', e.message, ui.ButtonSet.OK); }
}

function cekKolomMenu() {
  const ui = SpreadsheetApp.getUi();
  try { ui.alert('Cek kolom Notion', cekKolomNotion(), ui.ButtonSet.OK); }
  catch (e) { ui.alert('Gagal', e.message, ui.ButtonSet.OK); }
}

// Jadwal otomatis: kirim jawaban baru setiap jam. Jalankan sekali.
function installJawabanTrigger() {
  removeJawabanTrigger();
  ScriptApp.newTrigger('syncJawaban').timeBased().everyHours(1).create();
  return 'Trigger setiap jam untuk syncJawaban dibuat.';
}

function removeJawabanTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncJawaban')
    .forEach(t => ScriptApp.deleteTrigger(t));
}
