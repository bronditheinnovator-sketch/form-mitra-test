/**
 * Sheet -> Notion Uji RM queue. Safe to retry: Submission ID is the idempotency key.
 */
const MAX_SYNC_JAWABAN_MS = 240000;
const UJI_REL_PERSONIL = 'DB Personil';
const UJI_REL_ROLE = '👥 DB Role Mitra';
const UJI_REL_PROJECT = '🏗️ DB Design/Build Project';

function syncJawaban() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return 'Sync jawaban sedang berjalan, dilewati.';
  try { return syncJawaban_(); } finally { lock.releaseLock(); }
}

function rowToProps_(row, head, schema) {
  const P = schema.props, props = {};
  const get = name => {
    const i = head.indexOf(name), v = i < 0 ? '' : row[i];
    return v == null ? '' : String(v).trim();
  };
  const put = (key, value) => { props[P[key].name] = notionValue_(P[key].type, value); };

  put('submission_id', get(P.submission_id.name));
  put('nama', get(P.nama.name));
  put('penilai', get(P.penilai.name));
  put('proyek', get(P.proyek.name));
  put('lokasi', get(P.lokasi.name));
  put('tipe', get(P.tipe.name));
  if (get(P.jenis.name)) put('jenis', get(P.jenis.name));
  put('telp', get(P.telp.name));
  put('catatan', get(P.catatan.name));
  if (P.timestamp) put('timestamp', get('Timestamp'));

  (schema.form[get(P.tipe.name)] || []).forEach(q => {
    const value = get(q.id);
    if (value !== '') props[q.id] = notionValue_('rich_text', value);
  });
  return props;
}

/** Index ID Personil + Role dari tab Mitra; hanya record berstatus OK yang boleh dipakai. */
function submissionMasterIndex_() {
  const sh = openSheet_(getProp_('SHEET_NAME') || 'Mitra');
  if (sh.getLastRow() < 2) return {};
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(x => String(x).trim());
  const col = {};
  head.forEach((h, i) => { col[masterNorm_(h)] = i; });

  [
    'nama', 'tipe', 'jenis vendor', 'lokasi', 'no telp',
    masterNorm_(MASTER_COL_PERSON_ID), masterNorm_(MASTER_COL_ROLE_ID), masterNorm_(MASTER_COL_SYNC)
  ].forEach(key => {
    if (col[key] === undefined) throw new Error('Kolom master Mitra tidak ditemukan: ' + key);
  });

  const mapJenis = masterMapForMitra_()['jenis vendor'];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getDisplayValues();
  const out = {};
  values.forEach(row => {
    const tipe = String(row[col.tipe] || '').trim();
    const jenisRaw = String(row[col['jenis vendor']] || '').trim();
    const jenis = masterNorm_(tipe) === 'vendor' ? applyOne_(mapJenis, jenisRaw) : '';
    const key = masterSubmissionKey_(row[col.nama], tipe, jenis, row[col.lokasi], row[col['no telp']]);
    if (!String(row[col.nama] || '').trim() || !tipe) return;

    const record = {
      personId: String(row[col[masterNorm_(MASTER_COL_PERSON_ID)]] || '').trim(),
      roleId: String(row[col[masterNorm_(MASTER_COL_ROLE_ID)]] || '').trim(),
      status: String(row[col[masterNorm_(MASTER_COL_SYNC)]] || '').trim()
    };
    if (!out[key] || (record.status === 'OK' && out[key].status !== 'OK')) out[key] = record;
  });
  return out;
}

/** Index halaman proyek berdasarkan judul yang dipakai oleh tab Proyek. */
function submissionProjectIndex_() {
  const out = {};
  queryAll_(MASTER_DB_PROJECT_ID).forEach(page => {
    const title = masterTitle_(page, 'Nama Proyek **');
    if (title && !out[masterNorm_(title)]) out[masterNorm_(title)] = page.id;
  });
  return out;
}

/** Cari Submission ID lebih dulu agar retry setelah timeout tidak membuat halaman duplikat. */
function findSubmissionPage_(dbId, titleProperty, submissionId) {
  const result = notion_('post', 'databases/' + dbId + '/query', {
    page_size: 1,
    filter: { property: titleProperty, title: { equals: submissionId } }
  });
  return result.results && result.results.length ? result.results[0] : null;
}

function syncJawaban_() {
  getProp_('NOTION_TOKEN', true);
  const dbId = getProp_('NOTION_DB_ID', true);
  const schema = getSchema_(), P = schema.props;
  const tab = ensureJawaban_(), sh = tab.sh, head = tab.head;
  const last = sh.getLastRow();
  if (last < 2) return 'Tab ' + TAB_JAWABAN + ' belum berisi data.';

  const values = sh.getRange(2, 1, last - 1, head.length).getDisplayValues();
  const statusCol = head.indexOf(COL_STATUS) + 1;
  const pageCol = head.indexOf(COL_PAGE) + 1;
  const submissionCol = head.indexOf(P.submission_id.name);
  if (statusCol < 1 || pageCol < 1 || submissionCol < 0) {
    throw new Error('Kolom status, page ID, atau Submission ID tidak ditemukan di tab Jawaban.');
  }
  const hasPending = values.some(row =>
    String(row[statusCol - 1] || '').trim() !== 'OK' && String(row[submissionCol] || '').trim()
  );
  if (!hasPending) return 'Tidak ada submission yang menunggu sinkronisasi.';

  const masterIndex = submissionMasterIndex_();
  const projectIndex = submissionProjectIndex_();
  const mapJenis = masterMapForMitra_()['jenis vendor'];
  const started = Date.now();
  let ok = 0, fail = 0, waiting = 0, skipped = 0;
  const errors = [];

  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    if (String(row[statusCol - 1] || '').trim() === 'OK') { skipped++; continue; }
    const submissionId = String(row[submissionCol] || '').trim();
    if (!submissionId) continue;
    if (Date.now() - started > MAX_SYNC_JAWABAN_MS) break;

    const get = name => {
      const i = head.indexOf(name);
      return i < 0 ? '' : String(row[i] || '').trim();
    };
    const tipe = get(P.tipe.name);
    const jenis = masterNorm_(tipe) === 'vendor' ? applyOne_(mapJenis, get(P.jenis.name)) : '';
    const key = masterSubmissionKey_(get(P.nama.name), tipe, jenis, get(P.lokasi.name), get(P.telp.name));
    const master = masterIndex[key];

    if (!master || master.status !== 'OK' || !master.personId || !master.roleId) {
      sh.getRange(r + 2, statusCol).setValue('PENDING: menunggu master Mitra/Role');
      waiting++;
      continue;
    }

    const projectId = projectIndex[masterNorm_(get(P.proyek.name))];
    if (!projectId) {
      const message = 'ERROR: Proyek tidak ditemukan di DB Proyek: ' + get(P.proyek.name);
      sh.getRange(r + 2, statusCol).setValue(message.slice(0, 300));
      fail++;
      if (errors.length < 3) errors.push('baris ' + (r + 2) + ': ' + message);
      continue;
    }

    try {
      sh.getRange(r + 2, statusCol).setValue('PROCESSING');
      const properties = rowToProps_(row, head, schema);
      properties[UJI_REL_PERSONIL] = { relation: [{ id: master.personId }] };
      properties[UJI_REL_ROLE] = { relation: [{ id: master.roleId }] };
      properties[UJI_REL_PROJECT] = { relation: [{ id: projectId }] };

      const existing = findSubmissionPage_(dbId, P.submission_id.name, submissionId);
      const page = existing
        ? notion_('patch', 'pages/' + existing.id, { properties: properties })
        : notion_('post', 'pages', { parent: { database_id: dbId }, properties: properties });

      sh.getRange(r + 2, statusCol).setValue('OK');
      sh.getRange(r + 2, pageCol).setValue(page.id || (existing && existing.id) || '');
      ok++;
    } catch (error) {
      const message = String(error && error.message || error);
      sh.getRange(r + 2, statusCol).setValue('ERROR: ' + message.slice(0, 280));
      fail++;
      if (errors.length < 3) errors.push('baris ' + (r + 2) + ': ' + message);
    }
    Utilities.sleep(350);
  }

  let summary = 'Terkirim/diperbarui: ' + ok + ', gagal: ' + fail +
    ', menunggu master/proyek: ' + waiting + ', sudah OK: ' + skipped;
  if (errors.length) summary += '\n' + errors.join('\n');
  return summary;
}

/** Worker tunggal: proses Role/Personil dahulu, lalu submission Uji RM. */
function processSubmissionQueue() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return 'Worker lain sedang berjalan; proses dilewati.';
  try {
    if (!/^(ya|y|yes|true|1)$/i.test(getProp_('AUTO_SYNC_NOTION'))) return 'AUTO_SYNC_NOTION tidak aktif.';
    let masterResult = '';
    try { masterResult = syncMasterDataToNotion(); }
    catch (error) { masterResult = 'Master sync error: ' + error.message; console.error(masterResult); }
    let answerResult = '';
    try { answerResult = syncJawaban_(); }
    catch (error) { answerResult = 'Submission sync error: ' + error.message; console.error(answerResult); }
    return masterResult + '\n' + answerResult;
  } finally {
    lock.releaseLock();
  }
}

/** Dipanggil otomatis saat submission diterima; hanya satu trigger yang dipertahankan. */
function ensureSubmissionWorkerTrigger_() {
  const all = ScriptApp.getProjectTriggers();
  // Hapus trigger lama per jam; worker baru menjadi satu-satunya jalur otomatis.
  all.filter(t => t.getHandlerFunction() === 'syncJawaban').forEach(t => ScriptApp.deleteTrigger(t));
  const triggers = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'processSubmissionQueue');
  if (!triggers.length) ScriptApp.newTrigger('processSubmissionQueue').timeBased().everyMinutes(1).create();
  else triggers.slice(1).forEach(t => ScriptApp.deleteTrigger(t));
  return 'Worker submission aktif (setiap menit).';
}

function installSubmissionWorkerTrigger() { return ensureSubmissionWorkerTrigger_(); }
function removeSubmissionWorkerTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processSubmissionQueue')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function cekKolomNotion() {
  const db = notion_('get', 'databases/' + getProp_('NOTION_DB_ID', true));
  const have = {};
  Object.keys(db.properties).forEach(key => { have[key] = db.properties[key].type; });
  const schema = getSchema_(), P = schema.props, want = {};
  Object.keys(P).forEach(key => { want[P[key].name] = P[key].type; });
  ['Mandor', 'Vendor'].forEach(type => schema.form[type].forEach(q => { want[q.id] = 'rich_text'; }));
  want[UJI_REL_PERSONIL] = 'relation';
  want[UJI_REL_ROLE] = 'relation';
  want[UJI_REL_PROJECT] = 'relation';

  const issues = [];
  Object.keys(want).forEach(name => {
    if (!(name in have)) issues.push('Kolom "' + name + '" (' + want[name] + ') belum ada di Notion');
    else if (have[name] !== want[name]) issues.push('Kolom "' + name + '": di Notion bertipe ' + have[name] + ', di Sheet ' + want[name]);
  });
  return issues.length
    ? 'Perlu diperbaiki:\n- ' + issues.join('\n- ')
    : 'Semua ' + Object.keys(want).length + ' kolom cocok dengan Notion.';
}

function syncJawabanMenu() {
  const ui = SpreadsheetApp.getUi();
  try { ui.alert('Sync jawaban', syncJawaban(), ui.ButtonSet.OK); }
  catch (error) { ui.alert('Sync jawaban gagal', error.message, ui.ButtonSet.OK); }
}

function cekKolomMenu() {
  const ui = SpreadsheetApp.getUi();
  try { ui.alert('Cek kolom Notion', cekKolomNotion(), ui.ButtonSet.OK); }
  catch (error) { ui.alert('Gagal', error.message, ui.ButtonSet.OK); }
}

// Kompatibilitas untuk menghapus trigger lama per jam jika sebelumnya pernah dipasang.
function removeJawabanTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'syncJawaban').forEach(t => ScriptApp.deleteTrigger(t));
}
