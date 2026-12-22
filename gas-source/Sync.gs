/**
 * Sync.gs – tarik data dari database Notion ke tab Mitra & Proyek di Sheet.
 * File ini berdampingan dengan Code.gs (pakai getProp_, readTab_, openSheet_, clearCache dari sana).
 *
 * Pengaturan lewat tab "Sinkron" (dibuat oleh setupSheet / setupSinkron_):
 *   Tujuan | Database ID | Kolom Sheet | Properti Notion | Regex (opsional) | Ganti Nilai (opsional)
 *   - Tujuan: Mitra atau Proyek (tab tujuan).
 *   - Database ID: ID atau URL database Notion. Boleh dikosongkan di baris berikutnya (ikut baris di atasnya).
 *     Satu Tujuan boleh punya beberapa database; hasilnya digabung.
 *   - Kolom Sheet: nama kolom di tab tujuan (Mitra: Nama, Tipe, Jenis Vendor, Lokasi, No Telp; Proyek: Nama Proyek, Lokasi).
 *     Baris pertama tiap database = kolom utama; halaman Notion dengan nilai kosong di kolom ini dilewati.
 *   - Properti Notion: nama properti di Notion. Awali dengan "=" untuk nilai tetap, mis. "=Mandor".
 *   - Regex: opsional, ambil grup pertama, mis. "^(.*?)\s*-" untuk "Furniture - Bdg" -> "Furniture".
 *   - Pisah Baris: isi "ya" pada properti yang berisi banyak nilai (mis. relasi "DB Role Mitra") supaya tiap nilai
 *     jadi baris sendiri. Semua baris pemetaan yang memakai properti yang sama (Tipe, Jenis Vendor, Lokasi) ikut
 *     dipecah per nilai; kolom lain disalin. Satu orang dengan 2 role (2 lokasi / banyak jenis) = 2 baris.
 *   - Filter: isi Kolom Sheet dengan [Filter]. Halaman Notion hanya dipakai kalau nilai Properti Notion cocok dengan
 *     Regex (mis. Status + "^(?!\s*Leads)" = lewati calon). Regex kosong = properti harus terisi.
 *   - Ganti Nilai: opsional, "Bdg=Bandung; Furniture=Furnitur" (cocok seluruh nilai, tidak peduli huruf besar/kecil).
 *     "Mandor Sipil=" (kosong setelah =) mengosongkan nilai. "*=Vendor" = nilai default untuk semua yang tidak cocok
 *     (hanya kalau properti sumbernya ada isinya; kalau sumbernya kosong, hasilnya tetap kosong).
 *
 * Isi tab tujuan di kolom yang dipetakan ditimpa dari Notion (Notion = sumber utama).
 * Kolom lain di tab itu tidak disentuh. Jika query Notion sukses tetapi hasilnya 0 baris,
 * kolom yang dipetakan dikosongkan agar opsi yang dihapus di Notion tidak tertinggal di Sheet.
 * Butuh NOTION_TOKEN, dan integration harus di-"Connect to" ke database sumbernya.
 */

const TAB_SINKRON = 'Sinkron';

function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('Form Mitra')
      .addItem('Sinkron dari Notion', 'syncNotionMenu')
      .addItem('Sync master data ke Notion', 'syncMasterDataMenu')
      .addItem('Kirim jawaban ke Notion', 'syncJawabanMenu')
      .addItem('Cek kolom Notion', 'cekKolomMenu')
      .addItem('Perbarui kolom Jawaban', 'generateKolomMenu')
      .addToUi();
  } catch (e) {}
}

function syncNotionMenu() {
  const ui = SpreadsheetApp.getUi();
  try { ui.alert('Sinkron selesai', syncNotion(), ui.ButtonSet.OK); }
  catch (e) { ui.alert('Sinkron gagal', e.message, ui.ButtonSet.OK); }
}

function generateKolomMenu() {
  const ui = SpreadsheetApp.getUi();
  try { ui.alert('Selesai', generateKolom(), ui.ButtonSet.OK); }
  catch (e) { ui.alert('Gagal', e.message, ui.ButtonSet.OK); }
}

// Jadwal otomatis: setiap 15 menit agar perubahan master Notion cepat masuk ke form.
function installSyncTrigger() {
  removeSyncTrigger();
  ScriptApp.newTrigger('syncNotion').timeBased().everyMinutes(15).create();
  return 'Trigger setiap 15 menit dibuat.';
}

function removeSyncTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncNotion')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function targetTab_(tujuan) {
  return tujuan === 'mitra' ? (getProp_('SHEET_NAME') || 'Mitra') : TAB_PROYEK;
}

function parseDbId_(s) {
  const m = String(s || '').replace(/-/g, '').match(/[0-9a-f]{32}/i);
  return m ? m[0].toLowerCase() : '';
}

function parseGanti_(s) {
  const out = {};
  String(s || '').split(/[;\n]/).forEach(p => {
    const i = p.indexOf('=');
    if (i > 0) out[p.slice(0, i).trim().toLowerCase()] = p.slice(i + 1).trim();
  });
  return out;
}

// Baca tab Sinkron -> daftar sumber { tujuan, dbId, maps:[{col, prop, regex, ganti}] }
function readSinkron_() {
  const groups = [], index = {}, lastDb = {};
  readTab_(TAB_SINKRON).forEach((r, n) => {
    const tujuan = (r['tujuan'] || '').toLowerCase();
    if (tujuan !== 'mitra' && tujuan !== 'proyek') return;
    const raw = r['database id'] || lastDb[tujuan] || '';
    if (r['database id']) lastDb[tujuan] = r['database id'];
    const col = r['kolom sheet'], prop = r['properti notion'];
    if (!col || !prop) return;
    const isFilter = col.toLowerCase() === '[filter]';
    const dbId = parseDbId_(raw);
    if (!dbId) throw new Error('Tab ' + TAB_SINKRON + ' baris ' + (n + 2) + ': Database ID untuk ' + tujuan + ' belum diisi / tidak valid.');
    const regex = r['regex (opsional)'] || r['regex'] || '';
    if (regex) { try { new RegExp(regex); } catch (e) { throw new Error('Tab ' + TAB_SINKRON + ' baris ' + (n + 2) + ': regex tidak valid (' + e.message + ')'); } }
    const key = tujuan + '|' + dbId;
    if (!index[key]) { index[key] = { tujuan: tujuan, dbId: dbId, maps: [], filters: [] }; groups.push(index[key]); }
    if (isFilter) { index[key].filters.push({ prop: prop, regex: regex }); return; }
    const pisah = /^(ya|y|yes|true|1)$/i.test(r['pisah baris (opsional)'] || r['pisah baris'] || r['pisah'] || '');
    index[key].maps.push({ col: col, prop: prop, regex: regex, pisah: pisah, ganti: parseGanti_(r['ganti nilai (opsional)'] || r['ganti nilai'] || '') });
  });
  return groups;
}

function notion_(method, path, body) {
  const opt = {
    method: method, contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + getProp_('NOTION_TOKEN', true), 'Notion-Version': CONFIG.NOTION_VERSION }
  };
  if (body) opt.payload = JSON.stringify(body);
  for (let i = 0; i < 3; i++) {
    const r = UrlFetchApp.fetch('https://api.notion.com/v1/' + path, opt);
    if (r.getResponseCode() === 429) { Utilities.sleep(1500 * (i + 1)); continue; }
    let j = {};
    try { j = JSON.parse(r.getContentText()); } catch (e) {}
    if (r.getResponseCode() !== 200) throw new Error('Notion: ' + (j.message || r.getContentText()));
    return j;
  }
  throw new Error('Notion membatasi permintaan (rate limit). Coba lagi beberapa menit lagi.');
}

function queryAll_(dbId) {
  const out = [];
  let cursor = null;
  do {
    const body = { page_size: 100 };
    if (cursor) body.start_cursor = cursor;
    const res = notion_('post', 'databases/' + dbId + '/query', body);
    res.results.forEach(p => out.push(p));
    cursor = res.has_more ? res.next_cursor : null;
    if (cursor) Utilities.sleep(350);
  } while (cursor);
  return out;
}

function prop_(page, name) {
  const k = Object.keys(page.properties).find(x => x.toLowerCase() === String(name).toLowerCase());
  return k ? page.properties[k] : null;
}

// Nilai properti Notion -> teks biasa
function plain_(p, resolve) {
  if (!p) return '';
  const rt = a => (a || []).map(x => x.plain_text).join('');
  switch (p.type) {
    case 'title': return rt(p.title);
    case 'rich_text': return rt(p.rich_text);
    case 'select': return p.select ? p.select.name : '';
    case 'status': return p.status ? p.status.name : '';
    case 'multi_select': return p.multi_select.map(x => x.name).join(', ');
    case 'phone_number': return p.phone_number || '';
    case 'email': return p.email || '';
    case 'url': return p.url || '';
    case 'number': return p.number === null ? '' : p.number;
    case 'checkbox': return p.checkbox ? 'TRUE' : 'FALSE';
    case 'date': return p.date ? p.date.start : '';
    case 'people': return p.people.map(x => x.name || '').filter(Boolean).join(', ');
    case 'unique_id': return (p.unique_id.prefix ? p.unique_id.prefix + '-' : '') + p.unique_id.number;
    case 'formula': { const f = p.formula; const v = f[f.type]; return f.type === 'date' ? (v ? v.start : '') : (v === null || v === undefined ? '' : v); }
    case 'relation': return p.relation.map(x => resolve(x.id)).filter(Boolean).join(', ');
    case 'rollup': {
      const r = p.rollup;
      if (r.type === 'array') return r.array.map(x => plain_(x, resolve)).filter(x => x !== '').join(', ');
      if (r.type === 'date') return r.date ? r.date.start : '';
      return r[r.type] === null ? '' : r[r.type];
    }
    default: return '';
  }
}

// Properti bertipe relation hanya berisi ID halaman -> ambil judulnya (lebih lambat, dibatasi rate Notion).
function makeResolver_(pages, maps) {
  const ids = {};
  pages.forEach(p => maps.forEach(m => {
    if (m.prop.charAt(0) === '=') return;
    const pr = prop_(p, m.prop);
    if (pr && pr.type === 'relation') pr.relation.forEach(x => { ids[x.id] = 1; });
  }));
  const list = Object.keys(ids), titles = {};
  for (let i = 0; i < list.length; i += 3) {
    const chunk = list.slice(i, i + 3);
    const rs = UrlFetchApp.fetchAll(chunk.map(id => ({
      url: 'https://api.notion.com/v1/pages/' + id, method: 'get', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + getProp_('NOTION_TOKEN', true), 'Notion-Version': CONFIG.NOTION_VERSION }
    })));
    rs.forEach((r, j) => {
      if (r.getResponseCode() !== 200) return;
      const pg = JSON.parse(r.getContentText());
      const k = Object.keys(pg.properties).find(x => pg.properties[x].type === 'title');
      titles[chunk[j]] = k ? plain_(pg.properties[k], () => '') : '';
    });
    if (i + 3 < list.length) Utilities.sleep(1100);
  }
  return id => titles[id] || '';
}

// Terapkan regex + Ganti Nilai pada satu nilai.
function applyOne_(m, v) {
  v = String(v).trim();
  const raw = v;
  if (m.regex && v) {
    const mm = v.match(new RegExp(m.regex, 'i'));
    v = mm ? String(mm[1] !== undefined ? mm[1] : mm[0]).trim() : '';
  }
  if (m.ganti) {
    if (v && m.ganti[v.toLowerCase()] !== undefined) v = m.ganti[v.toLowerCase()];
    else if (raw && m.ganti['*'] !== undefined) v = m.ganti['*']; // default untuk yang tidak cocok
  }
  if (String(m.col || '').trim().toLowerCase() === 'jenis vendor' && v) v = normalizeRoleLabel_(v);
  return v;
}

// Satu halaman Notion -> satu atau beberapa baris (kalau ada kolom "Pisah Baris").

function buildRows_(page, maps, resolve) {
  const isConst = m => m.prop.charAt(0) === '=';
  const src = m => isConst(m) ? m.prop.slice(1) : plain_(prop_(page, m.prop), resolve);
  const splitMap = maps.find(m => m.pisah && !isConst(m));
  const same = m => !!splitMap && !isConst(m) && m.prop.toLowerCase() === splitMap.prop.toLowerCase();

  const base = {};
  maps.forEach(m => {
    if (!same(m)) base[m.col] = applyOne_(m, src(m));
  });

  if (!splitMap) {
    base['ID Halaman Notion Mitra'] = page.id;
    base['ID Halaman Notion Role'] = '';
    return [base];
  }

  const items = String(src(splitMap))
    .split(/\s*[,;\n]\s*/)
    .map(x => x.trim())
    .filter(Boolean);

  const relProp = prop_(page, splitMap.prop);
  const relations = relProp && relProp.type === 'relation' ? relProp.relation : [];

  return items.map(it => {
    const r = Object.assign({}, base);
    maps.forEach(m => {
      if (same(m)) r[m.col] = applyOne_(m, it);
    });

    const rel = relations.find(x => String(resolve(x.id) || '').trim() === it);
    r['ID Halaman Notion Mitra'] = page.id;
    r['ID Halaman Notion Role'] = rel ? rel.id : '';
    return r;
  });
}


// Notion hanya mengirim 25 relasi pertama per properti; ambil sisanya.
function expandRelations_(pages, maps) {
  pages.forEach(p => maps.forEach(m => {
    if (m.prop.charAt(0) === '=') return;
    const pr = prop_(p, m.prop);
    if (!pr || pr.type !== 'relation' || !pr.has_more) return;
    const all = [];
    let cursor = null;
    do {
      const res = notion_('get', 'pages/' + p.id + '/properties/' + pr.id + '?page_size=100' + (cursor ? '&start_cursor=' + cursor : ''));
      (res.results || []).forEach(x => { if (x.relation) all.push({ id: x.relation.id }); });
      cursor = res.has_more ? res.next_cursor : null;
      Utilities.sleep(350);
    } while (cursor);
    pr.relation = all;
  }));
}

function writeTarget_(tujuan, sources) {
  const sh = openSheet_(targetTab_(tujuan));
  const cols = [];
  sources.forEach(s => s.cols.forEach(c => { if (cols.indexOf(c) < 0) cols.push(c); }));

  // Status Include dikelola di Sheet, bukan dari Notion. Pertahankan pilihan
  // proyek yang sudah ada berdasarkan Nama Proyek; proyek baru otomatis Include.
  if (tujuan === 'proyek') {
    const oldLastCol = sh.getLastColumn();
    const oldLastRow = sh.getLastRow();
    const oldHead = oldLastCol ? sh.getRange(1, 1, 1, oldLastCol).getValues()[0].map(x => String(x).trim().toLowerCase()) : [];
    const nameIdx = oldHead.indexOf('nama proyek');
    const statusIdx = oldHead.indexOf('status include');
    const statusByName = {};
    if (nameIdx >= 0 && statusIdx >= 0 && oldLastRow > 1) {
      sh.getRange(2, 1, oldLastRow - 1, oldLastCol).getValues().forEach(row => {
        const name = String(row[nameIdx] || '').trim().toLowerCase();
        if (name) statusByName[name] = String(row[statusIdx] || '').trim() || 'Include';
      });
    }
    if (cols.indexOf('Status Include') < 0) cols.push('Status Include');
    sources.forEach(s => s.rows.forEach(r => {
      const name = String(r['Nama Proyek'] || '').trim().toLowerCase();
      r['Status Include'] = name && statusByName[name] ? statusByName[name] : 'Include';
    }));
  }

  if (tujuan === 'mitra') {
  ['ID Halaman Notion Mitra', 'ID Halaman Notion Role'].forEach(c => {
    if (cols.indexOf(c) < 0) cols.push(c);
  });
  }

  const rows = [], seen = {};
  sources.forEach(s => s.rows.forEach(r => {
    const vals = cols.map(c => r[c] === undefined ? '' : r[c]);
    const key = vals.join('\u0001');
    if (!seen[key]) { seen[key] = 1; rows.push(vals); }
  }));
  const last = sh.getLastColumn();
  const head = last ? sh.getRange(1, 1, 1, last).getValues()[0].map(x => String(x).trim()) : [];
  const find = c => head.findIndex(h => h.toLowerCase() === c.toLowerCase());
  cols.forEach(c => { if (find(c) < 0) head.push(c); });
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const idx = cols.map(c => find(c) + 1);
  const lastRow = sh.getLastRow();
  if (lastRow > 1) idx.forEach(i => sh.getRange(2, i, lastRow - 1, 1).clearContent());
  if (rows.length) idx.forEach((i, k) => {
    const rng = sh.getRange(2, i, rows.length, 1);
    rng.clearDataValidations(); // data dari Notion bisa berisi nilai di luar dropdown lama di Sheet
    rng.setNumberFormat('@'); // simpan sebagai teks (angka 0 di depan no telp tetap)
    rng.setValues(rows.map(r => [r[k]]));
  });
  return rows.length;
}

/** Sinkron semua sumber di tab Sinkron ke tab Mitra & Proyek. Return ringkasan. */
function syncNotion() {
  getProp_('NOTION_TOKEN', true);
  const groups = readSinkron_();
  if (!groups.length) throw new Error('Tab ' + TAB_SINKRON + ' belum berisi pemetaan. Jalankan setupSheet() atau isi tabnya.');

  const byTarget = {}, log = [];
  groups.forEach(g => {
    let pages = queryAll_(g.dbId);
    if (pages.length) {
      g.maps.concat(g.filters).forEach(m => {
        if (m.prop.charAt(0) !== '=' && !prop_(pages[0], m.prop)) {
          throw new Error('Properti "' + m.prop + '" tidak ada di database ' + g.tujuan + '. Properti yang ada: ' + Object.keys(pages[0].properties).join(', '));
        }
      });
    }
    const total = pages.length;
    pages = pages.filter(p => g.filters.every(f => {
      const v = String(plain_(prop_(p, f.prop), () => '')).trim();
      return f.regex ? new RegExp(f.regex, 'i').test(v) : v !== '';
    }));
    expandRelations_(pages, g.maps);
    const resolve = makeResolver_(pages, g.maps);
    const primary = g.maps[0].col;
    const rows = [];
    pages.forEach(p => buildRows_(p, g.maps, resolve).forEach(r => { if (r[primary]) rows.push(r); }));
    (byTarget[g.tujuan] = byTarget[g.tujuan] || []).push({ cols: g.maps.map(m => m.col), rows: rows });
    log.push(g.tujuan + ': ' + rows.length + ' baris dari ' + total + ' halaman Notion' + (total !== pages.length ? ' (' + (total - pages.length) + ' dilewati filter)' : ''));
  });

  Object.keys(byTarget).forEach(t => {
    log.push('-> tab ' + targetTab_(t) + ': ' + writeTarget_(t, byTarget[t]) + ' baris ditulis');
  });
  clearCache();
  return log.join('\n');
}

// Dipanggil dari setupSheet(): buat tab Sinkron berisi contoh (tidak menimpa tab yang sudah ada).
function setupSinkron_() {
  const ss = openSpreadsheet_();
  if (ss.getSheetByName(TAB_SINKRON)) return TAB_SINKRON + ': sudah ada, dilewati';
  const rows = [
    ['Tujuan', 'Database ID', 'Kolom Sheet', 'Properti Notion', 'Regex (opsional)', 'Ganti Nilai (opsional)', 'Pisah Baris (opsional)', 'Keterangan'],
    ['Mitra', 'ISI_ID_ATAU_URL_DB_PERSONIL_MITRA', 'Nama', 'Nama', '', '', '', 'Kolom utama (judul halaman personil)'],
    ['Mitra', '', 'Tipe', 'DB Role Mitra', '^\\s*(Mandor)\\s+Sipil\\b', 'Mandor=Mandor; *=Vendor', 'ya', 'Satu baris per role. Nama role format "Tipe/Jenis - Lokasi". Mandor Sipil -> Mandor, selain itu Vendor'],
    ['Mitra', '', 'Jenis Vendor', 'DB Role Mitra', '^(?!\\s*Mandor\\s+Sipil\\b)\\s*(.+?)(?:\\s*-\\s*[^-]*|\\s+(?:bdg|jkt|bandung|jakarta))?\\s*$', 'Furniture=Furnitur; Kusen Alumunium=Kusen Aluminium', '', 'Bagian sebelum lokasi; kosong untuk Mandor Sipil'],
    ['Mitra', '', 'Lokasi', 'DB Role Mitra', '(?:-|\\s)\\s*(bdg|jkt|bandung|jakarta)\\s*$', 'BDG=Bandung; JKT=Jakarta', '', 'Lokasi di akhir nama role'],
    ['Mitra', '', '[Filter]', 'Status', '^(?!\\s*Leads)', '', '', 'Opsional: lewati Leads (calon). Hapus baris ini kalau semua status mau dipakai'],
    ['Proyek', 'ISI_ID_ATAU_URL_DB_PROYEK', 'Nama Proyek', 'Name', '', '', '', ''],
    ['Proyek', '', 'Lokasi', 'Lokasi', '', 'BDG=Bandung; JKT=Jakarta', '', '']
  ];
  const sh = ss.insertSheet(TAB_SINKRON);
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP).setVerticalAlignment('top');
  sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
  sh.setFrozenRows(1);
  return TAB_SINKRON + ': dibuat (isi Database ID dan nama properti Notion)';
}
