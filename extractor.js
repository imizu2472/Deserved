'use strict';

// ══════════════════════════════════════════════════════
//  STATE
// ══════════════════════════════════════════════════════
let groups          = [];  // Group configurations
let uploadedFiles   = [];  // { id, file, name, size, matchedGroupId }
let processedResults = []; // { fileName, groupId, groupName, colDefs, labels, rows, rawRows, hmap }
let currentExportMode = 'rekap';

// Modal working copy
let editingGrpId = null;
let colRows      = []; // { _id, source, label, type, filterCol, filterOp, filterVal }

// ══════════════════════════════════════════════════════
//  UTILS
// ══════════════════════════════════════════════════════
const uid  = () => Math.random().toString(36).slice(2, 9);
const qs   = s  => document.querySelector(s);
const qsa  = s  => document.querySelectorAll(s);

function toNum(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  const n = parseFloat(String(v).replace(/[,\s]/g, ''));
  return isNaN(n) ? 0 : n;
}

function escHtml(s) {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function numFmt(n) {
  if (typeof n !== 'number') return n;
  return n.toLocaleString('id-ID');
}

// ══════════════════════════════════════════════════════
//  FILTER EVALUATION
// ══════════════════════════════════════════════════════
function passFilter(rawRow, col, hmap) {
  const fi = hmap[col.filterCol];
  if (fi === undefined || fi === null) return false;

  const cellVal   = rawRow[fi];
  const numCell   = toNum(cellVal);
  const numFilter = toNum(col.filterVal);
  const isNumComp = !isNaN(numCell) && !isNaN(numFilter) &&
                    !(String(cellVal).trim() === '' && col.filterVal !== '');

  if (isNumComp) {
    switch (col.filterOp) {
      case '=' : return numCell === numFilter;
      case '!=': return numCell !== numFilter;
      case '>' : return numCell >  numFilter;
      case '<' : return numCell <  numFilter;
      case '>=': return numCell >= numFilter;
      case '<=': return numCell <= numFilter;
    }
  }
  // String comparison fallback
  const s1 = String(cellVal  ?? '').trim().toLowerCase();
  const s2 = String(col.filterVal ?? '').trim().toLowerCase();
  switch (col.filterOp) {
    case '=' : return s1 === s2;
    case '!=': return s1 !== s2;
    default  : return false;
  }
}

// ══════════════════════════════════════════════════════
//  GROUP CONFIG  (localStorage)
// ══════════════════════════════════════════════════════
const LS_KEY = 'extractor_groups_v1';

function loadGroups() {
  try { groups = JSON.parse(localStorage.getItem(LS_KEY) || '[]'); }
  catch { groups = []; }
}

function saveGroups() {
  localStorage.setItem(LS_KEY, JSON.stringify(groups));
}

function addGroup(data) {
  data.id = uid();
  groups.push(data);
  saveGroups();
  afterGroupChange();
  toast(`Grup "${data.name}" ditambahkan`, 'success');
}

function updateGroup(id, data) {
  const i = groups.findIndex(g => g.id === id);
  if (i < 0) return;
  groups[i] = { ...groups[i], ...data };
  saveGroups();
  afterGroupChange();
  toast(`Grup "${data.name}" diperbarui`, 'success');
}

function deleteGroup(id) {
  const g = groups.find(g => g.id === id);
  if (!g || !confirm(`Hapus grup "${g.name}"? Tindakan ini tidak dapat dibatalkan.`)) return;
  groups = groups.filter(g => g.id !== id);
  saveGroups();
  afterGroupChange();
  toast('Grup dihapus', 'info');
}

function afterGroupChange() {
  renderGroupList();
  updateSidebarStats();
  updateProcessGrpStatus();
}

// ── Import / Export Config ──────────────────────────
function exportGroupConfig() {
  if (!groups.length) { toast('Tidak ada grup untuk diexport', 'warn'); return; }
  const json = JSON.stringify(groups, null, 2);
  const blob = new Blob([json], { type: 'application/json' });
  const url  = URL.createObjectURL(blob);
  const a    = Object.assign(document.createElement('a'), { href: url, download: 'extractor_config.json' });
  a.click();
  URL.revokeObjectURL(url);
  toast('Config berhasil diexport', 'success');
}

// ── Download Config Template (Excel) ───────────────
function downloadConfigTemplate() {
  const wb = XLSX.utils.book_new();

  // ── Sheet 1: Config (isian) ──────────────────────
  const headers = [
    'Nama Grup', 'Kata Kunci', 'Baris Header',
    'Header di Excel', 'Label Output', 'Tipe',
    'Kolom Filter', 'Operator Filter', 'Nilai Filter'
  ];

  // 2 contoh grup
  const examples = [
    // Grup API
    ['API', 'api, laporan_api, _api_', 3, 'Detail Produk', 'Detail Produk', 'text',         '',     '',  ''],
    ['API', 'api, laporan_api, _api_', 3, 'Qty',           'Qty',           'sum',          '',     '',  ''],
    ['API', 'api, laporan_api, _api_', 3, 'Discount',      'Discount',      'sum',          '',     '',  ''],
    ['API', 'api, laporan_api, _api_', 3, 'Nett',          'Nett',          'sum',          '',     '',  ''],
    ['API', 'api, laporan_api, _api_', 3, 'Qty',           'Total Bonus',   'filtered_sum', 'Nett', '=', '0'],
    // Grup GMS
    ['GMS', 'gms, laporan_gms',        2, 'NAMA BARANG',   'Detail Produk', 'text',         '',     '',  ''],
    ['GMS', 'gms, laporan_gms',        2, 'JUMLAH',        'Qty',           'sum',          '',     '',  ''],
    ['GMS', 'gms, laporan_gms',        2, 'DISC',          'Discount',      'sum',          '',     '',  ''],
    ['GMS', 'gms, laporan_gms',        2, 'BERSIH',        'Nett',          'sum',          '',     '',  ''],
  ];

  const cfgData = [headers, ...examples];
  const wsCfg  = XLSX.utils.aoa_to_sheet(cfgData);
  wsCfg['!cols'] = [
    {wch:14}, {wch:26}, {wch:14},
    {wch:22}, {wch:18}, {wch:18},
    {wch:16}, {wch:16}, {wch:13}
  ];
  XLSX.utils.book_append_sheet(wb, wsCfg, 'Config');

  // ── Sheet 2: Petunjuk ────────────────────────────
  const petunjuk = [
    ['PETUNJUK PENGISIAN TEMPLATE'],
    [''],
    ['PENTING: Hapus baris contoh (API & GMS) sebelum import. Isi dengan data Anda sendiri.'],
    [''],
    ['Kolom', 'Keterangan', 'Contoh Isi'],
    ['Nama Grup',       'Nama grup/tipe file. Satu grup bisa banyak baris (satu baris = satu kolom)', 'API'],
    ['Kata Kunci',      'Kata kunci nama file (pisah koma). File dicocokkan jika mengandung salah satu kunci', 'api, laporan_api'],
    ['Baris Header',   'Nomor baris yang jadi judul/header kolom di file Excel data Anda (angka)', '3'],
    ['Header di Excel','Nama kolom PERSIS seperti di file Excel data Anda (huruf besar/kecil harus sama)', 'Detail Produk'],
    ['Label Output',   'Nama kolom yang muncul di hasil export (bebas diisi)', 'Detail Produk'],
    ['Tipe',           'Pilih salah satu: text | sum | filtered_sum', 'sum'],
    ['',               '  text = teks biasa, tidak dijumlah (contoh: Nama Produk)', ''],
    ['',               '  sum = dijumlahkan (SUM biasa)', ''],
    ['',               '  filtered_sum = dijumlah hanya untuk baris yang memenuhi kondisi filter', ''],
    ['Kolom Filter',   'ISI HANYA jika Tipe = filtered_sum. Nama kolom di Excel yang jadi kondisi', 'Nett'],
    ['Operator Filter','ISI HANYA jika Tipe = filtered_sum. Pilih: = | != | > | < | >= | <=', '='],
    ['Nilai Filter',   'ISI HANYA jika Tipe = filtered_sum. Nilai yang dibandingkan', '0'],
    [''],
    ['CATATAN PENTING:'],
    ['- Kata Kunci bisa diisi lebih dari satu, pisah dengan koma'],
    ['- Satu grup = banyak baris. Kolom Nama Grup, Kata Kunci, Baris Header harus sama di setiap baris grup yang sama'],
    ['- Jika Tipe = filtered_sum, contoh: jumlahkan Qty hanya untuk baris di mana Nett = 0 (barang bonus)'],
    ['- Header di Excel HARUS persis sama dengan nama kolom di file data (termasuk spasi & huruf kapital)'],
  ];
  const wsPetunjuk = XLSX.utils.aoa_to_sheet(petunjuk);
  wsPetunjuk['!cols'] = [{wch:18}, {wch:65}, {wch:25}];
  XLSX.utils.book_append_sheet(wb, wsPetunjuk, 'Petunjuk');

  XLSX.writeFile(wb, 'extractor_config_TEMPLATE.xlsx');
  toast('📋 Template Excel berhasil didownload! Buka file, isi sheet "Config", lalu Import Excel.', 'success');
}

// ── Import Config: auto-detect xlsx vs json ────────
function importGroupConfig() {
  const input = Object.assign(document.createElement('input'), {
    type: 'file',
    accept: '.xlsx,.xls,.json'
  });
  input.onchange = e => {
    const file = e.target.files[0];
    if (!file) return;
    if (/\.json$/i.test(file.name)) {
      _importJson(file);
    } else {
      _importExcel(file);
    }
  };
  input.click();
}

function _importJson(file) {
  const reader = new FileReader();
  reader.onload = ev => {
    try {
      const data = JSON.parse(ev.target.result);
      if (!Array.isArray(data)) throw new Error('format tidak valid');
      if (groups.length && !confirm(`Import akan menggantikan ${groups.length} grup yang ada. Lanjutkan?`)) return;
      groups = data.map(g => ({ ...g, id: g.id || uid() }));
      saveGroups(); afterGroupChange();
      toast(`✓ ${groups.length} grup diimport dari JSON`, 'success');
    } catch { toast('File JSON tidak valid', 'error'); }
  };
  reader.readAsText(file);
}

function _importExcel(file) {
  const reader = new FileReader();
  reader.onload = ev => {
    try {
      const wb  = XLSX.read(ev.target.result, { type: 'array' });

      // Cari sheet bernama 'Config' atau ambil sheet pertama
      const sheetName = wb.SheetNames.includes('Config')
        ? 'Config'
        : wb.SheetNames[0];
      const ws  = wb.Sheets[sheetName];
      const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

      if (!raw.length) { toast('Sheet Config kosong', 'error'); return; }

      // Cari baris header (baris yang mengandung "Nama Grup" atau "nama grup")
      let hIdx = -1;
      const REQUIRED_COLS = ['nama grup', 'header di excel', 'label output', 'tipe'];
      for (let i = 0; i < Math.min(10, raw.length); i++) {
        const cells = raw[i].map(c => String(c).trim().toLowerCase());
        if (REQUIRED_COLS.every(r => cells.some(c => c.includes(r.split(' ')[0])))) {
          hIdx = i; break;
        }
      }
      // Fallback: cari baris yang punya minimal 'nama grup'
      if (hIdx < 0) {
        for (let i = 0; i < Math.min(10, raw.length); i++) {
          if (raw[i].map(c => String(c).toLowerCase()).some(c => c.includes('nama grup'))) {
            hIdx = i; break;
          }
        }
      }
      if (hIdx < 0) { toast('Header kolom tidak ditemukan. Pastikan ada kolom "Nama Grup" di sheet Config.', 'error'); return; }

      // Buat mapping: nama header (lowercase, trim) → index kolom
      const headers = raw[hIdx].map(c => String(c).trim().toLowerCase());
      const col = {}; // shorthand map
      const COL_ALIASES = {
        'nama grup'       : ['nama grup', 'namagrup', 'grup', 'group name'],
        'kata kunci'      : ['kata kunci', 'katakunci', 'keyword', 'keywords', 'kata_kunci'],
        'baris header'    : ['baris header', 'barisheader', 'header row', 'headerrow', 'baris_header'],
        'header di excel' : ['header di excel', 'header excel', 'source', 'header_di_excel'],
        'label output'    : ['label output', 'label', 'output', 'label_output'],
        'tipe'            : ['tipe', 'type', 'agregasi'],
        'kolom filter'    : ['kolom filter', 'filter col', 'filtercol', 'kolom_filter'],
        'operator filter' : ['operator filter', 'operator', 'op', 'filterop', 'operator_filter'],
        'nilai filter'    : ['nilai filter', 'filter value', 'filterval', 'nilai_filter'],
      };
      for (const [key, aliases] of Object.entries(COL_ALIASES)) {
        const idx = headers.findIndex(h => aliases.some(a => h.includes(a.split(' ')[0]) && h.length < 30));
        if (idx >= 0) col[key] = idx;
      }

      if (col['nama grup'] === undefined || col['header di excel'] === undefined) {
        toast('Kolom wajib tidak ditemukan ("Nama Grup" atau "Header di Excel"). Cek format template.', 'error');
        return;
      }

      // Parse data rows (skip baris kosong di kolom Nama Grup)
      const dataRows = raw.slice(hIdx + 1).filter(r => {
        const val = String(r[col['nama grup']] ?? '').trim();
        return val !== '' && val.toLowerCase() !== 'nama grup';
      });

      if (!dataRows.length) { toast('Tidak ada baris data grup. Pastikan sudah dihapus baris contoh jika ada.', 'warn'); return; }

      // Build grup map
      const groupMap = new Map();
      for (const row of dataRows) {
        const get = key => String(row[col[key]] ?? '').trim();
        const namaGrup = get('nama grup');
        if (!namaGrup) continue;

        if (!groupMap.has(namaGrup)) {
          const kwStr = col['kata kunci'] !== undefined ? get('kata kunci') : '';
          const kws   = kwStr ? kwStr.split(',').map(k => k.trim()).filter(Boolean) : [];
          const hr    = col['baris header'] !== undefined ? (parseInt(get('baris header')) || 1) : 1;
          groupMap.set(namaGrup, { name: namaGrup, keywords: kws, headerRow: hr, columns: [] });
        }

        const grp    = groupMap.get(namaGrup);
        const rawType = (col['tipe'] !== undefined ? get('tipe') : 'sum').toLowerCase().trim();
        let type = 'sum';
        if (['text','teks','teks (tidak dijumlah)'].includes(rawType)) type = 'text';
        else if (['filtered_sum','jumlah terfilter'].includes(rawType)) type = 'filtered_sum';

        const colDef = {
          source : col['header di excel'] !== undefined ? get('header di excel') : '',
          label  : col['label output']    !== undefined ? get('label output')    : '',
          type,
        };
        if (type === 'filtered_sum') {
          colDef.filterCol = col['kolom filter']    !== undefined ? get('kolom filter')    : '';
          colDef.filterOp  = col['operator filter'] !== undefined ? get('operator filter') : '=';
          colDef.filterVal = col['nilai filter']    !== undefined ? get('nilai filter')    : '0';
        }

        if (colDef.source || colDef.label) grp.columns.push(colDef);
      }

      const newGroups = Array.from(groupMap.values()).map(g => ({ ...g, id: uid() }));
      if (!newGroups.length) { toast('Tidak ada grup valid ditemukan', 'warn'); return; }

      if (groups.length && !confirm(`Import akan menggantikan ${groups.length} grup yang ada dengan ${newGroups.length} grup baru dari Excel. Lanjutkan?`)) return;

      groups = newGroups;
      saveGroups(); afterGroupChange();
      toast(`✓ ${newGroups.length} grup berhasil diimport dari Excel (sheet: ${sheetName})`, 'success');

    } catch (e) {
      toast(`Error membaca file Excel: ${e.message}`, 'error');
      console.error(e);
    }
  };
  reader.readAsArrayBuffer(file);
}


// ══════════════════════════════════════════════════════
//  FILE MATCHING
// ══════════════════════════════════════════════════════
function matchFileToGroup(filename) {
  // Strip extension for matching
  const lower = filename.toLowerCase().replace(/\.(xlsx|xls|xlsm|xlsb)$/i, '');
  for (const g of groups) {
    const kws = (g.keywords || []).map(k => k.trim().toLowerCase()).filter(Boolean);
    for (const kw of kws) {
      if (kw && lower.includes(kw)) return g;
    }
  }
  return null;
}

// ══════════════════════════════════════════════════════
//  FILE UPLOAD
// ══════════════════════════════════════════════════════
function initDropzone() {
  const dz = document.getElementById('fileDropzone');
  const fi = document.getElementById('fileInput');

  dz.addEventListener('click', () => fi.click());
  dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('drag-over'); });
  dz.addEventListener('dragleave', e => { if (!dz.contains(e.relatedTarget)) dz.classList.remove('drag-over'); });
  dz.addEventListener('drop', e => {
    e.preventDefault(); dz.classList.remove('drag-over');
    addFiles(Array.from(e.dataTransfer.files));
  });
  fi.addEventListener('change', e => { addFiles(Array.from(e.target.files)); fi.value = ''; });
}

function addFiles(files) {
  if (!groups.length) {
    toast('Belum ada grup. Buat grup terlebih dahulu di halaman Kelola Grup.', 'warn');
    showSection('groups');
    return;
  }
  const valid = files.filter(f => /\.(xlsx|xls|xlsm|xlsb)$/i.test(f.name));
  if (!valid.length) { toast('Tidak ada file Excel yang valid (.xlsx/.xls)', 'warn'); return; }

  let added = 0;
  valid.forEach(f => {
    if (uploadedFiles.some(u => u.name === f.name)) return; // skip duplicate
    const g = matchFileToGroup(f.name);
    uploadedFiles.push({ id: uid(), file: f, name: f.name, size: f.size, matchedGroupId: g ? g.id : null });
    added++;
  });

  if (added === 0) { toast('File sudah ada di daftar', 'info'); return; }
  renderFileList();
  toast(`${added} file ditambahkan`, 'success');
}

function removeFile(id) {
  uploadedFiles = uploadedFiles.filter(f => f.id !== id);
  renderFileList();
}

function clearFiles() {
  if (uploadedFiles.length && !confirm('Hapus semua file dari daftar?')) return;
  uploadedFiles   = [];
  processedResults = [];
  renderFileList();
  document.getElementById('exportSection').classList.add('hidden');
  document.getElementById('exportEmpty').classList.remove('hidden');
}

function setFileGroup(fid, gid) {
  const f = uploadedFiles.find(f => f.id === fid);
  if (f) { f.matchedGroupId = gid || null; renderFileList(); }
}

// ══════════════════════════════════════════════════════
//  EXCEL PARSING
// ══════════════════════════════════════════════════════
async function parseOneFile(fObj) {
  const g = groups.find(g => g.id === fObj.matchedGroupId);
  if (!g) return { error: 'Grup tidak ditemukan' };

  let buf;
  try { buf = await fObj.file.arrayBuffer(); }
  catch (e) { return { error: `Tidak bisa membaca file: ${e.message}` }; }

  let wb;
  try { wb = XLSX.read(buf, { type: 'array', cellDates: false, raw: true }); }
  catch (e) { return { error: `Format file tidak valid: ${e.message}` }; }

  if (!wb.SheetNames.length) return { error: 'File tidak memiliki sheet' };

  const ws  = wb.Sheets[wb.SheetNames[0]];
  const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });

  const hIdx = Math.max(0, (parseInt(g.headerRow) || 1) - 1);
  if (hIdx >= raw.length) return { error: `Baris header ${g.headerRow} melebihi jumlah baris file (${raw.length})` };

  const headers = raw[hIdx].map(h => String(h ?? '').trim());
  const hmap    = {};
  headers.forEach((h, i) => { if (h) hmap[h] = i; });

  // Warn about unmapped source columns
  const missing = (g.columns || [])
    .filter(c => c.source && hmap[c.source] === undefined && c.type !== 'filtered_sum')
    .map(c => c.source);
  if (missing.length) {
    console.warn(`[${fObj.name}] Kolom tidak ditemukan di Excel: ${missing.join(', ')}`);
  }

  // Filter out completely empty rows (skip subtotal-only artifacts)
  const rawRows = raw.slice(hIdx + 1).filter(r =>
    r.some(c => c !== '' && c !== null && c !== undefined)
  );

  const colDefs = g.columns || [];
  const labels  = colDefs.map(c => c.label);

  const rows = rawRows.map(r =>
    colDefs.map(col => {
      const i = hmap[col.source];
      return i !== undefined ? r[i] : '';
    })
  );

  return {
    fileName  : fObj.name,
    groupId   : g.id,
    groupName : g.name,
    colDefs,
    labels,
    rows,
    rawRows,
    hmap,
    headerRow : g.headerRow,
    missingCols: missing
  };
}

// ══════════════════════════════════════════════════════
//  PROCESS ALL FILES
// ══════════════════════════════════════════════════════
async function processAll() {
  const toProcess = uploadedFiles.filter(f => f.matchedGroupId);
  if (!toProcess.length) {
    toast('Tidak ada file yang siap diproses. Pastikan setiap file sudah dipilih grupnya.', 'warn');
    return;
  }

  const btn      = document.getElementById('processBtn');
  const progWrap = document.getElementById('progWrap');
  const progBar  = document.getElementById('progBar');
  const progTxt  = document.getElementById('progTxt');

  btn.disabled = true;
  btn.textContent = 'Memproses...';
  progWrap.classList.remove('hidden');
  processedResults = [];

  for (let i = 0; i < toProcess.length; i++) {
    const fObj = toProcess[i];
    const pct  = Math.round(((i + 1) / toProcess.length) * 100);
    progTxt.textContent = `(${i + 1}/${toProcess.length}) ${fObj.name}`;
    progBar.style.width = pct + '%';

    try {
      const result = await parseOneFile(fObj);
      if (result.error) {
        toast(`⚠ ${fObj.name}: ${result.error}`, 'warn');
      } else {
        if (result.missingCols?.length) {
          toast(`ℹ ${fObj.name}: kolom tidak ditemukan — ${result.missingCols.join(', ')}`, 'info');
        }
        processedResults.push(result);
      }
    } catch (e) {
      toast(`✗ Gagal membaca ${fObj.name}: ${e.message}`, 'error');
    }

    // Allow UI to update
    await new Promise(r => setTimeout(r, 20));
  }

  progWrap.classList.add('hidden');
  progBar.style.width = '0';
  btn.disabled = false;
  btn.textContent = 'Proses File';

  if (!processedResults.length) {
    toast('Tidak ada data yang berhasil diekstrak', 'error');
    return;
  }

  toast(`✓ ${processedResults.length} file berhasil diproses`, 'success');
  renderExportSection();
  showSection('export');
}

// ══════════════════════════════════════════════════════
//  AGGREGATION
// ══════════════════════════════════════════════════════
function computeRekap(result) {
  const { fileName, groupName, colDefs, rows, rawRows, hmap } = result;
  const out = { 'Nama File': fileName, 'Grup': groupName };

  colDefs.forEach((col, i) => {
    switch (col.type) {
      case 'text':
        out[col.label] = '-';
        break;

      case 'sum':
        out[col.label] = rows.reduce((s, r) => s + toNum(r[i]), 0);
        break;

      case 'filtered_sum': {
        const si = hmap[col.source];
        if (si === undefined) { out[col.label] = 0; break; }
        out[col.label] = rawRows.reduce((s, rr) => {
          return passFilter(rr, col, hmap) ? s + toNum(rr[si]) : s;
        }, 0);
        break;
      }

      default:
        out[col.label] = rows.reduce((s, r) => s + toNum(r[i]), 0);
    }
  });

  return out;
}

function getRincianRows(result) {
  const { fileName, groupName, labels, rows } = result;
  return rows.map(r => {
    const obj = { 'Nama File': fileName, 'Grup': groupName };
    labels.forEach((lbl, i) => { obj[lbl] = r[i]; });
    return obj;
  });
}

// ══════════════════════════════════════════════════════
//  EXPORT XLSX
// ══════════════════════════════════════════════════════
function doExport(mode) {
  if (!processedResults.length) { toast('Belum ada data untuk dieksport', 'warn'); return; }

  const wb   = XLSX.utils.book_new();
  const date = new Date().toISOString().slice(0, 10);

  if (mode === 'rekap') {
    // Collect all unique labels in order of appearance
    const allLabels = ['Nama File', 'Grup'];
    processedResults.forEach(r =>
      r.labels.forEach(l => { if (!allLabels.includes(l)) allLabels.push(l); })
    );

    const rekapRows = processedResults.map(r => {
      const rek = computeRekap(r);
      const row = {};
      allLabels.forEach(l => { row[l] = rek[l] !== undefined ? rek[l] : ''; });
      return row;
    });

    // Add total row if more than 1 file
    if (rekapRows.length > 1) {
      const total = { 'Nama File': 'TOTAL', 'Grup': '' };
      allLabels.slice(2).forEach(l => {
        const sum = rekapRows.reduce((s, r) => s + (typeof r[l] === 'number' ? r[l] : 0), 0);
        total[l] = sum;
      });
      rekapRows.push(total);
    }

    const ws = XLSX.utils.json_to_sheet(rekapRows, { header: allLabels });
    applySheetStyle(ws);
    XLSX.utils.book_append_sheet(wb, ws, 'Rekap');

  } else { // rincian — separate sheet per group
    const byGroup = {};
    processedResults.forEach(r => {
      if (!byGroup[r.groupName]) byGroup[r.groupName] = [];
      byGroup[r.groupName].push(r);
    });

    Object.entries(byGroup).forEach(([gName, results]) => {
      const allLabels = ['Nama File', 'Grup', ...results[0].labels];
      const allRows   = results.flatMap(getRincianRows);
      if (!allRows.length) return;
      const ws = XLSX.utils.json_to_sheet(allRows, { header: allLabels });
      applySheetStyle(ws);
      XLSX.utils.book_append_sheet(wb, ws, gName.slice(0, 31));
    });

    if (!wb.SheetNames.length) { toast('Tidak ada data rincian', 'warn'); return; }
  }

  const fn = `ekstraksi_${mode}_${date}.xlsx`;
  XLSX.writeFile(wb, fn);
  toast(`📥 Download ${fn} dimulai`, 'success');
}

function applySheetStyle(ws) {
  const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
  const wscols = [];
  for (let c = range.s.c; c <= range.e.c; c++) wscols.push({ wch: 22 });
  ws['!cols'] = wscols;
}

// ══════════════════════════════════════════════════════
//  RENDER: GROUP LIST
// ══════════════════════════════════════════════════════
const TYPE_LABEL = { text: 'Teks', sum: 'Jumlah', filtered_sum: 'Jumlah Terfilter' };

function renderGroupList() {
  const el  = document.getElementById('groupList');
  const cnt = document.getElementById('grpCountBadge');
  cnt.textContent = `${groups.length} grup`;

  if (!groups.length) {
    el.innerHTML = `
      <div class="empty-state">
        <svg viewBox="0 0 24 24" fill="none" style="width:64px;height:64px">
          <path d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/>
        </svg>
        <p>Belum ada grup. Tambahkan grup untuk mulai mengkonfigurasi kolom yang akan diekstrak dari file Excel Anda.</p>
        <button class="btn btn-primary" onclick="showGroupModal()">+ Tambah Grup Pertama</button>
      </div>`;
    return;
  }

  el.innerHTML = groups.map(g => {
    const cols = g.columns || [];
    const filterCols = cols.filter(c => c.type === 'filtered_sum').length;
    return `
      <div class="grp-card">
        <div class="grp-card-top">
          <div style="display:flex;align-items:center;gap:14px;min-width:0">
            <div class="grp-icon">${escHtml((g.name || '?').slice(0, 3).toUpperCase())}</div>
            <div style="min-width:0">
              <div class="grp-name">${escHtml(g.name)}</div>
              <div class="grp-meta">
                Baris Header: <strong>${g.headerRow || 1}</strong> &nbsp;·&nbsp;
                <strong>${cols.length}</strong> kolom${filterCols ? ` <span style="color:#fbbf24">(${filterCols} filter)</span>` : ''}
                &nbsp;·&nbsp;
                ${(g.keywords || []).map(k => `<span class="kw-chip">${escHtml(k)}</span>`).join(' ')}
              </div>
            </div>
          </div>
          <div style="display:flex;gap:8px;flex-shrink:0">
            <button class="btn btn-outline btn-sm" onclick="showGroupModal('${g.id}')">
              <svg viewBox="0 0 24 24" fill="none" style="width:12px;height:12px;margin-right:4px"><path d="M11 4H4a2 2 0 00-2 2v14a2 2 0 002 2h14a2 2 0 002-2v-7" stroke="currentColor" stroke-width="2" stroke-linecap="round"/><path d="M18.5 2.5a2.121 2.121 0 013 3L12 15l-4 1 1-4 9.5-9.5z" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>
              Edit
            </button>
            <button class="btn btn-sm" style="background:rgba(239,68,68,.1);color:#f87171;border:1px solid rgba(239,68,68,.2);padding:6px 12px;border-radius:var(--radius-sm);cursor:pointer;font-size:.8rem;font-weight:600;font-family:inherit" onclick="deleteGroup('${g.id}')">Hapus</button>
          </div>
        </div>
        <div class="grp-cols">
          ${cols.length === 0
            ? `<span style="font-size:.78rem;color:var(--text-muted);font-style:italic">Belum ada kolom dikonfigurasi</span>`
            : cols.map(c => `
              <div class="col-tag ${c.type === 'filtered_sum' ? 'col-tag--filter' : c.type === 'text' ? 'col-tag--text' : ''}">
                <span class="col-tag-name">${escHtml(c.label)}</span>
                <span class="col-tag-source">${escHtml(c.source)}</span>
                <span class="col-tag-type">${TYPE_LABEL[c.type] || c.type}${c.type === 'filtered_sum' ? ` | ${escHtml(c.filterCol)}${escHtml(c.filterOp)}${escHtml(c.filterVal)}` : ''}</span>
              </div>`).join('')}
        </div>
      </div>`;
  }).join('');
}

// ══════════════════════════════════════════════════════
//  RENDER: FILE LIST
// ══════════════════════════════════════════════════════
function renderFileList() {
  const wrap = document.getElementById('fileListWrap');
  const list = document.getElementById('fileList');
  const cnt  = document.getElementById('uploadCount');

  if (!uploadedFiles.length) { wrap.classList.add('hidden'); return; }
  wrap.classList.remove('hidden');
  cnt.textContent = `${uploadedFiles.length} file`;

  list.innerHTML = uploadedFiles.map(f => {
    const kb  = f.size >= 1024 * 1024
      ? `${(f.size / 1024 / 1024).toFixed(1)} MB`
      : `${(f.size / 1024).toFixed(1)} KB`;
    const grp = f.matchedGroupId ? groups.find(g => g.id === f.matchedGroupId) : null;

    return `
      <div class="file-item">
        <div class="file-item-icon">📊</div>
        <div class="file-item-info">
          <div class="file-item-name" title="${escHtml(f.name)}">${escHtml(f.name)}</div>
          <div style="font-size:.7rem;color:var(--text-muted)">${kb}</div>
        </div>
        <select class="fi-grp-sel" onchange="setFileGroup('${f.id}',this.value)">
          <option value="">-- Pilih Grup --</option>
          ${groups.map(g => `<option value="${g.id}" ${f.matchedGroupId === g.id ? 'selected' : ''}>${escHtml(g.name)}</option>`).join('')}
        </select>
        <div>
          ${grp
            ? `<span class="match-ok">✓ ${escHtml(grp.name)}</span>`
            : `<span class="match-warn">⚠ Belum cocok</span>`}
        </div>
        <button style="background:none;border:none;cursor:pointer;color:var(--text-muted);padding:5px 8px;font-size:1.1rem;line-height:1;border-radius:4px;transition:color .15s" onmouseover="this.style.color='#f87171'" onmouseout="this.style.color=''" onclick="removeFile('${f.id}')" title="Hapus">×</button>
      </div>`;
  }).join('');
}

// ══════════════════════════════════════════════════════
//  RENDER: EXPORT SECTION
// ══════════════════════════════════════════════════════
function renderExportSection() {
  document.getElementById('exportEmpty').classList.add('hidden');
  document.getElementById('exportSection').classList.remove('hidden');

  const totalRows  = processedResults.reduce((s, r) => s + r.rows.length, 0);
  const grpNames   = [...new Set(processedResults.map(r => r.groupName))];

  document.getElementById('expStatFiles').textContent = processedResults.length;
  document.getElementById('expStatRows' ).textContent = totalRows.toLocaleString('id-ID');
  document.getElementById('expStatGrps' ).textContent = grpNames.length;

  renderSummaryTable();
}

function renderSummaryTable() {
  // Build unified label list (in order of first appearance)
  const allLabels = [];
  processedResults.forEach(r => r.labels.forEach(l => { if (!allLabels.includes(l)) allLabels.push(l); }));

  // Head
  const thead = document.getElementById('expSummaryHead');
  thead.innerHTML = `<tr>
    <th>#</th><th>Nama File</th><th>Grup</th>
    <th style="text-align:right">Baris</th>
    ${allLabels.map(l => `<th class="num">${escHtml(l)}</th>`).join('')}
  </tr>`;

  // Body
  const tbody = document.getElementById('expSummaryBody');
  const rekapList = processedResults.map(computeRekap);
  tbody.innerHTML = rekapList.map((rek, idx) => {
    const r = processedResults[idx];
    return `<tr>
      <td style="color:var(--text-muted);font-size:.75rem">${idx + 1}</td>
      <td title="${escHtml(r.fileName)}" style="max-width:220px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${escHtml(r.fileName)}</td>
      <td><span class="grp-badge">${escHtml(r.groupName)}</span></td>
      <td class="num">${r.rows.length.toLocaleString('id-ID')}</td>
      ${allLabels.map(l => {
        const v = rek[l];
        return `<td class="num">${typeof v === 'number' ? numFmt(v) : escHtml(String(v ?? ''))}</td>`;
      }).join('')}
    </tr>`;
  }).join('');

  // Footer (totals)
  const tfoot = document.getElementById('expSummaryFoot');
  if (rekapList.length > 1) {
    const totals = {};
    allLabels.forEach(l => {
      totals[l] = rekapList.reduce((s, r) => s + (typeof r[l] === 'number' ? r[l] : 0), 0);
    });
    const totalBaris = processedResults.reduce((s, r) => s + r.rows.length, 0);
    tfoot.innerHTML = `<tr>
      <td colspan="3" style="font-weight:700;color:var(--primary)">TOTAL</td>
      <td class="num" style="font-weight:700">${totalBaris.toLocaleString('id-ID')}</td>
      ${allLabels.map(l => `<td class="num" style="font-weight:700;color:var(--primary)">${numFmt(totals[l])}</td>`).join('')}
    </tr>`;
  } else {
    tfoot.innerHTML = '';
  }
}

// ══════════════════════════════════════════════════════
//  EXPORT MODE TOGGLE
// ══════════════════════════════════════════════════════
function setExportMode(mode) {
  currentExportMode = mode;
  document.getElementById('modeRekap'  ).classList.toggle('active', mode === 'rekap');
  document.getElementById('modeRincian').classList.toggle('active', mode === 'rincian');

  const desc = document.getElementById('modeDesc');
  const btn  = document.getElementById('btnExport');

  if (mode === 'rekap') {
    desc.innerHTML = '<strong>Mode Rekap:</strong> Satu baris per file — menampilkan jumlah total dari setiap kolom yang dikonfigurasi. Kolom dengan tipe <em>Jumlah Terfilter</em> hanya menjumlahkan baris yang memenuhi kondisi filter yang ada.';
    btn.innerHTML  = `<svg viewBox="0 0 24 24" fill="none" style="width:15px;height:15px;margin-right:6px"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4M17 8l-5 5-5-5M12 3v12" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>Download Rekap XLSX`;
  } else {
    desc.innerHTML = '<strong>Mode Rincian:</strong> Semua baris data dari setiap file, namun hanya kolom yang dikonfigurasi yang ditampilkan. Kolom yang tidak dikonfigurasi tidak akan muncul. Setiap grup akan mendapat sheet terpisah.';
    btn.innerHTML  = `<svg viewBox="0 0 24 24" fill="none" style="width:15px;height:15px;margin-right:6px"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4M17 8l-5 5-5-5M12 3v12" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>Download Rincian XLSX`;
  }
}

// ══════════════════════════════════════════════════════
//  MODAL: GROUP EDITOR
// ══════════════════════════════════════════════════════
function showGroupModal(id) {
  editingGrpId = id || null;

  if (id) {
    const g = groups.find(g => g.id === id);
    if (!g) return;
    document.getElementById('gName'     ).value = g.name || '';
    document.getElementById('gKeywords' ).value = (g.keywords || []).join(', ');
    document.getElementById('gHeaderRow').value = g.headerRow || 1;
    colRows = (g.columns || []).map(c => ({ ...c, _id: uid() }));
    document.getElementById('grpModalTitle').textContent = `Edit Grup — ${g.name}`;
  } else {
    document.getElementById('gName'     ).value = '';
    document.getElementById('gKeywords' ).value = '';
    document.getElementById('gHeaderRow').value = '1';
    colRows = [];
    document.getElementById('grpModalTitle').textContent = 'Tambah Grup Baru';
  }

  renderColRows();
  document.getElementById('grpModalOverlay').classList.remove('hidden');
}

function closeGrpModal() {
  document.getElementById('grpModalOverlay').classList.add('hidden');
}

function addColRow() {
  colRows.push({ _id: uid(), source: '', label: '', type: 'sum', filterCol: '', filterOp: '=', filterVal: '0' });
  renderColRows();
  // Scroll to bottom of modal body
  const body = document.querySelector('.modal-body-scroll');
  if (body) setTimeout(() => { body.scrollTop = body.scrollHeight; }, 50);
}

function removeColRow(id) {
  colRows = colRows.filter(r => r._id !== id);
  renderColRows();
}

function syncColRow(id, field, value) {
  const row = colRows.find(r => r._id === id);
  if (row) row[field] = value;
}

function changeColType(id, value) {
  syncColRow(id, 'type', value);
  renderColRows();
}

function renderColRows() {
  const el = document.getElementById('colRowsContainer');

  if (!colRows.length) {
    el.innerHTML = `
      <div style="text-align:center;padding:28px;color:var(--text-muted);font-size:.83rem;border:2px dashed var(--border);border-radius:var(--radius);line-height:1.7">
        Belum ada kolom. Klik <strong>Tambah Kolom</strong> di atas untuk menambahkan kolom yang akan diekstrak dari Excel.
      </div>`;
    return;
  }

  el.innerHTML = colRows.map((row, idx) => `
    <div class="col-row-item">
      <div class="col-row-top">
        <div class="col-row-num">${idx + 1}</div>
        <div class="col-row-fields">
          <div class="col-row-field">
            <label>Nama Header di Excel</label>
            <input type="text" value="${escHtml(row.source)}" placeholder="Nama kolom persis di Excel"
              oninput="syncColRow('${row._id}','source',this.value)"/>
          </div>
          <div class="col-row-field">
            <label>Label Output</label>
            <input type="text" value="${escHtml(row.label)}" placeholder="Nama kolom di hasil export"
              oninput="syncColRow('${row._id}','label',this.value)"/>
          </div>
          <div class="col-row-field" style="flex:0 0 170px">
            <label>Tipe Agregasi</label>
            <select onchange="changeColType('${row._id}',this.value)">
              <option value="text"         ${row.type === 'text'         ? 'selected' : ''}>Teks (tidak dijumlah)</option>
              <option value="sum"          ${row.type === 'sum'          ? 'selected' : ''}>Jumlah (Sum)</option>
              <option value="filtered_sum" ${row.type === 'filtered_sum' ? 'selected' : ''}>Jumlah Terfilter</option>
            </select>
          </div>
        </div>
        <button class="col-row-del" onclick="removeColRow('${row._id}')" title="Hapus kolom ini">
          <svg viewBox="0 0 24 24" fill="none" style="width:14px;height:14px"><path d="M18 6L6 18M6 6l12 12" stroke="currentColor" stroke-width="2.5" stroke-linecap="round"/></svg>
        </button>
      </div>
      ${row.type === 'filtered_sum' ? `
      <div class="col-filter-box">
        <div class="col-filter-title">
          <svg viewBox="0 0 24 24" fill="none" style="width:13px;height:13px"><path d="M22 3H2l8 9.46V19l4 2v-8.54L22 3z" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>
          Kondisi Filter — hanya jumlahkan baris yang memenuhi kondisi ini
        </div>
        <div class="col-filter-grid">
          <div class="col-row-field">
            <label>Kolom Filter (header di Excel)</label>
            <input type="text" value="${escHtml(row.filterCol)}" placeholder="Contoh: Nett"
              oninput="syncColRow('${row._id}','filterCol',this.value)"/>
          </div>
          <div class="col-row-field" style="flex:0 0 145px">
            <label>Operator</label>
            <select onchange="syncColRow('${row._id}','filterOp',this.value)">
              <option value="="  ${row.filterOp === '='  ? 'selected' : ''}> = (sama dengan)</option>
              <option value="!=" ${row.filterOp === '!=' ? 'selected' : ''}> ≠ (tidak sama)</option>
              <option value=">"  ${row.filterOp === '>'  ? 'selected' : ''}> &gt; (lebih besar)</option>
              <option value="<"  ${row.filterOp === '<'  ? 'selected' : ''}> &lt; (lebih kecil)</option>
              <option value=">=" ${row.filterOp === '>=' ? 'selected' : ''}> ≥ (lebih besar sama)</option>
              <option value="<=" ${row.filterOp === '<=' ? 'selected' : ''}> ≤ (lebih kecil sama)</option>
            </select>
          </div>
          <div class="col-row-field">
            <label>Nilai Filter</label>
            <input type="text" value="${escHtml(row.filterVal)}" placeholder="Contoh: 0"
              oninput="syncColRow('${row._id}','filterVal',this.value)"/>
          </div>
        </div>
        <div class="col-filter-hint">
          → Jumlahkan <strong>"${escHtml(row.source || '[Kolom Sumber]')}"</strong>
          hanya untuk baris dimana
          <strong>"${escHtml(row.filterCol || '[Kolom Filter]')}"</strong>
          ${escHtml(row.filterOp)}
          <strong>${escHtml(row.filterVal)}</strong>
        </div>
      </div>` : ''}
    </div>
  `).join('');
}

function saveGroupModal() {
  const name = document.getElementById('gName').value.trim();
  if (!name) { toast('Nama grup wajib diisi', 'warn'); document.getElementById('gName').focus(); return; }

  const keywords  = document.getElementById('gKeywords').value.split(',').map(k => k.trim()).filter(Boolean);
  const headerRow = parseInt(document.getElementById('gHeaderRow').value) || 1;

  // Validate columns
  for (const row of colRows) {
    if (!row.source.trim() || !row.label.trim()) {
      toast('Setiap kolom harus memiliki Nama Header dan Label Output', 'warn');
      return;
    }
    if (row.type === 'filtered_sum' && !row.filterCol.trim()) {
      toast(`Kolom "${row.label}": Kolom Filter wajib diisi untuk tipe Jumlah Terfilter`, 'warn');
      return;
    }
  }

  const columns = colRows.map(({ _id, ...rest }) => rest);
  const data    = { name, keywords, headerRow, columns };

  if (editingGrpId) updateGroup(editingGrpId, data);
  else              addGroup(data);

  closeGrpModal();
}

// ══════════════════════════════════════════════════════
//  NAVIGATION
// ══════════════════════════════════════════════════════
function showSection(id) {
  qsa('.content-section').forEach(s => s.classList.add('hidden'));
  qsa('.nav-item').forEach(n => n.classList.remove('active'));
  document.getElementById(`section-${id}`).classList.remove('hidden');
  document.getElementById(`nav-${id}`)?.classList.add('active');

  const crumbs = { groups: 'Kelola Grup', process: 'Proses File', export: 'Hasil & Export' };
  document.getElementById('breadcrumb').textContent = crumbs[id] || id;
  return false;
}

function toggleSidebar() {
  document.getElementById('sidebar').classList.toggle('collapsed');
  document.getElementById('mainWrapper').classList.toggle('expanded');
}

// ══════════════════════════════════════════════════════
//  TOAST
// ══════════════════════════════════════════════════════
function toast(msg, type = 'info') {
  const c  = document.getElementById('toastContainer');
  const el = document.createElement('div');
  el.className = `toast toast-${type}`;
  el.textContent = msg;
  c.appendChild(el);
  requestAnimationFrame(() => el.classList.add('show'));
  setTimeout(() => {
    el.classList.remove('show');
    setTimeout(() => el.remove(), 350);
  }, 3500);
}

// ══════════════════════════════════════════════════════
//  SIDEBAR / PROCESS PANEL STATUS
// ══════════════════════════════════════════════════════
function updateSidebarStats() {
  const totalCols   = groups.reduce((s, g) => s + (g.columns || []).length, 0);
  const filterCols  = groups.reduce((s, g) => s + (g.columns || []).filter(c => c.type === 'filtered_sum').length, 0);
  document.getElementById('statGroups').textContent = groups.length;
  document.getElementById('statCols'  ).textContent = totalCols;
  document.getElementById('statFilter').textContent = filterCols;
  document.getElementById('sidebarVer').textContent = `v1.0 · ${groups.length} Grup`;
}

function updateProcessGrpStatus() {
  const el = document.getElementById('processGrpStatus');
  if (!el) return;
  if (!groups.length) {
    el.innerHTML = `<span style="color:var(--warning)">⚠ Belum ada grup. <a style="color:var(--primary);cursor:pointer" onclick="showSection('groups')">Buat grup</a> terlebih dahulu.</span>`;
    return;
  }
  el.innerHTML = groups.map(g => {
    const cols = (g.columns || []).length;
    return `<div style="display:flex;justify-content:space-between;padding:3px 0;border-bottom:1px solid var(--border)">
      <span class="grp-badge" style="font-size:.7rem">${escHtml(g.name)}</span>
      <span style="color:var(--text-muted);font-size:.75rem">${cols} kolom · baris ${g.headerRow}</span>
    </div>`;
  }).join('');
}

// ══════════════════════════════════════════════════════
//  INIT
// ══════════════════════════════════════════════════════
document.addEventListener('DOMContentLoaded', () => {
  loadGroups();
  renderGroupList();
  updateSidebarStats();
  updateProcessGrpStatus();
  initDropzone();

  document.getElementById('menuBtn'      ).addEventListener('click', toggleSidebar);
  document.getElementById('sidebarToggle').addEventListener('click', toggleSidebar);

  document.getElementById('currentDate').textContent = new Date().toLocaleDateString('id-ID', {
    weekday: 'long', day: 'numeric', month: 'long', year: 'numeric'
  });
});
