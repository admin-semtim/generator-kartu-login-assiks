// ============================================================
// KONFIGURASI
// ============================================================
const CONFIG = {
  APPS_SCRIPT_URL: 'https://script.google.com/macros/s/AKfycbx2G0N60BFhiKROKFvs_6fMdXPffq_ixPO6gd0FySmTIw9xzhQGCVlCjYI8c6l54Y4Ofg/exec'
};

// ============================================================
// STATE
// ============================================================
let config = null;          // jadwal, sesi, dan sekolah dari Apps Script
let sekolahSet = new Set(); // nama sekolah ter-normalisasi yang sudah ada di master
let logoData = null;
let selectedFile = null;
let fileName = '';
let siswaSiap = [];
let checkOk = false;
let checkToken = 0;
let urlKartu = null, urlHadir = null;

const DEFAULT_FILE_LABEL = 'Klik atau seret file Excel ke sini';
const DEFAULT_FILE_META = 'Mendukung format .xlsx / .xls';

const BULAN_SINGKAT = {
  'Januari': 'Jan', 'Februari': 'Feb', 'Maret': 'Mar', 'April': 'Apr', 'Mei': 'Mei', 'Juni': 'Jun',
  'Juli': 'Jul', 'Agustus': 'Agu', 'September': 'Sep', 'Oktober': 'Okt', 'November': 'Nov', 'Desember': 'Des'
};

const $ = id => document.getElementById(id);
const tick = () => new Promise(r => setTimeout(r, 0));

function normNama(v) {
  return String(v == null ? '' : v).trim().replace(/\s+/g, ' ').toUpperCase();
}

// ============================================================
// INIT
// ============================================================
(async function init() {
  logoData = await loadLogo();
  try {
    const res = await fetch(CONFIG.APPS_SCRIPT_URL + '?action=config');
    config = await res.json();
    if (!config.success) throw new Error(config.message);
    sekolahSet = new Set(config.sekolah.map(s => normNama(s.nama)));
  } catch (e) {
    $('configError').textContent = 'Gagal memuat konfigurasi: ' + e.message + ' Muat ulang halaman.';
    $('configError').classList.remove('hidden');
  }
})();

function loadLogo() {
  return new Promise(resolve => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas');
      c.width = img.naturalWidth;
      c.height = img.naturalHeight;
      c.getContext('2d').drawImage(img, 0, 0);
      resolve(c.toDataURL('image/png'));
    };
    img.onerror = () => resolve(null);
    img.src = 'logo.png';
  });
}

function formatFileSize(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / (1024 * 1024)).toFixed(1) + ' MB';
}

function el(tag, className, text) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

async function kirimScript(body) {
  const res = await fetch(CONFIG.APPS_SCRIPT_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(body)
  });
  return res.json();
}

// ============================================================
// PILIH / SERET FILE
// ============================================================
function refreshFileMeta() {
  $('dropZone').classList.remove('has-error');
  $('fileMetaDisplay').textContent = selectedFile
    ? formatFileSize(selectedFile.size) + ' - siap diproses'
    : DEFAULT_FILE_META;
}

function showFileError(message) {
  $('dropZone').classList.add('has-error');
  $('fileMetaDisplay').textContent = message;
  setTimeout(refreshFileMeta, 3500);
}

function setSelectedFile(file) {
  if (!file) return;
  if (!/\.(xlsx|xls)$/i.test(file.name)) {
    showFileError('Format tidak didukung. Gunakan file .xlsx atau .xls.');
    return;
  }
  if (!config) {
    showFileError('Konfigurasi belum termuat. Muat ulang halaman.');
    return;
  }
  selectedFile = file;
  fileName = file.name;
  $('fileNameDisplay').textContent = file.name;
  $('dropZone').classList.add('has-file');
  $('step2').classList.add('done');
  refreshFileMeta();
  runCheck();
}

function handleFileSelect(event) {
  const file = event.target.files[0];
  setSelectedFile(file);
  if (file && selectedFile !== file) event.target.value = '';
}

// ============================================================
// PERIKSA DATA
// ============================================================
function setCheckState(state) {
  const hint = $('checkHint');
  const panel = $('checkPanel');
  $('step3').classList.remove('done');
  panel.replaceChildren();

  if (state === 'idle') {
    hint.classList.remove('hidden');
    panel.className = 'check hidden';
    return;
  }
  hint.classList.add('hidden');
  panel.className = 'check';

  if (state === 'checking') {
    const busy = el('div', 'check-busy');
    const dots = el('div', 'fill-row mini');
    for (let i = 0; i < 5; i++) dots.appendChild(el('span'));
    dots.setAttribute('aria-hidden', 'true');
    busy.appendChild(dots);
    busy.appendChild(el('span', '', 'Memeriksa data peserta...'));
    panel.appendChild(busy);
  }
}

async function runCheck() {
  const token = ++checkToken;
  checkOk = false;
  siswaSiap = [];
  $('btnGenerate').disabled = true;
  setCheckState('checking');

  try {
    const buf = await selectedFile.arrayBuffer();
    if (token !== checkToken) return;

    const wb = XLSX.read(buf, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false });
    if (rows.length < 2) throw new Error('File kosong atau tidak memiliki data siswa.');

    const hasil = olahData(rows);
    if (token !== checkToken) return;
    if (hasil.siswa.length === 0) throw new Error('Tidak ada data siswa yang valid ditemukan.');

    siswaSiap = hasil.siswa;
    renderCheckResult(hasil);
    checkOk = true;
    $('btnGenerate').disabled = false;
    $('step3').classList.add('done');
  } catch (e) {
    if (token !== checkToken) return;
    renderCheckError(e.message || 'File tidak dapat dibaca.');
  }
}

function renderCheckError(message) {
  checkOk = false;
  const panel = $('checkPanel');
  $('checkHint').classList.add('hidden');
  $('step3').classList.remove('done');
  $('btnGenerate').disabled = true;
  panel.className = 'check check-error';
  panel.replaceChildren();
  panel.appendChild(el('strong', '', 'Data belum bisa diproses'));
  panel.appendChild(el('p', '', message.replace(/^Error:\s*/, '') + ' Perbaiki file, lalu pilih ulang.'));
}

function renderCheckResult(hasil) {
  const panel = $('checkPanel');
  panel.className = 'check';
  panel.replaceChildren();

  const sekolah = new Set(hasil.siswa.map(s => normNama(s.namaSekolah)));
  const stats = el('div', 'check-stats');
  [[hasil.siswa.length, 'siswa'], [sekolah.size, 'sekolah']].forEach(item => {
    const box = el('div', 'stat');
    box.appendChild(el('strong', '', String(item[0])));
    box.appendChild(el('span', '', item[1]));
    stats.appendChild(box);
  });
  panel.appendChild(stats);

  const perGel = {};
  hasil.siswa.forEach(s => perGel[s.gelombang] = (perGel[s.gelombang] || 0) + 1);
  const list = el('ul', 'check-gel');
  Object.keys(perGel).sort().forEach(g => {
    const li = el('li');
    li.appendChild(document.createTextNode('Gelombang ' + g + ' (kelas ' + config.gelombang[g].kelas + '): ' + perGel[g] + ' siswa '));
    li.appendChild(el('span', '', config.gelombang[g].rentang));
    list.appendChild(li);
  });
  panel.appendChild(list);

  if (hasil.nisnDiperbaiki) {
    panel.appendChild(el('p', 'check-note', 'NISN pada ' + hasil.nisnDiperbaiki + ' siswa dilengkapi angka 0 di depan agar menjadi ' + config.panjangNisn + ' digit.'));
  }

  const head = el('div', 'check-head');
  if (hasil.catatan.length === 0) {
    head.classList.add('good');
    head.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12.5 10 17.5 19 7.5"/></svg>';
    head.appendChild(el('span', '', 'Tidak ada masalah ditemukan. Data siap dibuat.'));
    panel.appendChild(head);
    return;
  }

  const tidakDibuat = hasil.catatan.filter(c => c.jenis !== 'cek').length;
  let judul = hasil.catatan.length + ' catatan perlu dicek';
  if (tidakDibuat) judul += ' (' + tidakDibuat + ' baris tidak dibuatkan kartu)';
  head.appendChild(el('span', '', judul));
  panel.appendChild(head);

  const ul = el('ul', 'check-list');
  hasil.catatan.slice(0, 200).forEach(c => {
    const li = el('li');
    const label = c.jenis === 'cek' ? 'Cek' : c.jenis === 'dilewati' ? 'Dilewati' : 'Ditolak';
    li.appendChild(el('span', 'tag ' + (c.jenis === 'cek' ? 'tag-warn' : 'tag-skip'), label));
    li.appendChild(el('span', '', 'Baris ' + c.baris + (c.nama ? ' (' + c.nama + ')' : '') + ': ' + c.pesan));
    ul.appendChild(li);
  });
  panel.appendChild(ul);

  if (hasil.catatan.length > 200) {
    panel.appendChild(el('p', 'check-more', 'Menampilkan 200 dari ' + hasil.catatan.length + ' catatan.'));
  }
}

// ============================================================
// BACA & OLAH EXCEL
// Kolom 0: Nama Sekolah | 1: Nama Murid | 2: NISN | 3: Kelas | 4: Gelombang | 5: Sesi | 6: Ruang
// ============================================================
function olahData(rows) {
  const siswa = [];
  const catatan = [];
  const nisnTerlihat = {};
  let nisnDiperbaiki = 0;

  for (let i = 1; i < rows.length; i++) {
    const r = [0, 1, 2, 3, 4, 5, 6].map(k => String((rows[i] || [])[k] ?? '').trim());
    const baris = i + 1;
    if (r.every(c => c === '')) continue;

    if (!r[1] || !r[2]) {
      catatan.push({ baris, nama: r[1], jenis: 'dilewati', pesan: 'Nama murid atau NISN kosong.' });
      continue;
    }

    const n = normalisasiNisn(r[2]);
    if (n.diperbaiki) nisnDiperbaiki++;

    const s = {
      namaSekolah: r[0],
      namaMurid: r[1],
      nisn: n.nisn,
      kelas: r[3],
      gelombang: (r[4].match(/\d+/) || [''])[0],
      sesi: (r[5].match(/\d+/) || [''])[0],
      ruang: r[6]
    };
    const g = config.gelombang[s.gelombang];

    let tolak = null;
    if (!n.valid) tolak = 'NISN "' + n.nisn + '" tidak valid (harus ' + config.panjangNisn + ' digit).';
    else if (!r[0] || r[0] === '-') tolak = 'Nama sekolah kosong.';
    else if (!g) tolak = 'Gelombang "' + r[4] + '" tidak dikenal.';
    else if (!config.sesi[s.sesi]) tolak = 'Sesi "' + r[5] + '" tidak dikenal (1 sampai ' + config.sesiMaksimal + ').';

    if (tolak) {
      catatan.push({ baris, nama: r[1], jenis: 'ditolak', pesan: tolak });
      continue;
    }

    if (nisnTerlihat[n.nisn]) {
      catatan.push({ baris, nama: r[1], jenis: 'cek', pesan: 'NISN sama dengan baris ' + nisnTerlihat[n.nisn] + '.' });
    } else {
      nisnTerlihat[n.nisn] = baris;
    }

    const kelasAngka = (r[3].match(/^\s*(\d+)/) || [])[1];
    if (!kelasAngka) {
      catatan.push({ baris, nama: r[1], jenis: 'cek', pesan: 'Kelas kosong atau tidak dikenali.' });
    } else if (kelasAngka !== g.kelas) {
      catatan.push({ baris, nama: r[1], jenis: 'cek', pesan: 'Kelas ' + r[3] + ' tidak sesuai gelombang ' + s.gelombang + ' (kelas ' + g.kelas + ').' });
    }

    siswa.push(s);
  }
  return { siswa, catatan, nisnDiperbaiki };
}

function normalisasiNisn(v) {
  let s = String(v ?? '').trim().replace(/^'/, '').replace(/\s+/g, '').replace(/\.0+$/, '');
  let diperbaiki = false;
  if (/^\d+$/.test(s) && s.length < config.panjangNisn) {
    s = s.padStart(config.panjangNisn, '0');
    diperbaiki = true;
  }
  return { nisn: s, valid: new RegExp('^\\d{' + config.panjangNisn + '}$').test(s), diperbaiki };
}

// ============================================================
// GENERATE: SIMPAN, BUAT PDF, LAPOR STATUS
// ============================================================
function startGeneration() {
  if (!checkOk || !siswaSiap.length) return;

  $('uploadSection').classList.add('hidden');
  $('resultSection').classList.add('hidden');
  $('loadingSection').classList.remove('hidden');
  setProgress(0, 'Menyimpan data ke database...');

  generate().catch(e => {
    $('loadingSection').classList.add('hidden');
    $('uploadSection').classList.remove('hidden');
    alert('Gagal memproses file: ' + (e.message || e));
  });
}

async function generate() {
  const save = await kirimScript({ action: 'save', namaFile: fileName, students: siswaSiap });
  if (!save.success) throw new Error(save.message);
  const batchId = save.batchId;

  let blobKartu, blobHadir;
  try {
    setProgress(5, 'Membuat PDF kartu login...');
    blobKartu = await buatPdfKartu(siswaSiap, (p, t) => setProgress(5 + p * 0.45, t));

    setProgress(50, 'Membuat PDF daftar hadir...');
    blobHadir = await buatPdfHadir(siswaSiap, (p, t) => setProgress(50 + p * 0.45, t));
  } catch (e) {
    await kirimScript({ action: 'status', batchId, status: 'gagal' }).catch(() => {});
    throw e;
  }

  await kirimScript({ action: 'status', batchId, status: 'selesai' }).catch(() => {});

  setProgress(100, 'Selesai.');
  const stamp = new Date().toISOString().slice(0, 19).replace(/[-:T]/g, '');
  if (urlKartu) URL.revokeObjectURL(urlKartu);
  if (urlHadir) URL.revokeObjectURL(urlHadir);
  urlKartu = URL.createObjectURL(blobKartu);
  urlHadir = URL.createObjectURL(blobHadir);

  $('btnDownloadPdf').href = urlKartu;
  $('btnDownloadPdf').download = 'Kartu_Login_ASSIKS_2026_' + stamp + '.pdf';
  $('btnDownloadHadir').href = urlHadir;
  $('btnDownloadHadir').download = 'Daftar_Hadir_ASSIKS_2026_' + stamp + '.pdf';

  let pesan = 'Berhasil membuat ' + save.saved + ' kartu login siswa.';
  if (save.ditolak && save.ditolak.length) pesan += ' ' + save.ditolak.length + ' baris ditolak server.';
  $('resultCount').textContent = pesan;

  $('loadingSection').classList.add('hidden');
  $('resultSection').classList.remove('hidden');
}

function setProgress(persen, teks) {
  $('progressBar').style.width = persen + '%';
  $('loadingStatus').textContent = teks;
}

function resetApp() {
  checkToken++;
  selectedFile = null;
  fileName = '';
  siswaSiap = [];
  checkOk = false;
  $('excelFile').value = '';
  $('fileNameDisplay').textContent = DEFAULT_FILE_LABEL;
  refreshFileMeta();
  $('dropZone').classList.remove('has-file', 'has-error', 'is-drag');
  $('step1').classList.remove('done');
  $('step2').classList.remove('done');
  setCheckState('idle');
  $('btnGenerate').disabled = true;
  $('resultSection').classList.add('hidden');
  $('loadingSection').classList.add('hidden');
  $('uploadSection').classList.remove('hidden');
  window.scrollTo(0, 0);
}

function downloadExcelTemplate() {
  const link = document.createElement('a');
  link.href = 'https://docs.google.com/spreadsheets/d/1T2FlGebI_knTAE16UMWiHmHsq_aVOFVx/export?format=xlsx';
  link.target = '_blank';
  link.rel = 'noopener';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  $('step1').classList.add('done');
}

// ============================================================
// SERET & LEPAS FILE
// ============================================================
(function setupDragDrop() {
  const dz = $('dropZone');

  ['dragenter', 'dragover'].forEach(type => {
    dz.addEventListener(type, e => {
      e.preventDefault();
      dz.classList.add('is-drag');
    });
  });
  dz.addEventListener('dragleave', e => {
    e.preventDefault();
    dz.classList.remove('is-drag');
  });
  dz.addEventListener('drop', e => {
    e.preventDefault();
    dz.classList.remove('is-drag');
    const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    setSelectedFile(file);
  });

  window.addEventListener('dragover', e => e.preventDefault());
  window.addEventListener('drop', e => e.preventDefault());
})();

// ============================================================
// JADWAL & HELPER PDF
// ============================================================
function infoSiswa(s) {
  const g = config.gelombang[s.gelombang];
  return {
    jam: config.sesi[s.sesi],
    kelas: g.kelas,
    hari: g.hari
  };
}

function singkat(teks) {
  return String(teks).replace(/[A-Za-z]+/g, m => BULAN_SINGKAT[m] || m);
}

function potong(doc, teks, maks) {
  let t = String(teks || '');
  if (doc.getTextWidth(t) <= maks) return t;
  while (t.length && doc.getTextWidth(t + '...') > maks) t = t.slice(0, -1);
  return t + '...';
}

function newDoc() {
  const { jsPDF } = window.jspdf;
  return new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
}

// ----- Kartu login: 2 kolom x 3 baris per halaman -----
async function buatPdfKartu(list, onProgress) {
  const doc = newDoc();
  const W = 96, H = 88, M = 7, G = 4;

  for (let i = 0; i < list.length; i++) {
    const slot = i % 6;
    if (i > 0 && slot === 0) {
      doc.addPage();
      await tick();
    }
    if (i % 60 === 0) onProgress(i / list.length, 'Membuat kartu ' + (i + 1) + ' dari ' + list.length + '...');

    const col = slot % 2, row = Math.floor(slot / 2);
    drawKartu(doc, list[i], M + col * (W + G), M + row * (H + G), W, H);
  }
  return doc.output('blob');
}

function drawKartu(doc, s, x, y, w, h) {
  const info = infoSiswa(s);
  const ink = [28, 25, 23], muted = [120, 113, 108];

  doc.setDrawColor(...ink);
  doc.setLineWidth(0.4);
  doc.roundedRect(x, y, w, h, 2, 2, 'S');

  // Header
  if (logoData) doc.addImage(logoData, 'PNG', x + 3, y + 3, 13, 13);
  doc.setTextColor(...ink);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(10);
  doc.text('ASSIKS 2026', x + 18, y + 7);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(6.5); doc.setTextColor(...muted);
  doc.text('Asesmen Standar Siswa Kota Semarang', x + 18, y + 10.5);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(8); doc.setTextColor(...ink);
  doc.text(potong(doc, s.namaSekolah, w - 22), x + 18, y + 15.5);
  doc.setDrawColor(249, 115, 22); doc.setLineWidth(0.9);
  doc.line(x, y + 18.5, x + w, y + 18.5);

  // Nama murid
  doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5); doc.setTextColor(...muted);
  doc.text('Nama Murid', x + 4, y + 24.5);
  doc.text(':', x + 30, y + 24.5);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); doc.setTextColor(...ink);
  doc.text(potong(doc, s.namaMurid, w - 36), x + 33, y + 24.5);

  // Kelas dan ruang
  doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5); doc.setTextColor(...muted);
  doc.text('Kelas', x + 4, y + 30);
  doc.text(':', x + 30, y + 30);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); doc.setTextColor(...ink);
  doc.text(String(info.kelas), x + 33, y + 30);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5); doc.setTextColor(...muted);
  doc.text('Ruang', x + 50, y + 30);
  doc.text(':', x + 64, y + 30);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); doc.setTextColor(...ink);
  doc.text(potong(doc, s.ruang || '-', w - 72), x + 67, y + 30);

  // Gel / sesi
  doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5); doc.setTextColor(...muted);
  doc.text('Gel / Sesi', x + 4, y + 35.5);
  doc.text(':', x + 30, y + 35.5);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); doc.setTextColor(...ink);
  doc.text(potong(doc, 'Gel. ' + s.gelombang + ' / Sesi ' + s.sesi + '   (' + info.jam + ' WIB)', w - 36), x + 33, y + 35.5);

  // Jadwal ujian
  doc.setFillColor(255, 247, 237);
  doc.setDrawColor(253, 186, 116);
  doc.setLineWidth(0.3);
  doc.roundedRect(x + 3, y + 40, w - 6, 18, 1.5, 1.5, 'FD');
  info.hari.forEach((h, i) => {
    const yy = y + 45.5 + i * 6;
    doc.setFillColor(194, 65, 12);
    doc.roundedRect(x + 5, yy - 3.2, 14, 4.2, 1.5, 1.5, 'F');
    doc.setFont('helvetica', 'bold'); doc.setFontSize(6.5); doc.setTextColor(255, 255, 255);
    doc.text('Hari ' + (i + 1), x + 12, yy - 0.1, { align: 'center' });
    doc.setFontSize(8.5); doc.setTextColor(...ink);
    doc.text(potong(doc, h.mapel || '-', 40), x + 22, yy);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5);
    doc.text(singkat(h.nama + ', ' + h.tgl), x + w - 6, yy, { align: 'right' });
  });

  // Kredensial
  doc.setDrawColor(...ink);
  doc.setLineWidth(0.3);
  doc.roundedRect(x + 3, y + 61, w - 6, 17, 1.5, 1.5, 'S');
  [['Username (NISN)', s.nisn, [4, 120, 87]], ['Password', s.nisn, [180, 83, 9]]].forEach((c, i) => {
    const yy = y + 67 + i * 6.5;
    doc.setFont('helvetica', 'bold'); doc.setFontSize(7.5); doc.setTextColor(...ink);
    doc.text(c[0], x + 6, yy);
    doc.text(':', x + 38, yy);
    doc.setFont('courier', 'bold'); doc.setFontSize(10.5); doc.setTextColor(...c[2]);
    doc.text(c[1], x + 41, yy);
  });
}

// ----- Daftar hadir: satu halaman per sekolah + gelombang + sesi + ruang + hari -----
async function buatPdfHadir(list, onProgress) {
  const doc = newDoc();
  const groups = new Map();
  list.forEach(s => {
    const key = [normNama(s.namaSekolah), s.gelombang, s.sesi, s.ruang || ''].join('|');
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(s);
  });

  const total = groups.size;
  let idx = 0, first = true;
  for (const siswa of groups.values()) {
    const s0 = siswa[0];
    const info = infoSiswa(s0);
    for (let h = 0; h < info.hari.length; h++) {
      if (!first) doc.addPage();
      first = false;
      drawHalamanHadir(doc, {
        namaSekolah: s0.namaSekolah,
        kelas: info.kelas,
        sesi: s0.sesi,
        jam: info.jam,
        ruang: s0.ruang || '-',
        mapel: info.hari[h].mapel || '-',
        tgl: info.hari[h].tgl,
        siswa: siswa
      });
      await tick();
    }
    idx++;
    if (idx % 20 === 0) onProgress(idx / total, 'Membuat daftar hadir ' + idx + ' dari ' + total + ' kelompok...');
  }
  return doc.output('blob');
}

function drawHalamanHadir(doc, g) {
  const L = 15;

  doc.setTextColor(0, 0, 0);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(12);
  doc.text('DAFTAR HADIR PESERTA', 105, 16, { align: 'center' });
  doc.text('ASESMEN STANDAR SISWA KOTA SEMARANG', 105, 22, { align: 'center' });
  doc.text('TAHUN 2026', 105, 28, { align: 'center' });
  if (logoData) doc.addImage(logoData, 'PNG', L, 10, 18, 18);

  doc.setFontSize(9.5);
  const meta = [
    ['SEKOLAH', g.namaSekolah, 'SESI', g.sesi],
    ['MATA PELAJARAN', g.mapel, 'PUKUL', g.jam],
    ['TANGGAL', g.tgl, 'KELAS', String(g.kelas)]
  ];
  meta.forEach((m, i) => {
    const y = 42 + i * 8;
    doc.text(m[0], L, y);
    doc.text(':', L + 42, y);
    doc.setFont('helvetica', 'normal');
    doc.text(potong(doc, m[1], 90), L + 45, y);
    doc.line(L + 45, y + 1.2, L + 105, y + 1.2);
    doc.setFont('helvetica', 'bold');

    doc.text(m[2], 120, y);
    doc.text(':', 136, y);
    doc.setFont('helvetica', 'normal');
    doc.text(potong(doc, m[3], 40), 139, y);
    doc.line(139, y + 1.2, L + 180, y + 1.2);
    doc.setFont('helvetica', 'bold');
  });

  // Baris ruang
  doc.text('RUANG', L, 66);
  doc.text(':', L + 42, 66);
  doc.setFont('helvetica', 'normal');
  doc.text(potong(doc, g.ruang, 90), L + 45, 66);
  doc.line(L + 45, 67.2, L + 105, 67.2);

  doc.autoTable({
    startY: 74,
    margin: { left: L, right: 15 },
    head: [['No.', 'NISN', 'Nama Peserta', 'Tanda Tangan']],
    body: g.siswa.map((st, i) => [i + 1, st.nisn, st.namaMurid, '']),
    theme: 'grid',
    headStyles: { fillColor: [2, 132, 199], textColor: 255, halign: 'center', fontStyle: 'bold' },
    styles: { fontSize: 9, cellPadding: 2, minCellHeight: 7, lineColor: 0, lineWidth: 0.2, textColor: 0 },
    columnStyles: {
      0: { halign: 'center', cellWidth: 12 },
      1: { halign: 'center', cellWidth: 35 },
      3: { cellWidth: 50 }
    }
  });

  let y = doc.lastAutoTable.finalY + 8;
  if (y > 240) { doc.addPage(); y = 20; }

  doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5);
  ['Jumlah Peserta yang Seharusnya Hadir', 'Jumlah Peserta yang Tidak Hadir', 'Jumlah Peserta Hadir'].forEach((t, i) => {
    doc.text(t, L, y + i * 6);
    doc.text(': ______ peserta', L + 70, y + i * 6);
  });

  doc.text('Proktor', 120, y);
  doc.text('Pengawas', 165, y);
  doc.text('(................)', 115, y + 22);
  doc.text('(................)', 160, y + 22);
  doc.text('NIP.', 115, y + 27);
  doc.text('NIP.', 160, y + 27);
}
