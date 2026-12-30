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
let logoData = null;        // data PNG logo untuk PDF
let logoRatio = 1;          // lebar / tinggi logo asli
let selectedFile = null;
let fileName = '';
let siswaSiap = [];
let checkOk = false;
let checkToken = 0;
let urlKartu = null, urlHadir = null;

const DEFAULT_FILE_LABEL = 'Klik atau seret file Excel ke sini';
const DEFAULT_FILE_META = 'Mendukung format .xlsx / .xls';
const TAHUN_DAFTAR_HADIR = '2027';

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
      logoRatio = img.naturalWidth / img.naturalHeight || 1;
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
  $('btnDownloadPdf').download = 'Kartu_Login_ASSIKS_2027_' + stamp + '.pdf';
  $('btnDownloadHadir').href = urlHadir;
  $('btnDownloadHadir').download = 'Daftar_Hadir_ASSIKS_2027_' + stamp + '.pdf';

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

// Ukuran logo dengan mempertahankan proporsi asli.
// tinggi tetap, lebar dibatasi maksWidth (jika logo sangat lebar, tinggi ikut mengecil)
function ukuranLogo(tinggi, maksWidth) {
  let lw = tinggi * logoRatio;
  let lh = tinggi;
  if (lw > maksWidth) {
    lw = maksWidth;
    lh = maksWidth / logoRatio;
  }
  return { w: lw, h: lh };
}

function newDoc() {
  const { jsPDF } = window.jspdf;
  return new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
}

// Mengatur warna, gaya huruf, dan ukuran sekaligus
function gaya(doc, warna, gayaHuruf, ukuran) {
  doc.setTextColor(...warna);
  doc.setFont('helvetica', gayaHuruf);
  doc.setFontSize(ukuran);
}

// ----- Kartu login: 2 kolom x 4 baris (8 kartu per halaman) -----
async function buatPdfKartu(list, onProgress) {
  const doc = newDoc();
  const W = 96, H = 66, M = 7, G = 4, GB = 3, PER_HALAMAN = 8;

  for (let i = 0; i < list.length; i++) {
    const slot = i % PER_HALAMAN;
    if (i > 0 && slot === 0) {
      doc.addPage();
      await tick();
    }
    if (i % 60 === 0) onProgress(i / list.length, 'Membuat kartu ' + (i + 1) + ' dari ' + list.length + '...');

    const col = slot % 2, row = Math.floor(slot / 2);
    drawKartu(doc, list[i], M + col * (W + G), M + row * (H + GB), W, H);
  }
  return doc.output('blob');
}

function drawKartu(doc, s, x, y, w, h) {
  const info = infoSiswa(s);
  const PAD = 3.5;
  const INK = [31, 41, 55];        // abu-abu tua untuk teks utama
  const MUTED = [107, 114, 128];   // abu-abu untuk label
  const LINE = [156, 163, 175];    // abu-abu untuk garis dan bingkai
  const BADGE = [55, 65, 81];      // abu-abu gelap untuk label hari

  // Bingkai kartu (putih)
  doc.setDrawColor(...LINE);
  doc.setLineWidth(0.3);
  doc.setFillColor(255, 255, 255);
  doc.roundedRect(x, y, w, h, 2, 2, 'FD');

  // ----- Header: logo, judul, nama sekolah -----
  const logo = ukuranLogo(9, 14);
  if (logoData) doc.addImage(logoData, 'PNG', x + PAD, y + PAD, logo.w, logo.h);
  const tx = x + PAD + (logoData ? logo.w + 2.5 : 0);
  const tw = x + w - PAD - tx;

  gaya(doc, INK, 'bold', 8.5);
  doc.text('ASSIKS 2027', tx, y + PAD + 3);
  gaya(doc, MUTED, 'normal', 5.8);
  doc.text('Asesmen Standar Siswa Kota Semarang', tx, y + PAD + 5.8);

  // Nama sekolah: perkecil font sampai maksimal 2 baris, tanpa dipotong
  let sz = 7.5;
  gaya(doc, INK, 'bold', sz);
  let lines = doc.splitTextToSize(s.namaSekolah, tw);
  while (lines.length > 2 && sz > 5.5) {
    sz -= 0.5;
    gaya(doc, INK, 'bold', sz);
    lines = doc.splitTextToSize(s.namaSekolah, tw);
  }
  const baseSekolah = y + PAD + 9.2;
  doc.text(lines, tx, baseSekolah);

  const bawahTeks = baseSekolah + (lines.length - 1) * sz * 0.41 + 1.2;
  const bawahHeader = Math.max(y + PAD + (logoData ? logo.h : 0), bawahTeks);
  doc.setDrawColor(...LINE);
  doc.setLineWidth(0.3);
  doc.line(x + PAD, bawahHeader + 1.2, x + w - PAD, bawahHeader + 1.2);

  // ----- Data murid -----
  const LABEL_W = 19;
  const colonX = x + PAD + LABEL_W;
  const valX = colonX + 2.5;
  const valW = x + w - PAD - valX;
  let yy = bawahHeader + 5;

  const field = (label, value, ukuranNilai) => {
    gaya(doc, MUTED, 'normal', 7);
    doc.text(label, x + PAD, yy);
    doc.text(':', colonX, yy);
    gaya(doc, INK, 'bold', ukuranNilai);
    const isi = doc.splitTextToSize(String(value), valW);
    doc.text(isi, valX, yy);
    yy += isi.length * ukuranNilai * 0.41 + 1.4;
  };

  field('Nama Murid', s.namaMurid, 8.5);
  field('Kelas', info.kelas, 8);
  field('Ruang', s.ruang || '-', 8);
  field('Gel / Sesi', 'Gel. ' + s.gelombang + ' / Sesi ' + s.sesi + ' (' + info.jam + ' WIB)', 8);

  // ----- Jadwal ujian -----
  const boxX = x + PAD, boxW = w - PAD * 2;
  const BADGE_W = 12;
  const mapelX = boxX + 2.5 + BADGE_W + 2.5;
  const MAPEL_W = 26;
  const tglX = mapelX + MAPEL_W + 2;
  const tglW = boxX + boxW - 2.5 - tglX;

  const rowsJadwal = info.hari.map((h, i) => {
    gaya(doc, INK, 'bold', 7.5);
    const mLines = doc.splitTextToSize(h.mapel || '-', MAPEL_W);
    gaya(doc, INK, 'normal', 7);
    const tLines = doc.splitTextToSize(singkat(h.nama + ', ' + h.tgl), tglW);
    const n = Math.max(mLines.length, tLines.length);
    return { urut: i + 1, mLines, tLines, tinggi: n * 7.5 * 0.41 + 1.6 };
  });

  const jadwalH = rowsJadwal.reduce((a, r) => a + r.tinggi, 0) + 2.5;
  doc.setDrawColor(...LINE);
  doc.setFillColor(255, 255, 255);
  doc.roundedRect(boxX, yy, boxW, jadwalH, 1.5, 1.5, 'S');

  let ry = yy + 1.25;
  rowsJadwal.forEach(r => {
    const base = ry + 2.8;
    doc.setFillColor(...BADGE);
    doc.roundedRect(boxX + 2.5, base - 2.6, BADGE_W, 3.8, 1.2, 1.2, 'F');
    gaya(doc, [255, 255, 255], 'bold', 5.8);
    doc.text('Hari ' + r.urut, boxX + 2.5 + BADGE_W / 2, base, { align: 'center' });

    gaya(doc, INK, 'bold', 7.5);
    doc.text(r.mLines, mapelX, base);

    gaya(doc, INK, 'normal', 7);
    doc.text(r.tLines, boxX + boxW - 2.5, base, { align: 'right' });

    ry += r.tinggi;
  });
  yy += jadwalH + 2;

  // ----- Nomor peserta & password -----
  const CRED_H = 13;
  doc.setDrawColor(...LINE);
  doc.roundedRect(boxX, yy, boxW, CRED_H, 1.5, 1.5, 'S');

  [['Nomor Peserta', s.nisn], ['Password', s.nisn]].forEach((c, i) => {
    const by = yy + 5 + i * 5.5;
    gaya(doc, INK, 'bold', 7);
    doc.text(c[0], boxX + 3, by);
    doc.text(':', boxX + 28, by);
    doc.setFont('courier', 'bold');
    doc.setFontSize(9.5);
    doc.setTextColor(...INK);
    doc.text(c[1], boxX + 31, by);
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
  const R = 195;

  // Kop: logo proporsional di kiri, judul di tengah
  doc.setTextColor(0, 0, 0);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(12);
  doc.text('DAFTAR HADIR PESERTA', 105, 16, { align: 'center' });
  doc.text('ASESMEN STANDAR SISWA KOTA SEMARANG', 105, 22, { align: 'center' });
  doc.text('TAHUN ' + TAHUN_DAFTAR_HADIR, 105, 28, { align: 'center' });
  if (logoData) {
    const logo = ukuranLogo(18, 40);
    doc.addImage(logoData, 'PNG', L, 10, logo.w, logo.h);
  }

  doc.setFontSize(9.5);
  const meta = [
    ['SEKOLAH', g.namaSekolah, 'SESI', g.sesi],
    ['MATA PELAJARAN', g.mapel, 'PUKUL', g.jam],
    ['TANGGAL', g.tgl, 'KELAS', String(g.kelas)]
  ];
  meta.forEach((m, i) => {
    const y = 42 + i * 8;
    doc.setFont('helvetica', 'bold');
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
    doc.line(139, y + 1.2, R, y + 1.2);
  });

  // Baris ruang
  doc.setFont('helvetica', 'bold');
  doc.text('RUANG', L, 66);
  doc.text(':', L + 42, 66);
  doc.setFont('helvetica', 'normal');
  doc.text(potong(doc, g.ruang, 90), L + 45, 66);
  doc.line(L + 45, 67.2, L + 105, 67.2);

  doc.autoTable({
    startY: 74,
    margin: { left: L, right: 15 },
    head: [['No.', 'Nomor Peserta', 'Nama Peserta', 'Tanda Tangan']],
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

  // Rekap kehadiran
  let y = doc.lastAutoTable.finalY + 8;
  const BUTUH = 22 + 34; // rekap + blok tanda tangan
  if (y + BUTUH > 285) { doc.addPage(); y = 20; }

  doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5);
  ['Jumlah Peserta yang Seharusnya Hadir', 'Jumlah Peserta yang Tidak Hadir', 'Jumlah Peserta Hadir'].forEach((t, i) => {
    doc.text(t, L, y + i * 6);
    doc.text(': ______ peserta', L + 70, y + i * 6);
  });

  // Blok tanda tangan: Proktor di kiri, Pengawas di kanan, lebar cukup untuk nama panjang
  const sy = y + 22;
  const kolom = [
    { x: 15, label: 'Proktor' },
    { x: 115, label: 'Pengawas' }
  ];
  kolom.forEach(k => {
    const pusat = k.x + 40;
    doc.setFont('helvetica', 'bold'); doc.setFontSize(9);
    doc.text(k.label, pusat, sy, { align: 'center' });

    // Garis nama (ruang tanda tangan ada di atasnya)
    doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5);
    doc.setLineWidth(0.2);
    doc.line(k.x + 5, sy + 18, k.x + 75, sy + 18);
    doc.text('Nama lengkap', k.x + 5, sy + 21.5);

    // Garis NIP
    doc.text('NIP.', k.x + 5, sy + 27);
    doc.line(k.x + 16, sy + 27, k.x + 75, sy + 27);
  });
}
