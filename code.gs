/**
 * PRE-TEST & POST-TEST BIMTEK PID DAN AI
 * SMAN 23 Maluku Tengah
 *
 * Backend Google Apps Script (Web App).
 * - Kunci jawaban disimpan di sini (tidak ikut terunggah ke GitHub publik).
 * - Penilaian dilakukan di server, hasil disimpan ke Google Sheets.
 *
 * CARA PAKAI:
 * 1. Buka script.google.com > Proyek baru, tempel seluruh kode ini ke Code.gs
 * 2. Pilih fungsi setup() lalu klik Run (setujui izin akses) -> membuat sheet "Hasil" dan "Rekap"
 * 3. Deploy > Deployment baru > Jenis: Aplikasi web
 *      - Jalankan sebagai: Saya (akun Anda)
 *      - Yang memiliki akses: Siapa saja
 * 4. Salin URL Web App (berakhiran /exec) dan tempel ke SCRIPT_URL di index.html
 * 5. Setiap mengubah kode ini: Deploy > Kelola deployment > Edit > Versi baru > Deploy
 */

const SPREADSHEET_ID = '1WThFnZaH2ssJbiAUyM087bSdkZw-MSWeVfFCW2MrMh0';
const SHEET_HASIL = 'Hasil';
const SHEET_REKAP = 'Rekap';
const TIMEZONE = 'Asia/Jayapura'; // WIT
const JENIS_TES = ['Pre-test', 'Post-test'];

// Kunci jawaban soal 1-15
const KUNCI = ['B', 'C', 'B', 'A', 'D', 'C', 'B', 'D', 'A', 'C', 'D', 'A', 'B', 'C', 'A'];

// Pemetaan kelompok materi (indeks soal berbasis 0)
const KELOMPOK = [
  { nama: 'Materi 2: Perancangan pembelajaran interaktif', dari: 0, sampai: 4 },
  { nama: 'Materi 3: Pengembangan media dan ekosistem digital', dari: 5, sampai: 9 },
  { nama: 'Materi 4: Asesmen, umpan balik, dan refleksi', dari: 10, sampai: 14 }
];

/* ------------------------------------------------------------------ */
/*  Endpoint                                                           */
/* ------------------------------------------------------------------ */

function doGet() {
  return json_({ ok: true, pesan: 'Web App Pre/Post-test aktif.' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);

    const data = JSON.parse(e.postData.contents);
    const nama = String(data.nama || '').trim().replace(/\s+/g, ' ');
    const mapel = String(data.mapel || '').trim().replace(/\s+/g, ' ');
    const jenis = String(data.jenis || '').trim();
    const jawaban = Array.isArray(data.jawaban) ? data.jawaban : [];
    const durasi = Math.max(0, Math.round(Number(data.durasi) || 0));
    const waktuHabis = data.waktuHabis === true;

    if (!nama || nama.length > 100) return json_({ ok: false, pesan: 'Nama wajib diisi (maksimal 100 karakter).' });
    if (!mapel || mapel.length > 100) return json_({ ok: false, pesan: 'Mata pelajaran wajib diisi (maksimal 100 karakter).' });
    if (JENIS_TES.indexOf(jenis) === -1) return json_({ ok: false, pesan: 'Jenis tes tidak valid.' });
    if (jawaban.length !== KUNCI.length) return json_({ ok: false, pesan: 'Data jawaban tidak lengkap.' });

    const sheet = getSheetHasil_();

    // Cegah pengiriman ganda (nama + jenis tes yang sama)
    const last = sheet.getLastRow();
    if (last > 1) {
      const existing = sheet.getRange(2, 2, last - 1, 3).getValues(); // kolom B..D
      const kunciNama = nama.toLowerCase();
      for (let i = 0; i < existing.length; i++) {
        if (String(existing[i][0]).toLowerCase() === kunciNama && existing[i][2] === jenis) {
          return json_({
            ok: false,
            duplikat: true,
            pesan: 'Nama ini sudah tercatat mengerjakan ' + jenis + '. Hubungi panitia jika perlu mengulang.'
          });
        }
      }
    }

    // Penilaian
    const bersih = jawaban.map(function (j) {
      const h = String(j || '').toUpperCase();
      return ['A', 'B', 'C', 'D'].indexOf(h) > -1 ? h : '';
    });
    let benar = 0;
    const benarPerSoal = bersih.map(function (j, i) {
      const b = j === KUNCI[i];
      if (b) benar++;
      return b;
    });
    const skor = Math.round((benar / KUNCI.length) * 10000) / 100;

    const kelompok = KELOMPOK.map(function (k) {
      let b = 0;
      for (let i = k.dari; i <= k.sampai; i++) if (benarPerSoal[i]) b++;
      return { nama: k.nama, benar: b, total: k.sampai - k.dari + 1 };
    });

    const sekarang = new Date();
    const baris = [
      Utilities.formatDate(sekarang, TIMEZONE, 'yyyy-MM-dd HH:mm:ss'),
      nama,
      mapel,
      jenis,
      Utilities.formatDate(sekarang, TIMEZONE, 'dd/MM/yyyy'),
      durasi,
      benar,
      skor,
      kelompok[0].benar,
      kelompok[1].benar,
      kelompok[2].benar,
      waktuHabis ? 'Waktu habis' : 'Selesai'
    ].concat(bersih.map(function (j) { return j || '-'; }));

    sheet.appendRow(baris);
    SpreadsheetApp.flush();

    return json_({ ok: true, skor: skor, benar: benar, total: KUNCI.length, kelompok: kelompok });
  } catch (err) {
    return json_({ ok: false, pesan: 'Terjadi kesalahan server: ' + err.message });
  } finally {
    try { lock.releaseLock(); } catch (x) { /* abaikan */ }
  }
}

/* ------------------------------------------------------------------ */
/*  Setup sheet (jalankan sekali dari editor)                          */
/* ------------------------------------------------------------------ */

function setup() {
  getSheetHasil_();
  setupRekap_();
}

function getSheetHasil_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_HASIL);
  if (!sheet) sheet = ss.insertSheet(SHEET_HASIL);

  if (sheet.getLastRow() === 0) {
    const header = [
      'Timestamp', 'Nama', 'Mata Pelajaran', 'Jenis Tes', 'Tanggal', 'Durasi (detik)',
      'Jumlah Benar', 'Skor', 'Materi 2 (dari 5)', 'Materi 3 (dari 5)', 'Materi 4 (dari 5)', 'Status'
    ];
    for (let i = 1; i <= KUNCI.length; i++) header.push('Soal ' + i);

    sheet.getRange(1, 1, 1, header.length).setValues([header])
      .setFontWeight('bold').setBackground('#0B3C49').setFontColor('#FFFFFF')
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    sheet.setFrozenRows(1);
    sheet.setFrozenColumns(2);
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 200);
    sheet.setColumnWidth(3, 160);
    sheet.getRange('B:C').setNumberFormat('@'); // simpan sebagai teks
  }
  return sheet;
}

function setupRekap_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_REKAP);
  if (!sheet) sheet = ss.insertSheet(SHEET_REKAP);
  sheet.clear();

  sheet.getRange('A1:E1').setValues([['Nama', 'Skor Pre-test', 'Skor Post-test', 'Peningkatan', 'Keterangan']])
    .setFontWeight('bold').setBackground('#0B3C49').setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidths(2, 3, 120);
  sheet.setColumnWidth(5, 160);

  // Daftar nama unik otomatis dari sheet Hasil
  sheet.getRange('A2').setFormula('=IFERROR(SORT(UNIQUE(FILTER(Hasil!B2:B, Hasil!B2:B<>""))),"")');

  const jumlahBaris = 300;
  const f = [];
  for (let r = 2; r <= jumlahBaris + 1; r++) {
    f.push([
      '=IF($A' + r + '="","",IFERROR(AVERAGEIFS(Hasil!$H:$H,Hasil!$B:$B,$A' + r + ',Hasil!$D:$D,"Pre-test"),"-"))',
      '=IF($A' + r + '="","",IFERROR(AVERAGEIFS(Hasil!$H:$H,Hasil!$B:$B,$A' + r + ',Hasil!$D:$D,"Post-test"),"-"))',
      '=IF($A' + r + '="","",IF(AND(ISNUMBER(B' + r + '),ISNUMBER(C' + r + ')),C' + r + '-B' + r + ',"-"))',
      '=IF($A' + r + '="","",IF(ISNUMBER(D' + r + '),IF(D' + r + '>0,"Meningkat",IF(D' + r + '=0,"Tetap","Menurun")),"Belum lengkap"))'
    ]);
  }
  sheet.getRange(2, 2, jumlahBaris, 4).setFormulas(f);
  sheet.getRange(2, 2, jumlahBaris, 3).setNumberFormat('0.0');

  // Ringkasan rata-rata
  sheet.getRange('G1:H1').setValues([['Ringkasan', 'Nilai']]).setFontWeight('bold')
    .setBackground('#1B7F8C').setFontColor('#FFFFFF');
  sheet.getRange('G2:G5').setValues([['Rata-rata Pre-test'], ['Rata-rata Post-test'], ['Rata-rata peningkatan'], ['Jumlah peserta']]);
  sheet.getRange('H2:H5').setFormulas([
    ['=IFERROR(AVERAGEIF(Hasil!D:D,"Pre-test",Hasil!H:H),"-")'],
    ['=IFERROR(AVERAGEIF(Hasil!D:D,"Post-test",Hasil!H:H),"-")'],
    ['=IFERROR(H3-H2,"-")'],
    ['=IFERROR(COUNTA(UNIQUE(FILTER(Hasil!B2:B, Hasil!B2:B<>""))),0)']
  ]);
  sheet.getRange('H2:H4').setNumberFormat('0.0');
  sheet.setColumnWidth(7, 180);
}
