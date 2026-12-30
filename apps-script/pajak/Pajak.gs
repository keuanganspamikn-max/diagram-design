/**
 * Menu "Pajak" untuk Google Sheet monitoring dokumen.
 * Cara pasang: lihat README.md di folder ini.
 *
 * Semua file di satu project Apps Script berbagi nama global, jadi isi file ini
 * dibungkus dalam satu objek (PajakMenu). File ini sengaja TIDAK punya onOpen:
 * panggil menuPajak() dari onOpen yang sudah ada.
 */

function menuPajak() {
  SpreadsheetApp.getUi().createMenu('Pajak')
    .addItem('Upload Coretax', 'pajakDialogUpload')
    .addItem('Unduh PJK-02/04', 'pajakDialogPjk')
    .addItem('Unduh import BPPU', 'pajakDialogBppu')
    .addToUi();
}

function pajakDialogUpload() { PajakMenu.dialogUpload(); }
function pajakDialogPjk() { PajakMenu.dialogUnduh('pjk'); }
function pajakDialogBppu() { PajakMenu.dialogUnduh('bppu'); }

// Dipanggil dari dialog lewat google.script.run.
function pajakProsesUpload(nama, base64, simpan) { return PajakMenu.prosesUpload(nama, base64, simpan); }
function pajakUnduh(jenis, bulan, tahun) { return PajakMenu.unduh(jenis, bulan, tahun); }

var PajakMenu = (function () {
  'use strict';

  var BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus',
    'September', 'Oktober', 'November', 'Desember'];
  var BULAN_EN = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august',
    'september', 'october', 'november', 'december'];

  /*
   * Kolom tujuan. k = nomor kolom di Sheet (1 = A), h = judul kolom.
   * jenis: teks | npwp | rupiah | tahun | tanggal | bulan | ya
   * status: true  = boleh diperbarui pada baris yang sudah ada
   * nilai: true   = tidak pernah diperbarui, tapi dilaporkan kalau berbeda
   * Kolom yang tidak ada di daftar ini (kolom rumus) tidak pernah ditulis.
   */
  var TUJUAN = [
    {
      tab: 'Pajak Masukan', barisJudul: 3, kunci: 'Nomor Faktur Pajak', awalan: 'faktur',
      kolom: [
        { k: 1, h: 'NPWP Penjual', jenis: 'npwp' },
        { k: 2, h: 'Nama Penjual', jenis: 'teks' },
        { k: 3, h: 'Nomor Faktur Pajak', jenis: 'faktur' },
        { k: 4, h: 'Tanggal Faktur Pajak', jenis: 'tanggal' },
        { k: 5, h: 'Masa Pajak', jenis: 'bulan' },
        { k: 6, h: 'Tahun', jenis: 'tahun' },
        { k: 7, h: 'Masa Pajak Pengkreditkan', alias: ['Masa Pajak Pengkreditan'], jenis: 'bulan', kosong: true, status: true },
        { k: 8, h: 'Tahun Pajak Pengkreditan', alias: ['Tahun Pajak Pengkreditkan'], jenis: 'tahun', kosong: true, status: true },
        { k: 9, h: 'Status Faktur', jenis: 'kode', status: true },
        { k: 10, h: 'Harga Jual/Penggantian/DPP', jenis: 'rupiah', nilai: true },
        { k: 11, h: 'DPP Nilai Lain/DPP', jenis: 'rupiah', nilai: true },
        { k: 12, h: 'PPN', jenis: 'rupiah', nilai: true },
        { k: 13, h: 'PPnBM', jenis: 'rupiah', kosong: true },
        { k: 14, h: 'Perekam', jenis: 'teks' },
        { k: 15, h: 'Referensi', jenis: 'teks' },
        { k: 16, h: 'Nomor SP2D', jenis: 'teks' },
        { k: 17, h: 'Valid', jenis: 'ya', kosong: true, status: true },
        { k: 18, h: 'Dilaporkan', jenis: 'ya', kosong: true, status: true },
        { k: 19, h: 'Dilaporkan oleh Penjual', jenis: 'ya', kosong: true, status: true }
      ],
      utama: 9
    },
    {
      tab: 'PPh 23 & 4 Ayat 2 Coretax', barisJudul: 1, kunci: 'Nomor Pemotongan', awalan: 'bupot',
      kolom: [
        { k: 1, h: 'No', jenis: 'urut' },
        { k: 2, h: 'Masa Pajak', jenis: 'bulan' },
        { k: 3, h: 'Tahun Pajak', jenis: 'tahun' },
        { k: 4, h: 'Nomor Pemotongan', jenis: 'bupot' },
        { k: 5, h: 'Status', jenis: 'teks', status: true },
        { k: 6, h: 'Status Lanjutan', jenis: 'teks', status: true },
        { k: 7, h: 'Nomor Identitas Sub Unit Organisasi', jenis: 'teks' },
        { k: 8, h: 'Jenis Pajak', jenis: 'teks' },
        { k: 9, h: 'Kode Objek Pajak', jenis: 'teks' },
        { k: 10, h: 'Nomor Identitas WP', jenis: 'npwp' },
        { k: 11, h: 'Nama', jenis: 'teks' },
        { k: 12, h: 'Pengenaan Pajak (Rp)', jenis: 'rupiah', nilai: true },
        { k: 13, h: 'Pajak Penghasilan (Rp)', jenis: 'rupiah', nilai: true },
        { k: 14, h: 'Fasilitas Pajak', jenis: 'teks' },
        { k: 17, h: 'Nomor Dokumen Referensi (tempel dari export)', alias: ['Nomor Dokumen Referensi'], jenis: 'teks' }
      ],
      utama: 5
    }
  ];

  var FORMAT = { rupiah: '#,##0', tahun: '0', urut: '0', tanggal: 'dd/mm/yyyy', ya: 'General' }; // selain ini teks

  // ---------- Pengubah nilai (tanpa layanan Google, diuji di pajak.test.js) ----------

  function normal(s) { return String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, ''); }

  function bersih(v) {
    if (typeof v !== 'string') return v == null ? '' : v;
    var s = v.replace(/\u00a0/g, ' ').trim();
    var m = s.match(/^="(.*)"$/);           // ="0012" (cara lama menjaga angka nol)
    if (m) s = m[1];
    return s.replace(/^'/, '');
  }

  function keAngka(v) {
    if (typeof v === 'number') return v;
    var s = String(v).replace(/^rp\.?\s*/i, '').replace(/\s/g, '');
    var neg = /^-|^\(.*\)$/.test(s);
    s = s.replace(/^[-(]|\)$/g, '');
    var hasil;
    if (/^\d+$/.test(s)) hasil = s;
    else if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) hasil = s.replace(/\./g, '').replace(',', '.');
    else if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) hasil = s.replace(/,/g, '');
    else if (/^\d+[.,]\d+$/.test(s)) hasil = s.replace(',', '.');
    else throw new Error('bukan angka: "' + v + '"');
    return (neg ? -1 : 1) * Number(hasil);
  }

  // Tanggal disimpan sebagai nomor seri Sheets supaya tidak bergeser karena zona waktu.
  function seri(th, bl, tg) {
    var t = new Date(Date.UTC(th, bl - 1, tg));
    if (t.getUTCFullYear() !== th || t.getUTCMonth() !== bl - 1 || t.getUTCDate() !== tg) return null;
    return t.getTime() / 86400000 + 25569;
  }

  function nomorBulan(s) {
    s = String(s).trim().toLowerCase();
    if (/^\d{1,2}$/.test(s)) return +s >= 1 && +s <= 12 ? +s : 0;
    if (s.length < 3) return 0;
    for (var i = 0; i < 12; i++) {
      if (BULAN[i].toLowerCase().indexOf(s) === 0 || BULAN_EN[i].indexOf(s) === 0) return i + 1;
    }
    return 0;
  }

  function keTanggal(v) {
    var hasil = null, m;
    if (typeof v === 'number') hasil = v > 36526 && v < 73051 ? Math.floor(v) : null; // tahun 2000-2099
    else if ((m = String(v).match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ]00:00(?::00(?:\.0+)?)?)?$/))) hasil = seri(+m[1], +m[2], +m[3]);
    else if ((m = String(v).match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})(?: 00[:.]00(?:[:.]00)?)?$/))) hasil = seri(+m[3], +m[2], +m[1]);
    else if ((m = String(v).match(/^(\d{1,2})[ -]([A-Za-z]+)[ -](\d{4})$/)) && nomorBulan(m[2])) hasil = seri(+m[3], nomorBulan(m[2]), +m[1]);
    if (hasil === null) throw new Error('tanggal tidak dikenali: "' + v + '"');
    return hasil;
  }

  function digit(v, minimal, panjang, label) {
    // Excel hanya menyimpan 15 digit, jadi nomor 16 digit ke atas yang tersimpan sebagai angka sudah rusak.
    if (typeof v === 'number' ? v >= 1e15 : /^\d+([.,]\d+)?e\+?\d+$/i.test(v)) {
      throw new Error(label + ' tersimpan sebagai angka sehingga digitnya rusak, unduh ulang dari Coretax tanpa dibuka di Excel');
    }
    var d = String(v).replace(/[.\-\s]/g, '');
    if (!/^\d+$/.test(d) || d.length < minimal || d.length > panjang) throw new Error(label + ' tidak valid: "' + v + '"');
    while (d.length < panjang) d = '0' + d;
    return d;
  }

  function ubah(kol, v) {
    v = bersih(v);
    if (v === '' || (v === '-' && kol.jenis !== 'teks')) {
      if (kol.kosong || kol.jenis === 'teks') return '';
      throw new Error('kosong');
    }
    switch (kol.jenis) {
      case 'rupiah': return keAngka(v);
      case 'tanggal': return keTanggal(v);
      case 'npwp': return digit(v, 13, 16, 'NPWP/NIK');
      case 'faktur': return digit(v, 16, 17, 'nomor faktur');
      case 'bupot':
        if (typeof v === 'number' || !/^[A-Za-z0-9]+$/.test(v)) throw new Error('nomor pemotongan tidak valid: "' + v + '"');
        return v.toUpperCase();
      case 'tahun':
        if (!/^20\d\d$/.test(String(v))) throw new Error('tahun tidak dikenali: "' + v + '"');
        return Number(v);
      case 'bulan':
        if (!nomorBulan(v)) throw new Error('bulan tidak dikenali: "' + v + '"');
        return BULAN[nomorBulan(v) - 1];
      case 'ya':
        if (/^(true|1|ya|yes|y|valid|sudah)$/i.test(String(v))) return true;
        if (/^(false|0|tidak|no|n|invalid|belum)$/i.test(String(v))) return false;
        throw new Error('bukan ya/tidak: "' + v + '"');
      case 'kode': return String(v).toUpperCase();
      default: return String(v);
    }
  }

  // Kunci pembanding. Faktur memakai 16 digit terakhir, sama dengan kolom "Kunci NSFP" di Sheet.
  function kunci(tujuan, v) {
    v = String(v == null ? '' : v).trim();
    return tujuan.awalan === 'faktur' ? v.replace(/\D/g, '').slice(-16) : v.toUpperCase();
  }

  function kolomKunci(tujuan) {
    return tujuan.kolom.filter(function (c) { return c.h === tujuan.kunci; })[0];
  }

  // ---------- Baca file ----------

  function bacaCsv(teks) {
    teks = teks.replace(/^\ufeff/, '');
    var awal = teks.split(/\r?\n/).slice(0, 10).join('\n'), sep = ',';
    [';', '\t'].forEach(function (s) { if (awal.split(s).length > awal.split(sep).length) sep = s; });
    var hasil = [], baris = [], sel = '', kutip = false;
    for (var i = 0; i < teks.length; i++) {
      var c = teks[i];
      if (kutip) {
        if (c !== '"') sel += c;
        else if (teks[i + 1] === '"') { sel += '"'; i++; }
        else kutip = false;
      } else if (c === '"' && (sel === '' || sel === '=')) {
        kutip = true; sel = '';
      } else if (c === sep) { baris.push(sel); sel = ''; }
      else if (c === '\n') { baris.push(sel); hasil.push(baris); baris = []; sel = ''; }
      else if (c !== '\r') sel += c;
    }
    if (kutip) throw new Error('File CSV terpotong (tanda kutip tidak ditutup).');
    if (sel !== '' || baris.length) { baris.push(sel); hasil.push(baris); }
    return hasil;
  }

  function dariXml(s) {
    return s.replace(/&#x([0-9a-f]+);/gi, function (_, x) { return String.fromCodePoint(parseInt(x, 16)); })
      .replace(/&#(\d+);/g, function (_, x) { return String.fromCodePoint(+x); })
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }

  function teksT(xml) { // gabungan semua <t>, tanpa teks fonetik
    var hasil = '', re = /<(?:\w+:)?t(?:\s[^>]*[^>\/])?>([\s\S]*?)<\/(?:\w+:)?t>/g, m;
    xml = xml.replace(/<(?:\w+:)?rPh[\s\S]*?<\/(?:\w+:)?rPh>/g, '');
    while ((m = re.exec(xml))) hasil += dariXml(m[1]);
    return hasil;
  }

  // file: { 'xl/worksheets/sheet1.xml': '...' }. Hasil: satu tabel per lembar.
  function bacaXlsx(file) {
    var bersama = [], m, re = /<(?:\w+:)?si\s*\/>|<(?:\w+:)?si>([\s\S]*?)<\/(?:\w+:)?si>/g;
    while ((m = re.exec(file['xl/sharedStrings.xml'] || ''))) bersama.push(teksT(m[1] || ''));
    return Object.keys(file).filter(function (n) { return /^xl\/worksheets\/[^\/]+\.xml$/.test(n); }).sort().map(function (n) {
      var baris = [], reB = /<(?:\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g, b;
      while ((b = reB.exec(file[n]))) {
        var r = [], reS = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g, s;
        while ((s = reS.exec(b[2] || ''))) {
          var ref = s[1].match(/\br="([A-Z]+)\d+"/), t = (s[1].match(/\bt="(\w+)"/) || [])[1], isi = s[2] || '';
          var kol = ref ? ref[1].split('').reduce(function (a, h) { return a * 26 + h.charCodeAt(0) - 64; }, 0) - 1 : r.length;
          var v = (isi.match(/<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/) || [])[1], nilai;
          if (t === 'inlineStr') nilai = teksT(isi);
          else if (v == null) nilai = '';
          else if (t === 's') nilai = bersama[+v];
          else if (t === 'b') nilai = v === '1' ? 'TRUE' : 'FALSE';
          else if (t && t !== 'n') nilai = dariXml(v);
          else nilai = Number(v);
          while (r.length < kol) r.push('');
          r[kol] = nilai;
        }
        baris.push(r);
      }
      return baris;
    });
  }

  // ---------- Kenali dan periksa export ----------

  function cocok(kol, judul) {
    return [kol.h].concat(kol.alias || []).some(function (h) { return normal(h) === normal(judul); });
  }

  function bacaExport(tabelTabel) {
    for (var t = 0; t < tabelTabel.length; t++) {
      for (var i = 0; i < Math.min(15, tabelTabel[t].length); i++) {
        for (var j = 0; j < TUJUAN.length; j++) {
          var ada = tabelTabel[t][i].some(function (h) { return cocok(kolomKunci(TUJUAN[j]), h); });
          if (ada) return periksaIsi(TUJUAN[j], tabelTabel[t], i);
        }
      }
    }
    throw new Error('File ini bukan export Pajak Masukan atau bupot PPh. Kolom "Nomor Faktur Pajak" atau "Nomor Pemotongan" tidak ditemukan.');
  }

  function periksaIsi(tujuan, tabel, iJudul) {
    var judul = tabel[iJudul], posisi = {}, hilang = [], ganda = [], dipakai = {};
    tujuan.kolom.forEach(function (c) {
      var di = [];
      judul.forEach(function (h, i) { if (cocok(c, h)) di.push(i); });
      if (di.length) { posisi[c.k] = di[0]; dipakai[di[0]] = true; }
      else if (c.jenis !== 'urut') hilang.push(c.h);
      if (di.length > 1) ganda.push(c.h);
    });
    if (hilang.length || ganda.length) {
      throw new Error('Judul kolom file tidak sama dengan tab "' + tujuan.tab + '".' +
        (hilang.length ? ' Tidak ditemukan: ' + hilang.join(', ') + '.' : '') +
        (ganda.length ? ' Muncul lebih dari sekali: ' + ganda.join(', ') + '.' : ''));
    }

    var salah = [], baris = [], dilihat = {}, tanpaNomor = 0, gandaIsi = 0, kk = kolomKunci(tujuan);
    tabel.slice(iJudul + 1).forEach(function (r, n) {
      var letak = 'baris ' + (iJudul + n + 2);
      if (!r.some(function (v) { return bersih(v) !== ''; })) return;
      if (bersih(r[posisi[kk.k]]) === '') { tanpaNomor++; return; } // mis. baris total
      var data = {}, beres = true;
      tujuan.kolom.forEach(function (c) {
        if (c.jenis === 'urut') return;
        try { data[c.k] = ubah(c, r[posisi[c.k]]); }
        catch (e) { beres = false; salah.push(letak + ', ' + c.h + ': ' + e.message); }
      });
      if (!beres) return;
      var key = kunci(tujuan, data[kk.k]), sebelum = dilihat[key];
      if (sebelum) {
        if (JSON.stringify(sebelum) !== JSON.stringify(data)) salah.push(letak + ': nomor ' + data[kk.k] + ' muncul dua kali dengan isi berbeda');
        gandaIsi++;
        return;
      }
      dilihat[key] = data;
      baris.push({ kunci: key, data: data });
    });
    if (salah.length) {
      throw new Error('Ada ' + salah.length + ' isi yang tidak terbaca:\n' + salah.slice(0, 10).join('\n') + (salah.length > 10 ? '\n...' : ''));
    }
    if (!baris.length) throw new Error('File tidak berisi data.');
    return {
      tujuan: tujuan, baris: baris, tanpaNomor: tanpaNomor, ganda: gandaIsi,
      kolomLain: judul.filter(function (h, i) { return bersih(h) !== '' && !dipakai[i] && normal(h) !== 'no'; })
    };
  }

  // isi: baris data di Sheet mulai tepat di bawah judul. Hanya menghitung, tidak menulis.
  function rencana(hasil, isi) {
    var tujuan = hasil.tujuan, kk = kolomKunci(tujuan), ada = {}, terakhir = 0, urut = 0;
    isi.forEach(function (r, i) {
      if (tujuan.kolom.some(function (c) { return r[c.k - 1] !== '' && r[c.k - 1] != null; })) terakhir = i + 1;
      var key = kunci(tujuan, r[kk.k - 1]);
      if (key && !(key in ada)) ada[key] = i;
      if (tujuan.kolom[0].jenis === 'urut') urut = Math.max(urut, Number(r[0]) || 0);
    });

    var baru = [], ubahan = [], berubah = [], beda = [], lewat = 0;
    hasil.baris.forEach(function (b) {
      if (!(b.kunci in ada)) {
        if (tujuan.kolom[0].jenis === 'urut') b.data[1] = ++urut;
        baru.push(b.data);
        return;
      }
      var i = ada[b.kunci], lama = isi[i], perubahan = [], nomor = b.data[kk.k];
      var baca = function (c) { try { return ubah(c, lama[c.k - 1]); } catch (e) { return lama[c.k - 1]; } };
      var utama = tujuan.kolom.filter(function (c) { return c.k === tujuan.utama; })[0];
      var statusGanti = normal(baca(utama)) !== normal(b.data[utama.k]);
      tujuan.kolom.forEach(function (c) {
        var a = baca(c), z = b.data[c.k];
        if (c.nilai && Math.abs((Number(a) || 0) - z) > 1) beda.push(nomor + ' (' + c.h + ')');
        if (!c.status || normal(a) === normal(z)) return;
        // Sel kosong di export hanya menghapus isi Sheet kalau status utamanya memang berubah.
        if (z === '' && !(statusGanti && c.k !== utama.k)) return;
        ubahan.push({ i: i, kol: c, nilai: z });
        perubahan.push(c.h + ': ' + (tampil(a) || 'kosong') + ' menjadi ' + (tampil(z) || 'kosong'));
      });
      if (perubahan.length) berubah.push(nomor + ' (' + perubahan.join('; ') + ')'); else lewat++;
    });
    return { baru: baru, ubahan: ubahan, berubah: berubah, beda: beda, lewat: lewat, terakhir: terakhir };
  }

  function tampil(v) { return v === true ? 'Ya' : v === false ? 'Tidak' : String(v); }

  function peringatan(hasil, r) {
    var p = [], daftar = function (a) { return a.slice(0, 10).join(', ') + (a.length > 10 ? ', dan ' + (a.length - 10) + ' lagi' : ''); };
    if (r.beda.length) p.push('Nilai rupiah di export berbeda dengan Sheet dan tidak diubah, cek manual: ' + daftar(r.beda));
    if (hasil.tujuan.awalan === 'bupot') {
      // Rumus BPPU hanya menganggap bupot tidak aktif kalau statusnya mengandung kata "batal".
      var asing = {};
      hasil.baris.forEach(function (b) { if (!/^(normal|pembetulan)$|batal/i.test(b.data[5])) asing[b.data[5] || 'kosong'] = true; });
      if (Object.keys(asing).length) p.push('Status bupot yang belum dikenal: ' + Object.keys(asing).join(', ') + '. Tab BPPU tetap menganggapnya aktif.');
    }
    if (hasil.ganda) p.push(hasil.ganda + ' baris ganda di dalam file dihitung sekali');
    if (hasil.tanpaNomor) p.push(hasil.tanpaNomor + ' baris tanpa nomor dilewati (mis. baris total)');
    if (hasil.kolomLain.length) p.push('Kolom export yang tidak dipakai: ' + hasil.kolomLain.join(', '));
    return p;
  }

  // ---------- Tulis xlsx ----------
  // Sel: angka, teks, { tgl: seri }, { rp: angka }, atau { judul: teks }.

  function keXml(s) {
    return String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function huruf(n) { return (n > 26 ? huruf(Math.floor((n - 1) / 26)) : '') + String.fromCharCode(65 + (n - 1) % 26); }

  function buatXlsx(lembar) {
    var XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    var NS = 'http://schemas.openxmlformats.org/', M = NS + 'spreadsheetml/2006/main', R = NS + 'officeDocument/2006/relationships';
    var file = {
      '[Content_Types].xml': XML + '<Types xmlns="' + NS + 'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        lembar.map(function (_, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join('') + '</Types>',
      '_rels/.rels': XML + '<Relationships xmlns="' + NS + 'package/2006/relationships"><Relationship Id="rId1" Type="' + R + '/officeDocument" Target="xl/workbook.xml"/></Relationships>',
      'xl/workbook.xml': XML + '<workbook xmlns="' + M + '" xmlns:r="' + R + '"><sheets>' +
        lembar.map(function (l, i) { return '<sheet name="' + keXml(l.nama) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') + '</sheets></workbook>',
      'xl/_rels/workbook.xml.rels': XML + '<Relationships xmlns="' + NS + 'package/2006/relationships">' +
        lembar.map(function (_, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="' + R + '/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join('') +
        '<Relationship Id="rId' + (lembar.length + 1) + '" Type="' + R + '/styles" Target="styles.xml"/></Relationships>',
      // Gaya: 0 umum, 1 teks, 2 tanggal, 3 rupiah, 4 judul tebal
      'xl/styles.xml': XML + '<styleSheet xmlns="' + M + '"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5">' +
        [[0, 0], [49, 0], [164, 0], [3, 0], [0, 1]].map(function (g) { return '<xf numFmtId="' + g[0] + '" fontId="' + g[1] + '" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>'; }).join('') + '</cellXfs></styleSheet>'
    };
    lembar.forEach(function (l, i) {
      var isi = l.baris.map(function (r, y) {
        return '<row r="' + (y + 1) + '">' + r.map(function (v, x) {
          if (v === '' || v == null) return '';
          var ref = '<c r="' + huruf(x + 1) + (y + 1) + '" s="', angka = function (g, n) { return ref + g + '"><v>' + n + '</v></c>'; };
          if (typeof v === 'number') return angka(0, v);
          if (v.tgl != null) return angka(2, v.tgl);
          if (v.rp != null) return angka(3, v.rp);
          return ref + (v.judul != null ? 4 : 1) + '" t="inlineStr"><is><t xml:space="preserve">' + keXml(v.judul != null ? v.judul : v) + '</t></is></c>';
        }).join('') + '</row>';
      }).join('');
      var lebar = l.lebar.map(function (w, x) { return '<col min="' + (x + 1) + '" max="' + (x + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('');
      file['xl/worksheets/sheet' + (i + 1) + '.xml'] = XML + '<worksheet xmlns="' + M + '"><cols>' + lebar + '</cols><sheetData>' + isi + '</sheetData></worksheet>';
    });
    return file;
  }

  // ---------- Isi file unduhan ----------

  var JUDUL_PJK02 = ['No', 'No. Bukti Kas/Agenda', 'Tanggal Pembukuan', 'No. Faktur', 'Nama Rekanan', 'Tanggal Faktur', 'Jumlah DPP', 'Jumlah PPN', '', 'Status Faktur', 'Tercatat di Monitoring Dokumen?'];
  var JUDUL_PJK04 = ['No.', 'Obyek PPh', 'Nama Rekanan', 'No Invoice / No BAP', 'No. BK', 'Jml. Biaya (pembukuan)', 'PPh (pembukuan)', 'DPP (laporan Coretax)', 'PPh (laporan Coretax)', 'Deviasi DPP', 'Deviasi PPh', 'No. Bupot Coretax (cek, tidak disalin)'];
  var JUDUL_BPPU = ['Masa Pajak', 'Tahun Pajak', 'NPWP', 'ID TKU Penerima Penghasilan', 'Fasilitas', 'Kode Objek Pajak', 'DPP', 'Tarif', 'Jenis Dok. Referensi', 'Nomor Dok. Referensi', 'Tanggal Dok. Referensi', 'ID TKU Pemotong', 'Opsi Pembayaran (IP)', 'Nomor SP2D (IP)', 'Tanggal Pemotongan'];

  function samaJudul(tab, ada, harus) {
    harus.forEach(function (h, i) {
      if (normal(ada[i]) !== normal(h)) throw new Error('Susunan tab "' + tab + '" berubah: kolom "' + h + '" sekarang berisi "' + ada[i] + '". Tidak ada file yang dibuat.');
    });
  }

  function cekGalat(tab, baris) {
    baris.forEach(function (r) {
      r.forEach(function (v) {
        if (/^(#(REF|N\/A|VALUE|ERROR|NAME|DIV\/0|NUM|NULL)|Loading|Memuat)/i.test(String(v))) {
          throw new Error('Rumus di tab "' + tab + '" sedang galat atau belum selesai dihitung (' + v + '). Coba lagi, atau cek tab itu.');
        }
      });
    });
  }

  function selTanggal(teks) { try { return { tgl: keTanggal(bersih(teks)) }; } catch (e) { return String(teks); } }
  function selRp(v) { return typeof v === 'number' ? { rp: v } : String(v); }
  function barisJudul(a) { return a.map(function (h) { return { judul: h }; }); }

  // nilai/teks: B6:L.. tab Isi PJK-02 (baris pertama = judul)
  function lembarPjk02(nilai, teks, periode) {
    samaJudul('Isi PJK-02', teks[0], JUDUL_PJK02);
    cekGalat('Isi PJK-02', teks.slice(1));
    var isi = [];
    nilai.forEach(function (v, i) {
      if (i === 0 || typeof v[6] !== 'number') return;
      isi.push([isi.length + 1, '', '', teks[i][3], teks[i][4], selTanggal(teks[i][5]), { rp: v[6] }, selRp(v[7]), '', teks[i][9], teks[i][10]]);
    });
    return {
      nama: 'PJK-02', jumlah: isi.length, lebar: [5, 20, 18, 21, 38, 14, 18, 18, 3, 14, 20],
      baris: [[{ judul: 'PJK-02 masa ' + periode }], ['Salin D4:H sampai baris terakhir ke sel E16 di laporan (tempel nilai saja). Kolom B dan C diisi manual.'], barisJudul(JUDUL_PJK02)].concat(isi)
    };
  }

  // nilai/teks: isi blok (B:M) tanpa judul
  function lembarPjk04(nama, sel, nilai, teks, periode) {
    cekGalat('Isi PJK-04', teks);
    var isi = [];
    nilai.forEach(function (v, i) {
      if (typeof v[5] !== 'number') return;
      isi.push([isi.length + 1, '', teks[i][2], teks[i][3], teks[i][4]].concat(v.slice(5, 11).map(selRp), [teks[i][11]]));
    });
    return {
      nama: nama, jumlah: isi.length, lebar: [5, 11, 50, 44, 10, 18, 18, 18, 18, 16, 16, 24],
      baris: [[{ judul: nama + ', dibayar ' + periode }], ['Salin C4:K sampai baris terakhir ke sel ' + sel + ' di laporan (tempel nilai saja). Kolom L hanya untuk cek.'], barisJudul(JUDUL_PJK04)].concat(isi)
    };
  }

  // nilai/teks: A3:AC.. tab BPPU (baris pertama = judul). Tata letak hasil sama dengan lembar DATA
  // di template "BPPU Excel to XML": NPWP Pemotong di C1, judul di baris 3, data mulai B4.
  function lembarBppu(nilai, teks, npwpPemotong) {
    samaJudul('BPPU', teks[0].slice(1, 16), JUDUL_BPPU);
    if (normal(teks[0][18]) !== 'noagenda' || normal(teks[0][27]) !== 'catatancek' || normal(teks[0][28]).indexOf('nobupotcoretax') !== 0) {
      throw new Error('Susunan tab "BPPU" berubah (kolom S, AB, atau AC). Tidak ada file yang dibuat.');
    }
    var isi = [], adaBupot = 0, perluCek = [], catatan = [];
    teks.forEach(function (t, i) {
      if (i === 0 || String(t[18]).trim() === '') return;
      cekGalat('BPPU', [t]);
      var bupot = String(t[28]).trim();
      if (bupot) {
        adaBupot++;
        if (/^(masa lain|cek)/i.test(bupot)) perluCek.push('Agenda ' + t[18] + ': ' + bupot);
        return;
      }
      if (String(t[27]).trim()) catatan.push('Agenda ' + t[18] + ': ' + String(t[27]).trim());
      var v = nilai[i];
      isi.push(['', v[1], v[2], t[3], t[4], t[5], t[6], v[7], v[8], t[9], t[10], selTanggal(t[11]), t[12], t[13], t[14], selTanggal(t[15]),
        '', selRp(v[17]), t[18], t[19], t[27]]);
    });
    return {
      nama: 'DATA', jumlah: isi.length, adaBupot: adaBupot, perluCek: perluCek, catatan: catatan,
      lebar: [16, 11, 18, 19, 26, 10, 17, 16, 7, 20, 46, 16, 26, 16, 16, 16, 3, 16, 11, 36, 60],
      baris: [[{ judul: 'NPWP Pemotong' }, '', String(npwpPemotong)], [],
        [''].concat(barisJudul(JUDUL_BPPU), ['', { judul: 'PPh (cek)' }, { judul: 'No Agenda (cek)' }, { judul: 'Rekanan (cek)' }, { judul: 'Catatan (cek)' }])].concat(isi)
    };
  }

  // ---------- Layanan Google ----------

  function tab(ss, nama) {
    var sh = ss.getSheetByName(nama);
    if (!sh) throw new Error('Tab "' + nama + '" tidak ditemukan.');
    return sh;
  }

  function denganKunci(fn) {
    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(20000)) throw new Error('Menu Pajak sedang dipakai orang lain. Coba lagi sebentar.');
    try { return fn(); } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
  }

  function bacaFile(nama, base64) {
    var byte = Utilities.base64Decode(base64);
    if (/\.csv$/i.test(nama)) return [bacaCsv(Utilities.newBlob(byte).getDataAsString('UTF-8'))];
    if (!/\.xlsx$/i.test(nama)) throw new Error('Pilih file .xlsx atau .csv dari Coretax.');
    var file = {}, blob;
    try { blob = Utilities.unzip(Utilities.newBlob(byte, 'application/zip', 'export.zip')); }
    catch (e) { throw new Error('File Excel tidak bisa dibuka. Unduh ulang dari Coretax.'); }
    blob.forEach(function (b) {
      var n = b.getName().replace(/^\//, '');
      if (/^xl\/(sharedStrings|worksheets\/[^\/]+)\.xml$/.test(n)) file[n] = b.getDataAsString('UTF-8');
    });
    return bacaXlsx(file);
  }

  // Dipanggil dua kali: simpan=false untuk pratinjau, lalu simpan=true setelah disetujui.
  function prosesUpload(nama, base64, simpan) {
    var hasil = bacaExport(bacaFile(nama, base64)), t = hasil.tujuan;
    return denganKunci(function () {
      var sh = tab(SpreadsheetApp.getActive(), t.tab), lebar = t.kolom[t.kolom.length - 1].k;
      var judul = sh.getRange(t.barisJudul, 1, 1, lebar).getDisplayValues()[0];
      t.kolom.forEach(function (c) {
        if (normal(judul[c.k - 1]) !== normal(c.h)) {
          throw new Error('Susunan tab "' + t.tab + '" berubah: kolom ' + huruf(c.k) + ' seharusnya "' + c.h + '", sekarang "' + judul[c.k - 1] + '".');
        }
      });
      var isi = sh.getRange(t.barisJudul + 1, 1, sh.getMaxRows() - t.barisJudul, lebar).getValues();
      var r = rencana(hasil, isi);
      if (simpan) tulis(sh, t, r);
      return {
        tab: t.tab, disimpan: !!simpan, baru: r.baru.length, lewat: r.lewat, berubah: r.berubah,
        peringatan: peringatan(hasil, r)
      };
    });
  }

  function aman(v) { return typeof v === 'string' && /^[='+]/.test(v) ? "'" + v : v; } // jangan sampai jadi rumus

  function tulis(sh, t, r) {
    r.ubahan.forEach(function (u) {
      var sel = sh.getRange(t.barisJudul + 1 + u.i, u.kol.k);
      if (u.kol.jenis === 'bulan') sel.setNumberFormat('@');
      sel.setValue(aman(u.nilai));
    });
    if (!r.baru.length) return;
    var awal = t.barisJudul + 1 + r.terakhir, kurang = awal + r.baru.length - 1 - sh.getMaxRows();
    if (kurang > 0) sh.insertRowsAfter(sh.getMaxRows(), kurang);
    // Tulis per kelompok kolom bersebelahan, jadi kolom rumus di antaranya tidak tersentuh.
    var kelompok = [];
    t.kolom.forEach(function (c) {
      var g = kelompok[kelompok.length - 1];
      if (g && g[g.length - 1].k === c.k - 1) g.push(c); else kelompok.push([c]);
    });
    kelompok.forEach(function (g) {
      var rng = sh.getRange(awal, g[0].k, r.baru.length, g.length);
      rng.setNumberFormats(r.baru.map(function () { return g.map(function (c) { return FORMAT[c.jenis] || '@'; }); }));
      rng.setValues(r.baru.map(function (d) { return g.map(function (c) { return aman(d[c.k]); }); }));
    });
  }

  // Ganti pilihan bulan di tab, baca hasil rumusnya, lalu kembalikan pilihan semula.
  function denganPeriode(sh, alamat, selHasil, periode, baca) {
    var sel = sh.getRange(alamat), lama = sel.getValue(), format = sel.getNumberFormat();
    try {
      if (sh.getRange(selHasil).getDisplayValue() !== periode) {
        sel.setValue(periode);
        SpreadsheetApp.flush();
      }
      if (sh.getRange(selHasil).getDisplayValue() !== periode) throw new Error('Tab "' + sh.getName() + '" belum berpindah ke ' + periode + '. Coba lagi.');
      return baca();
    } catch (e) {
      if (/valida/i.test(e.message)) throw new Error('Bulan ' + periode + ' tidak ada di pilihan tab "' + sh.getName() + '" (belum ada dokumen yang dibayar).');
      throw e;
    } finally {
      sel.setNumberFormat(format).setValue(lama);
      SpreadsheetApp.flush();
    }
  }

  function unduh(jenis, bulan, tahun) {
    if (!BULAN[bulan - 1] || !/^20\d\d$/.test(String(tahun))) throw new Error('Pilih bulan dan isi tahun, misalnya 2026.');
    var periode = BULAN[bulan - 1] + ' ' + tahun;
    return denganKunci(function () {
      var ss = SpreadsheetApp.getActive();
      return jenis === 'bppu' ? unduhBppu(ss, periode, +bulan, +tahun) : unduhPjk(ss, periode);
    });
  }

  function unduhPjk(ss, periode) {
    var s2 = tab(ss, 'Isi PJK-02'), s4 = tab(ss, 'Isi PJK-04');
    var satu = denganPeriode(s2, 'C2', 'D2', periode, function () {
      var r = s2.getRange(6, 2, s2.getMaxRows() - 5, 11);
      return lembarPjk02(r.getValues(), r.getDisplayValues(), periode);
    });
    var dua = denganPeriode(s4, 'C2', 'D2', periode, function () {
      samaJudul('Isi PJK-04', s4.getRange('B6:M6').getDisplayValues()[0], JUDUL_PJK04);
      samaJudul('Isi PJK-04', [s4.getRange('C7').getDisplayValue(), s4.getRange('C70').getDisplayValue()], ['PPh 23', 'PPh 4 ayat 2']);
      var a = s4.getRange('B8:M67'), b = s4.getRange('B71:M130');
      return [
        lembarPjk04('PJK-04 PPh 23', 'D12', a.getValues(), a.getDisplayValues(), periode),
        lembarPjk04('PJK-04 PPh 4 ayat 2', 'D47', b.getValues(), b.getDisplayValues(), periode)
      ];
    });
    var lembar = [satu].concat(dua), jumlah = lembar.reduce(function (n, l) { return n + l.jumlah; }, 0);
    var pesan = lembar.map(function (l) { return l.nama + ': ' + l.jumlah + ' baris'; });
    return jumlah ? berkas('PJK-02 dan PJK-04 ' + periode + '.xlsx', lembar, pesan) : { pesan: ['Tidak ada data PJK-02 dan PJK-04 untuk ' + periode + '.'] };
  }

  function unduhBppu(ss, periode, bulan, tahun) {
    var sh = tab(ss, 'BPPU');
    var l = denganPeriode(sh, 'C1', 'C1', periode, function () {
      if (tab(ss, 'Bantu BPPU').getRange('B1').getDisplayValue() !== periode) throw new Error('Tab "Bantu BPPU" belum berpindah ke ' + periode + '. Coba lagi.');
      var r = sh.getRange(3, 1, sh.getMaxRows() - 2, 29), nilai = r.getValues();
      nilai.forEach(function (v, i) {
        if (i && String(v[18]).trim() && (v[1] !== bulan || v[2] !== tahun)) throw new Error('Tab "BPPU" belum selesai menghitung ' + periode + '. Coba lagi.');
      });
      return lembarBppu(nilai, r.getDisplayValues(), sh.getRange('L1').getDisplayValue());
    });
    var pesan = [l.jumlah + ' baris belum punya bupot, ' + l.adaBupot + ' baris tidak diikutkan karena bupotnya sudah ada atau perlu dicek.'];
    if (l.perluCek.length) pesan.push('Tidak diikutkan, cek dulu di tab BPPU kolom AC: ' + l.perluCek.join(' | '));
    if (l.catatan.length) pesan.push('Ikut di file, tapi ada catatan: ' + l.catatan.join(' | '));
    if (!l.jumlah) return { pesan: pesan };
    pesan.push('Salin B4:P sampai baris terakhir ke lembar DATA di template BPPU. Kolom R sampai U hanya untuk cek.');
    return berkas('BPPU belum dibuat ' + periode + '.xlsx', [l], pesan);
  }

  function berkas(nama, lembar, pesan) {
    var file = buatXlsx(lembar);
    var zip = Utilities.zip(Object.keys(file).map(function (n) { return Utilities.newBlob(file[n], 'application/xml', n); }), nama);
    return { nama: nama, base64: Utilities.base64Encode(zip.getBytes()), pesan: pesan };
  }

  // ---------- Dialog ----------

  var GAYA = '<style>body{font:14px Arial,sans-serif;color:#222;margin:4px}button{font-size:14px;padding:8px 16px;margin:12px 8px 0 0}select,input{font-size:14px;padding:6px}#h{white-space:pre-wrap;margin-top:14px;line-height:1.5}.g{color:#b00020}</style>';
  var BANTU = 'var $=function(i){return document.getElementById(i)};function tulis(t,g){$("h").textContent=t;$("h").className=g?"g":""}';

  function dialogUpload() {
    var html = GAYA + '<p>Pilih file export Pajak Masukan atau bupot PPh 23/4(2) dari Coretax (.xlsx atau .csv).</p>' +
      '<input type="file" id="f" accept=".xlsx,.csv" onchange="kirim(false)"><br><button id="s" onclick="kirim(true)" disabled>Simpan ke Sheet</button><button onclick="google.script.host.close()">Tutup</button><div id="h" role="status"></div>' +
      '<script>' + BANTU + 'var isi="",nama="";' +
      'function kirim(simpan){$("s").disabled=true;if(simpan){$("f").disabled=true;jalan(true);return}var f=$("f").files[0];if(!f)return;nama=f.name;tulis("Membaca file...");' +
      'var r=new FileReader();r.onload=function(){isi=r.result.split(",")[1]||"";jalan(false)};r.onerror=function(){tulis("File tidak bisa dibaca.",true)};r.readAsDataURL(f)}' +
      'function jalan(simpan){tulis(simpan?"Menyimpan...":"Memeriksa...");google.script.run.withSuccessHandler(function(d){$("f").disabled=false;' +
      'var t=[(d.disimpan?"Tersimpan":"Belum disimpan. Rencana")+" di tab "+d.tab+":",d.baru+" baris baru",d.berubah.length+" baris statusnya berubah",d.lewat+" baris sudah ada, tidak berubah"];' +
      'if(d.berubah.length)t.push("","Perubahan status:",d.berubah.slice(0,20).join("\\n")+(d.berubah.length>20?"\\n...":""));if(d.peringatan.length)t.push("","Perhatian:",d.peringatan.join("\\n"));' +
      'tulis(t.join("\\n"));$("s").disabled=d.disimpan||!(d.baru+d.berubah.length)})' +
      '.withFailureHandler(function(e){$("f").disabled=false;tulis((simpan?"Gagal menyimpan. ":"Tidak ada yang ditulis. ")+e.message,true)}).pajakProsesUpload(nama,isi,simpan)}</script>';
    SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(560).setHeight(460), 'Upload Coretax');
  }

  function dialogUnduh(jenis) {
    var kini = String(SpreadsheetApp.getActive().getSheetByName('BPPU') ? tab(SpreadsheetApp.getActive(), 'BPPU').getRange('C1').getDisplayValue() : '').split(' ');
    var pilih = nomorBulan(kini[0]) || new Date().getMonth() + 1, tahun = /^20\d\d$/.test(kini[1]) ? kini[1] : new Date().getFullYear();
    var bppu = jenis === 'bppu';
    var html = GAYA + '<p>' + (bppu ? 'Bulan pembayaran. Upload export bupot terbaru dulu supaya bupot yang sudah ada tidak ikut.' : 'Masa pajak (PJK-02) dan bulan pembayaran (PJK-04).') + '</p>' +
      '<select id="b" aria-label="Bulan">' + BULAN.map(function (b, i) { return '<option value="' + (i + 1) + '"' + (i + 1 === pilih ? ' selected' : '') + '>' + b + '</option>'; }).join('') + '</select> ' +
      '<input id="t" aria-label="Tahun" size="5" value="' + tahun + '"><br><button id="u" onclick="unduh()">Unduh</button><button onclick="google.script.host.close()">Tutup</button><div id="h" role="status"></div>' +
      '<script>' + BANTU + 'function unduh(){$("u").disabled=true;tulis("Menyiapkan file, bisa sampai satu menit. Jangan tutup jendela ini.");google.script.run.withSuccessHandler(function(d){$("u").disabled=false;tulis(d.pesan.join("\\n"));if(!d.base64)return;' +
      'var s=atob(d.base64),a=new Uint8Array(s.length);for(var i=0;i<s.length;i++)a[i]=s.charCodeAt(i);var l=document.createElement("a");l.href=URL.createObjectURL(new Blob([a],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));l.download=d.nama;document.body.appendChild(l);l.click()})' +
      '.withFailureHandler(function(e){$("u").disabled=false;tulis(e.message,true)}).pajakUnduh("' + (bppu ? 'bppu' : 'pjk') + '",+$("b").value,+$("t").value)}</script>';
    SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(560).setHeight(380), bppu ? 'Unduh import BPPU' : 'Unduh PJK-02/04');
  }

  return {
    dialogUpload: dialogUpload, dialogUnduh: dialogUnduh, prosesUpload: prosesUpload, unduh: unduh,
    uji: { TUJUAN: TUJUAN, keAngka: keAngka, keTanggal: keTanggal, bacaCsv: bacaCsv, bacaXlsx: bacaXlsx, JUDUL_PJK02: JUDUL_PJK02, JUDUL_PJK04: JUDUL_PJK04, JUDUL_BPPU: JUDUL_BPPU }
  };
})();
