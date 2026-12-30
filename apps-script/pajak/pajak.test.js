// Jalankan: node --test apps-script/pajak/pajak.test.js
// Semua nama, NPWP, nomor faktur, dan nomor bupot di sini karangan.
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const zlib = require('node:zlib');

// ---------- Tiruan layanan Google ----------

function buatZip(file) {
  const bagian = [], pusat = [];
  let posisi = 0;
  for (const [nama, isi] of Object.entries(file)) {
    const n = Buffer.from(nama), mentah = Buffer.from(isi), d = zlib.deflateRawSync(mentah);
    const inti = Buffer.alloc(26);
    inti.writeUInt16LE(20, 0); inti.writeUInt16LE(8, 4);
    inti.writeUInt32LE(zlib.crc32(mentah), 10); inti.writeUInt32LE(d.length, 14); inti.writeUInt32LE(mentah.length, 18);
    inti.writeUInt16LE(n.length, 22);
    bagian.push(Buffer.from('PK\x03\x04'), inti, n, d);
    const ekor = Buffer.alloc(14);
    ekor.writeUInt32LE(posisi, 10);
    pusat.push(Buffer.from('PK\x01\x02\x14\x00', 'latin1'), inti, ekor, n);
    posisi += 30 + n.length + d.length;
  }
  const p = Buffer.concat(pusat), akhir = Buffer.alloc(22), jumlah = Object.keys(file).length;
  akhir.write('PK\x05\x06', 'latin1');
  akhir.writeUInt16LE(jumlah, 8); akhir.writeUInt16LE(jumlah, 10); akhir.writeUInt32LE(p.length, 12); akhir.writeUInt32LE(posisi, 16);
  return Buffer.concat([...bagian, p, akhir]);
}

function bukaZip(b) {
  const file = {};
  let i = b.readUInt32LE(b.length - 6);
  while (b.readUInt32LE(i) === 0x02014b50) {
    const cara = b.readUInt16LE(i + 10), ukuran = b.readUInt32LE(i + 20), n = b.readUInt16LE(i + 28);
    const lokal = b.readUInt32LE(i + 42), nama = b.toString('utf8', i + 46, i + 46 + n);
    const awal = lokal + 30 + b.readUInt16LE(lokal + 26) + b.readUInt16LE(lokal + 28), d = b.subarray(awal, awal + ukuran);
    file[nama] = (cara ? zlib.inflateRawSync(d) : d).toString('utf8');
    i += 46 + n + b.readUInt16LE(i + 30) + b.readUInt16LE(i + 32);
  }
  return file;
}

class Rentang {
  constructor(sh, b, k, nb = 1, nk = 1) { Object.assign(this, { sh, b, k, nb, nk }); }
  peta(fn) { return Array.from({ length: this.nb }, (_, i) => Array.from({ length: this.nk }, (_, j) => fn(this.b + i, this.k + j))); }
  getValues() { return this.peta((b, k) => this.sh.baca(b, k)); }
  getValue() { return this.getValues()[0][0]; }
  getDisplayValues() { return this.peta((b, k) => { const v = this.sh.baca(b, k); return v === true ? 'TRUE' : v === false ? 'FALSE' : String(v); }); }
  getDisplayValue() { return this.getDisplayValues()[0][0]; }
  getNumberFormat() { return this.sh.format[this.b + ',' + this.k] || 'General'; }
  setNumberFormat(f) { this.peta((b, k) => { this.sh.format[b + ',' + k] = f; }); return this; }
  setNumberFormats(f) { this.peta((b, k) => { this.sh.format[b + ',' + k] = f[b - this.b][k - this.k]; }); return this; }
  setValue(v) { return this.setValues([[v]]); }
  setValues(v) {
    assert.equal(v.length, this.nb); v.forEach(r => assert.equal(r.length, this.nk));
    this.peta((b, k) => {
      assert.ok(b <= this.sh.maks, 'menulis di luar baris sheet');
      if (this.sh.validasi) this.sh.validasi(b, k, v[b - this.b][k - this.k]);
      this.sh.sel[b + ',' + k] = v[b - this.b][k - this.k];
      this.sh.ditulis.push([b, k]);
    });
    return this;
  }
}

class Lembar {
  constructor(nama, baris, maks = 50) {
    Object.assign(this, { nama, maks, sel: {}, format: {}, ditulis: [], rumus: null });
    baris.forEach((r, i) => r.forEach((v, j) => { if (v !== '' && v != null) this.sel[(i + 1) + ',' + (j + 1)] = v; }));
  }
  baca(b, k) { const r = this.rumus && this.rumus(b, k); return r != null ? r : this.sel[b + ',' + k] ?? ''; }
  getName() { return this.nama; }
  getMaxRows() { return this.maks; }
  insertRowsAfter(_, n) { this.maks += n; }
  getRange(a, k, nb, nk) {
    if (typeof a === 'number') return new Rentang(this, a, k, nb, nk);
    const [x, y = x] = a.split(':').map(s => { const m = s.match(/([A-Z]+)(\d+)/); return [+m[2], [...m[1]].reduce((t, h) => t * 26 + h.charCodeAt(0) - 64, 0)]; });
    return new Rentang(this, x[0], x[1], y[0] - x[0] + 1, y[1] - x[1] + 1);
  }
}

function muat(...lembar) {
  const blob = (isi, tipe, nama) => ({
    getName: () => nama, getBytes: () => Buffer.from(isi), getDataAsString: () => Buffer.from(isi).toString('utf8')
  });
  const menu = [], dialog = [];
  const g = {
    SpreadsheetApp: {
      getActive: () => ({ getSheetByName: n => lembar.find(l => l.nama === n) || null }), flush() {},
      getUi: () => ({
        createMenu: n => ({ addItem(t, f) { menu.push([n, t, f]); return this; }, addToUi() {} }),
        showModalDialog: (h, j) => dialog.push([j, h.isi])
      })
    },
    HtmlService: { createHtmlOutput: isi => ({ isi, setWidth() { return this; }, setHeight() { return this; } }) },
    LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    Utilities: {
      newBlob: blob, base64Decode: s => Buffer.from(s, 'base64'), base64Encode: b => Buffer.from(b).toString('base64'),
      zip: (b, n) => blob(buatZip(Object.fromEntries(b.map(x => [x.getName(), x.getBytes()]))), '', n),
      unzip: b => Object.entries(bukaZip(b.getBytes())).map(([n, isi]) => blob(isi, '', n))
    }
  };
  vm.createContext(g);
  vm.runInContext(fs.readFileSync(path.join(__dirname, 'Pajak.gs'), 'utf8'), g);
  return Object.assign(g, { menu, dialog });
}

// ---------- Data karangan ----------

const inti = muat().PajakMenu.uji;
const [PM, PPH] = inti.TUJUAN;
const judulPm = PM.kolom.map(c => c.h);
const judulPph = [...PPH.kolom.slice(0, 14).map(c => c.h), 'Nomor Dokumen Referensi'];

const faktur = (n, ubah = {}) => judulPm.map(h => ({
  'NPWP Penjual': '0099999999999000', 'Nama Penjual': 'CONTOH MAJU, "PT"', 'Nomor Faktur Pajak': '0400260000000000' + n,
  'Tanggal Faktur Pajak': '2026-12-03', 'Masa Pajak': 'Desember', Tahun: '2026', 'Status Faktur': 'APPROVED',
  'Harga Jual/Penggantian/DPP': '1.000.000', 'DPP Nilai Lain/DPP': '916667', PPN: '110000', PPnBM: '0', Perekam: 'BUDI',
  Referensi: 'INV-00' + n, Valid: 'VALID', Dilaporkan: 'NO', 'Dilaporkan oleh Penjual': 'NO', ...ubah
}[h] ?? ''));
const bupot = (n, ubah = {}) => judulPph.map(h => ({
  No: '1', 'Masa Pajak': 'Desember', 'Tahun Pajak': '2026', 'Nomor Pemotongan': '26TEST00' + n, Status: 'Normal', 'Status Lanjutan': 'Done',
  'Nomor Identitas Sub Unit Organisasi': '0088888888888000000000', 'Jenis Pajak': 'Pasal 23', 'Kode Objek Pajak': '24-100-02',
  'Nomor Identitas WP': '0099999999999000', Nama: 'CONTOH MAJU', 'Pengenaan Pajak (Rp)': '1000000', 'Pajak Penghasilan (Rp)': '20000',
  'Fasilitas Pajak': 'Tanpa Fasilitas', 'Nomor Dokumen Referensi': '00' + n + '/BAP/XII/2026', ...ubah
}[h]));
const csv = baris => Buffer.from(baris.map(r => r.map(v => '"' + String(v).replace(/"/g, '""') + '"').join(',')).join('\r\n')).toString('base64');

const sheetPm = (baris = [], maks) => new Lembar('Pajak Masukan', [['Judul'], ['Petunjuk'], [...judulPm, 'Kunci NSFP (otomatis)', 'Tercatat? (otomatis)'], ...baris], maks);
const pmLama = (n, ubah = {}) => {
  const b = faktur(n);
  [b[3], b[5], b[9], b[10], b[11], b[12], b[16], b[17], b[18]] = [46359, 2026, 1000000, 916667, 110000, 0, true, false, false];
  Object.entries(ubah).forEach(([k, v]) => { b[k - 1] = v; });
  return b;
};
const judulTabPph = [...judulPph.slice(0, 14), 'ID WP (otomatis)', 'Ada? (otomatis)', 'Nomor Dokumen Referensi (tempel dari export)', 'Agenda (otomatis)'];
const pphLama = (no, n, ubah = {}) => {
  const b = bupot(n);
  const r = [no, b[1], 2026, ...b.slice(3, 11), 1000000, 20000, b[13], 'RUMUS', 'RUMUS', b[14], 'RUMUS'];
  Object.entries(ubah).forEach(([k, v]) => { r[k - 1] = v; });
  return r;
};
const plain = x => JSON.parse(JSON.stringify(x));

// ---------- Menu ----------

test('menu Pajak punya tiga butir yang fungsinya ada, tanpa onOpen', () => {
  const g = muat(new Lembar('BPPU', [['Bulan', '', 'Desember 2026']]));
  g.menuPajak();
  assert.deepEqual(g.menu.map(m => m.slice(0, 2)), [['Pajak', 'Upload Coretax'], ['Pajak', 'Unduh PJK-02/04'], ['Pajak', 'Unduh import BPPU']]);
  g.menu.forEach(m => g[m[2]]());
  g.dialog.forEach(([, html]) => new vm.Script(html.match(/<script>([\s\S]*)<\/script>/)[1]));
  assert.match(g.dialog[1][1], /value="12" selected/);
  assert.equal(g.onOpen, undefined);
});

// ---------- Pembacaan nilai ----------

test('angka rupiah dalam berbagai format', () => {
  for (const [a, b] of [['1.234.567', 1234567], ['1,234,567.50', 1234567.5], ['1.234.567,89', 1234567.89], ['1234567', 1234567],
    ['1234567.00', 1234567], ['Rp 1.500', 1500], ['(1.500)', -1500], ['-20000', -20000], [99.5, 99.5]]) assert.equal(inti.keAngka(a), b);
  assert.throws(() => inti.keAngka('1.23.4'));
  assert.throws(() => inti.keAngka('abc'));
});

test('tanggal menjadi nomor seri Sheets, yang meragukan ditolak', () => {
  for (const v of ['2026-12-03', '2026-12-03T00:00:00', '03/12/2026', '3-12-2026', '3 Desember 2026', '03 Dec 2026', 46359]) assert.equal(inti.keTanggal(v), 46359, String(v));
  for (const v of ['12/31/2026', '31/02/2026', '2026-12-03T17:00:00Z', 'besok']) assert.throws(() => inti.keTanggal(v), undefined, v);
});

test('CSV: koma, titik koma, kutip, baris baru, dan ="..."', () => {
  assert.deepEqual(plain(inti.bacaCsv('\ufeffA,B\r\n"x, ""y""","1\n2"\r\n')), [['A', 'B'], ['x, "y"', '1\n2']]);
  assert.deepEqual(plain(inti.bacaCsv('A;B;C\n1,5;2;="007"')), [['A', 'B', 'C'], ['1,5', '2', '007']]);
  assert.throws(() => inti.bacaCsv('A,"B'), /terpotong/);
});

// ---------- Upload Pajak Masukan ----------

test('pratinjau tidak menulis; simpan menambah baris baru di bawah data', () => {
  const sh = sheetPm([[...pmLama(1), 'RUMUS', 'RUMUS']]), g = muat(sh), file = csv([judulPm, faktur(1), faktur(2)]);
  const a = g.pajakProsesUpload('pm.csv', file, false);
  assert.deepEqual([a.baru, a.lewat, a.berubah.length, a.disimpan], [1, 1, 0, false]);
  assert.equal(sh.ditulis.length, 0);

  g.pajakProsesUpload('pm.csv', file, true);
  assert.ok(sh.ditulis.every(([b, k]) => b === 5 && k <= 19), 'hanya baris baru, kolom A-S');
  assert.equal(sh.baca(5, 1), '0099999999999000');
  assert.equal(sh.baca(5, 3), '04002600000000002');
  assert.equal(sh.baca(5, 4), 46359);
  assert.deepEqual([sh.baca(5, 10), sh.baca(5, 17), sh.baca(5, 19)], [1000000, true, false]);
  assert.deepEqual([sh.format['5,1'], sh.format['5,3'], sh.format['5,4']], ['@', '@', 'dd/mm/yyyy']);

  const lagi = g.pajakProsesUpload('pm.csv', file, true);
  assert.deepEqual([lagi.baru, lagi.lewat], [0, 2], 'upload ulang tidak menggandakan');
});

test('status berubah diperbarui bersama masa kreditnya, kolom lain tetap', () => {
  const sh = sheetPm([pmLama(1, { 2: 'NAMA DI SHEET' }), pmLama(2, { 7: 'Desember', 8: 2026, 9: 'CREDITED' })]), g = muat(sh);
  const r = g.pajakProsesUpload('pm.csv', csv([judulPm,
    faktur(1, { 'Status Faktur': 'Credited', 'Masa Pajak Pengkreditkan': 'Desember', 'Tahun Pajak Pengkreditan': '2026', 'Dilaporkan oleh Penjual': 'YES' }),
    faktur(2, { 'Status Faktur': 'CREDITED' })]), true);
  assert.equal(r.berubah.length, 1);
  assert.deepEqual(sh.ditulis, [[4, 7], [4, 8], [4, 9], [4, 19]]);
  assert.deepEqual([sh.baca(4, 9), sh.baca(4, 7), sh.baca(4, 19), sh.baca(4, 2)], ['CREDITED', 'Desember', true, 'NAMA DI SHEET']);
  assert.equal(sh.baca(5, 7), 'Desember', 'sel kosong di export tidak menghapus isi Sheet');
});

test('nilai rupiah berbeda hanya dilaporkan', () => {
  const sh = sheetPm([pmLama(1)]), r = muat(sh).pajakProsesUpload('pm.csv', csv([judulPm, faktur(1, { PPN: '999999' })]), true);
  assert.equal(sh.ditulis.length, 0);
  assert.match(r.peringatan[0], /04002600000000001 \(PPN\)/);
});

test('judul file atau judul tab tidak cocok: tidak ada yang ditulis', () => {
  const sh = sheetPm(), g = muat(sh);
  const kirim = b => () => g.pajakProsesUpload('pm.csv', csv(b), true);
  assert.throws(kirim([judulPm.filter(h => h !== 'PPN'), faktur(1)]), /Tidak ditemukan: PPN/);
  assert.throws(kirim([judulPm.map(h => h === 'NPWP Penjual' ? 'NPWP Pembeli' : h), faktur(1)]), /NPWP Penjual/);
  assert.throws(kirim([[...judulPm, 'PPN'], faktur(1)]), /lebih dari sekali: PPN/);
  assert.throws(kirim([['A', 'B'], ['1', '2']]), /bukan export/);
  assert.throws(() => g.pajakProsesUpload('pm.pdf', '', true), /xlsx atau \.csv/);
  sh.sel['3,10'] = 'Kolom sisipan';
  assert.throws(kirim([judulPm, faktur(1)]), /kolom J seharusnya/);
  assert.equal(sh.ditulis.length, 0);
});

test('satu baris rusak membatalkan seluruh file', () => {
  const sh = sheetPm(), g = muat(sh);
  for (const [ubah, pesan] of [[{ 'Nomor Faktur Pajak': '4,0026E+15' }, /digitnya rusak/], [{ 'Nomor Faktur Pajak': '123' }, /nomor faktur tidak valid/],
    [{ PPN: 'x' }, /baris 3, PPN: bukan angka/], [{ 'Masa Pajak': '13' }, /bulan tidak dikenali/], [{ 'Tanggal Faktur Pajak': '' }, /kosong/]]) {
    assert.throws(() => g.pajakProsesUpload('pm.csv', csv([judulPm, faktur(1), faktur(2, ubah)]), true), pesan);
  }
  assert.throws(() => g.pajakProsesUpload('pm.csv', csv([judulPm, faktur(1), faktur(1, { 'Status Faktur': 'CREDITED' })]), true), /dua kali/);
  assert.equal(sh.ditulis.length, 0);
});

test('kolom dikenali dari judul: urutan lain, baris kop, kolom tambahan, baris total', () => {
  const sh = sheetPm(), balik = [...judulPm, 'Kolom Baru'].reverse();
  const isi = ['x', ...faktur(3).reverse()], total = balik.map(h => h === 'PPN' ? '110000' : '');
  const r = muat(sh).pajakProsesUpload('pm.csv', csv([['Laporan'], balik, isi, total]), true);
  assert.equal(r.baru, 1);
  assert.equal(sh.baca(4, 3), '04002600000000003');
  assert.match(r.peringatan.join(), /1 baris tanpa nomor.*Kolom Baru/);
});

test('teks yang diawali = tidak menjadi rumus; baris sheet ditambah kalau penuh', () => {
  const sh = sheetPm([pmLama(1)], 4);
  muat(sh).pajakProsesUpload('pm.csv', csv([judulPm, faktur(2, { Referensi: '=IMPORTXML("x")' }), faktur(3)]), true);
  assert.equal(sh.maks, 6);
  assert.equal(sh.baca(5, 15), '\'=IMPORTXML("x")');
});

// ---------- Upload bupot ----------

test('bupot: kolom O, P, R tidak disentuh, nomor urut berlanjut, status batal diperbarui', () => {
  const sh = new Lembar('PPh 23 & 4 Ayat 2 Coretax', [judulTabPph, pphLama(1, 1), pphLama(7, 2)]), g = muat(sh);
  const r = g.pajakProsesUpload('bupot.csv', csv([judulPph, bupot(1, { Status: 'Dibatalkan' }), bupot(2), bupot(3), bupot(4)]), true);
  assert.deepEqual([r.baru, r.lewat, r.berubah.length], [2, 1, 1]);
  assert.ok(sh.ditulis.every(([, k]) => k <= 14 || k === 17));
  assert.deepEqual([sh.baca(4, 1), sh.baca(5, 1)], [8, 9]);
  assert.equal(sh.baca(2, 5), 'Dibatalkan');
  assert.equal(sh.baca(4, 17), '003/BAP/XII/2026');
  assert.equal(sh.baca(2, 15), 'RUMUS');
  assert.deepEqual(plain(r.peringatan), []);
});

test('bupot dengan status yang belum dikenal diberi peringatan', () => {
  const sh = new Lembar('PPh 23 & 4 Ayat 2 Coretax', [judulTabPph]);
  assert.match(muat(sh).pajakProsesUpload('b.csv', csv([judulPph, bupot(1, { Status: 'Cancelled' })]), false).peringatan[0], /Cancelled/);
});

test('xlsx: teks bersama, awalan x:, sel kosong, angka, dan boolean', () => {
  const sel = (v, i, b) => `<x:c r="${String.fromCharCode(65 + i)}${b}" ${v}</x:c>`;
  const teks = [...judulPm, ...faktur(5)], baris = (dari, b) => judulPm.map((h, i) => {
    if (b === 2 && h === 'NPWP Penjual') return sel('><x:v>99999999999000</x:v>', i, b);
    if (b === 2 && h === 'PPN') return sel('><x:v>110000</x:v>', i, b);
    if (b === 2 && h === 'Tanggal Faktur Pajak') return sel('><x:v>46359</x:v>', i, b);
    if (b === 2 && h === 'Valid') return sel('t="b"><x:v>1</x:v>', i, b);
    if (b === 2 && h === 'Nomor SP2D') return '';
    return sel(`t="s"><x:v>${dari + i + 1}</x:v>`, i, b);
  }).join('');
  const esc = s => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;');
  const zip = buatZip({
    'xl/sharedStrings.xml': '<x:sst><x:si/>' + teks.map(t => `<x:si><x:t>${esc(t)}</x:t></x:si>`).join('') + '</x:sst>',
    'xl/worksheets/sheet1.xml': `<x:worksheet><x:sheetData><x:row r="1">${baris(0, 1)}</x:row><x:row r="2">${baris(19, 2)}</x:row></x:sheetData></x:worksheet>`
  }).toString('base64');
  const sh = sheetPm();
  assert.equal(muat(sh).pajakProsesUpload('pm.xlsx', zip, true).baru, 1);
  assert.deepEqual([1, 2, 3, 4, 12, 16, 17, 18].map(k => sh.baca(4, k)),
    ['0099999999999000', 'CONTOH MAJU, "PT"', '04002600000000005', 46359, 110000, '', true, false]);
});

test('xlsx: nomor faktur yang tersimpan sebagai angka ditolak', () => {
  const zip = buatZip({ 'xl/worksheets/sheet1.xml': '<sheetData><row r="1">' + judulPm.map(h => `<c t="inlineStr"><is><t>${h}</t></is></c>`).join('') +
    '</row><row r="2">' + faktur(1).map((v, i) => i === 2 ? '<c><v>4.0026E15</v></c>' : `<c t="inlineStr"><is><t>${v}</t></is></c>`).join('') + '</row></sheetData>' }).toString('base64');
  assert.throws(() => muat(sheetPm()).pajakProsesUpload('pm.xlsx', zip, true), /digitnya rusak/);
});

// ---------- Unduhan ----------

const bacaHasil = h => plain(inti.bacaXlsx(bukaZip(Buffer.from(h.base64, 'base64'))));

function tabPjk() {
  const s2 = new Lembar('Isi PJK-02', [['x'], ['Masa', '', 'Januari 2026'], [], [], [], ['', ...inti.JUDUL_PJK02]], 12);
  const isi2 = [1, '', '', '04002600000000001', 'CONTOH & CO', '03/12/2026', 1000000, 110000, '', 'APPROVED', 'Ada'];
  s2.rumus = (b, k) => b === 2 && k === 4 ? s2.sel['2,3'] : b === 7 && k > 1 && s2.sel['2,3'] === 'Desember 2026' ? isi2[k - 2] : null;
  const s4 = new Lembar('Isi PJK-04', [['x'], ['Bulan', '', 'Januari 2026'], [], [], [], ['', ...inti.JUDUL_PJK04], ['', '', 'PPh 23']], 200);
  s4.sel['70,3'] = 'PPh 4 ayat 2';
  s4.sel['71,4'] = 'Tidak ada transaksi bulan ini';
  const isi4 = [1, '', 'CONTOH - SEWA', '001/BAP', '', 1000000, 20000, 0, 0, 1000000, 20000, 'Bupot belum ketemu'];
  s4.rumus = (b, k) => b === 2 && k === 4 ? s4.sel['2,3'] : b === 8 && k > 1 && s4.sel['2,3'] === 'Desember 2026' ? isi4[k - 2] : null;
  return [s2, s4];
}

test('PJK-02/04: isi sesuai periode dan pilihan bulan dikembalikan', () => {
  const [s2, s4] = tabPjk(), h = muat(s2, s4).pajakUnduh('pjk', 12, 2026), t = bacaHasil(h);
  assert.equal(h.nama, 'PJK-02 dan PJK-04 Desember 2026.xlsx');
  assert.deepEqual(plain(h.pesan), ['PJK-02: 1 baris', 'PJK-04 PPh 23: 1 baris', 'PJK-04 PPh 4 ayat 2: 0 baris']);
  assert.deepEqual(t[0][3].slice(3, 8), ['04002600000000001', 'CONTOH & CO', 46359, 1000000, 110000]);
  assert.deepEqual(t[1][3].slice(2, 11), ['CONTOH - SEWA', '001/BAP', '', 1000000, 20000, 0, 0, 1000000, 20000]);
  for (const s of [s2, s4]) {
    assert.equal(s.sel['2,3'], 'Januari 2026');
    assert.ok(s.ditulis.every(([b, k]) => b === 2 && k === 3), 'hanya sel pilihan bulan yang disentuh');
  }
});

test('PJK: rumus galat atau tab berubah menghentikan unduhan, pilihan bulan tetap kembali', () => {
  let [s2, s4] = tabPjk();
  const asli = s4.rumus;
  s4.rumus = (b, k) => b === 71 && k === 4 ? '#REF!' : asli(b, k);
  assert.throws(() => muat(s2, s4).pajakUnduh('pjk', 12, 2026), /galat/);
  assert.equal(s4.sel['2,3'], 'Januari 2026');
  [s2, s4] = tabPjk();
  s2.sel['6,5'] = 'Lain';
  assert.throws(() => muat(s2, s4).pajakUnduh('pjk', 12, 2026), /berubah/);
  assert.throws(() => muat(s2, s4).pajakUnduh('pjk', 13, 2026), /Pilih bulan/);
});

function tabBppu(baris) {
  const judul = ['', ...inti.JUDUL_BPPU, '', 'PPh (DPP × Tarif)', 'No Agenda', 'Rekanan', '', '', '', '', '', '', '', 'Catatan cek', 'No. Bupot Coretax (kosong = belum dibuat)'];
  const sh = new Lembar('BPPU', [['Bulan', '', 'November 2026'], [], judul], 10), bantu = new Lembar('Bantu BPPU', []);
  sh.sel['1,12'] = '0088888888888000';
  sh.validasi = (b, k, v) => { if (b === 1 && !/^(November|Desember) 2026$/.test(v)) throw new Error('Data melanggar aturan validasi data'); };
  sh.rumus = (b, k) => b > 3 && baris[b - 4] && sh.sel['1,3'] === 'Desember 2026' ? baris[b - 4][k - 1] ?? '' : null;
  bantu.rumus = (b, k) => b === 1 && k === 2 ? sh.sel['1,3'] : null;
  return [sh, bantu];
}
const barisBppu = (agenda, bupotnya, catatan = '') => ['', 12, 2026, '0099999999999000', '0099999999999000000000', 'N/A', '24-100-02', 1000000, 2.65, 'CommercialInvoice',
  '00' + agenda + '/BAP', '26/08/2026', '0088888888888000000000', 'N/A', '', '31/12/2026', '', 26500, String(agenda), 'CONTOH', '', '', '', '', '', '', '', catatan, bupotnya];

test('BPPU: hanya baris tanpa bupot, tata letak sama dengan template', () => {
  const [sh, bantu] = tabBppu([barisBppu(1, ''), barisBppu(2, '26TEST001'), barisBppu(3, 'Masa lain: 26TEST002 (November 2026)'), barisBppu(4, 'Cek, NPWP beda: 26TEST003'), barisBppu(5, '', 'KOP belum ada.')]);
  const h = muat(sh, bantu).pajakUnduh('bppu', 12, 2026), [t] = bacaHasil(h);
  assert.equal(t[0][2], '0088888888888000');
  assert.deepEqual(t[2].slice(1, 16), plain(inti.JUDUL_BPPU));
  assert.deepEqual(t.slice(3).map(r => r[18]), ['1', '5']);
  assert.deepEqual(t[3].slice(1, 16), [12, 2026, '0099999999999000', '0099999999999000000000', 'N/A', '24-100-02', 1000000, 2.65, 'CommercialInvoice', '001/BAP', 46260, '0088888888888000000000', 'N/A', '', 46387]);
  assert.match(h.pesan.join('\n'), /2 baris belum punya bupot, 3 baris tidak[\s\S]*Agenda 3: Masa lain[\s\S]*Agenda 5: KOP/);
  assert.equal(sh.sel['1,3'], 'November 2026');
  assert.ok(sh.ditulis.every(([b, k]) => b === 1 && k === 3));
});

test('BPPU: galat di kolom bupot, bulan di luar pilihan, dan bulan tanpa baris', () => {
  let [sh, bantu] = tabBppu([barisBppu(1, '#REF!')]);
  assert.throws(() => muat(sh, bantu).pajakUnduh('bppu', 12, 2026), /galat/);
  assert.throws(() => muat(sh, bantu).pajakUnduh('bppu', 1, 2026), /belum ada dokumen/);
  assert.equal(sh.sel['1,3'], 'November 2026');
  [sh, bantu] = tabBppu([barisBppu(1, '26TEST001')]);
  assert.equal(muat(sh, bantu).pajakUnduh('bppu', 12, 2026).base64, undefined);
});
