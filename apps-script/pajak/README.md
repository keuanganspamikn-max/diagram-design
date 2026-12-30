# Menu Pajak untuk Google Sheets

Menu **Pajak** di Google Sheet monitoring dokumen, dengan tiga butir:

| Menu | Kegunaan |
|---|---|
| **Upload Coretax** | Memasukkan export Pajak Masukan atau bupot PPh 23/4(2) ke tabnya. Baris baru ditambahkan, yang sudah ada dilewati, status yang berubah diperbarui. |
| **Unduh PJK-02/04** | File Excel berisi PJK-02 dan PJK-04 untuk bulan yang dipilih. |
| **Unduh import BPPU** | File Excel berisi baris yang belum punya bupot untuk bulan yang dipilih, dengan susunan kolom lembar DATA di template BPPU Excel to XML. |

## Cara pasang (sekali saja)

1. Buat salinan Sheet dulu lewat **File → Buat salinan**. Pasang dan coba di salinan itu sebelum di Sheet asli.
2. Buka **Ekstensi → Apps Script**.
3. Klik **+ → Skrip**, beri nama `Pajak`, hapus isinya, lalu tempel seluruh isi [`Pajak.gs`](Pajak.gs).
4. Cari `function onOpen()` di file lain pada project yang sama:
   - **Sudah ada:** tambahkan satu baris `menuPajak();` di dalamnya. Jangan membuat `onOpen` kedua, karena hanya satu yang akan jalan.

     ```js
     function onOpen() {
       menuPajak();
       // ... isi lama tetap di sini
     }
     ```
   - **Belum ada:** tambahkan `function onOpen() { menuPajak(); }` di file `Pajak`.
5. Simpan, lalu muat ulang Sheet. Saat menu pertama kali diklik, Google meminta izin. Klik **Izinkan**.

Script bekerja di Sheet tempat ia dipasang, jadi tidak ada ID yang perlu diisi. Semua orang yang boleh mengedit Sheet bisa memakai menunya.

## Cara pakai tiap bulan

1. Unduh export dari Coretax. Jangan dibuka lalu disimpan ulang di Excel, karena nomor panjang bisa rusak.
2. **Pajak → Upload Coretax**, pilih file. Rencana perubahan ditampilkan dulu. Klik **Simpan ke Sheet** kalau sudah benar.
3. Ulangi untuk export yang satu lagi.
4. **Pajak → Unduh import BPPU** atau **Unduh PJK-02/04**, pilih bulan, lalu salin sesuai petunjuk di file.

## Yang dijaga

- Kolom rumus tidak ditulis: T-U di Pajak Masukan; O, P, R di tab PPh.
- Tidak ada baris yang dihapus. Nilai rupiah yang berbeda dengan export hanya dilaporkan.
- NPWP, nomor faktur, dan nomor bupot disimpan sebagai teks.
- Kalau judul kolom tidak cocok atau ada satu isi yang tidak terbaca, seluruh file ditolak dan tidak ada yang ditulis.
- Saat mengunduh, pilihan bulan di tab BPPU dan Isi PJK diganti sebentar, lalu dikembalikan. Orang lain yang sedang membuka tab itu bisa melihatnya berubah sesaat.

## Yang belum pasti

- **Judul kolom export diambil dari judul di Sheet, belum dicocokkan dengan file asli dari Coretax.** Kalau berbeda, upload ditolak dan kolom yang tidak ditemukan disebutkan. Tambahkan nama kolom aslinya di `alias` pada daftar `TUJUAN` di `Pajak.gs`.
- Tanggal seperti `03/12/2026` dibaca sebagai 3 Desember.
- Script diuji dengan tiruan layanan Google, belum di Google Sheets sungguhan.

## Tes

```sh
node --test apps-script/pajak/pajak.test.js
```

Butuh Node.js 22.2 atau lebih baru. Semua data di tes adalah karangan. Repositori ini publik: jangan menyimpan export asli, NPWP, nama rekanan, atau ID Sheet di sini.
