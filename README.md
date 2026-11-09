# Kasir Laundry Kiloan (Google Apps Script)

Aplikasi kasir laundry: nota, papan status cucian, lacak cucian online, pesan antar-jemput, dan laporan omzet. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (hitung harga, nota, status, pembayaran, jemput, laporan)
- `Index.html`: halaman pelanggan (harga, lacak cucian, kalkulator, minta jemput)
- `Admin.html`: panel kasir (`?page=admin`)
- `Css.html`: gaya, ikon, dan fungsi bersama
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Admin`, `Css` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh` untuk melihat 8 layanan dan sebulan nota contoh.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Sheet
- **Pengaturan**: nama laundry, alamat, WA, jam buka, `minimal_kg`, daftar parfum, `jemput_aktif` (YA/TIDAK), `password_admin` (wajib diganti).
- **Layanan**: Kode, Nama Layanan, Satuan (`kg`/`pcs`), Harga, Durasi Jam, Keterangan, Aktif.
- **Order**: terisi otomatis dari kasir. Kolom Item berisi JSON rincian, jangan diedit manual.
- **Pembayaran**: setiap DP/pelunasan tercatat di sini (sumber laporan kas masuk).
- **Jemput**: permintaan antar-jemput dari pelanggan.

## Link penting
- `<url web app>` halaman pelanggan.
- `<url web app>?nota=LD-261020-001` membuka form lacak dengan nota terisi (link ini yang dikirim ke WA pelanggan).
- `<url web app>?page=admin` panel kasir.

## Mencetak struk
Tombol **Cetak** di detail nota mencetak area struk selebar 58 mm. Pilih printer thermal di dialog cetak browser dan atur margin ke *None*.

## Catatan keamanan
- Harga selalu dihitung ulang di server dari sheet Layanan.
- Nomor nota dan pembayaran ditulis di dalam LockService.
- Lacak cucian wajib nota + 4 digit terakhir HP, dibatasi 6 percobaan per 15 menit, nama disensor, nomor HP tidak dikirim.
- Mengganti password admin di sheet langsung membatalkan sesi lama.
- Ekspor CSV memberi tanda `'` pada sel yang diawali `= + - @`.
