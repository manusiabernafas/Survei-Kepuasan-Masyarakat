# Survei Kepuasan Masyarakat / IKM (Google Apps Script)

Aplikasi Survei Kepuasan Masyarakat (SKM) untuk kantor desa/kelurahan, kecamatan, puskesmas, sekolah, dinas, atau unit layanan mana pun. Responden mengisi dari HP atau tablet kiosk, nilai IKM dihitung otomatis, dan laporan siap cetak. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

Mengikuti pola 9 unsur pelayanan dan skala 1-4 PermenPANRB No. 14 Tahun 2017.

## File
- `Code.gs`: logika server (validasi, perhitungan NRR/IKM, laporan)
- `Index.html`: halaman survei (responden / kiosk)
- `Admin.html`: dashboard dan laporan (`?page=admin`)
- `Css.html`: gaya dan fungsi bersama
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Admin`, `Css` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh` untuk melihat contoh 6 bulan data.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Pengaturan
`nama_instansi`, `alamat`, `daftar_layanan` (pisahkan koma), `penanggung_jawab`, `jabatan`, `tampilkan_ikm_publik`, `minimal_detik`, `reset_kiosk_detik`, `password_admin` (wajib diganti).

## Rumus
- NRR per unsur = total nilai unsur / jumlah responden
- IKM = (jumlah NRR x 1/9) x 25
- Mutu: A 88,31-100 · B 76,61-88,30 · C 65,00-76,60 · D 25,00-64,99
