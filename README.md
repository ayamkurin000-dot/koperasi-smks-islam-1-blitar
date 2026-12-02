# koperasi-smks-islam-1-blitar
Koperasi Guru dan Karyawan STMI Blitar


## Akun admin + dropdown nama

Login sekarang memakai dropdown "No. Anggota – Nama"; anggota tinggal memilih nama lalu mengisi PIN.
Pilihan terakhir "🔑 Pengurus (Admin)" membuka mode admin: setelah memasukkan kata sandi admin, pengurus bisa memilih anggota mana pun dari dropdown.

Aktivasi (sekali, atau ulangi setiap data diperbarui):

1. Buat `pin.csv` (jangan di-upload ke GitHub): satu baris per anggota, `no_anggota,PIN`
2. `pip install cryptography`
3. `python3 tambah_admin.py pin.csv` (akan diminta kata sandi admin, minimal 10 karakter)
4. Upload `index.html` hasilnya ke GitHub.

## Ganti PIN anggota (4 karakter)

PIN adalah kunci enkripsi data tiap anggota, jadi mengganti PIN berarti mengenkripsi ulang `data.js`.

1. Buat `pin_baru.csv` (jangan di-upload ke GitHub): `no_anggota,PIN_BARU`, PIN tepat 4 karakter (huruf/angka).
2. Lewat GitHub: simpan isinya di Secrets dengan nama `PIN_CSV_BARU` (kata sandi admin memakai secret `ADMIN_PASS` yang sudah ada), lalu jalankan workflow **Ganti PIN anggota**.
   Atau di komputer: `pip install cryptography` lalu `python3 ganti_pin.py pin_baru.csv`.
3. Setelah itu, perbarui secret `PIN_CSV` ke PIN baru supaya workflow "Tambah akun admin" tetap bisa dipakai.
4. Upload `index.html` versi terbaru (kolom PIN dibatasi 4 karakter) SETELAH data.js selesai diganti.


## Laporan Keuangan (Neraca dan Rugi-Laba), khusus admin

Menu **Laporan Keuangan** (Rugi-Laba, Neraca, Arus Kas, dan pemeriksaan silang) muncul di mode admin. Angka simpanan, pinjaman, dan jasa dihitung langsung dari data anggota.
Angka tingkat koperasi (dana-dana, biaya, pajak, pembanding tahun lalu) diambil dari Excel tahunan lewat skrip, lalu disimpan terenkripsi di `data.js`.

Setiap kali data berubah:
1. `python3 tambah_admin.py ...` (seperti biasa; ini juga menghapus blok LAP lama karena kunci admin berubah)
2. Buka Excel tahunan (mis. `2026.xlsm`), pastikan semua rumus sudah terhitung, lalu **Simpan**.
3. `pip install cryptography openpyxl` (sekali saja), lalu `python3 tambah_laporan.py 2026.xlsm`. Masukkan kata sandi admin yang sama.
4. Upload `data.js` ke GitHub. **Jangan upload file Excel.**

Di aplikasi, bagian "Pemeriksaan silang dengan Excel" membandingkan hitungan aplikasi dengan angka Excel. Kalau ada selisih, cek kelengkapan data bulan atau kesamaan data aplikasi dengan Excel.
Kas adalah angka penyeimbang (sama seperti Neraca Lajur di Excel), bukan saldo kas yang dibaca dari bank.
