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

Menu **Laporan Keuangan** (Hasil Usaha, Neraca, Arus Kas, Perubahan Ekuitas, Pembagian SHU, Rencana Laba Rugi RAPB, dan pemeriksaan silang) muncul di mode admin. Angka simpanan, pinjaman, dan jasa dihitung langsung dari data anggota.
Angka tingkat koperasi (dana-dana, biaya, pajak, pembanding tahun lalu) diambil dari Excel tahunan lewat skrip, lalu disimpan terenkripsi di `data.js`.

Setiap kali data berubah:
1. `python3 tambah_admin.py ...` (seperti biasa; ini juga menghapus blok LAP lama karena kunci admin berubah)
2. Buka Excel tahunan (mis. `2026.xlsm`), pastikan semua rumus sudah terhitung, lalu **Simpan**.
3. `pip install cryptography openpyxl` (sekali saja), lalu `python3 tambah_laporan.py 2026.xlsm`. Masukkan kata sandi admin yang sama.
4. Upload `data.js` ke GitHub. **Jangan upload file Excel.**

Di aplikasi, bagian "Pemeriksaan silang dengan Excel" membandingkan hitungan aplikasi dengan angka Excel. Kalau ada selisih, cek kelengkapan data bulan atau kesamaan data aplikasi dengan Excel.
Kas adalah angka penyeimbang (sama seperti Neraca Lajur di Excel), bukan saldo kas yang dibaca dari bank.

### Riwayat Update

Setiap `tambah_laporan.py` (atau `jalankan_laporan.bat`) dijalankan, aplikasi mencatat satu entri riwayat: waktu (WIB), nama dan waktu simpan file Excel, jumlah anggota, serta **apa yang berubah** dibanding update sebelumnya (anggota baru atau tidak terbaca, anggota yang datanya berubah beserta bulannya, total per bulan, dan angka-angka dari Excel). Riwayat tampil di menu **Riwayat Update** (mode admin), terenkripsi dengan kata sandi admin, dan menyimpan 30 update terakhir.

- Update pertama hanya mencatat keadaan awal; perbandingan mulai dari update kedua.
- Urutan kerja setelah data bulan baru dibuat: `tambah_admin.py` dulu (agar salinan admin diperbarui), lalu `jalankan_laporan.bat`.
- `tambah_admin.py` memindahkan riwayat ke kunci admin baru selama kata sandi admin sama. Kalau kata sandi berbeda, riwayat lama tidak bisa dipindahkan dan dimulai baru.
- Riwayat menunjukkan anggota dan bulan mana yang berubah serta selisih total, bukan nilai lama dan baru per anggota.

### Cetak paket laporan (RAT)

Tombol **Cetak paket laporan (RAT) / simpan PDF** di menu Laporan Keuangan mencetak 6 halaman: sampul, Perhitungan Hasil Usaha, Neraca, Arus Kas, Perubahan Ekuitas, dan Pembagian SHU (dengan kolom tanda tangan Ketua dan Bendahara). Tabel pemeriksaan silang dan catatan internal tidak ikut tercetak. Hasil cetak selalu teks hitam di latar putih, juga saat aplikasi berada di mode gelap. Pilih bulan di tombol Jan sampai Des sebelum mencetak. Persentase SHU dan nama penandatangan dibaca dari Excel (sheet Pemb. SHU dan SPJ SHU), jadi jalankan `jalankan_laporan.bat` lagi kalau berubah.

### Bilah admin dan menu dropdown

Bilah tombol admin satu baris, lebar tombol sama, urutan kiri ke kanan: **Anggota**, **Home**, **Rekap Keuangan**, **Laporan Keuangan**, **Riwayat Update**.

Tombol **Home** dan **Laporan Keuangan** membuka menu dropdown tepat di bawah bilah (bukan kartu berjajar di halaman). Pilih satu item, menu menutup dan hanya isi yang dipilih yang tampil. Menu juga menutup kalau menekan di luar menu, menekan tombolnya lagi, atau menekan Esc.

### Menu Home (tampilan admin)

Dropdown **Home** berisi Tampilan awal dan delapan pilihan, dikelompokkan: **Simpanan** (Jumlah Simpanan, Simpanan Wajib), **Sukarela** (Sukarela Minus, Sukarela Lebih Kecil / Tidak Setor, Sukarela Lebih Besar dari Rutin), dan **Pinjaman** (Rincian Peminjam, Angsuran Bolong, Jasa Bolong). Tanpa pilihan, Home otomatis menampilkan dua jendela bertumpuk: **Sukarela Minus** di atas dan **Rincian Peminjam** di bawahnya (urut pinjaman terbesar). Keduanya dibuat setinggi layar HP dan bisa di-scroll di dalam jendelanya, jadi tampil sekaligus. Judul tiap jendela berpita warna dan memuat jumlahnya (mis. "Sukarela Minus - 4 Anggota", "Rincian Peminjam - 72 Peminjam"). Di bawah jendela Rincian Peminjam selalu terlihat **Total sisa pinjaman (keseluruhan)**: jumlah sisa pinjaman semua anggota yang masih berhutang, termasuk pinjaman dari tahun-tahun sebelumnya (bukan hanya pinjaman baru tahun berjalan), sama dengan jumlah baris di daftar. Item **Tampilan awal** di dropdown Home mengembalikan ke tampilan ini.

- **Jumlah Simpanan**: tabel semua anggota dengan kolom No, Nama anggota, Pokok, Wajib, Sukarela, Khusus (rincian seperti kartu "Rincian simpanan" di Tampilan Per Anggota), dan **Jumlah simpanan** di kolom paling kanan, lengkap dengan baris jumlah keseluruhan di bawah. Urutan bawaan dari simpanan terbesar; bisa diganti ke nomor anggota. Simpanan sukarela yang minus tampil merah dan mengurangi jumlah.
- **Sukarela Minus** dan **Rincian Peminjam**: isinya sama seperti sebelumnya, hanya sekarang tampil setelah tombolnya ditekan.
- **Sukarela Lebih Kecil / Tidak Setor** dan **Sukarela Lebih Besar dari Rutin**: dulu satu kartu "Simpanan Sukarela" dengan tombol filter, sekarang dua kartu sendiri. Nominal rutin = setoran sukarela yang paling sering dalam setahun; bulan yang setorannya kurang/nol dicatat di kartu pertama, yang lebih besar di kartu kedua.
- **Angsuran Bolong** dan **Jasa Bolong**: dulu satu kartu "Angsuran & Jasa" dengan tombol Semua / Angsuran terputus / Jasa bolong / Keduanya bolong, sekarang dua kartu sendiri. Bolong = awal bulan masih punya sisa pinjaman tetapi angsuran (atau jasa) bulan itu Rp0.

### Menu pilihan laporan (tampilan admin)

Tombol **Laporan Keuangan** di bilah admin membuka dropdown daftar laporan. Sebelum ada yang dipilih, tidak ada laporan yang tampil. Pilih salah satu, maka hanya laporan itu yang ditampilkan; tekan tombol Laporan Keuangan lagi untuk memilih laporan lain.

Isi menu: **Neraca Lajur**, **Komparatif**, **Rugi-Laba (Hasil Usaha)**, **Neraca**, **Arus Kas**, **Perubahan Ekuitas**, **Pembagian SHU**, **Rencana Laba Rugi (RK dan RAPB)**, **Lampiran RAPB**, **Rekonsiliasi Kas**, dan **Pemeriksaan silang dengan Excel**.

- Pilihan bulan (Jan sampai Des) berlaku untuk semua laporan dan tetap ada saat berpindah laporan.
- **Neraca Lajur** menampilkan neraca awal, mutasi, dan neraca akhir (debet dan kredit) dari angka yang sama dengan Neraca. **Komparatif** membandingkan angka tahun berjalan dengan akhir tahun lalu, lengkap dengan selisih dan persentase.
- Tombol **Cetak paket laporan (RAT) / simpan PDF** tetap mencetak paket lengkap (sampul sampai Rencana Laba Rugi dan Lampiran RAPB), apa pun laporan yang sedang dipilih di layar.

### Rekonsiliasi Kas

Kas di Neraca dihitung sebagai angka penyeimbang, jadi belum tentu sama dengan uang yang sebenarnya ada. Menu **Laporan Keuangan** punya bagian **Rekonsiliasi Kas** yang membandingkan Kas laporan dengan saldo kas dan bank yang sebenarnya.

1. Saat `jalankan_laporan.bat` dijalankan, file `rekonsiliasi_kas.txt` dibuat otomatis di folder yang sama (kalau belum ada). Buka dengan Notepad dan ikuti petunjuk di dalamnya.
2. Isi tanggal, saldo kas tunai, dan saldo tiap rekening bank. Opsional: selisih yang sudah diketahui, seperti setoran dalam perjalanan (+) atau cek beredar (-).
3. Simpan, jalankan `jalankan_laporan.bat` lagi, lalu upload `data.js`. File `rekonsiliasi_kas.txt` tidak diupload.

Selisih (saldo riil dikurangi Kas laporan) selain nol adalah tanda ada transaksi yang belum tercatat atau tercatat tidak sesuai. Bagian ini tidak ikut tercetak di paket RAT. Perubahan saldo riil tercatat di Riwayat Update.

### Format angka akuntansi

Semua angka rupiah di dalam tabel (laporan, rekap, tabel anggota) tampil seperti format Accounting Rp Indonesia di Excel: "Rp" rata kiri, angka rata kanan dengan titik ribuan, negatif dalam kurung, dan nol sebagai tanda strip. Angka yang berdiri sendiri (kartu ringkasan, catatan, tombol) tetap memakai format biasa seperti `Rp1.234.567`.

### Rencana Laba Rugi (RK dan RAPB)

Menu Laporan Keuangan memuat **Rencana Laba Rugi**: realisasi tahun berjalan (dihitung dari data anggota) dibanding rencana tahun depan dan rencana tahun berjalan (dibaca dari sheet Rencana R-L di Excel), lengkap dengan kolom capaian. Ada juga **Lampiran RAPB**: rincian rencana pengeluaran per kelompok (dari sheet Ren. Peng) dan perbandingannya dengan pengeluaran riil (dari sheet Riil Peng). Keduanya ikut tercetak di paket RAT (9 halaman). Jalankan `jalankan_laporan.bat` lagi kalau sheet itu berubah.
