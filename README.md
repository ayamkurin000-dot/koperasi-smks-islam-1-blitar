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
