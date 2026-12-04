/* ISI MENU HOME UNTUK ANGGOTA (bukan admin).
   File ini TIDAK terenkripsi dan terbaca siapa pun yang membuka aplikasi: jangan isi data rahasia (nomor rekening pribadi, PIN, dsb).
   Boleh diedit pengurus kapan saja, lalu upload ulang info.js ke GitHub. Tidak perlu menjalankan skrip apa pun.

   Cara mengisi tiap blok di dalam  b:[ ... ]
     'teks biasa'                                  -> satu paragraf
     ['ul',['butir 1','butir 2']]                  -> daftar butir
     ['tbl',['Kolom A','Kolom B'],[['a1','b1'],...]] -> baris dua kolom; nilai null tampil "belum diisi"
     ['dok','Judul dokumen','Nomor','Tanggal','dokumen/nama-file.pdf']  -> baris dokumen. Nomor/Tanggal/file boleh null.
                                                   File: taruh PDF di folder "dokumen" lalu tulis jalurnya, atau tulis alamat https://...
     ['qa',[['Pertanyaan','Jawaban'],...]]         -> tanya jawab
     ['note','catatan kecil']                      -> catatan abu-abu
   Item yang b-nya kosong [] tampil "Informasi ini belum diisi oleh pengurus."
   Pengumuman: isi array pengumuman, terbaru di paling atas: {tgl:'1 Januari 2027',judul:'...',isi:'...'} */
const INFO={
pengumuman:[],
item:{
beranda:{b:[
'Selamat datang di aplikasi Koperasi Guru dan Karyawan SMK Islam 1 Blitar.',
'Ketuk tombol Simpanan Saya untuk melihat posisi simpanan dan pinjaman Anda. Menu Home berisi profil, susunan pengurus, dokumen legal, aturan koperasi, dan informasi lainnya.'
]},
profil:{b:[]},
visi:{b:[]},
pengurus:{b:[
['tbl',['Jabatan','Nama'],[['Pembina',null],['Ketua',null],['Sekretaris',null],['Bendahara',null],['Pembantu Bendahara',null],['Pembantu Umum',null],['Pengawas 1',null],['Pengawas 2',null],['Karyawan 1',null],['Karyawan 2',null]]],
['note','Masa bakti pengurus: belum diisi.']
]},
akta:{b:[
['dok','Akta Pendirian Koperasi',null,null,null],
['dok','Akta Perubahan (jika ada)',null,null,null]
]},
adart:{b:[
['dok','Anggaran Dasar (AD)',null,null,null],
['dok','Anggaran Rumah Tangga (ART)',null,null,null]
]},
legal:{b:[
['dok','SK Pengesahan Badan Hukum',null,null,null],
['dok','Nomor Induk Koperasi (NIK)',null,null,null],
['dok','NPWP Koperasi',null,null,null],
['dok','Nomor Induk Berusaha (NIB)',null,null,null]
]},
anggota:{b:[]},
simpanan:{b:[
['tbl',['Jenis simpanan','Ketentuan'],[
['Simpanan Pokok','Rp100.000 per anggota.'],
['Simpanan Wajib','Rp25.000 setiap bulan.'],
['Simpanan Sukarela','Besar setoran bebas; dapat disetor dan diambil. Setoran dan pengambilan dicatat tiap bulan.'],
['Simpanan Khusus',null]]],
'Saham dihitung dari total simpanan tiap bulan dibagi Rp15.000, lalu dijumlahkan sepanjang tahun. Saham menjadi dasar pembagian jasa simpanan dalam SHU.'
]},
pinjaman:{b:[
'Angsuran dan jasa pinjaman dibayar setiap bulan. Selama pinjaman belum lunas, jasa tetap wajib dibayar.',
['tbl',['Hal','Ketentuan'],[['Batas pinjaman',null],['Jasa pinjaman',null],['Jangka waktu',null],['Syarat pengajuan',null]]]
]},
shu:{s:'Pembagian SHU tahun buku 2026',b:[
['tbl',['Dana','Persentase'],[['Cadangan','25%'],['Jasa Anggota (Simpanan)','25%'],['Jasa Anggota (Partisipasi)','25%'],['Pengurus','10%'],['Karyawan','5%'],['Pendidikan','5%'],['Sosial','5%'],['Jumlah','100%']]],
'Jasa simpanan dibagi menurut saham simpanan anggota, sedangkan jasa partisipasi menurut partisipasi anggota dalam jasa pinjaman.',
['note','Persentase ini untuk tahun buku 2026 dan dapat berubah sesuai keputusan Rapat Anggota.']
]},
lain:{b:[]},
umum:{b:[
['tbl',['Kegiatan','Keterangan'],[['Jadwal Rapat Anggota Tahunan (RAT)',null]]]
]},
kontak:{b:[
['tbl',['Layanan','Keterangan'],[['Alamat sekretariat',null],['Jam layanan',null],['Telepon / WhatsApp pengurus',null]]]
]},
faq:{b:[
['qa',[
['Bagaimana cara melihat simpanan dan pinjaman saya?','Ketuk Simpanan Saya, lalu pilih bulan yang ingin dilihat.'],
['Angka saya tidak sesuai dengan catatan saya. Apa yang harus dilakukan?','Hubungi pengurus koperasi untuk dicek bersama.'],
['Saya lupa PIN. Bagaimana?','PIN diberikan oleh pengurus. Minta pengurus untuk menggantinya.'],
['Mengapa data bulan terbaru belum muncul?','Data diperbarui pengurus setiap kali rekap bulan baru selesai.']
]]
]}
}};
