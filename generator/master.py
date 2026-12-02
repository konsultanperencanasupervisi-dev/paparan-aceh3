# Master data Gayo Lues - sumber: laporan lapangan 29 Nov - 1 Des 2026 & paparan sebelumnya
KAB={"id":"GL","nama":"Kabupaten Gayo Lues","ibukota":"Blangkejeren",
 "akses":[{"jalur":"Via Lintas Timur & Tengah","jarak":"455 km","waktu":"± 10 jam 38 menit","img":"29_s02_70ce7e6586.jpg"},
          {"jalur":"Via Lintas Barat","jarak":"452 km","waktu":"± 9 jam 45 menit","img":"29_s02_b4d3bc19c3.jpg"}],
 "akses_udara":"Banda Aceh – Gayo Lues ± 1 jam 10 menit (Susi Air, Selasa & Jumat 11.10–12.25 WIB)",
 "akses_sumber":"Rute Google Maps, Kota Banda Aceh → Blangkejeren",
 "kronologi":[
  ("18–28 Nov 2025","Banjir bandang & longsor besar melanda 11 kecamatan; ruas Blangkejeren–Pining terputus, beberapa sekolah di Kec. Pining rusak.","BPBD Gayo Lues via Metro TV, 28 Nov 2025"),
  ("13 Sep 2026","Banjir di Desa Badak dan Desa Rigeb, Kec. Dabun Gelang.","BPBA via InfoPublik / Metro TV"),
  ("9 Okt 2026","Banjir & longsor di 5 kecamatan (Blangkejeren, Dabun Gelang, Putri Betung, Kuta Panjang, Blangjerango); longsor di Agusen dan Kendawi.","BPBA via Metro TV, 14 Okt 2026"),
  ("28 Okt 2026","Banjir bandang di Desa Badak, Kec. Dabun Gelang.","iNews, 29 Okt 2026; laporan survei lapangan"),
  ("22 Okt–2 Nov 2026","Kemen PU menormalisasi Sungai Pangur, memperbaiki tanggul Desa Badak, dan menangani Sungai Pining.","Kementerian PU via InfoPublik"),
  ("7–8 Nov 2026","Luapan sungai membawa kayu gelondongan dan lumpur tebal; 110 rumah terdampak di Desa Pertik, 19 warga mengungsi.","BNPB (konferensi pers) & BPBD Gayo Lues"),
  ("12–13 Nov 2026","Hujan deras; 4 jembatan putus, permukiman 8 desa terendam 50–150 cm; Poskesdes Palok terdampak.","BPBD Gayo Lues; Pusdalops PB BPBD 25 Nov 2026"),
 ]}
KEC=["Dabun Gelang","Blangkejeren","Pining","Blangjerango"]
# kondisi: rusak (Ya/Tidak) ; penanganan_lap (Belum/Sebagian/Sudah/Direlokasi-pihak lain)
F=[
 dict(id="GL-01",nama="Poskesdes & Posyandu Anggrek",jenis="Kesehatan",desa="Rigeb",kec="Dabun Gelang",lat=3.99690471,lon=97.3556671,foto="29_s06"),
 dict(id="GL-02",nama="TPA Uswatun Hasanah",jenis="Pendidikan",desa="Rigeb",kec="Dabun Gelang",lat=3.99686831,lon=97.35575544,foto="29_s07"),
 dict(id="GL-03",nama="Masjid Al-Ikhlas",jenis="Ibadah",desa="Rigeb",kec="Dabun Gelang",lat=3.99679128,lon=97.35558327,foto="29_s08"),
 dict(id="GL-04",nama="Poskesdes Badak",jenis="Kesehatan",desa="Badak",kec="Dabun Gelang",lat=None,lon=None,foto="29_s13"),
 dict(id="GL-05",nama="SD Kendawi",jenis="Pendidikan",desa="Kendawi",kec="Dabun Gelang",lat=None,lon=None,foto="30_s09"),
 dict(id="GL-06",nama="SMP Negeri Satu Atap Kendawi",jenis="Pendidikan",desa="Kendawi",kec="Dabun Gelang",lat=None,lon=None,foto="30_s10"),
 dict(id="GL-07",nama="Poskesdes Palok",jenis="Kesehatan",desa="Palok",kec="Blangkejeren",lat=None,lon=None,foto="29_s10"),
 dict(id="GL-08",nama="Kantor Pengulu Agusen",jenis="Pemerintahan",desa="Agusen",kec="Blangkejeren",lat=None,lon=None,foto="30_s08"),
 dict(id="GL-09",nama="Yayasan Bunayya (MI/MTs)",jenis="Pendidikan",desa="Pertik",kec="Pining",lat=4.08589175,lon=97.58600439,foto="01_s06"),
 dict(id="GL-10",nama="Lapangan Futsal Pertik",jenis="Olahraga",desa="Pertik",kec="Pining",lat=None,lon=None,foto="01_s07,01_s08"),
 dict(id="GL-11",nama="Lapangan Futsal Ekan",jenis="Olahraga",desa="Ekan",kec="Pining",lat=4.06817869,lon=97.58471067,foto="01_s09,01_s10"),
 dict(id="GL-12",nama="Poskesdes Ekan",jenis="Kesehatan",desa="Ekan",kec="Pining",lat=4.06794376,lon=97.5849269,foto="01_s11"),
 dict(id="GL-13",nama="Poskesdes Sekuelen",jenis="Kesehatan",desa="Sekuelen",kec="Blangjerango",lat=None,lon=None,foto="01_s12,01_s13,01_s14"),
]
# Update harian: (tgl, id, rusak, penanganan_lap, kondisi, usulan, kendala, catatan_khusus, perhatian)
U=[
 ("2026-11-29","GL-01","Ya","Belum","Tumpukan kayu terbawa banjir di belakang bangunan; endapan lumpur di dalam bangunan dan halaman.","Pembersihan kayu dengan ekskavator; pembersihan lumpur lantai; pemeriksaan kolom dan rangka atap.","","",""),
 ("2026-11-29","GL-02","Ya","Belum","Belum dibersihkan; dinding rusak dan lantai berlumpur; elevasi bangunan sama dengan saluran terdekat.","Koordinasi dengan Kepala Desa Rigeb; pembersihan ruang dalam dan halaman.","","Elevasi bangunan setara saluran, rawan tergenang kembali.","Ya"),
 ("2026-11-29","GL-03","Tidak","Sudah","Sudah dibersihkan dan diperbaiki warga secara gotong royong; tidak ada kerusakan bangunan.","-","","",""),
 ("2026-11-29","GL-04","Tidak","Sudah","Sudah dibersihkan dan diperbaiki warga; tidak ada kerusakan bangunan.","-","","",""),
 ("2026-11-29","GL-07","Tidak","Sudah","Sudah dibersihkan dan diperbaiki warga; dampak hanya pada halaman dan jalan depan, bukan bangunan.","-","","",""),
 ("2026-11-29","GL-09","Ya","Sebagian","Jalan akses utama dibersihkan sebagian; endapan lumpur di halaman depan/belakang; tumpukan kayu di belakang; belum ada saluran memadai.","Lanjutan pembersihan jalan; pembersihan lumpur; pembuatan saluran dan barrier tanggul belakang sekolah.","","",""),
 ("2026-11-30","GL-09","Ya","Sebagian","Jalan akses utama sudah bersih seluruhnya; endapan lumpur di samping sekolah; saluran masih dikerjakan.","Pembersihan kayu dan lumpur samping sekolah (ekskavator); lanjutan saluran dan barrier tanggul.","","",""),
 ("2026-11-30","GL-08","Tidak","Sudah","Sudah dibersihkan dan diperbaiki warga; tidak ada kerusakan bangunan.","-","","",""),
 ("2026-11-30","GL-05","Ya","Direlokasi/pihak lain","Rusak parah, sekolah telah direlokasi.","-","","Sudah direlokasi; tidak ditangani paket ini.",""),
 ("2026-11-30","GL-06","Ya","Sebagian","Sudah dibersihkan warga dan dipakai belajar, belum pulih total; pagar hilang terbawa banjir; halaman sangat dekat sungai.","Koordinasi dengan BWS/SDA, termasuk kemungkinan relokasi.","","Halaman sangat dekat sungai; perlu kajian BWS/SDA.","Ya"),
 ("2026-12-01","GL-09","Ya","Sebagian","Pembuatan dan pengisian tanggul belakang sekolah, pembersihan area belakang; 6 pekerja, 1 ekskavator.","Pengisian tanggul box; jarak tanggul ke saluran min. 1 m; percepat pembersihan halaman.","Pelaksana tidak di tempat, koordinasi sulit.","",""),
 ("2026-12-01","GL-10","Ya","Belum","Lapangan tertimbun tumpukan kayu dan endapan lumpur; belum ada pekerjaan; tenaga kerja dan alat belum tersedia.","Mobilisasi alat berat untuk pembersihan kayu dan lumpur (kondisi parah).","Alat berat belum siap; pelaksana tidak di tempat.","",""),
 ("2026-12-01","GL-11","Ya","Belum","Timbunan tanah, batu, dan batang kayu di area lapangan; belum ada pekerjaan.","Mobilisasi alat berat untuk pembersihan.","Alat berat belum siap; belum ada kontak pelaksana.","",""),
 ("2026-12-01","GL-12","Tidak","Sudah","Sudah dibersihkan warga dan kembali ditempati.","-","Pelaksana tidak di tempat.","",""),
 ("2026-12-01","GL-13","Tidak","Sudah","Sudah dibersihkan pihak terkait.","-","","Bangunan di antara 2 aliran sungai; tidak digunakan karena khawatir banjir susulan.","Ya"),
]
# Keputusan PPK yang sudah berjalan (perlu dikonfirmasi PPK)
K=[("GL-09","Ditangani","2026-11-29","Pekerjaan sudah berjalan sebelum sistem; tanggal keputusan formal perlu dikonfirmasi PPK.",None)]
EXCLUDE={"01_s12_506fc43142"}  # foto wajah personel
