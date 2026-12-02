# Panduan pasang: sistem paparan harian Aceh 3

Sistem ini terdiri dari 3 bagian dengan satu sumber data:

| Bagian | Pengguna | Alamat |
|---|---|---|
| Google Sheet "Master Paparan Harian Aceh 3" | Anda (koordinator) | Google Drive Anda |
| Dashboard PPK | PPK, Team Leader | `https://<akun>.github.io/<repo>/` |
| Aplikasi lapangan (bisa offline) | Personil per lokasi | `https://<akun>.github.io/<repo>/lapangan.html` |

## A. Pasang server (Apps Script), sekali saja, ±10 menit

1. Buka Google Sheet **Master Paparan Harian Aceh 3**, lalu pilih **Ekstensi → Apps Script**.
2. Hapus isi `Code.gs`, tempel seluruh isi file `apps-script/Code.gs`, lalu **Simpan**.
3. Kembali ke Sheet dan muat ulang halaman. Menu **Paparan Aceh 3** akan muncul.
   - Pilih **1. Siapkan sheet & folder foto** lalu izinkan akses. Langkah ini membuat folder Drive "Foto Paparan Harian Aceh 3".
   - Pilih **2. Atur PIN & kode** lalu isi:
     - **PIN_PPK:** hanya untuk PPK. Dipakai saat menekan Setujui, Tunda, Tidak perlu, atau Progres.
     - **KODE_LAPANGAN:** dibagikan ke personil lapangan.
     - **KODE_BACA (opsional):** kode untuk membuka data langsung di dashboard.
4. Di editor Apps Script pilih **Terapkan → Penerapan baru → Jenis: Aplikasi web**, lalu atur:
   - Jalankan sebagai: **Saya**
   - Yang memiliki akses: **Siapa saja**
5. Salin **URL aplikasi web** (berakhiran `/exec`).
6. Tempel URL itu ke salah satu tempat berikut:
   - `config.js` → `API_URL: "…/exec"` di repo GitHub. Cara ini berlaku untuk semua orang.
   - Atau menu ⚙ di dashboard dan di aplikasi lapangan, per perangkat.

> Setiap kali `Code.gs` diubah, pilih **Terapkan → Kelola penerapan → Edit → Versi baru**. Dengan cara ini URL tidak berubah.

## B. Personil lapangan

1. Buka `…/lapangan.html` di Chrome HP **saat ada sinyal**, lalu pilih menu **Tambahkan ke layar utama**.
2. Isi pengaturan awal: kab/kota, kode tim, dan inisial pelapor.
3. Di setiap lokasi, ikuti 4 langkah: pilih fasum → 📍 catat lokasi → isi kondisi → foto → **Simpan laporan**.
   - Laporan **tersimpan di HP walau tanpa sinyal**, lalu terkirim otomatis begitu ada sinyal.
   - Kondisi di luar dugaan ditulis di **Catatan khusus**. Centang **⚑ Minta perhatian khusus PPK** bila perlu.
   - Bila seharian tidak ada sinyal, tekan **Bagikan** untuk mengirim teks dan foto lewat aplikasi pesan sebagai cadangan.

## C. PPK / Team Leader

- Buka dashboard. Tab **Perlu keputusan** berisi lokasi baru. Tekan Setujui ditangani, Tunda, atau Tidak perlu, lalu masukkan PIN.
- Tab **Pantau penanganan** berisi lokasi yang sudah diputuskan. Tekan **＋ Catat progres** untuk mengisi persen.
- Kartu bertanda ⚑ berisi kondisi khusus yang dilaporkan lapangan.

## D. Aturan status otomatis

| Kondisi terakhir | Keputusan PPK | Status |
|---|---|---|
| Tidak rusak, atau sudah dibersihkan/diperbaiki, atau direlokasi/ditangani pihak lain | – | Tidak perlu penanganan |
| Rusak dan belum/sebagian ditangani | – atau Tunda | Menunggu keputusan PPK |
| apa saja | Ditangani, belum ada laporan sesudahnya | Diputuskan ditangani |
| apa saja | Ditangani, ada laporan sesudahnya | Dalam penanganan |
| apa saja | Progres 100% | Selesai |
| apa saja | Tidak perlu | Tidak perlu penanganan |

## E. PPT paparan per kab/kota

Generator PPT berada di folder `generator/` (Python). Perintahnya:
`python3 build_ppt.py data/data.json "Paparan Harian_<Kab>_<tanggal>.pptx"`.
Untuk update harian, minta Claude memperbarui PPT dari Google Sheet.

## Keamanan dan batasan

- Repo GitHub Pages bersifat publik. Isinya hanya kode aplikasi dan data dasar 29 Nov–1 Des (foto dasar ada di folder `foto/`). Laporan baru dan fotonya tersimpan di Sheet/Drive Anda, bukan di repo.
- URL `/exec` bisa dipanggil siapa saja yang mengetahuinya. Penulisan data dijaga KODE_LAPANGAN dan PIN_PPK, sedangkan pembacaan dijaga KODE_BACA bila diisi.
- Peta latar memakai OpenStreetMap dan butuh sinyal. Tile yang pernah dibuka akan tersimpan untuk dipakai offline. GPS tidak butuh sinyal.
