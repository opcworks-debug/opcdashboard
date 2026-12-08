# Dashboard KPI OPC 2026 (Streamlit)

File di repo GitHub (semua di root repo):
`app.py`, `excel_parser.py`, `dashboard.html`, `requirements.txt`, `data/.gitkeep`

## Deploy di Streamlit Cloud
1. Hapus file lama dari repo: `Procfile`, folder `static/`, dan `app.py` versi Flask. Upload file dari zip ini.
2. Streamlit Cloud -> app Anda -> Settings -> **Secrets**, isi seperti `.streamlit/secrets.toml.example`.
3. Reboot app.

## Cara pakai
Buka dashboard -> "Unggah data Excel terbaru" -> isi password -> pilih file -> Proses dan simpan.

## Data permanen
Tanpa `GITHUB_TOKEN`, data hanya tersimpan sementara dan hilang saat app di-reboot atau di-redeploy.
Dengan `GITHUB_TOKEN` + `GITHUB_REPO`, data disimpan ke branch `data` (file `data.json`) di repo Anda,
sehingga permanen dan tidak memicu redeploy. Buat token di GitHub: Settings -> Developer settings ->
Fine-grained tokens, repo = opcdashboard, izin **Contents: Read and write**.

## Semua isi dashboard berasal dari file Excel
Tidak ada angka, nama departemen, atau narasi yang tertanam di `dashboard.html`.
Sebelum ada unggahan, dashboard menampilkan "Belum ada data".

| Bagian dashboard | Sumber di Excel |
|---|---|
| Angka, periode, daftar departemen, skor Corporate, Akurasi by Audit | Sheet `Input Kepatuhan/Akurasi Monthly/Weekly` |
| Ringkasan positif/negatif otomatis, sorotan, peta | Dihitung dari angka di atas |
| Penjelasan penyebab (Ringkasan Eksekutif) dan catatan per departemen | Sheet **Catatan** (opsional, lihat bawah) |
| Judul dan subjudul halaman | Secrets `TITLE_OPC`, `SUBTITLE_OPC`, `TITLE_OM`, `SUBTITLE_OM` (opsional) |

### Sheet "Catatan" (opsional)
Nama sheet harus mengandung kata `catatan`. Baris pertama adalah header:

| Indikator | Departemen | Jenis | Isi |
|---|---|---|---|
| Kepatuhan Monthly | | Positif | IT dan Audit selalu tepat waktu. |
| Akurasi Weekly | | Negatif | Akurasi Audit Finance sempat 50%. |
| | Finance | Catatan | Perlu evaluasi cara antisipasi keterlambatan. |

- `Departemen` terisi -> tampil di halaman **Detail Departemen** departemen itu.
- `Departemen` kosong + `Indikator` + `Jenis` Positif/Negatif -> tampil di **Ringkasan Eksekutif**.
- `Indikator` boleh ditulis `Kepatuhan Monthly`, `Akurasi Monthly`, `Kepatuhan Weekly`, `Akurasi Weekly`.
- Catatan selalu mengikuti file terbaru. Kalau file baru tidak punya sheet Catatan, catatan lama dihapus
  supaya tidak ada penjelasan basi yang menempel pada angka baru.

## Beberapa dataset (OPC dan OM)
Di atas dashboard ada pilihan **OPC / OM**. Setiap dataset punya file Excel, data, dan catatan sendiri,
dan unggahan selalu masuk ke dataset yang sedang dipilih. Data disimpan terpisah sebagai
`data_opc.json` dan `data_om.json` (di folder `data/`, dan di branch `data` GitHub kalau token diisi).
File `data.json` dari versi sebelumnya otomatis dibaca sebagai data OPC.

Menambah dataset baru: ubah satu baris di `app.py`:
```python
DATASETS = {"opc": "OPC", "om": "OM"}   # contoh menambah: "xyz": "XYZ"
```
Setiap file Excel harus berformat sama (sheet Input Kepatuhan/Akurasi Monthly/Weekly).

## Mengosongkan data
Tombol kosongkan data tidak ditampilkan di aplikasi. Untuk mengosongkan satu dataset secara manual:
GitHub -> repo -> pilih branch `data` -> hapus file `data_opc.json` (atau `data_om.json`) -> Commit.
Dashboard kembali ke "Belum ada data" dalam sekitar 30 detik. Fungsi `clear_data` masih ada di `app.py` bila ingin dipakai lagi.

## 1. Penyimpanan permanen ke GitHub
Tanpa ini, data hilang saat app di-reboot. Langkah satu kali:
1. GitHub -> foto profil -> **Settings** -> **Developer settings** -> **Personal access tokens** -> **Fine-grained tokens** -> **Generate new token**.
2. Isi nama (mis. `opcdashboard-data`) dan **Expiration** (mis. 1 tahun; catat tanggalnya, token yang kedaluwarsa membuat penyimpanan gagal).
3. **Repository access** -> *Only select repositories* -> pilih `opcdashboard`.
4. **Permissions** -> *Repository permissions* -> **Contents: Read and write**. Lainnya biarkan.
5. **Generate token**, salin (hanya tampil sekali).
6. Streamlit Cloud -> Settings -> Secrets, isi `GITHUB_TOKEN` dan `GITHUB_REPO` (lihat `.streamlit/secrets.toml.example`).
7. Unggah satu file Excel, lalu reboot app. Kalau data masih tampil, penyimpanan permanen sudah bekerja. Cek juga branch `data` di GitHub.
Data akan tersimpan di branch `data` (dibuat otomatis), jadi tidak memicu redeploy.

## 7. Akun admin per orang dan riwayat aktivitas
Di Secrets, buat tabel `[admins]` (di baris paling bawah) berisi `nama = "password"`. Admin masuk dengan nama pengguna
dan password. Setiap unggah, pengosongan data, dan tes koneksi tercatat (waktu WIB, pengguna, dataset, nama file)
dan ditampilkan di **Riwayat aktivitas** pada area admin. Riwayat tersimpan di `audit.json` (branch `data`)
dan **tidak** ikut ke halaman publik. Menambah atau mencabut admin: ubah daftar di Secrets lalu Save.
Kalau hanya `UPLOAD_PASSWORD` yang diisi, tetap berjalan seperti sebelumnya (satu password, tercatat sebagai "admin").

## 6. Pengingat departemen yang belum melapor
Berjalan terjadwal di GitHub Actions (Streamlit Cloud tidak bisa menjalankan tugas terjadwal).
Setiap Senin sampai Jumat pukul 09:00 WIB, `scripts/reminder.py` membaca data terbaru dan mengirim daftar departemen
yang kosong di periode terakhir, serta mengingatkan admin bila data belum diperbarui 7 hari atau lebih.
Kalau semuanya beres, tidak ada pesan yang dikirim.

File yang harus ada di repo: `scripts/reminder.py` dan `.github/workflows/reminder.yml`.
Pasang rahasia di GitHub: repo -> **Settings** -> **Secrets and variables** -> **Actions** -> **New repository secret**.

**Telegram** (paling mudah): chat ke @BotFather -> `/newbot` -> salin token. Masukkan bot ke grup tim, kirim satu pesan
di grup, lalu buka `https://api.telegram.org/bot<TOKEN>/getUpdates` untuk melihat `chat` -> `id` (grup biasanya diawali minus).
Secrets: `TELEGRAM_BOT_TOKEN`, `TELEGRAM_CHAT_ID`.

**Email** (opsional): Secrets `SMTP_HOST` (mis. smtp.gmail.com), `SMTP_PORT` (587), `SMTP_USER`, `SMTP_PASS`
(untuk Gmail pakai *App password*), `EMAIL_TO` (dipisah koma).

**Variabel opsional** (tab *Variables*): `DATASETS` bila dataset Anda bukan `opc:OPC,om:OM`.

Uji coba: tab **Actions** -> *Pengingat KPI* -> **Run workflow**. Hasil pesan juga tampil di log.
Catatan: GitHub dapat menonaktifkan jadwal otomatis pada repo yang tidak aktif lama; bila terjadi, klik *Enable* di tab Actions.

## Target per departemen dan indikator
**Cara utama (tanpa mengubah Excel):** di area admin dashboard, bagian **Target per departemen dan indikator (%)**.
Tabel bisa diedit langsung: baris = Corporate, Semua departemen, dan tiap departemen; kolom = indikator.
Isi 0 sampai 100 (kosong = tanpa target), lalu klik **Simpan target**. Untuk target 100% di semua, klik
**Terapkan target 100% ke semua**. Departemen yang selnya kosong memakai nilai baris **Semua departemen**.
Perubahan target tercatat di Riwayat aktivitas dan tidak mengubah tanggal "diperbarui" data.

**Cara alternatif:** sheet opsional bernama **Target** di Excel (nama sheet harus mengandung kata `target`):

| Departemen | Kepatuhan Monthly | Kepatuhan Weekly | Akurasi Monthly | Akurasi Weekly |
|---|---|---|---|---|
| Corporate | 95 | 95 | 95 | 95 |
| Semua departemen | 90 | 90 | 90 | 90 |
| Finance | 100 | 100 | 95 | 95 |

Nilai boleh `95`, `0,95`, atau `95%`. Kalau file punya sheet Target, target diganti seluruhnya. Kalau tidak,
target yang sudah tersimpan (dari tabel di aplikasi) **tidak diubah**. Setelah unggah, aplikasi memperingatkan
bila ada nama departemen di sheet Target yang tidak ada di data (salah ketik).

Capaian = rata-rata seluruh periode yang tercatat (untuk kepatuhan: persentase tepat waktu).
Tampil di: tabel tiap indikator (kolom Rata-rata, Target, Status; sel akurasi di bawah target bergaris merah),
kartu Target Corporate, Ringkasan Eksekutif, dan Detail Departemen (kartu Capaian vs target).
Peta kepatuhan vs akurasi tetap memakai garis 90% yang tetap, tidak mengikuti target.

## OPC dan OM berjalan identik
Semua fitur (unggah, catatan, target, riwayat aktivitas, pengingat, kosongkan manual) memakai kunci dataset,
jadi OM sama persis dengan OPC dan datanya terpisah (`data_om.json`). Pilih **OM** di atas halaman lalu unggah
Excel OM. Target OM bisa berbeda dari OPC. Pengingat membaca kedua dataset.

Kalau Excel OM tidak terbaca, aplikasi menampilkan **"Isi file yang diunggah"**: daftar semua sheet di file,
sheet mana yang dikenali sebagai indikator apa, dan alasan sheet yang gagal (misalnya tidak ada sel berjudul
`Corporate`, atau tidak ada kolom `Month`/`ShortMonthWeek`). Nama sheet tidak harus memuat kata `input`;
yang penting memuat kata kepatuhan/akurasi dan monthly/weekly.

## Skor Corporate dihitung dari data departemen
Kolom **Corporate** di Excel hanya dipakai sebagai penanda letak kolom. Angkanya **tidak dipakai**. Semua ringkasan
(skor Corporate per periode, rata-rata keseluruhan, tren, ringkasan eksekutif) dihitung dashboard dari data departemen:
skor Corporate per periode = rata-rata departemen yang punya data pada periode itu, dengan bobot sama.
Untuk kepatuhan, ONTIME = 100 dan LATE = 0, jadi hasilnya persentase departemen yang tepat waktu.
Departemen yang kosong pada suatu periode tidak ikut dihitung (bukan dianggap terlambat).
Data lama yang sudah tersimpan ikut dihitung ulang otomatis saat dimuat, tanpa perlu unggah ulang.

## Corporate di Detail Departemen
Halaman **Detail Departemen** punya pilihan **Corporate** (paling kiri, terpilih saat halaman dibuka). Isinya skor Corporate
per periode (rata-rata departemen), kartu empat indikator, capaian vs target Corporate, dan grafik tren. Baris Corporate
di tabel tiap indikator juga bisa diklik untuk membuka halaman ini. Catatan untuk Corporate bisa ditulis di sheet
Catatan dengan mengisi kolom Departemen `Corporate`.
