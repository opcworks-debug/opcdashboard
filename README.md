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
