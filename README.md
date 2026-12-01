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
