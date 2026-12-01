"""Dashboard KPI (Streamlit), mendukung beberapa dataset (OPC, OM) yang masing-masing punya file Excel sendiri.

Unggah Excel -> dibaca otomatis -> disimpan -> dashboard tampil untuk semua orang.

Penyimpanan data:
  * Selalu disimpan di data/data_<dataset>.json (di Streamlit Cloud ini HILANG saat app di-reboot/redeploy).
  * Kalau Secrets GITHUB_TOKEN + GITHUB_REPO diisi, data juga disimpan ke branch "data"
    di repo GitHub Anda (file data_<dataset>.json), sehingga permanen dan tidak memicu redeploy.
"""
import base64
import hmac
import io
import json
from datetime import datetime, timezone
from pathlib import Path

import requests
import streamlit as st
import streamlit.components.v1 as components

from excel_parser import META, TABS, parse_workbook

BASE = Path(__file__).resolve().parent
DATASETS = {"opc": "OPC", "om": "OM"}  # kunci -> label di layar. Tambah dataset baru cukup di sini.
EMPTY = {"version": 1, "source": None, "updated": None, "sets": {}, "notes": {"exec": {}, "dept": {}}}

st.set_page_config(page_title="Dashboard KPI", layout="wide", initial_sidebar_state="collapsed")
st.markdown(
    "<style>.block-container{padding-top:4rem;padding-bottom:0;max-width:1280px}</style>",
    unsafe_allow_html=True,
)


# ---------- secrets ----------
def secret(name, default=None):
    try:
        return st.secrets[name]
    except Exception:
        return default


def gh_cfg():
    tok, repo = secret("GITHUB_TOKEN"), secret("GITHUB_REPO")
    return (tok, repo, secret("GITHUB_DATA_BRANCH", "data")) if tok and repo else None


# ---------- penyimpanan GitHub (opsional) ----------
def _h(tok, raw=False):
    return {
        "Authorization": f"Bearer {tok}",
        "Accept": "application/vnd.github.raw+json" if raw else "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }


def names_for(key):
    """Nama file data. Dataset pertama juga membaca data.json lama (sebelum ada pemisahan dataset)."""
    return [f"data_{key}.json"] + (["data.json"] if key == next(iter(DATASETS)) else [])


def gh_read(tok, repo, br, key):
    for name in names_for(key):
        r = requests.get(
            f"https://api.github.com/repos/{repo}/contents/{name}",
            params={"ref": br}, headers=_h(tok, raw=True), timeout=15,
        )
        if r.status_code == 200:
            return json.loads(r.text)
    return None


def gh_write(tok, repo, br, key, obj):
    base = f"https://api.github.com/repos/{repo}"
    h = _h(tok)
    if requests.get(f"{base}/git/ref/heads/{br}", headers=h, timeout=15).status_code != 200:
        default = requests.get(base, headers=h, timeout=15).json()["default_branch"]
        sha = requests.get(f"{base}/git/ref/heads/{default}", headers=h, timeout=15).json()["object"]["sha"]
        requests.post(f"{base}/git/refs", headers=h, json={"ref": f"refs/heads/{br}", "sha": sha},
                      timeout=15).raise_for_status()
    url = f"{base}/contents/data_{key}.json"
    cur = requests.get(url, params={"ref": br}, headers=h, timeout=15)
    body = {
        "message": f"Update data KPI {key.upper()} dari unggahan Excel",
        "content": base64.b64encode(json.dumps(obj, ensure_ascii=False).encode("utf-8")).decode(),
        "branch": br,
    }
    if cur.status_code == 200:
        body["sha"] = cur.json()["sha"]
    requests.put(url, headers=h, json=body, timeout=30).raise_for_status()


# ---------- load / save ----------
def with_meta(o):
    """Lengkapi data lama yang belum punya judul/satuan indikator."""
    o = dict(o)
    o["sets"] = {k: {**META.get(k, {}), **v} for k, v in o.get("sets", {}).items()}
    o.setdefault("notes", {"exec": {}, "dept": {}})
    return o


@st.cache_data(ttl=30, show_spinner=False)
def load_data(key):
    cfg = gh_cfg()
    if cfg:
        try:
            o = gh_read(*cfg, key)
            if o:
                return with_meta(o)
        except Exception:
            pass
    for name in names_for(key):
        try:
            return with_meta(json.loads((BASE / "data" / name).read_text(encoding="utf-8")))
        except Exception:
            continue
    return with_meta(EMPTY)


def save_data(key, sets, notes, source):
    """Return (pesan_status, ada_peringatan)."""
    cur = dict(load_data(key))
    cur["sets"] = {**cur.get("sets", {}), **sets}  # sheet yang gagal dibaca tetap memakai data lama
    cur["notes"] = notes  # catatan selalu mengikuti file terbaru
    cur["source"] = source
    cur["updated"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
    local = BASE / "data" / f"data_{key}.json"
    local.parent.mkdir(parents=True, exist_ok=True)
    local.write_text(json.dumps(cur, ensure_ascii=False), encoding="utf-8")
    msg, warn = "Disimpan di server (sementara, hilang saat app di-reboot).", True
    cfg = gh_cfg()
    if cfg:
        try:
            gh_write(*cfg, key, cur)
            msg, warn = f"Disimpan permanen ke GitHub (branch {cfg[2]}).", False
        except Exception as e:
            msg = f"Gagal menyimpan ke GitHub ({e}). Data hanya tersimpan sementara di server."
    st.cache_data.clear()
    return msg, warn


# ---------- pilih dataset ----------
key = st.radio("Dataset", list(DATASETS), format_func=DATASETS.get, horizontal=True, label_visibility="collapsed")
label = DATASETS[key]

# ---------- unggah ----------
with st.expander(f"⬆️ Unggah data Excel {label}"):
    pw_cfg = secret("UPLOAD_PASSWORD")
    if not pw_cfg:
        st.warning("Unggah dinonaktifkan. Isi `UPLOAD_PASSWORD` di Settings → Secrets agar hanya admin yang bisa mengunggah.")
    else:
        pw = st.text_input("Password unggah", type="password")
        up = st.file_uploader("File Excel (.xlsx / .xlsm) dengan sheet Input Kepatuhan dan Akurasi (opsional: sheet Catatan)", type=["xlsx", "xlsm"], key=f"up_{key}")
        if up and st.button("Proses dan simpan", type="primary"):
            if not hmac.compare_digest(pw.encode(), str(pw_cfg).encode()):
                st.error("Password salah.")
            else:
                try:
                    sets, missing, notes = parse_workbook(io.BytesIO(up.getvalue()), up.name)
                except Exception as e:
                    st.error(f"File Excel tidak bisa dibaca: {e}")
                else:
                    if not sets:
                        st.error("Sheet input tidak ditemukan atau kosong. Pastikan ada sheet Input Kepatuhan dan Akurasi (Monthly dan Weekly).")
                    else:
                        msg, warn = save_data(key, sets, notes, up.name)
                        periods = ", ".join(f"{TABS[k]} ({v['labels'][-1]})" for k, v in sets.items())
                        st.success(f"Data {label} diperbarui. Periode terakhir: {periods}.")
                        n_notes = sum(len(v) for v in notes["dept"].values()) + sum(
                            len(v["pos"]) + len(v["neg"]) for v in notes["exec"].values())
                        st.info(f"Catatan dibaca dari sheet Catatan: {n_notes} baris." if n_notes
                                else "Tidak ada sheet Catatan di file ini, jadi dashboard hanya menampilkan ringkasan otomatis dari angka.")
                        (st.warning if warn else st.info)(msg)
                        if missing:
                            st.warning("Tidak terbaca (tetap data lama): " + ", ".join(TABS[k] for k in missing))
                        for k, v in sets.items():  # sel kosong pada periode terakhir
                            kosong = [d for d, row in zip(v["depts"], v["rows"])
                                      if row[-1] is None and any(x is not None for x in row)]
                            if kosong:
                                st.warning(f"{TABS[k]} ({v['labels'][-1]}): sel kosong atau tidak terbaca untuk "
                                           + ", ".join(kosong) + ". Cek sel tersebut di Excel.")

# ---------- dashboard ----------
data = load_data(key)
html = (BASE / "dashboard.html").read_text(encoding="utf-8")
config = {
    "title": secret(f"TITLE_{key.upper()}", f"Dashboard KPI {label}"),
    "subtitle": secret(f"SUBTITLE_{key.upper()}", "Kepatuhan pengiriman dan akurasi laporan per departemen."),
}
payload = json.dumps({**data, "config": config}, ensure_ascii=False).replace("</", "<\\/")
components.html(html.replace("/*__DATA__*/null", payload), height=1350, scrolling=True)
