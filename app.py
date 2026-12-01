"""Dashboard KPI OPC 2026 (Streamlit).

Unggah Excel -> dibaca otomatis -> disimpan -> dashboard tampil untuk semua orang.

Penyimpanan data:
  * Selalu disimpan di data/data.json (di Streamlit Cloud ini HILANG saat app di-reboot/redeploy).
  * Kalau Secrets GITHUB_TOKEN + GITHUB_REPO diisi, data juga disimpan ke branch "data"
    di repo GitHub Anda, sehingga permanen dan tidak memicu redeploy.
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

from excel_parser import TABS, parse_workbook

BASE = Path(__file__).resolve().parent
LOCAL = BASE / "data" / "data.json"
EMPTY = {"version": 1, "source": None, "updated": None, "sets": {}}

st.set_page_config(page_title="Dashboard KPI OPC 2026", layout="wide", initial_sidebar_state="collapsed")
st.markdown(
    "<style>.block-container{padding-top:1rem;padding-bottom:0;max-width:1280px}"
    "header[data-testid='stHeader']{height:2.2rem}</style>",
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


def gh_read(tok, repo, br):
    r = requests.get(
        f"https://api.github.com/repos/{repo}/contents/data.json",
        params={"ref": br}, headers=_h(tok, raw=True), timeout=15,
    )
    return json.loads(r.text) if r.status_code == 200 else None


def gh_write(tok, repo, br, obj):
    base = f"https://api.github.com/repos/{repo}"
    h = _h(tok)
    if requests.get(f"{base}/git/ref/heads/{br}", headers=h, timeout=15).status_code != 200:
        default = requests.get(base, headers=h, timeout=15).json()["default_branch"]
        sha = requests.get(f"{base}/git/ref/heads/{default}", headers=h, timeout=15).json()["object"]["sha"]
        requests.post(f"{base}/git/refs", headers=h, json={"ref": f"refs/heads/{br}", "sha": sha},
                      timeout=15).raise_for_status()
    url = f"{base}/contents/data.json"
    cur = requests.get(url, params={"ref": br}, headers=h, timeout=15)
    body = {
        "message": "Update data KPI dari unggahan Excel",
        "content": base64.b64encode(json.dumps(obj, ensure_ascii=False).encode("utf-8")).decode(),
        "branch": br,
    }
    if cur.status_code == 200:
        body["sha"] = cur.json()["sha"]
    requests.put(url, headers=h, json=body, timeout=30).raise_for_status()


# ---------- load / save ----------
@st.cache_data(ttl=30, show_spinner=False)
def load_data():
    cfg = gh_cfg()
    if cfg:
        try:
            o = gh_read(*cfg)
            if o:
                return o
        except Exception:
            pass
    try:
        return json.loads(LOCAL.read_text(encoding="utf-8"))
    except Exception:
        return EMPTY


def save_data(sets, source):
    """Return (pesan_status, ada_peringatan)."""
    cur = dict(load_data())
    cur["sets"] = {**cur.get("sets", {}), **sets}  # sheet yang gagal dibaca tetap memakai data lama
    cur["source"] = source
    cur["updated"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
    LOCAL.parent.mkdir(parents=True, exist_ok=True)
    LOCAL.write_text(json.dumps(cur, ensure_ascii=False), encoding="utf-8")
    msg, warn = "Disimpan di server (sementara, hilang saat app di-reboot).", True
    cfg = gh_cfg()
    if cfg:
        try:
            gh_write(*cfg, cur)
            msg, warn = f"Disimpan permanen ke GitHub (branch {cfg[2]}).", False
        except Exception as e:
            msg = f"Gagal menyimpan ke GitHub ({e}). Data hanya tersimpan sementara di server."
    st.cache_data.clear()
    return msg, warn


# ---------- unggah ----------
with st.expander("⬆️ Unggah data Excel terbaru"):
    pw_cfg = secret("UPLOAD_PASSWORD")
    if not pw_cfg:
        st.warning("Unggah dinonaktifkan. Isi `UPLOAD_PASSWORD` di Settings → Secrets agar hanya admin yang bisa mengunggah.")
    else:
        pw = st.text_input("Password unggah", type="password")
        up = st.file_uploader("File Excel (.xlsx / .xlsm) dengan sheet Input Kepatuhan dan Akurasi", type=["xlsx", "xlsm"])
        if up and st.button("Proses dan simpan", type="primary"):
            if not hmac.compare_digest(pw.encode(), str(pw_cfg).encode()):
                st.error("Password salah.")
            else:
                try:
                    sets, missing = parse_workbook(io.BytesIO(up.getvalue()), up.name)
                except Exception as e:
                    st.error(f"File Excel tidak bisa dibaca: {e}")
                else:
                    if not sets:
                        st.error("Sheet input tidak ditemukan atau kosong. Pastikan ada sheet Input Kepatuhan dan Akurasi (Monthly dan Weekly).")
                    else:
                        msg, warn = save_data(sets, up.name)
                        periods = ", ".join(f"{TABS[k]} ({v['labels'][-1]})" for k, v in sets.items())
                        st.success(f"Data diperbarui. Periode terakhir: {periods}.")
                        (st.warning if warn else st.info)(msg)
                        if missing:
                            st.warning("Tidak terbaca (tetap data lama): " + ", ".join(TABS[k] for k in missing))

# ---------- dashboard ----------
data = load_data()
html = (BASE / "dashboard.html").read_text(encoding="utf-8")
payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
components.html(html.replace("/*__DATA__*/null", payload), height=1350, scrolling=True)
