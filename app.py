"""Dashboard KPI (Streamlit), mendukung beberapa dataset (OPC, OM) yang masing-masing punya file Excel sendiri.

Unggah Excel -> dibaca otomatis -> disimpan -> dashboard tampil untuk semua orang.

Penyimpanan data:
  * Selalu disimpan di data/data_<dataset>.json (di Streamlit Cloud ini HILANG saat app di-reboot/redeploy).
  * Kalau Secrets GITHUB_TOKEN + GITHUB_REPO diisi, data juga disimpan ke branch "data"
    di repo GitHub Anda (file data_<dataset>.json), sehingga permanen dan tidak memicu redeploy.

Akses admin (unggah / kosongkan data):
  * Beberapa admin: tabel [admins] di Secrets (nama = "password"). Setiap aksi dicatat di riwayat (audit.json).
  * Atau satu password bersama: UPLOAD_PASSWORD (nama pengguna tidak diminta, tercatat sebagai "admin").
"""
import base64
import hmac
import io
import json
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components


BASE = Path(__file__).resolve().parent
DATASETS = {"opc": "OPC", "om": "OM"}  # kunci -> label di layar. Tambah dataset baru cukup di sini.
NO_TARGETS = {"corp": {}, "default": {}, "dept": {}}
EMPTY = {"version": 1, "source": None, "updated": None, "sets": {}, "notes": {"exec": {}, "dept": {}}, "targets": NO_TARGETS}
IND_ORDER = ["km", "kw", "am", "aw"]
WIB = timezone(timedelta(hours=7))
AUDIT_MAX = 300

st.set_page_config(page_title="Dashboard KPI", layout="wide", initial_sidebar_state="collapsed")
st.markdown(
    "<style>.block-container{padding-top:4rem;padding-bottom:0;max-width:1280px}</style>",
    unsafe_allow_html=True,
)


# ---------- pastikan excel_parser.py versi terbaru (file di GitHub harus diganti bersamaan) ----------
try:
    import excel_parser
    from excel_parser import META, TABS, diagnose, parse_workbook, recompute_corp
    if not hasattr(excel_parser, "recompute_corp"):
        raise ImportError("excel_parser.py versi lama")
except ImportError:
    st.error("File `excel_parser.py` di GitHub masih versi lama dan tidak cocok dengan `app.py`. "
             "Ganti `excel_parser.py` (dan `dashboard.html`) dengan versi dari zip terbaru, lalu reboot app.")
    st.stop()


# ---------- secrets ----------
def secret(name, default=None):
    try:
        return st.secrets[name]
    except Exception:
        return default


def gh_cfg():
    tok, repo = secret("GITHUB_TOKEN"), secret("GITHUB_REPO")
    return (tok, repo, secret("GITHUB_DATA_BRANCH", "data")) if tok and repo else None


def get_admins():
    """Return (dict nama->password, legacy). legacy=True bila hanya satu password bersama."""
    try:
        users = {str(k).strip().lower(): str(v) for k, v in st.secrets["admins"].items()}
        if users:
            return users, False
    except Exception:
        pass
    pw = secret("UPLOAD_PASSWORD")
    return ({"admin": str(pw)}, True) if pw else ({}, True)


def check_login(users, user, pw):
    expected = users.get(user)
    same = hmac.compare_digest(pw.encode(), (expected if expected is not None else "\0" * 8).encode())
    return expected is not None and same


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


def gh_get(tok, repo, br, name):
    r = requests.get(
        f"https://api.github.com/repos/{repo}/contents/{name}",
        params={"ref": br}, headers=_h(tok, raw=True), timeout=15,
    )
    return json.loads(r.text) if r.status_code == 200 else None


def gh_put(tok, repo, br, name, obj, message):
    base = f"https://api.github.com/repos/{repo}"
    h = _h(tok)
    if requests.get(f"{base}/git/ref/heads/{br}", headers=h, timeout=15).status_code != 200:
        default = requests.get(base, headers=h, timeout=15).json()["default_branch"]
        sha = requests.get(f"{base}/git/ref/heads/{default}", headers=h, timeout=15).json()["object"]["sha"]
        requests.post(f"{base}/git/refs", headers=h, json={"ref": f"refs/heads/{br}", "sha": sha},
                      timeout=15).raise_for_status()
    url = f"{base}/contents/{name}"
    cur = requests.get(url, params={"ref": br}, headers=h, timeout=15)
    body = {
        "message": message,
        "content": base64.b64encode(json.dumps(obj, ensure_ascii=False).encode("utf-8")).decode(),
        "branch": br,
    }
    if cur.status_code == 200:
        body["sha"] = cur.json()["sha"]
    requests.put(url, headers=h, json=body, timeout=30).raise_for_status()


def gh_delete(tok, repo, br, key):
    h = _h(tok)
    base = f"https://api.github.com/repos/{repo}"
    for name in names_for(key):
        url = f"{base}/contents/{name}"
        cur = requests.get(url, params={"ref": br}, headers=h, timeout=15)
        if cur.status_code == 200:
            requests.delete(url, headers=h, timeout=30, json={
                "message": f"Kosongkan data {key.upper()}", "sha": cur.json()["sha"], "branch": br,
            }).raise_for_status()


# ---------- load / save data ----------
def with_meta(o):
    """Lengkapi data lama (judul/satuan indikator) dan hitung ulang skor Corporate dari data departemen."""
    o = dict(o)
    src = o.get("source") or "-"
    o["sets"] = {k: recompute_corp({**META.get(k, {}), **v}, src) for k, v in o.get("sets", {}).items()}
    o.setdefault("notes", {"exec": {}, "dept": {}})
    o.setdefault("targets", NO_TARGETS)
    return o


@st.cache_data(ttl=30, show_spinner=False)
def load_data(key):
    cfg = gh_cfg()
    if cfg:
        try:
            for name in names_for(key):
                o = gh_get(*cfg, name)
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


def persist(key, cur, message):
    """Simpan data satu dataset (lokal + GitHub bila aktif). Return (pesan_status, ada_peringatan)."""
    local = BASE / "data" / f"data_{key}.json"
    local.parent.mkdir(parents=True, exist_ok=True)
    local.write_text(json.dumps(cur, ensure_ascii=False), encoding="utf-8")
    msg, warn = "Disimpan di server (sementara, hilang saat app di-reboot).", True
    cfg = gh_cfg()
    if cfg:
        try:
            gh_put(*cfg, f"data_{key}.json", cur, message)
            msg, warn = f"Disimpan permanen ke GitHub (branch {cfg[2]}).", False
        except Exception as e:
            msg = f"Gagal menyimpan ke GitHub ({e}). Data hanya tersimpan sementara di server."
    st.cache_data.clear()
    return msg, warn


def save_data(key, sets, notes, targets, source):
    """Return (pesan_status, ada_peringatan)."""
    cur = dict(load_data(key))
    cur["sets"] = {**cur.get("sets", {}), **sets}  # sheet yang gagal dibaca tetap memakai data lama
    cur["notes"] = notes  # catatan selalu mengikuti file terbaru
    if targets is not None:  # tanpa sheet Target di file baru, target yang sudah ada dipertahankan
        cur["targets"] = targets
    cur["source"] = source
    cur["updated"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
    return persist(key, cur, f"Update data KPI {key.upper()} dari unggahan Excel")


def save_targets(key, targets):
    cur = dict(load_data(key))
    cur["targets"] = targets  # tidak mengubah "updated": itu penanda waktu data Excel
    return persist(key, cur, f"Ubah target KPI {key.upper()}")


# ---------- target: tabel yang bisa diedit di aplikasi ----------
def _blank(v):
    return v is None or v != v


def targets_df(data, ks, depts):
    """Tabel target. Sel departemen menampilkan nilai yang berlaku (milik sendiri, atau ikut 'Semua departemen')."""
    t = data["targets"]
    saved = bool(t["corp"] or t["default"] or t["dept"])
    first = None if saved else 100.0  # belum ada target tersimpan: usulan awal 100%, baru berlaku setelah disimpan
    corp = [t["corp"].get(k, first) for k in ks]
    dflt = [t["default"].get(k, first) for k in ks]
    rows = [corp, dflt]
    for d in depts:
        own = t["dept"].get(d, {})
        rows.append([own.get(k, dflt[n]) for n, k in enumerate(ks)])
    return pd.DataFrame(rows, index=["Corporate", "Semua departemen"] + depts,
                        columns=[META[k]["tab"] for k in ks], dtype=float)


def _strip(old, ks):
    out = {"corp": dict(old["corp"]), "default": dict(old["default"]), "dept": {d: dict(v) for d, v in old["dept"].items()}}
    for k in ks:
        out["corp"].pop(k, None)
        out["default"].pop(k, None)
        for v in out["dept"].values():
            v.pop(k, None)
    return out


def _check(v, name, tab):
    v = float(v)
    if not 0 <= v <= 100:
        raise ValueError(f"Target {name} / {tab} harus antara 0 dan 100 (isi: {v:g}).")
    return v


def targets_from_df(df, orig, ks, old):
    """Gabungkan editan ke target lama. 'orig' = tabel yang tadi ditampilkan.
    Sel departemen yang tidak diubah tetap seperti semula (milik sendiri atau ikut 'Semua departemen').
    Sel departemen yang dikosongkan kembali ikut 'Semua departemen'. Indikator yang tidak tampil tidak disentuh."""
    out = _strip(old, ks)
    for name, target in (("Corporate", out["corp"]), ("Semua departemen", out["default"])):
        for k, tab in zip(ks, df.columns):
            v = df.at[name, tab]
            if not _blank(v):
                target[k] = _check(v, name, tab)
    for name in df.index[2:]:
        for k, tab in zip(ks, df.columns):
            v, o = df.at[name, tab], orig.at[name, tab]
            if _blank(v):
                continue  # kosong = ikut Semua departemen
            changed = _blank(o) or float(v) != float(o)
            if changed:
                out["dept"].setdefault(name, {})[k] = _check(v, name, tab)
            elif k in old["dept"].get(name, {}):
                out["dept"].setdefault(name, {})[k] = old["dept"][name][k]  # nilai sendiri yang tidak diubah
    out["dept"] = {d: v for d, v in out["dept"].items() if v}
    return out


def clear_data(key):
    """Hapus semua data satu dataset. Return (pesan, ada_peringatan)."""
    for name in names_for(key):
        (BASE / "data" / name).unlink(missing_ok=True)
    msg, warn = "Data di server sudah dikosongkan.", False
    cfg = gh_cfg()
    if cfg:
        try:
            gh_delete(*cfg, key)
            msg = f"Data dikosongkan, termasuk di GitHub (branch {cfg[2]})."
        except Exception as e:
            msg, warn = f"Data di server sudah kosong, tetapi gagal menghapus di GitHub ({e}).", True
    st.cache_data.clear()
    return msg, warn


# ---------- riwayat aktivitas admin (tidak ikut ke halaman publik) ----------
def _read_audit():
    cfg = gh_cfg()
    if cfg:
        try:
            o = gh_get(*cfg, "audit.json")
            if isinstance(o, list):
                return o
        except Exception:
            pass
    try:
        o = json.loads((BASE / "data" / "audit.json").read_text(encoding="utf-8"))
        return o if isinstance(o, list) else []
    except Exception:
        return []


@st.cache_data(ttl=30, show_spinner=False)
def load_audit():
    return _read_audit()


def add_audit(user, action, key="", detail=""):
    """Catat aktivitas. Return None bila sukses, atau pesan error bila penyimpanan GitHub gagal."""
    log = _read_audit()
    log.append({"time": datetime.now(timezone.utc).isoformat(timespec="seconds"),
                "user": user, "action": action, "dataset": key, "detail": detail})
    log = log[-AUDIT_MAX:]
    try:
        p = BASE / "data" / "audit.json"
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(log, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass
    err = None
    cfg = gh_cfg()
    if cfg:
        try:
            gh_put(*cfg, "audit.json", log, f"Riwayat: {user} {action} {key}".strip())
        except Exception as e:
            err = str(e)
    st.cache_data.clear()
    return err


def show_diagnosis(up):
    """Tampilkan sheet apa saja yang ada di file dan mengapa terbaca atau tidak."""
    try:
        items = diagnose(io.BytesIO(up.getvalue()))
    except Exception:
        return
    st.markdown("**Isi file yang diunggah:**\n" + "\n".join(f"- `{n}`: {why}" for n, why in items))


# ---------- pilih dataset ----------
key = st.radio("Dataset", list(DATASETS), format_func=DATASETS.get, horizontal=True, label_visibility="collapsed")
label = DATASETS[key]

# ---------- area admin ----------
with st.expander(f"⬆️ Unggah data Excel {label}"):
    users, legacy = get_admins()
    if not users:
        st.warning("Area admin dinonaktifkan. Isi `UPLOAD_PASSWORD` (satu password) atau tabel `[admins]` "
                   "(beberapa admin) di Settings → Secrets.")
    else:
        user = "admin" if legacy else st.text_input("Nama pengguna").strip().lower()
        pw = st.text_input("Password", type="password")
        authed = False
        if pw and user:
            authed = check_login(users, user, pw)
            if not authed:
                time.sleep(1)  # memperlambat tebak-tebakan password
                st.error("Nama pengguna atau password salah.")
        elif not legacy:
            st.caption("Masukkan nama pengguna dan password admin.")

        if authed:
            st.caption(f"Masuk sebagai **{user}**.")
            up = st.file_uploader(
                "File Excel (.xlsx / .xlsm) dengan sheet Input Kepatuhan dan Akurasi (opsional: sheet Catatan)",
                type=["xlsx", "xlsm"], key=f"up_{key}")
            if up and st.button("Proses dan simpan", type="primary"):
                try:
                    sets, missing, notes, targets = parse_workbook(io.BytesIO(up.getvalue()), up.name)
                except Exception as e:
                    st.error(f"File Excel tidak bisa dibaca: {e}")
                else:
                    if not sets:
                        st.error("Tidak ada sheet yang bisa dibaca. Pastikan file punya sheet Kepatuhan dan Akurasi (Monthly atau Weekly).")
                        show_diagnosis(up)
                    else:
                        msg, warn = save_data(key, sets, notes, targets, up.name)
                        add_audit(user, "unggah", key, up.name)
                        periods = ", ".join(f"{TABS[k]} ({v['labels'][-1]})" for k, v in sets.items())
                        st.success(f"Data {label} diperbarui. Periode terakhir: {periods}.")
                        n_notes = sum(len(v) for v in notes["dept"].values()) + sum(
                            len(v["pos"]) + len(v["neg"]) for v in notes["exec"].values())
                        st.info(f"Catatan dibaca dari sheet Catatan: {n_notes} baris." if n_notes
                                else "Tidak ada sheet Catatan di file ini, jadi dashboard hanya menampilkan ringkasan otomatis dari angka.")
                        if targets is None:
                            st.info("Tidak ada sheet Target di file ini. Target yang sudah tersimpan tidak diubah.")
                        else:
                            n_t = sum(len(v) for v in targets["dept"].values()) + len(targets["corp"]) + len(targets["default"])
                            st.info(f"Target dibaca dari sheet Target: {n_t} nilai.")
                            known = {d for s_ in load_data(key)["sets"].values() for d in s_["depts"]}
                            unknown = sorted(d for d in targets["dept"] if d not in known)
                            if unknown:
                                st.warning("Departemen di sheet Target tidak ada di data (cek penulisan nama): " + ", ".join(unknown))
                        (st.warning if warn else st.info)(msg)
                        if missing:
                            st.warning("Tidak terbaca (tetap data lama): " + ", ".join(TABS[k] for k in missing))
                            show_diagnosis(up)
                        for k, v in sets.items():  # sel kosong pada periode terakhir
                            kosong = [d for d, row in zip(v["depts"], v["rows"])
                                      if row[-1] is None and any(x is not None for x in row)]
                            if kosong:
                                st.warning(f"{TABS[k]} ({v['labels'][-1]}): sel kosong atau tidak terbaca untuk "
                                           + ", ".join(kosong) + ". Cek sel tersebut di Excel.")

            if not gh_cfg():
                st.warning("Penyimpanan permanen belum aktif: data hilang saat app di-reboot. "
                           "Isi `GITHUB_TOKEN` dan `GITHUB_REPO` di Secrets (lihat README).")

            st.divider()
            st.markdown("**Target per departemen dan indikator (%)**")
            flash = st.session_state.pop("tg_flash", None)
            if flash:
                (st.warning if flash[0] == "warning" else st.success)(flash[1])
            cur_data = load_data(key)
            ks = [k for k in IND_ORDER if k in cur_data["sets"]]
            if not ks:
                st.caption("Unggah data Excel dulu, lalu target bisa diatur di sini.")
            else:
                depts = list(dict.fromkeys(d for k in ks for d in cur_data["sets"][k]["depts"]))
                saved = bool(cur_data["targets"]["corp"] or cur_data["targets"]["default"] or cur_data["targets"]["dept"])
                st.caption("Isi 0 sampai 100. Sel departemen menampilkan target yang berlaku: kalau tidak diubah, "
                           "ikut baris **Semua departemen**. Mengosongkan sel departemen mengembalikannya ikut baris itu. "
                           "Excel tidak perlu diubah." + ("" if saved else
                           " Belum ada target tersimpan: angka 100 di bawah hanya usulan, klik **Simpan target** untuk menerapkan."))
                ver_key = f"tgv_{key}"
                ver = st.session_state.setdefault(ver_key, 0)
                orig = targets_df(cur_data, ks, depts)
                edited = st.data_editor(
                    orig, key=f"tg_{key}_{ver}",
                    column_config={META[k]["tab"]: st.column_config.NumberColumn(
                        META[k]["tab"], min_value=0, max_value=100, step=1, format="%.1f") for k in ks})
                c1, c2 = st.columns(2)
                new_t, how = None, ""
                if c1.button("Simpan target", key=f"tg_save_{key}", type="primary"):
                    try:
                        new_t, how = targets_from_df(edited, orig, ks, cur_data["targets"]), "tabel target"
                    except ValueError as e:
                        st.error(str(e))
                if c2.button("Terapkan target 100% ke semua", key=f"tg_all_{key}"):
                    new_t, how = _strip(cur_data["targets"], ks), "100% untuk semua"
                    new_t["corp"].update({k: 100.0 for k in ks})
                    new_t["default"].update({k: 100.0 for k in ks})
                if new_t is not None:
                    msg, warn = save_targets(key, new_t)
                    add_audit(user, "ubah target", key, how)
                    text = ("Target 100% diterapkan ke semua departemen dan indikator. " if how.startswith("100")
                            else "Target disimpan. ") + msg
                    st.session_state["tg_flash"] = ("warning" if warn else "success", text)
                    st.session_state[ver_key] = ver + 1  # editor baru agar tabel langsung menampilkan data tersimpan
                    st.rerun()

            rows = [
                {"Waktu (WIB)": datetime.fromisoformat(e["time"]).astimezone(WIB).strftime("%d/%m/%Y %H:%M"),
                 "Pengguna": e.get("user", ""), "Aksi": e.get("action", ""),
                 "Dataset": DATASETS.get(e.get("dataset"), e.get("dataset", "")), "Keterangan": e.get("detail", "")}
                for e in reversed(load_audit()[-15:])
            ]
            st.markdown("**Riwayat aktivitas terakhir**")
            if rows:
                st.dataframe(rows, hide_index=True)
            else:
                st.caption("Belum ada aktivitas.")

# ---------- dashboard ----------
data = load_data(key)
html = (BASE / "dashboard.html").read_text(encoding="utf-8")
config = {
    "title": secret(f"TITLE_{key.upper()}", f"Dashboard KPI {label}"),
    "subtitle": secret(f"SUBTITLE_{key.upper()}", "Kepatuhan pengiriman dan akurasi laporan per departemen."),
}
payload = json.dumps({**data, "config": config}, ensure_ascii=False).replace("</", "<\\/")
components.html(html.replace("/*__DATA__*/null", payload), height=1350, scrolling=True)
