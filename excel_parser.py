"""Membaca file Excel KPI OPC (sheet "Input Kepatuhan/Akurasi, Monthly/Weekly")
dan mengubahnya menjadi struktur data yang dipakai dashboard.

Logikanya sama dengan parser JavaScript versi lama, hanya dipindah ke Python.
"""
import datetime as dt
import math
import re

from openpyxl import load_workbook

MON = {
    "jan": "Jan", "feb": "Feb", "mar": "Mar", "apr": "Apr", "may": "Mei", "mei": "Mei",
    "jun": "Jun", "jul": "Jul", "aug": "Ags", "agu": "Ags", "sep": "Sep", "oct": "Okt",
    "okt": "Okt", "nov": "Nov", "dec": "Des", "des": "Des",
}
MON_NUM = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Ags", "Sep", "Okt", "Nov", "Des"]

# kunci dataset -> kata yang harus ada di nama sheet
FIND = {
    "km": ["kepatuhan", "monthly"],
    "am": ["akurasi", "monthly"],
    "kw": ["kepatuhan", "weekly"],
    "aw": ["akurasi", "weekly"],
}
TABS = {
    "km": "Kepatuhan Monthly",
    "am": "Akurasi Monthly",
    "kw": "Kepatuhan Weekly",
    "aw": "Akurasi Weekly",
}
BINARY = {"km", "kw"}  # indikator tepat waktu / terlambat

# Definisi 4 jenis indikator (judul, satuan periode). Bukan data: angkanya semua dari Excel.
META = {
    "km": {"tab": "Kepatuhan Monthly", "bin": True, "unit": "bulan",
           "title": "Tren kepatuhan bulanan",
           "hp": "Status pengiriman laporan per bulan. ✓ tepat waktu, ✕ terlambat."},
    "am": {"tab": "Akurasi Monthly", "bin": False, "unit": "bulan",
           "title": "Tren akurasi bulanan", "hp": "Akurasi by Data per bulan (%)."},
    "kw": {"tab": "Kepatuhan Weekly", "bin": True, "unit": "minggu",
           "title": "Tren kepatuhan mingguan",
           "hp": "Status pengiriman laporan per minggu. ✓ tepat waktu, ✕ terlambat, – belum ada data."},
    "aw": {"tab": "Akurasi Weekly", "bin": False, "unit": "minggu",
           "title": "Tren akurasi mingguan", "hp": "Akurasi by Data per minggu (%)."},
}


def norm(v):
    return "" if v is None else str(v).strip()


def safe(v):
    """Buang karakter yang bisa merusak HTML dari teks hasil unggahan."""
    return re.sub(r'[<>"`]', "", norm(v)).strip()


def dname(v):
    s = safe(v)
    return "Proses Engineering" if re.match(r"^proses[_ ]?eng", s, re.I) else s


def is_corp(v):
    return bool(re.match(r"^co+rporate$", norm(v), re.I))


def cell_val(v):
    """Ubah isi sel menjadi persen (0-100) atau None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, str):
        t = re.sub(r"\s+", "", v.strip().upper())
        if not t:
            return None
        if t in ("ONTIME", "TEPATWAKTU"):
            return 100.0
        if t in ("LATE", "TERLAMBAT"):
            return 0.0
        m = re.match(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)", t.replace(",", "."))
        if not m:
            return None
        v = float(m.group(0))
        if t.endswith("%"):  # "87,5%" sudah dalam persen, jangan dianggap pecahan
            return round(v * 10) / 10
    if not isinstance(v, (int, float)) or math.isnan(v):
        return None
    return round((v * 100 if v <= 1.0001 else v) * 10) / 10


def at(row, j):
    return row[j] if 0 <= j < len(row) else None


def period_label(v, weekly):
    if isinstance(v, (dt.datetime, dt.date)):
        return MON_NUM[v.month - 1]
    lab = safe(v)
    if weekly:
        return re.sub(
            r"^([A-Za-z]+)-",
            lambda m: MON.get(m.group(1)[:3].lower(), m.group(1)) + "-",
            lab,
        )
    return MON.get(lab[:3].lower(), lab)


def parse_sheet(rows, key, src):
    hr = next((i for i, r in enumerate(rows) if r and any(is_corp(c) for c in r)), -1)
    if hr < 0:
        return None
    H = rows[hr]
    ci = next(j for j, c in enumerate(H) if is_corp(c))
    li = next((j for j, c in enumerate(H) if re.search(r"shortmonthweek", norm(c), re.I)), -1)
    mi = next((j for j, c in enumerate(H) if re.fullmatch(r"month", norm(c), re.I)), -1)
    lc = li if li >= 0 else mi
    if lc < 0:
        return None

    cols, seen, audit_start = [], set(), -1
    for j in range(ci + 1, len(H)):
        n = dname(H[j])
        if not n:
            continue
        if n in seen:
            audit_start = j
            break
        seen.add(n)
        cols.append((j, n))

    ac = -1
    if audit_start >= 0:
        for j in range(audit_start, len(H)):
            if dname(H[j]) == "Finance":
                ac = j
                break

    per, ytd = [], None
    for i in range(hr + 1, len(rows)):
        r = rows[i] or []
        lab = period_label(at(r, lc), li >= 0) if at(r, lc) is not None else ""
        if not lab:
            v = at(r, ci)
            if i == hr + 1 and isinstance(v, (int, float)) and not isinstance(v, bool):
                ytd = round(v * 1000) / 10
            continue
        vals = [cell_val(at(r, c[0])) for c in cols]
        if not any(v is not None for v in vals):
            continue
        nn = [v for v in vals if v is not None]
        per.append({
            "l": lab,
            "vals": vals,
            "calc": sum(nn) / len(nn),
            "file": cell_val(at(r, ci)),
            "a": cell_val(at(r, ac)) if ac >= 0 else None,
        })

    keep = [k for k in range(len(cols)) if any(p["vals"][k] is not None for p in per)]
    if not per or not keep:
        return None

    corp = [p["file"] if p["file"] is not None else p["calc"] for p in per]
    mn = min(corp)
    out = {
        **META[key],
        "labels": [p["l"] for p in per],
        "depts": [cols[k][1] for k in keep],
        "rows": [[p["vals"][k] for p in per] for k in keep],
        "corp": [round(c, 2) for c in corp],
        "ytd": ytd,
        "ymin": max(0, min(90, math.floor((mn - 5) / 10) * 10)),
        "aud": None,
        "audName": None,
    }
    if any(p["a"] is not None for p in per):
        out["aud"] = [p["a"] for p in per]
        out["audName"] = "Akurasi by Audit (Finance)"

    note = f"Data {out['labels'][0]} sampai {out['labels'][-1]} dari file {src}. Sel kosong (-) berarti belum ada data."
    if key in BINARY:
        bad = []
        for p in per:
            if p["file"] is not None and abs(p["file"] - p["calc"]) > 1:
                bad.append(
                    f"{p['l']}: skor Corporate di file {p['file']:.1f}%, hitungan dari status departemen "
                    f"{p['calc']:.1f}%. Cek penulisan status di sheet (misalnya \"ONTIME\" tanpa spasi)."
                )
        if bad:
            note += " " + " ".join(bad[:3])
    out["note"] = note
    return out


def _ind_key(v):
    t = norm(v).lower()
    if t in FIND:
        return t
    return next((k for k, words in FIND.items() if all(w in t for w in words)), None)


def parse_notes(wb):
    """Sheet opsional bernama 'Catatan' dengan kolom: Indikator | Departemen | Jenis | Isi.

    - Departemen terisi            -> catatan untuk departemen itu (halaman Detail Departemen)
    - Indikator + Jenis Positif/Negatif, Departemen kosong -> Ringkasan Eksekutif
    """
    out = {"exec": {}, "dept": {}}
    name = next((n for n in wb.sheetnames if "catatan" in n.lower()), None)
    if not name:
        return out
    rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
    hi = next((i for i, r in enumerate(rows) if any(norm(c) for c in r)), None)
    if hi is None:
        return out
    H = [norm(c).lower() for c in rows[hi]]

    def col(*names):
        return next((j for j, h in enumerate(H) if h in names), -1)

    ci, cd, cj, ct = col("indikator"), col("departemen", "dept"), col("jenis", "tipe"), col("isi", "catatan", "keterangan")
    if ct < 0:
        return out
    for r in rows[hi + 1:]:
        text = safe(at(r, ct))
        if not text:
            continue
        dept = dname(at(r, cd)) if cd >= 0 else ""
        kind = norm(at(r, cj)).lower() if cj >= 0 else ""
        key = _ind_key(at(r, ci)) if ci >= 0 else None
        if dept:
            out["dept"].setdefault(dept, []).append(text)
        elif key and kind.startswith(("pos", "neg")):
            side = "pos" if kind.startswith("pos") else "neg"
            out["exec"].setdefault(key, {"pos": [], "neg": []})[side].append(text)
    return out


def parse_workbook(path, src_name):
    """Return (sets, missing_keys, notes)."""
    wb = load_workbook(path, read_only=True, data_only=True)
    sets, missing = {}, []
    try:
        for key, words in FIND.items():
            name = next(
                (n for n in wb.sheetnames if "input" in n.lower() and all(w in n.lower() for w in words)),
                None,
            )
            result = None
            if name:
                rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
                result = parse_sheet(rows, key, src_name)
            if result:
                sets[key] = result
            else:
                missing.append(key)
        notes = parse_notes(wb)
    finally:
        wb.close()
    return sets, missing, notes
