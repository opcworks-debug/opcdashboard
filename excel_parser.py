"""Membaca file Excel KPI (sheet "Input Kepatuhan/Akurasi, Monthly/Weekly"), dipakai semua dataset (OPC, OM, ...)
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


def corp_from_rows(rows, n):
    """Skor Corporate per periode = rata-rata departemen yang punya data pada periode itu (bobot sama)."""
    out = []
    for i in range(n):
        vals = [r[i] for r in rows if i < len(r) and r[i] is not None]
        out.append(round(sum(vals) / len(vals), 2) if vals else 0.0)
    return out


def ymin_for(corp):
    return max(0, min(90, math.floor((min(corp) - 5) / 10) * 10))


def make_note(labels, src):
    return (f"Data {labels[0]} sampai {labels[-1]} dari file {src}. "
            "Skor Corporate dihitung dari rata-rata departemen. Sel kosong (-) berarti belum ada data.")


def recompute_corp(s, src="-"):
    """Hitung ulang ringkasan dari data departemen. Dipakai juga untuk data lama yang tersimpan memakai
    kolom Corporate dari file Excel."""
    s = dict(s)
    if s.get("rows") and s.get("labels"):
        s["corp"] = corp_from_rows(s["rows"], len(s["labels"]))
        s["ymin"] = ymin_for(s["corp"])
        s["note"] = make_note(s["labels"], src)
    s["ytd"] = None
    return s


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

    per = []
    for i in range(hr + 1, len(rows)):
        r = rows[i] or []
        lab = period_label(at(r, lc), li >= 0) if at(r, lc) is not None else ""
        if not lab:
            continue
        vals = [cell_val(at(r, c[0])) for c in cols]
        if not any(v is not None for v in vals):
            continue
        per.append({
            "l": lab,
            "vals": vals,
            "a": cell_val(at(r, ac)) if ac >= 0 else None,
        })

    keep = [k for k in range(len(cols)) if any(p["vals"][k] is not None for p in per)]
    if not per or not keep:
        return None

    labels = [p["l"] for p in per]
    rows_out = [[p["vals"][k] for p in per] for k in keep]
    corp = corp_from_rows(rows_out, len(labels))  # dihitung dari departemen, bukan dari kolom Corporate di file
    out = {
        **META[key],
        "labels": labels,
        "depts": [cols[k][1] for k in keep],
        "rows": rows_out,
        "corp": corp,
        "ytd": None,
        "ymin": ymin_for(corp),
        "aud": None,
        "audName": None,
    }
    if any(p["a"] is not None for p in per):
        out["aud"] = [p["a"] for p in per]
        out["audName"] = "Akurasi by Audit (Finance)"

    out["note"] = make_note(labels, src)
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


def parse_targets(wb):
    """Sheet opsional bernama 'Target': baris = departemen, kolom = indikator, isi = target (%).

    Baris khusus: 'Corporate' (target skor Corporate) dan 'Semua departemen' / 'Default'
    (target untuk departemen yang tidak punya baris sendiri).
    Return None bila sheet tidak ada (target lama tidak diubah), atau dict walau kosong.
    """
    name = next((n for n in wb.sheetnames if "target" in n.lower()), None)
    if not name:
        return None
    out = {"corp": {}, "default": {}, "dept": {}}
    rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
    hi = next((i for i, r in enumerate(rows) if any(_ind_key(c) for c in r)), None)
    if hi is None:
        return out
    H = rows[hi]
    cols = {j: _ind_key(c) for j, c in enumerate(H) if _ind_key(c)}
    dc = next((j for j, c in enumerate(H) if norm(c).lower() in ("departemen", "dept", "unit")), None)
    if dc is None:
        dc = next((j for j, c in enumerate(H) if norm(c) and j not in cols), 0)
    for r in rows[hi + 1:]:
        label = safe(at(r, dc))
        if not label:
            continue
        low = label.lower()
        vals = {}
        for j, k in cols.items():
            v = cell_val(at(r, j))
            if v is not None and 0 <= v <= 100:
                vals[k] = v
        if not vals:
            continue
        if low == "corporate":
            out["corp"].update(vals)
        elif low in ("semua", "semua departemen", "default", "all"):
            out["default"].update(vals)
        else:
            out["dept"].setdefault(dname(label), {}).update(vals)
    return out


def find_sheet(names, words):
    """Sheet berisi kata-kata itu. Utamakan yang namanya mengandung 'input'; cadangan: tanpa kata 'input'."""
    low = [(n, n.lower()) for n in names]
    hit = next((n for n, l in low if "input" in l and all(w in l for w in words)), None)
    return hit or next((n for n, l in low if all(w in l for w in words)
                        and not any(x in l for x in ("target", "catatan"))), None)


def _why(rows):
    hr = next((i for i, r in enumerate(rows) if r and any(is_corp(c) for c in r)), -1)
    if hr < 0:
        return "tidak ada sel berjudul 'Corporate'"
    H = rows[hr]
    ci = next(j for j, c in enumerate(H) if is_corp(c))
    if not any(re.search(r"shortmonthweek", norm(c), re.I) or re.fullmatch(r"month", norm(c), re.I) for c in H):
        return "tidak ada kolom berjudul 'Month' atau 'ShortMonthWeek' di baris yang sama dengan 'Corporate'"
    if not any(norm(c) for c in H[ci + 1:]):
        return "tidak ada kolom departemen di kanan kolom 'Corporate'"
    return "tidak ada baris data yang berisi angka atau ONTIME/LATE"


def diagnose(path):
    """Daftar (nama sheet, keterangan) untuk membantu mencari tahu mengapa file tidak terbaca."""
    out = []
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        for n in wb.sheetnames:
            key = next((k for k, w in FIND.items() if find_sheet([n], w)), None)
            if not key:
                low = n.lower()
                out.append((n, "sheet pendukung (Target/Catatan)" if ("target" in low or "catatan" in low)
                            else "dilewati: nama sheet tidak memuat kata kepatuhan/akurasi dan monthly/weekly"))
                continue
            rows = [list(r) for r in wb[n].iter_rows(values_only=True)]
            ok = parse_sheet(rows, key, "")
            out.append((n, f"dikenali sebagai {TABS[key]}, " + ("terbaca" if ok else "GAGAL dibaca: " + _why(rows))))
    finally:
        wb.close()
    return out


def parse_workbook(path, src_name):
    """Return (sets, missing_keys, notes, targets). targets=None bila file tidak punya sheet Target."""
    wb = load_workbook(path, read_only=True, data_only=True)
    sets, missing = {}, []
    try:
        for key, words in FIND.items():
            name = find_sheet(wb.sheetnames, words)
            result = None
            if name:
                rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
                result = parse_sheet(rows, key, src_name)
            if result:
                sets[key] = result
            else:
                missing.append(key)
        notes = parse_notes(wb)
        targets = parse_targets(wb)
    finally:
        wb.close()
    return sets, missing, notes, targets
