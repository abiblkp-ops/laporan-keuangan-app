"""Logika inti Laporan Keuangan Harian (tanpa UI)."""
import base64
import io
import json
import os
import re
from datetime import date

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L
from PIL import Image, ImageOps

TUJUAN = ["PROB 1", "PROB 2", "LMJ", "MANGLI", "KAMPUS"]
OCR = "Dari foto (OCR)"
KOLOM = ["tgl", "akun", "produk", "qty", "harga", "laporan", "sumber",
         "raw_tgl", "raw_produk", "raw_qty", "raw_harga", "raw_laporan", "kunci"]

DEF_VARIAN = [
    {"kode": k, "nama": n, "harga": h, "laporan": "Kue"}
    for k, n, h in [
        ("ORI", "ORIGINAL", 36000), ("CP", "CHOCOPANDAN", 38000),
        ("CC", "CHOCOCOOKIES", 38000), ("BR", "BROWNIES", 40000),
        ("BF", "BLACKFOREST", 40000), ("TC", "TRIPLECHOCOLATE", 42000),
        ("BG", "GULUNG CHOCOCHEESE", 50000), ("MINI ORI", "ORI MINI", 19000),
        ("MINI CP", "CP MINI", 20000), ("MINI BF", "BF MINI", 22000),
        ("CHK", "CHIFFON C.KEJU", 36000), ("SPUNBUN", "SPUNBUN 2000", 2000),
    ]
]
DEF_AKUN = [
    {"nama": "PROB 1", "tujuan": "PROB 1"},
    {"nama": "PROB 2", "tujuan": "PROB 2"},
    {"nama": "LMJ", "tujuan": "LMJ"},
    {"nama": "MANGLI", "tujuan": "MANGLI"},
    {"nama": "KAMPUS", "tujuan": "KAMPUS"},
]

PROMPT = (
    "Ini foto nota tulisan tangan penjualan harian. Untuk setiap baris produk yang laku, "
    "ambil: produk (kode atau nama persis seperti tertulis), qty = angka di kolom laku, "
    "jumlah = nominal rupiah di kolom jumlah pada baris yang sama (0 jika kosong), "
    "dan tanggal YYYY-MM-DD jika terlihat (kosongkan jika tidak). "
    "Lewati baris yang tidak laku, baris total, dan catatan kas (TF, setor, sisa kemarin). "
    "Jangan menebak nilai yang tidak terbaca. "
    'Balas HANYA dengan JSON array tanpa teks lain, bentuknya: '
    '[{"tanggal":"YYYY-MM-DD atau kosong","produk":"...","qty":0,"jumlah":0}]'
)


# ---------- pengenalan produk ----------
def nz(s):
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())


def kenal(nama, varian):
    k = nz(nama)
    if not k:
        return None
    for v in varian:
        if nz(v.get("kode")) == k or nz(v.get("nama")) == k:
            return v
    return None


def route(nama, varian):
    v = kenal(nama, varian)
    if v and v.get("laporan") in ("Kue", "UMKM"):
        return v["laporan"]
    return "Kue" if re.search(r"lkp|totebag", str(nama), re.I) else "UMKM"


def to_int(x):
    if x is None:
        return 0
    if isinstance(x, (int, float)):
        return 0 if x != x else int(round(x))
    s = re.sub(r"[^\d-]", "", str(x))
    try:
        return int(s) if s not in ("", "-") else 0
    except ValueError:
        return 0


def parse_tanggal(s):
    s = str(s or "").strip()
    try:
        m = re.match(r"(\d{4})-(\d{2})-(\d{2})", s)
        if m:
            return date(int(m[1]), int(m[2]), int(m[3]))
        m = re.match(r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})", s)
        if m:
            return date(int(m[3]), int(m[2]), int(m[1]))
    except ValueError:
        pass
    return None


# ---------- foto dan hasil AI ----------
def kecilkan(raw, maks=1600):
    im = ImageOps.exif_transpose(Image.open(io.BytesIO(raw))).convert("RGB")
    im.thumbnail((maks, maks))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=85)
    return buf.getvalue(), "image/jpeg"


def foto_ke_input(raw):
    jpg, mime = kecilkan(raw)
    return [
        {"type": "text", "text": PROMPT},
        {"type": "image", "data": base64.b64encode(jpg).decode(), "mime_type": mime},
    ]


def extract_items(text):
    text = (text or "").strip()
    cands = [text]
    for pat in (r"\[[\s\S]*\]", r"\{[\s\S]*\}"):
        m = re.search(pat, text)
        if m:
            cands.append(m.group(0))
    for c in cands:
        try:
            d = json.loads(c)
        except Exception:
            continue
        if isinstance(d, dict):
            d = d.get("items") or d.get("data") or []
        if isinstance(d, list):
            return [x for x in d if isinstance(x, dict)]
    return []


def _strings(o, depth=0):
    if depth > 8:
        return
    if isinstance(o, str):
        yield o
    elif isinstance(o, dict):
        for v in o.values():
            yield from _strings(v, depth + 1)
    elif isinstance(o, (list, tuple)):
        for v in o:
            yield from _strings(v, depth + 1)
    elif hasattr(o, "model_dump"):
        yield from _strings(o.model_dump(), depth + 1)
    elif hasattr(o, "__dict__"):
        yield from _strings(vars(o), depth + 1)


def items_dari_interaction(it):
    """Ambil daftar item dari objek balasan Gemini, apa pun bentuk objeknya."""
    steps = getattr(it, "steps", None)
    sumber = list(reversed(steps)) if steps else [it]
    for st in sumber:
        for s in sorted(_strings(st), key=len, reverse=True):
            items = extract_items(s)
            if items:
                return items
    return []


def baris_dari_items(items, akun, jenis, tgl_bawaan, varian, kunci_dasar):
    rows = []
    for i, x in enumerate(items):
        nm = str(x.get("produk") or "").strip()
        qty = to_int(x.get("qty"))
        if not nm or qty <= 0:
            continue
        v = kenal(nm, varian)
        jm = to_int(x.get("jumlah"))
        hg = to_int(x.get("harga")) or (round(jm / qty) if jm else (v["harga"] if v else 0))
        tgl = parse_tanggal(x.get("tanggal")) or tgl_bawaan
        produk = v["nama"] if v else nm.upper()
        lap = jenis or (v["laporan"] if v else route(nm, varian))
        rows.append({
            "tgl": tgl, "akun": akun, "produk": produk, "qty": qty, "harga": hg,
            "laporan": lap, "sumber": OCR, "raw_tgl": tgl, "raw_produk": produk,
            "raw_qty": qty, "raw_harga": hg, "raw_laporan": lap,
            "kunci": f"{kunci_dasar}|{i}",
        })
    return rows


# ---------- tabel transaksi ----------
def kosong():
    return pd.DataFrame(columns=KOLOM)


def lengkapi(df, varian, akun_default, tgl_default):
    df = df.copy().reset_index(drop=True)
    for c in KOLOM:
        if c not in df:
            df[c] = None
    df["sumber"] = df["sumber"].where(df["sumber"].notna(), "Manual")
    df["akun"] = df["akun"].where(df["akun"].notna(), akun_default)
    df["tgl"] = df["tgl"].where(df["tgl"].notna(), tgl_default)
    df["produk"] = df["produk"].fillna("").astype(str).str.strip().str.upper()
    df["laporan"] = df["laporan"].where(df["laporan"].isin(["Kue", "UMKM"]), None)
    for c in ("qty", "harga"):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)

    def rapikan(r):
        # produk diubah di tabel -> laporan ikut berubah, kecuali laporan diubah manual
        if pd.isna(r["laporan"]) or (
            r["sumber"] == OCR and r["produk"] != r["raw_produk"] and r["laporan"] == r["raw_laporan"]
        ):
            return route(r["produk"], varian)
        return r["laporan"]

    df["laporan"] = df.apply(rapikan, axis=1) if len(df) else df["laporan"]

    def beda(r):
        for a, b in (("tgl", "raw_tgl"), ("produk", "raw_produk"), ("qty", "raw_qty"),
                     ("harga", "raw_harga"), ("laporan", "raw_laporan")):
            try:
                if r[a] != r[b] and not (pd.isna(r[a]) and pd.isna(r[b])):
                    return True
            except Exception:
                return True
        return False

    def status(r):
        if r["sumber"] != OCR:
            return r["sumber"]
        return "Diedit manual" if beda(r) else OCR

    def cek(r):
        v = kenal(r["produk"], varian)
        if v and v.get("harga") and r["harga"] and r["harga"] != v["harga"]:
            return f"Harga {r['harga']:,} beda dari tabel ({v['harga']:,})".replace(",", ".")
        return ""

    if len(df):
        df["status"] = df.apply(status, axis=1)
        df["cek"] = df.apply(cek, axis=1)
    else:
        df["status"] = pd.Series(dtype=str)
        df["cek"] = pd.Series(dtype=str)
    return df.sort_values("tgl", kind="stable").reset_index(drop=True) if len(df) else df


def kembalikan(df, idx):
    """Kembalikan baris OCR ke hasil bacaan awal."""
    df = df.copy()
    for a, b in (("tgl", "raw_tgl"), ("produk", "raw_produk"), ("qty", "raw_qty"),
                 ("harga", "raw_harga"), ("laporan", "raw_laporan")):
        df.loc[idx, a] = df.loc[idx, b]
    return df


# ---------- Excel ----------
def _normalisasi_tujuan(akun_nama, tujuan_map):
    nama_up = str(akun_nama or "").strip().upper()
    t = str(tujuan_map.get(akun_nama, "")).strip().upper()
    if t in TUJUAN:
        return t
    if nama_up in ("PROB 1", "PROB1"):
        return "PROB 1"
    if nama_up in ("PROB 2", "PROB2"):
        return "PROB 2"
    if nama_up in TUJUAN:
        return nama_up
    return t or "KAMPUS"


def build_xlsx(df, lap, varian, akun):
    d = df[df["laporan"] == lap].copy()
    tujuan_akun = {a["nama"]: a["tujuan"] for a in akun}

    # Rekap per (tanggal, produk) agar tanggal tidak digabung jadi satu
    rekap = {}
    for _, r in d.sort_values(["tgl", "produk"], kind="stable").iterrows():
        tgl_val = r["tgl"]
        prod_nama = r["produk"]
        key = (tgl_val, prod_nama)
        item = rekap.setdefault(key, {"tgl": tgl_val, "produk": prod_nama, "h": 0, "q": {}})
        t = _normalisasi_tujuan(r["akun"], tujuan_akun)
        item["q"][t] = item["q"].get(t, 0) + int(r["qty"])
        if int(r["harga"]):
            item["h"] = int(r["harga"])

    wb = Workbook()

    # ---------- Sheet 1: Laporan utama (dengan kolom TANGGAL & PROB 1 / PROB 2 terpisah) ----------
    ws = wb.active
    ws.title = f"Laporan {lap}"[:31]
    n_t = len(TUJUAN)
    head = (
        ["TANGGAL", "VARIAN", "HARGA"]
        + [x for t in TUJUAN for x in (f"{t} Qty", f"{t} Rp")]
        + ["TOTAL Qty", "TOTAL Rp"]
    )
    ws.append(head)

    urut_keys = sorted(rekap.keys(), key=lambda k: (str(k[0]), str(k[1])))
    start_row = 2
    for idx_offset, key in enumerate(urut_keys):
        row_num = start_row + idx_offset
        it = rekap[key]
        tgl_str = it["tgl"].strftime("%Y-%m-%d") if isinstance(it["tgl"], date) else str(it["tgl"])
        row = [tgl_str, it["produk"], it["h"]]

        qty_cols = []
        rp_cols = []
        for j, t in enumerate(TUJUAN):
            q_col_idx = 4 + 2 * j
            r_col_idx = 5 + 2 * j
            qty_cols.append(f"{L(q_col_idx)}{row_num}")
            rp_cols.append(f"{L(r_col_idx)}{row_num}")
            row += [it["q"].get(t, 0), f"={L(q_col_idx)}{row_num}*$C{row_num}"]

        row.append("=" + "+".join(qty_cols))
        row.append("=" + "+".join(rp_cols))
        ws.append(row)

    last_data_row = len(urut_keys) + 1
    last_col_idx = 3 + 2 * n_t + 2

    if urut_keys:
        total_row = ["TOTAL", "", None] + [
            f"=SUM({L(c)}{start_row}:{L(c)}{last_data_row})" for c in range(4, last_col_idx + 1)
        ]
        ws.append(total_row)
        total_row_idx = last_data_row + 1
        ws.cell(total_row_idx, 1).font = Font(name="Arial", size=10, bold=True)
    else:
        total_row_idx = last_data_row

    ws.append([])
    ws.append(["Catatan: HARGA diambil dari transaksi terbaru tiap produk. Ubah di sini bila perlu, kolom Rp ikut berubah."])

    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name="Arial", size=10, bold=c.font.bold)
    for c in ws[1]:
        c.font = Font(name="Arial", size=10, bold=True)

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 26
    for c in range(3, last_col_idx + 1):
        ws.column_dimensions[L(c)].width = 13
        for r in range(start_row, total_row_idx + 1):
            ws.cell(r, c).number_format = "#,##0"
    ws.freeze_panes = "D2"

    # ---------- Sheet 2: DRIVER ----------
    ws_drv = wb.create_sheet(title="DRIVER")
    drv_head = ["TANGGAL", "AKUN", "TUJUAN", "VARIAN", "QTY", "HARGA", "TOTAL Rp"]
    ws_drv.append(drv_head)

    for idx_d, (_, r) in enumerate(d.sort_values(["tgl", "akun", "produk"], kind="stable").iterrows(), start=2):
        tgl_str = r["tgl"].strftime("%Y-%m-%d") if isinstance(r["tgl"], date) else str(r["tgl"])
        tujuan_lbl = _normalisasi_tujuan(r["akun"], tujuan_akun)
        ws_drv.append([
            tgl_str,
            str(r["akun"]),
            tujuan_lbl,
            r["produk"],
            int(r["qty"]),
            int(r["harga"]),
            f"=E{idx_d}*F{idx_d}",
        ])

    last_drv = len(d) + 1
    if len(d):
        ws_drv.append(["TOTAL", "", "", "", f"=SUM(E2:E{last_drv})", None, f"=SUM(G2:G{last_drv})"])
        ws_drv.cell(last_drv + 1, 1).font = Font(name="Arial", size=10, bold=True)

    for row in ws_drv.iter_rows():
        for c in row:
            c.font = Font(name="Arial", size=10, bold=c.font.bold)
    for c in ws_drv[1]:
        c.font = Font(name="Arial", size=10, bold=True)

    ws_drv.column_dimensions["A"].width = 14
    ws_drv.column_dimensions["B"].width = 14
    ws_drv.column_dimensions["C"].width = 14
    ws_drv.column_dimensions["D"].width = 26
    for col_let in ("E", "F", "G"):
        ws_drv.column_dimensions[col_let].width = 14
        for r in range(2, (last_drv + 2) if len(d) else 2):
            ws_drv[f"{col_let}{r}"].number_format = "#,##0"
    ws_drv.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------- penyimpanan ----------
def ke_dict(df, akun, varian, hashes):
    recs = []
    for r in df.to_dict("records"):
        recs.append({k: (v.isoformat() if isinstance(v, date) else (None if (isinstance(v, float) and v != v) else v))
                     for k, v in r.items() if k in KOLOM})
    return {"df": recs, "akun": akun, "varian": varian, "hashes": sorted(hashes)}


def dari_dict(d):
    df = pd.DataFrame(d.get("df") or [], columns=KOLOM)
    for c in ("tgl", "raw_tgl"):
        df[c] = pd.to_datetime(df[c], errors="coerce").dt.date

    akun_raw = d.get("akun") or DEF_AKUN
    akun_migrated = []
    for a in akun_raw:
        nm = str(a.get("nama") or "").strip()
        tj = str(a.get("tujuan") or "").strip()
        if nm.upper() == "PROB 1" and tj.upper() == "PROB":
            tj = "PROB 1"
        elif nm.upper() == "PROB 2" and tj.upper() == "PROB":
            tj = "PROB 2"
        akun_migrated.append({"nama": nm, "tujuan": tj or "KAMPUS"})

    return {
        "df": df,
        "akun": akun_migrated,
        "varian": d.get("varian") or DEF_VARIAN,
        "hashes": set(d.get("hashes") or []),
    }


def muat(path):
    try:
        with open(path, encoding="utf-8") as f:
            return dari_dict(json.load(f))
    except Exception:
        return dari_dict({})


def simpan(path, df, akun, varian, hashes):
    try:
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(ke_dict(df, akun, varian, hashes), f, ensure_ascii=False)
        os.replace(tmp, path)
    except OSError:
        pass  # penyimpanan lokal bisa tidak tersedia; cadangan manual tetap ada
