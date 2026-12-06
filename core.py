"""Logika inti Laporan Keuangan Harian (tanpa UI)."""
import base64
import io
import json
import os
import re
from datetime import date

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from PIL import Image, ImageOps

TUJUAN = ["PROB", "LMJ", "MANGLI", "KAMPUS"]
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
    {"nama": "PROB 1", "tuju"""Logika inti Laporan Keuangan Harian (tanpa UI)."""
import base64
import io
import json
import os
import re
from datetime import date

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from PIL import Image, ImageOps

TUJUAN = ["PROB", "LMJ", "MANGLI", "KAMPUS"]
OCR = "Dari foto (OCR)"
KOLOM = ["tgl", "akun", "produk", "qty", "harga", "laporan", "sumber",
         "raw_tgl", "raw_produk", "raw_qty", "raw_harga", "raw_laporan", "kunci"]

DEF_VARIAN = [
    {"kode": k, "nama": n, "harga": h, "laporan": "Kue"}
    for k, n, h in [
        ("ORI", "ORIGINAL", 36000), ("CP", "CHOCOPANDAN", 38000),
        ("CC", "CHOCOCOOKIES", 38000), ("BR", "BROWNIES", 40000),
        ("BF", "BLACKFOREST", 40000), ("TR", "TIRAMISU", 38000),
        ("TC", "TRIPLECHOCOLATE", 42000), ("BG", "GULUNG CHOCOCHEESE", 50000),
        ("MINI ORI", "ORI MINI", 19000), ("MINI CP", "CP MINI", 20000),
        ("MINI BF", "BF MINI", 22000), ("CHK", "CHIFFON KEJU", 36000),
        ("CHP", "CHIFFON PANDAN", 36000), ("SPUNBUN", "SPUNBUN 2000", 2000),
    ]
]
DEF_AKUN = [
    {"nama": "PROB 1", "tujuan": "PROB"}, {"nama": "PROB 2", "tujuan": "PROB"},
    {"nama": "LMJ", "tujuan": "LMJ"}, {"nama": "MANGLI", "tujuan": "MANGLI"},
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


ALIAS_VARIAN = {
    "CHIFFONCKEJU": "CHIFFON KEJU",
    "CHIFFONKEJU": "CHIFFON KEJU",
    "CHIFFONPANDAN": "CHIFFON PANDAN",
    "TIRAMISU": "TIRAMISU",
}


def kenal(nama, varian):
    k = nz(nama)
    if not k:
        return None
    for v in varian:
        if nz(v.get("kode")) == k or nz(v.get("nama")) == k:
            return v
    target_nama = ALIAS_VARIAN.get(k)
    if target_nama:
        for v in varian:
            if nz(v.get("nama")) == nz(target_nama):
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


# ---------- Excel (Sheet1 per tanggal ke kanan + DRIVER jadi 1 tanpa tanggal) ----------
NAMA_BULAN_ID = [
    "", "JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI",
    "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER",
]


def _fmt_tgl_id(tgl_obj):
    if isinstance(tgl_obj, date):
        return f"{tgl_obj.day} {NAMA_BULAN_ID[tgl_obj.month]} {tgl_obj.year}"
    return str(tgl_obj or "")


def _tujuan_utama(akun_nama, tujuan_map):
    nama_up = str(akun_nama or "").strip().upper()
    if nama_up.startswith("PROB"):
        return "PROB"
    if nama_up in TUJUAN:
        return nama_up
    # Cocokkan nama akun secara case-insensitive / tertrim pada tujuan_map
    tujuan_up = {str(k or "").strip().upper(): str(v or "").strip().upper()
                 for k, v in (tujuan_map or {}).items()}
    t = tujuan_up.get(nama_up, "")
    if t in TUJUAN:
        return t
    for k_up, v_up in tujuan_up.items():
        if k_up and k_up in nama_up and v_up in TUJUAN:
            return v_up
    return "KAMPUS"


def build_xlsx(df, lap, varian, akun):
    d = df[df["laporan"] == lap].copy()
    tujuan_akun = {a["nama"]: a["tujuan"] for a in akun}

    urutan_default = [v["nama"] for v in varian]
    harga_default = {v["nama"]: int(v["harga"]) for v in varian if v.get("harga")}

    tanggal_unik = sorted(
        {r["tgl"] for _, r in d.iterrows() if pd.notna(r["tgl"])},
        key=lambda x: str(x),
    )
    if not tanggal_unik:
        tanggal_unik = [date.today()]

    varian_terpakai = set()
    harga_terbaru = dict(harga_default)
    data_per_tgl = {t: {} for t in tanggal_unik}
    data_driver_gabung = {}

    for _, r in d.sort_values(["tgl"], kind="stable").iterrows():
        tgl_v = r["tgl"]
        prod_nm = str(r["produk"] or "").strip().upper()
        if not prod_nm:
            continue
        varian_terpakai.add(prod_nm)
        tuj = _tujuan_utama(r["akun"], tujuan_akun)
        qty_val = int(r["qty"])

        if tgl_v in data_per_tgl:
            slot = data_per_tgl[tgl_v].setdefault(prod_nm, {"h": 0, "q": {}})
            slot["q"][tuj] = slot["q"].get(tuj, 0) + qty_val
            if int(r["harga"]):
                slot["h"] = int(r["harga"])

        if int(r["harga"]):
            harga_terbaru[prod_nm] = int(r["harga"])

        drv_slot = data_driver_gabung.setdefault(prod_nm, {})
        drv_slot[tuj] = drv_slot.get(tuj, 0) + qty_val

    varian_list = [nm for nm in urutan_default if nm in varian_terpakai]
    for nm in sorted(varian_terpakai):
        if nm not in varian_list:
            varian_list.append(nm)
    if not varian_list:
        varian_list = [v["nama"] for v in varian if v.get("laporan") == lap] or urutan_default[:10]

    fill_hdr_navy = PatternFill("solid", fgColor="D9E1F2")
    fill_hdr_sub = PatternFill("solid", fgColor="EDEDED")
    fill_date_bar = PatternFill("solid", fgColor="E9EDF4")
    fill_peach = PatternFill("solid", fgColor="F8CBAD")
    fill_total_row = PatternFill("solid", fgColor="FCE4D6")
    fill_prob = PatternFill("solid", fgColor="BFBFBF")
    fill_lmj = PatternFill("solid", fgColor="B4C6E7")
    fill_mangli = PatternFill("solid", fgColor="C6E0B4")
    fill_kampus = PatternFill("solid", fgColor="FFE699")
    fill_tujuan = {
        "PROB": fill_prob,
        "LMJ": fill_lmj,
        "MANGLI": fill_mangli,
        "KAMPUS": fill_kampus,
    }

    thin = Side(style="thin", color="000000")
    med = Side(style="medium", color="000000")
    double_b = Side(style="double", color="000000")

    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total_s1 = Border(left=thin, right=thin, top=thin, bottom=double_b)
    border_total_drv = Border(left=med, right=med, top=med, bottom=med)

    font_reg = Font(name="Calibri", size=11, bold=False)
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_hdr = Font(name="Calibri", size=10, bold=True)
    font_drv_tot = Font(name="Calibri", size=14, bold=True)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    num_fmt_int = "#,##0"
    num_fmt_dash = '#,##0;(#,##0);"-"'

    wb = Workbook()

    # =========================================================================
    # SHEET 1: Sheet1 (Blok per tanggal berurutan ke kanan setelah TOTAL Rp)
    # =========================================================================
    ws1 = wb.active
    ws1.title = "Sheet1"

    font_hdr_white = Font(name="Calibri", size=10, bold=True, color="000000")

    ws1.merge_cells("A4:A5")
    ws1["A4"] = "VARIAN"
    ws1["A4"].font = font_hdr_white
    ws1["A4"].alignment = align_center
    ws1["A4"].fill = fill_hdr_navy

    ws1.merge_cells("B4:B5")
    ws1["B4"] = "HARGA"
    ws1["B4"].font = font_hdr_white
    ws1["B4"].alignment = align_center
    ws1["B4"].fill = fill_hdr_navy

    ws1.cell(6, 1).fill = fill_peach
    ws1.cell(6, 2).fill = fill_peach

    for r_i in (4, 5, 6):
        for c_i in (1, 2):
            ws1.cell(r_i, c_i).border = border_thin
            if r_i in (4, 5):
                ws1.cell(r_i, c_i).fill = fill_hdr_navy

    row_start_data = 7
    for idx_v, v_nama in enumerate(varian_list):
        r_now = row_start_data + idx_v
        c_var = ws1.cell(r_now, 1, v_nama)
        c_var.font = font_reg
        c_var.alignment = align_left
        c_var.border = border_thin

        c_hg = ws1.cell(r_now, 2, harga_terbaru.get(v_nama, 0))
        c_hg.font = font_reg
        c_hg.alignment = align_right
        c_hg.number_format = num_fmt_int
        c_hg.border = border_thin

    row_total_s1 = row_start_data + len(varian_list)
    ws1.cell(row_total_s1, 1).border = border_total_s1
    ws1.cell(row_total_s1, 2).border = border_total_s1

    col_cursor = 3
    for tgl_obj in tanggal_unik:
        c_blk_start = col_cursor
        c_blk_end = col_cursor + 9
        tgl_label = _fmt_tgl_id(tgl_obj)

        ws1.merge_cells(start_row=3, start_column=c_blk_start, end_row=3, end_column=c_blk_end)
        c_tgl = ws1.cell(3, c_blk_start, tgl_label)
        c_tgl.font = Font(name="Calibri", size=11, bold=True, color="000000")
        c_tgl.alignment = align_center
        for cc in range(c_blk_start, c_blk_end + 1):
            ws1.cell(3, cc).border = border_thin
            ws1.cell(3, cc).fill = fill_date_bar

        ws1.merge_cells(start_row=4, start_column=c_blk_start, end_row=5, end_column=c_blk_start)
        ws1.cell(4, c_blk_start, "TOTAL").font = font_hdr_white
        ws1.cell(4, c_blk_start).alignment = align_center

        ws1.merge_cells(start_row=4, start_column=c_blk_start + 1, end_row=5, end_column=c_blk_start + 1)
        ws1.cell(4, c_blk_start + 1, "TOTAL Rp").font = font_hdr_white
        ws1.cell(4, c_blk_start + 1).alignment = align_center

        for j, tuj in enumerate(TUJUAN):
            c_q = c_blk_start + 2 + 2 * j
            c_r = c_q + 1
            ws1.merge_cells(start_row=4, start_column=c_q, end_row=4, end_column=c_r)
            ws1.cell(4, c_q, tuj).font = font_hdr
            ws1.cell(4, c_q).alignment = align_center

            ws1.cell(5, c_q, "TOTAL").font = font_hdr
            ws1.cell(5, c_q).alignment = align_center
            ws1.cell(5, c_r, "Rp").font = font_hdr
            ws1.cell(5, c_r).alignment = align_center

        for cc in range(c_blk_start, c_blk_end + 1):
            ws1.cell(4, cc).border = border_thin
            ws1.cell(5, cc).border = border_thin
            if cc in (c_blk_start, c_blk_start + 1):
                ws1.cell(4, cc).fill = fill_hdr_navy
                ws1.cell(5, cc).fill = fill_hdr_navy
            else:
                tuj_idx = (cc - (c_blk_start + 2)) // 2
                tuj_key = TUJUAN[tuj_idx]
                ws1.cell(4, cc).fill = fill_tujuan[tuj_key]
                ws1.cell(5, cc).fill = fill_tujuan[tuj_key]
            c6 = ws1.cell(6, cc)
            c6.fill = fill_peach
            c6.border = border_thin

        col_tot_qty = L(c_blk_start)
        col_tot_rp = L(c_blk_start + 1)

        for idx_v, v_nama in enumerate(varian_list):
            r_now = row_start_data + idx_v
            slot = data_per_tgl[tgl_obj].get(v_nama, {"h": 0, "q": {}})

            qty_refs = []
            rp_refs = []
            for j, tuj in enumerate(TUJUAN):
                c_q = c_blk_start + 2 + 2 * j
                c_r = c_q + 1
                col_q_let = L(c_q)
                col_r_let = L(c_r)
                qty_refs.append(f"{col_q_let}{r_now}")
                rp_refs.append(f"{col_r_let}{r_now}")

                val_q = slot["q"].get(tuj, 0)
                cell_q = ws1.cell(r_now, c_q, val_q)
                cell_q.font = font_reg
                cell_q.alignment = align_right
                cell_q.number_format = num_fmt_int
                cell_q.fill = fill_tujuan[tuj]
                cell_q.border = border_thin

                cell_r = ws1.cell(r_now, c_r, f"={col_q_let}{r_now}*$B{r_now}")
                cell_r.font = font_reg
                cell_r.alignment = align_right
                cell_r.number_format = num_fmt_dash
                cell_r.fill = fill_tujuan[tuj]
                cell_r.border = border_thin

            c_tq = ws1.cell(r_now, c_blk_start, "=" + "+".join(qty_refs))
            c_tq.font = font_reg
            c_tq.alignment = align_right
            c_tq.number_format = num_fmt_dash
            c_tq.border = border_thin

            c_tr = ws1.cell(r_now, c_blk_start + 1, "=" + "+".join(rp_refs))
            c_tr.font = font_reg
            c_tr.alignment = align_right
            c_tr.number_format = num_fmt_dash
            c_tr.border = border_thin

        row_end_data = row_total_s1 - 1
        c_sum_tq = ws1.cell(row_total_s1, c_blk_start, f"=SUM({col_tot_qty}{row_start_data}:{col_tot_qty}{row_end_data})")
        c_sum_tq.font = font_bold
        c_sum_tq.alignment = align_right
        c_sum_tq.number_format = num_fmt_int
        c_sum_tq.border = border_total_s1

        c_sum_tr = ws1.cell(row_total_s1, c_blk_start + 1, f"=SUM({col_tot_rp}{row_start_data}:{col_tot_rp}{row_end_data})")
        c_sum_tr.font = font_bold
        c_sum_tr.alignment = align_right
        c_sum_tr.number_format = num_fmt_dash
        c_sum_tr.border = border_total_s1

        for j, tuj in enumerate(TUJUAN):
            c_q = c_blk_start + 2 + 2 * j
            c_r = c_q + 1
            col_q_let = L(c_q)
            col_r_let = L(c_r)

            cq_tot = ws1.cell(row_total_s1, c_q, f"=SUM({col_q_let}{row_start_data}:{col_q_let}{row_end_data})")
            cq_tot.font = font_bold
            cq_tot.alignment = align_right
            cq_tot.number_format = num_fmt_int
            cq_tot.fill = fill_tujuan[tuj]
            cq_tot.border = border_total_s1

            cr_tot = ws1.cell(row_total_s1, c_r, f"=SUM({col_r_let}{row_start_data}:{col_r_let}{row_end_data})")
            cr_tot.font = font_bold
            cr_tot.alignment = align_right
            cr_tot.number_format = num_fmt_dash
            cr_tot.fill = fill_tujuan[tuj]
            cr_tot.border = border_total_s1

        r_ringkas = row_total_s1 + 3
        if c_blk_start == 3:
            for off, lbl in enumerate(["HARGA JUAL", "HARGA BELI", "BRUTO", "ONGKIR", "LABA"]):
                c_lbl = ws1.cell(r_ringkas + off, 1, lbl)
                c_lbl.font = font_reg
                c_lbl.alignment = align_left

        c_hj = ws1.cell(r_ringkas, c_blk_start + 1, f"={col_tot_rp}{row_total_s1}")
        c_hb = ws1.cell(r_ringkas + 1, c_blk_start + 1, 0)
        c_br = ws1.cell(r_ringkas + 2, c_blk_start + 1, f"={col_tot_rp}{r_ringkas}-{col_tot_rp}{r_ringkas + 1}")
        c_ok = ws1.cell(r_ringkas + 3, c_blk_start + 1, 0)
        c_lb = ws1.cell(r_ringkas + 4, c_blk_start + 1, f"={col_tot_rp}{r_ringkas + 2}-{col_tot_rp}{r_ringkas + 3}")
        for cell_r_item in (c_hj, c_hb, c_br, c_ok, c_lb):
            cell_r_item.font = font_reg
            cell_r_item.alignment = align_right
            cell_r_item.number_format = num_fmt_dash

        col_cursor += 10

    ws1.column_dimensions["A"].width = 24
    ws1.column_dimensions["B"].width = 11
    for c_i in range(3, col_cursor):
        ws1.column_dimensions[L(c_i)].width = 12
    ws1.freeze_panes = "C7"

    # =========================================================================
    # SHEET 2: DRIVER (1 tabel gabungan tanpa tanggal)
    # =========================================================================
    ws2 = wb.create_sheet(title="DRIVER")

    ws2.merge_cells("A1:A2")
    ws2["A1"] = "VARIAN"
    ws2["A1"].font = font_hdr_white
    ws2["A1"].alignment = align_center
    ws2["A1"].fill = fill_hdr_navy
    ws2["A1"].border = border_thin
    ws2["A2"].fill = fill_hdr_navy
    ws2["A2"].border = border_thin

    ws2.merge_cells("B1:B2")
    ws2["B1"] = "TOTAL"
    ws2["B1"].font = font_hdr_white
    ws2["B1"].alignment = align_center
    ws2["B1"].fill = fill_hdr_navy
    ws2["B1"].border = border_thin
    ws2["B2"].fill = fill_hdr_navy
    ws2["B2"].border = border_thin

    for j, tuj in enumerate(TUJUAN):
        cc = 3 + j
        ws2.cell(1, cc, tuj).font = font_hdr
        ws2.cell(1, cc).alignment = align_center
        ws2.cell(1, cc).fill = fill_tujuan[tuj]
        ws2.cell(1, cc).border = border_thin

        ws2.cell(2, cc, "TOTAL").font = font_hdr
        ws2.cell(2, cc).alignment = align_center
        ws2.cell(2, cc).fill = fill_tujuan[tuj]
        ws2.cell(2, cc).border = border_thin

    for cc in range(1, 3 + len(TUJUAN)):
        c3 = ws2.cell(3, cc)
        c3.fill = fill_peach
        c3.border = border_thin

    drv_start = 4
    for idx_v, v_nama in enumerate(varian_list):
        r_now = drv_start + idx_v
        q_map = data_driver_gabung.get(v_nama, {})

        c_v = ws2.cell(r_now, 1, v_nama)
        c_v.font = font_reg
        c_v.alignment = align_left
        c_v.border = border_thin

        c_tot = ws2.cell(r_now, 2, f"=SUM(C{r_now}:F{r_now})")
        c_tot.font = font_bold
        c_tot.alignment = align_right
        c_tot.number_format = num_fmt_int
        c_tot.border = border_thin

        for j, tuj in enumerate(TUJUAN):
            cc = 3 + j
            val_q = q_map.get(tuj, 0)
            cq = ws2.cell(r_now, cc, val_q)
            cq.font = font_bold
            cq.alignment = align_right
            cq.number_format = num_fmt_int
            cq.fill = fill_tujuan[tuj]
            cq.border = border_thin

    drv_total_row = drv_start + len(varian_list)
    drv_end = drv_total_row - 1

    ws2.cell(drv_total_row, 1).border = border_total_drv
    c_sum_all = ws2.cell(drv_total_row, 2, f"=SUM(B{drv_start}:B{drv_end})")
    c_sum_all.font = font_drv_tot
    c_sum_all.alignment = align_right
    c_sum_all.number_format = num_fmt_int
    c_sum_all.border = border_total_drv

    for j, tuj in enumerate(TUJUAN):
        cc = 3 + j
        col_let = L(cc)
        c_sub = ws2.cell(drv_total_row, cc, f"=SUM({col_let}{drv_start}:{col_let}{drv_end})")
        c_sub.font = font_drv_tot
        c_sub.alignment = align_right
        c_sub.number_format = num_fmt_int
        c_sub.fill = fill_tujuan[tuj]
        c_sub.border = border_total_drv

    ws2.column_dimensions["A"].width = 24
    for c_i in range(2, 3 + len(TUJUAN)):
        ws2.column_dimensions[L(c_i)].width = 12
    ws2.freeze_panes = "C4"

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
    return {
        "df": df,
        "akun": d.get("akun") or DEF_AKUN,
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
an": "PROB"}, {"nama": "PROB 2", "tujuan": "PROB"},
    {"nama": "LMJ", "tujuan": "LMJ"}, {"nama": "MANGLI", "tujuan": "MANGLI"},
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


# ---------- Excel (Sheet1 per tanggal ke kanan + DRIVER jadi 1 tanpa tanggal) ----------
NAMA_BULAN_ID = [
    "", "JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI",
    "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER",
]


def _fmt_tgl_id(tgl_obj):
    if isinstance(tgl_obj, date):
        return f"{tgl_obj.day} {NAMA_BULAN_ID[tgl_obj.month]} {tgl_obj.year}"
    return str(tgl_obj or "")


def _tujuan_utama(akun_nama, tujuan_map):
    nama_up = str(akun_nama or "").strip().upper()
    t = str(tujuan_map.get(akun_nama, "")).strip().upper()
    if t in TUJUAN:
        return t
    if nama_up.startswith("PROB"):
        return "PROB"
    if nama_up in TUJUAN:
        return nama_up
    return t if t in TUJUAN else "KAMPUS"


def build_xlsx(df, lap, varian, akun):
    d = df[df["laporan"] == lap].copy()
    tujuan_akun = {a["nama"]: a["tujuan"] for a in akun}

    urutan_default = [v["nama"] for v in varian]
    harga_default = {v["nama"]: int(v["harga"]) for v in varian if v.get("harga")}

    tanggal_unik = sorted(
        {r["tgl"] for _, r in d.iterrows() if pd.notna(r["tgl"])},
        key=lambda x: str(x),
    )
    if not tanggal_unik:
        tanggal_unik = [date.today()]

    varian_terpakai = set()
    harga_terbaru = dict(harga_default)
    data_per_tgl = {t: {} for t in tanggal_unik}
    data_driver_gabung = {}

    for _, r in d.sort_values(["tgl"], kind="stable").iterrows():
        tgl_v = r["tgl"]
        prod_nm = str(r["produk"] or "").strip().upper()
        if not prod_nm:
            continue
        varian_terpakai.add(prod_nm)
        tuj = _tujuan_utama(r["akun"], tujuan_akun)
        qty_val = int(r["qty"])

        if tgl_v in data_per_tgl:
            slot = data_per_tgl[tgl_v].setdefault(prod_nm, {"h": 0, "q": {}})
            slot["q"][tuj] = slot["q"].get(tuj, 0) + qty_val
            if int(r["harga"]):
                slot["h"] = int(r["harga"])

        if int(r["harga"]):
            harga_terbaru[prod_nm] = int(r["harga"])

        drv_slot = data_driver_gabung.setdefault(prod_nm, {})
        drv_slot[tuj] = drv_slot.get(tuj, 0) + qty_val

    varian_list = [nm for nm in urutan_default if nm in varian_terpakai]
    for nm in sorted(varian_terpakai):
        if nm not in varian_list:
            varian_list.append(nm)
    if not varian_list:
        varian_list = [v["nama"] for v in varian if v.get("laporan") == lap] or urutan_default[:10]

    fill_hdr_navy = PatternFill("solid", fgColor="D9E1F2")
    fill_hdr_sub = PatternFill("solid", fgColor="EDEDED")
    fill_date_bar = PatternFill("solid", fgColor="E9EDF4")
    fill_peach = PatternFill("solid", fgColor="F8CBAD")
    fill_total_row = PatternFill("solid", fgColor="FCE4D6")
    fill_prob = PatternFill("solid", fgColor="BFBFBF")
    fill_lmj = PatternFill("solid", fgColor="B4C6E7")
    fill_mangli = PatternFill("solid", fgColor="C6E0B4")
    fill_kampus = PatternFill("solid", fgColor="FFE699")
    fill_tujuan = {
        "PROB": fill_prob,
        "LMJ": fill_lmj,
        "MANGLI": fill_mangli,
        "KAMPUS": fill_kampus,
    }

    thin = Side(style="thin", color="000000")
    med = Side(style="medium", color="000000")
    double_b = Side(style="double", color="000000")

    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total_s1 = Border(left=thin, right=thin, top=thin, bottom=double_b)
    border_total_drv = Border(left=med, right=med, top=med, bottom=med)

    font_reg = Font(name="Calibri", size=11, bold=False)
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_hdr = Font(name="Calibri", size=10, bold=True)
    font_drv_tot = Font(name="Calibri", size=14, bold=True)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    num_fmt_int = "#,##0"
    num_fmt_dash = '#,##0;(#,##0);"-"'

    wb = Workbook()

    # =========================================================================
    # SHEET 1: Sheet1 (Blok per tanggal berurutan ke kanan setelah TOTAL Rp)
    # =========================================================================
    ws1 = wb.active
    ws1.title = "Sheet1"

    font_hdr_white = Font(name="Calibri", size=10, bold=True, color="000000")

    ws1.merge_cells("A4:A5")
    ws1["A4"] = "VARIAN"
    ws1["A4"].font = font_hdr_white
    ws1["A4"].alignment = align_center
    ws1["A4"].fill = fill_hdr_navy

    ws1.merge_cells("B4:B5")
    ws1["B4"] = "HARGA"
    ws1["B4"].font = font_hdr_white
    ws1["B4"].alignment = align_center
    ws1["B4"].fill = fill_hdr_navy

    ws1.cell(6, 1).fill = fill_peach
    ws1.cell(6, 2).fill = fill_peach

    for r_i in (4, 5, 6):
        for c_i in (1, 2):
            ws1.cell(r_i, c_i).border = border_thin
            if r_i in (4, 5):
                ws1.cell(r_i, c_i).fill = fill_hdr_navy

    row_start_data = 7
    for idx_v, v_nama in enumerate(varian_list):
        r_now = row_start_data + idx_v
        c_var = ws1.cell(r_now, 1, v_nama)
        c_var.font = font_reg
        c_var.alignment = align_left
        c_var.border = border_thin

        c_hg = ws1.cell(r_now, 2, harga_terbaru.get(v_nama, 0))
        c_hg.font = font_reg
        c_hg.alignment = align_right
        c_hg.number_format = num_fmt_int
        c_hg.border = border_thin

    row_total_s1 = row_start_data + len(varian_list)
    ws1.cell(row_total_s1, 1).border = border_total_s1
    ws1.cell(row_total_s1, 2).border = border_total_s1

    col_cursor = 3
    for tgl_obj in tanggal_unik:
        c_blk_start = col_cursor
        c_blk_end = col_cursor + 9
        tgl_label = _fmt_tgl_id(tgl_obj)

        ws1.merge_cells(start_row=3, start_column=c_blk_start, end_row=3, end_column=c_blk_end)
        c_tgl = ws1.cell(3, c_blk_start, tgl_label)
        c_tgl.font = Font(name="Calibri", size=11, bold=True, color="000000")
        c_tgl.alignment = align_center
        for cc in range(c_blk_start, c_blk_end + 1):
            ws1.cell(3, cc).border = border_thin
            ws1.cell(3, cc).fill = fill_date_bar

        ws1.merge_cells(start_row=4, start_column=c_blk_start, end_row=5, end_column=c_blk_start)
        ws1.cell(4, c_blk_start, "TOTAL").font = font_hdr_white
        ws1.cell(4, c_blk_start).alignment = align_center

        ws1.merge_cells(start_row=4, start_column=c_blk_start + 1, end_row=5, end_column=c_blk_start + 1)
        ws1.cell(4, c_blk_start + 1, "TOTAL Rp").font = font_hdr_white
        ws1.cell(4, c_blk_start + 1).alignment = align_center

        for j, tuj in enumerate(TUJUAN):
            c_q = c_blk_start + 2 + 2 * j
            c_r = c_q + 1
            ws1.merge_cells(start_row=4, start_column=c_q, end_row=4, end_column=c_r)
            ws1.cell(4, c_q, tuj).font = font_hdr
            ws1.cell(4, c_q).alignment = align_center

            ws1.cell(5, c_q, "TOTAL").font = font_hdr
            ws1.cell(5, c_q).alignment = align_center
            ws1.cell(5, c_r, "Rp").font = font_hdr
            ws1.cell(5, c_r).alignment = align_center

        for cc in range(c_blk_start, c_blk_end + 1):
            ws1.cell(4, cc).border = border_thin
            ws1.cell(5, cc).border = border_thin
            if cc in (c_blk_start, c_blk_start + 1):
                ws1.cell(4, cc).fill = fill_hdr_navy
                ws1.cell(5, cc).fill = fill_hdr_navy
            else:
                tuj_idx = (cc - (c_blk_start + 2)) // 2
                tuj_key = TUJUAN[tuj_idx]
                ws1.cell(4, cc).fill = fill_tujuan[tuj_key]
                ws1.cell(5, cc).fill = fill_tujuan[tuj_key]
            c6 = ws1.cell(6, cc)
            c6.fill = fill_peach
            c6.border = border_thin

        col_tot_qty = L(c_blk_start)
        col_tot_rp = L(c_blk_start + 1)

        for idx_v, v_nama in enumerate(varian_list):
            r_now = row_start_data + idx_v
            slot = data_per_tgl[tgl_obj].get(v_nama, {"h": 0, "q": {}})

            qty_refs = []
            rp_refs = []
            for j, tuj in enumerate(TUJUAN):
                c_q = c_blk_start + 2 + 2 * j
                c_r = c_q + 1
                col_q_let = L(c_q)
                col_r_let = L(c_r)
                qty_refs.append(f"{col_q_let}{r_now}")
                rp_refs.append(f"{col_r_let}{r_now}")

                val_q = slot["q"].get(tuj, 0)
                cell_q = ws1.cell(r_now, c_q, val_q)
                cell_q.font = font_reg
                cell_q.alignment = align_right
                cell_q.number_format = num_fmt_int
                cell_q.fill = fill_tujuan[tuj]
                cell_q.border = border_thin

                cell_r = ws1.cell(r_now, c_r, f"={col_q_let}{r_now}*$B{r_now}")
                cell_r.font = font_reg
                cell_r.alignment = align_right
                cell_r.number_format = num_fmt_dash
                cell_r.fill = fill_tujuan[tuj]
                cell_r.border = border_thin

            c_tq = ws1.cell(r_now, c_blk_start, "=" + "+".join(qty_refs))
            c_tq.font = font_reg
            c_tq.alignment = align_right
            c_tq.number_format = num_fmt_dash
            c_tq.border = border_thin

            c_tr = ws1.cell(r_now, c_blk_start + 1, "=" + "+".join(rp_refs))
            c_tr.font = font_reg
            c_tr.alignment = align_right
            c_tr.number_format = num_fmt_dash
            c_tr.border = border_thin

        row_end_data = row_total_s1 - 1
        c_sum_tq = ws1.cell(row_total_s1, c_blk_start, f"=SUM({col_tot_qty}{row_start_data}:{col_tot_qty}{row_end_data})")
        c_sum_tq.font = font_bold
        c_sum_tq.alignment = align_right
        c_sum_tq.number_format = num_fmt_int
        c_sum_tq.border = border_total_s1

        c_sum_tr = ws1.cell(row_total_s1, c_blk_start + 1, f"=SUM({col_tot_rp}{row_start_data}:{col_tot_rp}{row_end_data})")
        c_sum_tr.font = font_bold
        c_sum_tr.alignment = align_right
        c_sum_tr.number_format = num_fmt_dash
        c_sum_tr.border = border_total_s1

        for j, tuj in enumerate(TUJUAN):
            c_q = c_blk_start + 2 + 2 * j
            c_r = c_q + 1
            col_q_let = L(c_q)
            col_r_let = L(c_r)

            cq_tot = ws1.cell(row_total_s1, c_q, f"=SUM({col_q_let}{row_start_data}:{col_q_let}{row_end_data})")
            cq_tot.font = font_bold
            cq_tot.alignment = align_right
            cq_tot.number_format = num_fmt_int
            cq_tot.fill = fill_tujuan[tuj]
            cq_tot.border = border_total_s1

            cr_tot = ws1.cell(row_total_s1, c_r, f"=SUM({col_r_let}{row_start_data}:{col_r_let}{row_end_data})")
            cr_tot.font = font_bold
            cr_tot.alignment = align_right
            cr_tot.number_format = num_fmt_dash
            cr_tot.fill = fill_tujuan[tuj]
            cr_tot.border = border_total_s1

        r_ringkas = row_total_s1 + 3
        if c_blk_start == 3:
            for off, lbl in enumerate(["HARGA JUAL", "HARGA BELI", "BRUTO", "ONGKIR", "LABA"]):
                c_lbl = ws1.cell(r_ringkas + off, 1, lbl)
                c_lbl.font = font_reg
                c_lbl.alignment = align_left

        c_hj = ws1.cell(r_ringkas, c_blk_start + 1, f"={col_tot_rp}{row_total_s1}")
        c_hb = ws1.cell(r_ringkas + 1, c_blk_start + 1, 0)
        c_br = ws1.cell(r_ringkas + 2, c_blk_start + 1, f"={col_tot_rp}{r_ringkas}-{col_tot_rp}{r_ringkas + 1}")
        c_ok = ws1.cell(r_ringkas + 3, c_blk_start + 1, 0)
        c_lb = ws1.cell(r_ringkas + 4, c_blk_start + 1, f"={col_tot_rp}{r_ringkas + 2}-{col_tot_rp}{r_ringkas + 3}")
        for cell_r_item in (c_hj, c_hb, c_br, c_ok, c_lb):
            cell_r_item.font = font_reg
            cell_r_item.alignment = align_right
            cell_r_item.number_format = num_fmt_dash

        col_cursor += 10

    ws1.column_dimensions["A"].width = 24
    ws1.column_dimensions["B"].width = 11
    for c_i in range(3, col_cursor):
        ws1.column_dimensions[L(c_i)].width = 12
    ws1.freeze_panes = "C7"

    # =========================================================================
    # SHEET 2: DRIVER (1 tabel gabungan tanpa tanggal)
    # =========================================================================
    ws2 = wb.create_sheet(title="DRIVER")

    ws2.merge_cells("A1:A2")
    ws2["A1"] = "VARIAN"
    ws2["A1"].font = font_hdr_white
    ws2["A1"].alignment = align_center
    ws2["A1"].fill = fill_hdr_navy
    ws2["A1"].border = border_thin
    ws2["A2"].fill = fill_hdr_navy
    ws2["A2"].border = border_thin

    ws2.merge_cells("B1:B2")
    ws2["B1"] = "TOTAL"
    ws2["B1"].font = font_hdr_white
    ws2["B1"].alignment = align_center
    ws2["B1"].fill = fill_hdr_navy
    ws2["B1"].border = border_thin
    ws2["B2"].fill = fill_hdr_navy
    ws2["B2"].border = border_thin

    for j, tuj in enumerate(TUJUAN):
        cc = 3 + j
        ws2.cell(1, cc, tuj).font = font_hdr
        ws2.cell(1, cc).alignment = align_center
        ws2.cell(1, cc).fill = fill_tujuan[tuj]
        ws2.cell(1, cc).border = border_thin

        ws2.cell(2, cc, "TOTAL").font = font_hdr
        ws2.cell(2, cc).alignment = align_center
        ws2.cell(2, cc).fill = fill_tujuan[tuj]
        ws2.cell(2, cc).border = border_thin

    for cc in range(1, 3 + len(TUJUAN)):
        c3 = ws2.cell(3, cc)
        c3.fill = fill_peach
        c3.border = border_thin

    drv_start = 4
    for idx_v, v_nama in enumerate(varian_list):
        r_now = drv_start + idx_v
        q_map = data_driver_gabung.get(v_nama, {})

        c_v = ws2.cell(r_now, 1, v_nama)
        c_v.font = font_reg
        c_v.alignment = align_left
        c_v.border = border_thin

        c_tot = ws2.cell(r_now, 2, f"=SUM(C{r_now}:F{r_now})")
        c_tot.font = font_bold
        c_tot.alignment = align_right
        c_tot.number_format = num_fmt_int
        c_tot.border = border_thin

        for j, tuj in enumerate(TUJUAN):
            cc = 3 + j
            val_q = q_map.get(tuj, 0)
            cq = ws2.cell(r_now, cc, val_q)
            cq.font = font_bold
            cq.alignment = align_right
            cq.number_format = num_fmt_int
            cq.fill = fill_tujuan[tuj]
            cq.border = border_thin

    drv_total_row = drv_start + len(varian_list)
    drv_end = drv_total_row - 1

    ws2.cell(drv_total_row, 1).border = border_total_drv
    c_sum_all = ws2.cell(drv_total_row, 2, f"=SUM(B{drv_start}:B{drv_end})")
    c_sum_all.font = font_drv_tot
    c_sum_all.alignment = align_right
    c_sum_all.number_format = num_fmt_int
    c_sum_all.border = border_total_drv

    for j, tuj in enumerate(TUJUAN):
        cc = 3 + j
        col_let = L(cc)
        c_sub = ws2.cell(drv_total_row, cc, f"=SUM({col_let}{drv_start}:{col_let}{drv_end})")
        c_sub.font = font_drv_tot
        c_sub.alignment = align_right
        c_sub.number_format = num_fmt_int
        c_sub.fill = fill_tujuan[tuj]
        c_sub.border = border_total_drv

    ws2.column_dimensions["A"].width = 24
    for c_i in range(2, 3 + len(TUJUAN)):
        ws2.column_dimensions[L(c_i)].width = 12
    ws2.freeze_panes = "C4"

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
    return {
        "df": df,
        "akun": d.get("akun") or DEF_AKUN,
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
