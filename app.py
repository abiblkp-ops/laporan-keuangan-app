import hashlib
import json
import os
from datetime import datetime

import pandas as pd
import streamlit as st

import core

st.set_page_config(page_title="Laporan Keuangan Harian", layout="wide")
DATA_FILE = "data.json"


def secret(nama, default=""):
    try:
        return st.secrets[nama]
    except Exception:
        return os.environ.get(nama, default)


def hari_ini():
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("Asia/Jakarta")).date()
    except Exception:
        return datetime.utcnow().date()


# ---------- kata sandi opsional ----------
sandi = secret("APP_PASSWORD")
if sandi and st.session_state.get("ok") is not True:
    x = st.text_input("Kata sandi", type="password")
    if x and x == sandi:
        st.session_state["ok"] = True
        st.rerun()
    elif x:
        st.error("Kata sandi salah.")
    st.stop()

# ---------- state ----------
if "init" not in st.session_state:
    s = core.muat(DATA_FILE)
    st.session_state.update(df=s["df"], akun=s["akun"], varian=s["varian"],
                            hashes=s["hashes"], ver=0, init=True)


def simpan():
    core.simpan(DATA_FILE, st.session_state.df, st.session_state.akun,
                st.session_state.varian, st.session_state.hashes)


S = st.session_state
akun_nama = [a["nama"] for a in S.akun] or ["-"]

# ---------- sidebar ----------
with st.sidebar:
    st.header("Pengaturan AI")
    kunci = secret("GEMINI_API_KEY") or st.text_input(
        "Kunci API Gemini", type="password",
        help="Hanya disimpan selama sesi ini. Untuk pemakaian tetap, isi di Secrets.")
    model = st.text_input("Nama model", value=secret("GEMINI_MODEL", "models/gemini-4-hydrogen"),
                          help="Samakan dengan nama model di Google AI Studio.")
    st.caption("Data tersimpan sementara di server. Unduh cadangan secara berkala (tab Pengaturan & Cadangan).")

st.title("Laporan Keuangan Harian")
t1, t2, t3 = st.tabs(["Input foto", "Transaksi & Ekspor", "Pengaturan & Cadangan"])

# ---------- tab 1: input foto ----------
with t1:
    st.write("Foto nota dibaca dengan Gemini. Hasilnya masuk ke tab Transaksi dan harus diperiksa sebelum diekspor.")
    c1, c2, c3 = st.columns(3)
    akun = c1.selectbox("Sumber foto (outlet/akun)", akun_nama)
    jenis_p = c2.selectbox("Jenis foto", ["Otomatis (dari nama item)", "Laporan Kue", "Laporan UMKM"])
    tgl_b = c3.date_input("Tanggal bawaan (dipakai kalau tanggal tidak terbaca)", value=hari_ini())
    files = st.file_uploader("Foto nota (boleh banyak)", type=["jpg", "jpeg", "png", "webp"],
                             accept_multiple_files=True)
    if st.button("Baca foto", type="primary", disabled=not files):
        if not kunci:
            st.error("Isi kunci API Gemini dulu (sidebar kiri).")
        else:
            from google import genai
            client = genai.Client(api_key=kunci)
            jenis = {"Laporan Kue": "Kue", "Laporan UMKM": "UMKM"}.get(jenis_p)
            baru, dup, gagal, galat = [], 0, 0, ""
            bar = st.progress(0.0)
            for n, f in enumerate(files):
                raw = f.getvalue()
                h = hashlib.sha1(raw).hexdigest()
                if h in S.hashes:
                    dup += 1
                    continue
                try:
                    it = client.interactions.create(model=model, input=core.foto_ke_input(raw))
                    rows = core.baris_dari_items(core.items_dari_interaction(it), akun, jenis,
                                                 tgl_b, S.varian, h)
                    if not rows:
                        raise ValueError("Tidak ada baris produk yang terbaca")
                    baru += rows
                    S.hashes.add(h)
                except Exception as e:
                    gagal += 1
                    galat = f"{type(e).__name__}: {str(e)[:300]}"
                bar.progress((n + 1) / len(files))
            if baru:
                S.df = pd.concat([S.df, pd.DataFrame(baru)], ignore_index=True)
                S.ver += 1
                simpan()
            st.success(f"{len(baru)} baris masuk ke tab Transaksi, {dup} foto sudah pernah dibaca, {gagal} foto gagal.")
            if galat:
                st.error(f"Kesalahan terakhir: {galat}")

# ---------- tab 2: transaksi ----------
with t2:
    df = core.lengkapi(S.df, S.varian, akun_nama[0], hari_ini())
    st.caption("Semua kolom bisa diedit. Tambah baris di bagian bawah tabel, hapus dengan memilih baris lalu tekan Delete. "
               "Kolom Cek menandai harga yang berbeda dari tabel harga.")
    editor = st.data_editor(
        df, key=f"ed{S.ver}", num_rows="dynamic", width="stretch", hide_index=True,
        column_order=["status", "tgl", "akun", "produk", "qty", "harga", "laporan", "cek"],
        disabled=["status", "cek"],
        column_config={
            "status": "Status",
            "tgl": st.column_config.DateColumn("Tanggal", format="DD/MM/YYYY"),
            "akun": st.column_config.SelectboxColumn("Akun", options=akun_nama),
            "produk": "Produk",
            "qty": st.column_config.NumberColumn("Qty", min_value=0, step=1),
            "harga": st.column_config.NumberColumn("Harga satuan", min_value=0, step=500),
            "laporan": st.column_config.SelectboxColumn("Laporan", options=["Kue", "UMKM"]),
            "cek": "Cek",
        },
    )
    hasil = core.lengkapi(editor, S.varian, akun_nama[0], hari_ini())
    kolom_cmp = core.KOLOM
    if not hasil[kolom_cmp].reset_index(drop=True).equals(df[kolom_cmp].reset_index(drop=True)):
        S.df = hasil
        S.ver += 1
        simpan()
        st.rerun()

    if len(df):
        tot = int((df["qty"] * df["harga"]).sum())
        st.write(f"**Total semua baris:** {int(df['qty'].sum())} item, Rp{tot:,}".replace(",", "."))
        salah = df[df["cek"] != ""]
        if len(salah):
            st.warning(f"{len(salah)} baris punya harga yang berbeda dari tabel harga. Periksa kolom Cek.")

        st.subheader("Ekspor Excel")
        rentang = st.date_input("Rentang tanggal", value=(df["tgl"].min(), df["tgl"].max()))
        if isinstance(rentang, tuple) and len(rentang) == 2:
            dfx = df[(df["tgl"] >= rentang[0]) & (df["tgl"] <= rentang[1])]
            e1, e2 = st.columns(2)
            e1.download_button("Unduh Laporan_Kue.xlsx", core.build_xlsx(dfx, "Kue", S.varian, S.akun),
                               "Laporan_Kue.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            e2.download_button("Unduh Laporan_UMKM.xlsx", core.build_xlsx(dfx, "UMKM", S.varian, S.akun),
                               "Laporan_UMKM.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        else:
            st.info("Pilih tanggal awal dan tanggal akhir.")

    with st.expander("Kembalikan baris ke hasil bacaan awal"):
        ocr_idx = [i for i, r in df.iterrows() if r["status"] == "Diedit manual"]
        if ocr_idx:
            pilih = st.selectbox("Baris yang diedit", ocr_idx,
                                 format_func=lambda i: f"#{i + 1} {df.loc[i, 'produk']} ({df.loc[i, 'tgl']})")
            if st.button("Kembalikan baris ini"):
                S.df = core.kembalikan(df, pilih)
                S.ver += 1
                simpan()
                st.rerun()
        else:
            st.caption("Belum ada baris hasil foto yang diedit.")

# ---------- tab 3: pengaturan ----------
with t3:
    st.subheader("Tabel singkatan dan harga")
    st.caption("Kode di nota (misalnya ORI, CP) diubah otomatis ke nama varian, dan harga dipakai untuk memeriksa hasil bacaan. "
               "Item yang tidak ada di tabel ini masuk UMKM, kecuali namanya mengandung LKP atau totebag.")
    v = st.data_editor(pd.DataFrame(S.varian, columns=["kode", "nama", "harga", "laporan"]),
                       key="vt", num_rows="dynamic", width="stretch", hide_index=True,
                       column_config={"laporan": st.column_config.SelectboxColumn("laporan", options=["Kue", "UMKM"]),
                                      "harga": st.column_config.NumberColumn("harga", min_value=0, step=500)})
    varian_baru = [
        {"kode": str(r.kode or "").strip().upper(), "nama": str(r.nama or "").strip().upper(),
         "harga": core.to_int(r.harga), "laporan": r.laporan if r.laporan in ("Kue", "UMKM") else "Kue"}
        for r in v.itertuples() if str(r.kode or "").strip() or str(r.nama or "").strip()
    ]
    if varian_baru != S.varian:
        S.varian = varian_baru
        simpan()

    st.subheader("Akun dan tujuannya")
    a = st.data_editor(pd.DataFrame(S.akun, columns=["nama", "tujuan"]), key="at", num_rows="dynamic",
                       width="stretch", hide_index=True,
                       column_config={"tujuan": st.column_config.SelectboxColumn("tujuan", options=core.TUJUAN)})
    akun_baru = [{"nama": " ".join(str(r.nama).strip().split()).upper(),
                  "tujuan": ("PROB" if " ".join(str(r.nama).strip().split()).upper().startswith("PROB")
                             else (r.tujuan if r.tujuan in core.TUJUAN else "KAMPUS"))}
                 for r in a.itertuples() if str(r.nama or "").strip()]
    if akun_baru and akun_baru != S.akun:
        S.akun = akun_baru
        simpan()

    st.subheader("Reset data")
    st.caption("Kosongkan semua baris transaksi jika ingin mulai dari awal atau mengunggah ulang foto nota.")
    reset_hashes_juga = st.checkbox("Izinkan unggah ulang foto yang sama (reset riwayat hash foto)", value=False)
    if st.button("Reset semua transaksi", type="secondary"):
        S.df = core.kosong()
        if reset_hashes_juga:
            S.hashes = set()
        S.ver += 1
        simpan()
        st.success("Semua data transaksi sudah direset.")
        st.rerun()

    st.subheader("Cadangan data")
    st.caption("Server gratis bisa menghapus data saat aplikasi di-restart atau lama tidak dipakai. Unduh cadangan secara berkala.")
    cad = json.dumps(core.ke_dict(S.df, S.akun, S.varian, S.hashes), ensure_ascii=False)
    st.download_button("Unduh cadangan (.json)", cad, "cadangan-laporan.json", "application/json")
    up = st.file_uploader("Pulihkan dari cadangan", type=["json"], key="rs")
    if up is not None and st.button("Ganti semua data dengan cadangan ini"):
        try:
            s = core.dari_dict(json.loads(up.getvalue().decode("utf-8")))
            S.df, S.akun, S.varian, S.hashes = s["df"], s["akun"], s["varian"], s["hashes"]
            S.ver += 1
            simpan()
            st.rerun()
        except Exception:
            st.error("File cadangan tidak valid.")
