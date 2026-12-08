import hashlib
import json
import os
from datetime import datetime

import pandas as pd
import streamlit as st

import core

st.set_page_config(page_title="Laporan Keuangan Harian", layout="wide")
DATA_FILE = "data.json"

NAMA_BULAN = [
    "", "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember",
]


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


def fmt_rp(nilai):
    return f"Rp {int(nilai):,}".replace(",", ".")


def label_bulan(ym_str):
    try:
        thn, bln = ym_str.split("-")
        return f"{NAMA_BULAN[int(bln)]} {thn}"
    except Exception:
        return str(ym_str)


# ---------- tema warna logo pahlawan & kartu ringkasan ----------
st.markdown("""<style>
:root {
    --pahlawan-hijau: #157A40;
    --pahlawan-hijau-gelap: #0E582E;
    --pahlawan-hijau-terang: #1F8E4D;
    --pahlawan-emas: #F2A91D;
    --pahlawan-cokelat: #4E3018;
    --pahlawan-krem: #FAF7F2;
    --pahlawan-panel: #F3EEE4;
    --pahlawan-border: #DFD5C5;
}

.stApp {
    background-color: var(--pahlawan-krem);
    color: var(--pahlawan-cokelat);
}

[data-testid="stSidebar"] {
    background-color: var(--pahlawan-panel);
    border-right: 1px solid var(--pahlawan-border);
}

[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3,
.stApp h1, .stApp h2, .stApp h3 {
    color: var(--pahlawan-cokelat);
}

/* Kartu ringkasan pendapatan */
.sapaan-judul {
    font-size: 2rem;
    font-weight: 800;
    color: var(--pahlawan-cokelat);
    line-height: 1.2;
    margin-bottom: 0.25rem;
}
.sapaan-sub {
    font-size: 0.95rem;
    color: #6E5239;
    margin-bottom: 1rem;
}
.kartu-total {
    background: linear-gradient(135deg, var(--pahlawan-hijau) 0%, var(--pahlawan-hijau-gelap) 100%);
    color: #FFFFFF;
    border-radius: 16px;
    padding: 20px 24px;
    border: 1px solid var(--pahlawan-hijau-gelap);
    box-shadow: 0 6px 18px rgba(21, 122, 64, 0.16);
    margin-bottom: 12px;
}
.kartu-total-label {
    font-size: 0.9rem;
    opacity: 0.9;
    margin-bottom: 6px;
}
.kartu-total-nilai {
    font-size: 2.15rem;
    font-weight: 800;
    letter-spacing: -0.02em;
    margin-bottom: 4px;
}
.kartu-total-ket {
    font-size: 0.85rem;
    opacity: 0.85;
}
.kartu-mini {
    background-color: #FFFFFF;
    border: 1px solid var(--pahlawan-border);
    border-left: 5px solid var(--pahlawan-emas);
    border-radius: 12px;
    padding: 14px 18px;
    box-shadow: 0 2px 8px rgba(78, 48, 24, 0.05);
}
.kartu-mini-label {
    font-size: 0.85rem;
    color: #6E5239;
    margin-bottom: 4px;
}
.kartu-mini-nilai {
    font-size: 1.35rem;
    font-weight: 700;
    color: var(--pahlawan-cokelat);
}
.kartu-mini-sub {
    font-size: 0.8rem;
    color: #6E5239;
    margin-top: 4px;
}

/* Tab aktif & underline */
button[data-baseweb="tab"] {
    color: var(--pahlawan-cokelat) !important;
    font-weight: 600;
}
button[data-baseweb="tab"][aria-selected="true"] {
    color: var(--pahlawan-hijau) !important;
}
[data-testid="stTabHighlight"] {
    background-color: var(--pahlawan-hijau) !important;
}

/* Tombol primary (hijau pahlawan) */
.stButton > button[kind="primary"],
.stFormSubmitButton > button[kind="primary"] {
    background-color: var(--pahlawan-hijau);
    color: #FFFFFF;
    border: 1px solid var(--pahlawan-hijau);
}
.stButton > button[kind="primary"]:hover,
.stFormSubmitButton > button[kind="primary"]:hover {
    background-color: var(--pahlawan-hijau-terang);
    border-color: var(--pahlawan-hijau-terang);
    color: #FFFFFF;
}

/* Tombol secondary / umum */
.stButton > button:not([kind="primary"]),
.stFormSubmitButton > button:not([kind="primary"]),
[data-testid="stDownloadButton"] > button {
    background-color: #FFFFFF;
    color: var(--pahlawan-cokelat);
    border: 1px solid var(--pahlawan-border);
}
.stButton > button:not([kind="primary"]):hover,
.stFormSubmitButton > button:not([kind="primary"]):hover,
[data-testid="stDownloadButton"] > button:hover {
    border-color: var(--pahlawan-emas);
    background-color: #FFF8EB;
    color: var(--pahlawan-cokelat);
}

/* Progress bar & expander */
[data-testid="stProgress"] > div > div > div {
    background-color: var(--pahlawan-hijau);
}
[data-testid="stExpander"] {
    background-color: #FFFFFF;
    border: 1px solid var(--pahlawan-border);
    border-radius: 8px;
}
[data-testid="stChatMessage"] {
    background-color: #FFFFFF;
    border: 1px solid var(--pahlawan-border);
    border-radius: 10px;
}
</style>""", unsafe_allow_html=True)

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
    st.session_state.update(
        df=s["df"],
        df_stok=s.get("stok", core.kosong_stok()),
        akun=s["akun"],
        varian=s["varian"],
        hashes=s["hashes"],
        biaya_umkm=s.get("biaya_umkm", 0),
        harga_umkm=s.get("harga_umkm", []),
        ver=0,
        init=True,
    )


def simpan():
    core.simpan(
        DATA_FILE,
        st.session_state.df,
        st.session_state.akun,
        st.session_state.varian,
        st.session_state.hashes,
        df_stok=st.session_state.df_stok,
        biaya_umkm=st.session_state.get("biaya_umkm", 0),
        harga_umkm=st.session_state.get("harga_umkm", []),
    )


S = st.session_state
S.setdefault("chat", [])
S.setdefault("usulan", [])
S.setdefault("df_stok", core.kosong_stok())
S.setdefault("biaya_umkm", 0)
S.setdefault("harga_umkm", [])
akun_nama = [a["nama"] for a in S.akun] or ["-"]

# ---------- sidebar (pengaturan ai + asisten ai) ----------
with st.sidebar:
    st.header("Pengaturan AI")
    kunci = secret("GEMINI_API_KEY") or st.text_input(
        "Kunci API Gemini", type="password",
        help="Hanya disimpan selama sesi ini. Untuk pemakaian tetap, isi di Secrets.")
    model = st.text_input("Nama model", value=secret("GEMINI_MODEL", "models/gemini-4-hydrogen"),
                          help="Samakan dengan nama model di Google AI Studio.")
    st.caption("Data tersimpan sementara di server. Unduh cadangan secara berkala (tab Pengaturan & Cadangan).")

    with st.expander("📘 Tata Cara Penggunaan AI", expanded=False):
        st.markdown("""
**1. Memasukkan daftar harga UMKM**

Kirim daftar produk sekaligus. Contoh:
```text
Masukkan ke menu harga UMKM:
Pia Ae modal 5000 jual 7000
Bolen modal 3000 jual 4500
Keripik pisang akun MANGLI modal 8000 jual 11000
```
AI akan membuat usulan baris untuk **Tabel Menu Harga UMKM**. Jika lokasi tidak disebutkan, AI akan bertanya atau memakai `SEMUA` hanya jika kamu menyatakan harganya berlaku di semua lokasi. Periksa lalu klik **Terapkan**.

**2. Memasukkan atau mengelola data Kue**

- Untuk transaksi kue, kirim foto nota atau gunakan tabel transaksi seperti biasa.
- Untuk koreksi nama/kode yang sama, tulis: `CHP itu Chiffon Pandan`.
- Untuk mengubah harga varian yang sudah ada, tulis: `Ubah harga ORI menjadi 38000`.
- Produk/varian Kue baru perlu ditambahkan melalui tabel **Varian** di Pengaturan; sertakan kode, nama, harga jual, harga asli, dan laporan. AI tidak akan mengarang varian baru.

**3. Stok masuk**

Contoh:
```text
Stok baru Mangli 7 Desember
ORI 15
CP 10
```

**4. Penting**

AI hanya menyiapkan usulan. Data baru berubah setelah kamu memeriksa dan menekan **Terapkan**. Jika nama produk, lokasi, atau harga tidak jelas, AI harus bertanya dulu.
""")

    st.divider()
    st.header("Asisten AI")
    st.caption("Contoh: “CHX sama dengan CP”, “pindahkan Bolen ke UMKM”, "
               "“reset stok mangli”, atau paste pesan “stok baru ...”.")

    for m in S.chat[-8:]:
        with st.chat_message(m["role"]):
            st.write(m["teks"])

    if S.usulan:
        with st.chat_message("assistant"):
            st.write("**Usulan perubahan (belum dijalankan):**")
            for u in S.usulan:
                st.write(("✅ " if u["ok"] else "⚠️ ") + u["teks"])
        t_ok = [u for u in S.usulan if u["ok"]]
        b1, b2 = st.columns(2)
        if b1.button("Terapkan", type="primary", disabled=not t_ok, key="ap_ok"):
            for u in t_ok:
                if u["aksi"].get("aksi") == "atur_menu_umkm":
                    for item in u["aksi"].get("items", []):
                        kunci_menu = (item["produk"].upper(), item["akun"].upper())
                        S.harga_umkm = [
                            x for x in S.harga_umkm
                            if (str(x.get("produk", "")).upper(), str(x.get("akun", "")).upper()) != kunci_menu
                        ]
                        S.harga_umkm.append(item)
                else:
                    S.df, S.varian, S.hashes, _, S.df_stok = core.terapkan_aksi(
                        S.df, S.varian, S.hashes, u["aksi"], df_stok=S.df_stok
                    )
            S.chat.append({"role": "assistant", "teks": f"Sudah diterapkan: {len(t_ok)} perubahan."})
            S.usulan = []
            S.ver += 1
            simpan()
            st.rerun()
        if b2.button("Batal", key="ap_no"):
            S.usulan = []
            S.chat.append({"role": "assistant", "teks": "Usulan dibatalkan."})
            st.rerun()

    with st.form("chat_form", clear_on_submit=True):
        perintah = st.text_area(
            "Perintah",
            placeholder="Tulis perintah atau paste pesan stok baru...",
            height=76,
            label_visibility="collapsed",
        )
        kirim = st.form_submit_button("Kirim")

    if kirim and perintah.strip():
        teks_p = perintah.strip()
        S.chat.append({"role": "user", "teks": teks_p})
        S.usulan = []
        if teks_p.lower().startswith("stok baru") and core.parse_stok_teks(teks_p, S.varian, akun_nama[0], hari_ini()):
            S.usulan = core.validasi_aksi([{"aksi": "catat_stok", "teks": teks_p}], S.df, S.varian, df_stok=S.df_stok)
            S.chat.append({"role": "assistant", "teks": "Pesan stok baru terbaca. Silakan klik Terapkan untuk menyimpan ke Stok Masuk."})
        elif not kunci:
            S.chat.append({"role": "assistant", "teks": "Isi kunci API Gemini dulu (sidebar kiri)."})
        else:
            try:
                from google import genai
                with genai.Client(api_key=kunci) as client:
                    it = client.interactions.create(
                        model=model,
                        input=core.prompt_asisten(teks_p, S.df, S.varian, akun_nama, hari_ini(),
                                                  df_stok=S.df_stok, harga_umkm_list=S.harga_umkm),
                    )
                d = core.dict_dari_interaction(it)
                if not d:
                    raise ValueError("Balasan asisten tidak terbaca")
                S.usulan = core.validasi_aksi(d.get("aksi") or [], S.df, S.varian, df_stok=S.df_stok)
                S.chat.append({"role": "assistant", "teks": str(d.get("jawaban") or "Berikut usulan saya.")})
            except Exception as e:
                S.chat.append({"role": "assistant", "teks": f"Asisten gagal dihubungi: {type(e).__name__}: {str(e)[:200]}"})
        st.rerun()

# ---------- header, filter bulan & kartu pendapatan ----------
df_lengkap = core.lengkapi(S.df, S.varian, akun_nama[0], hari_ini(), harga_umkm_list=S.harga_umkm)

tgl_dt = pd.to_datetime(df_lengkap["tgl"], errors="coerce") if len(df_lengkap) else pd.Series(dtype="datetime64[ns]")
bulan_tersedia = sorted({d.strftime("%Y-%m") for d in tgl_dt.dropna()}) if len(tgl_dt) else []
opsi_bulan = ["Semua Bulan"] + bulan_tersedia

st.markdown('<div class="sapaan-judul">Halo, Abib (Mitra Sela Store dan Putra Raya)</div>', unsafe_allow_html=True)

f_col1, f_col2 = st.columns([3, 1.4])
with f_col1:
    st.markdown('<div class="sapaan-sub">Catat pemasukan dan rekap laporan keuangan harian dengan mudah.</div>',
                unsafe_allow_html=True)
with f_col2:
    bulan_pilih = st.selectbox(
        "Filter bulan",
        options=opsi_bulan,
        format_func=lambda x: "Semua Bulan" if x == "Semua Bulan" else label_bulan(x),
        key="filter_bulan",
    )

if bulan_pilih != "Semua Bulan" and len(df_lengkap):
    mask_bulan = tgl_dt.dt.strftime("%Y-%m") == bulan_pilih
    df_aktif = df_lengkap[mask_bulan].reset_index(drop=True)
    ket_periode = f"Periode {label_bulan(bulan_pilih)} ({len(df_aktif)} baris)"
else:
    df_aktif = df_lengkap
    ket_periode = f"Semua bulan tercatat ({len(df_aktif)} baris)"

df_kue_aktif = df_aktif[df_aktif["laporan"] == "Kue"].reset_index(drop=True) if len(df_aktif) else core.kosong()
df_umkm_aktif = df_aktif[df_aktif["laporan"] == "UMKM"].reset_index(drop=True) if len(df_aktif) else core.kosong()

pendapatan_kue = int((df_kue_aktif["qty"] * df_kue_aktif["harga"]).sum()) if len(df_kue_aktif) else 0
ringkas_umkm_top = core.ringkasan_umkm(df_umkm_aktif, biaya_tambahan=S.biaya_umkm)
pendapatan_umkm = ringkas_umkm_top["omzet"]
pendapatan_total = pendapatan_kue + pendapatan_umkm

st.markdown(f"""
<div class="kartu-total">
    <div class="kartu-total-label">Pendapatan Total</div>
    <div class="kartu-total-nilai">{fmt_rp(pendapatan_total)}</div>
    <div class="kartu-total-ket">{ket_periode}</div>
</div>
""", unsafe_allow_html=True)

rk1, rk2 = st.columns(2)
with rk1:
    st.markdown(f"""
    <div class="kartu-mini">
        <div class="kartu-mini-label">Pendapatan Kue</div>
        <div class="kartu-mini-nilai">{fmt_rp(pendapatan_kue)}</div>
        <div class="kartu-mini-sub">Qty terjual: {int(df_kue_aktif['qty'].sum()) if len(df_kue_aktif) else 0} item</div>
    </div>
    """, unsafe_allow_html=True)
with rk2:
    st.markdown(f"""
    <div class="kartu-mini">
        <div class="kartu-mini-label">Pendapatan UMKM</div>
        <div class="kartu-mini-nilai">{fmt_rp(pendapatan_umkm)}</div>
        <div class="kartu-mini-sub">Laba Kotor: <b>{fmt_rp(ringkas_umkm_top['laba_kotor'])}</b> · Laba Bersih: <b>{fmt_rp(ringkas_umkm_top['laba_bersih'])}</b></div>
    </div>
    """, unsafe_allow_html=True)

st.write("")
if "pesan" in S:
    st.success(S.pop("pesan"))

t1, t_kue, t_umkm, t3 = st.tabs([
    "Input foto",
    "Transaksi & Ekspor Kue",
    "Transaksi & Ekspor UMKM",
    "Pengaturan & Cadangan",
])


def _sinkronkan_perubahan_tab(hasil_sub, sub_lama, kode_lap):
    # Tabel kosong vs kosong = tidak ada perubahan (hindari rerun tanpa henti karena beda tipe kolom)
    if len(hasil_sub) == 0 and len(sub_lama) == 0:
        return
    kolom_cmp = core.KOLOM
    if not hasil_sub[kolom_cmp].reset_index(drop=True).equals(sub_lama[kolom_cmp].reset_index(drop=True)):
        if bulan_pilih != "Semua Bulan" and len(df_lengkap):
            mask_lain_bulan = pd.to_datetime(df_lengkap["tgl"], errors="coerce").dt.strftime("%Y-%m") != bulan_pilih
            df_bulan_ini = df_lengkap[~mask_lain_bulan]
            df_bulan_lain_lap = df_bulan_ini[df_bulan_ini["laporan"] != kode_lap]
            S.df = pd.concat([df_lengkap[mask_lain_bulan], df_bulan_lain_lap, hasil_sub], ignore_index=True)
        else:
            df_lain_lap = df_lengkap[df_lengkap["laporan"] != kode_lap]
            S.df = pd.concat([df_lain_lap, hasil_sub], ignore_index=True)
        S.ver += 1
        simpan()
        st.rerun()


# ---------- tab 1: input foto ----------
with t1:
    st.write("Foto nota dibaca dengan Gemini. Hasilnya masuk ke tab Kue atau UMKM sesuai jenis/produk dan harus diperiksa sebelum diekspor.")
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
            jenis = {"Laporan Kue": "Kue", "Laporan UMKM": "UMKM"}.get(jenis_p)
            baru, dup, gagal, galat = [], 0, 0, ""
            bar = st.progress(0.0)
            with genai.Client(api_key=kunci) as client:
                for n, f in enumerate(files):
                    raw = f.getvalue()
                    h = hashlib.sha1(raw).hexdigest()
                    if h in S.hashes:
                        dup += 1
                        continue
                    try:
                        it = client.interactions.create(model=model, input=core.foto_ke_input(raw))
                        rows = core.baris_dari_items(
                            core.items_dari_interaction(it), akun, jenis,
                            tgl_b, S.varian, h, harga_umkm_list=S.harga_umkm,
                        )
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
            st.success(f"{len(baru)} baris masuk ke transaksi, {dup} foto sudah pernah dibaca, {gagal} foto gagal.")
            if galat:
                st.error(f"Kesalahan terakhir: {galat}")

# ---------- tab 2a: transaksi & ekspor kue + stok masuk ----------
with t_kue:
    df_k = df_kue_aktif
    if bulan_pilih != "Semua Bulan":
        st.info(f"Menampilkan data Kue bulan **{label_bulan(bulan_pilih)}**. Pilih **Semua Bulan** di filter atas untuk melihat seluruh bulan.")
    st.caption("Tab khusus **Kue**. Semua kolom bisa diedit. Tambah baris di bawah tabel, hapus dengan memilih baris lalu tekan Delete.")

    editor_kue = st.data_editor(
        df_k,
        key=f"ed_kue_{S.ver}_{bulan_pilih}",
        num_rows="dynamic",
        width="stretch",
        hide_index=True,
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
    hasil_kue = core.lengkapi(editor_kue, S.varian, akun_nama[0], hari_ini(), harga_umkm_list=S.harga_umkm)
    _sinkronkan_perubahan_tab(hasil_kue, df_k, "Kue")

    if len(df_k):
        tot_k = int((df_k["qty"] * df_k["harga"]).sum())
        st.write(f"**Total Kue:** {int(df_k['qty'].sum())} item, {fmt_rp(tot_k)}")
        salah_k = df_k[df_k["cek"] != ""]
        if len(salah_k):
            st.warning(f"{len(salah_k)} baris Kue punya harga yang berbeda dari tabel harga. Periksa kolom Cek.")

        st.subheader("Ekspor Excel Kue")
        rentang_k = st.date_input(
            "Rentang tanggal Kue",
            value=(df_k["tgl"].min(), df_k["tgl"].max()),
            key=f"exp_kue_{bulan_pilih}_{S.ver}",
        )
        if isinstance(rentang_k, tuple) and len(rentang_k) == 2:
            dfx_k = df_k[(df_k["tgl"] >= rentang_k[0]) & (df_k["tgl"] <= rentang_k[1])]
            st.download_button(
                "Unduh Laporan_Kue.xlsx",
                core.build_xlsx(dfx_k, "Kue", S.varian, S.akun),
                "Laporan_Kue.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_kue_{S.ver}",
            )
        else:
            st.info("Pilih tanggal awal dan tanggal akhir untuk ekspor Kue.")

    with st.expander("Stok masuk (dari pesan 'stok baru ...' / Telegram)"):
        st.caption("Catatan stok baru disimpan terpisah dari transaksi penjualan agar tidak masuk ke pendapatan atau ekspor Excel jualan.")
        teks_stok_inp = st.text_area(
            "Tempel teks stok baru",
            placeholder="stok baru mangli 7 desember\nori 15\ncp 10\n...",
            height=130,
            key=f"stok_txt_{S.ver}",
        )
        if st.button("Simpan stok masuk", key=f"stok_btn_{S.ver}", disabled=not teks_stok_inp.strip()):
            rows_stok = core.parse_stok_teks(teks_stok_inp, S.varian, akun_nama[0], hari_ini(), sumber="Telegram/Teks")
            if rows_stok:
                S.df_stok = pd.concat([S.df_stok, pd.DataFrame(rows_stok)], ignore_index=True)
                S.ver += 1
                simpan()
                S.pesan = f"{len(rows_stok)} item stok masuk berhasil dicatat."
                st.rerun()
            else:
                st.warning("Tidak ada item & qty stok yang terbaca dari teks tersebut.")

        df_stok_tampil = core.lengkapi_stok(S.df_stok, S.varian, akun_nama[0], hari_ini())
        if len(df_stok_tampil):
            st.markdown("**Filter Stok Masuk**")
            sf1, sf2, sf3 = st.columns([1.4, 1.3, 1.3])

            opsi_lokasi = ["Semua Lokasi"] + sorted(
                {str(x).strip().upper() for x in df_stok_tampil["akun"].dropna() if str(x).strip()}
            )
            lokasi_pilih = sf1.selectbox("Lokasi / Akun", opsi_lokasi, key=f"stok_lok_{S.ver}")

            tgl_stok_series = pd.to_datetime(df_stok_tampil["tgl"], errors="coerce")
            tgl_valid = tgl_stok_series.dropna()
            min_t = tgl_valid.min().date() if len(tgl_valid) else hari_ini()
            max_t = tgl_valid.max().date() if len(tgl_valid) else hari_ini()

            mode_tgl_stok = sf2.selectbox("Filter tanggal", ["Semua Tanggal", "Rentang Tanggal"], key=f"stok_mode_tgl_{S.ver}")
            if mode_tgl_stok == "Rentang Tanggal":
                rentang_stok = sf3.date_input(
                    "Dari - Sampai",
                    value=(min_t, max_t),
                    min_value=min_t,
                    max_value=max_t,
                    key=f"stok_tgl_{S.ver}",
                )
            else:
                rentang_stok = None
                sf3.caption("Menampilkan semua tanggal stok")

            df_stok_filtered = df_stok_tampil.copy()
            if lokasi_pilih != "Semua Lokasi":
                df_stok_filtered = df_stok_filtered[df_stok_filtered["akun"] == lokasi_pilih]

            d_awal_s, d_akhir_s = None, None
            if mode_tgl_stok == "Rentang Tanggal" and isinstance(rentang_stok, tuple) and len(rentang_stok) == 2:
                d_awal_s, d_akhir_s = rentang_stok
                df_stok_filtered = df_stok_filtered[
                    (df_stok_filtered["tgl"] >= d_awal_s) & (df_stok_filtered["tgl"] <= d_akhir_s)
                ]

            df_stok_filtered = df_stok_filtered.reset_index(drop=True)
            total_qty_stok = int(df_stok_filtered["qty"].sum()) if len(df_stok_filtered) else 0
            qty_kue_stok = int(df_stok_filtered.loc[df_stok_filtered["laporan"] == "Kue", "qty"].sum()) if len(df_stok_filtered) else 0
            qty_umkm_stok = int(df_stok_filtered.loc[df_stok_filtered["laporan"] == "UMKM", "qty"].sum()) if len(df_stok_filtered) else 0

            st.caption(
                f"Menampilkan **{len(df_stok_filtered)} baris** — "
                f"Total Qty: **{total_qty_stok}** (Kue: **{qty_kue_stok}**, UMKM: **{qty_umkm_stok}**)"
            )

            df_stok_tabel = df_stok_filtered.copy()
            if len(df_stok_tabel):
                df_stok_tabel["tgl_str"] = pd.to_datetime(df_stok_tabel["tgl"], errors="coerce").dt.strftime("%d/%m/%Y")
                baris_total_stok = pd.DataFrame([{
                    "tgl_str": "TOTAL",
                    "akun": "-" if lokasi_pilih == "Semua Lokasi" else lokasi_pilih,
                    "produk": f"{len(df_stok_filtered)} item",
                    "qty": total_qty_stok,
                    "laporan": f"Kue:{qty_kue_stok} | UMKM:{qty_umkm_stok}",
                    "sumber": "-",
                }])
                df_stok_tampil_grid = pd.concat(
                    [df_stok_tabel[["tgl_str", "akun", "produk", "qty", "laporan", "sumber"]], baris_total_stok],
                    ignore_index=True,
                )
            else:
                df_stok_tampil_grid = pd.DataFrame(columns=["tgl_str", "akun", "produk", "qty", "laporan", "sumber"])

            st.dataframe(
                df_stok_tampil_grid,
                width="stretch",
                hide_index=True,
                column_config={
                    "tgl_str": "Tanggal",
                    "akun": "Lokasi / Akun",
                    "produk": "Produk",
                    "qty": st.column_config.NumberColumn("Qty Stok", format="%d"),
                    "laporan": "Laporan",
                    "sumber": "Sumber",
                },
            )

            st.markdown("**Reset / Hapus Stok Masuk**")
            cakupan_reset_stok = st.radio(
                "Pilih data stok yang ingin dihapus",
                ["Sesuai filter saat ini", "Semua data stok masuk"],
                horizontal=True,
                key=f"stok_rst_mode_{S.ver}",
            )
            if cakupan_reset_stok == "Sesuai filter saat ini":
                lok_target = None if lokasi_pilih == "Semua Lokasi" else [lokasi_pilih]
                dari_target = d_awal_s
                sampai_target = d_akhir_s
            else:
                lok_target = None
                dari_target = None
                sampai_target = None

            _, n_hapus_stok = core.hapus_stok(S.df_stok, dari=dari_target, sampai=sampai_target, lokasi=lok_target)
            yakin_stok = st.checkbox(
                f"Saya yakin ingin menghapus **{n_hapus_stok} baris** stok masuk",
                key=f"stok_rst_yakin_{S.ver}",
            )
            if st.button(
                "Reset / Hapus stok masuk",
                type="secondary",
                disabled=not (yakin_stok and n_hapus_stok > 0),
                key=f"stok_rst_btn_{S.ver}",
            ):
                S.df_stok, terhapus_stok = core.hapus_stok(
                    S.df_stok, dari=dari_target, sampai=sampai_target, lokasi=lok_target
                )
                S.ver += 1
                simpan()
                S.pesan = f"{terhapus_stok} baris stok masuk berhasil dihapus."
                st.rerun()
        else:
            st.caption("Belum ada data stok masuk tercatat.")

# ---------- tab 2b: transaksi & ekspor umkm (menu harga per akun/lokasi, tabel penjualan & rekap per lokasi) ----------
with t_umkm:
    df_u = df_umkm_aktif
    if bulan_pilih != "Semua Bulan":
        st.info(f"Menampilkan data UMKM bulan **{label_bulan(bulan_pilih)}**. Pilih **Semua Bulan** di filter atas untuk melihat seluruh bulan.")
    st.caption("Tab khusus **UMKM** (terpisah dari Kue). Atur **Harga Asli** & **Harga Jual** per produk dan akun/lokasi, "
               "lalu kelola **Tabel Penjualan UMKM** dan **Rekap per Akun / Lokasi**.")

    u_biaya_col1, u_biaya_col2 = st.columns([1.4, 2.6])
    biaya_extra_inp = u_biaya_col1.number_input(
        "Biaya / Ongkir UMKM tambahan (Rp)",
        min_value=0,
        step=5000,
        value=int(S.biaya_umkm),
        key=f"biaya_umkm_{S.ver}",
    )
    if int(biaya_extra_inp) != int(S.biaya_umkm):
        S.biaya_umkm = int(biaya_extra_inp)
        simpan()

    rk_u = core.ringkasan_umkm(df_u, biaya_tambahan=S.biaya_umkm)
    um1, um2, um3, um4 = st.columns(4)
    um1.metric("Pendapatan (Harga Jual)", fmt_rp(rk_u["omzet"]))
    um2.metric("Modal (Harga Asli)", fmt_rp(rk_u["modal_asli"]))
    um3.metric("Laba Kotor", fmt_rp(rk_u["laba_kotor"]))
    um4.metric("Laba Bersih", fmt_rp(rk_u["laba_bersih"]), delta=f"Biaya: {fmt_rp(rk_u['biaya'])}", delta_color="off")

    # 1. Tabel Menu Harga Asli & Harga Jual per Akun / Lokasi
    with st.expander("Tabel Menu Harga Asli & Harga Jual UMKM (per Akun / Lokasi)", expanded=True):
        st.caption("Isi **Harga Asli** dan **Harga Jual** untuk tiap produk & akun/lokasi (atau pilih **SEMUA** untuk berlaku di semua lokasi). "
                   "Klik **Terapkan menu harga ke penjualan UMKM** untuk menyesuaikan harga pada baris transaksi UMKM.")
        opsi_akun_menu = ["SEMUA"] + akun_nama
        df_menu_awal = pd.DataFrame(S.harga_umkm or [], columns=core.KOLOM_HARGA_UMKM)
        if not len(df_menu_awal):
            df_menu_awal = pd.DataFrame([{
                "produk": "",
                "akun": akun_nama[0],
                "harga_asli": 0,
                "harga_jual": 0,
            }])

        ed_menu_umkm = st.data_editor(
            df_menu_awal,
            key=f"ed_menu_umkm_{S.ver}",
            num_rows="dynamic",
            width="stretch",
            hide_index=True,
            column_config={
                "produk": st.column_config.TextColumn("Nama / Kode Produk"),
                "akun": st.column_config.SelectboxColumn("Akun / Lokasi", options=opsi_akun_menu),
                "harga_asli": st.column_config.NumberColumn("Harga Asli", min_value=0, step=500),
                "harga_jual": st.column_config.NumberColumn("Harga Jual", min_value=0, step=500),
            },
        )
        menu_bersih = [
            {
                "produk": str(r.produk or "").strip().upper(),
                "akun": str(r.akun or "SEMUA").strip().upper(),
                "harga_asli": core.to_int(r.harga_asli),
                "harga_jual": core.to_int(r.harga_jual),
            }
            for r in ed_menu_umkm.itertuples()
            if str(r.produk or "").strip()
        ]
        if menu_bersih != S.harga_umkm:
            S.harga_umkm = menu_bersih
            simpan()

        if st.button("Terapkan menu harga ke penjualan UMKM", key=f"apply_menu_umkm_{S.ver}"):
            df_terbaru, jml_ubah = core.terapkan_menu_harga_ke_umkm(S.df, S.harga_umkm, S.varian)
            S.df = df_terbaru
            S.ver += 1
            simpan()
            S.pesan = f"Menu harga UMKM diterapkan ({jml_ubah} nilai harga/harga asli diperbarui)."
            st.rerun()

    # 2. Tabel Penjualan UMKM
    st.subheader("Tabel Penjualan UMKM")
    editor_umkm = st.data_editor(
        df_u,
        key=f"ed_umkm_{S.ver}_{bulan_pilih}",
        num_rows="dynamic",
        width="stretch",
        hide_index=True,
        column_order=["status", "tgl", "akun", "produk", "qty", "harga_asli", "harga", "biaya", "laporan", "cek"],
        disabled=["status", "cek"],
        column_config={
            "status": "Status",
            "tgl": st.column_config.DateColumn("Tanggal", format="DD/MM/YYYY"),
            "akun": st.column_config.SelectboxColumn("Akun / Lokasi", options=akun_nama),
            "produk": "Produk",
            "qty": st.column_config.NumberColumn("Qty", min_value=0, step=1),
            "harga_asli": st.column_config.NumberColumn("Harga asli", min_value=0, step=500),
            "harga": st.column_config.NumberColumn("Harga jual", min_value=0, step=500),
            "biaya": st.column_config.NumberColumn("Biaya baris", min_value=0, step=500),
            "laporan": st.column_config.SelectboxColumn("Laporan", options=["UMKM", "Kue"]),
            "cek": "Cek",
        },
    )
    hasil_umkm = core.lengkapi(editor_umkm, S.varian, akun_nama[0], hari_ini(), harga_umkm_list=S.harga_umkm)
    _sinkronkan_perubahan_tab(hasil_umkm, df_u, "UMKM")

    # 3. Rekap Penjualan UMKM per Akun / Lokasi (mirip gaya rekap Kue per akun/lokasi)
    if len(df_u):
        st.subheader("Rekap Penjualan UMKM per Akun / Lokasi")
        rekap_rows = []
        akun_terpakai = sorted({str(x).strip().upper() for x in df_u["akun"].dropna() if str(x).strip()})
        for ak in akun_terpakai:
            sub_ak = df_u[df_u["akun"].astype(str).str.strip().str.upper() == ak]
            r_ak = core.ringkasan_umkm(sub_ak)
            rekap_rows.append({
                "Akun / Lokasi": ak,
                "Qty": r_ak["qty"],
                "Harga Asli (Modal)": r_ak["modal_asli"],
                "Pendapatan (Harga Jual)": r_ak["omzet"],
                "Laba Kotor": r_ak["laba_kotor"],
                "Biaya Baris": r_ak["biaya"],
                "Laba Bersih (sblm biaya extra)": r_ak["laba_bersih"],
            })
        rekap_rows.append({
            "Akun / Lokasi": "TOTAL",
            "Qty": rk_u["qty"],
            "Harga Asli (Modal)": rk_u["modal_asli"],
            "Pendapatan (Harga Jual)": rk_u["omzet"],
            "Laba Kotor": rk_u["laba_kotor"],
            "Biaya Baris": rk_u["biaya"],
            "Laba Bersih (sblm biaya extra)": rk_u["laba_kotor"] - rk_u["biaya"],
        })
        st.dataframe(
            pd.DataFrame(rekap_rows),
            width="stretch",
            hide_index=True,
            column_config={
                "Qty": st.column_config.NumberColumn(format="%d"),
                "Harga Asli (Modal)": st.column_config.NumberColumn(format="Rp %d"),
                "Pendapatan (Harga Jual)": st.column_config.NumberColumn(format="Rp %d"),
                "Laba Kotor": st.column_config.NumberColumn(format="Rp %d"),
                "Biaya Baris": st.column_config.NumberColumn(format="Rp %d"),
                "Laba Bersih (sblm biaya extra)": st.column_config.NumberColumn(format="Rp %d"),
            },
        )

        st.subheader("Ekspor Excel UMKM")
        st.caption("File Excel UMKM menyertakan kolom Harga Asli, Harga Jual, Laba Kotor, Biaya/Ongkir, Laba Bersih, serta rekap per daerah & tanggal.")
        rentang_u = st.date_input(
            "Rentang tanggal UMKM",
            value=(df_u["tgl"].min(), df_u["tgl"].max()),
            key=f"exp_umkm_{bulan_pilih}_{S.ver}",
        )
        if isinstance(rentang_u, tuple) and len(rentang_u) == 2:
            dfx_u = df_u[(df_u["tgl"] >= rentang_u[0]) & (df_u["tgl"] <= rentang_u[1])]
            st.download_button(
                "Unduh Laporan_UMKM.xlsx",
                core.build_xlsx(dfx_u, "UMKM", S.varian, S.akun),
                "Laporan_UMKM.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_umkm_{S.ver}",
            )
        else:
            st.info("Pilih tanggal awal dan tanggal akhir untuk ekspor UMKM.")

# ---------- tab 3: pengaturan & utilitas data ----------
with t3:
    with st.expander("Produk yang belum dikenal (cek salah tulis atau beda singkatan)", expanded=False):
        belum = core.nama_belum_dikenal(df_lengkap, S.varian)
        if not belum:
            st.caption("Semua nama produk sudah ada di tabel singkatan.")
        else:
            st.caption("Kalau dua nama sebenarnya produk yang sama (misalnya CP dan CHP), jadikan salah satunya alias supaya tidak terpisah di Excel.")
        nama_v = [v["nama"] for v in S.varian]
        for i, (nm, n, lap) in enumerate(belum[:15]):
            k1, k2, k3 = st.columns([2, 3, 2])
            k1.write(f"**{nm}** ({n} baris, {lap})")
            tujuan = k2.selectbox("Sama dengan", ["(biarkan)"] + nama_v, key=f"al{i}_{S.ver}",
                                  label_visibility="collapsed")
            if k3.button("Jadikan alias", key=f"alb{i}_{S.ver}", disabled=tujuan == "(biarkan)"):
                S.df, S.varian, jml = core.ubah_alias(S.df, S.varian, nm, tujuan)
                S.ver += 1
                simpan()
                S.pesan = f"{nm} sekarang dibaca sebagai {tujuan} ({jml} baris diperbarui)."
                st.rerun()

    with st.expander("Hapus data per tanggal", expanded=False):
        if len(df_lengkap):
            h1, h2 = st.columns(2)
            d_dari = h1.date_input("Dari tanggal", value=df_lengkap["tgl"].min(), key=f"hd{S.ver}")
            d_sampai = h2.date_input("Sampai tanggal", value=df_lengkap["tgl"].max(), key=f"hs{S.ver}")
            pilih_akun = st.multiselect("Akun", akun_nama, default=akun_nama, key=f"ha{S.ver}")
            ulang = st.checkbox("Foto yang sama boleh dibaca ulang", value=True, key=f"hu{S.ver}")
            n_hapus = core.hitung_hapus(df_lengkap, d_dari, d_sampai, pilih_akun)
            st.write(f"Akan menghapus **{n_hapus} baris**.")
            yakin = st.checkbox("Saya yakin", key=f"hy{S.ver}")
            if st.button("Hapus data tanggal ini", disabled=not (yakin and n_hapus), key=f"hb{S.ver}"):
                S.df, S.hashes, n = core.hapus_tanggal(S.df, S.hashes, d_dari, d_sampai, pilih_akun, ulang)
                S.ver += 1
                simpan()
                S.pesan = f"{n} baris dihapus."
                st.rerun()
        else:
            st.caption("Belum ada data.")

    with st.expander("Kembalikan baris ke hasil bacaan awal", expanded=False):
        ocr_idx = [i for i, r in df_lengkap.iterrows() if r["status"] == "Diedit manual"]
        if ocr_idx:
            pilih = st.selectbox("Baris yang diedit", ocr_idx,
                                 format_func=lambda i: f"#{i + 1} {df_lengkap.loc[i, 'produk']} ({df_lengkap.loc[i, 'tgl']})")
            if st.button("Kembalikan baris ini"):
                S.df = core.kembalikan(df_lengkap, pilih)
                S.ver += 1
                simpan()
                st.rerun()
        else:
            st.caption("Belum ada baris hasil foto yang diedit.")

    st.subheader("Tabel singkatan dan harga")
    st.caption("Kode di nota diubah otomatis ke nama varian. Untuk UMKM, Anda juga bisa mengatur harga per akun/lokasi di tab Transaksi & Ekspor UMKM. "
               "Item yang tidak ada di tabel ini masuk UMKM, kecuali namanya mengandung LKP atau totebag.")
    v = st.data_editor(
        pd.DataFrame(S.varian, columns=["kode", "nama", "harga", "harga_asli", "laporan"]),
        key="vt",
        num_rows="dynamic",
        width="stretch",
        hide_index=True,
        column_config={
            "laporan": st.column_config.SelectboxColumn("laporan", options=["Kue", "UMKM"]),
            "harga": st.column_config.NumberColumn("harga jual", min_value=0, step=500),
            "harga_asli": st.column_config.NumberColumn("harga asli", min_value=0, step=500),
        },
    )
    varian_baru = [
        {
            "kode": str(r.kode or "").strip().upper(),
            "nama": str(r.nama or "").strip().upper(),
            "harga": core.to_int(r.harga),
            "harga_asli": core.to_int(r.harga_asli),
            "laporan": r.laporan if r.laporan in ("Kue", "UMKM") else "Kue",
        }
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
    cad = json.dumps(
        core.ke_dict(
            S.df, S.akun, S.varian, S.hashes,
            df_stok=S.df_stok, biaya_umkm=S.biaya_umkm, harga_umkm=S.harga_umkm,
        ),
        ensure_ascii=False,
    )
    st.download_button("Unduh cadangan (.json)", cad, "cadangan-laporan.json", "application/json")
    up = st.file_uploader("Pulihkan dari cadangan", type=["json"], key="rs")
    if up is not None and st.button("Ganti semua data dengan cadangan ini"):
        try:
            s = core.dari_dict(json.loads(up.getvalue().decode("utf-8")))
            S.df = s["df"]
            S.df_stok = s.get("stok", core.kosong_stok())
            S.akun, S.varian, S.hashes = s["akun"], s["varian"], s["hashes"]
            S.biaya_umkm = s.get("biaya_umkm", 0)
            S.harga_umkm = s.get("harga_umkm", [])
            S.ver += 1
            simpan()
            st.rerun()
        except Exception:
            st.error("File cadangan tidak valid.")