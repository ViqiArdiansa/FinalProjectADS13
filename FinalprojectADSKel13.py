# -*- coding: utf-8 -*-
"""
FINAL PROJECT ADS - KELOMPOK 13
Dashboard Interaktif: Analisis Rating Destinasi Wisata Indonesia
(Bali, Malang, Yogyakarta - data TripAdvisor)

Cara menjalankan:
    pip install -r FPADS.txt
    streamlit run FinalprojectADSKel13.py

Data dapat dimuat dengan dua cara:
    1. Unggah file Excel lewat halaman "Data & Unggah" (9 tabel mentah, atau file
       hasil ekspor 'Hasil_Analisis_FPADS_2026.xlsx').
    2. Letakkan file .xlsx di folder 'data/' di samping file ini (dimuat otomatis).
"""

import io
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots
from scipy.stats import kruskal, spearmanr

try:
    import scikit_posthocs as sp

    HAS_POSTHOC = True
except Exception:  # pragma: no cover
    HAS_POSTHOC = False

# =============================================================================
# KONFIGURASI HALAMAN & TEMA
# =============================================================================
st.set_page_config(
    page_title="Final Project ADS - Kelompok 13",
    page_icon="🌴",
    layout="wide",
    initial_sidebar_state="expanded",
)

TEAL, TEAL_D, SKY, CORAL, INDIGO, SAND = (
    "#14B8A6", "#0F766E", "#0EA5E9", "#F97316", "#6366F1", "#F59E0B",
)
PALETTE = [TEAL, CORAL, SKY, INDIGO, SAND, "#EC4899", "#84CC16", "#8B5CF6",
           "#06B6D4", "#EF4444", "#10B981", "#F43F5E", "#3B82F6", "#A855F7",
           "#22C55E", "#EAB308", "#64748B"]
SCALE_TEAL = ["#ECFEFF", "#99F6E4", "#14B8A6", "#0F766E", "#134E4A"]
SCALE_CORAL = ["#FFF7ED", "#FDBA74", "#F97316", "#C2410C", "#7C2D12"]

NAMA_BULAN = {1: "Januari", 2: "Februari", 3: "Maret", 4: "April", 5: "Mei",
              6: "Juni", 7: "Juli", 8: "Agustus", 9: "September",
              10: "Oktober", 11: "November", 12: "Desember"}

CSS = """
<style>
.block-container {padding-top: 1.6rem; padding-bottom: 3rem; max-width: 1280px;}
.hero {
    background: linear-gradient(125deg, #0F766E 0%, #0EA5E9 52%, #6366F1 100%);
    border-radius: 24px; padding: 2.4rem 2.6rem; color: #fff;
    box-shadow: 0 18px 40px -18px rgba(14,165,233,.55); margin-bottom: 1.2rem;
    position: relative; overflow: hidden;
}
.hero:after {content: "🌴"; position: absolute; right: 28px; top: 4px;
    font-size: 8.5rem; opacity: .16;}
.hero h1 {color:#fff; font-size: 2.3rem; margin: 0 0 .35rem 0; line-height: 1.15;}
.hero p {color: rgba(255,255,255,.92); font-size: 1.05rem; margin: 0; max-width: 780px;}
.chip {display:inline-block; padding: .22rem .75rem; margin: .7rem .4rem 0 0;
    border-radius: 999px; background: rgba(255,255,255,.18);
    border: 1px solid rgba(255,255,255,.35); font-size: .82rem; color:#fff;}
.kpi {border-radius: 18px; padding: 1rem 1.2rem; border: 1px solid rgba(20,184,166,.38);
    background: linear-gradient(160deg, rgba(20,184,166,.13), rgba(14,165,233,.07));}
.kpi .v {font-size: 1.85rem; font-weight: 800; line-height: 1.2; color: #0F766E;}
.kpi .l {font-size: .78rem; letter-spacing: .06em; text-transform: uppercase; opacity: .72;}
.kpi .s {font-size: .8rem; opacity: .65; margin-top: .15rem;}
.kpi.warm {border-color: rgba(249,115,22,.4);
    background: linear-gradient(160deg, rgba(249,115,22,.13), rgba(245,158,11,.07));}
.kpi.warm .v {color: #EA580C;}
.insight {border-left: 5px solid #F97316; background: rgba(249,115,22,.09);
    padding: .85rem 1.1rem; border-radius: 0 14px 14px 0; margin: .6rem 0 1rem 0;}
.insight b.t {color: #EA580C;}
.note {border-left: 5px solid #0EA5E9; background: rgba(14,165,233,.09);
    padding: .85rem 1.1rem; border-radius: 0 14px 14px 0; margin: .6rem 0 1rem 0;}
.warnbox {border-left: 5px solid #EF4444; background: rgba(239,68,68,.08);
    padding: .85rem 1.1rem; border-radius: 0 14px 14px 0; margin: .6rem 0 1rem 0;}
.step {border-radius: 18px; padding: 1rem 1.1rem; height: 100%;
    border: 1px solid rgba(99,102,241,.3); background: rgba(99,102,241,.07);}
.step .n {display:inline-block; width: 30px; height: 30px; line-height: 30px;
    text-align:center; border-radius: 50%; background: #6366F1; color:#fff;
    font-weight: 700; margin-bottom: .45rem;}
.step h4 {margin: 0 0 .25rem 0; font-size: 1rem;}
.step p {margin: 0; font-size: .86rem; opacity: .82;}
.sec-title {font-size: 1.55rem; font-weight: 800; margin: .2rem 0 .1rem 0;}
.sec-sub {opacity: .7; margin-bottom: 1rem;}
.ok {color:#10B981; font-weight:700;} .bad {color:#EF4444; font-weight:700;}
section[data-testid="stSidebar"] .stRadio label {padding: .15rem 0;}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# =============================================================================
# FUNGSI BANTU TAMPILAN
# =============================================================================
def idn(x, d=2):
    """Format angka gaya Indonesia (titik ribuan, koma desimal)."""
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "-"
    s = f"{x:,.{d}f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def fmt_p(p):
    if p is None or np.isnan(p):
        return "-"
    return "< 0,001" if p < 0.001 else idn(p, 4)


def section(title, sub=""):
    st.markdown(f'<div class="sec-title">{title}</div>'
                f'<div class="sec-sub">{sub}</div>', unsafe_allow_html=True)


def kpi(col, label, value, sub="", warm=False):
    col.markdown(
        f'<div class="kpi {"warm" if warm else ""}"><div class="l">{label}</div>'
        f'<div class="v">{value}</div><div class="s">{sub}</div></div>',
        unsafe_allow_html=True)


def insight(text, title="Temuan"):
    st.markdown(f'<div class="insight"><b class="t">💡 {title}.</b> {text}</div>',
                unsafe_allow_html=True)


def note(text, title="Catatan"):
    st.markdown(f'<div class="note"><b>ℹ️ {title}.</b> {text}</div>',
                unsafe_allow_html=True)


def warn(text, title="Perhatian"):
    st.markdown(f'<div class="warnbox"><b>⚠️ {title}.</b> {text}</div>',
                unsafe_allow_html=True)


def style(fig, h=430, legend=True):
    fig.update_layout(
        height=h, margin=dict(l=10, r=10, t=55, b=10),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, Segoe UI, sans-serif", size=13),
        title=dict(font=dict(size=16)), showlegend=legend,
        hoverlabel=dict(font_size=13),
    )
    fig.update_xaxes(gridcolor="rgba(128,128,128,.18)", zeroline=False)
    fig.update_yaxes(gridcolor="rgba(128,128,128,.18)", zeroline=False)
    return fig


def show(fig, **kw):
    st.plotly_chart(fig, **kw)


def csv_button(df, name, label="⬇️ Unduh CSV", key=None):
    st.download_button(label, df.to_csv(index=False).encode("utf-8-sig"),
                       file_name=name, mime="text/csv", key=key)


# =============================================================================
# PEMUATAN DATA
# =============================================================================
TABLE_INFO = {
    "transaction": ("Transaction", "Transaksi kunjungan & rating", "TransactionId"),
    "user": ("User", "Profil asal wisatawan", "UserId"),
    "item": ("Item", "Daftar destinasi wisata", "AttractionId"),
    "type": ("Types", "Jenis destinasi", "AttractionTypeId"),
    "mode": ("VisitingMode", "Mode kunjungan", "VisitModeId"),
    "city": ("Cities", "Referensi kota", "CityId"),
    "country": ("Countries", "Referensi negara", "CountryId"),
    "region": ("Regions", "Referensi wilayah", "RegionId"),
    "continent": ("Continents", "Referensi benua", "ContenentId"),
}

FK_CHECKS = {
    "Transaction → User": ("transaction", "UserId", "user", "UserId"),
    "Transaction → Item": ("transaction", "AttractionId", "item", "AttractionId"),
    "Transaction → Mode": ("transaction", "VisitMode", "mode", "VisitModeId"),
    "User → City": ("user", "CityId", "city", "CityId"),
    "User → Country": ("user", "CountryId", "country", "CountryId"),
    "User → Region": ("user", "RegionId", "region", "RegionId"),
    "User → Continent": ("user", "ContenentId", "continent", "ContenentId"),
    "Item → Type": ("item", "AttractionTypeId", "type", "AttractionTypeId"),
    "Item → City": ("item", "AttractionCityId", "city", "CityId"),
    "Country → Region": ("country", "RegionId", "region", "RegionId"),
    "Region → Continent": ("region", "ContentId", "continent", "ContenentId"),
}


MASTER_COLS = {"TransactionId", "UserId", "AttractionId", "Rating",
               "AttractionType", "Country", "Contenent"}


def is_master(df):
    """Mengenali master dataset (hasil gabungan 9 tabel) dari kolomnya."""
    return MASTER_COLS <= set(df.columns)


def classify(df):
    """Mengenali jenis tabel dari kolomnya (tidak bergantung pada nama file)."""
    c = set(df.columns)
    if {"TransactionId", "UserId", "AttractionId"} <= c:
        return "transaction"
    if {"AttractionId", "AttractionTypeId", "AttractionCityId"} <= c:
        return "item"
    if {"AttractionTypeId", "AttractionType"} <= c and "AttractionId" not in c:
        return "type"
    if {"VisitModeId", "VisitMode"} <= c:
        return "mode"
    if {"UserId", "ContenentId", "CountryId"} <= c:
        return "user"
    if {"ContenentId", "Contenent"} <= c and "UserId" not in c:
        return "continent"
    if {"RegionId", "ContentId"} <= c:
        return "region"
    if {"CountryId", "Country", "RegionId"} <= c and "UserId" not in c:
        return "country"
    if {"CityId", "CityName", "CountryId"} <= c:
        return "city"
    return None


def read_sources(sources):
    """sources: list of (nama_file, bytes). Mengembalikan (tabel_mentah, master_hasil, log)."""
    tables, master_ready, log = {}, None, []
    for name, content in sources:
        ext = Path(name).suffix.lower()
        try:
            if ext in (".xlsx", ".xlsm", ".xls"):
                sheets = pd.read_excel(io.BytesIO(content), sheet_name=None)
            elif ext == ".csv":
                sheets = {"csv": pd.read_csv(io.BytesIO(content))}
            else:
                log.append(f"⏭️ {name}: format dilewati")
                continue
        except Exception as e:  # noqa: BLE001
            log.append(f"❌ {name}: gagal dibaca ({e})")
            continue
        for sh, df in sheets.items():
            df.columns = [str(c).strip() for c in df.columns]
            if sh == "Master_Dataset" or is_master(df):
                master_ready = df
                log.append(f"✅ {name} › {sh}: master dataset siap pakai ({len(df):,} baris)")
                continue
            kind = classify(df)
            if kind and kind not in tables:
                tables[kind] = df
                log.append(f"✅ {name} › {sh}: dikenali sebagai tabel **{TABLE_INFO[kind][0]}** ({len(df):,} baris)")
            elif kind:
                log.append(f"⚠️ {name} › {sh}: tabel {TABLE_INFO[kind][0]} sudah ada, diabaikan")
    return tables, master_ready, log


def build_master(t):
    """Menggabungkan sembilan tabel menjadi master dataset (replikasi alur notebook)."""
    m = t["transaction"].merge(t["user"], on="UserId", how="left")
    m = m.merge(t["item"], on="AttractionId", how="left")
    m = m.merge(t["mode"], left_on="VisitMode", right_on="VisitModeId", how="left")
    m = m.merge(t["type"], on="AttractionTypeId", how="left")
    user_city = t["city"].rename(columns={"CityId": "UserCityId", "CityName": "UserCityName",
                                          "CountryId": "UserCityCountryId"})
    m = m.merge(user_city, left_on="CityId", right_on="UserCityId", how="left")
    ctry = t["country"].rename(columns={"RegionId": "CountryRegionId"})
    m = m.merge(ctry, on="CountryId", how="left")
    reg = t["region"].rename(columns={"RegionId": "UserRegionId", "ContentId": "RegionContinentId"})
    m = m.merge(reg, left_on="RegionId", right_on="UserRegionId", how="left")
    m = m.merge(t["continent"], on="ContenentId", how="left")
    att_city = t["city"].rename(columns={"CityId": "AttractionCityId", "CityName": "AttractionCityName",
                                         "CountryId": "AttractionCityCountryId"})
    m = m.merge(att_city, on="AttractionCityId", how="left")
    return m


def make_analysis(master):
    cols = ["UserId", "Rating", "AttractionType", "VisitMode_y", "Country", "Contenent"]
    cols = [c for c in cols if c in master.columns]
    a = master[cols].copy().rename(columns={"VisitMode_y": "VisitMode"})
    a["Rating"] = pd.to_numeric(a["Rating"], errors="coerce")
    return a


def set_data(tables, master_ready):
    st.session_state["tables"] = tables
    if master_ready is not None:
        master = master_ready
    else:
        master = build_master(tables)
    st.session_state["master"] = master
    st.session_state["analysis"] = make_analysis(master)
    st.session_state["sig"] = f"{master.shape}-{int(pd.to_numeric(master['Rating'], errors='coerce').fillna(0).sum())}"


def try_autoload():
    """Memuat otomatis file dari folder data/ bila tersedia."""
    if "master" in st.session_state:
        return
    folder = Path(__file__).resolve().parent / "data"
    if not folder.exists():
        return
    files = sorted(p for p in folder.iterdir() if p.suffix.lower() in (".xlsx", ".xlsm", ".csv"))
    if not files:
        return
    tables, master_ready, log = read_sources([(p.name, p.read_bytes()) for p in files])
    if master_ready is not None or len(tables) == len(TABLE_INFO):
        set_data(tables, master_ready)
        st.session_state["source"] = f"Folder data/ ({len(files)} file)"
        st.session_state["log"] = log


def require_data():
    if "master" not in st.session_state:
        st.markdown(
            '<div class="warnbox"><b>Data belum dimuat.</b> Buka halaman '
            '<b>📂 Data &amp; Unggah</b> pada menu di sebelah kiri, lalu unggah sembilan '
            'file Excel (atau file hasil ekspor <i>Hasil_Analisis_FPADS_2026.xlsx</i>).</div>',
            unsafe_allow_html=True)
        st.stop()


# =============================================================================
# FUNGSI ANALISIS (DI-CACHE)
# =============================================================================
@st.cache_data(show_spinner=False)
def f_desc(sig, _a):
    d = (_a.groupby("AttractionType")["Rating"]
         .agg(Jumlah="count", Mean="mean", Median="median", Std="std", Minimum="min", Maksimum="max")
         .reset_index().sort_values("Mean", ascending=False))
    return d


@st.cache_data(show_spinner=False)
def f_kw(sig, _a, seed=None):
    """Kruskal-Wallis. seed=None -> seluruh transaksi; seed=int -> 1 transaksi/pengguna."""
    data = _a if seed is None else sample_users(sig, _a, seed)
    groups = [g["Rating"].dropna().values for _, g in data.groupby("AttractionType")]
    H, p = kruskal(*groups)
    n, k = len(data), len(groups)
    eps = (H - k + 1) / (n - k)
    return dict(H=float(H), p=float(p), n=n, k=k, eps=float(eps))


@st.cache_data(show_spinner=False)
def sample_users(sig, _a, seed):
    return (_a.groupby("UserId", group_keys=False).sample(n=1, random_state=int(seed))
            .reset_index(drop=True))


@st.cache_data(show_spinner=False)
def f_dunn(sig, _a, seed, method):
    ul = sample_users(sig, _a, seed)
    mat = sp.posthoc_dunn(ul, val_col="Rating", group_col="AttractionType", p_adjust=method)
    ul = ul.assign(Rank=ul["Rating"].rank(method="average"))
    rs = (ul.groupby("AttractionType")
          .agg(Jumlah=("Rating", "count"), Mean_Rating=("Rating", "mean"),
               Median_Rating=("Rating", "median"), Mean_Rank=("Rank", "mean"))
          .sort_values("Mean_Rank", ascending=False).reset_index())
    rs.insert(0, "Peringkat", range(1, len(rs) + 1))
    rank = rs.set_index("AttractionType")["Mean_Rank"]
    cats = list(mat.index)
    rows = []
    for i in range(len(cats)):
        for j in range(i + 1, len(cats)):
            c1, c2 = cats[i], cats[j]
            rows.append(dict(Kategori_1=c1, Kategori_2=c2, P_Adjusted=float(mat.loc[c1, c2]),
                             Mean_Rank_1=rank[c1], Mean_Rank_2=rank[c2]))
    pairs = pd.DataFrame(rows)
    pairs["Lebih_Tinggi"] = np.where(pairs["Mean_Rank_1"] > pairs["Mean_Rank_2"],
                                     pairs["Kategori_1"], pairs["Kategori_2"])
    pairs["Selisih_Mean_Rank"] = (pairs["Mean_Rank_1"] - pairs["Mean_Rank_2"]).abs()
    return mat, rs, pairs


@st.cache_data(show_spinner=False)
def f_sens(sig, _a, seeds):
    rows = []
    for s in seeds:
        r = f_kw(sig, _a, s)
        rows.append(dict(Random_Seed=s, Jumlah_Observasi=r["n"], H_Statistic=r["H"],
                         P_Value=r["p"], Epsilon_Squared=r["eps"],
                         Keputusan="Tolak H0" if r["p"] < 0.05 else "Gagal Tolak H0"))
    return pd.DataFrame(rows)


@st.cache_data(show_spinner=False)
def f_ts(sig, _m):
    cols = ["VisitYear", "VisitMonth", "Rating", "AttractionType"]
    ts = _m[cols].copy()
    for c in ["VisitYear", "VisitMonth", "Rating"]:
        ts[c] = pd.to_numeric(ts[c], errors="coerce")
    ts = ts.dropna(subset=["VisitYear", "VisitMonth", "Rating"])
    ts["Tanggal"] = pd.to_datetime(dict(year=ts["VisitYear"].astype(int),
                                        month=ts["VisitMonth"].astype(int), day=1), errors="coerce")
    return ts.dropna(subset=["Tanggal"])


def eps_label(e):
    if e < 0.01:
        return "dapat diabaikan"
    if e < 0.04:
        return "lemah"
    if e < 0.16:
        return "sedang"
    if e < 0.36:
        return "relatif kuat"
    return "kuat"


# =============================================================================
# HALAMAN: BERANDA
# =============================================================================
def page_home():
    st.markdown(
        """
        <div class="hero">
          <h1>Apakah Jenis Destinasi Menentukan Rating Wisatawan?</h1>
          <p>Dashboard interaktif Final Project ADS yang membedah 52 ribuan transaksi wisata
          di Bali, Malang, dan Yogyakarta: mulai dari pembersihan data, eksplorasi, tren
          waktu, hingga uji statistik non-parametrik Kruskal-Wallis dan uji lanjut Dunn.</p>
          <span class="chip">🎓 Kelompok 13</span><span class="chip">📊 Statistika Non-Parametrik</span>
          <span class="chip">🧳 Data TripAdvisor</span><span class="chip">🧪 Kruskal-Wallis · Dunn · Spearman</span>
        </div>
        """, unsafe_allow_html=True)

    if "master" in st.session_state:
        a, m = st.session_state["analysis"], st.session_state["master"]
        c = st.columns(4)
        kpi(c[0], "Total transaksi", idn(len(m), 0), "baris pada master dataset")
        kpi(c[1], "Pengguna unik", idn(a["UserId"].nunique(), 0), "wisatawan teridentifikasi")
        kpi(c[2], "Jenis destinasi", idn(a["AttractionType"].nunique(), 0), "kategori atraksi", warm=True)
        kpi(c[3], "Rata-rata rating", idn(a["Rating"].mean(), 3), "skala ordinal 1 - 5", warm=True)
        st.write("")
    else:
        note("Mulailah dari halaman <b>📂 Data &amp; Unggah</b> untuk memuat dataset. "
             "Setelah data siap, seluruh grafik dan hasil uji pada dashboard ini dihitung otomatis.",
             "Mulai di sini")

    left, right = st.columns([1.15, 1])
    with left:
        st.markdown("### 🎯 Pertanyaan penelitian")
        st.markdown(
            "1. Apakah **distribusi rating** yang diberikan wisatawan **berbeda** antarjenis destinasi?\n"
            "2. Pasangan jenis destinasi mana yang berbeda, dan **mana yang cenderung dinilai lebih tinggi**?\n"
            "3. Apakah kesimpulan tetap **stabil** setelah masalah *transaksi berulang* dikendalikan?\n"
            "4. Bagaimana **tren dan pola musiman** rating dari waktu ke waktu?")
        st.markdown("### 🧮 Hipotesis")
        st.latex(r"H_0:\ F_1(x)=F_2(x)=\dots=F_k(x)\quad(\text{distribusi rating sama di semua jenis destinasi})")
        st.latex(r"H_1:\ \text{minimal satu jenis destinasi berbeda distribusi ratingnya}")
    with right:
        st.markdown("### 🗂️ Tentang dataset")
        st.markdown(
            "Dataset memuat riwayat pengalaman wisata yang dihimpun dari **TripAdvisor** untuk tiga "
            "lokasi populer di Indonesia (**Bali, Malang, Yogyakarta**), dikumpulkan lewat *crawling*, "
            "dibersihkan, lalu dinormalisasi menjadi **sembilan tabel relasional**: "
            "User, Item, Transaction, Continent, Region, Country, City, Mode, dan Type.")
        st.markdown("**Mengapa non-parametrik?** Rating berskala **ordinal (1 - 5)** dan sangat menceng ke kanan, "
                    "sehingga asumsi normalitas ANOVA tidak layak. Kruskal-Wallis membandingkan *peringkat*, bukan rata-rata.")

    st.markdown("### 🧭 Alur analisis")
    steps = [
        ("1", "Data & Integritas", "Validasi primary key, foreign key, dan gabungkan 9 tabel menjadi master dataset."),
        ("2", "Eksplorasi", "Distribusi tahun, bulan, jenis destinasi, negara asal, benua, dan rating."),
        ("3", "Tren Waktu", "Pola bulanan, tahunan, musiman, serta tren per jenis atraksi."),
        ("4", "Uji Statistik", "Kruskal-Wallis, ukuran efek ε², uji lanjut Dunn-Bonferroni, mean rank."),
        ("5", "Kestabilan", "Sampel 1 transaksi per pengguna diulang dengan banyak random seed."),
        ("6", "Rekomendasi", "Ringkasan temuan, keterbatasan, dan saran bagi pengelola wisata."),
    ]
    cols = st.columns(6)
    for col, (n, t, d) in zip(cols, steps):
        col.markdown(f'<div class="step"><div class="n">{n}</div><h4>{t}</h4><p>{d}</p></div>',
                     unsafe_allow_html=True)

    if "master" in st.session_state:
        st.markdown("### ✨ Sekilas: popularitas vs kualitas")
        d = f_desc(st.session_state["sig"], st.session_state["analysis"])
        fig = px.scatter(d, x="Jumlah", y="Mean", size="Jumlah", color="Mean", text="AttractionType",
                         log_x=True, size_max=55, color_continuous_scale=SCALE_TEAL[1:],
                         labels={"Jumlah": "Jumlah transaksi (skala log)", "Mean": "Rata-rata rating"})
        fig.update_traces(textposition="top center", textfont_size=10)
        fig.update_layout(coloraxis_showscale=False)
        fig.update_yaxes(range=[max(1, d["Mean"].min() - 0.4), 5])
        show(style(fig, 520, False))
        insight("Posisi kanan-atas berarti destinasi ramai sekaligus dinilai tinggi. Gelembung besar di sisi bawah "
                "menandakan destinasi populer yang pengalamannya belum memuaskan, kandidat utama untuk evaluasi layanan.",
                "Cara membaca")


# =============================================================================
# HALAMAN: DATA & UNGGAH
# =============================================================================
def page_data():
    section("📂 Data & Unggah", "Muat sembilan tabel mentah, atau file hasil ekspor analisis.")
    up = st.file_uploader("Seret & lepas file Excel / CSV di sini (boleh banyak file sekaligus)",
                          type=["xlsx", "xlsm", "xls", "csv"], accept_multiple_files=True)
    c1, c2 = st.columns([1, 1])
    with c1:
        go_btn = st.button("🚀 Proses file yang diunggah", type="primary", disabled=not up, width="stretch")
    with c2:
        if st.button("♻️ Reset data", width="stretch"):
            for k in ["tables", "master", "analysis", "sig", "source", "log"]:
                st.session_state.pop(k, None)
            st.cache_data.clear()
            st.rerun()

    if go_btn and up:
        with st.spinner("Membaca dan menggabungkan tabel..."):
            tables, master_ready, log = read_sources([(f.name, f.getvalue()) for f in up])
            st.session_state["log"] = log
            if master_ready is None and len(tables) < len(TABLE_INFO):
                hilang = [TABLE_INFO[k][0] for k in TABLE_INFO if k not in tables]
                st.session_state["tables"] = tables
                warn("Tabel belum lengkap. Masih kurang: <b>" + ", ".join(hilang) + "</b>.")
            else:
                set_data(tables, master_ready)
                st.session_state["source"] = f"Unggahan ({len(up)} file)"
                st.cache_data.clear()
                st.success("Data berhasil dimuat. Silakan buka halaman analisis di menu kiri. 🎉")

    if "log" in st.session_state:
        with st.expander("📜 Log pembacaan file", expanded=False):
            for line in st.session_state["log"]:
                st.markdown("- " + line)

    st.markdown("### ✅ Daftar tabel yang dibutuhkan")
    tables = st.session_state.get("tables", {})
    rows = []
    for k, (nm, desc, pk) in TABLE_INFO.items():
        df = tables.get(k)
        rows.append({"Tabel": nm, "Fungsi": desc, "Primary key": pk,
                     "Status": "✅ Ada" if df is not None else "⬜ Belum",
                     "Baris": len(df) if df is not None else None,
                     "Kolom": len(df.columns) if df is not None else None})
    st.dataframe(pd.DataFrame(rows), hide_index=True)
    if "master" in st.session_state and not tables:
        note(f"Yang dimuat adalah <b>master dataset siap pakai</b> "
             f"({len(st.session_state['master']):,} baris, {st.session_state['master'].shape[1]} kolom), "
             "jadi status sembilan tabel mentah memang kosong. Seluruh halaman analisis tetap bisa dipakai. "
             "Hanya pemeriksaan Primary Key, Foreign Key, dan Konsistensi Geografis yang butuh sembilan tabel mentah.",
             "Mode master dataset")

    st.markdown("### 🔗 Relasi antartabel")
    rel = pd.DataFrame([{"Relasi": k, "Kolom asal": f"{TABLE_INFO[v[0]][0]}.{v[1]}",
                         "Kolom tujuan": f"{TABLE_INFO[v[2]][0]}.{v[3]}"} for k, v in FK_CHECKS.items()])
    st.dataframe(rel, hide_index=True)

    if tables:
        st.markdown("### 👀 Pratinjau tabel")
        pick = st.selectbox("Pilih tabel", list(tables.keys()), format_func=lambda k: TABLE_INFO[k][0])
        st.dataframe(tables[pick].head(200))

    note("File boleh memiliki nama apa saja. Aplikasi mengenali tabel dari <b>nama kolomnya</b>. "
         "Alternatif lain: simpan file .xlsx di folder <code>data/</code> di samping aplikasi agar dimuat otomatis.",
         "Tips")


# =============================================================================
# HALAMAN: KUALITAS DATA
# =============================================================================
def page_quality():
    require_data()
    section("🧹 Kualitas & Integritas Data", "Pemeriksaan struktur, kunci, hubungan antartabel, dan konsistensi geografis.")
    t, m = st.session_state["tables"], st.session_state["master"]
    full = all(k in t for k in TABLE_INFO)

    tabs = st.tabs(["🏗️ Struktur & Missing", "🔑 Primary Key", "🔗 Foreign Key",
                    "🌍 Konsistensi Geografis", "🧩 Master Dataset"])

    with tabs[0]:
        c = st.columns(4)
        kpi(c[0], "Observasi", idn(len(m), 0))
        kpi(c[1], "Variabel", idn(m.shape[1], 0))
        kpi(c[2], "Baris duplikat", idn(m.duplicated().sum(), 0), warm=True)
        kpi(c[3], "Total sel kosong", idn(int(m.isna().sum().sum()), 0), warm=True)
        st.write("")
        struktur = pd.DataFrame({"Variabel": m.columns, "Tipe Data": m.dtypes.astype(str).values,
                                 "Missing": m.isna().sum().values,
                                 "Missing (%)": (m.isna().mean().values * 100).round(3)})
        l, r = st.columns([1.2, 1])
        with l:
            st.dataframe(struktur, hide_index=True, height=420)
        with r:
            miss = struktur[struktur["Missing"] > 0]
            if len(miss):
                fig = px.bar(miss, x="Variabel", y="Missing", text="Missing", color_discrete_sequence=[CORAL],
                             title="Variabel dengan data kosong")
                show(style(fig, 360, False))
            else:
                st.success("Tidak ada missing value pada master dataset.")
        if "TransactionId" in m.columns:
            dup = int(m["TransactionId"].duplicated().sum())
            insight(f"Duplikasi <b>TransactionId</b> = {dup}. "
                    + ("Penggabungan tabel tidak menggandakan transaksi." if dup == 0
                       else "Ada transaksi ganda, periksa relasi tabel."), "Integritas transaksi")
        with st.expander("📈 Statistik deskriptif seluruh variabel"):
            st.dataframe(m.describe(include="all").T)

    with tabs[1]:
        if not full:
            note("Pemeriksaan ini memerlukan sembilan tabel mentah. Unggah tabel lengkap untuk membukanya.")
        else:
            rows = []
            for k, (nm, _, pk) in TABLE_INFO.items():
                df = t[k]
                rows.append({"Tabel": nm, "Primary key": pk, "ID duplikat": int(df[pk].duplicated().sum()),
                             "ID kosong": int(df[pk].isna().sum()),
                             "Status": "✅ Valid" if df[pk].duplicated().sum() == 0 and df[pk].isna().sum() == 0 else "❌ Bermasalah"})
            st.dataframe(pd.DataFrame(rows), hide_index=True)

    with tabs[2]:
        if not full:
            note("Pemeriksaan ini memerlukan sembilan tabel mentah.")
        else:
            rows = []
            for nm, (t1, k1, t2, k2) in FK_CHECKS.items():
                a = set(t[t1][k1].dropna())
                b = set(t[t2][k2].dropna())
                bad = a - b
                rows.append({"Relasi": nm, "ID tak cocok": len(bad),
                             "Contoh": ", ".join(map(str, list(bad)[:5])) if bad else "-",
                             "Status": "✅ Cocok" if not bad else "❌ Ada yang tidak cocok"})
            fk = pd.DataFrame(rows)
            st.dataframe(fk, hide_index=True)
            ok = int((fk["ID tak cocok"] == 0).sum())
            insight(f"<b>{ok} dari {len(fk)}</b> relasi foreign key seluruhnya cocok.", "Ringkasan relasi")

    with tabs[3]:
        if not full:
            note("Pemeriksaan ini memerlukan sembilan tabel mentah.")
        else:
            users, cities, countries, regions = t["user"], t["city"], t["country"], t["region"]
            cc = users.merge(countries[["CountryId", "RegionId"]], on="CountryId", how="left", suffixes=("_user", "_ref"))
            inv_cr = cc[cc["RegionId_user"].notna() & cc["RegionId_ref"].notna() & (cc["RegionId_user"] != cc["RegionId_ref"])]
            rc = users.merge(regions[["RegionId", "ContentId"]], on="RegionId", how="left")
            inv_rc = rc[rc["ContenentId"].notna() & rc["ContentId"].notna() & (rc["ContenentId"] != rc["ContentId"])]
            ck = users.merge(cities[["CityId", "CountryId"]], on="CityId", how="left", suffixes=("_user", "_city"))
            inv_ck = ck[ck["CityId"].notna() & ck["CountryId_user"].notna() & ck["CountryId_city"].notna()
                        & (ck["CountryId_user"] != ck["CountryId_city"])]
            geo = pd.DataFrame({"Pemeriksaan": ["Country ↔ Region", "Region ↔ Continent", "City ↔ Country"],
                                "Jumlah tidak konsisten": [len(inv_cr), len(inv_rc), len(inv_ck)],
                                "Dari total pengguna": len(users)})
            geo["Persentase (%)"] = (geo["Jumlah tidak konsisten"] / geo["Dari total pengguna"] * 100).round(2)
            l, r = st.columns([1, 1.2])
            with l:
                st.dataframe(geo, hide_index=True)
            with r:
                fig = px.bar(geo, x="Pemeriksaan", y="Jumlah tidak konsisten", text="Jumlah tidak konsisten",
                             color="Pemeriksaan", color_discrete_sequence=[TEAL, SKY, CORAL],
                             title="Ketidakkonsistensi hierarki geografis")
                show(style(fig, 330, False))
            if len(inv_ck):
                mis = (inv_ck.groupby(["CityId", "CountryId_user", "CountryId_city"]).size()
                       .reset_index(name="Jumlah_Kasus").sort_values("Jumlah_Kasus", ascending=False).head(10))
                mis = (mis.merge(cities[["CityId", "CityName"]], on="CityId", how="left")
                       .merge(countries[["CountryId", "Country"]], left_on="CountryId_user", right_on="CountryId", how="left")
                       .rename(columns={"Country": "Negara_Pengguna"}).drop(columns="CountryId")
                       .merge(countries[["CountryId", "Country"]], left_on="CountryId_city", right_on="CountryId", how="left")
                       .rename(columns={"Country": "Negara_Referensi_Kota"}).drop(columns="CountryId"))
                st.markdown("**10 kombinasi ketidaksesuaian kota-negara terbanyak**")
                st.dataframe(mis[["CityId", "CityName", "Negara_Pengguna", "Negara_Referensi_Kota", "Jumlah_Kasus"]],
                             hide_index=True)
            dup_name = (cities.groupby("CityName")["CityId"].nunique() > 1).sum()
            warn(f"Ditemukan <b>{idn(len(inv_ck), 0)}</b> pengguna dengan pasangan kota-negara yang tidak sesuai tabel referensi, "
                 f"dan <b>{idn(dup_name, 0)}</b> nama kota yang memiliki lebih dari satu CityId. Karena itu atribut geografis tingkat "
                 "kota <b>tidak dipakai sebagai dasar analisis utama</b>, dan data tidak dikoreksi secara spekulatif.",
                 "Keputusan analisis")

    with tabs[4]:
        c = st.columns(3)
        kpi(c[0], "Ukuran master", f"{idn(m.shape[0], 0)} × {m.shape[1]}")
        if full:
            kpi(c[1], "Transaksi awal", idn(len(t["transaction"]), 0))
            kpi(c[2], "Selisih setelah merge", idn(len(m) - len(t["transaction"]), 0), "0 = tidak ada transaksi hilang", warm=True)
        st.write("")
        st.dataframe(m.head(100))
        with st.expander("Cara penggabungan sembilan tabel"):
            st.markdown(
                "`Transaction` ⟵ `User` ⟵ `Item` ⟵ `Mode` ⟵ `Types` ⟵ `City` (kota pengguna) ⟵ `Country` ⟵ "
                "`Region` ⟵ `Continent` ⟵ `City` (kota destinasi), seluruhnya dengan **left join** sehingga jumlah "
                "transaksi tidak berubah.")


# =============================================================================
# HALAMAN: EKSPLORASI (EDA)
# =============================================================================
def page_eda():
    require_data()
    section("📊 Eksplorasi Data", "Filter interaktif dan gambaran distribusi variabel utama.")
    m = st.session_state["master"].copy()
    m["Rating"] = pd.to_numeric(m["Rating"], errors="coerce")
    mode_col = "VisitMode_y" if "VisitMode_y" in m.columns else ("VisitMode" if "VisitMode" in m.columns else None)

    with st.expander("🎚️ Filter data", expanded=True):
        c = st.columns(3)
        y0, y1 = int(m["VisitYear"].min()), int(m["VisitYear"].max())
        yr = c[0].slider("Rentang tahun kunjungan", y0, y1, (y0, y1)) if y0 < y1 else (y0, y1)
        types = sorted(m["AttractionType"].dropna().unique())
        sel_t = c[1].multiselect("Jenis destinasi", types, default=types)
        modes = sorted(m[mode_col].dropna().unique()) if mode_col else []
        sel_m = c[2].multiselect("Mode kunjungan", modes, default=modes)
    f = m[m["VisitYear"].between(*yr) & m["AttractionType"].isin(sel_t)]
    if mode_col:
        f = f[f[mode_col].isin(sel_m)]
    if f.empty:
        warn("Tidak ada data yang cocok dengan filter."); st.stop()

    c = st.columns(4)
    kpi(c[0], "Transaksi (terfilter)", idn(len(f), 0), f"{idn(len(f) / len(m) * 100, 1)}% dari total")
    kpi(c[1], "Pengguna unik", idn(f["UserId"].nunique(), 0))
    kpi(c[2], "Rata-rata rating", idn(f["Rating"].mean(), 3), f"median {idn(f['Rating'].median(), 1)}", warm=True)
    kpi(c[3], "Rating 5 bintang", idn((f["Rating"] == 5).mean() * 100, 1) + "%", "porsi ulasan sempurna", warm=True)
    st.write("")

    tabs = st.tabs(["⭐ Rating", "🗺️ Jenis Destinasi", "🌏 Asal Wisatawan", "📅 Waktu", "👨‍👩‍👧 Mode Kunjungan", "🏝️ Destinasi"])

    with tabs[0]:
        rc = f["Rating"].value_counts().sort_index().reset_index()
        rc.columns = ["Rating", "Jumlah"]
        rc["Persen"] = rc["Jumlah"] / rc["Jumlah"].sum() * 100
        fig = px.bar(rc, x="Rating", y="Jumlah", text=rc["Persen"].map(lambda v: idn(v, 1) + "%"),
                     color="Rating", color_continuous_scale="RdYlGn", title="Distribusi rating destinasi wisata")
        fig.update_layout(coloraxis_showscale=False)
        fig.update_xaxes(dtick=1)
        show(style(fig, 400, False))
        top = rc.sort_values("Jumlah", ascending=False).iloc[0]
        insight(f"Rating <b>{int(top['Rating'])}</b> paling sering muncul ({idn(top['Persen'], 1)}%). Distribusi yang menceng ke kanan "
                "inilah alasan utama dipilihnya uji non-parametrik.", "Distribusi menceng")

    with tabs[1]:
        d = (f.groupby("AttractionType")["Rating"].agg(Jumlah="count", Mean="mean").reset_index())
        l, r = st.columns(2)
        with l:
            fig = px.bar(d.sort_values("Jumlah"), x="Jumlah", y="AttractionType", orientation="h",
                         color="Jumlah", color_continuous_scale=SCALE_TEAL, title="Jumlah transaksi per jenis destinasi")
            fig.update_layout(coloraxis_showscale=False); fig.update_yaxes(title="")
            show(style(fig, 520, False))
        with r:
            fig = px.treemap(d, path=["AttractionType"], values="Jumlah", color="Mean",
                             color_continuous_scale="RdYlGn", range_color=[3.4, 4.8],
                             title="Treemap: ukuran = transaksi, warna = rata-rata rating")
            show(style(fig, 520, False))
        share = (pd.crosstab(f["AttractionType"], f["Rating"], normalize="index") * 100).reset_index().melt(
            id_vars="AttractionType", var_name="Rating", value_name="Persen")
        share["Rating"] = share["Rating"].astype(str)
        order = d.sort_values("Mean")["AttractionType"].tolist()
        fig = px.bar(share, y="AttractionType", x="Persen", color="Rating", orientation="h",
                     category_orders={"AttractionType": order, "Rating": ["1", "2", "3", "4", "5"]},
                     color_discrete_map={"1": "#EF4444", "2": "#F97316", "3": "#FACC15", "4": "#84CC16", "5": "#10B981"},
                     title="Komposisi rating per jenis destinasi (urut rata-rata rating)")
        fig.update_yaxes(title=""); fig.update_xaxes(title="Persentase (%)")
        show(style(fig, 560))

    with tabs[2]:
        n = st.slider("Tampilkan N negara teratas", 5, 25, 10)
        ct = f["Country"].value_counts().head(n).reset_index()
        ct.columns = ["Negara", "Jumlah"]
        l, r = st.columns(2)
        with l:
            fig = px.bar(ct.sort_values("Jumlah"), x="Jumlah", y="Negara", orientation="h",
                         color="Jumlah", color_continuous_scale=SCALE_CORAL, title=f"{n} negara asal wisatawan terbanyak")
            fig.update_layout(coloraxis_showscale=False)
            show(style(fig, 460, False))
        with r:
            path = [c for c in ["Contenent", "Region", "Country"] if c in f.columns]
            sb = f.groupby(path).size().reset_index(name="Jumlah")
            top_c = f["Country"].value_counts().head(25).index
            sb = sb[sb["Country"].isin(top_c)]
            fig = px.sunburst(sb, path=path, values="Jumlah", color_discrete_sequence=PALETTE,
                              title="Sunburst benua → wilayah → negara (25 negara teratas)")
            show(style(fig, 460, False))
        bn = f["Contenent"].value_counts().reset_index()
        bn.columns = ["Benua", "Jumlah"]
        fig = px.pie(bn, names="Benua", values="Jumlah", hole=.55, color_discrete_sequence=PALETTE,
                     title="Proporsi transaksi menurut benua asal")
        show(style(fig, 380))

    with tabs[3]:
        l, r = st.columns(2)
        yr_c = f["VisitYear"].value_counts().sort_index().reset_index()
        yr_c.columns = ["Tahun", "Jumlah"]
        with l:
            fig = px.bar(yr_c, x="Tahun", y="Jumlah", color_discrete_sequence=[TEAL], title="Transaksi per tahun kunjungan")
            fig.update_xaxes(dtick=1)
            show(style(fig, 380, False))
        mo = f["VisitMonth"].value_counts().sort_index().reset_index()
        mo.columns = ["Bulan", "Jumlah"]
        mo["Nama"] = mo["Bulan"].map(NAMA_BULAN)
        with r:
            fig = px.bar(mo, x="Nama", y="Jumlah", color_discrete_sequence=[CORAL], title="Transaksi per bulan kunjungan")
            fig.update_xaxes(title="")
            show(style(fig, 380, False))
        tren = pd.crosstab(f["VisitYear"], f["VisitMonth"])
        tren.columns = [NAMA_BULAN.get(c, c)[:3] for c in tren.columns]
        fig = px.imshow(tren, color_continuous_scale="YlGnBu", text_auto=True, aspect="auto",
                        title="Heatmap jumlah transaksi: tahun × bulan")
        show(style(fig, 460, False))

    with tabs[4]:
        if not mode_col:
            note("Kolom mode kunjungan tidak tersedia.")
        else:
            d = f.groupby(mode_col)["Rating"].agg(Jumlah="count", Mean="mean").reset_index()
            l, r = st.columns(2)
            with l:
                fig = px.pie(d, names=mode_col, values="Jumlah", hole=.5, color_discrete_sequence=PALETTE,
                             title="Komposisi mode kunjungan")
                show(style(fig, 400))
            with r:
                fig = px.bar(d.sort_values("Mean"), x="Mean", y=mode_col, orientation="h", text=d.sort_values("Mean")["Mean"].map(lambda v: idn(v, 2)),
                             color="Mean", color_continuous_scale=SCALE_TEAL, title="Rata-rata rating per mode kunjungan")
                fig.update_layout(coloraxis_showscale=False); fig.update_xaxes(range=[1, 5]); fig.update_yaxes(title="")
                show(style(fig, 400, False))

    with tabs[5]:
        if "Attraction" not in f.columns:
            note("Kolom nama destinasi tidak tersedia.")
        else:
            minn = st.slider("Minimal jumlah ulasan per destinasi", 1, 500, 50)
            da = (f.groupby(["Attraction", "AttractionType"])["Rating"].agg(Jumlah="count", Mean="mean").reset_index())
            da = da[da["Jumlah"] >= minn].sort_values("Mean", ascending=False)
            if da.empty:
                note("Tidak ada destinasi yang memenuhi ambang tersebut.")
            else:
                fig = px.bar(da.head(15).sort_values("Mean"), x="Mean", y="Attraction", orientation="h", color="AttractionType",
                             color_discrete_sequence=PALETTE, title="15 destinasi dengan rata-rata rating tertinggi")
                fig.update_xaxes(range=[1, 5], title="Rata-rata rating"); fig.update_yaxes(title="")
                show(style(fig, 520))
                da["Mean"] = da["Mean"].round(3)
                st.dataframe(da, hide_index=True)
                csv_button(da, "peringkat_destinasi.csv", key="dl_dest")


# =============================================================================
# HALAMAN: TREN WAKTU
# =============================================================================
def page_time():
    require_data()
    section("⏱️ Tren & Musiman", "Bagaimana jumlah transaksi dan rating bergerak sepanjang waktu.")
    sig, m = st.session_state["sig"], st.session_state["master"]
    ts = f_ts(sig, m)
    monthly = (ts.groupby("Tanggal").agg(Jumlah_Transaksi=("Rating", "count"), Rata_Rata_Rating=("Rating", "mean"),
                                         Median_Rating=("Rating", "median"), Standar_Deviasi=("Rating", "std"))
               .reset_index().sort_values("Tanggal"))
    annual = (ts.groupby("VisitYear").agg(Jumlah_Transaksi=("Rating", "count"), Rata_Rata_Rating=("Rating", "mean"),
                                          Median_Rating=("Rating", "median"), Standar_Deviasi=("Rating", "std"))
              .reset_index().sort_values("VisitYear"))
    tabs = st.tabs(["📈 Bulanan & Tahunan", "🌦️ Musiman", "🏆 Tren per Jenis Atraksi"])

    with tabs[0]:
        fig = make_subplots(specs=[[{"secondary_y": True}]])
        fig.add_trace(go.Bar(x=monthly["Tanggal"], y=monthly["Jumlah_Transaksi"], name="Jumlah transaksi",
                             marker_color="rgba(20,184,166,.35)"), secondary_y=False)
        fig.add_trace(go.Scatter(x=monthly["Tanggal"], y=monthly["Rata_Rata_Rating"], name="Rata-rata rating",
                                 mode="lines+markers", line=dict(color=CORAL, width=2.5), marker=dict(size=4)), secondary_y=True)
        fig.update_yaxes(title_text="Jumlah transaksi", secondary_y=False)
        fig.update_yaxes(title_text="Rata-rata rating", range=[1, 5], secondary_y=True)
        fig.update_layout(title="Transaksi dan rata-rata rating per bulan", hovermode="x unified",
                          legend=dict(orientation="h", y=1.1))
        show(style(fig, 460))

        fig = make_subplots(specs=[[{"secondary_y": True}]])
        fig.add_trace(go.Bar(x=annual["VisitYear"], y=annual["Jumlah_Transaksi"], name="Jumlah transaksi",
                             marker_color="rgba(99,102,241,.45)"), secondary_y=False)
        fig.add_trace(go.Scatter(x=annual["VisitYear"], y=annual["Rata_Rata_Rating"], name="Rata-rata rating",
                                 mode="lines+markers", line=dict(color=CORAL, width=3), marker=dict(size=9)), secondary_y=True)
        fig.update_yaxes(range=[1, 5], title_text="Rata-rata rating", secondary_y=True)
        fig.update_yaxes(title_text="Jumlah transaksi", secondary_y=False)
        fig.update_xaxes(dtick=1)
        fig.update_layout(title="Perkembangan tahunan", legend=dict(orientation="h", y=1.12))
        show(style(fig, 420))

        full_months = pd.date_range(ts["Tanggal"].min(), ts["Tanggal"].max(), freq="MS")
        mc = ts.groupby("Tanggal").size().reindex(full_months, fill_value=0)
        kosong = int((mc == 0).sum())
        rho, p = spearmanr(monthly["Jumlah_Transaksi"], monthly["Rata_Rata_Rating"])
        c = st.columns(3)
        kpi(c[0], "Bulan dalam rentang data", idn(len(full_months), 0))
        kpi(c[1], "Bulan tanpa transaksi", idn(kosong, 0), warm=True)
        kpi(c[2], "Spearman ρ (transaksi vs rating)", idn(rho, 3), f"p = {fmt_p(p)}", warm=True)
        arah = "negatif" if rho < 0 else "positif"
        insight(f"Korelasi Spearman antara volume transaksi dan rata-rata rating bulanan bernilai <b>{idn(rho, 3)}</b> ({arah}). "
                "Ini hubungan asosiasi pada data agregat bulanan, bukan bukti sebab-akibat.", "Volume vs kualitas")
        fig = px.scatter(monthly, x="Jumlah_Transaksi", y="Rata_Rata_Rating", color_discrete_sequence=[TEAL_D],
                         trendline="lowess", title="Hubungan jumlah transaksi dan rata-rata rating (per bulan)") \
            if _has_statsmodels() else px.scatter(monthly, x="Jumlah_Transaksi", y="Rata_Rata_Rating",
                                                  color_discrete_sequence=[TEAL_D],
                                                  title="Hubungan jumlah transaksi dan rata-rata rating (per bulan)")
        fig.update_yaxes(range=[1, 5])
        show(style(fig, 400, False))
        with st.expander("Tabel agregasi"):
            st.dataframe(annual.round(3), hide_index=True)
            st.dataframe(monthly.round(3), hide_index=True)
            csv_button(monthly, "agregasi_bulanan.csv", key="dl_monthly")

    with tabs[1]:
        sea = (ts.groupby("VisitMonth").agg(Jumlah_Transaksi=("Rating", "count"), Rata_Rata_Rating=("Rating", "mean"),
                                            Median_Rating=("Rating", "median")).reindex(range(1, 13)).reset_index())
        sea["Nama_Bulan"] = sea["VisitMonth"].map(NAMA_BULAN)
        l, r = st.columns(2)
        with l:
            fig = px.line(sea, x="Nama_Bulan", y="Rata_Rata_Rating", markers=True, color_discrete_sequence=[CORAL],
                          title="Pola rata-rata rating menurut bulan")
            fig.update_yaxes(range=[1, 5]); fig.update_xaxes(title="")
            show(style(fig, 400, False))
        with r:
            fig = px.bar(sea, x="Nama_Bulan", y="Jumlah_Transaksi", color="Jumlah_Transaksi", color_continuous_scale=SCALE_TEAL,
                         title="Jumlah transaksi menurut bulan")
            fig.update_layout(coloraxis_showscale=False); fig.update_xaxes(title="")
            show(style(fig, 400, False))
        sv = sea.dropna()
        if len(sv):
            hi, lo = sv.loc[sv["Rata_Rata_Rating"].idxmax()], sv.loc[sv["Rata_Rata_Rating"].idxmin()]
            ramai = sv.loc[sv["Jumlah_Transaksi"].idxmax()]
            insight(f"Rating rata-rata tertinggi terjadi pada <b>{hi['Nama_Bulan']}</b> ({idn(hi['Rata_Rata_Rating'], 3)}), "
                    f"terendah pada <b>{lo['Nama_Bulan']}</b> ({idn(lo['Rata_Rata_Rating'], 3)}). "
                    f"Bulan paling ramai: <b>{ramai['Nama_Bulan']}</b> ({idn(ramai['Jumlah_Transaksi'], 0)} transaksi).", "Pola musiman")
        st.dataframe(sea.round(3), hide_index=True)

    with tabs[2]:
        n_top = st.slider("Jumlah jenis atraksi teratas yang dibandingkan", 3, 8, 5)
        top = ts["AttractionType"].value_counts().head(n_top).index.tolist()
        y0, y1 = int(ts["VisitYear"].min()), int(ts["VisitYear"].max())
        dflt = (max(y0, 2013), min(y1, 2019)) if y0 <= 2019 and y1 >= 2013 else (y0, y1)
        yr = st.slider("Rentang tahun untuk perbandingan", y0, y1, dflt) if y0 < y1 else (y0, y1)
        ann = (ts[ts["AttractionType"].isin(top)].groupby(["VisitYear", "AttractionType"])
               .agg(Jumlah_Transaksi=("Rating", "count"), Rata_Rata_Rating=("Rating", "mean")).reset_index())
        ann = ann[ann["VisitYear"].between(*yr)]
        fig = px.line(ann, x="VisitYear", y="Rata_Rata_Rating", color="AttractionType", markers=True,
                      color_discrete_sequence=PALETTE, title="Rata-rata rating tahunan per jenis atraksi")
        fig.update_yaxes(range=[1, 5]); fig.update_xaxes(dtick=1, title="Tahun")
        show(style(fig, 450))
        piv = ann.pivot(index="AttractionType", columns="VisitYear", values="Rata_Rata_Rating")
        fig = px.imshow(piv, color_continuous_scale="YlGnBu", zmin=3, zmax=5, text_auto=".2f", aspect="auto",
                        title="Heatmap rata-rata rating")
        show(style(fig, 360, False))

        if piv.shape[1] >= 2:
            first, last = piv.columns.min(), piv.columns.max()
            chg = piv[[first, last]].copy()
            chg["Perubahan"] = chg[last] - chg[first]
            chg = chg.sort_values("Perubahan", ascending=False).reset_index()
            fig = px.bar(chg, x="Perubahan", y="AttractionType", orientation="h", color="Perubahan",
                         color_continuous_scale="RdYlGn", color_continuous_midpoint=0,
                         title=f"Perubahan rata-rata rating {first} → {last}")
            fig.update_layout(coloraxis_showscale=False); fig.update_yaxes(title="")
            show(style(fig, 340, False))

        rows = []
        for a in top:
            sub = ann[ann["AttractionType"] == a].sort_values("VisitYear")
            if len(sub) >= 4 and sub["Rata_Rata_Rating"].nunique() > 1:
                rho, p = spearmanr(sub["VisitYear"], sub["Rata_Rata_Rating"])
                if p < 0.05:
                    kes = "Kecenderungan meningkat" if rho > 0 else "Kecenderungan menurun"
                else:
                    kes = "Belum ada bukti tren monotonik"
                rows.append(dict(AttractionType=a, Titik_Tahun=len(sub), Spearman_Rho=rho, P_Value=p, Kesimpulan=kes))
        if rows:
            st.markdown("**Uji tren monotonik (Spearman: tahun vs rata-rata rating)**")
            st.dataframe(pd.DataFrame(rows).round(4), hide_index=True)
            note("Jumlah titik tahun sangat sedikit sehingga daya uji rendah. Hasil 'belum ada bukti' bukan berarti tidak ada tren.",
                 "Interpretasi hati-hati")


def _has_statsmodels():
    try:
        import statsmodels  # noqa: F401
        return True
    except Exception:  # noqa: BLE001
        return False


# =============================================================================
# HALAMAN: UJI STATISTIK
# =============================================================================
def page_stats():
    require_data()
    if not HAS_POSTHOC:
        warn("Paket <b>scikit-posthocs</b> belum terpasang. Jalankan <code>pip install scikit-posthocs</code>.")
        st.stop()
    section("🧪 Uji Statistik Non-Parametrik",
            "Kruskal-Wallis → pemeriksaan independensi → sampel per pengguna → Dunn-Bonferroni → kestabilan.")
    sig, a = st.session_state["sig"], st.session_state["analysis"]

    with st.expander("⚙️ Pengaturan analisis", expanded=True):
        c = st.columns(3)
        alpha = c[0].select_slider("Taraf signifikansi (α)", [0.001, 0.01, 0.05, 0.1], value=0.05)
        seed = c[1].number_input("Random seed (sampel 1 transaksi/pengguna)", 0, 999999, 42, step=1)
        method = c[2].selectbox("Koreksi p-value uji Dunn", ["bonferroni", "holm", "sidak", "fdr_bh"], index=0)

    tabs = st.tabs(["1️⃣ Deskriptif", "2️⃣ Uji awal", "3️⃣ Independensi", "4️⃣ Per pengguna",
                    "5️⃣ Uji lanjut Dunn", "6️⃣ Mean rank", "7️⃣ Kestabilan"])

    # ---- 1. Deskriptif
    with tabs[0]:
        d = f_desc(sig, a)
        c = st.columns(3)
        kpi(c[0], "Rata-rata tertinggi", d.iloc[0]["AttractionType"], f"{idn(d.iloc[0]['Mean'], 3)} (median {idn(d.iloc[0]['Median'], 1)})")
        kpi(c[1], "Rata-rata terendah", d.iloc[-1]["AttractionType"], f"{idn(d.iloc[-1]['Mean'], 3)}", warm=True)
        big = d.sort_values("Jumlah", ascending=False).iloc[0]
        kpi(c[2], "Transaksi terbanyak", big["AttractionType"], f"{idn(big['Jumlah'], 0)} transaksi · rata-rata {idn(big['Mean'], 3)}")
        st.write("")
        fig = px.bar(d.sort_values("Mean"), x="Mean", y="AttractionType", orientation="h", error_x="Std",
                     color="Mean", color_continuous_scale="RdYlGn", range_color=[3.4, 4.8],
                     title="Rata-rata rating ± simpangan baku, per jenis destinasi")
        fig.update_layout(coloraxis_showscale=False); fig.update_xaxes(range=[1, 5.3]); fig.update_yaxes(title="")
        show(style(fig, 560, False))
        kecil = d[d["Jumlah"] < 50]["AttractionType"].tolist()
        if kecil:
            warn("Kategori dengan kurang dari 50 transaksi: <b>" + ", ".join(kecil) +
                 "</b>. Statistik pada kelompok ini kurang stabil dan perlu ditafsirkan hati-hati.", "Sampel kecil")
        st.dataframe(d.round(4), hide_index=True)
        csv_button(d, "deskriptif_rating.csv", key="dl_desc")

    # ---- 2. Uji awal
    with tabs[1]:
        r = f_kw(sig, a, None)
        c = st.columns(4)
        kpi(c[0], "Statistik H", idn(r["H"], 3))
        kpi(c[1], "P-value", fmt_p(r["p"]))
        kpi(c[2], "ε² (ukuran efek)", idn(r["eps"], 4), eps_label(r["eps"]), warm=True)
        kpi(c[3], "Keputusan", "Tolak H₀" if r["p"] < alpha else "Gagal tolak H₀", f"α = {idn(alpha, 3)}", warm=True)
        st.write("")
        insight(f"Pada seluruh <b>{idn(r['n'], 0)}</b> transaksi dan <b>{r['k']}</b> jenis destinasi, uji Kruskal-Wallis menghasilkan "
                f"H = {idn(r['H'], 3)} dengan p-value {fmt_p(r['p'])}. Distribusi rating "
                f"{'<b>berbeda signifikan</b>' if r['p'] < alpha else 'tidak berbeda signifikan'} antarjenis destinasi. "
                f"Ukuran efek ε² = {idn(r['eps'], 4)} tergolong <b>{eps_label(r['eps'])}</b>.", "Hasil uji awal")
        note("Kruskal-Wallis hanya menjawab <i>apakah</i> ada perbedaan, bukan <i>kelompok mana</i> yang berbeda. "
             "Angka ε² juga <b>tidak boleh</b> dibaca sebagai persentase variasi yang dijelaskan secara kausal.", "Batasan uji")
        st.latex(r"\varepsilon^2=\dfrac{H-k+1}{n-k}")
        warn("Uji ini mengasumsikan setiap observasi independen. Periksa tab berikutnya sebelum hasilnya dijadikan kesimpulan final.")

    # ---- 3. Independensi
    with tabs[2]:
        freq = a["UserId"].value_counts()
        ua = a.groupby("UserId").agg(Total=("Rating", "count"), Jenis=("AttractionType", "nunique"))
        rep = int((freq > 1).sum())
        c = st.columns(4)
        kpi(c[0], "Total transaksi", idn(len(a), 0))
        kpi(c[1], "Pengguna unik", idn(len(freq), 0))
        kpi(c[2], "Pengguna transaksi berulang", idn(rep, 0), f"{idn(rep / len(freq) * 100, 1)}% dari pengguna", warm=True)
        kpi(c[3], "Rata-rata transaksi/pengguna", idn(len(a) / len(freq), 2), warm=True)
        st.write("")
        l, r_ = st.columns(2)
        with l:
            vc = freq.clip(upper=10).value_counts().sort_index().reset_index()
            vc.columns = ["Transaksi", "Pengguna"]
            vc["Transaksi"] = vc["Transaksi"].astype(str).replace({"10": "10+"})
            fig = px.bar(vc, x="Transaksi", y="Pengguna", color_discrete_sequence=[INDIGO], title="Transaksi per pengguna")
            show(style(fig, 360, False))
        with r_:
            vj = ua["Jenis"].value_counts().sort_index().reset_index()
            vj.columns = ["Jenis_Destinasi", "Pengguna"]
            vj["Persen"] = vj["Pengguna"] / vj["Pengguna"].sum() * 100
            fig = px.bar(vj, x="Jenis_Destinasi", y="Pengguna", text=vj["Persen"].map(lambda v: idn(v, 1) + "%"),
                         color_discrete_sequence=[CORAL], title="Jumlah jenis destinasi berbeda per pengguna")
            fig.update_xaxes(dtick=1, title="Jenis destinasi berbeda yang dicatat")
            show(style(fig, 360, False))
        one = (ua["Jenis"] == 1).mean() * 100
        insight(f"Sebanyak <b>{idn(rep / len(freq) * 100, 1)}%</b> pengguna memiliki lebih dari satu transaksi, dan "
                f"<b>{idn(100 - one, 1)}%</b> tercatat pada lebih dari satu jenis destinasi. Observasi dari pengguna yang sama "
                "berpotensi saling berkorelasi, sehingga asumsi independensi terlanggar. Solusi yang dipakai: "
                "<b>ambil satu transaksi acak per pengguna</b>.", "Pelanggaran independensi")
        note("Kekurangan pendekatan ini: tidak seluruh transaksi dipakai, dan hasilnya mewakili satu transaksi terpilih per pengguna. "
             "Karena itu stabilitasnya diuji dengan banyak random seed (tab 7).")

    # ---- 4. Per pengguna
    with tabs[3]:
        r = f_kw(sig, a, int(seed))
        r0 = f_kw(sig, a, None)
        c = st.columns(4)
        kpi(c[0], "Observasi (1 per pengguna)", idn(r["n"], 0))
        kpi(c[1], "Statistik H", idn(r["H"], 3))
        kpi(c[2], "ε²", idn(r["eps"], 4), eps_label(r["eps"]), warm=True)
        kpi(c[3], "Keputusan", "Tolak H₀" if r["p"] < alpha else "Gagal tolak H₀", f"p = {fmt_p(r['p'])}", warm=True)
        st.write("")
        cmp = pd.DataFrame({"Skenario": ["Seluruh transaksi", f"1 transaksi/pengguna (seed {int(seed)})"],
                            "n": [r0["n"], r["n"]], "H": [r0["H"], r["H"]], "ε²": [r0["eps"], r["eps"]]})
        fig = px.bar(cmp, x="Skenario", y="ε²", text=cmp["ε²"].map(lambda v: idn(v, 4)), color="Skenario",
                     color_discrete_sequence=[SKY, CORAL], title="Perbandingan ukuran efek ε²")
        l, r_ = st.columns([1, 1.1])
        with l:
            st.dataframe(cmp.round(4), hide_index=True)
        with r_:
            show(style(fig, 320, False))
        insight(f"Setelah transaksi berulang dikendalikan, Kruskal-Wallis tetap menunjukkan perbedaan distribusi rating "
                f"(H = {idn(r['H'], 3)}; p {fmt_p(r['p'])}; ε² = {idn(r['eps'], 4)}). Kesimpulan "
                f"{'konsisten' if (r['p'] < alpha) == (r0['p'] < alpha) else 'BERBEDA'} dengan uji awal.", "Hasil per pengguna")

    # ---- 5. Dunn
    with tabs[4]:
        mat, rs, pairs = f_dunn(sig, a, int(seed), method)
        pairs["Signifikan"] = pairs["P_Adjusted"] < alpha
        sig_pairs = pairs[pairs["Signifikan"]].sort_values("P_Adjusted")
        c = st.columns(3)
        kpi(c[0], "Pasangan diuji", idn(len(pairs), 0))
        kpi(c[1], "Pasangan berbeda signifikan", idn(len(sig_pairs), 0), f"{idn(len(sig_pairs) / len(pairs) * 100, 1)}% dari total", warm=True)
        kpi(c[2], "Koreksi p-value", method.upper())
        st.write("")

        z = -np.log10(mat.clip(lower=1e-300).astype(float))
        z = z.mask(np.eye(len(z), dtype=bool))
        order = rs["AttractionType"].tolist()
        z = z.loc[order, order]
        fig = px.imshow(z, color_continuous_scale="YlOrRd", aspect="auto",
                        labels=dict(color="-log10(p adj)"),
                        title="Peta bukti perbedaan (-log10 p terkoreksi, semakin gelap semakin kuat), urut mean rank")
        fig.update_xaxes(tickangle=45)
        show(style(fig, 640, False))

        l, r_ = st.columns(2)
        with l:
            st.markdown("**10 pasangan dengan p-value terkecil**")
            t1 = sig_pairs.head(10)[["Kategori_1", "Kategori_2", "P_Adjusted", "Lebih_Tinggi"]]
            st.dataframe(t1, hide_index=True,
                         column_config={"P_Adjusted": st.column_config.NumberColumn(format="%.3e")})
        with r_:
            st.markdown("**10 pasangan dengan selisih mean rank terbesar**")
            t2 = sig_pairs.sort_values("Selisih_Mean_Rank", ascending=False).head(10)[
                ["Kategori_1", "Kategori_2", "Selisih_Mean_Rank", "Lebih_Tinggi"]]
            st.dataframe(t2, hide_index=True,
                         column_config={"Selisih_Mean_Rank": st.column_config.NumberColumn(format="%.1f")})
        note("P-value terkecil = bukti statistik terkuat; selisih mean rank terbesar = jarak peringkat terjauh. "
             "Keduanya menjawab pertanyaan yang berbeda.", "Dua sudut pandang")

        if len(sig_pairs):
            cnt = pd.concat([sig_pairs["Lebih_Tinggi"]]).value_counts().reset_index()
            cnt.columns = ["AttractionType", "Menang_Pada_Pasangan_Signifikan"]
            fig = px.bar(cnt.sort_values("Menang_Pada_Pasangan_Signifikan"), x="Menang_Pada_Pasangan_Signifikan",
                         y="AttractionType", orientation="h", color_discrete_sequence=[TEAL],
                         title="Berapa kali tiap jenis destinasi menjadi pihak dengan mean rank lebih tinggi (pada pasangan signifikan)")
            fig.update_yaxes(title="")
            show(style(fig, 460, False))

        with st.expander("🔎 Bandingkan dua jenis destinasi"):
            cc = st.columns(2)
            ka = cc[0].selectbox("Jenis A", order, index=0)
            kb = cc[1].selectbox("Jenis B", order, index=len(order) - 1)
            if ka != kb:
                pv = float(mat.loc[ka, kb])
                ra, rb = rs.set_index("AttractionType").loc[ka], rs.set_index("AttractionType").loc[kb]
                hi = ka if ra["Mean_Rank"] > rb["Mean_Rank"] else kb
                st.markdown(f"p-value terkoreksi = **{fmt_p(pv)}** → "
                            f"{'**berbeda signifikan**' if pv < alpha else 'tidak berbeda signifikan'}. "
                            f"Mean rank lebih tinggi: **{hi}** ({idn(ra['Mean_Rank'], 1)} vs {idn(rb['Mean_Rank'], 1)}).")
            else:
                st.info("Pilih dua jenis yang berbeda.")
        with st.expander("📋 Matriks p-value lengkap"):
            st.dataframe(mat.round(5))
        csv_button(pairs.drop(columns=["Signifikan"]), "dunn_seluruh_pasangan.csv", key="dl_dunn")

    # ---- 6. Mean rank
    with tabs[5]:
        mat, rs, pairs = f_dunn(sig, a, int(seed), method)
        fig = px.bar(rs.sort_values("Mean_Rank"), x="Mean_Rank", y="AttractionType", orientation="h", color="Mean_Rating",
                     color_continuous_scale="RdYlGn", range_color=[3.4, 4.8],
                     title="Mean rank rating per jenis destinasi (warna = rata-rata rating)",
                     hover_data=["Jumlah", "Median_Rating"])
        fig.update_yaxes(title="")
        show(style(fig, 560))
        top, bot = rs.iloc[0], rs.iloc[-1]
        insight(f"<b>{top['AttractionType']}</b> menempati mean rank tertinggi ({idn(top['Mean_Rank'], 1)}; rata-rata rating {idn(top['Mean_Rating'], 3)}), "
                f"sedangkan <b>{bot['AttractionType']}</b> terendah ({idn(bot['Mean_Rank'], 1)}; rata-rata rating {idn(bot['Mean_Rating'], 3)}).",
                "Peringkat relatif")
        st.dataframe(rs.round(3), hide_index=True)
        csv_button(rs, "mean_rank.csv", key="dl_rank")

    # ---- 7. Kestabilan
    with tabs[6]:
        txt = st.text_input("Daftar random seed (pisahkan dengan koma)", "42, 123, 2026, 7, 21, 50, 100, 200, 500, 1000")
        try:
            seeds = tuple(int(x) for x in txt.replace(";", ",").split(",") if x.strip())
        except ValueError:
            seeds = ()
            warn("Format seed tidak valid. Gunakan bilangan bulat dipisahkan koma.")
        if seeds:
            with st.spinner(f"Menjalankan {len(seeds)} uji Kruskal-Wallis..."):
                sdf = f_sens(sig, a, seeds)
            ok = int((sdf["P_Value"] < alpha).sum())
            c = st.columns(4)
            kpi(c[0], "Jumlah uji", idn(len(sdf), 0))
            kpi(c[1], "Tolak H₀", f"{ok} / {len(sdf)}", warm=True)
            kpi(c[2], "Rentang H", f"{idn(sdf['H_Statistic'].min(), 0)} - {idn(sdf['H_Statistic'].max(), 0)}")
            kpi(c[3], "Rentang ε²", f"{idn(sdf['Epsilon_Squared'].min(), 4)} - {idn(sdf['Epsilon_Squared'].max(), 4)}", warm=True)
            st.write("")
            fig = make_subplots(specs=[[{"secondary_y": True}]])
            fig.add_trace(go.Bar(x=sdf["Random_Seed"].astype(str), y=sdf["H_Statistic"], name="H statistik",
                                 marker_color="rgba(20,184,166,.55)"), secondary_y=False)
            fig.add_trace(go.Scatter(x=sdf["Random_Seed"].astype(str), y=sdf["Epsilon_Squared"], name="ε²",
                                     mode="lines+markers", line=dict(color=CORAL, width=3)), secondary_y=True)
            fig.update_yaxes(title_text="H", secondary_y=False)
            fig.update_yaxes(title_text="ε²", secondary_y=True)
            fig.update_xaxes(title="Random seed")
            fig.update_layout(title="Kestabilan hasil terhadap pemilihan sampel acak", legend=dict(orientation="h", y=1.12))
            show(style(fig, 420))
            if ok == len(sdf):
                insight(f"Seluruh <b>{len(sdf)}</b> variasi sampel menghasilkan keputusan <b>Tolak H₀</b>. Kesimpulan adanya perbedaan "
                        "distribusi rating antarjenis destinasi bersifat <b>stabil</b> terhadap pilihan transaksi acak.", "Hasil stabil")
            else:
                warn(f"Hanya {ok} dari {len(sdf)} sampel yang menolak H₀. Kesimpulan belum sepenuhnya stabil.")
            st.dataframe(sdf.round(6), hide_index=True)
            csv_button(sdf, "uji_kestabilan.csv", key="dl_sens")


# =============================================================================
# HALAMAN: KESIMPULAN
# =============================================================================
def page_conclusion():
    require_data()
    if not HAS_POSTHOC:
        warn("Paket scikit-posthocs diperlukan."); st.stop()
    section("🏁 Kesimpulan & Rekomendasi", "Ringkasan temuan yang dihitung langsung dari data yang sedang dimuat.")
    sig, a = st.session_state["sig"], st.session_state["analysis"]
    d = f_desc(sig, a)
    r0, r1 = f_kw(sig, a, None), f_kw(sig, a, 42)
    mat, rs, pairs = f_dunn(sig, a, 42, "bonferroni")
    sp_ = pairs[pairs["P_Adjusted"] < 0.05]
    sens = f_sens(sig, a, (42, 123, 2026, 7, 21, 50, 100, 200, 500, 1000))
    tinggi, rendah = d.iloc[0], d.iloc[-1]
    ramai = d.sort_values("Jumlah", ascending=False).iloc[0]
    top2 = d.sort_values("Jumlah", ascending=False).iloc[1]

    c = st.columns(4)
    kpi(c[0], "Transaksi dianalisis", idn(len(a), 0))
    kpi(c[1], "Kruskal-Wallis (per pengguna)", f"H = {idn(r1['H'], 1)}", f"p {fmt_p(r1['p'])}")
    kpi(c[2], "Ukuran efek ε²", idn(r1["eps"], 4), eps_label(r1["eps"]), warm=True)
    kpi(c[3], "Pasangan Dunn signifikan", f"{len(sp_)} / {len(pairs)}", f"{idn(len(sp_) / len(pairs) * 100, 1)}%", warm=True)
    st.write("")

    st.markdown("### 📌 Temuan utama")
    st.markdown(
        f"1. **Popularitas ≠ kualitas.** *{ramai['AttractionType']}* paling banyak dikunjungi ({idn(ramai['Jumlah'], 0)} transaksi, rata-rata rating "
        f"{idn(ramai['Mean'], 3)}), disusul *{top2['AttractionType']}* ({idn(top2['Jumlah'], 0)} transaksi, rata-rata {idn(top2['Mean'], 3)}).\n"
        f"2. **Rating tertinggi dan terendah.** *{tinggi['AttractionType']}* memiliki rata-rata rating tertinggi ({idn(tinggi['Mean'], 3)}), "
        f"*{rendah['AttractionType']}* terendah ({idn(rendah['Mean'], 3)}).\n"
        f"3. **Perbedaan signifikan.** Kruskal-Wallis atas seluruh transaksi: H = {idn(r0['H'], 3)}, p {fmt_p(r0['p'])}. Setelah satu transaksi per pengguna "
        f"(n = {idn(r1['n'], 0)}): H = {idn(r1['H'], 3)}, p {fmt_p(r1['p'])}, ε² = {idn(r1['eps'], 4)} ({eps_label(r1['eps'])}).\n"
        f"4. **Perbedaan berpasangan.** Uji Dunn-Bonferroni menemukan **{len(sp_)} dari {len(pairs)}** pasangan berbeda signifikan.\n"
        f"5. **Stabil.** {int((sens['P_Value'] < 0.05).sum())} dari {len(sens)} random seed menghasilkan keputusan Tolak H₀ "
        f"(ε² {idn(sens['Epsilon_Squared'].min(), 4)} - {idn(sens['Epsilon_Squared'].max(), 4)}).")

    st.markdown("### 🧭 Rekomendasi bagi pengelola destinasi")
    lo3 = d[d["Jumlah"] >= 100].sort_values("Mean").head(3)["AttractionType"].tolist()
    hi3 = d[d["Jumlah"] >= 100].sort_values("Mean", ascending=False).head(3)["AttractionType"].tolist()
    l, r = st.columns(2)
    with l:
        st.markdown('<div class="note"><b>✅ Pertahankan</b><br>Jaga standar layanan pada kategori dengan penilaian relatif tinggi: '
                    f"<b>{', '.join(hi3)}</b>. Jadikan praktik terbaik di sana sebagai acuan bagi kategori lain.</div>", unsafe_allow_html=True)
    with r:
        st.markdown('<div class="insight"><b>🔧 Prioritas evaluasi</b><br>Telusuri keluhan dan kualitas fasilitas pada kategori dengan rata-rata rating '
                    f"relatif rendah (minimal 100 transaksi): <b>{', '.join(lo3)}</b>.</div>", unsafe_allow_html=True)

    st.markdown("### ⚠️ Keterbatasan")
    st.markdown(
        "- Rating bersifat **ordinal** dan menceng ke kanan, sehingga rata-rata dilengkapi median dan peringkat.\n"
        "- **Transaksi berulang** dari pengguna yang sama melanggar independensi. Penanganan dengan satu sampel per pengguna mengurangi jumlah data.\n"
        "- Kategori kecil (misalnya Spas, Speciality Museums, Neighborhoods) memiliki sampel sangat sedikit.\n"
        "- **Atribut geografis tingkat kota tidak konsisten** dengan tabel referensi, sehingga tidak dipakai sebagai dasar analisis utama.\n"
        "- Hasil menunjukkan **asosiasi**, bukan hubungan sebab-akibat; ε² bukan persentase variasi yang dijelaskan secara kausal.\n"
        "- Data bersumber dari ulasan TripAdvisor sehingga rentan **bias seleksi** (hanya wisatawan yang menulis ulasan).")

    st.markdown("### 📦 Unduh hasil analisis")
    inc = st.checkbox("Sertakan master dataset lengkap (file lebih besar, proses lebih lama)", value=False)
    if st.button("🧾 Susun file Excel hasil analisis", type="primary"):
        with st.spinner("Menyusun workbook..."):
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as w:
                if inc:
                    st.session_state["master"].to_excel(w, sheet_name="Master_Dataset", index=False)
                a.to_excel(w, sheet_name="Data_Analisis", index=False)
                sample_users(sig, a, 42).to_excel(w, sheet_name="Data_Per_Pengguna", index=False)
                d.to_excel(w, sheet_name="Deskriptif_Attraction", index=False)
                sp_.sort_values("P_Adjusted").to_excel(w, sheet_name="Dunn_Signifikan", index=False)
                rs.to_excel(w, sheet_name="Mean_Rank", index=False)
                sens.to_excel(w, sheet_name="Uji_Kestabilan", index=False)
                mat.to_excel(w, sheet_name="Matriks_Dunn")
            st.session_state["xlsx_out"] = buf.getvalue()
    if "xlsx_out" in st.session_state:
        st.download_button("⬇️ Unduh Hasil_Analisis_FPADS_2026.xlsx", st.session_state["xlsx_out"],
                           file_name="Hasil_Analisis_FPADS_2026.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# =============================================================================
# NAVIGASI
# =============================================================================
PAGES = {
    "🏠 Beranda": page_home,
    "📂 Data & Unggah": page_data,
    "🧹 Kualitas Data": page_quality,
    "📊 Eksplorasi": page_eda,
    "⏱️ Tren & Musiman": page_time,
    "🧪 Uji Statistik": page_stats,
    "🏁 Kesimpulan": page_conclusion,
}


def main():
    try_autoload()
    with st.sidebar:
        st.markdown("## 🌴 Tourism Rating Lab")
        st.caption("Final Project ADS · Kelompok 13")
        page = st.radio("Navigasi", list(PAGES.keys()), label_visibility="collapsed")
        st.divider()
        if "master" in st.session_state:
            m = st.session_state["master"]
            st.success(f"Data aktif\n\n{len(m):,} transaksi")
            st.caption("Sumber: " + st.session_state.get("source", "-"))
        else:
            st.warning("Belum ada data dimuat")
        st.divider()
        st.caption("Metode: Kruskal-Wallis · ε² · Dunn-Bonferroni · Spearman")
    PAGES[page]()


main()
