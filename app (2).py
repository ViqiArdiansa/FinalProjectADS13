import io
import itertools
import warnings

import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from scipy.stats import kruskal, spearmanr

warnings.filterwarnings("ignore")

st.set_page_config(
    page_title="Final Project Analisis Data",
    page_icon="🌍",
    layout="wide"
)

MONTH_NAMES = {
    1: "Januari", 2: "Februari", 3: "Maret", 4: "April",
    5: "Mei", 6: "Juni", 7: "Juli", 8: "Agustus",
    9: "September", 10: "Oktober", 11: "November", 12: "Desember"
}

REQUIRED_TABLES = [
    "City_Cities", "Continent_Continents", "Country_Countries",
    "Item_Item", "Mode_VisitingMode", "Region_Regions",
    "Transaction_Transaction", "Type_Types", "User_User"
]

st.title("🌍 Final Project Analisis Data Pariwisata")
st.caption("Dashboard eksplorasi transaksi, karakteristik destinasi, rating, dan tren wisata.")

with st.sidebar:
    st.header("Unggah Dataset")
    uploaded = st.file_uploader(
        "Unggah satu file Excel (.xlsx) yang berisi sembilan sheet dataset",
        type=["xlsx"]
    )
    st.caption(
        "Nama sheet yang diperlukan: " + ", ".join(REQUIRED_TABLES)
    )
    st.divider()
    st.markdown("**Tahapan analisis**")
    st.markdown(
        "1. Data understanding\n"
        "2. Validasi dan penggabungan data\n"
        "3. Visualisasi transaksi\n"
        "4. Analisis rating\n"
        "5. Analisis tren waktu\n"
        "6. Ekspor hasil"
    )

@st.cache_data(show_spinner=False)
def load_excel(file_bytes):
    excel = pd.ExcelFile(io.BytesIO(file_bytes))
    return {sheet: pd.read_excel(excel, sheet_name=sheet) for sheet in excel.sheet_names}

def build_master(data):
    missing = [name for name in REQUIRED_TABLES if name not in data]
    if missing:
        raise ValueError(
            "Sheet berikut tidak ditemukan: " + ", ".join(missing) +
            ". Pastikan nama sheet sama dengan nama yang tercantum pada petunjuk."
        )

    transaction = data["Transaction_Transaction"].copy()
    user = data["User_User"].copy()
    item = data["Item_Item"].copy()
    mode = data["Mode_VisitingMode"].copy()
    city = data["City_Cities"].copy()
    country = data["Country_Countries"].copy()
    region = data["Region_Regions"].copy()
    continent = data["Continent_Continents"].copy()
    types = data["Type_Types"].copy()

    master = transaction.merge(user, on="UserId", how="left")
    master = master.merge(item, on="AttractionId", how="left")
    master = master.merge(
        mode, left_on="VisitMode", right_on="VisitModeId", how="left"
    )
    master = master.merge(types, on="AttractionTypeId", how="left")

    user_city = city.rename(columns={
        "CityId": "UserCityId",
        "CityName": "UserCityName",
        "CountryId": "UserCityCountryId"
    })
    master = master.merge(user_city, left_on="CityId", right_on="UserCityId", how="left")

    country_selected = country.rename(columns={"RegionId": "CountryRegionId"})
    master = master.merge(country_selected, on="CountryId", how="left")

    region_selected = region.rename(columns={
        "RegionId": "UserRegionId",
        "ContentId": "RegionContinentId"
    })
    master = master.merge(region_selected, left_on="RegionId", right_on="UserRegionId", how="left")
    master = master.merge(continent, on="ContenentId", how="left")

    attraction_city = city.rename(columns={
        "CityId": "AttractionCityId",
        "CityName": "AttractionCityName",
        "CountryId": "AttractionCityCountryId"
    })
    master = master.merge(attraction_city, on="AttractionCityId", how="left")
    return master

def make_analysis(master):
    required = ["UserId", "Rating", "AttractionType", "VisitYear", "VisitMonth"]
    missing = [c for c in required if c not in master.columns]
    if missing:
        raise ValueError("Kolom penting tidak ditemukan setelah penggabungan: " + ", ".join(missing))
    cols = ["UserId", "Rating", "AttractionType", "VisitYear", "VisitMonth"]
    for c in ["VisitMode_y", "Country", "Contenent"]:
        if c in master.columns:
            cols.append(c)
    analysis = master[cols].copy()
    if "VisitMode_y" in analysis.columns:
        analysis = analysis.rename(columns={"VisitMode_y": "VisitMode"})
    for c in ["Rating", "VisitYear", "VisitMonth"]:
        analysis[c] = pd.to_numeric(analysis[c], errors="coerce")
    analysis["AttractionType"] = analysis["AttractionType"].astype("string")
    return analysis

def create_time_data(analysis):
    ts = analysis.dropna(subset=["VisitYear", "VisitMonth", "Rating"]).copy()
    ts = ts[
        ts["VisitYear"].between(1900, 2100) &
        ts["VisitMonth"].between(1, 12)
    ]
    ts["Tanggal"] = pd.to_datetime(
        dict(
            year=ts["VisitYear"].astype(int),
            month=ts["VisitMonth"].astype(int),
            day=1
        ),
        errors="coerce"
    )
    ts = ts.dropna(subset=["Tanggal"])
    monthly = (
        ts.groupby("Tanggal")
        .agg(
            Jumlah_Transaksi=("Rating", "count"),
            Rata_Rata_Rating=("Rating", "mean"),
            Median_Rating=("Rating", "median"),
            Standar_Deviasi=("Rating", "std")
        )
        .reset_index()
        .sort_values("Tanggal")
    )
    annual = (
        ts.groupby("VisitYear")
        .agg(
            Jumlah_Transaksi=("Rating", "count"),
            Rata_Rata_Rating=("Rating", "mean"),
            Median_Rating=("Rating", "median"),
            Standar_Deviasi=("Rating", "std")
        )
        .reset_index()
        .sort_values("VisitYear")
    )
    seasonal = (
        ts.groupby("VisitMonth")
        .agg(
            Jumlah_Transaksi=("Rating", "count"),
            Rata_Rata_Rating=("Rating", "mean"),
            Median_Rating=("Rating", "median")
        )
        .reindex(range(1, 13))
        .reset_index()
    )
    seasonal["Nama_Bulan"] = seasonal["VisitMonth"].map(MONTH_NAMES)
    return ts, monthly, annual, seasonal

def make_excel_bytes(sheets):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            if frame is not None:
                frame.to_excel(writer, sheet_name=name[:31], index=True if name in ["Mean_Rank", "Matriks_Dunn"] else False)
    output.seek(0)
    return output.getvalue()

if uploaded is None:
    st.info("Unggah file Excel untuk memulai analisis.")
    st.markdown(
        "File Excel perlu memuat sembilan sheet: " +
        ", ".join(f"`{x}`" for x in REQUIRED_TABLES) + "."
    )
    st.stop()

try:
    data = load_excel(uploaded.getvalue())
    master = build_master(data)
    analysis = make_analysis(master)
    ts, monthly, annual, seasonal = create_time_data(analysis)
except Exception as exc:
    st.error(f"Dataset belum dapat diproses: {exc}")
    st.stop()

# Sampel satu transaksi per pengguna mengikuti pendekatan notebook (random_state=42).
user_level = (
    analysis.dropna(subset=["UserId", "Rating", "AttractionType"])
    .groupby("UserId", group_keys=False)
    .sample(n=1, random_state=42)
    .reset_index(drop=True)
)
user_level["Rating_Rank"] = user_level["Rating"].rank(method="average")

rank_summary = (
    user_level.groupby("AttractionType")
    .agg(
        Jumlah=("Rating", "count"),
        Mean_Rating=("Rating", "mean"),
        Median_Rating=("Rating", "median"),
        Mean_Rank=("Rating_Rank", "mean")
    )
    .sort_values("Mean_Rank", ascending=False)
)
rank_export = rank_summary.reset_index()
rank_export.insert(0, "Peringkat", range(1, len(rank_export) + 1))

destination_summary = (
    analysis.dropna(subset=["AttractionType", "Rating"])
    .groupby("AttractionType")["Rating"]
    .agg(
        Jumlah_Transaksi="count",
        Mean_Rating="mean",
        Median_Rating="median",
        Std="std",
        Minimum="min",
        Maksimum="max"
    )
    .reset_index()
    .sort_values("Mean_Rating", ascending=False)
)

# Inferential analysis based on one randomly selected transaction per user.
rating_groups = [
    g["Rating"].dropna().values
    for _, g in user_level.groupby("AttractionType")
    if g["Rating"].notna().sum() > 0
]
H_statistic, p_value = (np.nan, np.nan)
epsilon_squared = np.nan
if len(rating_groups) >= 2:
    H_statistic, p_value = kruskal(*rating_groups)
    n = len(user_level)
    k = user_level["AttractionType"].nunique()
    if n > k:
        epsilon_squared = (H_statistic - k + 1) / (n - k)

# Dunn post-hoc, if scikit-posthocs is installed.
dunn_matrix = None
dunn_significant = pd.DataFrame()
try:
    import scikit_posthocs as sp
    if len(rating_groups) >= 2:
        dunn_matrix = sp.posthoc_dunn(
            user_level, val_col="Rating",
            group_col="AttractionType", p_adjust="bonferroni"
        )
        pairs = []
        cats = list(dunn_matrix.index)
        rank_dict = rank_summary["Mean_Rank"].to_dict()
        for i in range(len(cats)):
            for j in range(i + 1, len(cats)):
                pv = dunn_matrix.iloc[i, j]
                if pv < 0.05:
                    c1, c2 = cats[i], cats[j]
                    pairs.append({
                        "Kategori_1": c1,
                        "Kategori_2": c2,
                        "P_Value_Adjusted": pv,
                        "Mean_Rank_1": rank_dict.get(c1, np.nan),
                        "Mean_Rank_2": rank_dict.get(c2, np.nan),
                        "Kategori_Mean_Rank_Lebih_Tinggi":
                            c1 if rank_dict.get(c1, -np.inf) > rank_dict.get(c2, -np.inf) else c2
                    })
        dunn_significant = pd.DataFrame(pairs).sort_values(
            "P_Value_Adjusted"
        ) if pairs else pd.DataFrame()
except ImportError:
    pass

tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "Ringkasan & Data", "Visualisasi Umum", "Analisis Rating",
    "Tren Waktu", "Atraksi & Heatmap", "Unduh Hasil"
])

with tab1:
    st.subheader("Ringkasan Dataset")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Jumlah transaksi", f"{len(master):,}")
    c2.metric("Pengguna unik", f"{master['UserId'].nunique():,}")
    c3.metric("Jenis atraksi", f"{master['AttractionType'].nunique():,}")
    c4.metric("Jumlah variabel master", f"{master.shape[1]:,}")
    st.write("Penggabungan sembilan tabel referensi menggunakan pendekatan left join.")
    st.write(f"Jumlah transaksi awal: **{len(data['Transaction_Transaction']):,}**")
    st.write(f"Jumlah transaksi setelah penggabungan: **{len(master):,}**")
    st.markdown("#### Struktur sheet yang diunggah")
    info = pd.DataFrame([
        {
            "Dataset": name,
            "Jumlah Baris": df.shape[0],
            "Jumlah Kolom": df.shape[1],
            "Missing Values": int(df.isna().sum().sum()),
            "Duplikasi Baris": int(df.duplicated().sum())
        }
        for name, df in data.items()
    ])
    st.dataframe(info, use_container_width=True)
    st.markdown("#### Struktur master dataset")
    structure = pd.DataFrame({
        "Variabel": master.columns,
        "Tipe Data": master.dtypes.astype(str).values,
        "Jumlah Missing": master.isna().sum().values,
        "Persentase Missing (%)": (master.isna().mean().values * 100).round(2)
    })
    st.dataframe(structure, use_container_width=True)
    st.markdown("#### Preview master dataset")
    st.dataframe(master.head(20), use_container_width=True)
    st.markdown("#### Statistik deskriptif")
    st.dataframe(master.describe(include="all").T, use_container_width=True)

with tab2:
    st.subheader("Visualisasi Umum")
    left, right = st.columns(2)
    with left:
        year_counts = master["VisitYear"].value_counts().sort_index().rename_axis("Tahun").reset_index(name="Jumlah Transaksi")
        st.plotly_chart(px.bar(year_counts, x="Tahun", y="Jumlah Transaksi", title="Distribusi Transaksi Berdasarkan Tahun"), use_container_width=True)
    with right:
        month_counts = master["VisitMonth"].value_counts().sort_index().rename_axis("Bulan").reset_index(name="Jumlah Transaksi")
        month_counts["Nama Bulan"] = month_counts["Bulan"].map(MONTH_NAMES)
        st.plotly_chart(px.bar(month_counts, x="Nama Bulan", y="Jumlah Transaksi", title="Distribusi Transaksi Berdasarkan Bulan"), use_container_width=True)
    type_counts = master["AttractionType"].value_counts().sort_values().rename_axis("Jenis Destinasi").reset_index(name="Jumlah Transaksi")
    st.plotly_chart(px.bar(type_counts, x="Jumlah Transaksi", y="Jenis Destinasi", orientation="h", title="Distribusi Transaksi Berdasarkan Jenis Destinasi"), use_container_width=True)
    if "Country" in master.columns:
        country_counts = master["Country"].value_counts().head(10).sort_values().rename_axis("Negara").reset_index(name="Jumlah Transaksi")
        st.plotly_chart(px.bar(country_counts, x="Jumlah Transaksi", y="Negara", orientation="h", title="10 Negara Asal Wisatawan dengan Transaksi Terbanyak"), use_container_width=True)
    if "Contenent" in master.columns:
        continent_counts = master["Contenent"].value_counts().rename_axis("Benua").reset_index(name="Jumlah Transaksi")
        st.plotly_chart(px.bar(continent_counts, x="Benua", y="Jumlah Transaksi", title="Distribusi Transaksi Berdasarkan Benua"), use_container_width=True)
    rating_counts = analysis["Rating"].value_counts().sort_index().rename_axis("Rating").reset_index(name="Jumlah Transaksi")
    st.plotly_chart(px.bar(rating_counts, x="Rating", y="Jumlah Transaksi", title="Distribusi Rating Destinasi Wisata"), use_container_width=True)

with tab3:
    st.subheader("Analisis Rating Berdasarkan Jenis Atraksi")
    c1, c2, c3 = st.columns(3)
    c1.metric("H-statistic Kruskal-Wallis", f"{H_statistic:,.3f}" if pd.notna(H_statistic) else "Tidak tersedia")
    c2.metric("P-value", f"{p_value:.4g}" if pd.notna(p_value) else "Tidak tersedia")
    c3.metric("Epsilon squared", f"{epsilon_squared:.4f}" if pd.notna(epsilon_squared) else "Tidak tersedia")
    if pd.notna(p_value):
        if p_value < 0.05:
            st.success("Keputusan: Tolak H₀. Terdapat perbedaan distribusi rating yang signifikan secara statistik antarjenis atraksi.")
        else:
            st.info("Keputusan: Gagal menolak H₀. Belum terdapat bukti perbedaan distribusi rating yang signifikan.")
    st.caption("Pengujian menggunakan satu transaksi yang dipilih secara acak dari setiap pengguna (random_state=42), mengikuti pendekatan notebook.")
    st.markdown("#### Statistik deskriptif rating")
    st.dataframe(destination_summary.round(4), use_container_width=True)
    st.markdown("#### Mean rank rating")
    st.plotly_chart(px.bar(
        rank_export.sort_values("Mean_Rank"),
        x="Mean_Rank", y="AttractionType", orientation="h",
        title="Mean Rank Rating Berdasarkan Jenis Destinasi"
    ), use_container_width=True)
    st.dataframe(rank_export.round(4), use_container_width=True)
    if dunn_matrix is not None:
        st.markdown("#### Hasil Dunn post-hoc (Bonferroni)")
        st.caption(f"Pasangan signifikan pada α = 0,05: {len(dunn_significant)}")
        if not dunn_significant.empty:
            st.dataframe(dunn_significant.round(6), use_container_width=True)
        with st.expander("Lihat matriks Dunn lengkap"):
            st.dataframe(dunn_matrix, use_container_width=True)
    else:
        st.warning("Uji Dunn belum dijalankan karena paket scikit-posthocs belum tersedia. Instal dengan: pip install scikit-posthocs")

with tab4:
    st.subheader("Analisis Tren Waktu")
    if not monthly.empty:
        st.plotly_chart(px.line(monthly, x="Tanggal", y="Jumlah_Transaksi", markers=True, title="Tren Jumlah Transaksi Wisata per Bulan"), use_container_width=True)
        st.plotly_chart(px.line(monthly, x="Tanggal", y="Rata_Rata_Rating", markers=True, title="Tren Rata-Rata Rating Wisata per Bulan"), use_container_width=True)
    left, right = st.columns(2)
    with left:
        st.plotly_chart(px.bar(seasonal, x="Nama_Bulan", y="Jumlah_Transaksi", title="Distribusi Jumlah Transaksi Berdasarkan Bulan"), use_container_width=True)
    with right:
        st.plotly_chart(px.line(seasonal, x="Nama_Bulan", y="Rata_Rata_Rating", markers=True, title="Pola Rata-Rata Rating Wisata Berdasarkan Bulan"), use_container_width=True)
    st.markdown("#### Ringkasan agregasi bulanan")
    st.dataframe(monthly.round(4), use_container_width=True)
    st.markdown("#### Korelasi Spearman jumlah transaksi dan rata-rata rating")
    if len(monthly.dropna(subset=["Jumlah_Transaksi", "Rata_Rata_Rating"])) >= 2:
        rho, corr_p = spearmanr(monthly["Jumlah_Transaksi"], monthly["Rata_Rata_Rating"], nan_policy="omit")
        a, b = st.columns(2)
        a.metric("Spearman rho", f"{rho:.4f}")
        b.metric("P-value", f"{corr_p:.4g}")
        st.plotly_chart(px.scatter(monthly, x="Jumlah_Transaksi", y="Rata_Rata_Rating", title="Hubungan Jumlah Transaksi dengan Rata-Rata Rating"), use_container_width=True)
    st.markdown("#### Agregasi tahunan")
    st.dataframe(annual.round(4), use_container_width=True)

with tab5:
    st.subheader("Analisis Jenis Atraksi")
    top_n = st.slider("Jumlah kategori teratas berdasarkan transaksi", 3, min(15, max(3, analysis["AttractionType"].nunique())), 5)
    top_types = analysis["AttractionType"].value_counts().head(top_n).index.tolist()
    filtered = ts[ts["AttractionType"].isin(top_types)].copy()
    annual_attr = (
        filtered.groupby(["VisitYear", "AttractionType"])
        .agg(
            Jumlah_Transaksi=("Rating", "count"),
            Rata_Rata_Rating=("Rating", "mean"),
            Median_Rating=("Rating", "median")
        ).reset_index()
    )
    st.plotly_chart(px.line(
        annual_attr, x="VisitYear", y="Rata_Rata_Rating",
        color="AttractionType", markers=True,
        title=f"Tren Rata-Rata Rating {top_n} Jenis Atraksi dengan Transaksi Terbanyak"
    ), use_container_width=True)
    st.markdown("#### Heatmap rata-rata rating berdasarkan jenis atraksi dan tahun")
    min_year = int(ts["VisitYear"].min())
    max_year = int(ts["VisitYear"].max())
    y1, y2 = st.slider("Rentang tahun heatmap", min_value=min_year, max_value=max_year, value=(max(min_year, 2013), min(max_year, 2019)) if min_year <= 2019 and max_year >= 2013 else (min_year, max_year))
    heat = (
        ts[ts["VisitYear"].between(y1, y2)]
        .groupby(["AttractionType", "VisitYear"])["Rating"]
        .mean().unstack()
    )
    if not heat.empty:
        fig = px.imshow(heat, text_auto=".2f", aspect="auto", color_continuous_scale="YlGnBu", zmin=3, zmax=5,
                        labels=dict(x="Tahun", y="Jenis Atraksi", color="Rata-rata Rating"),
                        title=f"Heatmap Rata-Rata Rating Berdasarkan Jenis Atraksi ({y1}–{y2})")
        st.plotly_chart(fig, use_container_width=True)
        st.dataframe(heat.round(3), use_container_width=True)
    st.markdown("#### Ringkasan rating tahunan per jenis atraksi")
    st.dataframe(annual_attr.round(4), use_container_width=True)

with tab6:
    st.subheader("Unduh Hasil Analisis")
    st.write("File Excel berisi master dataset, data analisis, sampel per pengguna, ringkasan rating, mean rank, agregasi waktu, dan hasil uji lanjut jika tersedia.")
    sheets = {
        "Master_Dataset": master,
        "Data_Analisis": analysis,
        "Data_Per_Pengguna": user_level,
        "Deskriptif_Attraction": destination_summary,
        "Mean_Rank": rank_summary,
        "Agregasi_Bulanan": monthly,
        "Agregasi_Tahunan": annual,
        "Distribusi_Bulanan": seasonal,
        "Dunn_Signifikan": dunn_significant,
        "Matriks_Dunn": dunn_matrix
    }
    try:
        xlsx_bytes = make_excel_bytes(sheets)
        st.download_button(
            "⬇️ Unduh Hasil_Analisis_FPADS_2026.xlsx",
            data=xlsx_bytes,
            file_name="Hasil_Analisis_FPADS_2026.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as exc:
        st.error(f"Gagal menyiapkan file Excel: {exc}")

    st.download_button(
        "⬇️ Unduh master dataset (CSV)",
        data=master.to_csv(index=False).encode("utf-8-sig"),
        file_name="Master_Dataset.csv",
        mime="text/csv"
    )

st.sidebar.success("Dataset berhasil diproses.")
st.sidebar.caption(f"Master dataset: {master.shape[0]:,} baris × {master.shape[1]} kolom")
