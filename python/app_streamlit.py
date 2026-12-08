# -*- coding: utf-8 -*-
"""
===============================================================================
SISTEM DATA PREPROCESSING DINAMIS & GENERAL-PURPOSE (DATA MINING)
===============================================================================
Cara menjalankan:
    pip install streamlit pandas numpy
    streamlit run python/app_streamlit.py
===============================================================================
"""

import os
import streamlit as st
import pandas as pd
import numpy as np

st.set_page_config(
    page_title="Dynamic Data Preprocessing System — Data Mining",
    layout="wide"
)

DATA_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")


def rapikan_nama_kolom(nama: str) -> str:
    return " ".join(str(nama).replace("_", " ").strip().split())


def deteksi_skema_dinamis(df: pd.DataFrame):
    df_work = df.copy()
    df_work.columns = [rapikan_nama_kolom(c) for c in df_work.columns]
    kolom_numerik = []
    kolom_kategorikal = []

    for col in df_work.columns:
        if df_work[col].dtype == object:
            s_clean = df_work[col].astype(str).str.strip()
            df_work[col] = df_work[col].mask(s_clean.isin(["", "nan", "NaN", "null", "NULL", "None"]))

        if pd.api.types.is_numeric_dtype(df_work[col]) and not pd.api.types.is_bool_dtype(df_work[col]):
            kolom_numerik.append(col)
        else:
            non_null = df_work[col].dropna()
            if len(non_null) > 0:
                converted = pd.to_numeric(non_null, errors="coerce")
                if (converted.notna().sum() / len(non_null)) >= 0.85:
                    df_work[col] = pd.to_numeric(df_work[col], errors="coerce")
                    kolom_numerik.append(col)
                else:
                    kolom_kategorikal.append(col)
            else:
                kolom_kategorikal.append(col)

    return df_work, kolom_numerik, kolom_kategorikal


st.title("Dynamic Data Preprocessing System")
st.caption("Sistem pembersihan, integrasi, transformasi, dan reduksi data CSV secara dinamis untuk persiapan Data Mining.")

st.sidebar.header("1. Sumber Dataset CSV")
mode_sumber = st.sidebar.radio(
    "Pilih Sumber Data:",
    ["Dataset Bawaan (data/dataset_kotor.csv)", "Unggah File CSV Sendiri"]
)

if mode_sumber == "Unggah File CSV Sendiri":
    uploaded_file = st.sidebar.file_uploader("Pilih file CSV:", type=["csv", "txt"])
    if uploaded_file is not None:
        df_input = pd.read_csv(uploaded_file, sep=None, engine="python")
        nama_sumber = uploaded_file.name
    else:
        st.info("Silakan unggah file CSV pada panel sebelah kiri.")
        st.stop()
else:
    default_path = os.path.join(DATA_DIR, "dataset_kotor.csv")
    df_input = pd.read_csv(default_path, sep=None, engine="python")
    nama_sumber = "data/dataset_kotor.csv"

df_raw, raw_num_cols, raw_cat_cols = deteksi_skema_dinamis(df_input)

# 1. DYNAMIC SCHEMA & DATA INSPECTION
st.subheader("1. Dynamic Schema & Data Inspection")
baris_awal, kolom_awal = df_raw.shape
duplikat_awal = int(df_raw.duplicated().sum())
total_nan_awal = int(df_raw.isna().sum().sum())

c1, c2, c3, c4 = st.columns(4)
c1.metric("Total Baris Awal", f"{baris_awal:,}")
c2.metric("Total Kolom Awal", f"{kolom_awal}")
c3.metric("Baris Duplikat", f"{duplikat_awal:,}")
c4.metric("Total Missing Value (NaN)", f"{total_nan_awal:,}")

inspeksi_df = pd.DataFrame({
    "Nama Kolom": df_raw.columns,
    "Kelompok Tipe": ["Numerik" if c in raw_num_cols else "Kategorikal / Teks" for c in df_raw.columns],
    "Tipe Data": df_raw.dtypes.astype(str).values,
    "Jumlah NaN": df_raw.isna().sum().values,
    "Persentase NaN (%)": ((df_raw.isna().sum().values / max(1, baris_awal)) * 100).round(2)
})
st.dataframe(inspeksi_df, use_container_width=True)

# 2. TAHAP 1: DYNAMIC DATA CLEANING
st.subheader("2. Tahap 1: Dynamic Data Cleaning (Duplikat & Missing Value)")
df_step1 = df_raw.copy()

hapus_exact = st.checkbox("Hapus baris yang duplikat persis di seluruh kolom", value=True)
pk_col = st.selectbox("Pilih Kolom Primary Key (Opsional):", ["(Tidak digunakan)"] + list(df_step1.columns))

if hapus_exact:
    df_step1 = df_step1.drop_duplicates(keep="first").reset_index(drop=True)
if pk_col != "(Tidak digunakan)" and pk_col in df_step1.columns:
    df_step1 = df_step1.drop_duplicates(subset=[pk_col], keep="first").reset_index(drop=True)

batas_drop_kolom = st.slider("Ambang Hapus Kolom (> % NaN):", 30.0, 90.0, 50.0, 5.0)
batas_drop_baris = st.slider("Ambang Hapus Baris Minor (< % NaN):", 0.5, 10.0, 2.0, 0.5)

for col in list(df_step1.columns):
    pct = (df_step1[col].isna().sum() / max(1, len(df_step1))) * 100
    if pct > batas_drop_kolom:
        df_step1 = df_step1.drop(columns=[col])

kolom_minor = [c for c in df_step1.columns if 0 < (df_step1[c].isna().sum() / max(1, len(df_step1)) * 100) < batas_drop_baris]
if kolom_minor:
    df_step1 = df_step1.dropna(subset=kolom_minor).reset_index(drop=True)

_, step1_num, step1_cat = deteksi_skema_dinamis(df_step1)
for col in list(df_step1.columns):
    if df_step1[col].isna().sum() > 0:
        if col in step1_num:
            df_step1[col] = df_step1[col].fillna(round(float(df_step1[col].median()), 4))
        else:
            m = df_step1[col].mode(dropna=True)
            df_step1[col] = df_step1[col].fillna(str(m.iloc[0]) if len(m) > 0 else "UNKNOWN")

# 3. TAHAP 2: DYNAMIC DATA INTEGRATION
st.subheader("3. Tahap 2: Dynamic Data Integration (Standarisasi Teks & Penyetaraan Skala)")
df_step2, step2_num, step2_cat = deteksi_skema_dinamis(df_step1)
format_teks = st.selectbox("Format Standarisasi Huruf Teks:", ["UPPERCASE", "lowercase", "Title Case"])
for col in step2_cat:
    s_clean = df_step2[col].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    df_step2[col] = s_clean.str.upper() if format_teks == "UPPERCASE" else (s_clean.str.lower() if format_teks == "lowercase" else s_clean.str.title())

kolom_skala = st.multiselect("Pilih Kolom Numerik untuk Dikalikan Faktor Penyetaraan:", step2_num, default=[c for c in step2_num if "juta" in c.lower()])
for col in kolom_skala:
    mult = st.number_input(f"Faktor Pengali untuk {col}:", value=1000000.0 if "juta" in col.lower() else 1000.0)
    df_step2[f"{col} Setara"] = (df_step2[col] * mult).round(2)

# 4. TAHAP 3: DYNAMIC DATA TRANSFORMATION
st.subheader("4. Tahap 3: Dynamic Data Transformation (Kelas Interval 1–4 & Min-Max)")
df_step3, step3_num, step3_cat = deteksi_skema_dinamis(df_step2)
kolom_trans = st.multiselect("Pilih Kolom Numerik untuk Transformasi (Kelas 1–4 & Min-Max):", step3_num, default=step3_num[:min(3, len(step3_num))])

for col in kolom_trans:
    s_num = pd.to_numeric(df_step3[col], errors="coerce")
    c_min, c_max = float(s_num.min()), float(s_num.max())
    if c_max > c_min:
        df_step3[f"Kelas {col}"] = pd.cut(s_num, bins=4, labels=[1, 2, 3, 4], include_lowest=True).astype(int)
        df_step3[f"Normalisasi {col}"] = ((s_num - c_min) / (c_max - c_min)).round(4)
    else:
        df_step3[f"Kelas {col}"] = 1
        df_step3[f"Normalisasi {col}"] = 0.0

# 5. TAHAP 4: DYNAMIC DATA REDUCTION
st.subheader("5. Tahap 4: Dynamic Data Reduction (Seleksi Atribut)")
default_keep = [c for c in df_step3.columns if not (c.lower().startswith("id ") or "catatan" in c.lower() or "kasir" in c.lower())]
kolom_keep = st.multiselect("Pilih Kolom yang Dipertahankan:", list(df_step3.columns), default=default_keep)
df_clean = df_step3[kolom_keep if kolom_keep else list(df_step3.columns)].copy()

# 6. VALIDASI AKHIR & EKSPOR CSV / EXCEL (KOLOM TERPISAH ; TANPA "_")
st.subheader("6. Validasi Akhir & Ekspor Data Bersih")
st.dataframe(df_clean.head(25), use_container_width=True)

csv_excel_bytes = df_clean.to_csv(index=False, sep=";").encode("utf-8-sig")
st.download_button(
    label="Unduh CSV Bersih (Kolom Terpisah untuk Microsoft Excel)",
    data=csv_excel_bytes,
    file_name="dataset_bersih.csv",
    mime="text/csv"
)

