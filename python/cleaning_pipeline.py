# -*- coding: utf-8 -*-
"""
===============================================================================
SISTEM PIPELINE DATA PREPROCESSING DINAMIS & GENERAL-PURPOSE (DATA MINING)
===============================================================================
Dapat menerima dan mengolah file CSV APA PUN secara otomatis tanpa hardcode
nama kolom, menghilangkan garis bawah ("_") pada nama kolom, serta mengekspor
file CSV dengan pemisah titik koma (;) + UTF-8 BOM agar langsung terpisah rapi
per kolom saat dibuka di Microsoft Excel.
===============================================================================
"""

import os
import sys
import pandas as pd
import numpy as np
from typing import List, Optional, Tuple

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_INPUT = os.path.join(BASE_DIR, "data", "dataset_kotor.csv")
DEFAULT_OUTPUT = os.path.join(BASE_DIR, "data", "dataset_bersih.csv")


def rapikan_nama_kolom(nama: str) -> str:
    return " ".join(str(nama).replace("_", " ").strip().split())


def deteksi_skema_dinamis(df: pd.DataFrame) -> Tuple[pd.DataFrame, List[str], List[str]]:
    df_out = df.copy()
    df_out.columns = [rapikan_nama_kolom(c) for c in df_out.columns]
    kolom_numerik: List[str] = []
    kolom_kategorikal: List[str] = []

    for col in df_out.columns:
        if df_out[col].dtype == object:
            s_clean = df_out[col].astype(str).str.strip()
            df_out[col] = df_out[col].mask(s_clean.isin(["", "nan", "NaN", "null", "NULL", "None"]))

        if pd.api.types.is_numeric_dtype(df_out[col]) and not pd.api.types.is_bool_dtype(df_out[col]):
            kolom_numerik.append(col)
        else:
            non_null = df_out[col].dropna()
            if len(non_null) > 0:
                converted = pd.to_numeric(non_null, errors="coerce")
                if (converted.notna().sum() / len(non_null)) >= 0.85:
                    df_out[col] = pd.to_numeric(df_out[col], errors="coerce")
                    kolom_numerik.append(col)
                else:
                    kolom_kategorikal.append(col)
            else:
                kolom_kategorikal.append(col)

    return df_out, kolom_numerik, kolom_kategorikal


def jalankan_pipeline_dinamis(
    input_csv: str = DEFAULT_INPUT,
    output_csv: str = DEFAULT_OUTPUT,
    primary_key_col: Optional[str] = None,
    batas_drop_kolom_pct: float = 50.0,
    batas_drop_baris_pct: float = 2.0,
) -> pd.DataFrame:
    print("=" * 80)
    print("   DYNAMIC DATA PREPROCESSING SYSTEM (GENERAL-PURPOSE CSV)")
    print("=" * 80)

    df_raw = pd.read_csv(input_csv, sep=None, engine="python")
    df, num_cols_awal, cat_cols_awal = deteksi_skema_dinamis(df_raw)

    baris_awal, kolom_awal = df.shape
    duplikat_awal = int(df.duplicated().sum())
    total_nan_awal = int(df.isna().sum().sum())

    print(f"Dimensi Awal  : {baris_awal} baris x {kolom_awal} kolom")
    print(f"Kolom Numerik : {num_cols_awal}")
    print(f"Kolom Teks    : {cat_cols_awal}")
    print(f"Duplikat Awal : {duplikat_awal} baris | Total NaN Awal : {total_nan_awal} sel")

    # Tahap 1: Cleaning
    df = df.drop_duplicates(keep="first").reset_index(drop=True)
    if primary_key_col and primary_key_col in df.columns:
        df = df.drop_duplicates(subset=[primary_key_col], keep="first").reset_index(drop=True)

    for col in list(df.columns):
        pct = (df[col].isna().sum() / max(1, len(df))) * 100
        if pct > batas_drop_kolom_pct:
            df = df.drop(columns=[col])

    kolom_minor = [c for c in df.columns if 0 < (df[c].isna().sum() / max(1, len(df)) * 100) < batas_drop_baris_pct]
    if kolom_minor:
        df = df.dropna(subset=kolom_minor).reset_index(drop=True)

    df, num_cols, cat_cols = deteksi_skema_dinamis(df)
    for col in list(df.columns):
        if df[col].isna().sum() > 0:
            if col in num_cols:
                df[col] = df[col].fillna(round(float(df[col].median()), 4))
            else:
                m = df[col].mode(dropna=True)
                df[col] = df[col].fillna(str(m.iloc[0]) if len(m) > 0 else "UNKNOWN")

    # Tahap 2: Integration
    for col in cat_cols:
        df[col] = df[col].astype(str).str.strip().str.replace(r"\s+", " ", regex=True).str.upper()

    for col in num_cols:
        if "juta" in col.lower():
            df[f"{col} Setara"] = (df[col] * 1_000_000).round(2)

    # Tahap 3: Transformation (Tanpa "_")
    df, num_cols, cat_cols = deteksi_skema_dinamis(df)
    for col in num_cols:
        s_num = pd.to_numeric(df[col], errors="coerce")
        c_min, c_max = float(s_num.min()), float(s_num.max())
        if c_max > c_min:
            df[f"Kelas {col}"] = pd.cut(s_num, bins=4, labels=[1, 2, 3, 4], include_lowest=True).astype(int)
            df[f"Normalisasi {col}"] = ((s_num - c_min) / (c_max - c_min)).round(4)

    # Tahap 4: Reduction
    _, _, current_cats = deteksi_skema_dinamis(df)
    kolom_dibuang = [
        c for c in df.columns
        if c.lower().startswith("id ") or c.lower().endswith(" id") or (c in current_cats and df[c].nunique() / max(1, len(df)) > 0.90)
    ]
    df_clean = df.drop(columns=kolom_dibuang).copy()

    # Tahap 5: Ekspor CSV dengan pemisah ";" + UTF-8 BOM untuk Microsoft Excel
    df_clean.to_csv(output_csv, index=False, sep=";", encoding="utf-8-sig")
    print(f"Berhasil menyimpan data bersih ({len(df_clean)} baris x {df_clean.shape[1]} kolom) ke: {output_csv}")
    return df_clean


if __name__ == "__main__":
    csv_in = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_INPUT
    csv_out = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_OUTPUT
    jalankan_pipeline_dinamis(input_csv=csv_in, output_csv=csv_out)

