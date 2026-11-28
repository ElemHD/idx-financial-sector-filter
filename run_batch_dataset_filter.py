#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Batch runner for filtering IDX-IC Sector G (Financials) across the research files in dataset/.
Writes each cleaned file both to its own numbered subfolder (with an individual audit workbook)
and to the root of Hasil_Filter_NonKeuangan/.
"""

import os
import sys
import time
import shutil
import logging
from pathlib import Path
import pandas as pd
import numpy as np

from filter_sektor_keuangan import (
    IDXFinancialFilter,
    detect_delimiter,
    normalize_ticker_root,
    find_matching_column,
    CANDIDATE_TICKER_COLUMNS,
    CANDIDATE_SECTOR_COLUMNS,
    FINANCIAL_SECTOR_KEYWORDS
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger("BatchFilter")

def run_filtering():
    base_dataset_dir = "dataset"
    base_output_dir = "Hasil_Filter_NonKeuangan"
    os.makedirs(base_output_dir, exist_ok=True)

    engine = IDXFinancialFilter(master_excel_path="Daftar_Saham_Sektor_Keuangan_BEI.xlsx")
    print(f"\n[INFO] Master Filter memuat {len(engine.financial_set)} kode emiten sektor keuangan.")

    target_files = [
        "dataset/Market_Variables_Monthly_Stata.xlsx",
        "dataset/parsed_monthly_market_variables_2021_2024.csv",
        "dataset/Raw_DailyPrices.csv",
        "dataset/Raw_FinancialStatement.xlsx",
        "dataset/RAW_GSVI.csv",
        "dataset/Raw_ProporsiKepemilikanEfek.xlsx"
    ]

    all_summary_records = []
    all_dropped_records = []

    print("\n" + "=" * 80)
    print(" MEMULAI PENYARINGAN 6 DATASET DI FOLDER 'dataset/'")
    print("=" * 80)

    for idx, f_path in enumerate(target_files, start=1):
        if not os.path.isfile(f_path):
            print(f"[LEWATI] File tidak ditemukan: {f_path}")
            continue

        p = Path(f_path)
        sz_mb = os.path.getsize(f_path) / (1024 * 1024)
        print(f"\n[{idx}/6] Memproses: {p.name} ({sz_mb:.2f} MB)")
        t_start = time.time()

        file_subfolder = os.path.join(base_output_dir, f"{idx:02d}_{p.stem}")
        os.makedirs(file_subfolder, exist_ok=True)

        out_filename = f"{p.stem}_NonKeuangan{p.suffix}"
        out_subfolder_path = os.path.join(file_subfolder, out_filename)
        out_root_path = os.path.join(base_output_dir, out_filename)

        file_audit_records = []
        file_dropped_records = []

        ext = p.suffix.lower()

        if ext in [".xlsx", ".xls"]:
            xl = pd.ExcelFile(f_path)
            sheet_names = xl.sheet_names
            print(f"      Daftar Sheet ({len(sheet_names)}): {sheet_names}")
            cleaned_sheets = {}

            for s_idx, sheet in enumerate(sheet_names, start=1):
                t_sheet = time.time()
                print(f"      -> Membaca & menyaring Sheet [{s_idx}/{len(sheet_names)}]: {sheet} ...", end=" ", flush=True)
                df = pd.read_excel(xl, sheet_name=sheet)
                source_id = f"{p.name} [{sheet}]"

                df_clean, stat, details = engine.filter_dataframe(df, source_id)
                cleaned_sheets[sheet] = df_clean

                record = {
                    "file_name": p.name,
                    "sheet_name": sheet,
                    "format": "Excel",
                    **stat,
                    "financial_tickers": ", ".join(stat["financial_tickers"])
                }
                file_audit_records.append(record)
                all_summary_records.append(record)

                file_dropped_records.extend(details)
                all_dropped_records.extend(details)

                print(f"Selesai dalam {time.time()-t_sheet:.1f}s | Awal: {stat['rows_initial']:,} -> Akhir: {stat['rows_final']:,} (Dibuang: {stat['rows_removed']:,})")

            # Use constant_memory mode in xlsxwriter for large multi-sheet workbooks, falling back to openpyxl.
            print(f"      -> Menyimpan file Excel bersih ...", end=" ", flush=True)
            t_write = time.time()
            try:
                with pd.ExcelWriter(out_subfolder_path, engine="xlsxwriter", engine_kwargs={"options": {"constant_memory": True}}) as writer:
                    for s_name, d_c in cleaned_sheets.items():
                        d_c.to_excel(writer, sheet_name=s_name, index=False)
            except Exception as e:
                logger.warning(f"xlsxwriter gagal ({e}), menggunakan openpyxl...")
                with pd.ExcelWriter(out_subfolder_path, engine="openpyxl") as writer:
                    for s_name, d_c in cleaned_sheets.items():
                        d_c.to_excel(writer, sheet_name=s_name, index=False)
            print(f"Selesai ({time.time()-t_write:.1f}s)")

        elif ext in [".csv", ".txt"]:
            delim = detect_delimiter(f_path)
            print(f"      Delimiter terdeteksi: '{delim}'")
            print(f"      -> Membaca & menyaring CSV ...", end=" ", flush=True)
            t_csv = time.time()

            try:
                df = pd.read_csv(f_path, sep=delim, engine="python", on_bad_lines="skip")
            except Exception:
                df = pd.read_csv(f_path, sep=delim, encoding="latin-1", engine="python", on_bad_lines="skip")

            source_id = p.name
            df_clean, stat, details = engine.filter_dataframe(df, source_id)

            record = {
                "file_name": p.name,
                "sheet_name": "(single_table)",
                "format": "CSV/TXT",
                **stat,
                "financial_tickers": ", ".join(stat["financial_tickers"])
            }
            file_audit_records.append(record)
            all_summary_records.append(record)

            file_dropped_records.extend(details)
            all_dropped_records.extend(details)

            print(f"Selesai dalam {time.time()-t_csv:.1f}s | Awal: {stat['rows_initial']:,} -> Akhir: {stat['rows_final']:,} (Dibuang: {stat['rows_removed']:,})")

            print(f"      -> Menyimpan file CSV bersih ...", end=" ", flush=True)
            t_write = time.time()
            df_clean.to_csv(out_subfolder_path, sep=delim, index=False)
            print(f"Selesai ({time.time()-t_write:.1f}s)")

        shutil.copy2(out_subfolder_path, out_root_path)

        file_log_path = os.path.join(file_subfolder, f"Log_Audit_{p.stem}.xlsx")
        with pd.ExcelWriter(file_log_path, engine="openpyxl") as writer:
            pd.DataFrame(file_audit_records).to_excel(writer, sheet_name="Ringkasan_Penyaringan", index=False)
            if file_dropped_records:
                pd.DataFrame(file_dropped_records).to_excel(writer, sheet_name="Detail_Emiten_Dibuang", index=False)
            else:
                pd.DataFrame([{"info": "Tidak ada emiten keuangan yang dibuang"}]).to_excel(writer, sheet_name="Detail_Emiten_Dibuang", index=False)

        print(f"  [OK] Output tersimpan di: {out_subfolder_path}")
        print(f"  [OK] Log Audit tersimpan di: {file_log_path}")
        print(f"  [WAKTU TOTAL FILE]: {time.time()-t_start:.1f} detik")

    master_log_path = os.path.join(base_output_dir, "Log_Penyaringan_Sektor_Keuangan_Konsolidasi.xlsx")
    with pd.ExcelWriter(master_log_path, engine="openpyxl") as writer:
        df_sum_all = pd.DataFrame(all_summary_records)
        df_sum_all.to_excel(writer, sheet_name="Ringkasan_Semua_File", index=False)
        if all_dropped_records:
            df_drop_all = pd.DataFrame(all_dropped_records)
            df_drop_all.to_excel(writer, sheet_name="Detail_Semua_Emiten_Dibuang", index=False)

    print("\n" + "=" * 90)
    print(" REKAPITULASI HASIL PENYARINGAN SELURUH DATASET")
    print("=" * 90)
    df_disp = pd.DataFrame(all_summary_records)
    cols_show = ["file_name", "sheet_name", "rows_initial", "rows_final", "rows_removed", "status"]
    print(df_disp[cols_show].to_string(index=False))

    tot_init = df_disp["rows_initial"].sum()
    tot_rem = df_disp["rows_removed"].sum()
    tot_fin = df_disp["rows_final"].sum()
    print("-" * 90)
    print(f"TOTAL AKUMULATIF 6 DATASET: Awal: {tot_init:,} baris | Dibuang: {tot_rem:,} baris | Bersih: {tot_fin:,} baris")
    print(f"Persentase data sektor keuangan yang berhasil dibersihkan: {(tot_rem / tot_init * 100):.2f}%")
    print("=" * 90 + "\n")

if __name__ == "__main__":
    run_filtering()
