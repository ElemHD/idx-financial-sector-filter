#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generate synthetic IDX datasets across multi-sheet Excel, comma/semicolon CSV,
and pipe-delimited KSEI TXT formats to test financial sector filtering.
"""

import os
import pandas as pd
import numpy as np

def create_samples():
    sample_dir = "./sample_data"
    os.makedirs(sample_dir, exist_ok=True)
    print("Membuat contoh dataset uji coba di:", os.path.abspath(sample_dir))

    excel_path = os.path.join(sample_dir, "Sample_Laporan_Keuangan_MultiSheet.xlsx")
    
    df_q1 = pd.DataFrame({
        "kode_saham": ["BBCA", "TLKM", "BBRI", "ASII", "BMRI", "UNVR", "ARTO", "ICBP", "ADMF", "KLBF"],
        "nama_perusahaan": [
            "Bank Central Asia", "Telkom Indonesia", "Bank Rakyat Indonesia", "Astra International",
            "Bank Mandiri", "Unilever Indonesia", "Bank Jago", "Indofood CBP", "Adira Finance", "Kalbe Farma"
        ],
        "quarter": ["Q4_2021"] * 10,
        "total_aset": [1228345, 277184, 1678098, 367311, 1725611, 19069, 12312, 118001, 23412, 25666],
        "laba_bersih": [31423, 24760, 31067, 20196, 28028, 5758, 86, 6388, 1211, 3183],
        "roe": [15.6, 18.2, 13.5, 12.1, 14.2, 85.3, 1.2, 11.8, 14.5, 16.9]
    })

    df_audit = pd.DataFrame({
        "ticker": ["BBNI", "INDF", "BBTN", "AMRT", "BFIN", "MAPI", "WOMF", "CPIN", "TUGU", "SRTG"],
        "tahun": [2022] * 10,
        "roa": [1.8, 7.2, 1.3, 8.5, 8.1, 9.4, 2.5, 8.1, 3.2, 5.4],
        "leverage_der": [5.8, 0.9, 11.2, 1.4, 2.1, 1.1, 2.8, 0.4, 0.8, 0.2],
        "firm_size": [13.8, 11.9, 13.6, 10.8, 10.2, 10.5, 9.8, 11.2, 9.9, 11.5]
    })

    # Sheet without a ticker column to verify that metadata sheets pass through untouched.
    df_meta = pd.DataFrame({
        "nama_variabel": ["total_aset", "laba_bersih", "roe", "roa", "leverage_der", "firm_size"],
        "definisi": [
            "Total aset dalam jutaan rupiah", "Laba bersih tahun berjalan",
            "Return on Equity (%)", "Return on Assets (%)", "Debt to Equity Ratio", "Log natural dari total aset"
        ],
        "satuan": ["Juta IDR", "Juta IDR", "Persen", "Persen", "Rasio", "Index"]
    })

    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        df_q1.to_excel(writer, sheet_name="2021_Kuartalan", index=False)
        df_audit.to_excel(writer, sheet_name="2022_Audit_Tahunan", index=False)
        df_meta.to_excel(writer, sheet_name="Kamus_Variabel_Metadata", index=False)
    print(" -> Dibuat:", excel_path)

    # Yahoo Finance '.JK' suffix test case.
    csv_comma_path = os.path.join(sample_dir, "Sample_Data_Pasar_Daily.csv")
    df_market = pd.DataFrame({
        "Date": ["2023-01-02", "2023-01-02", "2023-01-02", "2023-01-02", "2023-01-02", "2023-01-02"],
        "Code": ["BBCA.JK", "TLKM.JK", "BBRI.JK", "ASII.JK", "BMRI.JK", "GOTO.JK"],
        "Close": [8550, 3750, 4850, 5650, 9925, 93],
        "Volume": [45120000, 78120000, 112000000, 34500000, 67800000, 890000000],
        "MarketCap": [1050.2, 371.5, 735.1, 228.7, 463.1, 110.2]
    })
    df_market.to_csv(csv_comma_path, index=False)
    print(" -> Dibuat:", csv_comma_path)

    csv_semi_path = os.path.join(sample_dir, "Sample_Stata_Panel_Semicolon.csv")
    df_stata = pd.DataFrame({
        "kode_emiten": ["BRIS", "UNVR", "PNBN", "SMGR", "BBYB", "INCO"],
        "tahun": [2021, 2021, 2021, 2021, 2021, 2021],
        "tobins_q": [2.34, 4.12, 0.85, 1.45, 3.89, 1.67],
        "cash_ratio": [0.15, 0.08, 0.22, 0.11, 0.35, 0.18],
        "board_size": [8, 7, 6, 7, 5, 6]
    })
    df_stata.to_csv(csv_semi_path, sep=";", index=False)
    print(" -> Dibuat:", csv_semi_path)

    # KSEI pipe-delimited format with warrant (-W) and rights (-R) tickers.
    txt_ksei_path = os.path.join(sample_dir, "Sample_Balancepos_KSEI.txt")
    ksei_rows = [
        "BALANCE_DATE|SEC_CODE|SEC_NAME|SHARE_TYPE|TOTAL_SHARES",
        "20230630|BBCA|BANK CENTRAL ASIA TBK|COMMON|123275050000",
        "20230630|BBKP-W|BANK KB BUKOPIN TBK - WARAN|WARRANT|5624100",
        "20230630|TLKM|TELKOM INDONESIA TBK|COMMON|99062216600",
        "20230630|BACA-R|BANK CAPITAL INDONESIA TBK - RIGHT|RIGHT|15678000",
        "20230630|ASII|ASTRA INTERNATIONAL TBK|COMMON|40483553140",
        "20230630|UNVR|UNILEVER INDONESIA TBK|COMMON|38150000000"
    ]
    with open(txt_ksei_path, "w", encoding="utf-8") as f:
        f.write("\n".join(ksei_rows) + "\n")
    print(" -> Dibuat:", txt_ksei_path)
    print("Seluruh dataset uji coba berhasil dibuat!")

if __name__ == "__main__":
    create_samples()
