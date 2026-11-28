#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Batch filtering engine to exclude Indonesia Stock Exchange (IDX) financial sector
issuers (IDX-IC Sector G: Financials) from multi-format empirical research datasets
(.xlsx, .xls, .csv, and pipe-delimited KSEI .txt) while preserving Stata-ready types.
"""

import os
import sys
import csv
import glob
import logging
from pathlib import Path
from typing import List, Dict, Tuple, Optional, Any, Set

import pandas as pd
import numpy as np

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger("IDXFilter")

# Fallback registry of 103 IDX-IC Sector G (Financials) issuers across 5 subsectors
# used when Daftar_Saham_Sektor_Keuangan_BEI.xlsx is absent.
BUILTIN_FINANCIAL_STOCKS = [
    # Banking (46 issuers)
    {"no": 1, "ticker": "BBCA", "name": "PT Bank Central Asia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 2, "ticker": "BBRI", "name": "PT Bank Rakyat Indonesia (Persero) Tbk", "subsector": "Perbankan", "category": "Bank BUMN (Himbara)"},
    {"no": 3, "ticker": "BMRI", "name": "PT Bank Mandiri (Persero) Tbk", "subsector": "Perbankan", "category": "Bank BUMN (Himbara)"},
    {"no": 4, "ticker": "BBNI", "name": "PT Bank Negara Indonesia (Persero) Tbk", "subsector": "Perbankan", "category": "Bank BUMN (Himbara)"},
    {"no": 5, "ticker": "BBTN", "name": "PT Bank Tabungan Negara (Persero) Tbk", "subsector": "Perbankan", "category": "Bank BUMN (Himbara)"},
    {"no": 6, "ticker": "BRIS", "name": "PT Bank Syariah Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Syariah / BUMN"},
    {"no": 7, "ticker": "BNGA", "name": "PT Bank CIMB Niaga Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 8, "ticker": "BDMN", "name": "PT Bank Danamon Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 9, "ticker": "NISP", "name": "PT Bank OCBC NISP Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 10, "ticker": "PNBN", "name": "PT Bank Pan Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 11, "ticker": "MEGA", "name": "PT Bank Mega Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 12, "ticker": "BNLI", "name": "PT Bank Permata Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 13, "ticker": "BTPN", "name": "PT Bank SMBC Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 14, "ticker": "BTPS", "name": "PT Bank BTPN Syariah Tbk", "subsector": "Perbankan", "category": "Bank Syariah"},
    {"no": 15, "ticker": "BJBR", "name": "PT Bank Pembangunan Daerah Jawa Barat dan Banten Tbk", "subsector": "Perbankan", "category": "Bank BPD"},
    {"no": 16, "ticker": "BJTM", "name": "PT Bank Pembangunan Daerah Jawa Timur Tbk", "subsector": "Perbankan", "category": "Bank BPD"},
    {"no": 17, "ticker": "BEKS", "name": "PT Bank Pembangunan Daerah Banten Tbk", "subsector": "Perbankan", "category": "Bank BPD"},
    {"no": 18, "ticker": "ARTO", "name": "PT Bank Jago Tbk", "subsector": "Perbankan", "category": "Bank Digital"},
    {"no": 19, "ticker": "BBYB", "name": "PT Bank Neo Commerce Tbk", "subsector": "Perbankan", "category": "Bank Digital"},
    {"no": 20, "ticker": "BANK", "name": "PT Bank Aladin Syariah Tbk", "subsector": "Perbankan", "category": "Bank Digital / Syariah"},
    {"no": 21, "ticker": "BBHI", "name": "PT Allo Bank Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Digital"},
    {"no": 22, "ticker": "AGRO", "name": "PT Bank Raya Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Digital"},
    {"no": 23, "ticker": "AMAR", "name": "PT Bank Amar Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Digital"},
    {"no": 24, "ticker": "BCIC", "name": "PT Bank JTrust Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 25, "ticker": "MAYA", "name": "PT Bank Mayapada Internasional Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 26, "ticker": "BBKP", "name": "PT Bank KB Bukopin Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 27, "ticker": "BBMD", "name": "PT Bank Mestika Dharma Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 28, "ticker": "BGTG", "name": "PT Bank Ganesha Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 29, "ticker": "BINA", "name": "PT Bank Ina Perdana Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 30, "ticker": "BMAS", "name": "PT Bank Maspion Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 31, "ticker": "BNBA", "name": "PT Bank Bumi Arta Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 32, "ticker": "BNII", "name": "PT Bank Maybank Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 33, "ticker": "BSIM", "name": "PT Bank Sinarmas Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 34, "ticker": "BSWD", "name": "PT Bank of India Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 35, "ticker": "BVIC", "name": "PT Bank Victoria International Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 36, "ticker": "DNAR", "name": "PT Bank Oke Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 37, "ticker": "INPC", "name": "PT Bank Artha Graha Internasional Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 38, "ticker": "MCOR", "name": "PT Bank China Construction Bank Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 39, "ticker": "NOBU", "name": "PT Bank Nationalnobu Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 40, "ticker": "PNBS", "name": "PT Bank Panin Dubai Syariah Tbk", "subsector": "Perbankan", "category": "Bank Syariah"},
    {"no": 41, "ticker": "SDRA", "name": "PT Bank Woori Saudara Indonesia 1906 Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 42, "ticker": "BACA", "name": "PT Bank Capital Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 43, "ticker": "BABP", "name": "PT Bank MNC Internasional Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 44, "ticker": "BKSW", "name": "PT Bank QNB Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 45, "ticker": "MASB", "name": "PT Bank Multiarta Sentosa Tbk", "subsector": "Perbankan", "category": "Bank Umum Swasta"},
    {"no": 46, "ticker": "SUPA", "name": "PT Super Bank Indonesia Tbk", "subsector": "Perbankan", "category": "Bank Digital"},

    # Financing institutions (15 issuers)
    {"no": 47, "ticker": "ADMF", "name": "PT Adira Dinamika Multi Finance Tbk", "subsector": "Lembaga Pembiayaan", "category": "Pembiayaan Konsumen"},
    {"no": 48, "ticker": "BFIN", "name": "PT BFI Finance Indonesia Tbk", "subsector": "Lembaga Pembiayaan", "category": "Pembiayaan Konsumen"},
    {"no": 49, "ticker": "CFIN", "name": "PT Clipan Finance Indonesia Tbk", "subsector": "Lembaga Pembiayaan", "category": "Pembiayaan Konsumen"},
    {"no": 50, "ticker": "WOMF", "name": "PT Wahana Ottomitra Multiartha Tbk", "subsector": "Lembaga Pembiayaan", "category": "Pembiayaan Konsumen"},
    {"no": 51, "ticker": "MFIN", "name": "PT Mandala Multifinance Tbk", "subsector": "Lembaga Pembiayaan", "category": "Pembiayaan Konsumen"},
    {"no": 52, "ticker": "IMJS", "name": "PT Indomobil Multi Jasa Tbk", "subsector": "Lembaga Pembiayaan", "category": "Jasa Pembiayaan"},
    {"no": 53, "ticker": "VRNA", "name": "PT Mizuho Leasing Indonesia Tbk", "subsector": "Lembaga Pembiayaan", "category": "Sewa Guna Usaha (Leasing)"},
    {"no": 54, "ticker": "TRUS", "name": "PT Trust Finance Indonesia Tbk", "subsector": "Lembaga Pembiayaan", "category": "Sewa Guna Usaha (Leasing)"},
    {"no": 55, "ticker": "BBLD", "name": "PT Buana Finance Tbk", "subsector": "Lembaga Pembiayaan", "category": "Pembiayaan Konsumen"},
    {"no": 56, "ticker": "DEFI", "name": "PT Danasupra Erapacific Tbk", "subsector": "Lembaga Pembiayaan", "category": "Jasa Pembiayaan"},
    {"no": 57, "ticker": "FUJI", "name": "PT Fuji Finance Indonesia Tbk", "subsector": "Lembaga Pembiayaan", "category": "Pembiayaan Konsumen"},
    {"no": 58, "ticker": "HDFA", "name": "PT Radana Bhaskara Finance Tbk", "subsector": "Lembaga Pembiayaan", "category": "Pembiayaan Konsumen"},
    {"no": 59, "ticker": "IBFN", "name": "PT Intan Baruprana Finance Tbk", "subsector": "Lembaga Pembiayaan", "category": "Pembiayaan Investasi"},
    {"no": 60, "ticker": "TIFA", "name": "PT KDB Tifa Finance Tbk", "subsector": "Lembaga Pembiayaan", "category": "Sewa Guna Usaha (Leasing)"},
    {"no": 61, "ticker": "VTNY", "name": "PT Venteny Fortuna International Tbk", "subsector": "Lembaga Pembiayaan", "category": "Fintech / Pembiayaan UMKM"},

    # Investment services & securities (6 issuers)
    {"no": 62, "ticker": "TRIM", "name": "PT Trimegah Sekuritas Indonesia Tbk", "subsector": "Jasa Investasi", "category": "Sekuritas / Perantara Efek"},
    {"no": 63, "ticker": "PANS", "name": "PT Panin Sekuritas Tbk", "subsector": "Jasa Investasi", "category": "Sekuritas / Perantara Efek"},
    {"no": 64, "ticker": "RELI", "name": "PT Reliance Sekuritas Indonesia Tbk", "subsector": "Jasa Investasi", "category": "Sekuritas / Perantara Efek"},
    {"no": 65, "ticker": "YULE", "name": "PT Yulie Sekuritas Indonesia Tbk", "subsector": "Jasa Investasi", "category": "Sekuritas / Perantara Efek"},
    {"no": 66, "ticker": "PADI", "name": "PT Minna Padi Investama Sekuritas Tbk", "subsector": "Jasa Investasi", "category": "Sekuritas / Perantara Efek"},
    {"no": 67, "ticker": "AMOR", "name": "PT Ashmore Asset Management Indonesia Tbk", "subsector": "Jasa Investasi", "category": "Manajer Investasi"},

    # Insurance (19 issuers)
    {"no": 68, "ticker": "PNLF", "name": "PT Panin Financial Tbk", "subsector": "Asuransi", "category": "Asuransi Jiwa & Finansial"},
    {"no": 69, "ticker": "PNIN", "name": "PT Paninvest Tbk", "subsector": "Asuransi", "category": "Jasa Asuransi"},
    {"no": 70, "ticker": "TUGU", "name": "PT Asuransi Tugu Pratama Indonesia Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 71, "ticker": "ASRM", "name": "PT Asuransi Ramayana Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 72, "ticker": "ASBI", "name": "PT Asuransi Bintang Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 73, "ticker": "ASDM", "name": "PT Asuransi Dayin Mitra Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 74, "ticker": "ASJT", "name": "PT Asuransi Jasa Tania Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 75, "ticker": "ASMI", "name": "PT Asuransi Maximus Graha Persada Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 76, "ticker": "LPGI", "name": "PT Lippo General Insurance Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 77, "ticker": "AMAG", "name": "PT Asuransi Multi Artha Guna Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 78, "ticker": "ABDA", "name": "PT Asuransi Bina Dana Arta Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 79, "ticker": "AHAP", "name": "PT Asuransi Harta Aman Pratama Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 80, "ticker": "JMAS", "name": "PT Asuransi Jiwa Syariah Jasa Mitra Abadi Tbk", "subsector": "Asuransi", "category": "Asuransi Syariah"},
    {"no": 81, "ticker": "LIFE", "name": "PT MSIG Life Insurance Indonesia Tbk", "subsector": "Asuransi", "category": "Asuransi Jiwa"},
    {"no": 82, "ticker": "BHAT", "name": "PT Bhakti Multi Artha Tbk", "subsector": "Asuransi", "category": "Jasa Asuransi"},
    {"no": 83, "ticker": "MREI", "name": "PT Maskapai Reasuransi Indonesia Tbk", "subsector": "Asuransi", "category": "Reasuransi"},
    {"no": 84, "ticker": "VINS", "name": "PT Victoria Insurance Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 85, "ticker": "MTWI", "name": "PT Malacca Trust Wuwungan Insurance Tbk", "subsector": "Asuransi", "category": "Asuransi Umum"},
    {"no": 86, "ticker": "YOII", "name": "PT Asuransi Jiwa Sinarmas MSIG Tbk", "subsector": "Asuransi", "category": "Asuransi Jiwa"},

    # Financial holdings & investment companies (17 issuers)
    {"no": 87, "ticker": "SRTG", "name": "PT Saratoga Investama Sedaya Tbk", "subsector": "Holding & Investasi", "category": "Perusahaan Investasi"},
    {"no": 88, "ticker": "SMMA", "name": "PT Sinar Mas Multiartha Tbk", "subsector": "Holding & Investasi", "category": "Holding Keuangan"},
    {"no": 89, "ticker": "APIC", "name": "PT Pacific Strategic Financial Tbk", "subsector": "Holding & Investasi", "category": "Holding Keuangan"},
    {"no": 90, "ticker": "BCAP", "name": "PT MNC Kapital Indonesia Tbk", "subsector": "Holding & Investasi", "category": "Holding Keuangan"},
    {"no": 91, "ticker": "DNET", "name": "PT Indoritel Makmur Internasional Tbk", "subsector": "Holding & Investasi", "category": "Perusahaan Investasi"},
    {"no": 92, "ticker": "LPPS", "name": "PT Multipolar Tbk", "subsector": "Holding & Investasi", "category": "Perusahaan Investasi"},
    {"no": 93, "ticker": "NICK", "name": "PT Charnic Capital Tbk", "subsector": "Holding & Investasi", "category": "Perusahaan Investasi"},
    {"no": 94, "ticker": "OCAP", "name": "PT Onix Capital Tbk", "subsector": "Holding & Investasi", "category": "Jasa Investasi"},
    {"no": 95, "ticker": "PEGE", "name": "PT Panca Global Kapital Tbk", "subsector": "Holding & Investasi", "category": "Jasa Investasi"},
    {"no": 96, "ticker": "PLAS", "name": "PT Polaris Investama Tbk", "subsector": "Holding & Investasi", "category": "Perusahaan Investasi"},
    {"no": 97, "ticker": "POOL", "name": "PT Pool Advista Indonesia Tbk", "subsector": "Holding & Investasi", "category": "Jasa Investasi"},
    {"no": 98, "ticker": "SFAN", "name": "PT Surya Fajar Capital Tbk", "subsector": "Holding & Investasi", "category": "Jasa Investasi"},
    {"no": 99, "ticker": "VICO", "name": "PT Victoria Investama Tbk", "subsector": "Holding & Investasi", "category": "Holding Keuangan"},
    {"no": 100, "ticker": "CASA", "name": "PT Capital Financial Indonesia Tbk", "subsector": "Holding & Investasi", "category": "Holding Keuangan"},
    {"no": 101, "ticker": "GSMF", "name": "PT Equity Development Investment Tbk", "subsector": "Holding & Investasi", "category": "Holding Keuangan"},
    {"no": 102, "ticker": "PALM", "name": "PT Provident Investasi Bersama Tbk", "subsector": "Holding & Investasi", "category": "Perusahaan Investasi"},
    {"no": 103, "ticker": "STAR", "name": "PT Star Pacific Tbk", "subsector": "Holding & Investasi", "category": "Perusahaan Investasi"}
]

DEFAULT_FINANCIAL_SET: Set[str] = {item["ticker"] for item in BUILTIN_FINANCIAL_STOCKS}

CANDIDATE_TICKER_COLUMNS = [
    "ticker", "code", "kode_saham", "kode_emiten", "emiten",
    "stock_code", "symbol", "stk_code", "sec_code", "stock",
    "share_code", "id_emiten", "kode", "saham", "sec_id",
    "security_code", "instrument_code"
]

CANDIDATE_SECTOR_COLUMNS = [
    "sector", "sektor", "idx_ic", "idx_sector", "sector_name",
    "nama_sektor", "subsector", "subsektor", "industry", "industri"
]

FINANCIAL_SECTOR_KEYWORDS = [
    "keuangan", "financial", "financials", "perbankan", "bank",
    "asuransi", "insurance", "pembiayaan", "financing"
]


def detect_delimiter(file_path: str, default: str = ",") -> str:
    """Sniff text delimiter from the first 10 lines across pipe, semicolon, comma, and tab."""
    try:
        with open(file_path, "r", encoding="utf-8", errors="replace") as f:
            sample_lines = [f.readline() for _ in range(10)]
            sample = "".join(sample_lines)

        if not sample.strip():
            return default

        counts = {
            "|": sample.count("|"),
            ";": sample.count(";"),
            ",": sample.count(","),
            "\t": sample.count("\t")
        }
        best_delim = max(counts, key=counts.get)
        return best_delim if counts[best_delim] > 0 else default
    except Exception:
        return default


def normalize_ticker_root(val: Any) -> str:
    """
    Strip '.JK' market suffixes and slice the 4-character issuer root
    so derivative instruments (e.g., warrants '-W', rights '-R') match their parent ticker.
    """
    if pd.isna(val):
        return ""
    val_str = str(val).strip().upper()
    if val_str.endswith(".JK"):
        val_str = val_str[:-3]
    return val_str[:4] if len(val_str) >= 4 else val_str


EXCLUDED_TICKER_PATTERNS = [
    "num_", "total_", "count_", "jumlah_", "lembar_", "harga_", "price_",
    "mean_", "avg_", "min_", "max_", "pct_", "persen_", "percent_",
    "volume_", "vol_", "val_", "value_", "split_", "postal_", "area_",
    "zip_", "country_", "currency_", "error_", "status_", "days_", "date_"
]


def find_matching_column(columns: List[str], candidates: List[str], df: Optional[pd.DataFrame] = None) -> Optional[str]:
    """
    Match a column name against candidate aliases while rejecting numeric or aggregate metrics
    (e.g., 'total_saham') that contain ticker-like substrings.
    """
    col_mapping = {col.lower().replace(" ", "_").replace("-", ""): col for col in columns}

    def is_valid_ticker_col(orig_col: str, clean_col: str) -> bool:
        if any(clean_col.startswith(p) or clean_col.endswith(p.rstrip("_")) or f"_{p}" in clean_col for p in EXCLUDED_TICKER_PATTERNS):
            return False
        # IDX tickers are strings; reject purely numeric columns.
        if df is not None and orig_col in df.columns:
            if pd.api.types.is_numeric_dtype(df[orig_col]):
                return False
        return True

    # Try exact normalized match before substring fallback.
    for cand in candidates:
        cand_clean = cand.lower().replace(" ", "_").replace("-", "")
        if cand_clean in col_mapping:
            orig_col = col_mapping[cand_clean]
            if is_valid_ticker_col(orig_col, cand_clean):
                return orig_col

    for cand in candidates:
        cand_clean = cand.lower().replace(" ", "_").replace("-", "")
        for clean_col, orig_col in col_mapping.items():
            if cand_clean in clean_col:
                if is_valid_ticker_col(orig_col, clean_col):
                    return orig_col
    return None


class IDXFinancialFilter:
    """Batch filtering engine for IDX-IC Sector G (Financials) exclusion."""
    def __init__(self, master_excel_path: Optional[str] = None):
        self.financial_set: Set[str] = set()
        self.financial_meta: Dict[str, Dict[str, Any]] = {}
        self.load_master_reference(master_excel_path)
        self.audit_log: List[Dict[str, Any]] = []
        self.dropped_details: List[Dict[str, Any]] = []

    def load_master_reference(self, path: Optional[str] = None):
        """Load the 103 financial sector issuers from the reference workbook or built-in list."""
        candidates = []
        if path:
            candidates.append(path)
        candidates.extend([
            "Daftar_Saham_Sektor_Keuangan_BEI.xlsx",
            os.path.join(os.getcwd(), "Daftar_Saham_Sektor_Keuangan_BEI.xlsx"),
            os.path.join(os.path.dirname(__file__), "Daftar_Saham_Sektor_Keuangan_BEI.xlsx")
        ])

        loaded = False
        for cand in candidates:
            if cand and os.path.isfile(cand):
                try:
                    logger.info(f"Membaca file master referensi: {cand}")
                    df_raw = pd.read_excel(cand, sheet_name=0, header=None)
                    # Locate the header row dynamically since reference workbooks may include title banners.
                    header_row_idx = None
                    for r_idx in range(min(15, len(df_raw))):
                        row_vals = [str(x).strip().lower() for x in df_raw.iloc[r_idx].values]
                        if any("kode saham" in x or "kode_saham" in x or x == "kode" for x in row_vals):
                            header_row_idx = r_idx
                            break

                    if header_row_idx is not None:
                        df_master = df_raw.iloc[header_row_idx + 1:].copy()
                        df_master.columns = df_raw.iloc[header_row_idx].tolist()
                        col_ticker = find_matching_column(list(df_master.columns), CANDIDATE_TICKER_COLUMNS)
                        if col_ticker:
                            for _, row in df_master.iterrows():
                                raw_t = str(row[col_ticker]).strip().upper()
                                if raw_t and raw_t != "NAN" and len(raw_t) >= 4:
                                    t4 = raw_t[:4]
                                    self.financial_set.add(t4)
                                    self.financial_meta[t4] = {
                                        "ticker": t4,
                                        "name": str(row.get("Nama Emiten", "")).strip(),
                                        "subsector": str(row.get("Subsektor", "")).strip(),
                                        "category": str(row.get("Kategori Usaha", "")).strip()
                                    }
                            loaded = True
                            logger.info(f"Berhasil memuat {len(self.financial_set)} emiten dari file Excel.")
                            break
                except Exception as e:
                    logger.warning(f"Gagal membaca master Excel dari {cand}: {e}. Mencoba sumber cadangan.")

        if not loaded:
            logger.info("Menggunakan Built-in Fallback Master List (103 Emiten Sektor Keuangan BEI).")
            for item in BUILTIN_FINANCIAL_STOCKS:
                t4 = item["ticker"][:4]
                self.financial_set.add(t4)
                self.financial_meta[t4] = item

    def filter_dataframe(self, df: pd.DataFrame, source_info: str) -> Tuple[pd.DataFrame, Dict[str, Any], List[Dict[str, Any]]]:
        """Remove financial sector rows and return (cleaned_df, sheet_stats, dropped_issuer_breakdown)."""
        n_orig = len(df)
        if n_orig == 0:
            return df, {"rows_initial": 0, "rows_final": 0, "rows_removed": 0, "financial_tickers": []}, []

        ticker_col = find_matching_column(list(df.columns), CANDIDATE_TICKER_COLUMNS, df=df)
        sector_col = find_matching_column(list(df.columns), CANDIDATE_SECTOR_COLUMNS, df=df)

        if not ticker_col and not sector_col:
            # Preserve metadata or data-dictionary sheets that lack ticker and sector columns.
            return df, {
                "ticker_column": "TIDAK DITEMUKAN",
                "rows_initial": n_orig,
                "rows_final": n_orig,
                "rows_removed": 0,
                "financial_tickers": [],
                "status": "Dilewati (Tidak ada kolom ticker)"
            }, []

        is_financial = pd.Series(False, index=df.index)

        if ticker_col:
            norm_series = df[ticker_col].apply(normalize_ticker_root)
            ticker_mask = norm_series.isin(self.financial_set)
            is_financial = is_financial | ticker_mask
        elif sector_col:
            # Fall back to sector keyword matching only when no ticker column exists.
            sector_lower = df[sector_col].astype(str).str.lower()
            pattern = "|".join(FINANCIAL_SECTOR_KEYWORDS)
            sector_mask = sector_lower.str.contains(pattern, na=False, regex=True)
            is_financial = is_financial | sector_mask

        df_dropped = df[is_financial]
        n_removed = len(df_dropped)
        df_clean = df[~is_financial].copy()

        dropped_tickers = []
        if ticker_col and n_removed > 0:
            dropped_tickers = sorted(list(set(df_dropped[ticker_col].dropna().astype(str).str.strip().tolist())))

        detail_list = []
        if ticker_col and n_removed > 0:
            for val, count in df_dropped[ticker_col].value_counts().items():
                val_root = normalize_ticker_root(val)
                meta = self.financial_meta.get(val_root, {})
                detail_list.append({
                    "source": source_info,
                    "ticker": str(val).strip(),
                    "root_ticker": val_root,
                    "rows_dropped": int(count),
                    "company_name": meta.get("name", "Unknown"),
                    "subsector": meta.get("subsector", "Keuangan"),
                    "category": meta.get("category", "")
                })

        stat = {
            "ticker_column": ticker_col or "N/A",
            "sector_column": sector_col or "N/A",
            "rows_initial": n_orig,
            "rows_final": len(df_clean),
            "rows_removed": n_removed,
            "financial_tickers": dropped_tickers,
            "status": "Tersaring" if n_removed > 0 else "Bersih (0 baris keuangan)"
        }

        return df_clean, stat, detail_list

    def process_excel(self, file_path: str, output_path: str) -> bool:
        """Filter all sheets in an Excel workbook while keeping non-ticker metadata sheets intact."""
        logger.info(f"--> Memproses Excel: {os.path.basename(file_path)}")
        try:
            excel_file = pd.ExcelFile(file_path)
            sheet_names = excel_file.sheet_names
            cleaned_sheets = {}
            total_removed = 0

            for sheet in sheet_names:
                df = pd.read_excel(excel_file, sheet_name=sheet)
                source_id = f"{os.path.basename(file_path)} [{sheet}]"
                df_clean, stat, details = self.filter_dataframe(df, source_id)
                cleaned_sheets[sheet] = df_clean
                total_removed += stat["rows_removed"]

                self.audit_log.append({
                    "file_name": os.path.basename(file_path),
                    "sheet_name": sheet,
                    "format": "Excel",
                    **stat,
                    "financial_tickers": ", ".join(stat["financial_tickers"])
                })
                self.dropped_details.extend(details)

            with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                for sheet, df_c in cleaned_sheets.items():
                    df_c.to_excel(writer, sheet_name=sheet, index=False)

            logger.info(f"    Selesai: {total_removed} baris keuangan dibuang -> {output_path}")
            return True

        except PermissionError:
            logger.error(f"[ERROR PERMISSION] File '{file_path}' atau output '{output_path}' sedang terbuka di Microsoft Excel!")
            logger.error("Mohon TUTUP file tersebut di Excel terlebih dahulu, lalu jalankan kembali.")
            return False
        except Exception as e:
            logger.error(f"Gagal memproses Excel '{file_path}': {e}")
            return False

    def process_csv_or_txt(self, file_path: str, output_path: str) -> bool:
        """Filter a CSV or pipe-delimited KSEI TXT file and write back using its original delimiter."""
        logger.info(f"--> Memproses Text/CSV: {os.path.basename(file_path)}")
        try:
            delim = detect_delimiter(file_path)
            logger.info(f"    Delimiter terdeteksi: '{delim}'")

            try:
                df = pd.read_csv(file_path, sep=delim, engine="python", on_bad_lines="skip")
            except Exception:
                df = pd.read_csv(file_path, sep=delim, encoding="latin-1", engine="python", on_bad_lines="skip")

            source_id = os.path.basename(file_path)
            df_clean, stat, details = self.filter_dataframe(df, source_id)

            self.audit_log.append({
                "file_name": os.path.basename(file_path),
                "sheet_name": "(single_table)",
                "format": "CSV/TXT",
                **stat,
                "financial_tickers": ", ".join(stat["financial_tickers"])
            })
            self.dropped_details.extend(details)

            df_clean.to_csv(output_path, sep=delim, index=False)
            logger.info(f"    Selesai: {stat['rows_removed']} baris dibuang -> {output_path}")
            return True

        except PermissionError:
            logger.error(f"[ERROR PERMISSION] File '{file_path}' sedang terbuka di program lain!")
            return False
        except Exception as e:
            logger.error(f"Gagal memproses '{file_path}': {e}")
            return False

    def process_batch(self, file_paths: List[str], output_dir: str = "./Hasil_Filter_NonKeuangan") -> Dict[str, Any]:
        """Run batch filtering across all queued files and export the consolidated Excel audit workbook."""
        os.makedirs(output_dir, exist_ok=True)
        self.audit_log.clear()
        self.dropped_details.clear()

        successful = 0
        failed = 0

        print("\n" + "=" * 70)
        print(" MEMULAI PENYARINGAN BATCH SEKTOR KEUANGAN (IDX FINANCIAL FILTER)")
        print("=" * 70)
        print(f"Total file dalam antrean: {len(file_paths)}")
        print(f"Folder Output: {os.path.abspath(output_dir)}")
        print("-" * 70)

        for idx, f_path in enumerate(file_paths, start=1):
            if not os.path.isfile(f_path):
                logger.warning(f"File tidak ditemukan: {f_path}")
                failed += 1
                continue

            p = Path(f_path)
            out_filename = f"{p.stem}_NonKeuangan{p.suffix}"
            out_path = os.path.join(output_dir, out_filename)

            ext = p.suffix.lower()
            res = False
            if ext in [".xlsx", ".xls"]:
                res = self.process_excel(f_path, out_path)
            elif ext in [".csv", ".txt"]:
                res = self.process_csv_or_txt(f_path, out_path)
            else:
                logger.warning(f"Format tidak didukung: {p.name} ({ext})")
                failed += 1
                continue

            if res:
                successful += 1
            else:
                failed += 1

        audit_file = os.path.join(output_dir, "Log_Penyaringan_Sektor_Keuangan.xlsx")
        self.save_audit_report(audit_file)

        return {
            "total": len(file_paths),
            "successful": successful,
            "failed": failed,
            "output_dir": output_dir,
            "audit_file": audit_file
        }

    def save_audit_report(self, report_path: str):
        """Export summary metrics and per-ticker removal counts to a two-sheet Excel workbook."""
        try:
            df_summary = pd.DataFrame(self.audit_log)
            df_dropped = pd.DataFrame(self.dropped_details)

            with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
                if not df_summary.empty:
                    df_summary.to_excel(writer, sheet_name="Ringkasan_Penyaringan", index=False)
                else:
                    pd.DataFrame([{"info": "Tidak ada data yang diproses"}]).to_excel(writer, sheet_name="Ringkasan_Penyaringan", index=False)

                if not df_dropped.empty:
                    df_dropped.to_excel(writer, sheet_name="Detail_Emiten_Dibuang", index=False)
                else:
                    pd.DataFrame([{"info": "Tidak ada emiten keuangan yang dibuang"}]).to_excel(writer, sheet_name="Detail_Emiten_Dibuang", index=False)

            logger.info(f"Audit Log berhasil disimpan ke: {report_path}")
        except Exception as e:
            logger.error(f"Gagal menyimpan Audit Log ke Excel: {e}")

    def print_terminal_summary(self):
        """Print the batch audit summary table and top removed financial issuers to stdout."""
        print("\n" + "=" * 80)
        print(" RINGKASAN HASIL AUDIT PENYARINGAN SEKTOR KEUANGAN")
        print("=" * 80)
        if not self.audit_log:
            print("Tidak ada file yang berhasil diproses.")
            return

        df_sum = pd.DataFrame(self.audit_log)
        display_cols = ["file_name", "sheet_name", "rows_initial", "rows_final", "rows_removed", "status"]
        avail_cols = [c for c in display_cols if c in df_sum.columns]
        print(df_sum[avail_cols].to_string(index=False))

        total_init = df_sum["rows_initial"].sum() if "rows_initial" in df_sum else 0
        total_rem = df_sum["rows_removed"].sum() if "rows_removed" in df_sum else 0
        total_fin = df_sum["rows_final"].sum() if "rows_final" in df_sum else 0

        print("-" * 80)
        print(f"TOTAL AKUMULATIF: Baris Awal: {total_init:,} | Dibuang: {total_rem:,} | Baris Akhir: {total_fin:,}")
        
        if self.dropped_details:
            print("\nEmiten Sektor Keuangan yang Paling Sering Ditemukan:")
            df_d = pd.DataFrame(self.dropped_details)
            top_dropped = df_d.groupby(["ticker", "company_name", "subsector"])["rows_dropped"].sum().reset_index()
            top_dropped = top_dropped.sort_values(by="rows_dropped", ascending=False).head(10)
            print(top_dropped.to_string(index=False))

        print("=" * 80 + "\n")


def open_gui_file_picker() -> List[str]:
    """Launch a native Tkinter multi-file picker dialog; returns an empty list on headless systems."""
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)

        print("\n[DIALOG] Jendela pemilihan file telah terbuka. Silakan pilih 1 atau beberapa file target...")
        selected_files = filedialog.askopenfilenames(
            title="Pilih File Dataset yang Akan Disaring (Excel / CSV / TXT)",
            filetypes=[
                ("Semua Format Didukung", "*.xlsx *.xls *.csv *.txt"),
                ("Microsoft Excel", "*.xlsx *.xls"),
                ("CSV Files", "*.csv"),
                ("Text Files (KSEI)", "*.txt"),
                ("Semua File", "*.*")
            ]
        )
        root.destroy()
        return list(selected_files)
    except Exception as e:
        logger.warning(f"Tidak dapat membuka antarmuka GUI ({e}). Beralih ke mode konsol.")
        return []


def prompt_cli_files() -> List[str]:
    """Prompt for file paths or glob patterns via stdin when running in headless or CLI mode."""
    print("\n--- MODE INPUT KONSOL ---")
    print("Ketik path file atau pola wildcard (contoh: *.xlsx, data/*.csv, data.txt).")
    print("Pisahkan beberapa file dengan koma, atau tekan Enter untuk memindai file di folder saat ini:")
    user_input = input(">> Path file: ").strip()

    if not user_input:
        # Exclude the master reference file and previously generated outputs when auto-scanning cwd.
        all_candidates = glob.glob("*.xlsx") + glob.glob("*.xls") + glob.glob("*.csv") + glob.glob("*.txt")
        filtered = [
            f for f in all_candidates
            if "Daftar_Saham_Sektor_Keuangan" not in f and "_NonKeuangan" not in f and "Log_Penyaringan" not in f
        ]
        return filtered

    files = []
    tokens = [t.strip().strip('"').strip("'") for t in user_input.split(",")]
    for t in tokens:
        expanded = glob.glob(t)
        if expanded:
            files.extend(expanded)
        elif os.path.isfile(t):
            files.append(t)
    return list(dict.fromkeys(files))


def main():
    import argparse
    parser = argparse.ArgumentParser(description="IDX Financial Sector Batch Filter & Cleaner")
    parser.add_argument("--files", nargs="*", help="Daftar file yang akan disaring")
    parser.add_argument("--outdir", default="./Hasil_Filter_NonKeuangan", help="Folder tujuan penyimpanan hasil")
    parser.add_argument("--master", default=None, help="Path ke file master Excel daftar saham keuangan")
    parser.add_argument("--cli", action="store_true", help="Paksa gunakan antarmuka CLI (tanpa GUI)")

    args = parser.parse_args()

    engine = IDXFinancialFilter(master_excel_path=args.master)

    target_files = []
    if args.files:
        for f in args.files:
            matched = glob.glob(f)
            if matched:
                target_files.extend(matched)
            elif os.path.isfile(f):
                target_files.append(f)
    elif not args.cli:
        target_files = open_gui_file_picker()

    if not target_files:
        target_files = prompt_cli_files()

    if not target_files:
        print("\n[SELESAI] Tidak ada file yang dipilih untuk disaring.")
        return

    print("\n" + "=" * 75)
    print(" ANTREAN FILE YANG AKAN DISARING (ROW-ONLY INTEGRITY MODE):")
    print("=" * 75)
    for i, fp in enumerate(target_files, start=1):
        sz_kb = os.path.getsize(fp) / 1024 if os.path.exists(fp) else 0
        ext = Path(fp).suffix.lower()
        sheet_info = ""
        if ext in [".xlsx", ".xls"] and os.path.exists(fp):
            try:
                xl_probe = pd.ExcelFile(fp)
                sheet_info = f"[{len(xl_probe.sheet_names)} sheets]"
            except Exception:
                sheet_info = ""
        print(f" {i:2d}. {os.path.basename(fp):<40} {sheet_info:<12} ({sz_kb:,.1f} KB)")
    print("-" * 75)

    engine.process_batch(target_files, output_dir=args.outdir)
    engine.print_terminal_summary()


if __name__ == "__main__":
    main()
