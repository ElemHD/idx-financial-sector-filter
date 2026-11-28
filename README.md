# idx-financial-sector-filter

![Python](https://img.shields.io/badge/Python-3.8%2B-3776AB?logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-Data_Pipeline-150458?logo=pandas&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/Excel-Multi--Sheet_Engine-217346?logo=microsoft-excel&logoColor=white)
![Colab](https://img.shields.io/badge/Google_Colab-Notebook_Ready-F9AB00?logo=googlecolab&logoColor=white)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)

Batch filtering engine for empirical capital market research on the Indonesia Stock Exchange (IDX). It excludes all 103 issuers in **IDX-IC Sector G (Financials)** from multi-sheet Excel workbooks (`.xlsx`, `.xls`), delimited text datasets (`.csv`), and KSEI security balance files (`Balancepos*.txt`) while preserving column schemas, floating-point precision, and missing values for downstream econometric tools such as Stata, R, and Python.

---

## Executive Overview & Core Capabilities

In empirical corporate finance and accounting research (such as leverage, working capital, earnings management, or Tobin's Q regressions), financial institutions operate under distinct regulatory capital adequacy rules (OJK/Basel III) and balance-sheet structures where high debt ratios reflect deposit liabilities rather than corporate distress. Removing Sector G issuers before panel construction is standard practice, yet manual filtering across multi-year, multi-sheet workbooks and raw KSEI extracts often breaks derivative tickers, alters numeric formatting, or drops metadata tabs.

`idx-financial-sector-filter` automates this exclusion across heterogeneous raw datasets and produces a two-sheet Excel audit workbook for research reproducibility.

- **103-Issuer IDX-IC Sector G Registry:** Matches against all 103 financial sector issuers across 5 subsectors (Banking: 46, Financing Institutions: 15, Investment Services & Securities: 6, Insurance: 19, Financial Holdings & Investment Companies: 17). Loads from `Daftar_Saham_Sektor_Keuangan_BEI.xlsx` when present, or falls back to an embedded 103-ticker dictionary (`BUILTIN_FINANCIAL_STOCKS` / `financial_stocks_master.json`) for zero-dependency execution.
- **4-Character Root Ticker Normalization:** Strips whitespace, removes Yahoo Finance `.JK` suffixes (`BBCA.JK` -> `BBCA`), and slices the 4-character parent issuer root (`ticker[:4]`) so derivative securities in KSEI datasets such as warrants (`BBKP-W`) and rights issues (`BACA-R`) are dropped alongside their parent financial institution.
- **Type-Guarded Column Discovery:** Scans column headers against 17 Indonesian and English ticker aliases (`ticker`, `code`, `kode_saham`, `kode_emiten`, `emiten`, `sec_code`, `stock_code`, etc.) while rejecting purely numeric columns and aggregate metrics (`total_`, `num_`, `jumlah_`, `lembar_`, `price_`, `volume_`, `pct_`, `date_`). Falls back to sector keyword matching only when no ticker column exists.
- **Multi-Format & Multi-Sheet Preservation:** Filters every data sheet inside `.xlsx`/`.xls` workbooks while passing non-ticker metadata or data-dictionary sheets through unmodified. Sniffs CSV and KSEI text delimiters (`|`, `;`, `,`, `\t`) from the first 10 lines, handles `utf-8` and `latin-1` encodings, and writes cleaned outputs using the original separator.
- **Stata-Ready Row-Only Integrity:** Performs strict boolean row indexing (`df[~is_financial]`) without mutating column names, floating-point precision, or `NaN` missing value representations.
- **Two-Sheet Excel Audit Trail:** Exports `Log_Penyaringan_Sektor_Keuangan.xlsx` detailing per-sheet initial/final/removed row counts (`Ringkasan_Penyaringan`) and per-issuer removal counts with subsector classifications (`Detail_Emiten_Dibuang`).

---

## Visual End-to-End Pipeline

```mermaid
flowchart LR
    subgraph Ingestion["1. Raw Research Files"]
        I1["Multi-Sheet Excel\n(.xlsx / .xls)"]
        I2["Panel & Market CSV\n(comma ',' / semicolon ';')"]
        I3["KSEI Balancepos TXT\n(pipe-delimited '|')"]
    end

    subgraph Discovery["2. Column & Format Discovery"]
        D1["Delimiter Sniffer\n(First 10 lines: | ; , tab)"]
        D2["17-Alias Ticker Matcher\n+ Numeric/Aggregate Guard"]
        D3["Metadata Sheet Passthrough\n(No ticker/sector col -> keep intact)"]
    end

    subgraph Filtering["3. Normalization & O(1) Masking"]
        F1["Ticker Root Normalizer\n(Trim, strip .JK, slice [:4] for -W/-R)"]
        F2["103-Issuer Sector G Hash Set\n(Excel Reference / Built-in Fallback)"]
        F3["Strict Row-Level Filter\n(df[~is_financial])"]
    end

    subgraph Deliverables["4. Stata-Ready Outputs & Audit"]
        O1["Cleaned Datasets\n(*_NonKeuangan.xlsx / .csv / .txt)"]
        O2["Two-Sheet Audit Workbook\n(Log_Penyaringan_Sektor_Keuangan.xlsx)"]
    end

    I1 --> D2
    I2 & I3 --> D1 --> D2
    D2 -->|No ticker col| D3 --> O1
    D2 -->|Ticker/Sector col found| F1
    F1 & F2 --> F3
    F3 --> O1 & O2
```

---

## System Architecture & Module Map

```mermaid
graph TD
    subgraph Interfaces["User Interfaces & Entry Points"]
        UI_GUI["Tkinter Native Multi-File Picker\n(open_gui_file_picker)"]
        UI_CLI["CLI Argument & Glob Parser\n(filter_sektor_keuangan.py --files / --cli)"]
        UI_BATCH["Multi-Dataset Folder Runner\n(run_batch_dataset_filter.py)"]
        UI_COLAB["Google Colab Notebook\n(filter_sektor_keuangan_colab.ipynb)"]
        UI_TEST["Synthetic Test Suite Generator\n(generate_test_datasets.py)"]
    end

    subgraph CoreEngine["Core Filtering Engine (filter_sektor_keuangan.py)"]
        CLS["IDXFinancialFilter Class"]
        FN_LOAD["load_master_reference()\nDynamic header scan (rows 0..14)"]
        FN_COL["find_matching_column()\nExact + substring match with EXCLUDED_TICKER_PATTERNS"]
        FN_NORM["normalize_ticker_root()\nUppercase, strip .JK, 4-char parent root"]
        FN_DELIM["detect_delimiter()\nFrequency counter across | ; , tab"]
        FN_DF["filter_dataframe()\nVectorized boolean masking & dropped ticker counter"]
        FN_IO["process_excel() / process_csv_or_txt()\nopenpyxl & xlsxwriter constant_memory writers"]
        FN_AUDIT["save_audit_report() & print_terminal_summary()"]
    end

    subgraph ReferenceStore["Master Reference Registry (103 Sector G Issuers)"]
        REF_XLSX["Daftar_Saham_Sektor_Keuangan_BEI.xlsx\n(Primary external workbook)"]
        REF_JSON["financial_stocks_master.json\n(Machine-readable JSON registry)"]
        REF_MEM["BUILTIN_FINANCIAL_STOCKS\n(Embedded zero-dependency fallback)"]
    end

    subgraph Storage["Output & Audit Artifacts"]
        OUT_DIR["Hasil_Filter_NonKeuangan/\n(*_NonKeuangan.xlsx, *.csv, *.txt)"]
        OUT_SUB["Per-Dataset Numbered Subfolders\n(01_<dataset>/Log_Audit_<dataset>.xlsx)"]
        OUT_LOG["Consolidated Audit Workbook\n(Log_Penyaringan_Sektor_Keuangan.xlsx)"]
    end

    UI_GUI & UI_CLI --> CLS
    UI_BATCH --> CLS
    UI_TEST -->|Generates ./sample_data/*| UI_CLI
    UI_COLAB -->|Standalone in-memory port| FN_DF

    CLS --> FN_LOAD
    FN_LOAD --> REF_XLSX
    FN_LOAD -.->|Fallback| REF_MEM
    REF_JSON -.->|Mirrors| REF_MEM

    CLS --> FN_IO
    FN_IO --> FN_DELIM & FN_DF
    FN_DF --> FN_COL & FN_NORM
    FN_IO --> OUT_DIR
    UI_BATCH --> OUT_SUB
    CLS --> FN_AUDIT --> OUT_LOG
```

---

## Project Directory Structure

```text
idx-financial-sector-filter/
├── filter_sektor_keuangan.py               # Core filtering engine, Tkinter GUI picker, and CLI entry point
├── run_batch_dataset_filter.py             # Batch runner for ./dataset/ with per-file audit subfolders
├── generate_test_datasets.py               # Synthetic dataset generator (multi-sheet Excel, CSV, KSEI pipe TXT)
├── filter_sektor_keuangan_colab.ipynb      # Interactive Google Colab notebook with browser upload & zip export
├── financial_stocks_master.json            # Machine-readable registry of all 103 IDX-IC Sector G issuers
├── Daftar_Saham_Sektor_Keuangan_BEI.xlsx   # Reference Excel workbook of the 103 IDX financial sector issuers
├── requirements.txt                        # Python package dependencies (pandas, numpy, openpyxl, XlsxWriter)
├── LICENSE                                 # MIT open-source license
├── .gitignore                              # Git ignore rules protecting raw research datasets and local outputs
└── README.md                               # Architecture, pipeline, and usage documentation
```

---

## Quickstart & Configuration Guide

### 1. Prerequisites & Installation

Requires **Python 3.8+**. Clone the repository and install the dependencies:

```bash
git clone https://github.com/ElemHD/idx-financial-sector-filter.git
cd idx-financial-sector-filter
pip install -r requirements.txt
```

### 2. Master Reference Configuration

No `.env` or API keys are required. By default, `IDXFinancialFilter` looks for `Daftar_Saham_Sektor_Keuangan_BEI.xlsx` in the working directory or script directory. If the workbook is omitted or moved, the engine automatically loads the 103-issuer `BUILTIN_FINANCIAL_STOCKS` registry so filtering continues without interruption.

### 3. Verify Installation with Synthetic Test Data

Generate the 4-format synthetic test suite in `./sample_data/` and run the batch filter:

```bash
python generate_test_datasets.py
python filter_sektor_keuangan.py --files "sample_data/*"
```

Verification checkpoints:
- `Sample_Laporan_Keuangan_MultiSheet.xlsx`: Drops financial tickers from `2021_Kuartalan` (`BBCA`, `BBRI`, `BMRI`, `ARTO`, `ADMF`) and `2022_Audit_Tahunan` (`BBNI`, `BBTN`, `BFIN`, `WOMF`, `TUGU`, `SRTG`) while preserving `Kamus_Variabel_Metadata` untouched (`0` rows removed).
- `Sample_Data_Pasar_Daily.csv`: Strips `.JK` suffixes and removes `BBCA.JK`, `BBRI.JK`, and `BMRI.JK` while keeping `TLKM.JK`, `ASII.JK`, and `GOTO.JK`.
- `Sample_Stata_Panel_Semicolon.csv`: Detects the `;` separator, drops `BRIS`, `PNBN`, and `BBYB`, and exports a `;`-delimited file.
- `Sample_Balancepos_KSEI.txt`: Detects the `|` separator and removes common stock `BBCA`, warrant `BBKP-W`, and rights issue `BACA-R`.

---

## Usage & Command Reference

### 1. Interactive Desktop GUI (Multi-File Picker)

Run the main script with no arguments to launch the native OS file selection dialog (`tkinter.filedialog`):

```bash
python filter_sektor_keuangan.py
```

Select one or multiple `.xlsx`, `.xls`, `.csv`, or `.txt` files. Cleaned files and `Log_Penyaringan_Sektor_Keuangan.xlsx` are written to `./Hasil_Filter_NonKeuangan/`.

### 2. Command-Line Interface (CLI) Flags

| Flag | Arguments | Default | Description |
|:---|:---|:---|:---|
| `--files` | `<path/glob> [...]` | *(GUI / stdin)* | One or more file paths or wildcard glob patterns to filter (e.g., `"data/*.xlsx" "data/*.csv"`). |
| `--outdir` | `<dir_path>` | `./Hasil_Filter_NonKeuangan` | Target directory where cleaned `*_NonKeuangan.*` datasets and the audit workbook are saved. |
| `--master` | `<excel_path>` | `None` *(auto-detect)* | Custom path to an Excel master reference workbook containing financial sector tickers. |
| `--cli` | *(boolean flag)* | `False` | Bypass the Tkinter GUI picker and prompt for file paths or globs in the terminal. |

Examples:

```bash
# Filter specific files or wildcard patterns
python filter_sektor_keuangan.py --files "sample_data/*.xlsx" "sample_data/*.csv" "sample_data/*.txt"

# Specify a custom output directory and custom master reference workbook
python filter_sektor_keuangan.py --files "data/*" --outdir "./cleaned_output" --master "Daftar_Saham_Sektor_Keuangan_BEI.xlsx"

# Run interactive terminal prompt on headless servers
python filter_sektor_keuangan.py --cli
```

### 3. Python API for Custom Preprocessing Pipelines

Import `IDXFinancialFilter` directly into your own scripts or notebooks:

```python
import pandas as pd
from filter_sektor_keuangan import IDXFinancialFilter

engine = IDXFinancialFilter()

# Filter an in-memory DataFrame
df_raw = pd.read_csv("sample_data/Sample_Data_Pasar_Daily.csv")
df_clean, stats, dropped_details = engine.filter_dataframe(df_raw, source_info="Daily_Market_2023")
print(f"Removed {stats['rows_removed']} rows: {stats['financial_tickers']}")

# Or process a batch of files and write the Excel audit report
result = engine.process_batch(
    file_paths=["sample_data/Sample_Laporan_Keuangan_MultiSheet.xlsx"],
    output_dir="./Hasil_Filter_NonKeuangan"
)
```

### 4. Dedicated Multi-Dataset Folder Runner (`run_batch_dataset_filter.py`)

For large multi-file research datasets placed inside `./dataset/`, run:

```bash
python run_batch_dataset_filter.py
```

This runner uses `xlsxwriter` in `constant_memory` mode (falling back to `openpyxl` if unavailable) to stream large multi-sheet Excel workbooks and produces both consolidated root outputs and numbered per-dataset subfolders (`01_<dataset_name>/Log_Audit_<dataset_name>.xlsx`).

### 5. Google Colab Notebook

Open [filter_sektor_keuangan_colab.ipynb](filter_sektor_keuangan_colab.ipynb) in Google Colab and run the cells top to bottom to upload local datasets from your browser, inspect the audit summary DataFrame inline, and download a single `Hasil_Filter_NonKeuangan.zip` archive.

---

## Master Reference: 103 IDX-IC Sector G (Financials) Issuers

| Subsector | 4-Character Root Ticker Codes | Count |
|:---|:---|:---:|
| **Banking** (*Perbankan*) | `BBCA`, `BBRI`, `BMRI`, `BBNI`, `BBTN`, `BRIS`, `BNGA`, `BDMN`, `NISP`, `PNBN`, `MEGA`, `BNLI`, `BTPN`, `BTPS`, `BJBR`, `BJTM`, `BEKS`, `ARTO`, `BBYB`, `BANK`, `BBHI`, `AGRO`, `AMAR`, `BCIC`, `MAYA`, `BBKP`, `BBMD`, `BGTG`, `BINA`, `BMAS`, `BNBA`, `BNII`, `BSIM`, `BSWD`, `BVIC`, `DNAR`, `INPC`, `MCOR`, `NOBU`, `PNBS`, `SDRA`, `BACA`, `BABP`, `BKSW`, `MASB`, `SUPA` | 46 |
| **Financing Institutions** (*Lembaga Pembiayaan*) | `ADMF`, `BFIN`, `CFIN`, `WOMF`, `MFIN`, `IMJS`, `VRNA`, `TRUS`, `BBLD`, `DEFI`, `FUJI`, `HDFA`, `IBFN`, `TIFA`, `VTNY` | 15 |
| **Investment Services & Securities** (*Jasa Investasi*) | `TRIM`, `PANS`, `RELI`, `YULE`, `PADI`, `AMOR` | 6 |
| **Insurance** (*Asuransi*) | `PNLF`, `PNIN`, `TUGU`, `ASRM`, `ASBI`, `ASDM`, `ASJT`, `ASMI`, `LPGI`, `AMAG`, `ABDA`, `AHAP`, `JMAS`, `LIFE`, `BHAT`, `MREI`, `VINS`, `MTWI`, `YOII` | 19 |
| **Holdings & Investment Companies** (*Holding & Investasi*) | `SRTG`, `SMMA`, `APIC`, `BCAP`, `DNET`, `LPPS`, `NICK`, `OCAP`, `PEGE`, `PLAS`, `POOL`, `SFAN`, `VICO`, `CASA`, `GSMF`, `PALM`, `STAR` | 17 |
| **Total IDX-IC Sector G Issuers** | | **103** |

---

## License

Released under the [MIT License](LICENSE).
