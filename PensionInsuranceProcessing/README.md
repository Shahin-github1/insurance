# Pension & Insurance Portfolio Holdings Processing & Enrichment Pipeline

An automated, high-precision entity resolution and quantitative enrichment engine designed to process insurance and pension fund portfolio disclosures. This pipeline replaces manual Excel `XLOOKUP`/`VLOOKUP` workflows with an intelligent multi-tiered matching hierarchy, regex-driven data extraction, and quality control (QC) validation.

---

## 📌 Executive Summary & Key Capabilities

1. **Entity Normalization & Cleaning (`cleaner.py`)**:
   - Strips coupon rates (e.g., `7.80%`, `8.25%`), maturity dates (e.g., `28-Jun-27`, `04-08-2036`), and years (`2032`, `2027`) from raw company disclosure text.
   - Standardizes Sovereign and Treasury instruments (e.g., `364 DTB 14102027` -> `364 DAYS TREASURY BILL`).
   - Produces the normalized **`Absolute name`** column directly from `PDF_COMPANY_NAME`.

2. **Regex Feature Extraction**:
   - **Coupon Rate**: Extracts numerical coupon rates (e.g., `7.80%` -> `7.8`, `7.38%` -> `7.38`).
   - **Maturity Date & Year**: Extracts dates formatted as `DD-Mon-YY`, `DD-Mon-YYYY`, or `DD-MM-YYYY`.
   - **Century Correction**: Ensures no extracted dates fall into the 1900s. Years like `63` or `34` are automatically mapped to `2063` and `2034` (e.g. `28-Jun-1963` -> `28-Jun-2063`).

3. **Conditional Investment Value & Corpus QC Gate ($99.0\% - 101.0\%$)**:
   - First aggregates $\sum \text{CORPUS\_PERCENT}$ per fund (`PDF_FUND_NAME`).
   - Only funds strictly within **$99.0\% \le \sum \text{CORPUS\_PERCENT} \le 101.0\%$** have `INVESTMENT_VALUE` calculated:
     $$\text{INVESTMENT\_VALUE} = \frac{\text{CORPUS\_PERCENT} \times \text{FUNDSIZE\_IN\_Crs}}{100}$$
   - Out-of-range funds leave `INVESTMENT_VALUE` blank and are highlighted across both `Sheet1` and `Sheet2`.
   - Generates an executive audit sheet (`Sheet2`) listing `PDF_FUND_NAME`, `HOLDINGS_COUNT`, `SUM_OF_CORPUS_PERCENT`, `SUM_OF_INVESTMENT_VALUE`, and `QC_STATUS (99% - 101%)`.

4. **Rule-Based Instrument, Nature & Sovereign Rating Classification (`classifier.py`)**:
   After hierarchical company lookup (`matcher.py`), every `Approved`/`Review` row runs sequentially through deterministic rules using `Nature Mapping 1.xlsx`:
   - **Rule 1 (Coupon $\rightarrow$ Bond)**: Extracted coupon in `PDF_COMPANY_NAME` $\rightarrow$ `Bond` (`Debt`).
   - **Rule 2 (GOI / SDL / SGS on Database Name)**: Coupon/non-corporate-equity rows with `GOI` $\rightarrow$ `Gilt` (`Debt`), `SDL`/`SGS` $\rightarrow$ `SDL` (`Debt`), keeping corporate equities like `Syrma SGS Technology Ltd.` as `Equity`.
   - **Rule 3 (NCD $\rightarrow$ Debentures)**: Holdings with `NCD` $\rightarrow$ `Debentures` (`Debt`).
   - **Rule 4 (CD / CP)**: Whole-word `CD` (not `NCD`) $\rightarrow$ `CD` (`Others`); whole-word `CP` $\rightarrow$ `CP` (`Others`).
   - **Rule 5 (T-Bill)**: Treasury Bill rows (`T-BILL`, `TBILL`, `DTB`, `Treasury Bill`, excluding `T-BILL LINKED`) $\rightarrow$ `T Bill` (`Others`).
   - **Rule 6 (Equity Subdivision $\rightarrow$ `MFEquity`)**: `Equity` rows containing whole-word `Mutual Fund`, `Fund`/`Funds`, or `ETF`/`ETFs` $\rightarrow$ `MFEquity` (`EQ`).
   - **Rule 7 (Sovereign Rating)**: Final rows with Instrument in `{SDL, Gilt, T Bill}` receive `RATING = "Sovereign"`, keeping `NATURE_AS_PER_DATABASE` aligned with `Nature Mapping 1.xlsx`.

   > See [RULES_AND_METHODOLOGY.md](RULES_AND_METHODOLOGY.md) for the complete step-by-step documentation of sources, formulas, lookup methods, and target columns.

5. **5-Tier Hierarchical Matching Engine (`matcher.py`)**:
   - **Tier 0**: Checks persistent `company_mapping_master.xlsx` for known aliases and corporate name changes (`Approved` or `Review`).
   - **Tier 1**: Exact Match in **Instrument Master** (`MAIN_Instrument_Master_october.xlsx`).
   - **Tier 2**: Exact Match in **Company Master** (`company_master_oct.xlsx`) (Instrument = `"Equity"`, Nature = `"EQ"`).
   - **Tier 3**: Approximation Match in **Instrument Master**:
     - *Case-insensitive match*
     - *Normalized suffix / punctuation / OCR* (e.g., `Tata Stee| Limited` -> `Tata Steel Ltd.`)
     - *High-confidence Fuzzy match* ($\ge 88\%$)
   - **Tier 4**: Approximation Match in **Company Master**:
     - *Case-insensitive match*
     - *Normalized suffix / punctuation / OCR*
     - *High-confidence Fuzzy match* ($\ge 88\%$)
   - **Tier 5**: Fallback / Staging in `company_mapping_master.xlsx` as `Pending`.

6. **4-Stage Governance Lifecycle (`company_mapping_master.xlsx`)**:
   - `Approved`: Automatically used and populated in final output.
   - `Review`: High-confidence fuzzy match; populated in final output with an audit note.
   - `Pending`: Unmapped or low-confidence records held for manual verification; **not populated** in final output.
   - `Rejected`: Explicitly invalid or excluded holdings; **never populated**.

7. **Auditability (`APPROXIMATION_LEVEL`)**:
   - Every row is stamped with its exact match method (e.g., `Exact Match (Instrument Master)`, `Converted to lowercase`, `Normalized suffix/punctuation/OCR`, `Fuzzy token match (92%)`, or `[Pending] Unmatched`).

---

## 📁 Directory Structure

```
PensionInsuranceProcessing/
│
├── cleaner.py                     # Name normalization & regex extraction logic
├── matcher.py                     # 5-tier hierarchical matching engine & Nature Mapping loader
├── classifier.py                  # Rule-based Instrument, Nature, MFEquity & Sovereign Rating classifier
├── pipeline.py                    # End-to-end processing pipeline & CLI orchestrator
├── gui.py                         # Desktop GUI application (tkinter, EXE-ready via PyInstaller)
├── build_exe.bat                  # One-click Windows .exe builder script
├── verify_rules.py                # Automated unit & workbook assertion test suite
├── OPERATIONS_GUIDE.md            # Complete user & mapper maintenance guide (plain English)
├── RULES_AND_METHODOLOGY.md       # Simple step-by-step rulebook
├── README.md                      # This documentation
│
├── company_mapping_master.xlsx    # Persistent 4-stage mapping master (Approved/Review/Pending/Rejected)
├── MAIN_Instrument_Master_october.xlsx # Primary Instrument Master (Debt + Equity)
├── company_master_oct.xlsx        # Listed Company Master (8,500+ listed equities)
├── Nature Mapping 1.xlsx          # Asset class / nature classification table
└── Insurance_Data_Functions_QC.txt# Formula and rule reference sheet
```

---

## 💻 Requirements & Installation

The pipeline requires **Python 3.9+** and standard Excel handling libraries:

```bash
pip install openpyxl
```

No external database servers or complex environments are required.

---

## 🚀 Usage Guide

### Option A: Desktop GUI (or Standalone `.exe`)
Launch the two-tab graphical suite (**1. Portfolio Holdings Processing** & **2. Modified Duration (MD) Capture**):
```bash
python gui.py
```
To build the unified standalone Windows `.exe` (`InsurancePortfolioProcessor.exe`), double-click **`build_exe.bat`** (requires `pip install pyinstaller pypdfium2 pdfplumber openpyxl`).

> 📖 Before running in production, read **[OPERATIONS_GUIDE.md](OPERATIONS_GUIDE.md)** for the pre-run checklist, how to maintain `company_mapping_master.xlsx`, and the 5-point post-run validation checklist.

### Option B: Command Line (Default Consolidated 18 AMC File)
From within this directory:
```bash
python pipeline.py
```
Or from the project root:
```bash
python PensionInsuranceProcessing/pipeline.py
```

### 2. Processing a Custom File
Specify your input and desired output paths using `--input` and `--output`:
```bash
python pipeline.py --input "path/to/portfolio_input.xlsx" --output "path/to/portfolio_enriched.xlsx"
```
Or via positional arguments:
```bash
python pipeline.py "path/to/portfolio_input.xlsx" "path/to/portfolio_enriched.xlsx"
```

### 3. Custom Master Databases
You can override any master file path if using different monthly snapshots:
```bash
python pipeline.py \
  --input "input.xlsx" \
  --output "output.xlsx" \
  --mapper "company_mapping_master.xlsx" \
  --instrument-master "MAIN_Instrument_Master_october.xlsx" \
  --company-master "company_master_oct.xlsx" \
  --nature-mapping "Nature Mapping 1.xlsx"
```

---

## 🔄 Mapping Governance Workflow

When new unmapped company names appear in source disclosures:

1. **Automatic Staging**:
   - The pipeline logs unmatched records as `Pending` into `company_mapping_master.xlsx`.
   - The final output leaves `PDF_COMPANY_NAME_AS_PER_DATABASE` blank and sets `APPROXIMATION_LEVEL` to `[Pending] Unmatched - Requires Manual Review`.

2. **Manual Review**:
   - Open `company_mapping_master.xlsx`.
   - Filter `STATUS` column for `Pending`.
   - Review `RAW_NAME` and `CLEANED_NAME`. Fill in `MAPPED_DB_NAME`, `INSTRUMENT`, and `NATURE`.
   - Change `STATUS` from `Pending` to:
     - `Approved`: Confirmed official mapping.
     - `Review`: Provisional mapping needing secondary sign-off.
     - `Rejected`: Invalid holding / non-securities line item.

3. **Re-run Pipeline**:
   - Run `python pipeline.py` again.
   - All newly approved entries are automatically resolved and populated in the output.
