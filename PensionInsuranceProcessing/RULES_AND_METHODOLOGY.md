# Pension & Insurance Processing — Complete Rules, Formulas & Methodology Guide

This document provides the end-to-end technical specification for **Module 1 (`PensionInsuranceProcessing/`)**: where input data comes from, every extraction formula, the 5-tier lookup hierarchy, the sequential Instrument/Nature/Rating rules, and the quality control (QC) gates that populate the final workbook.

---

## 1. System Architecture & Data Sources

| Role | File / Artifact | Purpose |
| :--- | :--- | :--- |
| **Input Portfolio** | `october/PROCESSING_FILE/18_amc_concat_file.xlsx` (`Sheet1`) | Raw consolidated AMC holdings across 18 insurers (`20,205` rows, `780` funds). |
| **Mapping Registry** | `company_mapping_master.xlsx` | Persistent 4-stage human-reviewed overrides (`Approved`, `Review`, `Pending`, `Rejected`). |
| **Instrument Master** | `MAIN_Instrument_Master_october.xlsx` (`Final` sheet) | Primary lookup table mapping cleaned company disclosures to Database Company Names, Instruments, and Natures. |
| **Company Master** | `company_master_oct.xlsx` (`Sheet1`) | Secondary listed-company master (`8,500+` companies); defaults matched entities to `Equity` / `EQ`. |
| **Nature Master** | `Nature Mapping 1.xlsx` (`Sheet1`) | Canonical mapping table from `INSTRUMENT_NAME_AS_PER_DATABASE` $\rightarrow$ `Nature` (`EQ`, `Debt`, `Others`). |
| **Enriched Output** | `october/PROCESSING_FILE/18_amc_concat_file_AUTOMATED.xlsx` | Final workbook containing enriched holdings (`Sheet1`) and Fund Corpus QC report (`Sheet2`). |

---

## 2. Step-by-Step Processing Sequence (`pipeline.py`)

When `python PensionInsuranceProcessing/pipeline.py` runs, every row passes through the following **7 stages in strict sequential order**:

### Stage 1: Raw Company Name Cleaning (`cleaner.py` $\rightarrow$ `Actual Name To FINDOUT`)
- **Source Column**: `PDF_COMPANY_NAME`
- **Target Column**: `Actual name` / `Actual Name To FINDOUT`
- **Transformation Rules** (`clean_pdf_company_name()`):
  1. **PDF Header/Footer Bleed Removal**: Strips scraped website URLs (e.g., `lifeinsurance.adityabirlacapital.com`, `.com`, `.in`, `.co.in`) and trailing insurer footer strings.
  2. **DTB Standardization**: Converts `091 DTB ...`, `182 DTB ...`, `364 DTB ...` prefixes into `91 DAYS TREASURY BILL`, `182 DAYS TREASURY BILL`, `364 DAYS TREASURY BILL`.
  3. **Coupon Prefix Stripping**: Removes leading percentage or decimal coupon numbers (`7.80% `, `7.50 `).
  4. **Leading & Trailing Date/Maturity Removal**: Strips leading dates, trailing `(MD ...)`, `MAT ...`, `YYYY-MM-DD`, 8-digit dates, and standalone maturity years (`2033`), plus trailing brackets/hyphens.
  5. **T-Bill Cleanup**: Simplifies `<N> Days T-Bill` to `T-Bill`.

---

### Stage 2: Debt Feature Extraction (`cleaner.py` $\rightarrow$ `COUPON`, `MATURITY_DATE`, `MATURITY_YEAR`)
- **Source Column**: `PDF_COMPANY_NAME`
- **Target Columns**: `COUPON`, `COUPON_RATE`, `MATURITY_DATE`, `MATURITY_YEAR`
- **Coupon Extraction Formula (`extract_coupon()`)**:
  1. Matches any explicit percentage rate in the string (`7.80% HDFC...` $\rightarrow$ `7.8`, `3M T-BILL LINKED 8.45% Muthoot...` $\rightarrow$ `8.45`).
  2. Matches leading decimal numbers without `%` when $0.0 \le \text{val} \le 30.0$ (`6.94 GOI 11 MAY 2036` $\rightarrow$ `6.94`, `10.63IOT UTKAL...` $\rightarrow$ `10.63`), ignoring full `DD.MM.YYYY` dates.
  3. Matches leading zero-coupon marker `0 ` followed by uppercase issuer (`0 BAJAJ FINANCE LTD 21 OCT 2031` $\rightarrow$ `0.0`), while ignoring corporate names like `360 ONE WAM` and `364 Days T-BILL`.
- **Maturity Extraction & Century Correction (`extract_maturity()`)**:
  - Parses textual dates (`16 Feb 2031`, `27-Jul-32`), numeric dates (`23-10-2028`, `28/12/2026`), 8-digit DTB dates (`14102027` $\rightarrow$ `2027-10-14`), and standalone 4-digit years (`2033`).
  - **Century Correction Rule**: Any two-digit year `< 100` or Excel 1900-century artifact (`1934`, `1963`) is mapped into the 2000s (`2034`, `2063`).

---

### Stage 3: Fund Corpus Pre-Check & Conditional `INVESTMENT_VALUE` (`pipeline.py`)
- **Source Columns**: `PDF_FUND_NAME`, `CORPUS_PERCENT`, `FUNDSIZE_IN_Crs`
- **Target Columns**: `INVESTMENT_VALUE` (`Sheet1`) & `SUM_OF_INVESTMENT_VALUE`, `QC_STATUS (99% - 101%)` (`Sheet2`)
- **Two-Pass Execution Formula**:
  1. **Pass 1 (Aggregate per Fund)**:
     $$\text{Total Corpus \%}_{\text{fund}} = \sum_{i \in \text{fund}} \text{CORPUS\_PERCENT}_i$$
  2. **Acceptance Range Gate**: Acceptable tolerance around $100\%$ is **$99.0\% \le \text{Total Corpus \%} \le 101.0\%$**.
  3. **Pass 2 (Conditional Calculation & Highlighting)**:
     - **Within $99.0\% - 101.0\%$ (`PASS`)**:
       $$\text{INVESTMENT\_VALUE} = \text{round}\!\left(\frac{\text{CORPUS\_PERCENT} \times \text{FUNDSIZE\_IN\_Crs}}{100},\ 6\right)$$
     - **Outside $99.0\% - 101.0\%$ (`FLAG / OUT OF RANGE`)**:
       - `INVESTMENT_VALUE` is **not calculated** (left blank `""`).
       - `SUM_OF_INVESTMENT_VALUE` in `Sheet2` is left blank `""`.
       - Every holding row of that fund in `Sheet1` and its summary row in `Sheet2` are **highlighted** (`#FCE4D6` fill, `#9C0006` bold QC text).

---

### Stage 4: 5-Tier Hierarchical Company Lookup (`matcher.py`)
- **Inputs**: Raw `PDF_COMPANY_NAME` & cleaned `Actual Name To FINDOUT`
- **Target Columns**: `PDF_COMPANY_NAME_AS_PER_DATABASE`, initial `INSTRUMENT_NAME_AS_PER_DATABASE`, initial `NATURE_AS_PER_DATABASE`, `APPROXIMATION_LEVEL`
- **Lookup Precedence**:
  1. **Tier 0 — `company_mapping_master.xlsx`**: Checks manually curated `Approved` and `Review` mappings first.
  2. **Tier 1 — Instrument Master Exact**: Exact match against `Actual Name to Search` in `MAIN_Instrument_Master_october.xlsx`.
  3. **Tier 2 — Company Master Exact**: Exact match against `Com_Name` in `company_master_oct.xlsx` (assigns `"Equity"` / `"EQ"`).
  4. **Tier 3 — Instrument Master Approximation**:
     - Case-insensitive match (`Approved`)
     - OCR/suffix/punctuation normalization (`normalize_for_matching()`, e.g., `|` $\rightarrow$ `l`, `Limited`/`Ltd.`, `and`/`&`) (`Approved`)
     - Fuzzy `SequenceMatcher` ratio $\ge 0.88$ (`Review`)
  5. **Tier 4 — Company Master Approximation**: Same 3 sub-steps against `company_master_oct.xlsx`.
  6. **Tier 5 — Governance & Staging**:
     - `Approved` & `Review` records proceed to Stage 5 and populate output columns.
     - Unmatched rows are marked `[Pending] Unmatched - Requires Manual Review`, left blank in output columns, and appended to `company_mapping_master.xlsx`. `Rejected` entries are never populated.

---

### Stage 5: Sequential Post-Lookup Rules (`classifier.py`)
Applied in strict order to all `Approved`/`Review` rows so multi-attribute holdings (e.g., corporate bonds/CP/CD/NCD issued by equity-listed firms) resolve accurately, while always retrieving Nature dynamically from `Nature Mapping 1.xlsx`:

| Order | Filter / Source Column Checked | Match Condition | Target `INSTRUMENT_NAME_AS_PER_DATABASE` | Target `NATURE_AS_PER_DATABASE` *(from Nature Mapping)* | Target `RATING` |
| :---: | :--- | :--- | :--- | :--- | :--- |
| **5.1** | `COUPON` (from `PDF_COMPANY_NAME`) | Extracted coupon is not blank | **`Bond`** | **`Debt`** | *(Unchanged)* |
| **5.2a** | `PDF_COMPANY_NAME_AS_PER_DATABASE` *(on coupon / non-corporate-equity rows)* | Contains whole-word `GOI` | **`Gilt`** | **`Debt`** | *(Set in 5.7)* |
| **5.2b** | `PDF_COMPANY_NAME_AS_PER_DATABASE` *(on coupon / non-corporate-equity rows)* | Contains whole-word `SDL` or `SGS` *(excl. corporate equities like `Syrma SGS Technology Ltd.`)* | **`SDL`** | **`Debt`** | *(Set in 5.7)* |
| **5.3** | `PDF_COMPANY_NAME` / `DB Name` | Contains `NCD` *(overrides Coupon `Bond`)* | **`Debentures`** | **`Debt`** | *(Unchanged)* |
| **5.4a** | `PDF_COMPANY_NAME` / `DB Name` | Contains whole-word `\bCD\b` *(never matching `NCD`)* | **`CD`** | **`Others`** | *(Unchanged)* |
| **5.4b** | `PDF_COMPANY_NAME` / `DB Name` | Contains whole-word `\bCP\b` | **`CP`** | **`Others`** | *(Unchanged)* |
| **5.5** | `PDF_COMPANY_NAME` / `DB Name` | Matches `T-BILL`, `T BILL`, `TBILL`, `DTB`, or `Treasury Bill` *(excl. `T-BILL LINKED` corporate bonds such as Muthoot Finance)* | **`T Bill`** | **`Others`** | *(Set in 5.7)* |
| **5.6** | `INSTRUMENT_NAME_AS_PER_DATABASE` (`Equity`) + `PDF` / `DB Name` | Current Instrument is `Equity` AND name contains whole-word `Mutual Fund`, `Fund`/`Funds`, or `ETF`/`ETFs` | **`MFEquity`** | **`EQ`** | *(Unchanged)* |
| **5.7** | Final Filter on `INSTRUMENT_NAME_AS_PER_DATABASE` | Instrument is in `{SDL, Gilt, T Bill}` | *(Keep `SDL` / `Gilt` / `T Bill`)* | *(Keep Nature from `Nature Mapping 1.xlsx`)* | **`Sovereign`** |

---

### Stage 6: Fund QC Summary Report (`Sheet2`)
Generates `Sheet2` with one row per fund (`PDF_FUND_NAME`):
- `HOLDINGS_COUNT`
- `SUM_OF_CORPUS_PERCENT`
- `SUM_OF_INVESTMENT_VALUE` *(populated for `PASS` funds; blank for `FLAG` funds)*
- `QC_STATUS (99% - 101%)` (`PASS (Within 99% - 101%)` or `FLAG / OUT OF RANGE (<pct>%)` highlighted in `#FCE4D6` / `#9C0006`).

---

### Stage 7: Mapping Registry Persistence (`company_mapping_master.xlsx`)
Appends newly discovered unmatched disclosures to `company_mapping_master.xlsx` as `Pending` without duplicating already staged names.

---

## 3. Verified Execution Metrics (October 2026 Consolidated Run)

Verified by running `python PensionInsuranceProcessing/pipeline.py` and `python PensionInsuranceProcessing/verify_rules.py`:
- **Total Rows**: `20,205` (`20,109` Approved, `76` Review, `20` Pending)
- **Corpus QC Gate (`780` Funds)**:
  - **PASS ($99\% - 101\%$)**: `705` funds (`17,719` rows; `17,236` with non-zero corpus & fund size $\rightarrow$ `INVESTMENT_VALUE` calculated)
  - **FLAGGED (Out of Range)**: `75` funds (`2,486` rows $\rightarrow$ `INVESTMENT_VALUE` blank & highlighted across `Sheet1` and `Sheet2`)
- **Sovereign Rated Rows**: `3,148` (`Gilt`: `2,066`, `SDL`: `887`, `T Bill`: `195`)
- **MFEquity Rows**: `443` (`436` matched directly + `7` reclassified from `Equity` via Stage 5.6)
- **Nature Mapping Mismatches**: `0`

---

## 4. Remaining Gaps / Future Enhancements

1. **Resolve Remaining `Pending` Entries**: Review the `20` `Pending` holdings in `company_mapping_master.xlsx` and promote them to `Approved` or `Rejected`.
2. **Corporate Credit Ratings (`RATING`, `RATING_AGENCY_NAME`)**: Currently `RATING` captures all `3,148` Sovereign instruments plus `190` pre-existing corporate ratings; rating extraction from raw descriptions and agency normalization remain open.
3. **Additional Instrument Rules**: Dedicated post-lookup rules for `ZCB`, `FD`, `TREPS`/`Money Market`, `MFDebt`, and `REITs & InvITs` if needed beyond Stage 4 Instrument Master lookup.
4. **Master Metadata Enrichment (`ISIN No.`, `INDUSTRY`, `MARKET_CAP`)**: Can be mapped from `company_master_oct.xlsx` (`ISIN_Code`, `Industry`, `Sect_Name`) in a future enhancement.
5. **Audit Flagged Funds**: Investigate the `75` out-of-range funds (and `451` rows missing `FUNDSIZE_IN_Crs`) in `Sheet2`.
