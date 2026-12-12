# Pension & Insurance Processing — Simple Step-by-Step Rulebook

This guide explains in plain, simple terms how the system processes portfolio data—from reading the raw Excel file to filling in database names, instruments, natures, ratings, and investment values.

**In short, we are doing two main things:**
1. **Mimicking the Excel VLOOKUP / XLOOKUP process** to match each holding's company name against our master Excel files (`company_mapping_master.xlsx`, `MAIN_Instrument_Master_october.xlsx`, and `company_master_oct.xlsx`).
2. **Applying rule-based fixes after the lookup** (just like filtering columns in Excel and updating Instrument, Nature, Rating, and Investment Value).

That is the entire process.

---

## Where Data Comes From & Where It Goes

| Step | Taken From (Source) | What We Do | Written To (Output Column) |
| :--- | :--- | :--- | :--- |
| **Clean Name** | `PDF_COMPANY_NAME` | Remove URLs, coupon %, dates, and extra symbols | `Actual name` / `Actual Name To FINDOUT` |
| **Coupon %** | `PDF_COMPANY_NAME` | Pull out the interest rate (e.g., `7.80%` $\rightarrow$ `7.8`) | `COUPON`, `COUPON_RATE` |
| **Maturity** | `PDF_COMPANY_NAME` | Full date $\rightarrow$ `MATURITY_DATE` only (Year blank); Year only $\rightarrow$ `MATURITY_YEAR` only (Date blank); fixes `19xx` $\rightarrow$ `20xx` | `MATURITY_DATE`, `MATURITY_YEAR` |
| **Company Lookup** | `Actual name` vs. Master Excels | Mimic Excel lookup across our 3 master files | `PDF_COMPANY_NAME_AS_PER_DATABASE` & initial Instrument/Nature |
| **Rule Fixes** | `PDF_COMPANY_NAME`, `COUPON`, `DB Name` | Filter & fix Instrument, look up Nature, mark `Sovereign` rating | `INSTRUMENT_NAME_AS_PER_DATABASE`, `NATURE_AS_PER_DATABASE`, `RATING` |
| **Investment Value** | `CORPUS_PERCENT`, `FUNDSIZE_IN_Crs` | Calculate only if fund total is `99%` to `101%`; otherwise highlight | `INVESTMENT_VALUE` (`Sheet1`) & `Sheet2` summary |

---

## Step-by-Step Rules (In Exact Order)

### Step 1: Clean the Company Name & Pull Out Coupon and Maturity
Before looking up any company name, we clean `PDF_COMPANY_NAME`:
- Strip website links (like `lifeinsurance.adityabirlacapital.com`) and extra insurer names mixed into the text.
- Change treasury bill codes like `364 DTB ...` into `364 DAYS TREASURY BILL`.
- Pull out the **Coupon %** (both with `%` like `7.80%` and without `%` like `6.94 GOI ...`, or `0 ` for zero-coupon bonds) into `COUPON` and `COUPON_RATE`. Ignore company names with numbers like `360 ONE WAM` or `364 Days T-BILL`.
- Pull out maturity strictly as **either** **Maturity Date** or **Maturity Year** (never both on the same row): if the raw name includes a full date (day + month + year), populate `MATURITY_DATE` and leave `MATURITY_YEAR` blank; if only the year is disclosed (no day), populate `MATURITY_YEAR` and leave `MATURITY_DATE` blank. If a year comes out in the `1900s` (like `1963`), change it to the `2000s` (`2063`).
- Remove coupons and maturity dates from the name to leave a clean **Actual name** ready for lookup.

---

### Step 2: Mimic the Excel Lookups (Finding the Database Name)
We look up each holding in the following order—stopping as soon as a match is found:

1. **Check `company_mapping_master.xlsx` first**:
   - Look for any previously verified `Approved` or `Review` mapping.
2. **Check `MAIN_Instrument_Master_october.xlsx`**:
   - First try an **exact match**.
   - If not found, try matching by ignoring upper/lower case, cleaning `Ltd.` / `Limited` / `and` / `&` / punctuation, or fixing small OCR typos like `|` instead of `l`.
   - If still not found, try a **close match** (at least 88% similar) and mark it as `Review`.
3. **Check `company_master_oct.xlsx`**:
   - Uses the same exact and close-match checks as above. Anything found here starts with Instrument = `Equity` and Nature = `EQ`.
4. **If still not found anywhere**:
   - Add the name to `company_mapping_master.xlsx` with status `Pending`.
   - Leave `PDF_COMPANY_NAME_AS_PER_DATABASE`, `INSTRUMENT_NAME_AS_PER_DATABASE`, and `NATURE_AS_PER_DATABASE` blank until someone approves it.
   - Any entry marked `Rejected` is also kept blank.

---

### Step 3: Rule-Based Fixes After Lookup (Instrument, Nature & Rating)
A company like `Bajaj Finance` or `Reliance Industries` often matches `Equity` during lookup even when the holding is actually a Bond, Debenture, CD, or CP. To fix that, we run these rules **one after another in exact order**, always pulling **Nature** from `Nature Mapping 1.xlsx`:

1. **Has a Coupon $\rightarrow$ `Bond`**:
   - Check `PDF_COMPANY_NAME` (via the extracted `COUPON` column).
   - If it has a coupon, set Instrument = **`Bond`** and Nature = **`Debt`**.
2. **Database Name has `GOI`, `SDL`, or `SGS` $\rightarrow$ `Gilt` or `SDL`**:
   - On rows with coupons / debt (skipping regular equities like `Syrma SGS Technology Ltd.` so they stay `Equity`), check `PDF_COMPANY_NAME_AS_PER_DATABASE`:
   - If it contains `GOI` $\rightarrow$ set Instrument = **`Gilt`** (Nature from Nature Mapping: **`Debt`**).
   - If it contains `SDL` or `SGS` $\rightarrow$ set Instrument = **`SDL`** (Nature from Nature Mapping: **`Debt`**).
3. **Has `NCD` $\rightarrow$ `Debentures`**:
   - If the company name has `NCD` $\rightarrow$ set Instrument = **`Debentures`** (Nature from Nature Mapping: **`Debt`**). *(This overrides `Bond` from Rule 1.)*
4. **Has `CD` (not `NCD`) or `CP` $\rightarrow$ `CD` or `CP`**:
   - If the company name has `CD` (as its own word, never inside `NCD`) $\rightarrow$ set Instrument = **`CD`** (Nature from Nature Mapping: **`Others`**).
   - If it has `CP` (as its own word) $\rightarrow$ set Instrument = **`CP`** (Nature from Nature Mapping: **`Others`**).
5. **Has `T-BILL` $\rightarrow$ `T Bill`**:
   - If the company name has `T-BILL`, `TBILL`, `DTB`, or `Treasury Bill` $\rightarrow$ set Instrument = **`T Bill`** (Nature from Nature Mapping: **`Others`**).
   - *Exception*: If it says `T-BILL LINKED` (like `3M T-BILL LINKED 8.45% Muthoot Finance Ltd`), keep it as **`Bond`**, not `T Bill`.
6. **`Equity` containing `Mutual Fund`, `Fund`, or `ETF` $\rightarrow$ `MFEquity`**:
   - Filter rows where Instrument is still **`Equity`**.
   - If the company name contains `Mutual Fund`, `Fund` (or `Funds`), or `ETF` $\rightarrow$ change Instrument to **`MFEquity`** (Nature from Nature Mapping: **`EQ`**).
7. **Sovereign Rating (`Gilt`, `SDL`, `T Bill`)**:
   - Filter rows where the final Instrument is **`Gilt`** (GOI), **`SDL`**, or **`T Bill`**.
   - Set **`RATING` = `"Sovereign"`**. *(Keep `NATURE_AS_PER_DATABASE` as `Debt` or `Others` from `Nature Mapping 1.xlsx`.)*

---

### Step 4: Investment Value & Fund Total Check (`99%` to `101%`)
1. Add up `CORPUS_PERCENT` separately for every fund (`PDF_FUND_NAME`).
2. **If the fund's total is between `99.0%` and `101.0%`**:
   - Calculate:
     $$\text{INVESTMENT\_VALUE} = \frac{\text{CORPUS\_PERCENT} \times \text{FUNDSIZE\_IN\_Crs}}{100}$$
   - Mark the fund as **`PASS`** in `Sheet2`.
3. **If the fund's total is below `99.0%` or above `101.0%`**:
   - **Do NOT calculate `INVESTMENT_VALUE`** (leave it blank).
   - **Highlight** every row of that fund in `Sheet1` and highlight the fund row in `Sheet2` as **`FLAG / OUT OF RANGE`**.

---

## What Is Done vs. What Is Left

### Already Done
- Cleaning names and extracting `COUPON`, `MATURITY_DATE`, and `MATURITY_YEAR` (with `19xx` $\rightarrow$ `20xx` year fix).
- Excel-style lookups across `company_mapping_master.xlsx`, `MAIN_Instrument_Master_october.xlsx`, and `company_master_oct.xlsx`.
- Post-lookup rules for `Bond`, `Gilt`, `SDL`, `Debentures`, `CD`, `CP`, `T Bill`, `MFEquity` (`Mutual Fund` / `Fund` / `ETF`), `Nature Mapping 1.xlsx` lookup, and `RATING = "Sovereign"`.
- `99% - 101%` corpus check before calculating `INVESTMENT_VALUE`, with out-of-range funds left blank and highlighted.

### Still Left / Optional Next Steps
- **Review `Pending` Names**: Manually review the remaining `Pending` rows in `company_mapping_master.xlsx` and mark them `Approved` or `Rejected`.
- **Other Columns Not Filled Yet**: `ISIN No.`, `INDUSTRY`, `MARKET_CAP`, `RATING_AGENCY_NAME`, and non-Sovereign `RATING` extraction (e.g., `AAA` / `AA+` from raw names).
- **Check Flagged Funds**: Inspect why the out-of-range funds in `Sheet2` didn't add up to `99% - 101%` (or are missing `FUNDSIZE_IN_Crs`).
