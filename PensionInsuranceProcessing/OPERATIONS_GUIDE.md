# Operations & Maintenance Guide — How to Run This System Safely

This guide tells you **everything you need to do before, during, and after running** the Pension & Insurance Portfolio Processing system—whether you run it from the **GUI / `.exe`** or the command line.

---

## 1. How the Whole System Works (Big Picture)

Think of the system as automating your exact Excel workflow in **4 simple steps**:

1. **Clean & Pull Numbers from `PDF_COMPANY_NAME`**:
   - Cleans URLs/dates out of raw names into `Actual Name To FINDOUT`.
   - Pulls out `COUPON`, plus `MATURITY_DATE` (only when full date is given, leaving Year blank) or `MATURITY_YEAR` (only when just the year is given, leaving Date blank), automatically fixing `19xx` years to `20xx`.
2. **Mimic Excel Lookups (`VLOOKUP`/`XLOOKUP`)**:
   - Most of your **Database Name**, **Instrument**, and **Nature** come directly from **`MAIN_Instrument_Master_october.xlsx`**.
   - Before checking Instrument Master, it checks your personal **`company_mapping_master.xlsx`** (so your manual decisions always win).
   - If not in Instrument Master, it checks **`company_master_oct.xlsx`** (listed equities $\rightarrow$ `Equity` / `EQ`).
3. **Fix Multi-Instrument Companies After Lookup (Rule-Based Fixes)**:
   - *Why we need this step*: Many companies (like Bajaj Finance, HDFC Bank, Piramal Finance, Reliance Industries, etc.) appear multiple times in the Instrument Master under Equity, Bond, Debentures, CP, or CD. A name lookup alone often picks `Equity` by mistake.
   - So after the lookup, the system applies the filter rules in exact order (`Coupon` $\rightarrow$ `Bond`, `GOI` $\rightarrow$ `Gilt`, `SDL`/`SGS` $\rightarrow$ `SDL`, `NCD` $\rightarrow$ `Debentures`, `CD`, `CP`, `T-BILL` $\rightarrow$ `T Bill`, `Equity` + `Mutual Fund`/`Fund`/`ETF` $\rightarrow$ `MFEquity`), pulls `Nature` from `Nature Mapping 1.xlsx`, and marks `Gilt` / `SDL` / `T Bill` as `RATING = "Sovereign"`.
4. **Check Fund Corpus Totals (`99%` to `101%`) & Calculate `INVESTMENT_VALUE`**:
   - Adds up `CORPUS_PERCENT` for every fund.
   - Calculates `INVESTMENT_VALUE` **only** if the fund total is between `99.0%` and `101.0%`.
   - Out-of-range funds are left blank in `INVESTMENT_VALUE` and **highlighted** in both `Sheet1` and `Sheet2`.

---

## 2. What You Must Prepare Before Running

Make sure these **5 files** are ready before you start:

1. **Your Input Portfolio Excel file** (for example `18_amc_concat_file.xlsx`):
   - Make sure the sheet is named `Sheet1` (or it's the active/only sheet).
   - Check that these required columns exist in Row 1 with spelling matching:
     - `PDF_COMPANY_NAME` *(required)*
     - `PDF_FUND_NAME`
     - `CORPUS_PERCENT`
     - `FUNDSIZE_IN_Crs`
   - **Important**: If you copied data from an image/scanned PDF (like Star Union), keep `PDF_COMPANY_NAME` **verbatim as printed in the factsheet**—do not guess or rewrite company names.
2. **The 4 Master Files** (keep them in the same folder as `gui.py` / `InsurancePortfolioProcessor.exe`):
   - `company_mapping_master.xlsx` *(your Mapper)*
   - `MAIN_Instrument_Master_october.xlsx` *(your main Instrument Master—or swap in a newer month's master)*
   - `company_master_oct.xlsx` *(listed equity Company Master)*
   - `Nature Mapping 1.xlsx` *(Instrument $\rightarrow$ Nature lookup table)*
3. **Close the Excel files before running!**
   - Make sure your Input file, Output file, and `company_mapping_master.xlsx` are **not open in Excel** when you click Run, otherwise Windows will block saving (`PermissionError`).

---

## 3. What the Mapper (`company_mapping_master.xlsx`) Is For & How to Maintain It

### Why We Have the Mapper
Your master databases (`MAIN_Instrument_Master_october.xlsx` and `company_master_oct.xlsx`) should stay clean as official reference files. Meanwhile, AMC PDFs always invent strange spellings, abbreviations, typos, or newly merged names (for example: `Eternal Ltd` $\rightarrow$ `Eternal Ltd. (Erstwhile Zomato Ltd.)`).

**`company_mapping_master.xlsx` is your permanent memory bank.**
- Every time you approve a name here once, the system remembers it forever—every future month will automatically match it on Priority #1 without manual work.
- It also safely pauses unknown names (`Pending`) instead of letting wrong data enter your final report.

### The 4 Status Values in the Mapper
Open `company_mapping_master.xlsx` and look at the **`STATUS`** column:

| Status | What It Means | Does It Fill Into Output? | What You Should Do |
| :--- | :--- | :--- | :--- |
| **`Approved`** | Verified & confirmed official mapping. | **Yes** | Leave it alone—works automatically forever. |
| **`Review`** | System found a close match ($\ge 88\%$ similar) or provisional entry. | **Yes** *(stamped as Review)* | Double-check `MAPPED_DATABASE_NAME`. If right, change to `Approved`. If wrong, fix it! |
| **`Pending`** | Unknown company name logged automatically by the pipeline. | **No** *(left blank in output)* | **You must review this!** Fill in the correct DB name, Instrument & Nature, and change status to `Approved` (or `Rejected`). |
| **`Rejected`** | Junk text / total line / invalid entry that should never map. | **No** *(kept blank)* | Leave it as `Rejected` so it never pollutes your output. |

### Step-by-Step Routine to Maintain the Mapper
1. Run the pipeline once on your new month's portfolio.
2. Check the **Pending Review** count (shown in the GUI badge and log). If `> 0`, click **📝 Open Mapper** (or open `company_mapping_master.xlsx`).
3. Filter column `STATUS` = **`Pending`**.
4. For each `Pending` row:
   - Look at `RAW_NAME` (from PDF) and `CLEANED_NAME`.
   - Find the official name in `MAIN_Instrument_Master_october.xlsx` or `company_master_oct.xlsx` and paste it into **`MAPPED_DATABASE_NAME`**.
   - Fill **`INSTRUMENT_NAME`** (using official spellings like `Equity`, `Bond`, `Debentures`, `Gilt`, `SDL`, `T Bill`, `MFEquity`, `Money Market`, `CD`, `CP`) and **`NATURE`** (`EQ`, `Debt`, `Others`).
   - Change **`STATUS`** from `Pending` to **`Approved`** (or **`Rejected`** if it is just a garbage footer/heading row).
5. **Save and close** `company_mapping_master.xlsx`.
6. Click **▶ Run Pipeline** again—all newly approved rows will now be filled in cleanly!

> **Never delete existing rows in `company_mapping_master.xlsx`**, and never rename its columns (`RAW_NAME`, `CLEANED_NAME`, `MAPPED_DATABASE_NAME`, `INSTRUMENT_NAME`, `NATURE`, `STATUS`, ...).

---

## 4. How to Run the System

### Option A: Using the GUI or `.exe` (Recommended)
1. Double-click **`InsurancePortfolioProcessor.exe`** (or run `python PensionInsuranceProcessing/gui.py`).
   - *(To build/rebuild the `.exe` anytime on Windows, double-click **`build_exe.bat`** inside `PensionInsuranceProcessing/`.)*
   - The app opens a two-tab suite: **Tab 1 (`1. Portfolio Holdings Processing`)** for holdings lookup/classification/QC, and **Tab 2 (`2. Modified Duration (MD) Capture`)** for capturing monthly Modified Duration from AMC factsheets + ICICI portal.
2. In **Tab 1**: confirm all 4 master files show green **`FOUND`** status, choose your **Input Portfolio (.xlsx)**, select the **Sheet Name**, **Match Strictness** (`88%`, `93%`, or `100%`), and processing toggles, then click **▶ Run Pipeline** and **✓ Verify Output**.
3. If any `Pending` rows were logged, click **📝 Open Mapper**, resolve them, close Excel, and click **▶ Run Pipeline** once more.
4. In **Tab 2 (`Modified Duration (MD) Capture`)**: pick the prior-month MD workbook, select **Previous Month Column** (`Auto-Detect Latest` or a specific month), **Target Month**, **Factsheet Root Folder**, and **ICICI Source** (`Use Cached ICICI JSON File` or `Live Scrape from ICICI Portal (Internet)`), then click **▶ Run MD Capture** and **✓ Audit MD Output**.

### Option B: Using Command Prompt / PowerShell
```bash
python PensionInsuranceProcessing/pipeline.py --input "path/to/input.xlsx" --output "path/to/output.xlsx"
```
To run the automated audit check afterward:
```bash
python PensionInsuranceProcessing/verify_rules.py
```

---

## 5. Rules to Remember While Running & Preparing Data

Keep these rules in mind whenever you bring in a new month's files:
1. **Do NOT alter `PDF_COMPANY_NAME`**: Keep raw factsheet names verbatim so the audit trail stays intact and `company_mapping_master.xlsx` stays consistent.
2. **Never use fuzzy matching blindly on similar company names**: Always inspect any row whose `APPROXIMATION_LEVEL` says **`Fuzzy token match`** (`Review`)—for example, make sure `Mahindra & Mahindra` wasn't matched to `Kotak Mahindra`, or `Power Finance` wasn't confused with another entity.
3. **Corporate Bonds without Coupon in Factsheet**: Remember that Rule 5.1 turns a holding into `Bond` when `PDF_COMPANY_NAME` contains a **Coupon**. If an AMC factsheet (like Star Union's `Industry Corporate Bond` section) does not print the coupon rate next to a company like `BAJAJ FINANCE LTD.`, the lookup will pick `Equity` (unless mapped otherwise or handled manually). Always verify `INSTRUMENT_NAME` vs `INSTRUMENT_NAME_AS_PER_DATABASE` for corporate bond sections!
4. **`Sovereign` goes in `RATING`, NOT `NATURE`**: `NATURE_AS_PER_DATABASE` always comes strictly from `Nature Mapping 1.xlsx` (`Gilt` $\rightarrow$ `Debt`, `SDL` $\rightarrow$ `Debt`, `T Bill` $\rightarrow$ `Others`), while `RATING` is marked **`Sovereign`** for those 3 instruments.
5. **`INVESTMENT_VALUE` is strictly gated by `99% - 101%`**: Never manually calculate `INVESTMENT_VALUE` for a highlighted fund outside `99% - 101%` without first fixing why its `CORPUS_PERCENT` didn't add up to ~100%.

---

## 6. Post-Run Verification & Manual Checklist (Before Submitting Output)

Before sending your `_AUTOMATED.xlsx` file to anyone, run through this quick **5-point sign-off checklist**:

- [ ] **1. Run `✓ Verify Output` in the GUI**: Confirm **0 Nature mismatches**, **0 missing Sovereign ratings**, and **0 Equity rule violations**.
- [ ] **2. Check `Pending` Rows (`APPROXIMATION_LEVEL`)**: Filter `Sheet1` column `APPROXIMATION_LEVEL` for `[Pending]` or `[Rejected]`. Make sure no genuine holding was left blank because of an unresolved company name.
- [ ] **3. Spot-Check `Fuzzy token match` (`Review`) Rows**: Filter `APPROXIMATION_LEVEL` for `Fuzzy` and verify each suggested database match is genuinely the same company.
- [ ] **4. Inspect `Sheet2` Flagged Funds (Highlighted Rows)**:
  - Open `Sheet2` and filter `QC_STATUS` for `FLAG / OUT OF RANGE`.
  - Check why those funds fell outside `99% - 101%` (e.g., missing cash/MM row in PDF extraction, missing holdings, or duplicate fund rows).
  - Also check if any `PASS` fund is missing `FUNDSIZE_IN_Crs` (leaving `INVESTMENT_VALUE` blank).
- [ ] **5. Quick Spot-Check on Fixed Instruments**:
  - Filter `INSTRUMENT_NAME_AS_PER_DATABASE` = `Equity` and verify **no row has a `COUPON`** and **no row contains `Mutual Fund`, `Fund`, or `ETF`**.
  - Filter `INSTRUMENT_NAME_AS_PER_DATABASE` in (`Gilt`, `SDL`, `T Bill`) and verify `RATING` = **`Sovereign`**.
  - Check any `Corporate Bond` rows (if raw `INSTRUMENT_NAME` exists) that lacked a coupon rate in PDF to confirm none fell back to `Equity`.
