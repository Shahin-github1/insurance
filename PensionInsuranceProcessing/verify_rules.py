import os
import re
import openpyxl
from cleaner import clean_pdf_company_name, extract_coupon, extract_maturity
from classifier import classify_instrument_nature_and_rating

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(SCRIPT_DIR)
OUTPUT_FILE = os.path.join(PROJECT_ROOT, "october", "PROCESSING_FILE", "18_amc_concat_file_AUTOMATED.xlsx")
NATURE_FILE = os.path.join(SCRIPT_DIR, "Nature Mapping 1.xlsx")


def test_unit_rules():
    """Unit assertions on cleaner and sequential classifier rules."""
    # Coupon checks
    assert extract_coupon("7.80% HDFC Bank Ltd 2033") == 7.8
    assert extract_coupon("6.94 GOI 11 MAY 2036") == 6.94
    assert extract_coupon("3M T-BILL LINKED 8.45% Muthoot Finance Ltd - 04.09.2029") == 8.45
    assert extract_coupon("0 BAJAJ FINANCE LTD 21 OCT 2031") == 0.0
    assert extract_coupon("360 ONE WAM Ltd") is None
    assert extract_coupon("364 Days T-BILL (MD 28/01/2027)") is None

    # Maturity mutually exclusive + century correction checks
    assert extract_maturity("7.25% GOI 12-06-63") == ("2063-06-12", None)
    assert extract_maturity("364 DTB 14102027") == ("2027-10-14", None)
    assert extract_maturity("16 Feb 2031") == ("2031-02-16", None)
    assert extract_maturity("7.80% HDFC Bank Ltd 2033") == (None, 2033)
    assert extract_maturity("Reliance Industries Ltd.") == (None, None)

    # Nature lookup helper
    nm = {"bond": "Debt", "gilt": "Debt", "sdl": "Debt", "debentures": "Debt", "cd": "Others", "cp": "Others", "t bill": "Others", "mfequity": "EQ", "equity": "EQ"}
    lookup = lambda inst, default="": nm.get(inst.lower(), default)

    # 1. Coupon -> Bond / Debt
    assert classify_instrument_nature_and_rating("7.77% Bajaj Finance 17-04-2029", "Bajaj Finance Ltd.", "Equity", "EQ", "", 7.77, lookup) == ("Bond", "Debt", "")
    # 2. Coupon + GOI -> Gilt / Debt / Sovereign
    assert classify_instrument_nature_and_rating("7.18% GOI 2033", "GOI", "Equity", "EQ", "", 7.18, lookup) == ("Gilt", "Debt", "Sovereign")
    # 3. Coupon + SDL/SGS -> SDL / Debt / Sovereign
    assert classify_instrument_nature_and_rating("7.32% Telangana SGS 2048", "Telangana SDL", "Bond", "Debt", "", 7.32, lookup) == ("SDL", "Debt", "Sovereign")
    # 3b. Syrma SGS Equity preserved
    assert classify_instrument_nature_and_rating("Syrma SGS Technology Limited", "Syrma SGS Technology Ltd.", "Equity", "EQ", "", None, lookup) == ("Equity", "EQ", "")
    # 4. NCD -> Debentures / Debt (overrides Coupon Bond)
    assert classify_instrument_nature_and_rating("7.68% SIDBI NCD (MD 10/08/2027)", "Small Industries Development Bank Of India", "Equity", "EQ", "", 7.68, lookup) == ("Debentures", "Debt", "")
    # 5. CD vs CP (CD never matches inside NCD)
    assert classify_instrument_nature_and_rating("8.22% TATA Capital Limited subordinated CD (MD 13/09/2034)", "Tata Capital Ltd.", "Equity", "EQ", "", 8.22, lookup) == ("CD", "Others", "")
    assert classify_instrument_nature_and_rating("Reliance Industries Limited CP (MD 10/12/2026)", "Reliance Industries Ltd.", "Equity", "EQ", "", None, lookup) == ("CP", "Others", "")
    # 6. T-BILL vs T-BILL LINKED
    assert classify_instrument_nature_and_rating("364 Days T-BILL (MD 28/01/2027)", "Treasury Bill", "T Bill", "Others", "", None, lookup) == ("T Bill", "Others", "Sovereign")
    assert classify_instrument_nature_and_rating("3M T-BILL LINKED 8.45% Muthoot Finance Ltd - 04.09.2029", "Muthoot Finance Ltd.", "Equity", "EQ", "", 8.45, lookup) == ("Bond", "Debt", "")
    # 7. MFEquity subdivision ('Mutual Fund', 'Fund', or 'ETF')
    assert classify_instrument_nature_and_rating("ICICI Prudential Mutual Fund", "ICICI Prudential Mutual Fund", "Equity", "EQ", "", None, lookup) == ("MFEquity", "EQ", "")
    assert classify_instrument_nature_and_rating("Bajaj Finserv BSE Top 10 Banks ETF", "Bajaj Finserv Mutual Fund", "Equity", "EQ", "", None, lookup) == ("MFEquity", "EQ", "")
    assert classify_instrument_nature_and_rating("Nippon Nifty 50 ETF", "Nippon India ETF Nifty 50 BeES", "Equity", "EQ", "", None, lookup) == ("MFEquity", "EQ", "")
    # 8. Input column hint ('Corporate Bond' without coupon in PDF_COMPANY_NAME)
    assert classify_instrument_nature_and_rating("Bajaj Finance Ltd.", "Bajaj Finance Ltd.", "Equity", "EQ", "", None, lookup, input_instrument="Corporate Bond") == ("Bond", "Debt", "")
    assert classify_instrument_nature_and_rating("Bajaj Finance Ltd.", "Bajaj Finance Ltd.", "Equity", "EQ", "", None, lookup, input_instrument="Equity") == ("Equity", "EQ", "")
    assert classify_instrument_nature_and_rating("INVIT, TREPS, MMI and Others", "Money Market", "Money Market", "Others", "", None, lookup, input_instrument="Corporate Bond") == ("Money Market", "Others", "")
    print("[PASS] All unit assertions passed.")


def test_output_workbook():
    """End-to-end audit on generated 18_amc_concat_file_AUTOMATED.xlsx."""
    assert os.path.exists(OUTPUT_FILE), f"Output file missing: {OUTPUT_FILE}"

    wb_nm = openpyxl.load_workbook(NATURE_FILE, read_only=True, data_only=True)
    nm = {str(r[0]).strip().lower(): str(r[1]).strip() for r in list(wb_nm.active.iter_rows(values_only=True))[1:] if r[0]}

    wb = openpyxl.load_workbook(OUTPUT_FILE, data_only=True)
    ws1 = wb["Sheet1"]
    ws2 = wb["Sheet2"]

    # Map headers dynamically
    hdr1 = {str(ws1.cell(1, c).value or "").strip(): c for c in range(1, ws1.max_column + 1)}
    c_fund = hdr1["PDF_FUND_NAME"]
    c_pdf = hdr1["PDF_COMPANY_NAME"]
    c_db = hdr1["PDF_COMPANY_NAME_AS_PER_DATABASE"]
    c_inst = hdr1["INSTRUMENT_NAME_AS_PER_DATABASE"]
    c_nat = hdr1["NATURE_AS_PER_DATABASE"]
    c_corp = hdr1["CORPUS_PERCENT"]
    c_fsize = hdr1["FUNDSIZE_IN_Crs"]
    c_inv = hdr1["INVESTMENT_VALUE"]
    c_rat = hdr1["RATING"]
    c_cpn = hdr1["COUPON"]
    cols_mat_date = [c for c in range(1, ws1.max_column + 1) if str(ws1.cell(1, c).value or "").strip() == "MATURITY_DATE"]
    cols_mat_year = [c for c in range(1, ws1.max_column + 1) if str(ws1.cell(1, c).value or "").strip() == "MATURITY_YEAR"]

    # 1. Inspect Sheet2 QC & Highlights
    flagged_funds = set()
    pass_funds = set()
    for r in range(2, ws2.max_row + 1):
        fname = str(ws2.cell(r, 1).value or "").strip()
        sum_pct = float(ws2.cell(r, 3).value or 0.0)
        sum_inv = ws2.cell(r, 4).value
        qc = str(ws2.cell(r, 5).value or "")
        fill_color = ws2.cell(r, 1).fill.start_color.rgb if ws2.cell(r, 1).fill else None
        if 99.0 <= sum_pct <= 101.0:
            assert qc.startswith("PASS"), f"Fund {fname} within 99-101% but marked {qc}"
            pass_funds.add(fname)
        else:
            assert qc.startswith("FLAG"), f"Fund {fname} out of range ({sum_pct}) not flagged"
            assert sum_inv in (None, ""), f"Flagged fund {fname} should have blank SUM_OF_INVESTMENT_VALUE, got {sum_inv}"
            assert fill_color and fill_color.endswith("FCE4D6"), f"Flagged fund {fname} in Sheet2 not highlighted!"
            flagged_funds.add(fname)

    # 2. Inspect Sheet1 rows
    sov_count = 0
    flagged_row_count = 0
    pass_inv_checked = 0
    for r in range(2, ws1.max_row + 1):
        fname = str(ws1.cell(r, c_fund).value or "").strip()
        pdf_co = str(ws1.cell(r, c_pdf).value or "")
        db_co = str(ws1.cell(r, c_db).value or "")
        inst = str(ws1.cell(r, c_inst).value or "")
        nat = str(ws1.cell(r, c_nat).value or "")
        inv = ws1.cell(r, c_inv).value
        rating = str(ws1.cell(r, c_rat).value or "")
        cpn = ws1.cell(r, c_cpn).value

        # Corpus gate & highlight check
        if fname in flagged_funds:
            assert inv in (None, ""), f"Row {r} ({fname}) out of range must NOT have INVESTMENT_VALUE, got {inv}"
            fill_rgb = ws1.cell(r, c_inv).fill.start_color.rgb if ws1.cell(r, c_inv).fill else None
            assert fill_rgb and fill_rgb.endswith("FCE4D6"), f"Row {r} ({fname}) out of range not highlighted!"
            flagged_row_count += 1
        elif fname in pass_funds:
            corp = ws1.cell(r, c_corp).value
            fsize = ws1.cell(r, c_fsize).value
            if corp and fsize:
                expected_inv = round(float(corp) * float(fsize) / 100.0, 6)
                assert abs(float(inv) - expected_inv) < 1e-6, f"Row {r} INVESTMENT_VALUE mismatch: {inv} vs {expected_inv}"
                pass_inv_checked += 1

        # Nature mapping check
        if inst and inst.lower() in nm:
            assert nat == nm[inst.lower()], f"Row {r} Nature mismatch: {inst} -> {nat} != {nm[inst.lower()]}"

        # Sovereign rating check
        if inst in ("SDL", "Gilt", "T Bill"):
            assert rating == "Sovereign", f"Row {r} ({inst}) expected RATING='Sovereign', got {rating!r}"
            sov_count += 1

        # Mutually exclusive maturity check: full date -> date only (year blank); year only -> year only (date blank)
        has_md = any(ws1.cell(r, c).value not in (None, "") for c in cols_mat_date)
        has_my = any(ws1.cell(r, c).value not in (None, "") for c in cols_mat_year)
        assert not (has_md and has_my), f"Row {r} ({pdf_co}) has BOTH MATURITY_DATE and MATURITY_YEAR populated!"

        # Equity invariants
        if inst == "Equity":
            assert cpn in (None, ""), f"Row {r} Equity row still has coupon {cpn}: {pdf_co}"
            assert not re.search(r"\b(?:MUTUAL\s+)?FUNDS?\b|\bETFS?\b", pdf_co, re.I), f"Row {r} Equity row has Fund/ETF keyword: {pdf_co}"
            assert not re.search(r"\b(?:MUTUAL\s+)?FUNDS?\b|\bETFS?\b", db_co, re.I), f"Row {r} Equity row has Fund/ETF keyword in DB: {db_co}"

    print(f"[PASS] Sheet2 QC verified: {len(pass_funds)} PASS, {len(flagged_funds)} FLAGGED (all highlighted & uncalculated).")
    print(f"[PASS] Sheet1 verified: {pass_inv_checked} in-range INVESTMENT_VALUE formulas checked, {flagged_row_count} flagged rows blank & highlighted.")
    print(f"[PASS] Classification verified: {sov_count} Sovereign rows (SDL/Gilt/T Bill), 0 Nature mismatches, 0 Equity rule violations, 0 date+year overlaps.")


if __name__ == "__main__":
    test_unit_rules()
    test_output_workbook()
