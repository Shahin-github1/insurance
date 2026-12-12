import os
import sys
import openpyxl
from openpyxl.styles import PatternFill, Font
from collections import defaultdict
from cleaner import clean_pdf_company_name, extract_coupon, extract_maturity
from matcher import CompanyMatcher, create_empty_mapper
from classifier import classify_instrument_nature_and_rating

if getattr(sys, "frozen", False):
    SCRIPT_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

def _find_file(filename, fallback_rel=None):
    if filename and os.path.exists(filename):
        return filename
    search_roots = [SCRIPT_DIR, os.getcwd(), os.path.dirname(SCRIPT_DIR)]
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        search_roots.append(sys._MEIPASS)
    for root in search_roots:
        if filename:
            cand = os.path.join(root, filename)
            if os.path.exists(cand):
                return cand
        if fallback_rel:
            cand_rel = os.path.join(root, fallback_rel)
            if os.path.exists(cand_rel):
                return cand_rel
    return filename

# =========================================================================
# CONFIGURATION - Default file paths (dynamically resolved)
# =========================================================================
DEFAULT_INPUT = _find_file(r"october\PROCESSING_FILE\18_amc_concat_file.xlsx", r"october\PROCESSING_FILE\18_amc_concat_file.xlsx")
DEFAULT_OUTPUT = os.path.join(os.path.dirname(DEFAULT_INPUT), "18_amc_concat_file_AUTOMATED.xlsx") if os.path.exists(DEFAULT_INPUT) else "18_amc_concat_file_AUTOMATED.xlsx"
_resolved_mapper = _find_file("company_mapping_master.xlsx", "company_mapping_master.xlsx")
MAPPER_FILE = _resolved_mapper if os.path.exists(_resolved_mapper) else os.path.join(SCRIPT_DIR, "company_mapping_master.xlsx")
INSTRUMENT_MASTER_FILE = _find_file("MAIN_Instrument_Master_october.xlsx", "MAIN_Instrument_Master_october.xlsx")
COMPANY_MASTER_FILE = _find_file("company_master_oct.xlsx", r"october\company_master_oct.xlsx")
NATURE_MAPPING_FILE = _find_file("Nature Mapping 1.xlsx", "Nature Mapping 1.xlsx")
# =========================================================================

TEMPLATE_COLUMNS = [
    ("INSURER_NAME", ["INSURER_NAME", "INSURER NAME"]),
    ("PDF_FUND_NAME", ["PDF_FUND_NAME", "FUND NAME PDF"]),
    ("FUND_NAME", ["FUND_NAME", "FUND NAME"]),
    ("PORTFOLIO_DATE", ["PORTFOLIO_DATE", "PORTFOLIO DATE"]),
    ("ISIN No.", ["ISIN No.", "ISIN NO", "ISIN"]),
    ("ASSET_NAME", ["ASSET_NAME", "ASSET NAME"]),
    ("INDUSTRY", ["INDUSTRY"]),
    ("PDF_COMPANY_NAME", ["PDF_COMPANY_NAME", "PDF COMPANY NAME", "RAW_COMPANY_NAME"]),
    ("Actual Name To FINDOUT", ["Actual Name To FINDOUT", "Absolute name", "ACTUAL_NAME", "Cleaned Name"]),
    ("PDF_COMPANY_NAME_AS_PER_DATABASE", ["PDF_COMPANY_NAME_AS_PER_DATABASE", "COMPANY_NAME_AS_PER_DATABASE", "DB_NAME"]),
    ("INSTRUMENT_NAME", ["INSTRUMENT_NAME"]),
    ("INSTRUMENT_NAME_AS_PER_DATABASE", ["INSTRUMENT_NAME_AS_PER_DATABASE", "INSTRUMENT_AS_PER_DATABASE"]),
    ("NATURE", ["NATURE"]),
    ("NATURE_AS_PER_DATABASE", ["NATURE_AS_PER_DATABASE", "NATURE_DATABASE"]),
    ("CORPUS_PERCENT", ["CORPUS_PERCENT", "CORPUS PERCENT", "CORPUS_%"]),
    ("FUNDSIZE_IN_Crs", ["FUNDSIZE_IN_Crs", "FUNDSIZE_IN_CRS", "FUND SIZE", "FUND_SIZE"]),
    ("INVESTMENT_VALUE", ["INVESTMENT_VALUE", "INVESTMENT VALUE"]),
    ("CLOSING_PRICE", ["CLOSING_PRICE", "CLOSING PRICE"]),
    ("NO_OF_SHARES", ["NO_OF_SHARES", "NO OF SHARES"]),
    ("AVERAGE_MATURITY", ["AVERAGE_MATURITY", "AVERAGE MATURITY"]),
    ("DURATION", ["DURATION"]),
    ("MODIFICATION_DURATION", ["MODIFICATION_DURATION", "MODIFIED_DURATION"]),
    ("RATING_AGENCY_NAME", ["RATING_AGENCY_NAME", "RATING AGENCY NAME"]),
    ("RATING", ["RATING"]),
    ("MARKET_CAP", ["MARKET_CAP", "MARKET CAP"]),
    ("COUPON_RATE", ["COUPON_RATE", "COUPON RATE"]),
    ("COUPON", ["COUPON"]),
    ("MATURITY_DATE", ["MATURITY_DATE", "MATURITY DATE"]),
    ("MATURITY_DATE", ["MATURITY_DATE", "MATURITY DATE"]),
    ("MATURITY_YEAR", ["MATURITY_YEAR", "MATURITY YEAR"]),
    ("MATURITY_YEAR", ["MATURITY_YEAR", "MATURITY YEAR"]),
]


def _align_sheet_to_template(wb, ws):
    """
    Ensures Sheet1 columns strictly match the 31-column 18-AMC template order,
    creating any missing calculated/lookup columns in their exact template positions
    (and placing APPROXIMATION_LEVEL at the end).
    """
    orig_headers = [str(cell.value or "").strip() for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    orig_lower = [h.lower() for h in orig_headers]

    raw_aliases = {"pdf_company_name", "pdf company name", "raw_company_name"}
    if not any(h in raw_aliases for h in orig_lower):
        raise ValueError("Column 'PDF_COMPANY_NAME' not found in input sheet!")

    used_src = set()
    plan = []  # list of (header_text, src_col_1based_or_None)

    for canonical, aliases in TEMPLATE_COLUMNS:
        alias_low = [a.lower() for a in aliases]
        matched_idx = None
        for idx, h_low in enumerate(orig_lower):
            col_1 = idx + 1
            if col_1 in used_src:
                continue
            if h_low in alias_low:
                matched_idx = col_1
                break
        if matched_idx is not None:
            used_src.add(matched_idx)
            plan.append((orig_headers[matched_idx - 1] or canonical, matched_idx))
        else:
            plan.append((canonical, None))

    approx_col = None
    approx_aliases = {"approximation_level", "match_level", "match_status"}
    for idx, h in enumerate(orig_headers):
        col_1 = idx + 1
        if col_1 in used_src:
            continue
        if h.lower() in approx_aliases and approx_col is None:
            approx_col = col_1
        elif h:
            plan.append((h, col_1))

    plan.append(("APPROXIMATION_LEVEL", approx_col))

    src_seq = [src for _, src in plan]
    already_aligned = (
        len(orig_headers) >= 31
        and all(plan[i][1] == i + 1 for i in range(31))
        and all(s is not None for s in src_seq[:-1])
    )
    if already_aligned:
        if approx_col is None:
            new_c = ws.max_column + 1
            ws.cell(1, new_c, "APPROXIMATION_LEVEL").font = Font(bold=True)
        return ws

    sheet_title = ws.title
    sheet_pos = wb.sheetnames.index(sheet_title)
    tmp_ws = wb.create_sheet(title="__aligned_tmp__", index=sheet_pos)

    for dst_c, (hdr_text, _) in enumerate(plan, start=1):
        c = tmp_ws.cell(1, dst_c, hdr_text)
        c.font = Font(bold=True)

    for r_idx, row_cells in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=False), start=2):
        for dst_c, (_, src_c) in enumerate(plan, start=1):
            if src_c is not None and src_c <= len(row_cells):
                src_cell = row_cells[src_c - 1]
                dst_cell = tmp_ws.cell(r_idx, dst_c, src_cell.value)
                if src_cell.number_format:
                    dst_cell.number_format = src_cell.number_format

    wb.remove(ws)
    tmp_ws.title = sheet_title
    return tmp_ws


def run_pipeline(input_path: str = DEFAULT_INPUT,
                 output_path: str = DEFAULT_OUTPUT,
                 mapper_path: str = MAPPER_FILE,
                 im_path: str = INSTRUMENT_MASTER_FILE,
                 cm_path: str = COMPANY_MASTER_FILE,
                 nm_path: str = NATURE_MAPPING_FILE,
                 sheet_name: str = None,
                 fuzzy_threshold: float = 0.88,
                 apply_corpus_gate: bool = True,
                 apply_rules: bool = True,
                 log_pending: bool = True):
    
    print("=" * 70)
    print(" INSURANCE COMPANY MATCHING & PORTFOLIO ENRICHMENT PIPELINE")
    print("=" * 70)
    print(f" Input File        : {input_path}")
    print(f" Output File       : {output_path}")
    print(f" Mapper Master     : {mapper_path}")
    print(f" Instrument Master : {im_path}")
    print(f" Company Master    : {cm_path}")
    print(f" Nature Mapping    : {nm_path}")
    print(f" Match Strictness  : {fuzzy_threshold:.0%} | Corpus Gate: {apply_corpus_gate} | Post-Rules: {apply_rules}")
    print("=" * 70)

    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Input file not found: {input_path}")

    # Initialize Matcher
    print("\n[1/4] Loading master databases and mapping registry...")
    matcher = CompanyMatcher(
        instrument_master_path=im_path,
        company_master_path=cm_path,
        mapper_file_path=mapper_path,
        nature_mapping_path=nm_path,
        fuzzy_threshold=fuzzy_threshold
    )

    # Load Workbook
    print(f"[2/4] Reading input workbook: {input_path}")
    wb = openpyxl.load_workbook(input_path)
    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active

    ws = _align_sheet_to_template(wb, ws)
    headers = [str(cell.value or "").strip() for cell in next(ws.iter_rows(min_row=1, max_row=1))]

    def find_all_cols(target_names):
        """Finds all 1-based column indices matching target names."""
        indices = []
        for idx, h in enumerate(headers):
            for name in target_names:
                if h.strip().lower() == name.strip().lower():
                    indices.append(idx + 1)
                    break
        return indices

    def find_col(target_names):
        cols = find_all_cols(target_names)
        return cols[0] if cols else None

    def find_nonempty_col(target_names):
        cols = find_all_cols(target_names)
        for c in cols:
            for r in range(2, min(ws.max_row + 1, 25)):
                if ws.cell(r, c).value not in (None, ""):
                    return c
        return cols[0] if cols else None

    # Locate key columns
    col_fund_name = find_nonempty_col(["PDF_FUND_NAME", "FUND_NAME", "FUND NAME"])
    col_raw_name = find_col(["PDF_COMPANY_NAME", "PDF COMPANY NAME", "RAW_COMPANY_NAME"])
    col_abs_name = find_col(["Actual Name To FINDOUT", "Absolute name", "Absolute name ", "ACTUAL_NAME", "Cleaned Name"])
    col_db_name = find_col(["PDF_COMPANY_NAME_AS_PER_DATABASE", "COMPANY_NAME_AS_PER_DATABASE", "DB_NAME"])
    col_inst_in = find_col(["INSTRUMENT_NAME", "INSTRUMENT"])
    col_inst_db = find_col(["INSTRUMENT_NAME_AS_PER_DATABASE", "INSTRUMENT_AS_PER_DATABASE"])
    col_nat_db = find_col(["NATURE_AS_PER_DATABASE", "NATURE_DATABASE"])
    
    col_corpus_pct = find_col(["CORPUS_PERCENT", "CORPUS PERCENT", "CORPUS_%"])
    col_fund_size = find_col(["FUNDSIZE_IN_Crs", "FUNDSIZE_IN_CRS", "FUND SIZE", "FUND_SIZE"])
    col_inv_val = find_col(["INVESTMENT_VALUE", "INVESTMENT VALUE"])
    
    cols_coupon = find_all_cols(["COUPON", "COUPON_RATE"])
    cols_mat_date = find_all_cols(["MATURITY_DATE", "MATURITY DATE"])
    cols_mat_year = find_all_cols(["MATURITY_YEAR", "MATURITY YEAR"])
    col_rating = find_col(["RATING"])
    col_approx = find_col(["APPROXIMATION_LEVEL", "MATCH_LEVEL", "MATCH_STATUS"])

    max_c = ws.max_column

    total_rows = ws.max_row - 1
    print(f"\n[3/5] Pre-calculating Fund Corpus sums across {total_rows} rows (99.0% - 101.0% gate)...")

    match_stats = defaultdict(int)
    inst_stats = defaultdict(int)
    sovereign_rated_count = 0
    fund_corpus_map = defaultdict(float)
    fund_inv_map = defaultdict(float)
    fund_rows_map = defaultdict(int)

    # Pass 1: Aggregate CORPUS_PERCENT per fund before computing INVESTMENT_VALUE
    for row_idx in range(2, ws.max_row + 1):
        fund_str = str(ws.cell(row_idx, col_fund_name).value or "").strip() if col_fund_name else "Unknown Fund"
        corpus_val = 0.0
        if col_corpus_pct:
            try:
                c_cell = ws.cell(row_idx, col_corpus_pct).value
                corpus_val = float(c_cell) if c_cell is not None else 0.0
            except (ValueError, TypeError):
                corpus_val = 0.0
        fund_corpus_map[fund_str] += corpus_val
        fund_rows_map[fund_str] += 1

    valid_funds = {f for f, total in fund_corpus_map.items() if 99.0 <= total <= 101.0} if apply_corpus_gate else set(fund_corpus_map.keys())
    flagged_funds = set(fund_corpus_map.keys()) - valid_funds
    flag_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    flag_font = Font(color="9C0006", bold=True)

    print(f"      -> In-range funds (99%-101%): {len(valid_funds)} | Out-of-range flagged: {len(flagged_funds)}")
    print(f"[4/5] Processing, enriching, and highlighting rows...")

    inv_calculated_rows = 0
    inv_skipped_rows = 0

    # Pass 2: Clean, extract, match, classify, conditionally compute INVESTMENT_VALUE, and highlight
    for row_idx in range(2, ws.max_row + 1):
        raw_val = ws.cell(row_idx, col_raw_name).value
        raw_str = str(raw_val or "").strip()
        fund_str = str(ws.cell(row_idx, col_fund_name).value or "").strip() if col_fund_name else "Unknown Fund"

        # 1. Clean Company Name
        clean_name = clean_pdf_company_name(raw_str)
        ws.cell(row_idx, col_abs_name, clean_name)

        # 2. Extract Coupon
        c_rate = extract_coupon(raw_str)
        if cols_coupon:
            for c_col in cols_coupon:
                ws.cell(row_idx, c_col, c_rate if c_rate is not None else "")

        # 3. Extract Maturity Date & Year (1900s converted to 2000s)
        mat_date, mat_year = extract_maturity(raw_str)
        if cols_mat_date:
            for d_col in cols_mat_date:
                ws.cell(row_idx, d_col, mat_date if mat_date is not None else "")
        if cols_mat_year:
            for y_col in cols_mat_year:
                ws.cell(row_idx, y_col, mat_year if mat_year is not None else "")

        # 4. Conditional Investment Value: only compute if fund's corpus sum is within 99.0% - 101.0%
        corpus_val = 0.0
        if col_corpus_pct:
            try:
                c_cell = ws.cell(row_idx, col_corpus_pct).value
                corpus_val = float(c_cell) if c_cell is not None else 0.0
            except (ValueError, TypeError):
                corpus_val = 0.0

        fund_size_val = 0.0
        if col_fund_size:
            try:
                f_cell = ws.cell(row_idx, col_fund_size).value
                fund_size_val = float(f_cell) if f_cell is not None else 0.0
            except (ValueError, TypeError):
                fund_size_val = 0.0

        if fund_str in valid_funds:
            inv_val = (corpus_val * fund_size_val) / 100.0 if (corpus_val and fund_size_val) else 0.0
            if col_inv_val:
                ws.cell(row_idx, col_inv_val, round(inv_val, 6) if inv_val else "")
            fund_inv_map[fund_str] += inv_val
            inv_calculated_rows += 1
        else:
            # Outside acceptable range: do NOT calculate INVESTMENT_VALUE and highlight the row
            if col_inv_val:
                ws.cell(row_idx, col_inv_val, "")
            for c_hl in range(1, max_c + 1):
                ws.cell(row_idx, c_hl).fill = flag_fill
            inv_skipped_rows += 1

        # 5. Hierarchical Company & Instrument Lookup
        res = matcher.match(raw_name=raw_str, clean_name=clean_name)
        status = res["status"]
        approx_level = res["approximation_level"]
        existing_rating = str(ws.cell(row_idx, col_rating).value or "").strip() if col_rating else ""
        input_inst_val = str(ws.cell(row_idx, col_inst_in).value or "").strip() if col_inst_in else ""

        # Rule: Approved and Review populate final output. Pending/Rejected are held back.
        if status in ["Approved", "Review"]:
            if apply_rules:
                final_inst, final_nat, final_rating = classify_instrument_nature_and_rating(
                    raw_name=raw_str,
                    db_name=res["db_name"],
                    base_instrument=res["instrument"],
                    base_nature=res["nature"],
                    base_rating=existing_rating,
                    coupon=c_rate,
                    nature_lookup_fn=matcher.get_nature_for_instrument,
                    input_instrument=input_inst_val,
                )
            else:
                final_inst = res["instrument"]
                final_nat = res["nature"]
                final_rating = existing_rating
            ws.cell(row_idx, col_db_name, res["db_name"])
            ws.cell(row_idx, col_inst_db, final_inst)
            ws.cell(row_idx, col_nat_db, final_nat)
            if col_rating and final_rating:
                ws.cell(row_idx, col_rating, final_rating)
            if final_rating == "Sovereign":
                sovereign_rated_count += 1
            inst_stats[final_inst] += 1
            if res.get("is_dual_issuer") and final_inst == "Equity" and not input_inst_val:
                approx_level = f"{approx_level} [Verify Dual-Issuer]"
            ws.cell(row_idx, col_approx, approx_level)
            match_stats[status] += 1
        else:
            ws.cell(row_idx, col_db_name, "")
            ws.cell(row_idx, col_inst_db, "")
            ws.cell(row_idx, col_nat_db, "")
            ws.cell(row_idx, col_approx, f"[{status}] {approx_level}")
            match_stats[status] += 1

    # [5/5] Generate / Update Sheet2: Fund Corpus Summary & QC Check
    print("\n[5/5] Generating Fund Corpus Summary & QC Check in Sheet2...")
    sheet2_name = "Sheet2"
    if sheet2_name in wb.sheetnames:
        ws_summary = wb[sheet2_name]
        ws_summary.delete_rows(1, ws_summary.max_row + 1)
    else:
        ws_summary = wb.create_sheet(title=sheet2_name)

    summary_headers = [
        "PDF_FUND_NAME",
        "HOLDINGS_COUNT",
        "SUM_OF_CORPUS_PERCENT",
        "SUM_OF_INVESTMENT_VALUE",
        "QC_STATUS (99% - 101%)"
    ]
    ws_summary.append(summary_headers)
    for c_hdr in range(1, len(summary_headers) + 1):
        ws_summary.cell(1, c_hdr).font = Font(bold=True)

    pass_funds = 0
    flag_funds = 0
    flagged_list = []

    for fund, total_pct in sorted(fund_corpus_map.items()):
        row_cnt = fund_rows_map[fund]

        # User Rule: Only calculate INVESTMENT_VALUE when 99.0% <= SUM(CORPUS_PERCENT) <= 101.0%
        if fund in valid_funds:
            total_inv = round(fund_inv_map[fund], 4)
            qc_status = "PASS (Within 99% - 101%)"
            pass_funds += 1
        else:
            total_inv = ""
            qc_status = f"FLAG / OUT OF RANGE ({total_pct:.2f}%)"
            flag_funds += 1
            flagged_list.append((fund, total_pct, row_cnt))

        ws_summary.append([
            fund,
            row_cnt,
            round(total_pct, 4),
            total_inv,
            qc_status
        ])

        if fund in flagged_funds:
            r_sum = ws_summary.max_row
            for c_hl in range(1, len(summary_headers) + 1):
                cell = ws_summary.cell(r_sum, c_hl)
                cell.fill = flag_fill
                if c_hl == len(summary_headers):
                    cell.font = flag_font

    # Save output workbook
    wb.save(output_path)
    print(f"\nSuccessfully saved enriched workbook to:\n -> {output_path}")

    # Create starter mapper on first run (even with 0 pending) and append any pending records
    if log_pending:
        if matcher.mapper_file_path and not os.path.exists(matcher.mapper_file_path):
            create_empty_mapper(matcher.mapper_file_path)
            print(f"Created new Company Mapper at: {matcher.mapper_file_path}")
        matcher.save_pending_to_mapper()

    # Print Final Summary Report
    print("\n" + "=" * 70)
    print(" EXECUTION & QUALITY CONTROL SUMMARY")
    print("=" * 70)
    print(f"Total Rows Processed : {total_rows}")
    print(f"  Approved Mappings  : {match_stats['Approved']} ({match_stats['Approved']/total_rows*100:.2f}%)")
    print(f"  Review Mappings    : {match_stats['Review']} ({match_stats['Review']/total_rows*100:.2f}%)")
    print(f"  Pending Review     : {match_stats['Pending']}")
    print("-" * 70)
    print(f"Instrument Distribution (Approved/Review):")
    for inst_k, cnt_v in sorted(inst_stats.items(), key=lambda x: -x[1]):
        print(f"  {inst_k or '<Blank>':20s}: {cnt_v}")
    print(f"Sovereign Rated Rows : {sovereign_rated_count} (SDL, Gilt, T Bill)")
    print("-" * 70)
    print(f"Total Funds Checked  : {len(fund_corpus_map)}")
    print(f"  Corpus QC PASS     : {pass_funds} funds ({inv_calculated_rows} rows -> INVESTMENT_VALUE computed)")
    print(f"  Corpus QC FLAGGED  : {flag_funds} funds ({inv_skipped_rows} rows -> blank & highlighted)")
    print("=" * 70)

    if flagged_list:
        print("\nFlagged Funds for Manual Inspection (Outside 99% - 101% range):")
        for fund_name, tot_pct, r_cnt in flagged_list[:15]:
            print(f"  * {fund_name}: {tot_pct:.2f}% (Holdings: {r_cnt})")
        if len(flagged_list) > 15:
            print(f"  ... and {len(flagged_list) - 15} more (see Sheet2 in output file)")
    print("\nDone!\n")

    return {
        "total_rows": total_rows,
        "approved": match_stats["Approved"],
        "review": match_stats["Review"],
        "pending": match_stats["Pending"],
        "rejected": match_stats.get("Rejected", 0),
        "total_funds": len(fund_corpus_map),
        "pass_funds": pass_funds,
        "flagged_funds": flag_funds,
        "inv_calculated_rows": inv_calculated_rows,
        "inv_skipped_rows": inv_skipped_rows,
        "sovereign_rows": sovereign_rated_count,
        "inst_stats": dict(inst_stats),
        "output_path": output_path,
        "mapper_path": mapper_path,
    }

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Pension & Insurance Company Matching & Portfolio Enrichment Pipeline")
    parser.add_argument("--input", "-i", default=DEFAULT_INPUT, help="Path to input Excel portfolio file")
    parser.add_argument("--output", "-o", default=DEFAULT_OUTPUT, help="Path to output enriched Excel file")
    parser.add_argument("--mapper", "-m", default=MAPPER_FILE, help="Path to company mapping master")
    parser.add_argument("--instrument-master", default=INSTRUMENT_MASTER_FILE, help="Path to Instrument Master")
    parser.add_argument("--company-master", default=COMPANY_MASTER_FILE, help="Path to Company Master")
    parser.add_argument("--nature-mapping", default=NATURE_MAPPING_FILE, help="Path to Nature Mapping Master")
    
    # Support positional arguments if passed without flags:
    if len(sys.argv) > 1 and not sys.argv[1].startswith("-"):
        in_file = sys.argv[1]
        out_file = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_OUTPUT
        run_pipeline(input_path=in_file, output_path=out_file)
    else:
        args = parser.parse_args()
        run_pipeline(
            input_path=args.input,
            output_path=args.output,
            mapper_path=args.mapper,
            im_path=args.instrument_master,
            cm_path=args.company_master,
            nm_path=args.nature_mapping
        )
