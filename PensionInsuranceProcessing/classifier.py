import re


def classify_instrument_nature_and_rating(
    raw_name: str,
    db_name: str,
    base_instrument: str,
    base_nature: str,
    base_rating: str,
    coupon,
    nature_lookup_fn,
    input_instrument: str = "",
) -> tuple[str, str, str]:
    """
    Applies post-lookup rule-based Instrument, Nature, and Rating classification:
      1. Coupon present in PDF_COMPANY_NAME -> Instrument = 'Bond', Nature from Nature Mapping ('Debt').
      2. On coupon/Bond (non-corporate-equity) rows, check PDF_COMPANY_NAME_AS_PER_DATABASE:
         - contains 'GOI' -> Instrument = 'Gilt', Nature from Nature Mapping ('Debt').
         - contains 'SDL' or 'SGS' -> Instrument = 'SDL', Nature from Nature Mapping ('Debt').
      3. Contains 'NCD' -> Instrument = 'Debentures', Nature from Nature Mapping ('Debt').
      4. Contains whole-word 'CD' (excluding 'NCD') -> 'CD'; whole-word 'CP' -> 'CP',
         Nature from Nature Mapping ('Others').
      5. Contains Treasury Bill indicators (excluding 'T-BILL LINKED' corporate bonds) -> Instrument = 'T Bill',
         Nature from Nature Mapping ('Others').
      6. Equity subdivision: If Instrument is 'Equity' and company name contains 'Mutual Fund', 'Fund', or 'ETF'
         -> Instrument = 'MFEquity', Nature from Nature Mapping ('EQ').
      7. Final filter: Instrument in ('SDL', 'Gilt', 'T Bill') -> Rating = 'Sovereign' (Nature stays from Nature Mapping).
    """
    raw_upper = (raw_name or "").upper()
    db_upper = (db_name or "").upper()

    inst = (base_instrument or "").strip()
    nat = (base_nature or "").strip()
    rating = (base_rating or "").strip()

    has_coupon = coupon is not None and str(coupon).strip() != ""

    # 1. PDF company name contains coupon -> Bond / Debt
    if has_coupon:
        inst = "Bond"
        nat = nature_lookup_fn("Bond", "Debt")
    elif inst == "Equity" and input_instrument:
        # Handle factsheets where Debt section provides 'Corporate Bond'/'Bond'/'Debentures' even without coupon printed
        in_inst_low = input_instrument.strip().lower()
        if any(tok in in_inst_low for tok in ("corporate bond", "bond", "non-convertible", "non convertible")):
            inst = "Bond"
            nat = nature_lookup_fn("Bond", "Debt")
        elif "debenture" in in_inst_low or in_inst_low == "ncd":
            inst = "Debentures"
            nat = nature_lookup_fn("Debentures", "Debt")
        elif in_inst_low in ("cp", "commercial paper"):
            inst = "CP"
            nat = nature_lookup_fn("CP", "Others")
        elif in_inst_low in ("cd", "certificate of deposit"):
            inst = "CD"
            nat = nature_lookup_fn("CD", "Others")

    # 2. Database company name GOI -> Gilt, SDL/SGS -> SDL (exclude corporate equities without coupon, e.g. Syrma SGS)
    is_corporate_equity = inst in ("Equity", "MFEquity", "Undisclosed - EQ", "Preference Shares") and not has_coupon
    if not is_corporate_equity:
        if re.search(r"\bGOI\b", db_upper):
            inst = "Gilt"
            nat = nature_lookup_fn("Gilt", "Debt")
        elif re.search(r"\b(?:SDL|SGS)\b", db_upper):
            inst = "SDL"
            nat = nature_lookup_fn("SDL", "Debt")

    # 3. NCD -> Debentures (Nature from Nature Mapping)
    if "NCD" in raw_upper or "NCD" in db_upper:
        inst = "Debentures"
        nat = nature_lookup_fn("Debentures", "Debt")

    # 4. Whole-word CD (never inside NCD) -> CD; whole-word CP -> CP (Nature from Nature Mapping)
    if re.search(r"\bCD\b", raw_upper) or re.search(r"\bCD\b", db_upper):
        inst = "CD"
        nat = nature_lookup_fn("CD", "Others")
    elif re.search(r"\bCP\b", raw_upper) or re.search(r"\bCP\b", db_upper):
        inst = "CP"
        nat = nature_lookup_fn("CP", "Others")

    # 5. T-BILL / DTB / Treasury Bill -> T Bill (excluding 'T-BILL LINKED' corporate debt)
    is_tbill_linked = bool(re.search(r"T[-\s]?BILL\s+LINKED|TBILL\s+LINKED", raw_upper))
    if not is_tbill_linked and (
        re.search(r"\bT[-\s]?BILLS?\b|\bTBILLS?\b|\bTREASURY\s+BILL\b|\bDTB\b", raw_upper)
        or "TREASURY BILL" in db_upper
    ):
        inst = "T Bill"
        nat = nature_lookup_fn("T Bill", "Others")

    # 6. Equity subdivision: Equity rows containing 'Mutual Fund', 'Fund', or 'ETF' -> MFEquity / EQ
    mfeq_pat = r"\b(?:MUTUAL\s+)?FUNDS?\b|\bETFS?\b"
    if inst == "Equity" and (
        re.search(mfeq_pat, raw_upper)
        or re.search(mfeq_pat, db_upper)
    ):
        inst = "MFEquity"
        nat = nature_lookup_fn("MFEquity", "EQ")

    # 6b. Non-coupon REIT / InvIT units (never NCD/Bond/Money Market) -> REITs & InvITs / Others
    in_inst_low = (input_instrument or "").strip().lower()
    if (
        not has_coupon
        and "NCD" not in raw_upper
        and inst != "Money Market"
        and not any(tok in in_inst_low for tok in ("bond", "debenture", "ncd"))
        and re.search(r"\b(?:REITS?|INVITS?)\b", raw_upper)
    ):
        inst = "REITs & InvITs"
        nat = nature_lookup_fn("REITs & InvITs", "Others")

    # Ensure Nature is populated from Nature Mapping if Instrument is known
    if inst and not nat:
        nat = nature_lookup_fn(inst, nat)

    # 7. Final Rating assignment: SDL, Gilt, and T Bill -> Sovereign
    if inst in ("SDL", "Gilt", "T Bill"):
        rating = "Sovereign"

    return inst, nat, rating
