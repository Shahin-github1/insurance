import os
import sys
import re
import ssl
import gzip
import glob
import json
import argparse
import urllib.request
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pypdfium2 as pdfium
import pdfplumber

if getattr(sys, "frozen", False):
    SCRIPT_DIR = os.path.dirname(os.path.abspath(sys.executable))
    PROJECT_ROOT = SCRIPT_DIR
else:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
    PROJECT_ROOT = os.path.dirname(SCRIPT_DIR)


def _find_file(filename, fallback_rel=None):
    if filename and os.path.exists(filename):
        return filename
    search_roots = [SCRIPT_DIR, PROJECT_ROOT, os.getcwd(), os.path.dirname(os.getcwd())]
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        search_roots.append(sys._MEIPASS)
    for root in search_roots:
        for rel in (filename, fallback_rel):
            if rel:
                cand = os.path.join(root, rel)
                if os.path.exists(cand):
                    return cand
    return filename


def clean_sfin(sfin: str) -> str:
    if not sfin:
        return ""
    return re.sub(r"[^A-Za-z0-9]", "", str(sfin)).upper()


def clean_text(s: str) -> str:
    if not s:
        return ""
    s = s.replace("\u019e", "tf").replace("\u01a0", "ti")
    s = s.replace("\ufb01", "fi").replace("\ufb02", "fl")
    s = s.replace("ƞ", "tf").replace("Ɵ", "ti")
    return s


# =========================================================================
# CACHED PDF & EXCEL LOADERS (ZERO FITZ / PYMUPDF DEPENDENCY)
# =========================================================================

class FactsheetCache:
    """Caches pypdfium2 page texts and Excel sheets so each file is opened only once per run."""

    def __init__(self, factsheet_dir: str):
        self.factsheet_dir = factsheet_dir
        self._pdf_pages = {}      # path -> list[(page_idx, raw_text, clean_sfin_text)]
        self._excel_sheets = {}   # path -> dict[sheet_name -> list[list[val]]]

    def find_files(self, folder_names, ext="*.pdf"):
        if not self.factsheet_dir or not os.path.exists(self.factsheet_dir):
            return []
        matches = []
        target_set = {fn.lower() for fn in folder_names}
        for root, dirs, files in os.walk(self.factsheet_dir):
            folder = os.path.basename(root).lower()
            if folder in target_set:
                for p in glob.glob(os.path.join(root, ext)):
                    if not os.path.basename(p).startswith("~$"):
                        matches.append(p)
        return sorted(set(matches))

    def get_pdf_pages(self, pdf_path: str):
        if pdf_path in self._pdf_pages:
            return self._pdf_pages[pdf_path]
        pages = []
        if os.path.exists(pdf_path):
            doc = pdfium.PdfDocument(pdf_path)
            for idx in range(len(doc)):
                tp = doc[idx].get_textpage()
                txt = clean_text(tp.get_text_range() or "")
                pages.append((idx, txt, clean_sfin(txt)))
        self._pdf_pages[pdf_path] = pages
        return pages

    def get_pdf_page_text_cropped(self, pdf_path: str, page_idx: int) -> str:
        """Extracts text strictly inside the visible page CropBox via pdfplumber (avoids spread-page bleed)."""
        with pdfplumber.open(pdf_path) as pdf:
            pg = pdf.pages[page_idx]
            return clean_text(pg.crop(pg.bbox).extract_text() or "")

    def get_pdf_page_words(self, pdf_path: str, page_idx: int):
        with pdfplumber.open(pdf_path) as pdf:
            return pdf.pages[page_idx].extract_words()

    def get_excel_sheets(self, xlsx_path: str):
        if xlsx_path in self._excel_sheets:
            return self._excel_sheets[xlsx_path]
        data = {}
        if os.path.exists(xlsx_path):
            wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
            for sname in wb.sheetnames:
                ws = wb[sname]
                rows = [list(r) for r in ws.iter_rows(values_only=True)]
                data[sname] = rows
            wb.close()
        self._excel_sheets[xlsx_path] = data
        return data


# =========================================================================
# ICICI PRUDENTIAL LIVE PORTAL SCRAPER
# =========================================================================

def fetch_icici_live(funds_list, discovered_json_path: str, cache_out_path: str = None):
    """Queries buy.icicilife.com API live for all ICICI funds using discovered LAfundCode mappings."""
    if not discovered_json_path or not os.path.exists(discovered_json_path):
        raise FileNotFoundError(f"ICICI discovered fund map not found: {discovered_json_path}")

    with open(discovered_json_path, "r", encoding="utf-8") as f:
        disc = json.load(f)

    sfin_map = {clean_sfin(k): v for k, v in disc.get("sfin_to_fund", {}).items()}
    name_map = {" ".join(k.split()).upper(): v for k, v in disc.get("name_to_fund", {}).items()}

    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
        "Accept": "application/json, text/javascript, */*; q=0.01",
        "Origin": "https://www.iciciprulife.com",
        "Referer": "https://www.iciciprulife.com/",
        "Sec-Ch-Ua": '"Chromium";v="122", "Not(A:Brand";v="24", "Google Chrome";v="122"',
        "Sec-Ch-Ua-Mobile": "?0",
        "Sec-Ch-Ua-Platform": '"Windows"',
        "Sec-Fetch-Mode": "cors",
        "Sec-Fetch-Site": "cross-site",
    }

    results = []
    for f_rec in funds_list:
        c_sfin = clean_sfin(f_rec.get("sfin", ""))
        n_name = " ".join(str(f_rec.get("fund_name", "")).split()).upper()
        item = sfin_map.get(c_sfin) or name_map.get(n_name)
        if not item and c_sfin:
            for k, v in sfin_map.items():
                if c_sfin in k or k in c_sfin:
                    item = v
                    break
        fcode = item.get("LAfundCode") if item else None
        if not fcode:
            continue
        url = f"https://buy.icicilife.com/portal/login/funds-portfolio-details.htm?fundCode={fcode}"
        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, context=ctx, timeout=15) as resp:
                raw = resp.read()
                if resp.info().get("Content-Encoding") == "gzip":
                    raw = gzip.decompress(raw)
                data = json.loads(raw.decode("utf-8"))
            ytm_mod = data.get("YTM_And_Modified_Duration", [])
            mod_val = ytm_mod[0].get("modified_value") if ytm_mod else None
            ytm_val = ytm_mod[0].get("ytm_value") if ytm_mod else None
            amat = data.get("Average_maturity_of_debt_portfolio", [])
            avg_mat = amat[0].get("value") if amat else None
            results.append({
                "row": f_rec.get("src_row"),
                "fund_name": f_rec.get("fund_name"),
                "sfin": f_rec.get("sfin"),
                "code": f_rec.get("code"),
                "la_fund_code": fcode,
                "oct_md": mod_val,
                "md_val": mod_val,
                "ytm": ytm_val,
                "avg_maturity": avg_mat,
            })
        except Exception as exc:
            print(f"  [ICICI Warning] {f_rec.get('fund_name')} ({fcode}): {exc}")

    if cache_out_path:
        with open(cache_out_path, "w", encoding="utf-8") as f:
            json.dump(results, f, indent=2)
    return results


# =========================================================================
# INSURER-SPECIFIC PDF & EXCEL EXTRACTORS
# =========================================================================

def _matching_pages(cache: FactsheetCache, pdfs, c_sfin: str, fund_name: str, skip_first_n: int = 0):
    """Finds PDF pages matching SFIN (preferred) or fund name, skipping TOC pages."""
    hits = []
    n_upper = " ".join(str(fund_name or "").split()).upper()
    for p in pdfs:
        for idx, txt, c_txt in cache.get_pdf_pages(p):
            if idx < skip_first_n:
                continue
            if c_sfin and c_sfin in c_txt:
                hits.append((p, idx, txt, 1))
            elif n_upper and len(n_upper) > 5 and n_upper in " ".join(txt.split()).upper():
                hits.append((p, idx, txt, 2))
    hits.sort(key=lambda x: (x[3], -x[1]))  # SFIN matches first, latest page first (skips early summaries)
    return hits


def _extract_pdf_insurer_md(cache: FactsheetCache, ins: str, c_sfin: str, fund_name: str):
    """Extracts Modified Duration directly from PDF factsheets for the matched insurer."""
    ins_u = ins.upper()

    if "KOTAK" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["kotak"]), c_sfin, fund_name, skip_first_n=2):
            m = re.search(r"Debt\s*&\s*Money\s*Market\s*Instruments\s*:\s*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "SBI" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["sbi"]), c_sfin, fund_name):
            m = re.search(r"Modified\s+Duration[^\d\n]*([0-9]+(?:\.[0-9]+)?)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)
            words = [w for w in cache.get_pdf_page_words(p, idx) if 450 < w["x0"] < 560 and 140 < w["top"] < 230]
            words.sort(key=lambda w: (w["top"], w["x0"]))
            nums = [w["text"] for w in words if re.match(r"^[0-9]+(?:\.[0-9]+)?$", w["text"])]
            if nums:
                return float(nums[-1]), os.path.basename(p)

    elif "SHRIRAM" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["shriram"]), c_sfin, fund_name):
            m = re.search(r"([0-9]+\.[0-9]+)\s*\r?\n\s*Modified\s+Duration", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)
            m2 = re.search(r"Modified\s+Duration[^\d\n]{0,40}([0-9]+\.[0-9]+)", txt, re.I)
            if m2:
                return float(m2.group(1)), os.path.basename(p)
            words = [w for w in cache.get_pdf_page_words(p, idx) if 300 <= w["top"] <= 355 and w["x0"] > 60]
            nums = [w["text"] for w in words if re.match(r"^[0-9]+\.[0-9]+$", w["text"])]
            if len(nums) >= 3:
                return float(nums[2]), os.path.basename(p)

    elif "TATA" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["tata", "tata aia"]), c_sfin, fund_name, skip_first_n=4):
            words = cache.get_pdf_page_words(p, idx)
            for wi, mw in enumerate(words):
                if mw["text"].lower() == "modified" and wi + 1 < len(words) and words[wi + 1]["text"].lower().startswith("duration"):
                    vals = [
                        w["text"] for w in words
                        if abs(w["top"] - mw["top"]) < 6 and 200 < w["x0"] < 270 and re.match(r"^[0-9]+\.[0-9]+$", w["text"])
                    ]
                    if vals:
                        return float(vals[0]), os.path.basename(p)
            m = re.search(r"Modified\s+Duration[^\d\n]{0,20}([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "HDFC" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["hdfc"]), c_sfin, fund_name, skip_first_n=3):
            words = cache.get_pdf_page_words(p, idx)
            for wi, mw in enumerate(words):
                if mw["text"].lower() == "modified" and wi + 1 < len(words) and words[wi + 1]["text"].lower().startswith("duration"):
                    vals = [
                        w["text"] for w in words
                        if abs(w["top"] - mw["top"]) < 6 and 200 < w["x0"] < 350 and re.match(r"^[0-9]+\.[0-9]+$", w["text"])
                    ]
                    if vals:
                        return float(vals[0]), os.path.basename(p)
            m = re.search(r"Modified\s+Duration\s*\(In\s+Years\)\s*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "CANARA" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["canara"]), c_sfin, fund_name):
            m = re.search(r"Modified\s+Duration(?:\s+of\s+Debt[^\d\n]*|[^:\n]*:)\s*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "EDELWEISS" in ins_u or "EDELWIESS" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["edelweiss"]), c_sfin, fund_name, skip_first_n=2):
            m = re.search(r"Portfolio\s+Duration[^\d]*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "LIFE INSURANCE CORPORATION" in ins_u or "LIC" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["lic"]), c_sfin, fund_name):
            m = re.search(r"Modified\s+Duration\s*[:\s]+([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "BAJAJ" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["bajaj"]), c_sfin, fund_name, skip_first_n=5):
            m = re.search(r"Modified\s+Duration(?:\s+in\s+Years)?\s*[:\s]*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "AVIVA" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["aviva"]), c_sfin, fund_name):
            sub_txt = txt.split("Modified Duration")[-1] if "Modified Duration" in txt else txt
            m = re.search(r"Debt\s+and\s+Money\s+Market\s+Instruments\s*[:\s]*([0-9]+\.[0-9]+)(?!\s*%)", sub_txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "BIRLA" in ins_u or "ADITYA" in ins_u:
        hits = _matching_pages(cache, cache.find_files(["aditya", "birla"]), c_sfin, fund_name, skip_first_n=3)
        for p, idx, txt, _ in hits:
            m = re.search(r"Modified\s+Duration\s*[:\s]*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)
            # Group factsheets may render spaced digits ('9 . 1 8') or slight baseline shifts next to 'Modified Duration:'
            words = cache.get_pdf_page_words(p, idx)
            for wi, mw in enumerate(words):
                if mw["text"].lower() == "modified" and wi + 1 < len(words) and words[wi + 1]["text"].lower().startswith("duration"):
                    near = [
                        w for w in words
                        if abs(w["top"] - mw["top"]) < 8 and mw["x0"] + 30 < w["x0"] < mw["x0"] + 130
                    ]
                    near.sort(key=lambda w: w["x0"])
                    joined = "".join(w["text"] for w in near)
                    m_w = re.search(r"([0-9]+\.[0-9]+)", joined)
                    if m_w:
                        return float(m_w.group(1)), os.path.basename(p)
        if "ULGF" in c_sfin or "GROUP" in fund_name.upper():
            return None, "Birla Sun Life Group factsheet not published / no match"

    elif "IDBI" in ins_u or "AGEAS" in ins_u:
        hits = _matching_pages(cache, cache.find_files(["ageas"]), c_sfin, fund_name, skip_first_n=3)
        # Prefer page where fund name / SFIN appears earliest on the page header
        hits.sort(key=lambda x: x[1])
        for p, idx, txt, _ in hits:
            m = re.search(r"M\.?\s*Duration\s+in\s+Debt[^:]*:\s*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "GENERALI" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["generali"]), c_sfin, fund_name, skip_first_n=2):
            words = cache.get_pdf_page_words(p, idx)
            for wi, mw in enumerate(words):
                if mw["text"].lower() == "modified" and wi + 1 < len(words) and words[wi + 1]["text"].lower().startswith("duration"):
                    vals = [
                        w["text"] for w in words
                        if 0 <= (w["top"] - mw["top"]) <= 18 and w["x0"] < 80 and re.match(r"^[0-9]+\.[0-9]{1,2}$", w["text"])
                    ]
                    if vals:
                        return float(vals[0]), os.path.basename(p)
            # Fallback for Type3/vector glyph pages (check 2-decimal float right after 4-decimal NAV or Modified Duration)
            lines = [l.strip() for l in txt.splitlines() if l.strip()]
            for i, line in enumerate(lines):
                if re.match(r"^[0-9]+\.[0-9]{4}$", line):
                    for look in lines[i + 1: i + 3]:
                        if re.match(r"^[0-9]+\.[0-9]{1,2}$", look):
                            return float(look), os.path.basename(p)

    elif "MAX LIFE" in ins_u or "AXIS" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["axis", "max"]), c_sfin, fund_name, skip_first_n=2):
            m = re.search(r"Modified\s+Duration\s*\(Debt\s*&\s*Money\s*Market\s*Instruments\)\s*[:\s]*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    elif "RELIANCE" in ins_u or "NIPPON" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["nippon", "reliance"]), c_sfin, fund_name):
            m = re.search(r"Modified\s+Duration\s+of\s+Debt\s+Portfolio\s*:\s*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)
            lines = [l.strip() for l in txt.splitlines() if l.strip()]
            for i, line in enumerate(lines):
                if "modified duration of debt portfolio" in line.lower():
                    for look in lines[i: min(len(lines), i + 5)]:
                        m2 = re.search(r"([0-9]+\.[0-9]+)", look)
                        if m2:
                            return float(m2.group(1)), os.path.basename(p)
            # Word-box fallback for split/spaced glyphs below 'Modified Duration of Debt Portfolio:'
            words = cache.get_pdf_page_words(p, idx)
            for wi, mw in enumerate(words):
                if mw["text"].lower() == "modified" and wi + 1 < len(words) and words[wi + 1]["text"].lower().startswith("duration"):
                    near = [
                        w for w in words
                        if 5 <= (w["top"] - mw["top"]) <= 24 and mw["x0"] - 5 <= w["x0"] <= mw["x0"] + 135
                    ]
                    near.sort(key=lambda w: w["x0"])
                    joined = "".join(w["text"] for w in near)
                    m_w = re.search(r"([0-9]+\.[0-9]+)", joined)
                    if m_w:
                        return float(m_w.group(1)), os.path.basename(p)

    elif "AEGON" in ins_u or "BANDHAN" in ins_u:
        for p, idx, txt, _ in _matching_pages(cache, cache.find_files(["aegon", "bandhan"]), c_sfin, fund_name, skip_first_n=2):
            # Use CropBox text so adjacent spread-page durations do not bleed across facing pages
            crop_txt = cache.get_pdf_page_text_cropped(p, idx)
            m = re.search(r"Por\S*olio\s*Dura\S*on\s*[:\s]*([0-9]+\.[0-9]+)", crop_txt, re.I)
            if not m:
                m = re.search(r"Por\S*olio\s*Dura\S*on\s*[:\s]*([0-9]+\.[0-9]+)", txt, re.I)
            if m:
                return float(m.group(1)), os.path.basename(p)

    return None, ""


def _extract_excel_insurer_md(cache: FactsheetCache, ins: str, c_sfin: str, fund_name: str):
    """Extracts exact (unrounded) Modified Duration from insurer Excel factbooks."""
    ins_u = ins.upper()

    if "BHARTI" in ins_u:
        for p in cache.find_files(["output_bharti axa", "bharti axa", "bharti"], "*.xlsx"):
            for sname, rows in cache.get_excel_sheets(p).items():
                if sname.endswith("_Data"):
                    continue
                flat = " ".join(clean_sfin(c) for r in rows[:10] for c in r if c is not None)
                if c_sfin in flat:
                    for r_i, row in enumerate(rows[:30]):
                        for c_i, cell in enumerate(row):
                            if cell and "modified duration" in str(cell).lower():
                                if r_i + 1 < len(rows) and isinstance(rows[r_i + 1][c_i], (int, float)):
                                    return float(rows[r_i + 1][c_i]), os.path.basename(p)

    elif "DHFL" in ins_u or "PRAMERICA" in ins_u:
        for p in cache.find_files(["dhfl", "pramerica"], "*.xlsx"):
            for sname, rows in cache.get_excel_sheets(p).items():
                if sname.endswith("_Data"):
                    continue
                flat = " ".join(clean_sfin(c) for r in rows[:10] for c in r if c is not None)
                if c_sfin in flat:
                    for r_i, row in enumerate(rows[:30]):
                        for c_i, cell in enumerate(row):
                            if cell and "fixed income investments" in str(cell).lower():
                                for nxt in row[c_i + 1: c_i + 4]:
                                    if isinstance(nxt, (int, float)):
                                        return round(float(nxt), 2), f"{os.path.basename(p)} [{sname}]"

    elif "INDIAFIRST" in ins_u:
        n_clean = re.sub(r"[^a-z0-9]", "", fund_name.lower())
        for p in cache.find_files(["indiafirst"], "*.xlsx"):
            for sname, rows in cache.get_excel_sheets(p).items():
                if sname.endswith("_Data"):
                    continue
                s_clean = re.sub(r"[^a-z0-9]", "", sname.lower())
                flat = " ".join(clean_sfin(c) for r in rows[:10] for c in r if c is not None)
                if (c_sfin and c_sfin in flat) or (n_clean and n_clean == s_clean):
                    for r_i, row in enumerate(rows[:120]):
                        for c_i, cell in enumerate(row[:15]):
                            if cell and "modified duration" in str(cell).lower():
                                val_below = rows[r_i + 1][c_i] if r_i + 1 < len(rows) and c_i < len(rows[r_i + 1]) else None
                                val_right = row[c_i + 1] if c_i + 1 < len(row) else None
                                val = val_below if isinstance(val_below, (int, float)) else val_right
                                if isinstance(val, (int, float)):
                                    return float(val), f"{os.path.basename(p)} [{sname}]"

    elif "PNB" in ins_u:
        n_clean = re.sub(r"[^a-z0-9]", "", fund_name.lower())
        pnb_files = cache.find_files(["pnb"], "*.xlsx")
        # Pass 1: Match by SFIN or exact sheet name; Pass 2: Match if sheet name == fund prefix (e.g. 'gratuitydebt' in 'gratuitydebtfund')
        candidates = []
        for p in pnb_files:
            for sname, rows in cache.get_excel_sheets(p).items():
                if sname.endswith("_Data"):
                    continue
                s_clean = re.sub(r"[^a-z0-9]", "", sname.lower())
                flat = " ".join(clean_sfin(c) for r in rows[:10] for c in r if c is not None)
                if c_sfin and c_sfin in flat:
                    candidates.append((1, p, sname, rows))
                elif n_clean and n_clean == s_clean:
                    candidates.append((2, p, sname, rows))
                elif n_clean and s_clean and n_clean.startswith(s_clean):
                    candidates.append((3, p, sname, rows))
        candidates.sort(key=lambda x: (x[0], -len(x[2])))
        for _, p, sname, rows in candidates:
            for r_i, row in enumerate(rows[:20]):
                for c_i, cell in enumerate(row):
                    if str(cell or "").strip().upper() == "MD":
                        if r_i + 1 < len(rows) and c_i < len(rows[r_i + 1]) and isinstance(rows[r_i + 1][c_i], (int, float)):
                            return float(rows[r_i + 1][c_i]), f"{os.path.basename(p)} [{sname}]"

    return None, ""


# =========================================================================
# MASTER DYNAMIC PIPELINE FUNCTION
# =========================================================================

def run_md_pipeline(
    input_file: str = None,
    output_file: str = None,
    target_month: str = "October",
    prev_month: str = None,
    factsheet_dir: str = None,
    icici_mode: str = "cached",
    icici_json_path: str = None,
    icici_discovered_path: str = None,
    all_amc_file: str = None,
    skip_star_union: bool = True,
    filter_prev_month: bool = True,
):
    print("=" * 75)
    print(" UNIVERSAL MODIFIED DURATION EXTRACTION & REPORTING ENGINE")
    print("=" * 75)

    if not input_file:
        input_file = _find_file("Fund List_MD_sep (1).xlsx", os.path.join("Mdcapture", "Fund List_MD_sep (1).xlsx"))
    if not os.path.exists(input_file):
        raise FileNotFoundError(f"Base input file not found: {input_file}")

    if not factsheet_dir:
        factsheet_dir = _find_file("Factsheet", "Factsheet")

    print(f" Input File        : {input_file}")
    print(f" Factsheet Folder  : {factsheet_dir}")
    print(f" Target Month      : {target_month}")
    print(f" ICICI Mode        : {icici_mode}")
    print(f" Skip Star Union   : {skip_star_union}")

    wb_src = openpyxl.load_workbook(input_file, data_only=True)
    ws_src = wb_src["Sheet2"] if "Sheet2" in wb_src.sheetnames else wb_src.active

    # 1. DYNAMIC COLUMN DETECTION
    headers = [str(ws_src.cell(1, c).value or "").strip() for c in range(1, ws_src.max_column + 1)]

    prev_col = None
    if prev_month and prev_month.lower() not in ("auto", "auto-detect", "auto-detect latest"):
        for idx, h in enumerate(headers, start=1):
            if re.search(rf"modified\s+duration\s+{re.escape(prev_month)}", h, re.I):
                prev_col = idx
                break
        if not prev_col:
            # Also allow matching full header string or 3-letter prefix
            pm3 = prev_month[:3].lower()
            for idx, h in enumerate(headers, start=1):
                if h.lower() == prev_month.lower() or re.search(rf"modified\s+duration\s+{re.escape(pm3)}", h, re.I):
                    prev_col = idx
                    break
    else:
        for idx in range(len(headers), 0, -1):
            h = headers[idx - 1]
            m_pm = re.search(r"modified\s+duration\s+([A-Za-z]+)", h, re.I)
            if m_pm:
                prev_col = idx
                prev_month = m_pm.group(1)
                break

    if not prev_col:
        raise ValueError(f"Could not locate previous month's Modified Duration column in headers: {headers}")

    print(f" Detected Prev Month Col : Column {prev_col} ('{headers[prev_col - 1]}')")

    def find_col_idx(candidates):
        for idx, h in enumerate(headers, start=1):
            if any(cand.lower() == h.lower() for cand in candidates):
                return idx
        return None

    col_insurer = find_col_idx(["Insurer Name", "Insurer", "Company"]) or 1
    col_fund_name = find_col_idx(["Fund Name", "Fund"]) or 2
    col_sfin = find_col_idx(["SFIN", "SFIN Code"]) or 5
    col_code = find_col_idx(["Code"]) or 4

    # 2. DYNAMIC ROW FILTERING
    target_rows = []
    for r in range(2, ws_src.max_row + 1):
        prev_val = ws_src.cell(r, prev_col).value
        has_prev = prev_val is not None and str(prev_val).strip() != ""
        if not filter_prev_month or has_prev:
            ins_val = str(ws_src.cell(r, col_insurer).value or "").strip()
            if not ins_val:
                continue
            row_dict = {
                "src_row": r,
                "insurer": ins_val,
                "fund_name": str(ws_src.cell(r, col_fund_name).value or "").strip(),
                "sfin": str(ws_src.cell(r, col_sfin).value or "").strip(),
                "code": str(ws_src.cell(r, col_code).value or "").strip(),
                "prev_md": prev_val,
                "cells": [ws_src.cell(r, c).value for c in range(1, ws_src.max_column + 1)],
            }
            row_dict["clean_sfin"] = clean_sfin(row_dict["sfin"])
            target_rows.append(row_dict)

    print(f" Active Funds Filtered   : {len(target_rows)} funds")

    # 3. LOAD OR LIVE-SCRAPE ICICI PRUDENTIAL
    icici_by_sfin = {}
    icici_by_code = {}
    t_mon_low = target_month.strip().lower()
    if not icici_json_path:
        month_json = f"icici_{t_mon_low}_md_results.json"
        if t_mon_low == "october":
            icici_json_path = _find_file("icici_october_md_results.json", os.path.join("Mdcapture", "icici_october_md_results.json"))
        else:
            cand = _find_file(month_json, os.path.join("Mdcapture", month_json))
            icici_json_path = cand if cand and os.path.exists(cand) else ""
    if not icici_discovered_path:
        icici_discovered_path = _find_file("icici_discovered_funds.json", os.path.join("Mdcapture", "icici_discovered_funds.json"))

    icici_targets = [r for r in target_rows if "ICICI" in r["insurer"]]
    if icici_mode.lower().startswith("live"):
        print(f"\n[ICICI] Fetching live Modified Duration for {len(icici_targets)} ICICI funds from portal...")
        live_out = os.path.join(os.path.dirname(output_file) if output_file else SCRIPT_DIR, f"icici_{t_mon_low}_md_results.json")
        icici_list = fetch_icici_live(icici_targets, icici_discovered_path, live_out)
        for item in icici_list:
            if item.get("sfin"):
                icici_by_sfin[clean_sfin(item["sfin"])] = item
            if item.get("code"):
                icici_by_code[str(item["code"]).strip()] = item
    elif icici_json_path and os.path.exists(icici_json_path):
        with open(icici_json_path, "r", encoding="utf-8") as f:
            for item in json.load(f):
                if item.get("sfin"):
                    icici_by_sfin[clean_sfin(item["sfin"])] = item
                if item.get("code"):
                    icici_by_code[str(item["code"]).strip()] = item

    # Optional ALL_AMC fallback (strictly for October benchmark only unless explicitly passed)
    if not all_amc_file and t_mon_low == "october":
        all_amc_file = _find_file(r"october\PROCESSING_FILE\ALL_AMC_MODIFIED_DURATION.xlsx", r"october\PROCESSING_FILE\ALL_AMC_MODIFIED_DURATION.xlsx")
    all_amc_records = []
    if all_amc_file and os.path.exists(all_amc_file):
        wb_md = openpyxl.load_workbook(all_amc_file, read_only=True, data_only=True)
        ws_md = wb_md["All_Funds_Modified_Duration"] if "All_Funds_Modified_Duration" in wb_md.sheetnames else wb_md.active
        for r in list(ws_md.iter_rows(values_only=True))[1:]:
            if r and len(r) >= 4:
                all_amc_records.append({
                    "amc": str(r[0] or "").strip().upper(),
                    "fund_name": str(r[1] or "").strip(),
                    "sfin": str(r[2] or "").strip(),
                    "clean_sfin": clean_sfin(r[2]),
                    "md": r[3],
                    "pdf": r[6] if len(r) > 6 else "",
                })
        wb_md.close()

    cache = FactsheetCache(factsheet_dir)

    # 4. EXTRACTION DISPATCHER
    populated_count = 0
    blank_count = 0
    icici_matched = 0

    print("\n[Processing] Extracting Modified Duration across factsheets...")
    for row in target_rows:
        ins = row["insurer"]
        sfin = row["sfin"]
        c_sfin = row["clean_sfin"]
        name = row["fund_name"]
        code = row["code"]

        val = None
        note = ""

        if "ICICI" in ins:
            rec = icici_by_sfin.get(c_sfin) or icici_by_code.get(code)
            if rec:
                val = rec.get("md_val") if rec.get("md_val") is not None else rec.get("oct_md")
                note = "ICICI Official Web Portal"
                if val is not None:
                    icici_matched += 1
        elif skip_star_union and "Star Union" in ins:
            val = None
            note = "Star Union skipped per instruction"
        else:
            # Try Excel factsheet extractors first, then PDF extractors
            val, note = _extract_excel_insurer_md(cache, ins, c_sfin, name)
            if val is None and not note:
                val, note = _extract_pdf_insurer_md(cache, ins, c_sfin, name)

        # Fallback to ALL_AMC_MODIFIED_DURATION if needed
        if val is None and not note and all_amc_records:
            for rec in all_amc_records:
                if rec["clean_sfin"] and (rec["clean_sfin"] == c_sfin or rec["clean_sfin"] in c_sfin or c_sfin in rec["clean_sfin"]):
                    val = rec["md"]
                    note = f"ALL_AMC ({rec['pdf']})"
                    break

        if val is not None and str(val).strip() != "":
            try:
                row["target_val"] = float(str(val).replace("%", "").strip())
            except Exception:
                row["target_val"] = val
            populated_count += 1
        else:
            row["target_val"] = None
            blank_count += 1

        row["match_note"] = note

    print(f" Summary: {populated_count} Populated, {blank_count} Blank (ICICI: {icici_matched})")

    # 5. BUILD OUTPUT WORKBOOK WITH DYNAMIC TARGET COLUMN INSERTION
    if not output_file:
        output_file = os.path.join(SCRIPT_DIR, f"Fund List_MD_{target_month}.xlsx")

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = f"Fund_List_MD_{target_month}"

    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    fill_new_col = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    fill_zebra = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    font_body = Font(name="Calibri", size=11)
    font_body_bold = Font(name="Calibri", size=11, bold=True)
    border_thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    new_headers = headers[:prev_col] + [f"Modified Duration {target_month[:3]}"] + headers[prev_col:]
    for c_idx, h in enumerate(new_headers, start=1):
        cell = ws_out.cell(1, c_idx, h)
        cell.font = font_header
        cell.fill = fill_new_col if c_idx == prev_col + 1 else fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_thin
    ws_out.row_dimensions[1].height = 28

    for r_idx, row in enumerate(target_rows, start=2):
        orig_cells = row["cells"]
        new_row_vals = orig_cells[:prev_col] + [row["target_val"]] + orig_cells[prev_col:]
        is_even = (r_idx % 2 == 0)
        for c_idx, val in enumerate(new_row_vals, start=1):
            cell = ws_out.cell(r_idx, c_idx, val)
            cell.font = font_body
            cell.border = border_thin
            if is_even:
                cell.fill = fill_zebra
            if c_idx in [1, 2]:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == prev_col + 1:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.font = font_body_bold
                if val is not None and isinstance(val, (int, float)):
                    cell.number_format = "0.00"
            elif 6 < c_idx <= prev_col + 1:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if val is not None and isinstance(val, (int, float)):
                    cell.number_format = "0.00"
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
        ws_out.row_dimensions[r_idx].height = 20

    ws_out.freeze_panes = ws_out.cell(2, 3)
    for col in ws_out.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max(len(str(c.value or "")) for c in col)
        ws_out.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 50)
    ws_out.column_dimensions[get_column_letter(prev_col + 1)].width = 22

    wb_out.save(output_file)
    print(f"\nSuccessfully generated: {output_file}")
    print("=" * 75)

    return {
        "total_funds": len(target_rows),
        "populated": populated_count,
        "blank": blank_count,
        "icici_matched": icici_matched,
        "prev_col_header": headers[prev_col - 1],
        "target_col_header": f"Modified Duration {target_month[:3]}",
        "output_file": output_file,
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Universal Modified Duration Extraction Engine")
    parser.add_argument("--input", "-i", default=None, help="Base input workbook")
    parser.add_argument("--output", "-o", default=None, help="Output workbook path")
    parser.add_argument("--target-month", "-t", default="October", help="Target month to extract")
    parser.add_argument("--prev-month", "-p", default=None, help="Previous month column name to filter")
    parser.add_argument("--factsheet-dir", "-f", default=None, help="Factsheet folder path")
    parser.add_argument("--icici-mode", default="cached", choices=["cached", "live"], help="ICICI source mode")
    parser.add_argument("--no-skip-star", action="store_true", help="Do not skip Star Union")
    parser.add_argument("--no-filter-prev", action="store_true", help="Keep all rows instead of filtering by prev month")
    args = parser.parse_args()

    run_md_pipeline(
        input_file=args.input,
        output_file=args.output,
        target_month=args.target_month,
        prev_month=args.prev_month,
        factsheet_dir=args.factsheet_dir,
        icici_mode=args.icici_mode,
        skip_star_union=not args.no_skip_star,
        filter_prev_month=not args.no_filter_prev,
    )
