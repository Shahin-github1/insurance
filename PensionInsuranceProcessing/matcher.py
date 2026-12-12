import os
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill
from difflib import SequenceMatcher
from cleaner import clean_pdf_company_name, normalize_for_matching

MAPPER_HEADERS = [
    "RAW_NAME", "CLEANED_NAME", "MAPPED_DATABASE_NAME", "INSTRUMENT_NAME",
    "NATURE", "STATUS", "MATCH_SOURCE", "APPROXIMATION_LEVEL", "COMMENTS",
]


def create_empty_mapper(mapper_file_path: str) -> str:
    """Creates a formatted starter company_mapping_master.xlsx workbook if none exists yet."""
    parent = os.path.dirname(os.path.abspath(mapper_file_path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Company_Mappings"
    ws.append(MAPPER_HEADERS)
    hdr_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")
    for idx, width in enumerate([48, 40, 46, 20, 12, 12, 28, 38, 46], start=1):
        cell = ws.cell(1, idx)
        cell.fill = hdr_fill
        cell.font = hdr_font
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    wb.save(mapper_file_path)
    return mapper_file_path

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

class CompanyMatcher:
    def __init__(self, 
                 instrument_master_path="MAIN_Instrument_Master_october.xlsx",
                 company_master_path="company_master_oct.xlsx",
                 mapper_file_path="company_mapping_master.xlsx",
                 nature_mapping_path="Nature Mapping 1.xlsx",
                 fuzzy_threshold=0.88):
        self.instrument_master_path = _find_file(instrument_master_path, "MAIN_Instrument_Master_october.xlsx")
        self.company_master_path = _find_file(company_master_path, r"october\company_master_oct.xlsx")
        if mapper_file_path and (os.path.isabs(mapper_file_path) or os.sep in mapper_file_path or "/" in mapper_file_path):
            self.mapper_file_path = mapper_file_path
        else:
            self.mapper_file_path = _find_file(mapper_file_path, "company_mapping_master.xlsx")
        self.nature_mapping_path = _find_file(nature_mapping_path, "Nature Mapping 1.xlsx")
        self.fuzzy_threshold = fuzzy_threshold
        
        self.mapper_approved = {}   # key -> dict
        self.mapper_review = {}     # key -> dict
        self.mapper_pending = set() # keys already in pending
        self.mapper_rejected = set()
        
        self.im_exact = {}
        self.im_case = {}
        self.im_norm = {}
        self.im_keys_list = []
        self.im_db_first = {}          # canonical db_name (exact & lower) -> first (inst, nature) in IM
        self.im_db_instruments = {}    # canonical db_name.lower() -> set of distinct instruments seen in IM
        
        self.cm_exact = {}
        self.cm_case = {}
        self.cm_norm = {}
        self.cm_keys_list = []
        self.cm_db_set = set()         # canonical db_name.lower() present in Company Master

        self.nature_map = {}        # lowercase instrument_name -> canonical Nature from Nature Mapping / IM
        
        self.new_pending_records = []
        
        self._load_mapper()
        self._load_nature_mapping()
        self._load_instrument_master()
        self._load_company_master()

    def _load_nature_mapping(self):
        """Loads canonical Instrument -> Nature mapping from Nature Mapping 1.xlsx."""
        if not os.path.exists(self.nature_mapping_path):
            print(f"Warning: Nature mapping {self.nature_mapping_path} not found.")
            return
        wb = openpyxl.load_workbook(self.nature_mapping_path, read_only=True, data_only=True)
        ws = wb.active
        for row in list(ws.iter_rows(values_only=True))[1:]:
            if not row or len(row) < 2:
                continue
            inst = str(row[0] or "").strip()
            nat = str(row[1] or "").strip()
            if inst and nat:
                self.nature_map[inst.lower()] = nat

    def get_nature_for_instrument(self, instrument: str, default: str = "") -> str:
        """Returns the Nature mapped to the given Instrument name from master tables."""
        if not instrument:
            return default
        return self.nature_map.get(instrument.strip().lower(), default)

    def _load_mapper(self):
        if not os.path.exists(self.mapper_file_path):
            return
        wb = openpyxl.load_workbook(self.mapper_file_path, data_only=True)
        ws = wb.active
        for row in list(ws.iter_rows(values_only=True))[1:]:
            if not row or not any(row):
                continue
            raw_name = str(row[0] or "").strip()
            cleaned_name = str(row[1] or "").strip()
            mapped_db = str(row[2] or "").strip()
            inst = str(row[3] or "").strip() or "Equity"
            nature = str(row[4] or "").strip() or "EQ"
            status = str(row[5] or "").strip().capitalize()
            source = str(row[6] or "").strip()
            level = str(row[7] or "").strip()
            comments = str(row[8] or "").strip()
            
            entry = {
                "db_name": mapped_db,
                "instrument": inst,
                "nature": nature,
                "status": status,
                "source": source,
                "approximation_level": level or f"Mapper ({status})",
                "comments": comments
            }
            
            if status == "Approved":
                if raw_name:
                    self.mapper_approved[raw_name] = entry
                    self.mapper_approved[normalize_for_matching(raw_name)] = entry
                if cleaned_name:
                    self.mapper_approved[cleaned_name] = entry
                    self.mapper_approved[normalize_for_matching(cleaned_name)] = entry
            elif status == "Review":
                if raw_name:
                    self.mapper_review[raw_name] = entry
                    self.mapper_review[normalize_for_matching(raw_name)] = entry
                if cleaned_name:
                    self.mapper_review[cleaned_name] = entry
                    self.mapper_review[normalize_for_matching(cleaned_name)] = entry
            elif status == "Pending":
                if raw_name: self.mapper_pending.add(raw_name)
                if cleaned_name: self.mapper_pending.add(cleaned_name)
            elif status == "Rejected":
                if raw_name: self.mapper_rejected.add(raw_name)
                if cleaned_name: self.mapper_rejected.add(cleaned_name)

    def _load_instrument_master(self):
        if not os.path.exists(self.instrument_master_path):
            print(f"Warning: Instrument master {self.instrument_master_path} not found.")
            return
        wb = openpyxl.load_workbook(self.instrument_master_path, data_only=True)
        ws = wb["Final"] if "Final" in wb.sheetnames else wb.active
        
        for row in list(ws.iter_rows(values_only=True))[1:]:
            search_key = str(row[1]).strip() if row[1] is not None else ""
            db_name = str(row[2]).strip() if row[2] is not None else ""
            inst = str(row[4]).strip() if row[4] is not None else ""
            nature = str(row[5]).strip() if row[5] is not None else ""
            
            if not search_key or not db_name:
                continue
                
            # Follow simple lookup rule: first occurrence gets stored
            if search_key not in self.im_exact:
                self.im_exact[search_key] = (db_name, inst, nature)
            
            c_k = search_key.lower()
            if c_k not in self.im_case:
                self.im_case[c_k] = (db_name, inst, nature)
                
            n_k = normalize_for_matching(search_key)
            if n_k and n_k not in self.im_norm:
                self.im_norm[n_k] = (db_name, inst, nature)
                self.im_keys_list.append((n_k, (db_name, inst, nature)))

            # First occurrence by Database Company Name (VLOOKUP on PDF_COMPANY_NAME_AS_PER_DATABASE)
            db_k = db_name.lower()
            if db_k not in self.im_db_first and inst:
                self.im_db_first[db_k] = (inst, nature)
            if inst:
                self.im_db_instruments.setdefault(db_k, set()).add(inst)

    def _load_company_master(self):
        if not os.path.exists(self.company_master_path):
            print(f"Warning: Company master {self.company_master_path} not found.")
            return
        wb = openpyxl.load_workbook(self.company_master_path, data_only=True)
        ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active
        
        for row in list(ws.iter_rows(values_only=True))[1:]:
            com_name = str(row[0]).strip() if row[0] is not None else ""
            if not com_name:
                continue
            
            # Rule: Company master matches are always Equity and EQ
            target = (com_name, "Equity", "EQ")
            if com_name not in self.cm_exact:
                self.cm_exact[com_name] = target
                
            c_k = com_name.lower()
            if c_k not in self.cm_case:
                self.cm_case[c_k] = target
                
            n_k = normalize_for_matching(com_name)
            if n_k and n_k not in self.cm_norm:
                self.cm_norm[n_k] = target
                self.cm_keys_list.append((n_k, target))
            self.cm_db_set.add(c_k)

    def resolve_base_instrument_nature(self, db_name: str, fallback_inst: str = "", fallback_nat: str = "") -> tuple:
        """
        Resolves base (Instrument, Nature, is_dual_issuer) strictly from Database Company Name:
          1. First occurrence of db_name in Instrument Master (PDF_COMPANY_NAME_AS_PER_DATABASE)
          2. Otherwise if db_name exists in Company Master -> ('Equity', 'EQ')
          3. Otherwise use optional fallback (for Cash, Money Market, etc.)
        """
        db_k = (db_name or "").strip().lower()
        is_dual = len(self.im_db_instruments.get(db_k, set())) > 1
        if db_k and db_k in self.im_db_first:
            inst, nat = self.im_db_first[db_k]
            auth_nat = self.get_nature_for_instrument(inst, nat)
            return inst, auth_nat, is_dual
        if db_k and db_k in self.cm_db_set:
            return "Equity", self.get_nature_for_instrument("Equity", "EQ"), is_dual
        inst_fb = (fallback_inst or "").strip() or "Equity"
        nat_fb = self.get_nature_for_instrument(inst_fb, (fallback_nat or "").strip() or "EQ")
        return inst_fb, nat_fb, is_dual

    def _build_match_result(self, db_name: str, fallback_inst: str, fallback_nat: str, approx: str, status: str, source: str) -> dict:
        base_inst, base_nat, is_dual = self.resolve_base_instrument_nature(db_name, fallback_inst, fallback_nat)
        return {
            "db_name": db_name,
            "instrument": base_inst,
            "nature": base_nat,
            "approximation_level": approx,
            "status": status,
            "source": source,
            "is_dual_issuer": is_dual,
        }

    def match(self, raw_name: str, clean_name: str) -> dict:
        """
        Executes hierarchical matching for Company Name, then resolves base Instrument & Nature
        strictly by Database Company Name (Instrument Master -> Company Master -> Fallback):
        0. Mapper File (Approved / Review)
        1. Exact Match in Instrument Master
        2. Exact Match in Company Master
        3. Approximation Match in Instrument Master (lowercase, normalized, fuzzy)
        4. Approximation Match in Company Master (lowercase, normalized, fuzzy)
        5. Fallback / Unmatched (saved for Pending review)
        """
        raw_name_str = (raw_name or "").strip()
        clean_name_str = (clean_name or "").strip()
        norm_name_str = normalize_for_matching(clean_name_str)
        
        # 0. Check Mapper File: Approved
        for key in [raw_name_str, clean_name_str, norm_name_str]:
            if key and key in self.mapper_approved:
                entry = self.mapper_approved[key]
                return self._build_match_result(
                    entry["db_name"], entry["instrument"], entry["nature"],
                    f"Mapper Approved: {entry['approximation_level']}", "Approved", "Mapper Master"
                )
                
        # 0. Check Mapper File: Review
        for key in [raw_name_str, clean_name_str, norm_name_str]:
            if key and key in self.mapper_review:
                entry = self.mapper_review[key]
                return self._build_match_result(
                    entry["db_name"], entry["instrument"], entry["nature"],
                    f"Mapper Review: {entry['approximation_level']}", "Review", "Mapper Master"
                )

        # 1. Exact Match in Instrument Master
        if clean_name_str and clean_name_str in self.im_exact:
            db_name, inst, nature = self.im_exact[clean_name_str]
            return self._build_match_result(
                db_name, inst, nature,
                "Exact Match (Instrument Master)", "Approved", "Instrument Master"
            )

        # 2. Exact Match in Company Master
        if clean_name_str and clean_name_str in self.cm_exact:
            db_name, inst, nature = self.cm_exact[clean_name_str]
            return self._build_match_result(
                db_name, inst, nature,
                "Exact Match (Company Master)", "Approved", "Company Master"
            )

        # 3. Approximation Match in Instrument Master
        # 3a. Case-insensitive
        clean_lower = clean_name_str.lower()
        if clean_lower and clean_lower in self.im_case:
            db_name, inst, nature = self.im_case[clean_lower]
            return self._build_match_result(
                db_name, inst, nature,
                "Converted to lowercase (Instrument Master)", "Approved", "Instrument Master"
            )

        # 3b. Normalized Suffix / Punctuation / OCR
        if norm_name_str and norm_name_str in self.im_norm:
            db_name, inst, nature = self.im_norm[norm_name_str]
            return self._build_match_result(
                db_name, inst, nature,
                "Normalized suffix/punctuation/OCR (Instrument Master)", "Approved", "Instrument Master"
            )

        # 4. Approximation Match in Company Master
        # 4a. Case-insensitive
        if clean_lower and clean_lower in self.cm_case:
            db_name, inst, nature = self.cm_case[clean_lower]
            return self._build_match_result(
                db_name, inst, nature,
                "Converted to lowercase (Company Master)", "Approved", "Company Master"
            )

        # 4b. Normalized Suffix / Punctuation / OCR
        if norm_name_str and norm_name_str in self.cm_norm:
            db_name, inst, nature = self.cm_norm[norm_name_str]
            return self._build_match_result(
                db_name, inst, nature,
                "Normalized suffix/punctuation/OCR (Company Master)", "Approved", "Company Master"
            )

        # 3c / 4c. High-confidence Fuzzy Matching
        # First check Instrument Master fuzzy
        best_im = None
        best_im_score = 0
        if norm_name_str:
            for k_norm, val in self.im_keys_list:
                score = SequenceMatcher(None, norm_name_str, k_norm).ratio()
                if score > best_im_score:
                    best_im_score = score
                    best_im = val
                    
        if best_im_score >= self.fuzzy_threshold and best_im:
            db_name, inst, nature = best_im
            return self._build_match_result(
                db_name, inst, nature,
                f"Fuzzy token match ({best_im_score:.0%}) (Instrument Master)", "Review", "Instrument Master"
            )

        # Next check Company Master fuzzy
        best_cm = None
        best_cm_score = 0
        if norm_name_str:
            for k_norm, val in self.cm_keys_list:
                score = SequenceMatcher(None, norm_name_str, k_norm).ratio()
                if score > best_cm_score:
                    best_cm_score = score
                    best_cm = val
                    
        if best_cm_score >= self.fuzzy_threshold and best_cm:
            db_name, inst, nature = best_cm
            return self._build_match_result(
                db_name, inst, nature,
                f"Fuzzy token match ({best_cm_score:.0%}) (Company Master)", "Review", "Company Master"
            )

        # 5. Unmatched
        self._record_pending(raw_name_str, clean_name_str)
        return {
            "db_name": "",
            "instrument": "",
            "nature": "",
            "approximation_level": "Unmatched - Requires Manual Review",
            "status": "Pending",
            "source": "None",
            "is_dual_issuer": False,
        }

    def _record_pending(self, raw_name: str, clean_name: str):
        if not raw_name and not clean_name:
            return
        if raw_name in self.mapper_pending or clean_name in self.mapper_pending:
            return
        self.new_pending_records.append({
            "raw_name": raw_name,
            "cleaned_name": clean_name,
            "mapped_db": "",
            "instrument": "",
            "nature": "",
            "status": "Pending",
            "source": "Pipeline Unmatched",
            "approximation_level": "None",
            "comments": "Automated log: Needs manual review"
        })
        if raw_name: self.mapper_pending.add(raw_name)
        if clean_name: self.mapper_pending.add(clean_name)

    def save_pending_to_mapper(self):
        """Appends new pending rows to company_mapping_master.xlsx without overwriting existing rows."""
        if not self.new_pending_records:
            return
        if not os.path.exists(self.mapper_file_path):
            create_empty_mapper(self.mapper_file_path)
        wb = openpyxl.load_workbook(self.mapper_file_path)
        ws = wb.active

        for rec in self.new_pending_records:
            ws.append([
                rec["raw_name"],
                rec["cleaned_name"],
                rec["mapped_db"],
                rec["instrument"],
                rec["nature"],
                rec["status"],
                rec["source"],
                rec["approximation_level"],
                rec["comments"]
            ])
        wb.save(self.mapper_file_path)
        print(f"Appended {len(self.new_pending_records)} pending review entries to {self.mapper_file_path}")
        self.new_pending_records = []
