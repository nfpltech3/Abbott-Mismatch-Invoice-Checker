import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import re
import logging
import traceback
from decimal import Decimal, InvalidOperation
from datetime import datetime
from openpyxl.styles import PatternFill, Font
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl import Workbook
import sys
from pathlib import Path

# ═══════════════════════════════════════════════════════════════
# LOGGING SETUP
# ═══════════════════════════════════════════════════════════════
from logging.handlers import RotatingFileHandler

VERBOSE_LOG = False

_LOG_FILE = Path(__file__).parent / "mismatch_checker.log" if not getattr(sys, 'frozen', False) else Path(sys.executable).parent / "mismatch_checker.log"

_formatter = logging.Formatter('%(asctime)s | %(levelname)-7s | %(message)s')
_fh = RotatingFileHandler(_LOG_FILE, maxBytes=5*1024*1024, backupCount=3, encoding='utf-8')
_fh.setFormatter(_formatter)

logging.basicConfig(
    level=logging.DEBUG if VERBOSE_LOG else logging.INFO,
    handlers=[_fh]
)
logger = logging.getLogger(__name__)

# ═══════════════════════════════════════════════════════════════
# NORMALIZATION FUNCTIONS
# ═══════════════════════════════════════════════════════════════

def normalize_part_number(val) -> str:
    if pd.isna(val) or val == "": return ""
    v = str(val).strip()
    if v.endswith('.0'): v = v[:-2]
    return v.lower()

def first_two_hs(val) -> str:
    if pd.isna(val) or val == "":
        return ""
    v = str(val).strip().upper()
    if v.endswith(".0"):
        v = v[:-2]
    v = re.sub(r"[^\d]", "", v)
    return v[:2]

def normalize_number(val):
    if pd.isna(val) or val == "": return None
    v = re.sub(r'[^\d.-]', '', str(val).strip())
    if not v or v in ('.', '-'): return None
    try:
        return Decimal(str(float(v))).quantize(Decimal('0.0001'))
    except (InvalidOperation, ValueError):
        return None

def normalize_invoice_number(val) -> str:
    if pd.isna(val) or val == "": return ""
    v = str(val).strip()
    if v.endswith('.0'): v = v[:-2]
    return v.lower()

def normalize_date(val) -> str:
    if pd.isna(val) or val == "": return ""
    if isinstance(val, datetime): return val.strftime('%d-%m-%Y')
    v = str(val).strip()
    try:
        dt = pd.to_datetime(v, dayfirst=True)
        if pd.notna(dt):
            return dt.strftime('%d-%m-%Y')
    except Exception:
        pass
    for fmt in ['%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d.%m.%Y', '%d/%m/%Y', '%d-%m-%Y', '%d-%b-%y', '%d-%b-%Y', '%d/%b/%Y']:
        try: return datetime.strptime(v, fmt).strftime('%d-%m-%Y')
        except ValueError: pass
    return v

def normalize_country(val) -> str:
    if pd.isna(val) or val == "": return ""
    v = str(val).strip().upper()
    m = {
        # Europe
        'DE': 'GERMANY', 'HU': 'HUNGARY', 'CZ': 'CZECH REPUBLIC', 'SK': 'SLOVAKIA',
        'XS': 'GERMANY', 'PL': 'POLAND', 'FR': 'FRANCE', 'IT': 'ITALY', 'ES': 'SPAIN',
        'PT': 'PORTUGAL', 'NL': 'NETHERLANDS', 'BE': 'BELGIUM', 'AT': 'AUSTRIA',
        'CH': 'SWITZERLAND', 'SE': 'SWEDEN', 'NO': 'NORWAY', 'DK': 'DENMARK',
        'FI': 'FINLAND', 'IE': 'IRELAND', 'GB': 'UNITED KINGDOM', 'UK': 'UNITED KINGDOM',
        'RO': 'ROMANIA', 'BG': 'BULGARIA', 'HR': 'CROATIA', 'SI': 'SLOVENIA',
        'RS': 'SERBIA', 'BA': 'BOSNIA AND HERZEGOVINA', 'ME': 'MONTENEGRO',
        'MK': 'NORTH MACEDONIA', 'AL': 'ALBANIA', 'LT': 'LITHUANIA',
        'LV': 'LATVIA', 'EE': 'ESTONIA', 'LU': 'LUXEMBOURG', 'MT': 'MALTA',
        'CY': 'CYPRUS', 'GR': 'GREECE', 'IS': 'ICELAND', 'UA': 'UKRAINE',
        'BY': 'BELARUS', 'MD': 'MOLDOVA', 'RU': 'RUSSIA',
        # Asia
        'CN': 'CHINA', 'IN': 'INDIA', 'JP': 'JAPAN', 'KR': 'SOUTH KOREA',
        'TW': 'TAIWAN', 'TAIWAN, PROVINCE OF CHINA': 'TAIWAN', 'TH': 'THAILAND', 'VN': 'VIETNAM', 'MY': 'MALAYSIA',
        'SG': 'SINGAPORE', 'ID': 'INDONESIA', 'PH': 'PHILIPPINES', 'BD': 'BANGLADESH',
        'PK': 'PAKISTAN', 'LK': 'SRI LANKA', 'NP': 'NEPAL', 'MM': 'MYANMAR',
        'KH': 'CAMBODIA', 'LA': 'LAOS', 'MN': 'MONGOLIA', 'KZ': 'KAZAKHSTAN',
        'UZ': 'UZBEKISTAN', 'AF': 'AFGHANISTAN',
        # Middle East
        'AE': 'UNITED ARAB EMIRATES', 'SA': 'SAUDI ARABIA', 'QA': 'QATAR',
        'KW': 'KUWAIT', 'BH': 'BAHRAIN', 'OM': 'OMAN', 'IR': 'IRAN',
        'IQ': 'IRAQ', 'IL': 'ISRAEL', 'JO': 'JORDAN', 'LB': 'LEBANON',
        'TR': 'TURKEY', 'GE': 'GEORGIA', 'AM': 'ARMENIA', 'AZ': 'AZERBAIJAN',
        # Americas
        'US': 'UNITED STATES', 'CA': 'CANADA', 'MX': 'MEXICO',
        'BR': 'BRAZIL', 'AR': 'ARGENTINA', 'CL': 'CHILE', 'CO': 'COLOMBIA',
        'PE': 'PERU', 'VE': 'VENEZUELA', 'EC': 'ECUADOR', 'UY': 'URUGUAY',
        'PY': 'PARAGUAY', 'BO': 'BOLIVIA', 'CR': 'COSTA RICA', 'PA': 'PANAMA',
        'DO': 'DOMINICAN REPUBLIC', 'GT': 'GUATEMALA', 'CU': 'CUBA',
        'HN': 'HONDURAS', 'SV': 'EL SALVADOR', 'NI': 'NICARAGUA',
        # Africa
        'ZA': 'SOUTH AFRICA', 'EG': 'EGYPT', 'NG': 'NIGERIA', 'KE': 'KENYA',
        'MA': 'MOROCCO', 'TN': 'TUNISIA', 'GH': 'GHANA', 'ET': 'ETHIOPIA',
        'TZ': 'TANZANIA', 'DZ': 'ALGERIA', 'LY': 'LIBYA',
        # Oceania
        'AU': 'AUSTRALIA', 'NZ': 'NEW ZEALAND',
    }
    # Also build reverse mapping (full name -> full name) so both sides normalize consistently
    reverse = {name: name for name in m.values()}
    combined = {**m, **reverse}
    return combined.get(v, v)

def normalize_description(val, model="", generic_desc="") -> str:
    """Normalize description by removing model number and generic description text."""
    if pd.isna(val) or val == "": return ""
    v = str(val).upper().strip()
    # Remove the model number from the description
    if model and not pd.isna(model):
        v = v.replace(str(model).upper().strip(), '')
    # Remove the generic description (from separate column in Item Report)
    if generic_desc and not pd.isna(generic_desc):
        gd = str(generic_desc).upper().strip()
        v = v.replace(gd, '')
    # Remove text inside brackets (any remaining generic descriptions)
    v = re.sub(r'\(.*?\)', '', v)
    # Ignore punctuation and extra spaces
    v = re.sub(r'[^\w\s]', '', v)
    return re.sub(r'\s+', ' ', v).strip()

def normalize_unit(ext_price_per_pc: str) -> str:
    """Extract unit from Price per PC (e.g. '100 /PC' -> 'PCS', '100 /G' -> 'GMS', '100 /L' -> 'LTR')"""
    if pd.isna(ext_price_per_pc) or ext_price_per_pc == "": return ""
    s = str(ext_price_per_pc).upper().strip()
    if '/' not in s:
        return ""
    unit_part = s.split('/')[-1].strip().replace(" ", "")
    if unit_part == 'PC': return 'PCS'
    if unit_part == 'G': return 'GMS'
    if unit_part == 'L': return 'LTR'
    if unit_part == 'KG': return 'KGS'
    return unit_part

# ═══════════════════════════════════════════════════════════════
# COMPARISON LOGIC
# ═══════════════════════════════════════════════════════════════

def validate_columns(df, required_cols: list[str], file_name: str, sheet_name: str) -> None:
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns in {file_name} / {sheet_name}:\n" + "\n".join(f"- {m}" for m in missing))

def load_dataframe(path: str, sheet_name=0, dtype=None) -> pd.DataFrame:
    """Helper to load either Excel or CSV transparently."""
    p = str(path).lower()
    if p.endswith('.csv'):
        try:
            return pd.read_csv(path, dtype=dtype, encoding='utf-8-sig')
        except UnicodeDecodeError:
            return pd.read_csv(path, dtype=dtype, encoding='latin1')
    return pd.read_excel(path, sheet_name=sheet_name, dtype=dtype)

def perform_comparison(master_path: str, item_path: str, ext_path: str, status_callback=None) -> dict:
    """Run comparison and return dict with mismatch DF and summary counts."""
    import pandas as pd
    import logging
    has_invoice = bool(ext_path)

    if status_callback: status_callback("Loading files...")
    logger = logging.getLogger(__name__)
    logger.info("Starting comparison...")
    try: 
        df_master = load_dataframe(master_path, sheet_name=0, dtype=str)
        logger.info("Master Sheet loaded")
    except Exception as e: logger.error("Master Sheet load failed: %s", e); raise
    try: 
        df_item = load_dataframe(item_path, sheet_name=0)
        df_item['excel_row_item'] = df_item.index + 2
        logger.info("Item Report loaded")
    except Exception as e: logger.error("Item Report load failed: %s", e); raise
    
    if has_invoice:
        try: 
            df_ext = load_dataframe(ext_path, sheet_name=0)
            df_ext['excel_row_ext'] = df_ext.index + 2
            logger.info("Extracted Invoice loaded")
        except Exception as e: logger.error("Extracted Invoice load failed: %s", e); raise
    else:
        df_ext = pd.DataFrame()

    master_req = ['Model', 'Product Desc', 'Generic Description', 'CTH', 'Basic Duty Rate', 'Customs Health Cess Rate', 'SWS Rate', 'IGST Rate']
    item_req = ['Model', 'Product Desc', 'Generic Description', 'CTH', 'Basic Duty Rate', 'Customs Health Cess Rate', 'SWS Rate', 'IGST Rate', 'Invoice No', 'Invoice Date', 'Country of Origin', 'Quantity', 'Amount']
    ext_req = ['PART_NUMBER', 'DESCRIPTION', 'HTS_SCHB', 'INVOICE_NUMBER', 'INVOICE_DATE', 'COO', 'QTY_SHIPPED', 'UNIT_PRICE_USD']

    # handle aliased names for invoice if necessary, but according to rules these exact columns should be used
    validate_columns(df_master, master_req, "Master Sheet", "First Sheet")
    validate_columns(df_item, item_req, "Item Report", "First Sheet")
    if has_invoice:
        validate_columns(df_ext, ext_req, "Extracted Invoice", "First Sheet")

    # Normalize match keys
    df_master['match_key'] = df_master['Model'].apply(normalize_part_number)
    df_item['match_key'] = df_item['Model'].apply(normalize_part_number)
    if has_invoice:
        df_ext['match_key'] = df_ext['PART_NUMBER'].apply(normalize_part_number)

    # Master dedup & conflict detection
    master_conflicts = set()
    df_master_unique = df_master.drop_duplicates(subset=['match_key'], keep='first').copy()
    for key, grp in df_master.groupby('match_key'):
        if len(grp) > 1 and (grp['CTH'].nunique() > 1 or grp['Basic Duty Rate'].nunique() > 1):
            master_conflicts.add(key)
    df_master_unique['Master_Conflict'] = df_master_unique['match_key'].isin(master_conflicts)

    # Occurrence index for duplicate handling
    df_item['occurrence'] = df_item.groupby('match_key').cumcount()
    if has_invoice:
        df_ext['occurrence'] = df_ext.groupby('match_key').cumcount()

    if status_callback: status_callback("Merging and identifying mismatches...")
    if has_invoice:
        merged = pd.merge(df_item, df_ext, on=['match_key','occurrence'], how='outer', suffixes=('_item','_ext'), indicator=True)
    else:
        merged = df_item.copy()
        merged['_merge'] = 'left_only'

    merged_full = pd.merge(merged, df_master_unique, on='match_key', how='left')

    mismatches: list[dict] = []

    def add(rd, field, m_val, e_val, i_val, remark, status="MISMATCH"):
        r_item = rd.get('excel_row_item')
        r_ext = rd.get('excel_row_ext')
        row_info = []
        if pd.notna(r_item) and r_item != "": row_info.append(f"Item Row: {int(r_item)}")
        if pd.notna(r_ext) and r_ext != "": row_info.append(f"Inv Row: {int(r_ext)}")
        if row_info:
            remark = f"{remark} [{', '.join(row_info)}]"

        model_val = rd.get('Model_x', rd.get('PART_NUMBER', ''))
        if pd.isna(model_val) or str(model_val).strip() == '':
            model_val = rd.get('Model_y', '')
            
        inv_no_val = rd.get('Invoice No', rd.get('INVOICE_NUMBER', ''))

        rec = {
            'Invoice No': inv_no_val,
            'Model': model_val,
            'Status': status,
            'Mismatch Field': field, 
            'Master Sheet Value': m_val,
            'Extracted Invoice Value': e_val, 
            'Item Report Value': i_val,
            'Remarks': remark
        }
        mismatches.append(rec)

    for _, row in merged_full.iterrows():
        ms = row['_merge']
        mk = row['match_key']

        # Missing in Master
        if pd.isna(row.get('Model_y')) and mk != "":
            model_missing = row.get('PART_NUMBER', row.get('Model_x', ''))
            add(row, 'Master Reference', '', '', model_missing, 'Model missing in Master Sheet')

        # Master vs Item Report fields
        if ms in ('both','left_only') and not pd.isna(row.get('Model_y')):
            for field in ['CTH', 'Basic Duty Rate', 'Customs Health Cess Rate', 'SWS Rate', 'IGST Rate']:
                m_val = str(row.get(f'{field}_y', '')).strip()
                i_val = str(row.get(f'{field}_x', row.get(field, ''))).strip()
                if m_val.endswith('.0'): m_val = m_val[:-2]
                if i_val.endswith('.0'): i_val = i_val[:-2]
                
                if field in ['Basic Duty Rate', 'Customs Health Cess Rate', 'SWS Rate', 'IGST Rate']:
                    n_m = normalize_number(m_val)
                    n_i = normalize_number(i_val)
                    
                    if field in ['Basic Duty Rate', 'Customs Health Cess Rate']:
                        m_zero_or_none = (n_m is None or n_m == 0)
                        i_zero_or_none = (n_i is None or n_i == 0)
                        if m_zero_or_none and i_zero_or_none:
                            continue
                            
                    if n_m != n_i and not (n_m is None and n_i is None):
                        add(row, field, m_val, '', i_val, f'{field} mismatch between Master Sheet & Item Report')
                else:
                    if m_val != i_val and m_val != 'nan' and i_val != 'nan':
                        add(row, field, m_val, '', i_val, f'{field} mismatch between Master Sheet & Item Report')

        # Invoice-level comparisons
        if ms == 'both':
            model_val = row.get('Model_x', '')
            generic_desc_val = row.get('Generic Description_x', row.get('Generic Description', ''))
            master_desc_raw = row.get('Product Desc_y', '')
            item_desc_raw = row.get('Product Desc_x', row.get('Product Desc', ''))
            ext_desc_raw = row.get('DESCRIPTION', '')

            e_desc_norm = normalize_description(ext_desc_raw, model=model_val)
            i_desc_norm = normalize_description(item_desc_raw, model=model_val, generic_desc=generic_desc_val)
            if e_desc_norm != i_desc_norm:
                add(row, 'DESCRIPTION', master_desc_raw, ext_desc_raw, item_desc_raw, 'Description mismatch')
            
            mappings = [
                ('INVOICE_NUMBER', 'Invoice No', normalize_invoice_number, 'Invoice Number mismatch'),
                ('INVOICE_DATE', 'Invoice Date', normalize_date, 'Invoice Date mismatch'),
                ('COO', 'Country of Origin', normalize_country, 'Country of Origin mismatch'),
                ('QTY_SHIPPED', 'Quantity', normalize_number, 'Quantity mismatch'),
                ('UNIT_PRICE_USD', 'Amount', normalize_number, 'Amount mismatch')
            ]
            
            for ext_f, item_f, norm_fn, rmk in mappings:
                raw_ext = row.get(ext_f, '')
                raw_item = row.get(f'{item_f}_x', row.get(item_f, ''))
                
                n_ext = norm_fn(raw_ext)
                n_item = norm_fn(raw_item)
                if n_ext != n_item:
                    add(row, ext_f, '', raw_ext, raw_item, rmk)

    if not mismatches:
        mismatches.append({
            'Invoice No': '', 'Model': '', 'Status': 'INFO', 'Mismatch Field': 'Success',
            'Master Sheet Value': '', 'Extracted Invoice Value': '', 'Item Report Value': '',
            'Remarks': 'Successfully verified. No mismatches found.'
        })

    return {
        'df': pd.DataFrame(mismatches),
        'item_total': len(df_item),
        'ext_total': len(df_ext) if has_invoice else 0,
        'item_matched': len(merged[merged['_merge'] == 'both']) if has_invoice else len(df_item),
        'ext_matched': len(merged[merged['_merge'] == 'both']) if has_invoice else 0,
        'has_invoice': has_invoice
    }


def export_to_excel(df_out: pd.DataFrame, save_path: str) -> None:
    """Write mismatch DataFrame to a formatted Excel file."""
    from openpyxl.styles import Alignment, Border, Side
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    df_exp = df_out.copy()
    
    if 'Status' in df_exp.columns:
        df_exp = df_exp[df_exp['Status'] != 'CTH_ALERT']
        statuses = df_exp['Status'].tolist()
        df_exp = df_exp.drop(columns=['Status'])
    else:
        statuses = []

    wb = Workbook(); ws = wb.active; ws.title = "Mismatch Report"
    hdr_fill = PatternFill(start_color='1F3F6E', end_color='1F3F6E', fill_type='solid')
    hdr_font = Font(bold=True, color='FFFFFF')
    mismatch_fill = PatternFill(start_color='FFEBEE', end_color='FFEBEE', fill_type='solid')
    bold_val_font = Font(bold=True)

    # Get column indices (1-based) for columns that should be bolded
    bold_cols_names = {"Master Sheet Value", "Extracted Invoice Value", "Item Report Value"}
    bold_cols_idx = {i + 1 for i, col in enumerate(df_exp.columns) if col in bold_cols_names}

    ws.append(list(df_exp.columns))
    for cell in ws[1]: 
        cell.font = hdr_font; cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = thin_border
    
    ws.freeze_panes = 'A2'

    for r_idx, row_vals in enumerate(dataframe_to_rows(df_exp, index=False, header=False), 2):
        ws.append(row_vals)
        status = str(statuses[r_idx - 2]).upper().strip() if (r_idx - 2) < len(statuses) else ""
        
        for c in range(1, len(row_vals)+1):
            cell = ws.cell(row=r_idx, column=c)
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = thin_border
            if status == "MISMATCH":
                cell.fill = mismatch_fill
            if c in bold_cols_idx:
                cell.font = bold_val_font

    for col_cells in ws.columns:
        mx = max(len(str(c.value or '')) for c in col_cells)
        ws.column_dimensions[col_cells[0].column_letter].width = min(mx+2, 120)

    # Add AutoFilter to all columns
    ws.auto_filter.ref = ws.dimensions

    wb.save(save_path)


# ═══════════════════════════════════════════════════════════════
# NAGARKOT-BRANDED GUI
# ═══════════════════════════════════════════════════════════════

_PRIMARY_BLUE = "#1F3F6E"; _ACCENT_RED = "#D8232A"; _DARK_TEXT = "#1E1E1E"
_MUTED_GRAY = "#6B7280"; _LIGHT_BG = "#F4F6F8"; _PANEL_WHITE = "#FFFFFF"
_BORDER_GRAY = "#E5E7EB"; _HOVER_BLUE = "#2A528F"; _HEADER_BG = "#D6E4F0"

def get_base_path() -> Path:
    return Path(sys._MEIPASS) if getattr(sys, 'frozen', False) else Path(__file__).parent

def _brand_button(parent, text: str, command, state=tk.NORMAL) -> tk.Button:
    btn = tk.Button(parent, text=text, command=command, state=state,
                    font=("Segoe UI",10,"bold"), fg="#FFF", bg=_PRIMARY_BLUE,
                    activebackground=_HOVER_BLUE, activeforeground="#FFF",
                    bd=0, padx=14, pady=6, cursor="hand2", relief=tk.FLAT)
    btn.bind("<Enter>", lambda e: btn.configure(bg=_HOVER_BLUE) if btn['state'] != 'disabled' else None)
    btn.bind("<Leave>", lambda e: btn.configure(bg=_PRIMARY_BLUE) if btn['state'] != 'disabled' else None)
    return btn


class Application:

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Abbott Item Mismatch Checker — Nagarkot Forwarders Pvt. Ltd.")
        self.root.configure(bg=_LIGHT_BG)
        self.root.state("zoomed")
        self.root.minsize(1024, 600)

        self.master_path = ""; self.item_path = ""; self.ext_path = ""
        self.df_result: pd.DataFrame | None = None

        self._build_header()
        self._build_body()
        self._build_footer()

    # ── Header ─────────────────────────────────────────────────
    def _build_header(self) -> None:
        header = tk.Frame(self.root, bg=_PANEL_WHITE, bd=0, highlightthickness=1, highlightbackground=_BORDER_GRAY)
        header.pack(fill=tk.X, side=tk.TOP); header.pack_propagate(False); header.configure(height=85)
        try:
            self._logo_img = tk.PhotoImage(file=str(get_base_path() / "logo.png"))
            factor = max(1, self._logo_img.height() // 20)
            self._logo_img = self._logo_img.subsample(factor)
            tk.Label(header, image=self._logo_img, bg=_PANEL_WHITE).pack(side=tk.LEFT, padx=20)
        except Exception:
            tk.Label(header, text="Nagarkot", font=("Segoe UI",12,"bold"), fg=_PRIMARY_BLUE, bg=_PANEL_WHITE).pack(side=tk.LEFT, padx=20)
        tf = tk.Frame(header, bg=_PANEL_WHITE); tf.place(relx=0.5, rely=0.5, anchor=tk.CENTER)
        tk.Label(tf, text="Abbott Item Mismatch Checker", font=("Segoe UI",18,"bold"), fg=_PRIMARY_BLUE, bg=_PANEL_WHITE).pack()
        tk.Label(tf, text="Automated Invoice & Master Sheet Reconciliation", font=("Segoe UI",10), fg=_MUTED_GRAY, bg=_PANEL_WHITE).pack()

    # ── Body ───────────────────────────────────────────────────
    def _build_body(self) -> None:
        body = tk.Frame(self.root, bg=_LIGHT_BG)
        body.pack(fill=tk.BOTH, expand=True, padx=16, pady=(12,4))

        # Row 1: Toolbar
        toolbar = tk.Frame(body, bg=_LIGHT_BG); toolbar.pack(fill=tk.X, pady=(0,6))
        self.btn_master = _brand_button(toolbar, "📂 Master Sheet", self._pick_master); self.btn_master.pack(side=tk.LEFT)
        self.btn_item = _brand_button(toolbar, "📂 Item Report", self._pick_item); self.btn_item.pack(side=tk.LEFT, padx=(8,0))
        self.btn_ext = _brand_button(toolbar, "📂 Extracted Invoice", self._pick_ext); self.btn_ext.pack(side=tk.LEFT, padx=(8,0))

        self.btn_run = tk.Button(toolbar, text="▶  Run", font=("Segoe UI",10,"bold"),
                                 fg="#FFF", bg="#A0AAB5", activebackground="#b71c1c", activeforeground="#FFF",
                                 disabledforeground="#FFFFFF", bd=0, padx=18, pady=7, cursor="hand2", state=tk.DISABLED, command=self._run)
        self.btn_run.pack(side=tk.LEFT, padx=(16,0))
        self.btn_run.bind("<Enter>", lambda e: self.btn_run.configure(bg="#b71c1c") if str(self.btn_run['state']) != 'disabled' else None)
        self.btn_run.bind("<Leave>", lambda e: self.btn_run.configure(bg=_ACCENT_RED) if str(self.btn_run['state']) != 'disabled' else None)

        self.btn_export = _brand_button(toolbar, "💾  Export Excel", self._export, state=tk.DISABLED)
        self.btn_export.pack(side=tk.RIGHT)

        self.btn_clear = tk.Button(toolbar, text="🔄 Clear All", font=("Segoe UI",10),
                                  fg=_DARK_TEXT, bg="#E5E7EB", activebackground="#D1D5DB",
                                  bd=0, padx=12, pady=6, cursor="hand2", command=self._clear_all)
        self.btn_clear.pack(side=tk.RIGHT, padx=8)

        self.status_var = tk.StringVar(value="Select all three Excel files to begin")
        self.status_lbl = tk.Label(toolbar, textvariable=self.status_var, font=("Segoe UI",10,"bold"),
                                   fg=_PRIMARY_BLUE, bg=_LIGHT_BG, anchor=tk.E, padx=12)
        self.status_lbl.pack(side=tk.RIGHT, padx=(0,8))

        # Row 2: Summary bar (hidden initially)
        self._summary_frame = tk.Frame(body, bg=_LIGHT_BG); self._summary_frame.pack(fill=tk.X, pady=(0,4))
        self.summary_bar = tk.Label(self._summary_frame, text="", font=("Segoe UI",10,"bold"), padx=12, pady=6, anchor=tk.W)

        # Row 3: Table area
        self._table_frame = tk.Frame(body, bg=_PANEL_WHITE, bd=1, relief=tk.SOLID)
        self._table_frame.pack(fill=tk.BOTH, expand=True)
        self.tree = None

    # ── Footer ─────────────────────────────────────────────────
    def _build_footer(self) -> None:
        ft = tk.Frame(self.root, bg=_PANEL_WHITE, height=28, highlightthickness=1, highlightbackground=_BORDER_GRAY)
        ft.pack(fill=tk.X, side=tk.BOTTOM); ft.pack_propagate(False)
        tk.Label(ft, text="Nagarkot Forwarders Pvt. Ltd. ©", font=("Segoe UI",8), fg=_MUTED_GRAY, bg=_PANEL_WHITE).pack(side=tk.LEFT, padx=12)

    def _clear_all(self) -> None:
        """Reset all file paths, UI elements, and data."""
        self.master_path = ""
        self.item_path = ""
        self.ext_path = ""
        self.df_result = None
        self.btn_master.configure(text="📂 Master Sheet")
        self.btn_item.configure(text="📂 Item Report")
        self.btn_ext.configure(text="📂 Extracted Invoice")
        self.btn_run.configure(state=tk.DISABLED, bg="#A0AAB5", text="▶  Run")
        self.btn_export.configure(state=tk.DISABLED)
        self.status_var.set("Select all three Excel files to begin")
        self._clear_table()
        if hasattr(self, 'summary_bar'):
            self.summary_bar.pack_forget()
        logger.info("Application state reset via Clear All")

    # ── Status helpers ─────────────────────────────────────────
    def _set_status(self, text: str, color: str = _PRIMARY_BLUE) -> None:
        self.status_var.set(text); self.status_lbl.configure(fg=color); self.root.update_idletasks()

    def _check_ready(self) -> None:
        """Enable/disable Run button based on whether required files are selected."""
        if self.master_path and self.item_path:
            self.btn_run.configure(state=tk.NORMAL, bg=_ACCENT_RED)
            if self.ext_path:
                self._set_status("All files selected — click Run")
            else:
                self._set_status("Master & Item Report selected — click Run (Invoice Optional)")
        else:
            self.btn_run.configure(state=tk.DISABLED, bg="#A0AAB5")

    # ── File pickers ───────────────────────────────────────────
    def _pick_master(self) -> None:
        p = filedialog.askopenfilename(title="Select Master Sheet", filetypes=[("Data Files","*.xlsx *.xls *.csv")])
        if p:
            self.master_path = p
            self.btn_master.configure(text=f"✅ {Path(p).name[:30]}")
            self._set_status(f"Master: {Path(p).name}")
            self._check_ready()

    def _pick_item(self) -> None:
        p = filedialog.askopenfilename(title="Select Item Report", filetypes=[("Data Files","*.xlsx *.xls *.csv")])
        if p:
            self.item_path = p
            self.btn_item.configure(text=f"✅ {Path(p).name[:30]}")
            self._set_status(f"Item Report: {Path(p).name}")
            self._check_ready()

    def _pick_ext(self) -> None:
        p = filedialog.askopenfilename(title="Select Extracted Invoice", filetypes=[("Data Files","*.xlsx *.xls *.csv")])
        if p:
            self.ext_path = p
            self.btn_ext.configure(text=f"✅ {Path(p).name[:30]}")
            self._set_status(f"Extracted Invoice: {Path(p).name}")
            self._check_ready()

    # ── Run comparison ─────────────────────────────────────────
    def _run(self) -> None:
        """Run comparison with visual processing feedback."""
        if not self.ext_path:
            if not messagebox.askyesno("Missing Invoice", "You have not selected an Extracted Invoice.\n\nDo you want to run the comparison using only the Master Sheet and Item Report?"):
                return
                
        self.btn_run.configure(state=tk.DISABLED, text="⌛ Processing...", bg="#9e191e")
        self.btn_export.configure(state=tk.DISABLED)
        self.root.update()
        try:
            self._set_status("Processing...", _PRIMARY_BLUE)
            res = perform_comparison(self.master_path, self.item_path, self.ext_path)
            self.df_result = res['df']
            
            if res['has_invoice']:
                summary_msg = f"✅ Success! Matched: Item {res['item_matched']}/{res['item_total']} | Inv {res['ext_matched']}/{res['ext_total']}"
            else:
                summary_msg = f"✅ Success! Processed {res['item_total']} items (Invoice check skipped)"
            
            if self.df_result is None or self.df_result.empty:
                self._show_summary(f"{summary_msg}. No mismatches found!", "#E8F5E9", "#2E7D32")
                self._set_status("All matched — 0 mismatches", "#2E7D32")
                self._clear_table()
            else:
                if 'Status' in self.df_result.columns:
                    mismatch_count = len(self.df_result[~self.df_result['Status'].isin(['CTH_ALERT', 'INFO'])])
                else:
                    mismatch_count = len(self.df_result)
                
                if mismatch_count == 0:
                    self._show_summary(f"{summary_msg}. No mismatches found!", "#E8F5E9", "#2E7D32")
                    self._set_status("All matched — 0 mismatches", "#2E7D32")
                    self.btn_export.configure(state=tk.DISABLED)
                else:
                    self._show_summary(f"{summary_msg} | ⚠ {mismatch_count} mismatch(es) found.", "#FFF8E1", "#F57F17")
                    self._set_status(f"{mismatch_count} mismatch(es) found", _ACCENT_RED)
                    self.btn_export.configure(state=tk.NORMAL)
                
                self._render_table()
        except Exception as e:
            logger.error("Comparison failed: %s\n%s", e, traceback.format_exc())
            messagebox.showerror("Error", f"{e}\n\nSee mismatch_checker.log for details.")
            self._set_status("Error during comparison", _ACCENT_RED)
        finally:
            self.btn_run.configure(state=tk.NORMAL, text="▶  Run", bg=_ACCENT_RED)

    # ── Summary bar ────────────────────────────────────────────
    def _show_summary(self, text: str, bg: str, fg: str) -> None:
        self.summary_bar.configure(text=text, bg=bg, fg=fg)
        self.summary_bar.pack(fill=tk.X)

    # ── Table rendering (BE Extractor style) ───────────────────
    def _clear_table(self) -> None:
        for w in self._table_frame.winfo_children(): w.destroy()
        self.tree = None

    def _render_table(self) -> None:
        self._clear_table()
        df = self.df_result
        if df is None or df.empty: return

        style = ttk.Style(); style.theme_use("clam")
        style.configure("MM.Treeview", background=_PANEL_WHITE, foreground=_DARK_TEXT,
                         fieldbackground=_PANEL_WHITE, font=("Segoe UI",10), rowheight=28)
        style.configure("MM.Treeview.Heading", background=_HEADER_BG, foreground=_PRIMARY_BLUE,
                         font=("Segoe UI",9,"bold"))
        style.map("MM.Treeview", background=[("selected",_HOVER_BLUE)], foreground=[("selected","#FFF")])

        display_cols = [c for c in df.columns if c != 'Status']
        
        # Set up grid layout on the table frame
        self._table_frame.grid_rowconfigure(0, weight=1)
        self._table_frame.grid_columnconfigure(0, weight=1)
        
        xscroll = ttk.Scrollbar(self._table_frame, orient=tk.HORIZONTAL)
        yscroll = ttk.Scrollbar(self._table_frame, orient=tk.VERTICAL)
        tree = ttk.Treeview(self._table_frame, columns=display_cols, show="headings", style="MM.Treeview",
                            xscrollcommand=xscroll.set, yscrollcommand=yscroll.set)
        xscroll.configure(command=tree.xview); yscroll.configure(command=tree.yview)
        
        # Grid placement
        tree.grid(row=0, column=0, sticky='nsew')
        yscroll.grid(row=0, column=1, sticky='ns')
        xscroll.grid(row=1, column=0, sticky='ew')
        
        self.tree = tree

        col_widths = {'Job No':90,'Job Date':90,'Invoice No':120,'Invoice Date':100,'Model':140,
                      'Mismatch Field':140,'Master Sheet Value':160,
                      'Extracted Invoice Value':180,'Item Report Value':160,
                      'Invoice CTH': 100, 'Item CTH': 100,
                      'Invoice Desc': 180, 'Item Desc': 180,
                      'Remarks':350}
        
        for c in display_cols:
            if c == 'Remarks':
                # Calculate max length of the strings in this column + the header name itself
                max_str_len = max([len(str(val)) for val in df[c].dropna()] + [len(c)])
                # Estimate width: roughly 8 pixels per character (Segoe UI 10) + 30px padding
                estimated_width = max_str_len * 8 + 30
                # Use the larger of the predefined width or the calculated width, cap at 1200px
                w = min(max(col_widths.get(c, 350), estimated_width), 1200)
            else:
                w = col_widths.get(c, 130)
            
            tree.heading(c, text=c, anchor=tk.CENTER)
            tree.column(c, width=int(w), minwidth=60, anchor=tk.CENTER, stretch=False)

        for idx, (_, row) in enumerate(df.iterrows()):
            vals = [str(row[c]) if pd.notnull(row[c]) else "" for c in display_cols]
            status = str(row.get('Status', '')).upper().strip()
            if status == "INFO": tag = "info"
            elif status == "CTH_ALERT": tag = "cth_alert"
            else: tag = "mismatch"
            tree.insert("", tk.END, values=vals, tags=(tag,))

        tree.tag_configure("mismatch", background="#FFEBEE")
        tree.tag_configure("info", background="#FFFFFF")
        tree.tag_configure("cth_alert", background="#FFFFFF", font=("Segoe UI", 10, "bold"))

        # Bind double-click for editing
        tree.bind("<Double-1>", self._on_double_click_cell)

    def _on_double_click_cell(self, event):
        """Identify cell on double-click and spawn an Entry for editing."""
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell": return

        column = self.tree.identify_column(event.x)
        item_id = self.tree.identify_row(event.y)
        if not item_id: return

        # Get column index and name
        col_index = int(column[1:]) - 1
        col_name = self.tree['columns'][col_index]

        # Get cell coordinates
        bbox = self.tree.bbox(item_id, column)
        if not bbox: return
        x, y, w, h = bbox

        # Current value
        current_val = self.tree.item(item_id, 'values')[col_index]

        # Create entry
        entry = tk.Entry(self._table_frame, font=("Segoe UI", 10))
        entry.insert(0, current_val)
        entry.select_range(0, tk.END)
        entry.focus_set()

        # Place entry
        entry.place(x=x, y=y, width=w, height=h)

        def save_edit(event=None):
            new_val = entry.get()
            # Update Treeview
            vals = list(self.tree.item(item_id, 'values'))
            vals[col_index] = new_val
            self.tree.item(item_id, values=vals)

            # Update DataFrame
            # Find index in df_result using iid or by matching other key values if iid isn't reliable
            # For simplicity, since the tree follows df_result order:
            row_idx = self.tree.index(item_id)
            if self.df_result is not None:
                self.df_result.iloc[row_idx, col_index] = new_val

            entry.destroy()

        entry.bind("<Return>", save_edit)
        entry.bind("<FocusOut>", lambda e: entry.destroy())
        entry.bind("<Escape>", lambda e: entry.destroy())

    # ── Export ─────────────────────────────────────────────────
    def _export(self) -> None:
        if self.df_result is None or self.df_result.empty:
            messagebox.showinfo("Info", "No mismatches to export."); return
        if 'Status' in self.df_result.columns and len(self.df_result[self.df_result['Status'] != 'CTH_ALERT']) == 0:
            messagebox.showinfo("Info", "Only CTH Alerts are present. No mismatches to export.")
            return
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        save_path = filedialog.asksaveasfilename(title="Save Mismatch Report", defaultextension=".xlsx",
                                                  initialfile=f"comparison_mismatch_report_{timestamp}.xlsx",
                                                  filetypes=[("Excel","*.xlsx")])
        if not save_path: return
        try:
            import os
            export_to_excel(self.df_result, save_path)
            self._set_status("Exported successfully", "#2E7D32")
            if messagebox.askyesno("Success", f"Report saved to:\n{save_path}\n\nDo you want to open it now?"):
                os.startfile(save_path)
        except Exception as e:
            messagebox.showerror("Export Error", str(e))


if __name__ == "__main__":
    root = tk.Tk()
    Application(root)
    root.mainloop()
