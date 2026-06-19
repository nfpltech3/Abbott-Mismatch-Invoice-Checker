import sys
import re

new_code = '''def perform_comparison(master_path: str, item_path: str, ext_path: str, status_callback=None) -> dict:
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
'''

with open(r"c:\projects\DOCS\Abbott Item Mismatch Checker\mismatch_checker.py", "r", encoding='utf-8') as f:
    content = f.read()

pattern = re.compile(r"def perform_comparison\(.*?def export_to_excel", re.DOTALL)
new_content = pattern.sub(new_code + "\n\ndef export_to_excel", content)

with open(r"c:\projects\DOCS\Abbott Item Mismatch Checker\mismatch_checker.py", "w", encoding='utf-8') as f:
    f.write(new_content)
print("Updated mismatch_checker.py")
