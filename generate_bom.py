from decimal import ROUND_UP
import psycopg2
import pandas as pd
from openpyxl import load_workbook
import sys
import os
import logging
import math
import argparse
import re
from pathlib import Path

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(levelname)s: %(message)s')
BASE_DIR = Path(__file__).resolve().parent

def get_bom_data(target_product):
    """
    Executes the recursive CTE to fetch BOM data for a given product.
    Database credentials should be set as environment variables.
    """
    DB_HOST = os.environ.get('DB_HOST', 'localhost')
    DB_PORT = os.environ.get('DB_PORT', '5432')
    DB_NAME = os.environ.get('DB_NAME', 'postgres')
    DB_USER = os.environ.get('DB_USER', 'postgres')
    DB_PASS = os.environ.get('DB_PASSWORD')
    DB_SSLMODE = os.environ.get('DB_SSLMODE')

    if not DB_PASS:
        logging.error("DB_PASSWORD is required when database mode is enabled; use --no-database for D&E-only generation.")
        sys.exit(1)


    query = """
    WITH RECURSIVE bom_tree AS (
        -- Anchor member: Start with the target product components
        SELECT 
            b.parent_assembly,
            a.product_type as parent_product_type,
            a.wood_type as parent_wood_type,
            a.sku_code as parent_sku_code,
            a.packaging_dimensions,
            a.product_dimensions,
            a.gross_weight,
            a.net_weight,  
            a.sap_code as parent_sap_code,
            a.plant as parent_plant,
            b.child_raw_material_code,
            b.child_sub_assembly,
            b.quantity,
            COALESCE(ca.stage, 'Raw Material') as child_stage,
            COALESCE(ca.sku_code, i.sap_code) as child_sku_code,
            COALESCE(ca.assembly_name, i.material_description) as child_name,
            COALESCE(ca.sap_code, i.sap_code) as child_sap_code,
            COALESCE(ca.plant, i.plant) as child_plant,
            COALESCE(i.uom, 'EA') as child_uom,
            1 as level
        FROM bom_structure b
        LEFT JOIN assembly_master a ON b.parent_assembly = a.assembly_name
        LEFT JOIN assembly_master ca ON b.child_sub_assembly = ca.assembly_name
        LEFT JOIN item_master i ON b.child_raw_material_code = i.component_code
        WHERE b.parent_assembly = %s

        UNION ALL

        -- Recursive member: Drill down to child sub-assemblies
        SELECT 
            b.parent_assembly,
            a.product_type as parent_product_type,
            a.wood_type as parent_wood_type,
            a.sku_code as parent_sku_code,
            a.packaging_dimensions,
            a.product_dimensions,
            a.gross_weight,
            a.net_weight,  
            a.sap_code as parent_sap_code,
            a.plant as parent_plant,
            b.child_raw_material_code,
            b.child_sub_assembly,
            (b.quantity * t.quantity) as quantity,
            COALESCE(ca.stage, 'Raw Material') as child_stage,
            COALESCE(ca.sku_code, i.sap_code) as child_sku_code,
            COALESCE(ca.assembly_name, i.material_description) as child_name,
            COALESCE(ca.sap_code, i.sap_code) as child_sap_code,
            COALESCE(ca.plant, i.plant) as child_plant,
            COALESCE(i.uom, 'EA') as child_uom,
            t.level + 1
        FROM bom_structure b
        INNER JOIN bom_tree t ON b.parent_assembly = t.child_sub_assembly
        LEFT JOIN assembly_master a ON b.parent_assembly = a.assembly_name
        LEFT JOIN assembly_master ca ON b.child_sub_assembly = ca.assembly_name
        LEFT JOIN item_master i ON b.child_raw_material_code = i.component_code
    )
    SELECT 
        parent_product_type,
        parent_wood_type,
        parent_sku_code,
        parent_assembly,
        child_sku_code,
        child_name,
        packaging_dimensions,
        product_dimensions,
        gross_weight,
        net_weight,
        parent_sap_code,
        child_sap_code,
        parent_plant,
        child_plant,
        quantity,
        child_uom,
        child_stage,
        COALESCE(child_raw_material_code, child_sub_assembly) as component_code
    FROM bom_tree;
    """

    try:
        db_config = {
            'host': DB_HOST,
            'port': DB_PORT,
            'dbname': DB_NAME,
            'user': DB_USER,
            'password': DB_PASS
        }
        if DB_SSLMODE:
            db_config['sslmode'] = DB_SSLMODE
        with psycopg2.connect(**db_config) as conn:
            df = pd.read_sql_query(query, conn, params=(target_product,))
            return df
    except psycopg2.OperationalError as e:
        logging.error("Failed to connect to the database. Please check your credentials.")
        logging.error(e)
        sys.exit(1)
    except Exception as e:
        logging.error(f"An error occurred while executing the query: {e}")
        sys.exit(1)

def clean_code(val):
    if pd.isna(val) or val is None:
        return ''
    try:
        f = float(val)
        if f.is_integer():
            return str(int(f))
    except (ValueError, TypeError):
        pass
    s = str(val).strip()
    if s.endswith('.0'): 
        s = s[:-2]
    return s

def has_component_code(val):
    """Return False for blank or placeholder values used instead of a material code."""
    return clean_code(val).strip().upper() not in {'', '-', '--', 'NA', 'N/A', 'NONE', 'NAN'}

def inject_to_excel(df, target_product, packaging_bom_file=None, packaging_layout_file=None, box_mode='single', dne_bom_file=None, woods=None, colors=None, dne_veneer_file=None, sku_prefix=None, product_type=None, dne_teak_file=None, dne_teak_veneer_file=None):
    """
    Injects BOM data into the Master_BOM_Template.xlsx preserving formatting.
    Optionally integrates aggregated data from a packaging BOM file and D&E BOM files (wood and/or veneer).
    """
    template_file = BASE_DIR / 'Master_BOM_Template.xlsx'
    output_file = f"{target_product}_Final_BOM.xlsx"
    
    # Auto-select wood/veneer variants if not explicitly provided
    if not woods:
        if dne_bom_file and not dne_veneer_file:
            woods = ["Sheesham Wood", "Teak Wood"]
        elif dne_veneer_file and not dne_bom_file:
            woods = ["Sheesham Veneer", "Teak Veneer"]
        else:
            woods = ["Sheesham Wood", "Teak Wood", "Sheesham Veneer", "Teak Veneer"]
    if not colors: colors = ["HB", "CB"]

    def load_packaging_layout(path):
        """Return ordered box metadata and factory part quantities keyed by box."""
        if not path:
            return []
        raw = pd.read_excel(path, sheet_name=0, header=None)
        header_idx = None
        for idx, row in raw.iterrows():
            values = {str(v).strip().lower() for v in row if pd.notna(v)}
            if any('box number' in v for v in values) and any(v == 'part code' or 'part code' in v for v in values):
                header_idx = idx
                break
        if header_idx is None:
            raise ValueError('Packaging layout must have Box Number and Part code columns.')
        frame = pd.read_excel(path, sheet_name=0, header=header_idx)
        cols = {str(c).strip().lower(): c for c in frame.columns}
        box_col = next((v for k, v in cols.items() if 'box number' in k), None)
        code_col = next((v for k, v in cols.items() if 'unique part code' in k or 'dwg' in k or 'sl' in k), None) or cols.get('part code') or next((v for k, v in cols.items() if 'part code' in k), None)
        qty_col = next((v for k, v in cols.items() if k == 'qty' or 'quantity' in k), None)
        length_col = next((v for k, v in cols.items() if 'box length' in k), None)
        width_col = next((v for k, v in cols.items() if 'box width' in k), None)
        height_col = next((v for k, v in cols.items() if 'box height' in k), None)
        weight_col = next((v for k, v in cols.items() if 'box weight' in k), None)
        boxes, by_name = [], {}
        active_box = None
        layout_group = None
        for _, row in frame.iterrows():
            label = row.get(box_col) if box_col else None
            if pd.notna(label):
                match = re.match(r'^\s*PKG\s*[- ]?\s*(\d+)', str(label), re.I)
                if not match:
                    active_box = None
                    layout_group = None
                    continue
                label = str(label).strip()
                layout_group = label
                active_box = by_name.get(label)
                if active_box is None:
                    active_box = {'label': label, 'parts': {}, 'part_codes': set(), 'dims': '', 'weight': None}
                    boxes.append(active_box)
                    by_name[label] = active_box
                dims = [row.get(c) if c else None for c in (length_col, width_col, height_col)]
                if all(pd.notna(v) for v in dims):
                    active_box['dims'] = 'X'.join(str(int(float(v))) if float(v).is_integer() else str(v) for v in dims)
                if weight_col and pd.notna(row.get(weight_col)):
                    active_box['weight'] = float(row[weight_col])
            code = clean_code(row.get(code_col)) if code_col else ''
            if layout_group and has_component_code(code):
                by_name[layout_group]['part_codes'].add(code)
            if active_box and has_component_code(code):
                qty = pd.to_numeric(row.get(qty_col), errors='coerce') if qty_col else 0
                if pd.notna(qty) and qty > 0:
                    active_box['parts'][code] = active_box['parts'].get(code, 0) + float(qty)
        if not boxes:
            raise ValueError('No PKG box groups were found in the layout Box Number column.')
        if not any(box['part_codes'] for box in boxes):
            raise ValueError('The packaging layout has PKG groups but no component part codes under them.')
        return boxes

    layout_boxes = load_packaging_layout(packaging_layout_file) if box_mode == 'multi' else []
    
    # Fallback function if D&E BOM fails to load properly
    def get_ws_extra_for_wood(w_var, box_codes=None): return []
    
    try:
        wb = load_workbook(template_file)
        sheet3_df = pd.read_excel(template_file, sheet_name='Sheet3')
        
        mat_dict = {}
        code_to_desc = {}
        code_to_uom = {}
        
        if 'Material description' in sheet3_df.columns and 'Material' in sheet3_df.columns:
            mat_dict = dict(zip(
                sheet3_df['Material description'].astype(str).str.strip(), 
                sheet3_df['Material'].apply(clean_code)
            ))
            code_to_desc = dict(zip(
                sheet3_df['Material'].apply(clean_code), 
                sheet3_df['Material description'].astype(str).str.strip()
            ))
            
        if 'Consumption UOM' in sheet3_df.columns and 'Material' in sheet3_df.columns:
            code_to_uom = dict(zip(
                sheet3_df['Material'].apply(clean_code), 
                sheet3_df['Consumption UOM'].astype(str).str.strip()
            ))
            
        # Process D&E BOM
        def parse_dne_bom(dne_path, selected_part_codes=None):
            def get_ws_extra_for_wood(w_var, box_codes=None):
                if '_ws_calculator' in locals():
                    return []
                return []
            source_dne_df = pd.DataFrame()
            ms_extra = []
            fs_extra = []
            ws_extra = []
            hardware_extra = []
            if dne_path and os.path.exists(dne_path):
                try:
                    # Scan first few rows to dynamically find the header row
                    raw_df = pd.read_excel(dne_path, header=None, nrows=10)
                    header_row_idx = 0
                    for idx, row in raw_df.iterrows():
                        normalized = {re.sub(r'[^A-Z0-9]', '', str(val).upper()) for val in row.values if isinstance(val, str)}
                        if any(val.startswith('SL') for val in normalized) and any('PARTNUMBER' in val or 'PARTCODE' in val for val in normalized):
                            header_row_idx = idx
                            break
                
                    logging.info(f"D&E BOM headers detected on row {header_row_idx}")
                    dne_df = pd.read_excel(dne_path, header=header_row_idx)
                    source_dne_df = dne_df.copy()
                
                    # Use flexible partial matching for columns
                    sl_col = next((c for c in dne_df.columns if re.sub(r'[^A-Z0-9]', '', str(c).upper()).startswith('SL')), None)
                    name_col = next((c for c in dne_df.columns if 'PART NAME' in str(c).upper() or 'NAME' in str(c).upper()), None)
                    num_col = next((c for c in dne_df.columns if 'NUMBER' in str(c).upper() or 'PART CODE' in str(c).upper() or 'PART NUMBER' in str(c).upper()), None)
                    qty_col = next((c for c in dne_df.columns if 'QTY' in str(c).upper() or 'QUANTITY' in str(c).upper()), None)
                    mat_col = next((c for c in dne_df.columns if 'MATERIAL' in str(c).upper()), None)
                    len_col = next((c for c in dne_df.columns if str(c).strip().upper() in ['L', 'LENGTH']), None)
                    wid_col = next((c for c in dne_df.columns if str(c).strip().upper() in ['W', 'WIDTH']), None)
                    ht_col = next((c for c in dne_df.columns if str(c).strip().upper() in ['T', 'THICKNESS', 'HT', 'HEIGHT']), None)
                    # Prefer the detailed material/size description over a generic
                    # DESCRIPTION column, which can contain unrelated text.
                    desc_col = next((c for c in dne_df.columns if 'MATERIAL DESCRIPTION' in str(c).upper()), None)
                    if desc_col is None:
                        desc_col = next((c for c in dne_df.columns if 'DESCRIPTION' in str(c).upper() or 'DESC' in str(c).upper()), None)

                    # Keep assembly/header rows (blank SL.NO.) and only the
                    # selected package's SL.NO. / factory-level rows before running BOM formulas.
                    if selected_part_codes and sl_col:
                        selected = {str(code).strip().upper() for code in selected_part_codes if str(code).strip()}
                        assembly_prefixes = {re.match(r'^(\d+)', c).group(1) for c in selected if re.match(r'^(\d+)', c)}
                        keep_mask = []
                        current_asm = None
                        for val in dne_df[sl_col]:
                            s = str(val).strip().upper()
                            if not s or s in ['NAN', 'NONE']:
                                keep_mask.append(True)
                                continue
                            if re.fullmatch(r'\d+', s):
                                current_asm = s
                                keep_mask.append(s in selected)
                                continue
                            m_num = re.match(r'^(\d+)[A-Z]', s)
                            if m_num:
                                current_asm = m_num.group(1)
                                keep_mask.append(s in selected)
                                continue
                            if re.fullmatch(r'[A-Z]{2}', s):
                                keep_mask.append(current_asm in assembly_prefixes)
                                continue
                            keep_mask.append(s in selected)
                        dne_df = dne_df[keep_mask].copy()
                
                    if sl_col and name_col and num_col and qty_col:
                        def is_double_alpha(val):
                            return bool(re.match(r'^[a-zA-Z]{2}$', str(val).strip()))
                        def is_single_alpha(val):
                            # Hardware routing is limited to a single alphabetic SL value;
                            # numbered-letter rows such as 1A are not hardware.
                            return bool(re.fullmatch(r'[a-zA-Z]', str(val).strip()))
                    
                        hardware_extra = []
                    
                        # --- Double-alpha rows: route to MS (Metal Shop) ---
                        filtered_dne = dne_df[dne_df[sl_col].apply(is_double_alpha)]
                        logging.info(f"Found {len(filtered_dne)} double-alpha rows in D&E BOM")
                    
                        for _, row in filtered_dne.iterrows():
                            p_raw_name = str(row[name_col]).strip() if pd.notnull(row[name_col]) else ''
                            p_num = clean_code(row[num_col])
                            p_qty = pd.to_numeric(row[qty_col], errors='coerce')
                            if pd.isna(p_qty): p_qty = 0
                        
                            if p_qty > 0 and p_num:
                                item_data = {'code': p_num, 'qty': p_qty, 'dne_name': p_raw_name, 'part_code': p_num}
                                ms_extra.append(item_data)
                            
                        # --- Single-alpha rows: route to Hardware SFG ---
                        single_dne = dne_df[dne_df[sl_col].apply(is_single_alpha)]
                        logging.info(f"Found {len(single_dne)} single-alpha rows in D&E BOM")
                    
                        for _, row in single_dne.iterrows():
                            p_raw_name = str(row[name_col]).strip() if pd.notnull(row[name_col]) else ''
                            p_num = clean_code(row[num_col])
                            p_qty = pd.to_numeric(row[qty_col], errors='coerce')
                            if pd.isna(p_qty): p_qty = 0
                        
                            if p_qty > 0 and p_num:
                                item_data = {'code': p_num, 'qty': p_qty, 'dne_name': p_raw_name, 'part_code': p_num}
                                hardware_extra.append(item_data)
                    
                        # --- SQFT calculation: scan ALL rows for wood materials ---
                        total_sqft = 0.0
                        total_topcoat_sqft = 0.0
                        if mat_col and ((len_col and wid_col and ht_col) or desc_col):
                            fs_source_rows = dne_df
                            for _, row in fs_source_rows.iterrows():
                                if sl_col and is_double_alpha(row[sl_col]):
                                    continue
                                p_mat = str(row[mat_col]).strip().lower()
                                p_name = str(row[name_col]).strip().lower() if name_col and pd.notnull(row[name_col]) else ''
                                valid_keywords = ['sheesham', 'seesham', 'sheeshsam', 'solid wood', 'solidwood', 'teak', 'sv', 'fv', 'tv', 'bv', 'raw ply', 'face veneer', 'balancer veneer', 'ply','mdf']
                                fs_exclude_keywords = [] # Add finishing-specific exclusions here if needed
                            
                                has_valid = any(k in p_mat for k in valid_keywords)
                                is_valid_solid_wood = ('solid wood' in p_mat) and ('beading' in p_name) and ('biscuit' not in p_name)
                            
                                if (has_valid or is_valid_solid_wood) and not any(k in p_mat for k in fs_exclude_keywords):
                                    p_len = pd.to_numeric(row[len_col], errors='coerce') if len_col else None
                                    p_wid = pd.to_numeric(row[wid_col], errors='coerce') if wid_col else None
                                    p_ht = pd.to_numeric(row[ht_col], errors='coerce') if ht_col else None
                                    if (pd.isna(p_len) or pd.isna(p_wid) or pd.isna(p_ht)) and desc_col and pd.notna(row.get(desc_col)):
                                        dim_text = str(row[desc_col]).replace(',', '')
                                        m_dim = re.search(
                                            r'(?<![\d.])(?:Ø\s*)?(\d+(?:\.\d+)?)\s*(?:mm|cm|inches|inch|in)?\s*[xX×*]\s*'
                                            r'(?:Ø\s*)?(\d+(?:\.\d+)?)\s*(?:mm|cm|inches|inch|in)?\s*[xX×*]\s*'
                                            r'(?:Ø\s*)?(\d+(?:\.\d+)?)(?![\d.])',
                                            dim_text,
                                            re.IGNORECASE
                                        )
                                        if m_dim:
                                            d1, d2, d3 = float(m_dim.group(1)), float(m_dim.group(2)), float(m_dim.group(3))
                                            p_len, p_wid, p_ht = d1, d2, d3
                                    p_qty = pd.to_numeric(row[qty_col], errors='coerce')
                                    if pd.notna(p_len) and pd.notna(p_wid) and pd.notna(p_ht) and pd.notna(p_qty) and p_qty > 0:
                                        sqft = (((p_len * p_wid + p_wid * p_ht + p_ht * p_len) * 2) / (304.8 ** 2)) * p_qty
                                        total_sqft += sqft

                                        import re as _re
                                        mat_tokens = [t.strip().lower() for t in _re.split(r'[+(),]', p_mat)]
                                        bv_count = sum(1 for t in mat_tokens if t in ['bv', 'balancer', 'balancer veneer', 'balanced veneer', 'balancing veneer', 'bal veneer', 'teak veneer'])

                                    
                                        if bv_count == 0:
                                            topcoat_sqft_part = (((p_len * p_wid) + (p_wid * p_ht) + (p_ht * p_len)) * 2) / (304.8 ** 2) * p_qty
                                        elif bv_count == 1:
                                            topcoat_sqft_part = ((p_len * p_wid) + ((p_wid * p_ht) + (p_ht * p_len)) * 2) / (304.8 ** 2) * p_qty
                                        else: # bv_count >= 2
                                            topcoat_sqft_part = (((p_wid * p_ht) + (p_ht * p_len)) * 2) / (304.8 ** 2) * p_qty
                                        
                                        total_topcoat_sqft += topcoat_sqft_part

                        logging.info(f"Total wood sqft: {total_sqft:.4f}, Topcoat sqft: {total_topcoat_sqft:.4f}")

                        if total_sqft > 0:  
                            fs_extra.extend([
                                {'code': '3007014268', 'qty': round(total_sqft * 0.020,3)},
                                {'code': '3004000040', 'qty': round(total_sqft * 0.020,3)},
                                {'code': '3007014269', 'qty': round(total_topcoat_sqft * 0.040,3)},
                                {'code': '3007014270', 'qty': round(total_sqft / 38.46,3)},
                                {'code': '7007000019', 'qty': math.ceil(total_sqft * 0.091)},
                                {'code': '3004000128', 'qty': math.ceil(total_sqft * 0.091)},
                                {'code': '7000000162', 'qty': round(total_sqft * 0.0303, 3)}
                            ])
                    
                        # --- Cutlist Master CFT Calculation for Wood Shop (WS) ---
                        revised_cutlist = BASE_DIR / 'MY Revised cutlist.xlsx'
                        fallback_cutlist = BASE_DIR / 'cutlist_master.xlsx'
                        cutlist_file = revised_cutlist if revised_cutlist.exists() else fallback_cutlist
                        if cutlist_file.exists():
                            try:
                                xl_cut = pd.ExcelFile(cutlist_file)
                                sheesham_code_map = {}
                                teak_code_map = {}
                            
                                if 'Sheesham Material codes' in xl_cut.sheet_names:
                                    s_sh = pd.read_excel(xl_cut, sheet_name='Sheesham Material codes')
                                    for _, c_row in s_sh.iloc[6:, :].iterrows():
                                        c_concat = str(c_row.iloc[0]).strip()
                                        c_code = clean_code(c_row.iloc[4])
                                        if c_concat and c_code: sheesham_code_map[c_concat] = c_code

                                if 'Teak material codes' in xl_cut.sheet_names:
                                    s_tk = pd.read_excel(xl_cut, sheet_name='Teak material codes')
                                    for _, c_row in s_tk.iloc[0:, :].iterrows():
                                        c_concat = str(c_row.iloc[3]).strip()
                                        c_code = clean_code(c_row.iloc[6])
                                        c_key = re.sub(r'\s+', '', c_concat).replace('″', '"').lower()
                                        if c_concat and c_code: teak_code_map[c_key] = c_code

                                def format_len(val):
                                    if isinstance(val, (int, float)):
                                        if float(val).is_integer():
                                            return str(int(float(val)))
                                    return str(val)

                                def get_sheesham_input_length_ft(L):
                                    val = (L + 30) / 304.8
                                    stock_lengths = [1.5, 2.0, 2.5, 3.0, 3.5, 4.0, 4.5, 5.0, 5.5, 6.0, 6.5, 7.0, 7.5]
                                    upper_bounds = [1.25, 1.75, 2.25, 2.75, 3.25, 3.75, 4.25, 4.75, 5.25, 5.75, 6.25, 6.75, 7.25]
                                    for stock_length, upper_bound in zip(stock_lengths, upper_bounds):
                                        if val <= upper_bound and (stock_length != stock_lengths[0] or val < upper_bound):
                                            return stock_length
                                    # Do not silently substitute a 7.5 ft code for a
                                    # part outside the final Sheesham cutlist bracket.
                                    return None

                                def get_sheesham_input_thickness_inch(T):
                                    if not pd.notna(T) or T <= 0: return 'RM not available'
                                    if T <= 16: return '1"'
                                    elif 16 < T <= 18: return '10 soot'
                                    elif T <= 25: return '1.5"'
                                    elif T <= 38: return '2"'
                                    elif T <= 50: return '1.5"'
                                    elif T <= 75: return '2"'
                                    return 'RM not available'

                                def calc_sheesham_cft(L, W, T, QTY):
                                    in_L = get_sheesham_input_length_ft(L)
                                    in_T = get_sheesham_input_thickness_inch(T)
                                    if in_L is None or in_T == 'RM not available':
                                        return '', 0.0
                                    concat = f'{in_T}-{format_len(in_L)}'
                                    code = sheesham_code_map.get(concat, '')
                                
                                    yield_w = 0.78
                                    yt_map = {12: 0.472, 13: 0.512, 14: 0.551, 15: 0.591, 16: 0.63, 18: 0.566, 25: 0.656, 36: 0.709, 45: 0.896, 50: 0.656, 60: 0.709, 70: 0.709}
                                    if T in yt_map:
                                        yield_t = yt_map[T]
                                    else:
                                        # For thicknesses absent from the yield table, use the
                                        # yield for the mapped Sheesham input stock thickness.
                                        yield_t = {
                                            '1"': 0.63,
                                            '10 soot': 0.566,
                                            '1.5"': 0.656,
                                            '2"': 0.709,
                                        }.get(in_T, 0.656)
                                    yield_l = (L / 304.8) / in_L
                                
                                    mult = get_wood_thickness_multiplier(T, in_T, 'sheesham')
                                    
                                    sec_yield = 1.0 if mult == 1 else 0.93
                                    yield_final = yield_w * yield_t * yield_l * sec_yield
                                
                                    if mult == 1:
                                        cft = (L * W * T * QTY * mult) / ((304.8 ** 3) * yield_final)
                                    else:
                                        width_factor = 38.5 if in_T == '2"' else 25.0
                                        cft = (L * T * width_factor * mult * QTY) / ((304.8 ** 3) * yield_final)
                                    return code, cft

                                def get_teak_input_length_ft(L):
                                    val = (L + 30) / 304.8
                                    stock_lengths = [1.5, 1.75, 2.0, 2.25, 2.5, 2.75, 3.0, 3.25, 3.5, 3.75, 4.0, 4.25, 4.5, 4.75, 5.0, 5.25, 5.5, 5.75, 6.0, 6.25, 6.5, 6.75, 7.0, 7.25, 7.5]
                                    upper_bounds = [1.35, 1.6, 1.85, 2.1, 2.35, 2.6, 2.85, 3.1, 3.35, 3.6, 3.85, 4.1, 4.35, 4.6, 4.85, 5.1, 5.35, 5.6, 5.85, 6.1, 6.35, 6.6, 6.85, 7.1, 7.6]
                                    for stock_length, upper_bound in zip(stock_lengths, upper_bounds):
                                        if val <= upper_bound and (stock_length != stock_lengths[0] or val < upper_bound):
                                            return stock_length
                                    # Do not silently substitute a 7.5 ft code for a
                                    # part outside the final Teak cutlist bracket.
                                    return None

                                def get_wood_thickness_multiplier(T, in_T, wood_type):
                                    # Preserve the lapping rules used by the cutlist,
                                    # but make the transition explicit for each species.
                                    lapping_starts_at = 38 if wood_type == 'sheesham' else 40
                                    if T <= lapping_starts_at or in_T not in ['1.5"', '2"']:
                                        return 1.0
                                    divisor = 25.0 if in_T == '1.5"' else 36.0
                                    return (T + 5.0) / divisor

                                def get_teak_input_thickness_inch(T):
                                    if not pd.notna(T) or T <= 0: return 'RM not available'
                                    if T <= 16: return '1"'
                                    # The Teak material-code table maps 18 mm parts
                                    # to 1-inch stock; "10 soot" is a Sheesham key
                                    # and has no matching Teak material code.
                                    elif 16 < T <= 18: return '1"'
                                    elif T <= 25: return '1.5"'
                                    elif T <= 40: return '2"'
                                    elif T <= 50: return '1.5"'
                                    elif T <= 75: return '2"'
                                    return 'RM not available'

                                def calc_teak_cft(L, W, T, QTY):
                                    in_L = get_teak_input_length_ft(L)
                                    in_T = get_teak_input_thickness_inch(T)
                                    if in_L is None or in_T == 'RM not available':
                                        return '', 0.0
                                    concat = f'{format_len(in_L)}-{in_T}'
                                    concat_key = re.sub(r'\s+', '', concat).replace('″', '"').lower()
                                    code = teak_code_map.get(concat_key, '')
                                
                                    yield_w = 0.73
                                    yt_map = {12: 0.472, 13: 0.512, 14: 0.551, 15: 0.591, 16: 0.63, 18: 0.709, 25: 0.656, 36: 0.709, 45: 0.656, 50: 0.656, 60: 0.656, 70: 0.709}
                                    if T in yt_map:
                                        yield_t = yt_map[T]
                                    else:
                                        # For thicknesses absent from the yield table, use the
                                        # yield for the mapped Teak input stock thickness.
                                        yield_t = {
                                            '1"': 0.63,
                                            '10 soot': 0.709,
                                            '1.5"': 0.656,
                                            '2"': 0.709,
                                        }.get(in_T, 0.656)
                                    yield_l = (L / 304.8) / in_L
                                
                                    mult = get_wood_thickness_multiplier(T, in_T, 'teak')
                                    
                                    sec_yield = 1.0 if mult == 1 else 0.94
                                    yield_final = yield_w * yield_t * yield_l * sec_yield
                                
                                    if mult == 1:
                                        cft = (L * W * T * QTY * mult) / ((304.8 ** 3) * yield_final)
                                    else:
                                        width_factor = 38.5 if in_T == '2"' else 25.0
                                        cft = (L * T * width_factor * mult * QTY) / ((304.8 ** 3) * yield_final)
                                    return code, cft

                                def get_ws_extra_for_wood(w_var, box_codes=None):
                                    ws_items = []
                                    total_glue_kg = 0.0
                                    total_aquence_glue = 0.0
                                    total_aquence_hardener = 0.0
                                    eb_totals = {
                                        'sheesham_18': 0.0, 'sheesham_25': 0.0,
                                        'teak_18': 0.0, 'teak_25': 0.0,
                                        'plpb_18': 0.0, 'plpb_25': 0.0
                                    }
                                    if dne_path and os.path.exists(dne_path) and mat_col and num_col and qty_col:
                                        is_teak_variant = 'teak' in str(w_var).lower()
                                    
                                        other_exclusions = [
                                            'beech',
                                            'packaging',
                                            'pkg',
                                            'box',
                                            'carton',
                                            'biscuit', 'dowel',
                                            'mdf', 'hdf', 'particle', 'plpb', 'osl', 'bsl'
                                        ]
                                    
                                        sheesham_frames_table = {
                                            '3007013993': (1.5, 3.0, 1.0),
                                            '3007013994': (1.5, 4.0, 1.0),
                                            '3007013995': (2.0, 3.0, 1.0),
                                            '3007013996': (2.0, 4.0, 1.0),
                                            '3007013997': (2.5, 3.0, 1.0),
                                            '3007013998': (2.5, 4.0, 1.0),
                                            '3007013999': (3.0, 3.0, 1.0),
                                            '3007014000': (3.0, 4.0, 1.0),
                                            '3007014001': (1.5, 3.0, 1.5),
                                            '3007014002': (1.5, 4.0, 1.5),
                                            '3007014003': (2.0, 3.0, 1.5),
                                            '3007014004': (2.0, 4.0, 1.5),
                                            '3007014005': (2.5, 3.0, 1.5),
                                            '3007014006': (2.5, 4.0, 1.5),
                                            '3007014007': (3.0, 3.0, 1.5),
                                            '3007014008': (3.0, 4.0, 1.5),
                                        }
                                    
                                        ply_veneer_keywords = ['ply', 'plywood', 'veneer', 'board', 'sv', 'bv', 'laminated']
                                    
                                        # D&E workbooks use both EB_L1 and EB-L1 (and may
                                        # include spaces), so match after removing separators.
                                        def find_eb_column(edge, side):
                                            expected = f'EB{edge}{side}'
                                            return next((
                                                c for c in dne_df.columns
                                                if re.sub(r'[^A-Z0-9]', '', str(c).upper()) == expected
                                            ), None)

                                        eb_l1_col = find_eb_column('L', '1')
                                        eb_w1_col = find_eb_column('W', '1')
                                        eb_l2_col = find_eb_column('L', '2')
                                        eb_w2_col = find_eb_column('W', '2')
                                        logging.info(
                                            "Detected D&E edge banding columns: %s",
                                            [c for c in (eb_l1_col, eb_l2_col, eb_w1_col, eb_w2_col) if c is not None],
                                        )

                                        def is_eb_marked(value):
                                            if pd.isna(value):
                                                return False
                                            if isinstance(value, (int, float)):
                                                return value != 0
                                            return str(value).strip().lower() in {'1', '1.0', 'yes', 'y', 'true', 'x', '✓'}
                                    
                                        source_rows = dne_df
                                        if box_codes:
                                            source_rows = dne_df[dne_df[num_col].apply(clean_code).isin({clean_code(code) for code in box_codes})]
                                        for _, r in source_rows.iterrows():
                                            p_mat = str(r[mat_col]).strip().lower() if mat_col and pd.notnull(r[mat_col]) else ''
                                            p_name = str(r[name_col]).strip().lower() if name_col and pd.notnull(r[name_col]) else ''
                                            p_material_desc = str(r[desc_col]).strip().lower() if desc_col and pd.notnull(r[desc_col]) else ''
                                            combined_text = f"{p_mat} {p_material_desc} {p_name}"
                                            # Material consumption is determined only by D&E MATERIAL.
                                            # Part names such as "Head Board" must not imply plywood.
                                            material_class_text = re.sub(r'[^a-z0-9]+', ' ', p_mat).strip()
                                            material_detail_candidates = [p_mat, p_material_desc, p_name]
                                            material_detail_text = max(
                                                [p_mat],
                                                key=lambda value: len(re.findall(
                                                    r'\b(?:fv|bv|sv|v|veneer|mdf|rmdf|ply|plywood|plpb|'
                                                    r'hdf|particle|osl|bsl|board)\b',
                                                    re.sub(r'[^a-z0-9]+', ' ', value),
                                                )),
                                            )
                                            is_wood_material = bool(re.search(
                                                r'\b(?:sheesham|sheeshsam|seesham|teak|solid\s*wood|solidwood|wood)\b',
                                                material_class_text,
                                            ))
                                            is_ws_material_row = bool(re.search(
                                                r'\b(?:sheesham|sheeshsam|seesham|teak|solid\s*wood|'
                                                r'veneer|raw\s*ply|plywood|ply|raw\s*mdf|r?mdf|'
                                                r'hdf|plpb|particle(?:\s*board)?|osl|bsl|board|'
                                                r'sv|fv|bv|v)\b',
                                                material_class_text,
                                            ))

                                            # Beechwood biscuits are supplied components. Preserve
                                            # their D&E part number and quantity directly in Wood Shop.
                                            if 'biscuit' in combined_text and re.search(r'\bbeech\s*wood\b', material_class_text):
                                                biscuit_code = clean_code(r[num_col]) if num_col else ''
                                                biscuit_qty = pd.to_numeric(r[qty_col], errors='coerce') if qty_col else None
                                                if biscuit_code and pd.notna(biscuit_qty) and biscuit_qty > 0:
                                                    biscuit_name = str(r[name_col]).strip() if name_col and pd.notna(r[name_col]) else ''
                                                    ws_items.append({
                                                        'code': biscuit_code,
                                                        'qty': biscuit_qty,
                                                        'dne_name': biscuit_name,
                                                    })
                                                continue

                                            if sl_col and is_double_alpha(r[sl_col]) and not is_ws_material_row:
                                                continue

                                            # Single-letter rows are usually hardware, but D&E files can
                                            # use them for solid wood, veneer, MDF, and plywood parts.
                                            # Keep all recognized Wood Shop material rows eligible.
                                            if sl_col and is_single_alpha(r[sl_col]) and not is_ws_material_row:
                                                continue
                                        
                                            if 'biscuit' in combined_text or 'dowel' in combined_text:
                                                continue
                                        
                                            p_len = pd.to_numeric(r[len_col], errors='coerce') if len_col else None
                                            p_wid = pd.to_numeric(r[wid_col], errors='coerce') if wid_col else None
                                            p_ht = pd.to_numeric(r[ht_col], errors='coerce') if ht_col else None
                                            if (pd.isna(p_len) or pd.isna(p_wid) or pd.isna(p_ht)) and desc_col and pd.notna(r.get(desc_col)):
                                                dim_text = str(r[desc_col]).replace(',', '')
                                                m_dim = re.search(
                                                    r'(?<![\d.])(?:Ø\s*)?(\d+(?:\.\d+)?)\s*(?:mm|cm|inches|inch|in)?\s*[xX×*]\s*'
                                                    r'(?:Ø\s*)?(\d+(?:\.\d+)?)\s*(?:mm|cm|inches|inch|in)?\s*[xX×*]\s*'
                                                    r'(?:Ø\s*)?(\d+(?:\.\d+)?)(?![\d.])',
                                                    dim_text,
                                                    re.IGNORECASE
                                                )
                                                if m_dim:
                                                    d1, d2, d3 = float(m_dim.group(1)), float(m_dim.group(2)), float(m_dim.group(3))
                                                    p_len, p_wid, p_ht = d1, d2, d3
                                            p_qty = pd.to_numeric(r[qty_col], errors='coerce') if qty_col else None

                                            p_qty = pd.to_numeric(r[qty_col], errors='coerce') if qty_col else None
                                        
                                            if pd.notna(p_len) and pd.notna(p_wid) and pd.notna(p_qty) and p_qty > 0:
                                                # Edge Banding calculation per row
                                                row_eb_len = 0.0
                                                if eb_l1_col and eb_l1_col in r and is_eb_marked(r[eb_l1_col]):
                                                    row_eb_len += (p_len + 20)
                                                if eb_l2_col and eb_l2_col in r and is_eb_marked(r[eb_l2_col]):
                                                    row_eb_len += (p_len + 20)
                                                if eb_w1_col and eb_w1_col in r and is_eb_marked(r[eb_w1_col]):
                                                    row_eb_len += (p_wid + 20)
                                                if eb_w2_col and eb_w2_col in r and is_eb_marked(r[eb_w2_col]):
                                                    row_eb_len += (p_wid + 20)
                                            
                                                manual_eb_col = next((c for c in dne_df.columns if str(c).strip().upper() == 'MANUAL EB'), None)
                                                manual_eb_rem_col = next((c for c in dne_df.columns if str(c).strip().upper() == 'MANUAL EB REMARKS'), None)
                                            
                                                if manual_eb_col and manual_eb_col in r and pd.to_numeric(r[manual_eb_col], errors='coerce') == 1:
                                                    import re as _re
                                                    rem = str(r.get(manual_eb_rem_col, '')) if manual_eb_rem_col else ''
                                                    nums = _re.findall(r'(\d+(?:\.\d+)?)\s*mm', rem, _re.IGNORECASE)
                                                    if not nums:
                                                        all_nums = _re.findall(r'\b(\d+(?:\.\d+)?)\b', rem)
                                                        nums = [n for n in all_nums if float(n) > 10]
                                                    for n in nums:
                                                        row_eb_len += (float(n) + 20)
                                            
                                                if row_eb_len > 0:
                                                    total_row_eb_mm = row_eb_len * p_qty
                                                    is_25 = (pd.notna(p_ht) and p_ht == 25) or '25' in p_mat

                                                    # Veneer edge banding must not be emitted as wood EB.
                                                    is_particle_board = bool(re.search(
                                                        r'\b(?:plpb|particle(?:\s*board)?)\b',
                                                        material_class_text,
                                                    ))
                                                    is_laminated_particle_board = (
                                                        is_particle_board
                                                        and bool(re.search(r'\b(?:laminated|lamination|lam)\b', material_class_text))
                                                    )
                                                    is_veneer_only = bool(re.search(
                                                        r'\b(?:veneer|sv|fv|bv|tv|face\s*veneer|balancer\s*veneer)\b',
                                                        material_class_text,
                                                    )) and not is_wood_material and not is_particle_board
                                                    if is_veneer_only:
                                                        pass
                                                    elif is_laminated_particle_board:
                                                        if is_25: eb_totals['plpb_25'] += total_row_eb_mm
                                                        else: eb_totals['plpb_18'] += total_row_eb_mm
                                                    elif is_particle_board:
                                                        pass
                                                    elif is_teak_variant or 'teak' in p_mat:
                                                        if is_25: eb_totals['teak_25'] += total_row_eb_mm
                                                        else: eb_totals['teak_18'] += total_row_eb_mm
                                                    else:
                                                        if is_25: eb_totals['sheesham_25'] += total_row_eb_mm
                                                        else: eb_totals['sheesham_18'] += total_row_eb_mm

                                            if pd.notna(p_len) and pd.notna(p_wid) and pd.notna(p_ht) and pd.notna(p_qty) and p_qty > 0:
                                                # Process board and veneer requirements independently
                                                # from the wood CFT, so mixed wood/veneer parts contribute
                                                # both material requirements to Wood Shop.
                                                has_engineered_board = bool(re.search(
                                                    r'\b(?:raw\s*ply|plywood|ply|plpb|mdf|rmdf|'
                                                    r'raw\s*mdf|hdf|particle|osl|bsl|board)\b',
                                                    material_class_text,
                                                ))
                                                has_veneer_material = bool(re.search(
                                                    r'\b(?:sv|fv|bv|v|veneer|face\s*veneer|'
                                                    r'balancer\s*veneer|bal\s*veneer)\b',
                                                    material_class_text,
                                                ))
                                                has_board_or_veneer = has_engineered_board or has_veneer_material
                                                if has_board_or_veneer:
                                                    area_ft2_raw = ((p_len * p_wid) / (304.8 ** 2)) * p_qty
                                                
                                                    # 1. Plywood / Board Material Code and FT2 (Yield: 0.85)
                                                    board_code = None
                                                    if re.search(r'\b(?:osl|bsl)\b', material_class_text):
                                                        board_code = '2007009012'
                                                    elif re.search(r'\b(?:plpb|particle)\b', material_class_text):
                                                        board_code = '2007009013'
                                                    elif re.search(r'\b(?:raw\s*mdf|r?mdf)\b', material_class_text):
                                                        board_code = '3002100170'
                                                    elif p_ht == 25 or '25' in p_mat:
                                                        board_code = '3007010775'
                                                    else:
                                                        board_code = '3003000009'
                                                
                                                    # A wood part with veneer needs veneer materials and
                                                    # the wood CFT; do not add an assumed board core unless
                                                    # the D&E material explicitly identifies engineered board.
                                                    if board_code and (has_engineered_board or not is_wood_material):
                                                        board_ft2 = area_ft2_raw / 0.85
                                                        if board_ft2 > 0:
                                                            ws_items.append({'code': board_code, 'qty': board_ft2})
                                                
                                                    # 2. Veneer checks: count occurrences in MATERIAL description
                                                    import re as _re
                                                    veneer_token_text = re.sub(r'[^a-z0-9]+', ' ', material_detail_text.lower()).strip()
                                                    # Count FV/SV and BV as standalone material tokens so
                                                    # combinations such as "FV+MDF+BV" count both layers.
                                                    sv_count = len(_re.findall(
                                                        r'(?<![a-z0-9])(?:v|sv|fv|face\s*veneer|'
                                                        r'sesam(?:a)?\s*veneer|sheesham\s*veneer)(?![a-z0-9])',
                                                        veneer_token_text,
                                                    ))
                                                    bv_count = len(_re.findall(
                                                        r'(?<![a-z0-9])(?:bv|balancer(?:\s*veneer)?|'
                                                        r'balanced\s*veneer|balancing\s*veneer|bal\s*veneer|'
                                                        r'teak\s*veneer)(?![a-z0-9])',
                                                        veneer_token_text,
                                                    ))
                                                
                                                    # Handle generic 'veneer' keyword (e.g. 'V+PLY+BV')
                                                    if sv_count == 0 and bv_count == 0 and 'veneer' in material_detail_text:
                                                        sv_count = 1  # treat generic veneer as face veneer
                                                
                                                    has_any_veneer = (sv_count + bv_count) > 0 or ('veneer' in material_detail_text)
                                                
                                                    # Face Veneer M2 (Yield: 0.72) — multiply by SV count
                                                    if sv_count > 0:
                                                        face_m2 = ((area_ft2_raw / 10.764) / 0.72) * sv_count
                                                        if face_m2 > 0:
                                                            face_veneer_code = '3000001194' if is_teak_variant else '3000000795'
                                                            ws_items.append({'code': face_veneer_code, 'qty': face_m2})
                                                
                                                    # Balancer Veneer M2 (Yield: 0.85) — multiply by BV count
                                                    if bv_count > 0:
                                                        balancer_m2 = ((area_ft2_raw / 10.764) / 0.85) * bv_count
                                                        if balancer_m2 > 0:
                                                            ws_items.append({'code': '3007014063', 'qty': balancer_m2})
                                                
                                                    # 3. Urea Formaldehyde Glue (3001000958): ONLY when veneer is present in MATERIAL
                                                    total_veneer_layers = sv_count + bv_count
                                                    if has_any_veneer and total_veneer_layers > 0:
                                                        glue_kg = ((area_ft2_raw * total_veneer_layers) * 20) / 1000.0
                                                        total_glue_kg += glue_kg
                                                
                                                    if not is_wood_material:
                                                        continue
                                                is_solid_wood = any(sw in p_mat for sw in ['solidwood', 'solid wood', 'sold wood', 'seeshamwood', 'sheeshamwood'])

                                                # Check if part is a Sheesham Frame
                                                part_num_code = clean_code(r.get(num_col)) if num_col else ''
                                                is_frame = ('frame' in combined_text) or (part_num_code in sheesham_frames_table)
                                                frame_code = (
                                                    part_num_code
                                                    if part_num_code in sheesham_frames_table
                                                    else clean_code(r.get('SKU PART CODE', ''))
                                                )
                                            
                                                if not is_teak_variant and is_frame and frame_code in sheesham_frames_table:
                                                    f_code = frame_code
                                                    f_l_ft, f_w_in, f_t_in = sheesham_frames_table[f_code]
                                                    f_l_mm = f_l_ft * 304.8
                                                
                                                    # Check how many pieces fit in 1 frame bar
                                                    pieces_per_frame = max(1, int(f_l_mm // p_len)) if (p_len and p_len > 0) else 1
                                                    needed_frames = math.ceil(p_qty / pieces_per_frame) if (p_qty and p_qty > 0) else 1
                                                
                                                    # Formula: needed_frames * (L_ft * W_in * T_in) / 144
                                                    frame_cft = needed_frames * (f_l_ft * f_w_in * f_t_in) / 144.0
                                                    if frame_cft > 0:
                                                        ws_items.append({'code': f_code, 'qty': frame_cft})
                                                        z_val = float(p_ht) + 4.0 if pd.notna(p_ht) else (f_t_in * 25.4) + 4.0
                                                        aa_val = z_val / 100.0
                                                        ab_val = ((frame_cft * 304.8) * z_val * aa_val) / (304.8 ** 2)
                                                        ac_val = ab_val * 40.0
                                                        total_aquence_glue += (0.90 * ac_val) / 1000.0
                                                        total_aquence_hardener += (0.10 * ac_val) / 1000.0
                                                    continue

                                                # Must be Sheesham wood, Teak wood, or solid wood small beading.
                                                is_teak_wood = 'teak' in combined_text
                                                is_sheesham_wood = (
                                                    'sheesham' in combined_text
                                                    or 'sheeshsam' in combined_text
                                                    or 'seesham' in combined_text
                                                    or is_solid_wood
                                                    or (is_wood_material and not is_teak_variant)
                                                    or not p_mat
                                                    or p_mat in ['nan', 'none']
                                                )
                                                is_wood_part = is_teak_wood or is_sheesham_wood or is_solid_wood
                                                is_variant_teak_wood = is_teak_variant and is_wood_part

                                                # Check other exclusions only after identifying valid
                                                # wood parts, so Teak variant routing does not convert
                                                # veneer or hardware rows into teak stock.
                                                if any(ex in combined_text for ex in other_exclusions):
                                                    continue

                                                if is_variant_teak_wood or is_teak_wood:
                                                    code, cft = calc_teak_cft(p_len, p_wid, p_ht, p_qty)
                                                    if not code:
                                                        logging.warning(
                                                            "No Teak cutlist stock code for D&E part %s (L=%s, T=%s); skipping the original part-code fallback",
                                                            clean_code(r.get(num_col)), p_len, p_ht,
                                                        )
                                                    if code and cft > 0:
                                                        ws_items.append({'code': code, 'qty': cft})
                                                        z_val = float(p_ht) + 4.0
                                                        aa_val = z_val / (75.0 if (is_variant_teak_wood or is_teak_wood) else 100.0)
                                                        ab_val = ((cft * 304.8) * z_val * aa_val) / (304.8 ** 2)
                                                        ac_val = ab_val * 40.0
                                                        total_aquence_glue += (0.90 * ac_val) / 1000.0
                                                        total_aquence_hardener += (0.10 * ac_val) / 1000.0
                                                elif is_sheesham_wood:
                                                    code, cft = calc_sheesham_cft(p_len, p_wid, p_ht, p_qty)
                                                    if not code:
                                                        logging.warning(
                                                            "No Sheesham cutlist stock code for D&E part %s (L=%s, T=%s); skipping the original part-code fallback",
                                                            clean_code(r.get(num_col)), p_len, p_ht,
                                                        )
                                                    if code and cft > 0:
                                                        ws_items.append({'code': code, 'qty': cft})
                                                        z_val = float(p_ht) + 4.0
                                                        aa_val = z_val / (75.0 if is_variant_teak_wood else 100.0)
                                                        ab_val = ((cft * 304.8) * z_val * aa_val) / (304.8 ** 2)
                                                        ac_val = ab_val * 40.0
                                                        total_aquence_glue += (0.90 * ac_val) / 1000.0
                                                        total_aquence_hardener += (0.10 * ac_val) / 1000.0
                                    
                                    # Edge Banding components
                                    total_eb_m = 0.0
                                    eb_map = {
                                        'sheesham_18': ('2007038852', 'Sheesham EB 22MM - 0.9MM In-House'),
                                        'sheesham_25': ('2007038853', 'Sheesham EB 29MM - 0.9MM In-House'),
                                        'teak_18': ('2007038854', 'Teak EB 22MM - 0.9MM In-House'),
                                        'teak_25': ('2007038855', 'Teak EB 29MM - 0.9MM In-House'),
                                        'plpb_18': ('3000000598', 'EB 22MMX1MM_PUMIC GREY, plpb eb code'),
                                        'plpb_25': ('3000000598', 'EB 22MMX1MM_PUMIC GREY, plpb eb code')
                                    }
                                
                                    for key, (code, name) in eb_map.items():
                                        meters = eb_totals[key] / 1000.0
                                        if meters > 0:
                                            ws_items.append({'code': code, 'qty': meters, 'dne_name': name, 'uom': 'M'})
                                            total_eb_m += meters
                                    if total_eb_m > 0:
                                        eva_glue_kg = (total_eb_m * 8) / 1000.0
                                        ws_items.append({'code': '3002100070', 'qty': eva_glue_kg})

                                    if total_glue_kg > 0:
                                        ws_items.append({'code': '3001000958', 'qty': total_glue_kg})
                                    if total_aquence_glue > 0:
                                        ws_items.append({'code': '3007010210', 'qty': round(total_aquence_glue, 3)})
                                    if total_aquence_hardener > 0:
                                        ws_items.append({'code': '3007010211', 'qty': round(total_aquence_hardener, 3)})
                                    return aggregate_extras(ws_items)

                            except Exception as e:
                                logging.error(f"Failed to process Cutlist Master CFT: {e}")
                                    
                        logging.info(f"Processed D&E BOM: {len(ms_extra)} items for MS, {len(fs_extra)} items for FS (total sqft: {total_sqft:.4f})")
                    else:
                        logging.warning("Could not auto-detect necessary columns in D&E BOM.")
                except Exception as e:
                    logging.error(f"Failed to process D&E BOM: {e}")
            
                # Aggregate: unique component codes with summed quantities, then lookup desc/uom from Sheet3
                def aggregate_extras(extras):
                    agg = {}
                    dne_names = {}
                    dne_uoms = {}
                    for item in extras:
                        code = clean_code(item['code'])
                        if not code:
                            continue
                        if code in agg:
                            agg[code] += item['qty']
                        else:
                            agg[code] = item['qty']
                            if 'dne_name' in item:
                                dne_names[code] = item['dne_name']
                            if 'uom' in item:
                                dne_uoms[code] = item['uom']
                    result = []
                    for code, qty in agg.items():
                        # XLOOKUP description and UOM from Sheet3, fallback to manual dne_name / uom
                        desc = code_to_desc.get(code, '')
                        if not desc or str(desc).strip() in ['', 'nan']:
                            desc = dne_names.get(code, 'NA')
                        if not desc or str(desc).strip() in ['', 'nan']:
                            desc = 'NA'
                        
                        uom = code_to_uom.get(code, '')
                        if not uom or str(uom).strip() in ['', 'nan']:
                            uom = dne_uoms.get(code, 'NA')
                        if not uom or str(uom).strip() in ['', 'nan']:
                            uom = 'NA'
                        
                        result.append({
                            'code': code,
                            'qty': round(qty, 3) if isinstance(qty, float) else qty,
                            'desc': desc,
                            'uom': uom,
                            'part_codes': sorted({clean_code(item.get('part_code')) for item in extras
                                                  if clean_code(item['code']) == code and item.get('part_code')})
                        })
                    return result
            
                ms_extra = aggregate_extras(ms_extra)
                fs_extra = aggregate_extras(fs_extra)
                hardware_extra = aggregate_extras(hardware_extra)
                logging.info(f"After aggregation: {len(ms_extra)} unique MS items, {len(fs_extra)} unique FS items, {len(hardware_extra)} Hardware items")
            return {"get_ws": get_ws_extra_for_wood, "ms": ms_extra, "fs": fs_extra, "hw": hardware_extra}
        wood_dne = parse_dne_bom(dne_bom_file)
        veneer_dne = parse_dne_bom(dne_veneer_file)
        teak_dne = parse_dne_bom(dne_teak_file) if dne_teak_file else wood_dne
        teak_veneer_dne = parse_dne_bom(dne_teak_veneer_file) if dne_teak_veneer_file else veneer_dne

        def get_dne_src(w):
            w_low = str(w).lower()
            if 'teak' in w_low and 'veneer' in w_low:
                return teak_veneer_dne
            if 'veneer' in w_low:
                return veneer_dne
            if 'teak' in w_low:
                return teak_dne
            return wood_dne

        box_dne_cache = {}
        def get_box_dne_src(w, box_codes, box_index, box_parts=None):
            if not box_codes:
                return {'get_ws': lambda _: [], 'ms': [], 'fs': [], 'hw': get_dne_src(w)['hw'] if box_index == 1 else []}
            w_low = str(w).lower()
            if 'veneer' in w_low:
                source_path = dne_teak_veneer_file if 'teak' in w_low else dne_veneer_file
            else:
                source_path = dne_teak_file if 'teak' in w_low else dne_bom_file
            if not source_path:
                logging.warning("No matching %s D&E workbook uploaded for %s; skipping its box calculations.",
                                'veneer' if 'veneer' in w_low else 'wood', w)
                return {'get_ws': lambda _: [], 'ms': [], 'fs': [],
                        'hw': get_dne_src(w)['hw'] if box_index == 1 else []}
            key = (source_path, box_index, tuple(sorted(box_codes)))
            if key not in box_dne_cache:
                parsed_box = parse_dne_bom(source_path, selected_part_codes=box_codes)
                parsed_box['hw'] = get_dne_src(w)['hw'] if box_index == 1 else []
                if box_parts:
                    parsed_box['ms'] = [
                        {**item, 'qty': round(float(box_parts[item['code']]), 3)}
                        if item['code'] in box_parts else item
                        for item in parsed_box['ms']
                    ]
                box_dne_cache[key] = parsed_box
            return box_dne_cache[key]
        for s_name in wb.sheetnames:
            if s_name != 'Sheet3':
                ws = wb[s_name]
                if ws.max_row > 1:
                    ws.delete_rows(2, ws.max_row)
                    
        # Create Hardware SFG sheet by copying MS SFG template
        if 'MS SFG' in wb.sheetnames:
            hw_sheet = wb.copy_worksheet(wb['MS SFG'])
            hw_sheet.title = 'Hardware SFG'
                    
    except FileNotFoundError:
        logging.error(f"Template file '{template_file}' not found in the current directory.")
        sys.exit(1)
    except Exception as e:
        logging.error(f"Failed to read template file: {e}")
        sys.exit(1)
        
    def get_mat_code(desc):
        code = mat_dict.get(str(desc).strip())
        return clean_code(code) if pd.notna(code) else ''
        
    def get_wood_code(w):
        w_low = str(w).strip().lower()
        if 'sheesham' in w_low and 'veneer' in w_low: return 'SV'
        if 'teak' in w_low and 'veneer' in w_low: return 'TV'
        if 'sheesham' in w_low: return 'SW'
        if 'teak' in w_low: return 'TW'
        return ''

    def get_variant_desc(base, w, c=None):
        w_code = get_wood_code(w) or w
        c_code = str(c).strip().upper() if c else ''
        if any(tok in str(base) for tok in [' SW', ' SV', ' TW', ' TV', '_SW', '_SV', '_TW', '_TV']):
            res = str(base)
            for tok in ['SW', 'SV', 'TW', 'TV']:
                res = re.sub(rf'(?<![A-Za-z0-9]){tok}(?![A-Za-z0-9])', w_code, res)
            if c_code:
                if re.search(r'(?<![A-Za-z0-9])(HB|CB)(?![A-Za-z0-9])', res):
                    res = re.sub(r'(?<![A-Za-z0-9])(HB|CB)(?![A-Za-z0-9])', c_code, res)
                else:
                    res += f"-{c_code}"
            else:
                res = re.sub(r'[-_\s]*(?<![A-Za-z0-9])(HB|CB)(?![A-Za-z0-9])', '', res).strip()
            return res
        res = base
        if w_code: res += f"_{w_code}"
        if c_code: res += f"_{c_code}"
        return res

    def get_sku_code(base_sku, w, c=None):
        if not base_sku:
            return ''
        w_code = get_wood_code(w)
        c_code = str(c).strip().upper() if c else ''
        wood_suffix = f"{w_code}{w_code}" if w_code in {'SW', 'TW'} else w_code
        return f"{base_sku}{wood_suffix}{c_code}"

    def box_variant_desc(base, box_index, box_count):
        if box_count <= 1:
            return base
        return f"{base}-B-{box_index}-{box_count}"

    def box_variant_sku(parent_sku, box_index, box_count):
        if box_count <= 1:
            return parent_sku
        return f"{parent_sku}-B-{box_index}-{box_count}"

    # Resolve Product Type (user input takes priority, then DB)
    resolved_prod_type = product_type if product_type else (str(df['parent_product_type'].iloc[0]) if (not df.empty and 'parent_product_type' in df.columns and pd.notna(df['parent_product_type'].iloc[0])) else '')
    if 'Summary' in wb.sheetnames:
        ws = wb['Summary']
        base_sku = clean_code(sku_prefix) if sku_prefix else (clean_code(df['parent_sku_code'].iloc[0]) if (not df.empty and 'parent_sku_code' in df.columns and pd.notna(df['parent_sku_code'].iloc[0])) else '')
        pkg_dims, gross_wt, net_wt = '', '', ''
        sap_package_by_box = {}
        if packaging_bom_file and os.path.exists(packaging_bom_file):
            try:
                sap_pkg_df = pd.read_excel(packaging_bom_file, sheet_name=0)
                g_col = next((c for c in sap_pkg_df.columns if 'gross' in str(c).lower()), None)
                n_col = next((c for c in sap_pkg_df.columns if 'net' in str(c).lower()), None)
                l_col = next((c for c in sap_pkg_df.columns if 'length' in str(c).lower()), None)
                w_col = next((c for c in sap_pkg_df.columns if 'width' in str(c).lower()), None)
                h_col = next((c for c in sap_pkg_df.columns if 'height' in str(c).lower()), None)
                u_col = next((c for c in sap_pkg_df.columns if 'unit of dimension' in str(c).lower()), None)
                desc_col = next((c for c in sap_pkg_df.columns if 'sap description' in str(c).lower()), None)
                for _, pkg_row in sap_pkg_df.iterrows():
                    desc = str(pkg_row[desc_col]).strip() if desc_col and pd.notna(pkg_row[desc_col]) else ''
                    box_match = re.search(r'-B-(\d+)-(\d+)\s*$', desc, re.I)
                    if not box_match:
                        continue
                    box_index = int(box_match.group(1))
                    dims = ''
                    if l_col and w_col and h_col and all(pd.notna(pkg_row[c]) for c in (l_col, w_col, h_col)):
                        unit_str = str(pkg_row[u_col]).strip().lower() if u_col and pd.notna(pkg_row[u_col]) else 'mm'
                        mult = 1000.0 if unit_str in ['mtr', 'm', 'meter', 'meters'] else (10.0 if unit_str == 'cm' else 1.0)
                        dims = 'X'.join(str(int(round(float(pkg_row[c]) * mult))) for c in (l_col, w_col, h_col))
                    sap_package_by_box[box_index] = {
                        'dims': dims,
                        'gross': float(pkg_row[g_col]) if g_col and pd.notna(pkg_row[g_col]) else '',
                        'net': float(pkg_row[n_col]) if n_col and pd.notna(pkg_row[n_col]) else '',
                    }
                if sap_package_by_box:
                    first_package = sap_package_by_box.get(1, next(iter(sap_package_by_box.values())))
                    pkg_dims, gross_wt, net_wt = first_package['dims'], first_package['gross'], first_package['net']
            except Exception as e:
                logging.warning(f"Could not read SAP PACKAGES from {packaging_bom_file}: {e}")
        for w in woods:
            for c in colors:
                base_variant = get_variant_desc(target_product, w, c)
                boxes = layout_boxes or [{'label': '', 'parts': {}, 'dims': pkg_dims, 'weight': gross_wt}]
                count = len(boxes)
                for box_index, box in enumerate(boxes, 1):
                    package_meta = sap_package_by_box.get(box_index, {})
                    variant_name = box_variant_desc(base_variant, box_index, count)
                    parent_sku_code = get_sku_code(base_sku, w, c)
                    child_sku_code = box_variant_sku(parent_sku_code, box_index, count)
                    summary_row = [
                        'SW', resolved_prod_type or 'FG', w, parent_sku_code, base_variant, float(len(base_variant)),
                        child_sku_code, variant_name, float(len(variant_name)),
                        package_meta.get('dims') or box.get('dims') or pkg_dims, '',
                        package_meta.get('gross') or box.get('weight') or gross_wt,
                        package_meta.get('net') or net_wt, '', '', 'MTN3'
                    ]
                    ws.append(summary_row)

    # Helper function to append standard shop rows
    def append_shop_rows(sheet_name, stage_filter, prev_suffix=None, suffix="", extra_components=None):
        if extra_components is None: extra_components = []
        if sheet_name not in wb.sheetnames:
            return
            
        ws = wb[sheet_name]
        prod_type_prefix = f"{stage_filter}_" if stage_filter else ""
        
        for w in woods:
          for box_index, box in enumerate(layout_boxes or [{'part_codes': set()}], 1):
            box_count = len(layout_boxes) if layout_boxes else 1
            box_codes = box.get('part_codes', set())
            parent_base = get_variant_desc(target_product, w) + suffix
            parent_desc = box_variant_desc(parent_base, box_index, box_count)
            
            # Add special first row if required (for MS and FS)
            if prev_suffix is not None:
                comp_desc = box_variant_desc(get_variant_desc(target_product, w) + prev_suffix, box_index, box_count)
                first_row = [
                    f"{prod_type_prefix}{resolved_prod_type}" if resolved_prod_type else '',
                    get_mat_code(parent_desc), # Look up Material Code from Sheet3
                    parent_desc, # Material description
                    len(parent_desc),
                    'MTN3', # Plant
                    'N', # Base UOM
                    1, # Base Qty
                    1, # Alternate BOM
                    '', # Component Code
                    comp_desc, # Component Material description
                    1, # Component Quantity
                    'N', # UOM
                    'MTN3', # Final Consumption Plant
                    'MTN3'  # Product Owning Plant
                ]
                ws.append(first_row)
                
            # Add the actual components for this stage
            stage_df = df[df['child_stage'] == stage_filter] if (not df.empty and 'child_stage' in df.columns) else pd.DataFrame()
            if box_count > 1 and 'component_code' in stage_df.columns:
                stage_df = stage_df.iloc[0:0]
            for _, row in stage_df.iterrows():
                if not has_component_code(row['component_code']):
                    continue
                child_name = str(row['child_name']) if pd.notnull(row['child_name']) else ''
                p_code = clean_code(row['component_code'])
                p_desc = code_to_desc.get(p_code, child_name)
                if not p_desc or str(p_desc).strip() in ['', 'nan']: p_desc = 'NA'
                p_uom = code_to_uom.get(p_code, row['child_uom'])
                if not p_uom or str(p_uom).strip() in ['', 'nan']: p_uom = 'NA'
                shop_row = [
                    f"{prod_type_prefix}{row['parent_product_type']}",
                    get_mat_code(parent_desc), # material code from Sheet3
                    parent_desc, # Material description
                    len(parent_desc),
                    'MTN3', # Plant
                    'N', # Base UOM
                    1, # Base Qty
                    1, # Alternate BOM
                    p_code,
                    p_desc,
                    round(float(row['quantity']), 3) if pd.notna(row['quantity']) and isinstance(row['quantity'], (int, float)) else row['quantity'],
                    p_uom,
                    'MTN3', # Final Consumption Plant
                    'MTN3' # Product Owning Plant
                ]
                ws.append(shop_row)
            
            # Append extra components from D&E BOM
            dne_src = get_box_dne_src(w, box_codes, box_index, box.get('parts')) if box_count > 1 else get_dne_src(w)
            if stage_filter == 'WS':
                current_extra = dne_src['get_ws'](w)
            elif stage_filter == 'MS':
                current_extra = dne_src['ms']
            elif stage_filter == 'HW':
                current_extra = dne_src['hw'] if box_index == 1 else []
            else:
                current_extra = extra_components
            for ext in current_extra:

                p_code = clean_code(ext['code'])
                if not has_component_code(p_code):
                    continue
                p_qty = round(float(ext['qty']), 3) if isinstance(ext['qty'], (int, float)) else ext['qty']
                p_desc = ext.get('desc') or code_to_desc.get(p_code, '')
                if not p_desc or str(p_desc).strip() in ['', 'nan']: p_desc = 'NA'
                p_uom = ext.get('uom') or code_to_uom.get(p_code, '')
                if not p_uom or str(p_uom).strip() in ['', 'nan']: p_uom = 'NA'
                shop_row = [
                    f"{prod_type_prefix}{resolved_prod_type}" if resolved_prod_type else '',
                    get_mat_code(parent_desc), # Material Code
                    parent_desc, # Material description
                    len(parent_desc),
                    'MTN3', 'N', 1, 1,
                    p_code, # Component Code
                    p_desc, # Component Material description
                    p_qty, # Component Quantity
                    p_uom, # UOM
                    'MTN3', 'MTN3'
                ]
                ws.append(shop_row)

            # Add a blank row between tables
            ws.append([])
  
    # FS has to iterate over woods AND colors
    def append_fs_rows():
        sheet_name = 'FS SFG'
        if sheet_name not in wb.sheetnames:
            return
        ws = wb[sheet_name]
        prod_type_prefix = "FS_"
        
        for w in woods:
            for c in colors:
              for box_index, box in enumerate(layout_boxes or [{'part_codes': set()}], 1):
                box_count = len(layout_boxes) if layout_boxes else 1
                box_codes = box.get('part_codes', set())
                parent_base = get_variant_desc(target_product, w, c) + "_FS"
                parent_desc = box_variant_desc(parent_base, box_index, box_count)
                comp_desc = box_variant_desc(get_variant_desc(target_product, w) + "_MS", box_index, box_count)
                
                first_row = [
                    f"{prod_type_prefix}{resolved_prod_type}" if resolved_prod_type else '',
                    get_mat_code(parent_desc),
                    parent_desc,
                    len(parent_desc),
                    'MTN3', 'N', 1, 1, '', comp_desc, 1, 'N', 'MTN3', 'MTN3'
                ]
                ws.append(first_row)
                
                stage_df = df[df['child_stage'] == 'FS'] if (not df.empty and 'child_stage' in df.columns) else pd.DataFrame()
                if box_count > 1 and 'component_code' in stage_df.columns:
                    stage_df = stage_df.iloc[0:0]
                for _, row in stage_df.iterrows():
                    if not has_component_code(row['component_code']):
                        continue
                    child_name = str(row['child_name']) if pd.notnull(row['child_name']) else ''
                    p_code = clean_code(row['component_code'])
                    p_desc = code_to_desc.get(p_code, child_name)
                    if not p_desc or str(p_desc).strip() in ['', 'nan']: p_desc = 'NA'
                    p_uom = code_to_uom.get(p_code, row['child_uom'])
                    if not p_uom or str(p_uom).strip() in ['', 'nan']: p_uom = 'NA'
                    shop_row = [
                        f"{prod_type_prefix}{row['parent_product_type']}",
                        get_mat_code(parent_desc),
                        parent_desc,
                        len(parent_desc),
                        'MTN3', 'N', 1, 1,
                        p_code,
                        p_desc,
                        round(float(row['quantity']), 3) if pd.notna(row['quantity']) and isinstance(row['quantity'], (int, float)) else row['quantity'],
                        p_uom,
                        'MTN3', 'MTN3'
                    ]
                    ws.append(shop_row)
                    
                # Append extra components for FS from D&E BOM
                dne_src = get_box_dne_src(w, box_codes, box_index, box.get('parts')) if box_count > 1 else get_dne_src(w)
                is_cb_color = 'cb' in str(c).lower()
                for ext in dne_src['fs']:
                    p_code = clean_code(ext['code'])
                    if not has_component_code(p_code):
                        continue
                    if is_cb_color and p_code == '3007014270':
                        p_code = '3007014271'
                    p_qty = round(float(ext['qty']), 3) if isinstance(ext['qty'], (int, float)) else ext['qty']
                    p_desc = code_to_desc.get(p_code, '') if is_cb_color and p_code == '3007014271' else (ext.get('desc') or code_to_desc.get(p_code, ''))
                    if not p_desc or str(p_desc).strip() in ['', 'nan']: p_desc = 'NA'
                    p_uom = ext.get('uom') or code_to_uom.get(p_code, '')
                    if not p_uom or str(p_uom).strip() in ['', 'nan']: p_uom = 'NA'
                    shop_row = [
                        f"{prod_type_prefix}{resolved_prod_type}" if resolved_prod_type else '',
                        get_mat_code(parent_desc), # Material Code
                        parent_desc, # Material description
                        len(parent_desc),
                        'MTN3', 'N', 1, 1,
                        p_code, # Component Code
                        p_desc, # Component Material description
                        p_qty, # Component Quantity
                        p_uom, # UOM
                        'MTN3', 'MTN3'
                    ]
                    ws.append(shop_row)

                ws.append([])
                
    # Child BOM has different columns and loops over woods and colors
    def append_child_bom_rows():
        if 'Child BOM' not in wb.sheetnames:
            return
        ws = wb['Child BOM']
        
        pkg_by_code = {}
        sap_child_by_parent = {}
        sap_child_by_box = {}
        if packaging_bom_file and os.path.exists(packaging_bom_file):
            try:
                xl_source = pd.ExcelFile(packaging_bom_file)
                child_sheet = next((s for s in xl_source.sheet_names if 'child bom' in s.lower() or 'in-house box' in s.lower() or 'in house box' in s.lower()), None)
                if child_sheet:
                    sap_child = pd.read_excel(xl_source, sheet_name=child_sheet)
                    parent_col = next((c for c in sap_child.columns if 'bom description' in str(c).lower()), None) or next((c for c in sap_child.columns if 'material description' in str(c).lower()), None) or next((c for c in sap_child.columns if 'sku name' in str(c).lower()), None)
                    component_col = next((c for c in sap_child.columns if 'component code' in str(c).lower() or 'material code' in str(c).lower()), None)
                    component_desc_col = next((c for c in sap_child.columns if 'component material description' in str(c).lower() or 'material description' in str(c).lower()), None)
                    component_qty_col = next((c for c in sap_child.columns if 'component quantity' in str(c).lower()), None)
                    component_uom_col = next((c for c in sap_child.columns if str(c).strip().lower() in {'uom', 'base unit of measure'}), None)
                    if parent_col and component_col and component_qty_col:
                        active_box_number = None
                        for _, row in sap_child.iterrows():
                            parent = str(row[parent_col]).strip() if pd.notna(row[parent_col]) else ''
                            box_match = re.search(r'-B-(\d+)-(\d+)\s*$', parent, re.I)
                            if box_match:
                                active_box_number = int(box_match.group(1))
                            elif re.search(r'\b(?:PKG|BOX)\s*[- ]?(\d+)', parent, re.I):
                                active_box_number = int(re.search(r'\b(?:PKG|BOX)\s*[- ]?(\d+)', parent, re.I).group(1))
                            if active_box_number is None:
                                continue
                            code = clean_code(row[component_col])
                            qty = pd.to_numeric(row[component_qty_col], errors='coerce')
                            if not has_component_code(code) or pd.isna(qty) or qty <= 0:
                                continue
                            sap_child_by_parent.setdefault(parent, []).append({
                                'code': code, 'qty': float(qty),
                                'desc': str(row[component_desc_col]).strip() if component_desc_col and pd.notna(row[component_desc_col]) else '',
                                'uom': str(row[component_uom_col]).strip() if component_uom_col and pd.notna(row[component_uom_col]) else ''
                            })
                            sap_child_by_box.setdefault((active_box_number, len(layout_boxes)), []).append(sap_child_by_parent[parent][-1])
            except Exception as exc:
                logging.warning(f"Could not read box-specific Child BOM rows: {exc}")
        pkg_meta = {}
        if packaging_bom_file and os.path.exists(packaging_bom_file):
            try:
                xl_pkg = pd.ExcelFile(packaging_bom_file)
                pkg_sheet = next((s for s in xl_pkg.sheet_names if 'in-house' in s.lower() or 'in house' in s.lower() or 'pkg sap bom' in s.lower()), None)
                if pkg_sheet is None:
                    pkg_sheet = xl_pkg.sheet_names[1] if len(xl_pkg.sheet_names) >= 2 else xl_pkg.sheet_names[0]
                pkg_df = pd.read_excel(xl_pkg, sheet_name=pkg_sheet)
                code_col = next((col for col in pkg_df.columns if 'material code' in str(col).lower()), None)
                if not code_col:
                    code_col = next((col for col in pkg_df.columns if ('code' in str(col).lower() and 'product' not in str(col).lower()) or 'material' in str(col).lower() or 'component' in str(col).lower()), None)
                qty_col = next((col for col in pkg_df.columns if 'qty' in str(col).lower() or 'quantity' in str(col).lower()), None)
                desc_col = next((col for col in pkg_df.columns if 'description' in str(col).lower() and 'bom' not in str(col).lower()), None)
                uom_col = next((col for col in pkg_df.columns if 'uom' in str(col).lower() or 'unit of measure' in str(col).lower()), None)
                if code_col and qty_col:
                    pkg_df[code_col] = pkg_df[code_col].apply(clean_code)
                    pkg_df[qty_col] = pd.to_numeric(pkg_df[qty_col], errors='coerce').fillna(0)
                    for _, row in pkg_df.iterrows():
                        code = clean_code(row[code_col])
                        if not has_component_code(code) or row[qty_col] <= 0:
                            continue
                        meta = pkg_meta.setdefault(code, {'desc': '', 'uom': '', 'qty': 0})
                        meta['qty'] += float(row[qty_col])
                        if desc_col and pd.notna(row.get(desc_col)): meta['desc'] = str(row[desc_col]).strip()
                        if uom_col and pd.notna(row.get(uom_col)): meta['uom'] = str(row[uom_col]).strip()
            except Exception as exc:
                logging.warning(f"Could not prepare packaging components: {exc}")

        def package_codes_for_box(box):
            if not layout_boxes:
                return dict(pkg_meta)
            mapped = {}
            for layout_code, qty in box['parts'].items():
                if layout_code in pkg_meta:
                    mapped[layout_code] = qty
            return mapped

        def box_packaging_rows(parent_desc, box, box_index, box_count):
            if box_count > 1:
                exact = sap_child_by_parent.get(parent_desc)
                if exact:
                    return exact
                matching_box = sap_child_by_box.get((box_index, box_count))
                if matching_box:
                    return matching_box
                candidates = [rows for parent, rows in sap_child_by_parent.items()
                              if re.search(rf'-B-{box_index}-\d+$', parent)]
                if candidates:
                    return candidates[0]
            return [{'code': code, 'qty': qty, **pkg_meta.get(code, {})}
                    for code, qty in package_codes_for_box(box).items()]

        for w in woods:
            for c in colors:
                base_parent_desc = get_variant_desc(target_product, w, c)
                boxes = layout_boxes or [{'label': '', 'parts': {}, 'dims': '', 'weight': None}]
                box_count = len(boxes)
                for box_index, box in enumerate(boxes, 1):
                    parent_desc = box_variant_desc(base_parent_desc, box_index, box_count)
                    comp_desc = parent_desc + '_FS'
                    first_row = [
                        get_mat_code(parent_desc), # Material Code
                        parent_desc, # Material Description
                        'MTN3', # Plant
                        'N', # Base UOM
                        1, # Base Qty
                        1, # Alternate BOM
                        '', # Component Code
                        comp_desc, # Component Material description
                        1, # Component Quantity
                        'N' # UOM
                    ]
                    ws.append(first_row)

                    if packaging_bom_file and os.path.exists(packaging_bom_file):
                        try:
                            for package_row in box_packaging_rows(parent_desc, box, box_index, box_count):
                                p_code = package_row['code']
                                p_qty = package_row['qty']
                                meta = package_row
                                if not has_component_code(p_code):
                                    continue
                                p_qty = round(float(p_qty), 3)
                                if p_code.endswith('0453') or '0453' in p_code:
                                    p_qty = round(p_qty * 0.0206, 3)
                                if p_qty > 0 and p_code:
                                    p_desc = code_to_desc.get(p_code, '') or meta.get('desc', '')
                                    if not p_desc or str(p_desc).strip() in ['', 'nan', 'None']: p_desc = 'NA'
                                    p_uom = code_to_uom.get(p_code, '') or meta.get('uom', '')
                                    if not p_uom or str(p_uom).strip() in ['', 'nan', 'None']: p_uom = 'NA'
                                    
                                shop_row = [
                                    '', # Material Code (Leave blank for packaging components)
                                    parent_desc, # Material Description
                                    'MTN3', # Plant
                                    'N', # Base UOM
                                    1, # Base Qty
                                    1, # Alternate BOM
                                    p_code, # Component Code
                                    p_desc, # Component Material description
                                    p_qty, # Component Quantity
                                    p_uom # UOM
                                ]
                                ws.append(shop_row)
                        except Exception as e:
                            logging.error(f"Failed to process packaging BOM: {e}")

                    ws.append([])

    # Wood Shop (WS)
    append_shop_rows('WS SFG', 'WS', suffix='_WS')
    
    # Machine Shop (MS)
    append_shop_rows('MS SFG', 'MS', prev_suffix='_WS', suffix='_MS')
    
    # Finishing Shop (FS)
    append_fs_rows()
    
    # Hardware SFG (HW)
    append_shop_rows('Hardware SFG', 'HW', prev_suffix=None, suffix='_HW')
    
    # Child BOM (Raw Material)
    append_child_bom_rows()

    try:
        wb.save(output_file)
        logging.info(f"Successfully generated BOM report: {output_file}")
    except Exception as e:
        logging.error(f"Failed to save the output file '{output_file}': {e}")
        sys.exit(1)

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate BOM from Database")
    parser.add_argument("target_prod", help="The target product name")
    parser.add_argument("--pkg", dest="pkg_file", help="Optional packaging BOM excel file")
    parser.add_argument("--packaging-layout", dest="packaging_layout_file", help="Packaging layout workbook for multibox BOM generation")
    parser.add_argument("--box-mode", choices=["single", "multi"], default="single", help="Generate a single-box or multibox BOM")
    parser.add_argument("--dne", "--dne-wood", dest="dne_file", help="Optional D&E BOM excel file for Sheesham Wood (SW, and TW if --dne-teak omitted)")
    parser.add_argument("--dne-teak", dest="dne_teak_file", help="Optional separate D&E BOM excel file for Teak Wood (TW)")
    parser.add_argument("--dne-veneer", dest="dne_veneer_file", help="Optional D&E BOM excel file for Sheesham Veneer (SV, and TV if --dne-teak-veneer omitted)")
    parser.add_argument("--dne-teak-veneer", dest="dne_teak_veneer_file", help="Optional separate D&E BOM excel file for Teak Veneer (TV)")
    parser.add_argument("--woods", help="Comma-separated list of wood variants (auto-selected based on D&E BOMs if omitted)")
    parser.add_argument("--colors", help="Comma-separated list of color variants (default: HB,CB)")
    parser.add_argument("--sku", dest="sku_prefix", help="Optional SKU prefix; Wood variants append SW or TW twice before the color suffix")
    parser.add_argument("--product-type", dest="product_type", help="Product type to write in the generated BOM")
    parser.add_argument("--no-database", action="store_true", help="Generate from the supplied D&E workbooks without querying PostgreSQL")
    
    args = parser.parse_args()
    
    target_prod = args.target_prod
    pkg_file = args.pkg_file
    dne_file = args.dne_file
    dne_teak_file = args.dne_teak_file
    dne_veneer_file = args.dne_veneer_file
    dne_teak_veneer_file = args.dne_teak_veneer_file
    
    if args.woods:
        woods = [w.strip() for w in args.woods.split(',')]
    elif any([dne_file, dne_teak_file, dne_veneer_file, dne_teak_veneer_file]):
        woods = []
        if dne_file: woods.append("Sheesham Wood")
        if dne_teak_file or dne_file: woods.append("Teak Wood")
        if dne_veneer_file: woods.append("Sheesham Veneer")
        if dne_teak_veneer_file or dne_veneer_file: woods.append("Teak Veneer")
    else:
        woods = ["Sheesham Wood", "Teak Wood", "Sheesham Veneer", "Teak Veneer"]
    colors = [c.strip() for c in args.colors.split(',')] if args.colors else ["HB", "CB"]
    colors_st=[c.strip() for c in args.colors.spilt(',')] if args.colors else ["HB", "CB"]
    
    sku_prefix = args.sku_prefix
    if not sku_prefix:
        has_wood = any('wood' in w.lower() for w in woods)
        prompt_variant = "Sheesham Wood Honey Brown" if has_wood else "Sheesham Veneer Honey Brown"
        sample_code = "WSBSTVANAYASWSWHB" if has_wood else "WSBSTVANAYASVHB"
        entered_sku = input(f"Enter SKU Code for {prompt_variant} (e.g. {sample_code}): ").strip()
        if entered_sku:
            for suffix in ["SWSWHB", "SWSWCB", "TWTWHB", "TWTWCB", "SWHB", "SWCB", "TWHB", "TWCB", "SVHB", "SVCB", "TVHB", "TVCB"]:
                if entered_sku.upper().endswith(suffix):
                    entered_sku = entered_sku[:-len(suffix)]
                    break
            sku_prefix = entered_sku
        entered_name = input(f"Enter SKU Name for {prompt_variant} (leave blank to use '{target_prod}'): ").strip()
        display_name = entered_name if entered_name else target_prod
        entered_prod_type = args.product_type or input("Enter Product Type (e.g. Dining Table, leave blank to use DB): ").strip()
    else:
        display_name = target_prod
        entered_prod_type = args.product_type or ''

    logging.info(f"Generating BOM for: {target_prod}")
    if args.no_database:
        logging.info("Database disabled: using the supplied D&E BOMs and cutlist only")
    if pkg_file:
        logging.info(f"Will also append aggregated packaging components from: {pkg_file}")
    if dne_file:
        logging.info(f"Will process Wood D&E BOM logic from: {dne_file}")
    if dne_veneer_file:
        logging.info(f"Will process Veneer D&E BOM logic from: {dne_veneer_file}")
    if woods:
        logging.info(f"Wood variants: {woods}")
    if colors:
        logging.info(f"Color variants: {colors}")
        
    bom_df = pd.DataFrame() if args.no_database else get_bom_data(target_prod)
    if bom_df.empty:
        logging.warning(f"No BOM data found for product '{target_prod}'. Generating empty structure.")
        
    if args.box_mode == 'multi' and not args.packaging_layout_file:
        parser.error('--packaging-layout is required when --box-mode multi is selected')
    inject_to_excel(bom_df, display_name, packaging_bom_file=pkg_file, packaging_layout_file=args.packaging_layout_file, box_mode=args.box_mode, dne_bom_file=dne_file, woods=woods, colors=colors, dne_veneer_file=dne_veneer_file, sku_prefix=sku_prefix, product_type=entered_prod_type, dne_teak_file=dne_teak_file, dne_teak_veneer_file=dne_teak_veneer_file)

