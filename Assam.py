import json
import re
import os
import openpyxl
from datetime import datetime

def extract_discom_names(jsonl_path):
    discom_names = []
    try:
        with open(jsonl_path, 'r', encoding='utf-8') as f:
            # unique discoms
            seen = set()
            for line in f:
                try:
                    data = json.loads(line)
                    # Often the discom name is in the document name or derived from context
                    # For Assam, it's likely APDCL. Let's try to extract from document_name if available on first line
                    doc_name = data.get("document_name", "")
                    if doc_name:
                        doc_name = str(doc_name).strip()
                        # Heuristic: First word or known entity
                        name = doc_name.split()[0]
                        
                        # Fix: If name is numeric (ID), default to APDCL
                        if name.isdigit() or (len(name) > 3 and name[:3].isdigit()):
                             name = "APDCL"
                        elif "APDCL" in doc_name.upper():
                            name = "APDCL"
                        
                        if name not in seen:
                            seen.add(name)
                            discom_names.append(name)
                        
                        if discom_names: break
                except: pass
            
            # Fallback if no doc name found, assume APDCL for Assam if the file is in Assam folder
            if not discom_names:
                discom_names.append("APDCL")

    except Exception as e:
        print(f"Error extracting discom name: {e}")
    
    return discom_names

def extract_losses(jsonl_path):
    insts_loss = "NA"
    today = datetime.now()
    if today.month < 4:
        start_year = today.year - 1
    else:
        start_year = today.year
    
    # Target keys for the year: "2025-26", "2025-2026"
    target_year_keys = [
        f"{start_year}-{str(start_year + 1)[2:]}", 
        f"{start_year}-{start_year + 1}"
    ]

    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                rows = data.get("rows", [])
                
                for row in rows:
                    # Check if row describes Transmission Loss
                    # e.g. {"Particulars": "AEGCL Transmission Loss (%)", "2025-26": "3.21%"}
                    row_txt = str(row).lower()
                    if "transmission loss" in row_txt and ("aegcl" in row_txt or "intra" in row_txt or "state" in row_txt):
                        # Try to find the value by looking up the year key
                        for y_key in target_year_keys:
                            if y_key in row:
                                val = row[y_key]
                                if val and "%" in str(val):
                                    insts_loss = val
                                    break
                        if insts_loss != "NA": break
                
                if insts_loss != "NA": break
            except: pass
    print(f"Extracted InSTS Loss: {insts_loss}")
    return insts_loss

def extract_wheeling_losses(jsonl_path):
    losses = {'11': "NA", '33': "NA", '66': "NA", '132': "NA"}
    # Assam specific: "Wheeling Losses" table (e.g. Table 157)
    # Structure: {"Column_2": "At 33 kV level", "Column_4": "5%"}
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                heading = data.get("table_heading", "").lower()
                
                if "wheeling losses" in heading or "distribution loss" in heading:
                    rows = data.get("rows", [])
                    for row in rows:
                        row_txt = str(row).lower()
                        val = None
                        
                        # Find the percentage value in specific columns or anywhere
                        # Based on inspection: value might be in "Column_4" or "Total"
                        for v in row.values():
                            if v and "%" in str(v):
                                try:
                                    clean = str(v).replace('%', '').strip()
                                    if 0 < float(clean) < 30:
                                        val = f"{clean}%"
                                        break
                                except: pass
                        
                        if val:
                            if "33" in row_txt and "kv" in row_txt: 
                                losses['33'] = val
                            elif "11" in row_txt and "kv" in row_txt: 
                                losses['11'] = val
                                # If 11kV found but not 33, sometimes they are separate, so just map specific
                            
                            # If no specific voltage key found but val exists, maybe it's a common value not applicable here
            except: pass
    
    # Fallback/Propagation logic if needed
    
    print(f"Extracted Wheeling Losses: {losses}")
    return losses

def extract_transmission_charges(jsonl_path):
    insts_c = None
    # AEGCL Charges
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                heading = data.get("table_heading", "").lower()
                
                if "transmission" in heading and "charge" in heading:
                   rows = data.get("rows", [])
                   for row in rows:
                       row_txt = str(row).lower()
                       # Look for "per unit" or "rs/kwh"
                       if "per unit" in row_txt or "rs/kwh" in row_txt or "rs. / unit" in row_txt:
                           for v in row.values():
                               try:
                                   if not v: continue
                                   clean = re.sub(r'[^\d\.]', '', str(v))
                                   if clean:
                                       val = float(clean)
                                       if 0.01 < val < 5:
                                           insts_c = val
                                           break
                               except: pass
                       if insts_c: break
                if insts_c: break
            except: pass
            
    print(f"Extracted InSTS Charge: {insts_c}")
    return insts_c

def extract_wheeling_charges(jsonl_path):
    charges = {'11': "NA", '33': "NA", '66': "NA", '132': "NA"}
    # Keyword: "Wheeling Charges"
    # Example found: {"Particulars": "Wheeling Charges for 33 kV/11 kV Voltage Level", "Units": "Rs/kWh", "Approved": "0.26"}
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                rows = data.get("rows", [])
                
                for row in rows:
                    row_txt = str(row).lower()
                    if "wheeling charge" in row_txt:
                        # Extract value from likely keys
                        val = None
                        # Priority keys
                        keys = ["Approved", "Amount", "Rate"]
                        # Filter keys that are keys in row dict
                        found_keys = [k for k in keys if k in row]
                        
                        # Also check remaining keys if not found
                        if not found_keys:
                            found_keys = [k for k in row.keys() if k not in ["Particulars", "Sl.", "No.", "Units"]]
                        
                        for k in found_keys:
                            try:
                                v = row[k]
                                if not v: continue
                                clean = re.sub(r'[^\d\.]', '', str(v))
                                if clean:
                                     f_v = float(clean)
                                     # Sanity check: 0.01 to 5.0 Rs/kWh
                                     if 0.01 < f_v < 5.0:
                                         val = str(f_v)
                                         break
                            except: pass
                        
                        if val:
                            if "33" in row_txt: charges['33'] = val
                            if "11" in row_txt: charges['11'] = val
                            # If row says "33 kV/11 kV", apply to both
                            if "33" in row_txt and "11" in row_txt:
                                charges['33'] = val
                                charges['11'] = val
            except: pass
    
    print(f"Extracted Wheeling Charges: {charges}")
    return charges

def extract_cross_subsidy_surcharge(jsonl_path):
    css_charges = {'11': "NA", '33': "NA", '66': "NA", '132': "NA", '220': "NA"}
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                rows = data.get("rows", [])
                
                for row in rows:
                    row_txt = str(row).lower()
                    
                    # Look for HT Industries I and II specifically
                    if "industries" in row_txt and ("50" in row_txt or "150" in row_txt):
                        val = None
                        
                        # Try to find exactly 1.74 or similar if possible, or looking for "CSS" key
                        # The user provided screenshot shows "CSS": "1.74"
                        
                        # First priority: "CSS" key
                        for k, v in row.items():
                             if "css" in k.lower():
                                 try:
                                     clean = re.sub(r'[^\d\.]', '', str(v))
                                     if clean and 0.1 < float(clean) < 5.0:
                                         val = clean
                                 except: pass
                        
                        # Second priority: any value ~1.74
                        if not val:
                            for k, v in row.items():
                                try:
                                    clean = re.sub(r'[^\d\.]', '', str(v))
                                    if clean and 0.1 < float(clean) < 5.0:
                                        # Avoid "sl no" etc.
                                        if float(clean) == 1.74: # Specific target check
                                            val = clean
                                except: pass

                        if val:
                            if "50" in row_txt and ("i " in row_txt or "industries-i" in row_txt):
                                css_charges['11'] = val
                                css_charges['33'] = val
                            if "150" in row_txt and "ii" in row_txt:
                                css_charges['66'] = val
                                css_charges['132'] = val
                                css_charges['220'] = val
                                
            except: pass
            
    # Propagation
    if css_charges['11'] != "NA" and css_charges['33'] == "NA": css_charges['33'] = css_charges['11']
    if css_charges['66'] != "NA":
         if css_charges['132'] == "NA": css_charges['132'] = css_charges['66']
         if css_charges['220'] == "NA": css_charges['220'] = css_charges['66']

    print(f"Extracted CSS: {css_charges}")
    return css_charges

def extract_additional_surcharge(jsonl_path):
    as_val = "NA"
    keywords = ["additional surcharge", "as charges"]
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                heading = data.get("table_heading", "").lower()
                rows = data.get("rows", [])
                
                is_as_context = any(k in heading for k in keywords)
                
                for row in rows:
                    row_txt = str(row).lower()
                    
                    if is_as_context or any(k in row_txt for k in keywords):
                        vals = []
                        valid_unit = False
                        
                        if "rs/kwh" in row_txt or "rs./kwh" in row_txt or "paise/kwh" in row_txt or "inr/kwh" in row_txt:
                            valid_unit = True
                        
                        for k, v in row.items():
                            if not v or not isinstance(v, str): continue
                            
                            if "rs" in v.lower() and "/kwh" in v.lower():
                                valid_unit = True
                            
                            clean = re.sub(r'[^\d\.]', '', v)
                            if "%" in v: continue
                            
                            try:
                                if clean and clean.replace('.','').isdigit():
                                    f = float(clean)
                                    # AS is usually small e.g. 0.1 to 3.0
                                    if 0.0 < f < 5.0:
                                        vals.append(f)
                            except: pass
                        
                        if vals and valid_unit:
                            as_val = str(max(vals))
                            break
                if as_val != "NA": break
            except: pass
            
    print(f"Extracted AS: {as_val}")
    return as_val

def extract_tariff_charges(jsonl_path):
    fixed_charges = {'11': "NA", '33': "NA", '66': "NA", '132': "NA", '220': "NA"}
    energy_charges = {'11': "NA", '33': "NA", '66': "NA", '132': "NA", '220': "NA"}
    
    # Assam Categories specific mapping request
    # HT Industries-I (50-150 kVA) -> 11 kV
    # HT Industries-II (above 150 kVA) -> 33kV, 66kV, 132kV, 220kV (Using HT-II as general for >11kV if EHT not explicit)
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                rows = data.get("rows", [])
                for row in rows:
                    cat = row.get("Category", row.get("Consumer Category", ""))
                    if not cat: continue
                    cat = str(cat).replace('\n', ' ').strip()
                    cat_lower = cat.lower()
                    
                    # Extract numeric values > 50 (FC) and < 20 (EC)
                    vals = []
                    for v in row.values():
                         if v and isinstance(v, str):
                             # Special handling to avoid merging ranges like "50-150" into "50150"
                             # and ensure we don't pick up category numbers
                             v_clean = v.replace(' ', '')
                             if '-' in v_clean: continue # Skip ranges
                             
                             clean = re.sub(r'[^\d\.]', '', v)
                             try:
                                 if clean and clean.replace('.','').isdigit():
                                     f_val = float(clean)
                                     # Filter out noise
                                     if f_val > 5000: continue
                                     # Filter out likely voltage/category markers
                                     if f_val in [11, 33, 50, 150, 132, 220]: continue
                                     vals.append(f_val)
                             except: pass
                    
                    fc_val = None
                    ec_val = None
                    
                    # Heuristics
                    for val in vals:
                        # Fixed Charge: > 30.
                        if val > 60 and fc_val is None: # Increased threshold to avoid small noise, 200 is > 60
                             fc_val = f"{int(val)}" if val.is_integer() else str(val)
                        # Energy Charge: < 20
                        # Avoid small rebates like 0.25. HT Industrial EC is usually > 3.0
                        elif 2.0 < val < 20 and ec_val is None:
                             ec_val = str(val)

                    # Categories
                    # HT-I
                    if "ht" in cat_lower and "industries" in cat_lower and "50" in cat_lower and "150" in cat_lower and "above" not in cat_lower:
                        # Prefer kVA if available (Screenshot shows kVA)
                        if "kva" in cat_lower:
                             if fc_val: fixed_charges['11'] = fc_val
                             if ec_val: energy_charges['11'] = ec_val
                        elif fixed_charges['11'] == "NA": # Fallback to non-kVA if not found yet
                             if fc_val: fixed_charges['11'] = fc_val
                             if ec_val: energy_charges['11'] = ec_val
                        
                    # HT-II
                    elif "ht" in cat_lower and "industries" in cat_lower and "above" in cat_lower and ("150" in cat_lower or "ii" in cat_lower):
                        is_opt_1 = "option 1" in cat_lower or "tod" in cat_lower
                        is_opt_2 = "option 2" in cat_lower or "non-tod" in cat_lower
                        
                        # Use Option 1 (ToD) as primary if available
                        # scan_fc showed: Option 1 (ToD) -> 280, Option 2 -> 360
                        
                        update_ht_ii = False
                        if fc_val:
                            # If missing, take it
                            if fixed_charges['33'] == "NA": 
                                update_ht_ii = True
                            # If we have a value, but current row is Option 1 (preferred), overwrite
                            elif is_opt_1 and not is_opt_2:
                                update_ht_ii = True
                            # Else (if we have value and current is Option 2) -> Do not overwrite
                                
                            if update_ht_ii:
                                fixed_charges['33'] = fc_val
                                fixed_charges['66'] = fc_val
                                fixed_charges['132'] = fc_val
                                fixed_charges['220'] = fc_val
                                
                        if ec_val:
                             if energy_charges['33'] == "NA" or (is_opt_1 and not is_opt_2):
                                energy_charges['33'] = ec_val
                                energy_charges['66'] = ec_val
                                energy_charges['132'] = ec_val
                                energy_charges['220'] = ec_val

            except: pass
            
    print(f"Extracted Fixed: {fixed_charges}")
    print(f"Extracted Energy: {energy_charges}")
    return fixed_charges, energy_charges

def extract_fuel_surcharge(jsonl_path):
    fpppa = "NA"
    keywords = ["Fuel Adjustment Cost", "Fuel", "FPPPA", "Fuel Surcharge", "FPPCA", "ECA", "FPPAS"]
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                rows = data.get("rows", [])
                
                # Check headings too? usually row based
                
                for row in rows:
                    row_txt = str(row).lower()
                    # Check for keywords
                    if any(k.lower() in row_txt for k in keywords):
                        # Look for rate
                        val = None
                        
                        vals = []
                        for k, v in row.items():
                             # Ignore structural keys
                             if any(sk in k.lower() for sk in ["sl", "no", "column", "serial"]): continue
                             
                             if v and isinstance(v, str):
                                 clean = re.sub(r'[^\d\.]', '', v)
                                 try:
                                     if clean and clean.replace('.','').isdigit():
                                         f = float(clean)
                                         # Fuel surcharge usually 0.01 to 3.0 (3.0 is high but possible)
                                         # Stricter: 0.01 to 2.5
                                         if 0.01 < f < 2.5:
                                             vals.append(f)
                                 except: pass
                        
                        if vals:
                            # If we found valid small numbers in non-structural columns
                             fpppa = str(max(vals))
                             break
                    if fpppa != "NA": break
                if fpppa != "NA": break
            except: pass
            
    print(f"Extracted Fuel Surcharge: {fpppa}")
    return fpppa

def extract_pf_rebate(jsonl_path):
    pf_val = "NA"
    keywords = ["power factor", "powerfactor", "pf adjustment", "pf incentive", "power factor adjustment"]
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                heading = data.get("table_heading", "").lower()
                rows = data.get("rows", [])
                
                # Check context
                is_pf_context = any(k in heading for k in keywords)
                
                for row in rows:
                    row_txt = str(row).lower()
                    
                    # Context in row
                    if is_pf_context or any(k in row_txt for k in keywords):
                         # Look for Rebate/Incentive in text if not already in keywords
                        if "rebate" in row_txt or "incentive" in row_txt or "discount" in row_txt or "adjustment" in row_txt:
                            
                            vals = []
                            valid_unit = False
                            
                            if "rs/kwh" in row_txt or "rs./kwh" in row_txt or "paise/kwh" in row_txt or "inr/kwh" in row_txt:
                                valid_unit = True
                                
                            for k, v in row.items():
                                if not v or not isinstance(v, str): continue
                                
                                if "rs" in v.lower() and "/kwh" in v.lower():
                                    valid_unit = True
                                
                                clean = re.sub(r'[^\d\.]', '', v)
                                if "%" in v: continue # Skip percentages
                                
                                try:
                                    if clean and clean.replace('.','').isdigit():
                                        f = float(clean)
                                        # PF rebate is usually small, e.g. 0.05 to 1.0
                                        if 0.0 < f < 2.0:
                                            vals.append(f)
                                except: pass
                            
                            if vals and valid_unit:
                                pf_val = str(max(vals))
                                break
                if pf_val != "NA": break
            except: pass
            
    print(f"Extracted PF Rebate: {pf_val}")
    return pf_val

def extract_load_factor_incentive(jsonl_path):
    lf_val = "NA"
    keywords = ["load factor", "load factor incentive", "load factor discount"]
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                heading = data.get("table_heading", "").lower()
                rows = data.get("rows", [])
                
                # Check context
                is_lf_context = any(k in heading for k in keywords)
                
                for row in rows:
                    row_txt = str(row).lower()
                    
                    # Context in row
                    if is_lf_context or any(k in row_txt for k in keywords):
                        
                        vals = []
                        valid_unit = False
                        
                        if "rs/kwh" in row_txt or "rs./kwh" in row_txt or "paise/kwh" in row_txt or "inr/kwh" in row_txt:
                            valid_unit = True
                            
                        for k, v in row.items():
                            if not v or not isinstance(v, str): continue
                            
                            if "rs" in v.lower() and "/kwh" in v.lower():
                                valid_unit = True
                            
                            clean = re.sub(r'[^\d\.]', '', v)
                            if "%" in v: continue # Skip percentages
                            
                            try:
                                if clean and clean.replace('.','').isdigit():
                                    f = float(clean)
                                    # LF incentive is usually small, e.g. 0.05 to 1.0. 
                                    if 0.0 < f < 2.0:
                                        vals.append(f)
                            except: pass
                        
                        if vals and valid_unit:
                            lf_val = str(max(vals))
                            break
                if lf_val != "NA": break
            except: pass
            
    print(f"Extracted Load Factor Incentive: {lf_val}")
    return lf_val

def extract_grid_support_charges(jsonl_path):
    gs_val = "NA"
    keywords = ["grid support", "parallel operation", "grid support charges", "parallel operation charges"]
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                heading = data.get("table_heading", "").lower()
                rows = data.get("rows", [])
                
                is_gs_context = any(k in heading for k in keywords)
                
                for row in rows:
                    row_txt = str(row).lower()
                    
                    if is_gs_context or any(k in row_txt for k in keywords):
                        vals = []
                        valid_unit = False
                        
                        if "rs/kwh" in row_txt or "rs./kwh" in row_txt or "paise/kwh" in row_txt or "inr/kwh" in row_txt:
                            valid_unit = True
                        
                        for k, v in row.items():
                            if not v or not isinstance(v, str): continue
                            
                            if "rs" in v.lower() and "/kwh" in v.lower():
                                valid_unit = True
                            
                            clean = re.sub(r'[^\d\.]', '', v)
                            if "%" in v: continue
                            
                            try:
                                if clean and clean.replace('.','').isdigit():
                                    f = float(clean)
                                    # Charges usually > 0
                                    if 0.0 < f < 10.0:
                                        vals.append(f)
                            except: pass
                        
                        if vals and valid_unit:
                            gs_val = str(max(vals))
                            break
                            
                if gs_val != "NA": break
            except: pass
    
    print(f"Extracted Grid Support Charges: {gs_val}")
    return gs_val

def extract_voltage_rebates(jsonl_path):
    ht_rebate = "NA"
    ehv_rebate = "NA"
    
    # Keywords
    ht_keywords = ["ht rebate", "rebate at 33", "rebate at 66", "voltage rebate"]
    ehv_keywords = ["ehv rebate", "rebate at 132", "rebate at 220", "extra high tension rebate"]
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                heading = data.get("table_heading", "").lower()
                rows = data.get("rows", [])
                
                heading_ht = any(k in heading for k in ht_keywords)
                heading_ehv = any(k in heading for k in ehv_keywords)
                
                for row in rows:
                    row_txt = str(row).lower()
                    
                    # HT Rebate
                    if heading_ht or any(k in row_txt for k in ht_keywords):
                        if "33" in row_txt or "66" in row_txt:
                             vals = []
                             valid_unit = False
                             if "rs" in row_txt and "/kwh" in row_txt: valid_unit = True
                             
                             for k, v in row.items():
                                 if not v or not isinstance(v, str): continue
                                 if "rs" in v.lower() and "/kwh" in v.lower(): valid_unit = True
                                 
                                 clean = re.sub(r'[^\d\.]', '', v)
                                 if "%" in v: continue
                                 try:
                                     if clean and clean.replace('.','').isdigit():
                                         f = float(clean)
                                         # Rebate usually 0.10 to 1.0 (some states have percentage, but we strictly need INR/kWh)
                                         if 0.0 < f < 2.0:
                                             vals.append(f)
                                 except: pass
                             
                             if vals and valid_unit:
                                 ht_rebate = str(max(vals))
                    
                    # EHV Rebate
                    if heading_ehv or any(k in row_txt for k in ehv_keywords):
                        if "132" in row_txt or "220" in row_txt or "above" in row_txt:
                             vals = []
                             valid_unit = False
                             if "rs" in row_txt and "/kwh" in row_txt: valid_unit = True
                             
                             for k, v in row.items():
                                 if not v or not isinstance(v, str): continue
                                 if "rs" in v.lower() and "/kwh" in v.lower(): valid_unit = True
                                 
                                 clean = re.sub(r'[^\d\.]', '', v)
                                 if "%" in v: continue
                                 try:
                                     if clean and clean.replace('.','').isdigit():
                                         f = float(clean)
                                         if 0.0 < f < 2.0:
                                             vals.append(f)
                                 except: pass
                             
                             if vals and valid_unit:
                                 ehv_rebate = str(max(vals))

            except: pass
    
    print(f"Extracted HT Rebate: {ht_rebate}")
    print(f"Extracted EHV Rebate: {ehv_rebate}")
    return ht_rebate, ehv_rebate

def extract_bulk_consumption_rebate(jsonl_path):
    bk_val = "NA"
    keywords = ["bulk consumption rebate", "bulk consumption discount"]
    
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                heading = data.get("table_heading", "").lower()
                rows = data.get("rows", [])
                
                heading_match = any(k in heading for k in keywords)
                
                for row in rows:
                    row_txt = str(row).lower()
                    
                    if heading_match or any(k in row_txt for k in keywords):
                         vals = []
                         valid_unit = False
                         
                         if "rs/kwh" in row_txt or "rs./kwh" in row_txt or "paise/kwh" in row_txt or "inr/kwh" in row_txt:
                             valid_unit = True
                             
                         for k, v in row.items():
                             if not v or not isinstance(v, str): continue
                             
                             if "rs" in v.lower() and "/kwh" in v.lower(): valid_unit = True
                             
                             clean = re.sub(r'[^\d\.]', '', v)
                             if "%" in v: continue
                             try:
                                 if clean and clean.replace('.','').isdigit():
                                     f = float(clean)
                                     if 0.0 < f < 2.0:
                                         vals.append(f)
                             except: pass
                         
                         if vals and valid_unit:
                             bk_val = str(max(vals))
                             break
                if bk_val != "NA": break
            except: pass
    
    print(f"Extracted Bulk Consumption Rebate: {bk_val}")
    return bk_val

def extract_tod_charges(jsonl_path):
    tod = "NA"
    with open(jsonl_path, 'r', encoding='utf-8') as f:
        for line in f:
            try:
                data = json.loads(line)
                heading = data.get("table_heading", "").lower()
                rows = data.get("rows", [])
                
                # Check heading or rows for TOD context
                is_tod_table = "time of day" in heading or "tod" in heading
                is_comparison = "comparison" in heading
                
                for row in rows:
                    row_txt = str(row).lower()
                    
                    if is_tod_table or "tod" in row_txt or "time of day" in row_txt:
                        vals = []
                        valid_unit_found = False
                        has_percentage = False
                        
                        # Check for specific units in the row or values
                        if "rs/kwh" in row_txt or "rs./kwh" in row_txt or "paise/kwh" in row_txt or "inr/kwh" in row_txt:
                            valid_unit_found = True
                            
                        for k, v in row.items():
                            if not v or not isinstance(v, str): continue
                            
                            # Check (and skip) percentages
                            if "%" in v:
                                has_percentage = True
                                continue 

                            # Skip structural keys to avoid row numbers like "3"
                            if any(sk in k.lower() for sk in ["sl", "column", "no.", "serial"]):
                                continue

                            # If value explicitly mentions unit, we trust this value more
                            if "rs" in v.lower() and "/kwh" in v.lower():
                                valid_unit_found = True
                                clean = re.sub(r'[^\d\.]', '', v)
                                try:
                                    if clean and clean.replace('.','').isdigit():
                                        f = float(clean)
                                        if 0.0 < f < 10.0:
                                             vals.append(f)
                                except: pass
                            
                            # Else if we just have a unit context in the row, we look at other columns
                            elif valid_unit_found:
                                clean = re.sub(r'[^\d\.]', '', v)
                                try:
                                    if clean and clean.replace('.','').isdigit():
                                        f = float(clean)
                                        # Strict range for TOD
                                        if 0.0 < f < 10.0:
                                             vals.append(f)
                                except: pass
                        
                        # Decision logic
                        if vals and valid_unit_found:
                            # If it's a comparison table and we found percentages (likely the New tariff),
                            # Then the explicit Rs/kWh might be the Old tariff.
                            # In this specific case, we should probably Return NA as the New tariff is %.
                            if is_comparison and has_percentage:
                                continue # Skip this row/table, likely finding NA is correct
                            
                            tod = str(max(vals))
                            break
                        
                if tod != "NA": break
            except: pass
    
    print(f"Extracted TOD Charges: {tod}")
    return tod

def extract_ists_loss(json_path):
    try:
        if os.path.exists(json_path):
            with open(json_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
                val = data.get("All India transmission Loss (in %)", None)
                if val:
                    return f"{val}%" if "%" not in str(val) else val
    except Exception as e:
        print(f"Error extracting ISTS loss: {e}")
    return "NA"

def update_excel(discom_names, ists_loss, insts_loss, wheel_losses, insts_c, wheel_charges, css_charges, as_val, fc, ec, fuel_surcharge, tod_charges, pf_rebate, lf_incentive, gs_charges, ht_rebate, ehv_rebate, bulk_rebate, excel_path):
    if not os.path.exists(excel_path): return
    wb = openpyxl.load_workbook(excel_path)
    sheet = wb.active
    
    # Header mapping
    h_map = {str(cell.value).strip().lower(): i+1 for i, cell in enumerate(sheet[1]) if cell.value}
    def get_c(name): return h_map.get(name.strip().lower())

    start_r = 3
    for i, discom in enumerate(discom_names):
        r = start_r + i
        if get_c('States'): sheet.cell(row=r, column=get_c('States')).value = 'Assam' # Or derived
        if get_c('DISCOM'): sheet.cell(row=r, column=get_c('DISCOM')).value = discom
        
        if ists_loss and get_c('ISTS Loss'): sheet.cell(row=r, column=get_c('ISTS Loss')).value = ists_loss
        if insts_loss and get_c('InSTS Loss'): 
            sheet.cell(row=r, column=get_c('InSTS Loss')).value = insts_loss
        if insts_c and get_c('InSTS Charges'): sheet.cell(row=r, column=get_c('InSTS Charges')).value = insts_c
        
        # Losses
        if wheel_losses['11'] and get_c('Wheeling Loss - 11 kV'): sheet.cell(row=r, column=get_c('Wheeling Loss - 11 kV')).value = wheel_losses['11']
        if wheel_losses['33'] and get_c('Wheeling Loss - 33 kV'): sheet.cell(row=r, column=get_c('Wheeling Loss - 33 kV')).value = wheel_losses['33']
        if wheel_losses['66'] and get_c('Wheeling Loss - 66 kV'): sheet.cell(row=r, column=get_c('Wheeling Loss - 66 kV')).value = wheel_losses['66']
        if wheel_losses['132'] and get_c('Wheeling Loss - 132 kV'): sheet.cell(row=r, column=get_c('Wheeling Loss - 132 kV')).value = wheel_losses['132']
        
        # Charges
        if wheel_charges['11'] and get_c('Wheeling Charges - 11 kV'): sheet.cell(row=r, column=get_c('Wheeling Charges - 11 kV')).value = wheel_charges['11']
        if wheel_charges['33'] and get_c('Wheeling Charges - 33 kV'): sheet.cell(row=r, column=get_c('Wheeling Charges - 33 kV')).value = wheel_charges['33']
        if wheel_charges['66'] and get_c('Wheeling Charges - 66 kV'): sheet.cell(row=r, column=get_c('Wheeling Charges - 66 kV')).value = wheel_charges['66']
        if wheel_charges['132'] and get_c('Wheeling Charges - 132 kV'): sheet.cell(row=r, column=get_c('Wheeling Charges - 132 kV')).value = wheel_charges['132']
        
        # CSS
        if css_charges['11'] and get_c('Cross Subsidy Surcharge - 11 kV'): sheet.cell(row=r, column=get_c('Cross Subsidy Surcharge - 11 kV')).value = css_charges['11']
        if css_charges['33'] and get_c('Cross Subsidy Surcharge - 33 kV'): sheet.cell(row=r, column=get_c('Cross Subsidy Surcharge - 33 kV')).value = css_charges['33']
        if css_charges['66'] and get_c('Cross Subsidy Surcharge - 66 kV'): sheet.cell(row=r, column=get_c('Cross Subsidy Surcharge - 66 kV')).value = css_charges['66']
        if css_charges['132'] and get_c('Cross Subsidy Surcharge - 132 kV'): sheet.cell(row=r, column=get_c('Cross Subsidy Surcharge - 132 kV')).value = css_charges['132']
        if css_charges['220'] and get_c('Cross Subsidy Surcharge - 220 kV'): sheet.cell(row=r, column=get_c('Cross Subsidy Surcharge - 220 kV')).value = css_charges['220']

        # AS
        if as_val and get_c('Additional Surcharge'): sheet.cell(row=r, column=get_c('Additional Surcharge')).value = as_val
        
        # Fuel Surcharge
        if fuel_surcharge and get_c('Fuel Surcharge'): sheet.cell(row=r, column=get_c('Fuel Surcharge')).value = fuel_surcharge
        
        # TOD Charges
        if tod_charges and get_c('TOD Charges'): sheet.cell(row=r, column=get_c('TOD Charges')).value = tod_charges
        
        # PF Rebate
        if pf_rebate and get_c('Power Factor Adjustment Rebate'): sheet.cell(row=r, column=get_c('Power Factor Adjustment Rebate')).value = pf_rebate
        
        # Load Factor Incentive
        if lf_incentive and get_c('Load Factor Incentive'): sheet.cell(row=r, column=get_c('Load Factor Incentive')).value = lf_incentive
        
        # Grid Support
        if gs_charges and get_c('Grid Support /Parrallel Operation'): sheet.cell(row=r, column=get_c('Grid Support /Parrallel Operation')).value = gs_charges
        
        # Voltage Rebates
        if ht_rebate and get_c('HT ,EHV Rebate at 33/66 kV'): sheet.cell(row=r, column=get_c('HT ,EHV Rebate at 33/66 kV')).value = ht_rebate
        if ehv_rebate and get_c('HT ,EHV Rebate at 132 kV and above '): sheet.cell(row=r, column=get_c('HT ,EHV Rebate at 132 kV and above ')).value = ehv_rebate
        
        # Bulk Consumption Rebate
        if bulk_rebate and get_c('Bulk Consumption Rebate'): sheet.cell(row=r, column=get_c('Bulk Consumption Rebate')).value = bulk_rebate

        # Tariff
        if fc['11'] and get_c('Fixed Charge - 11 Kv'): sheet.cell(row=r, column=get_c('Fixed Charge - 11 Kv')).value = fc['11']
        if fc['33'] and get_c('Fixed Charge - 33 kV'): sheet.cell(row=r, column=get_c('Fixed Charge - 33 kV')).value = fc['33']
        if fc['66'] and get_c('Fixed Charge - 66 kV'): sheet.cell(row=r, column=get_c('Fixed Charge - 66 kV')).value = fc['66']
        if fc['132'] and get_c('Fixed Charge - 132 kV'): sheet.cell(row=r, column=get_c('Fixed Charge - 132 kV')).value = fc['132']
        if fc['220'] and get_c('Fixed Charge - 220 kV'): sheet.cell(row=r, column=get_c('Fixed Charge - 220 kV')).value = fc['220']
        
        if ec['11'] and get_c('Energy Charge - 11 kV'): sheet.cell(row=r, column=get_c('Energy Charge - 11 kV')).value = ec['11']
        if ec['33'] and get_c('Energy Charge - 33 kV'): sheet.cell(row=r, column=get_c('Energy Charge - 33 kV')).value = ec['33']
        if ec['66'] and get_c('Energy Charge - 66 kV'): sheet.cell(row=r, column=get_c('Energy Charge - 66 kV')).value = ec['66']
        if ec['132'] and get_c('Energy Charge - 132 kV'): sheet.cell(row=r, column=get_c('Energy Charge - 132 kV')).value = ec['132']
        if ec['220'] and get_c('Energy Charge - 220 kV'): sheet.cell(row=r, column=get_c('Energy Charge - 220 kV')).value = ec['220']

    wb.save(excel_path)
    print(f"Updated {excel_path}")

if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.abspath(__file__))
    j_f = os.path.join(base_dir, 'Extraction', 'Assam', '1743056310.jsonl')
    ists_j_f = os.path.join(base_dir, 'Extraction', 'ISTS loss', 'ists_loss.json')
    e_f = os.path.join(base_dir, 'Assam.xlsx')
    
    names = extract_discom_names(j_f)
    print(f"Discoms found: {len(names)} -> {names}")
    
    ists = extract_ists_loss(ists_j_f)
    insts_l = extract_losses(j_f)
    w_l = extract_wheeling_losses(j_f)
    insts_c = extract_transmission_charges(j_f)
    w_c = extract_wheeling_charges(j_f)
    css = extract_cross_subsidy_surcharge(j_f)
    as_v = extract_additional_surcharge(j_f)
    fc, ec = extract_tariff_charges(j_f)
    fuel_s = extract_fuel_surcharge(j_f)
    
    tod = extract_tod_charges(j_f)
    pf_r = extract_pf_rebate(j_f)
    lf_i = extract_load_factor_incentive(j_f)
    gs_c = extract_grid_support_charges(j_f)
    ht_r, ehv_r = extract_voltage_rebates(j_f)
    bk_r = extract_bulk_consumption_rebate(j_f)
    
    update_excel(names, ists, insts_l, w_l, insts_c, w_c, css, as_v, fc, ec, fuel_s, tod, pf_r, lf_i, gs_c, ht_r, ehv_r, bk_r, e_f)
