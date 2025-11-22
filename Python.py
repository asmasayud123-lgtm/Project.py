#!/usr/bin/env python3
"""
trade_pipeline.py

Usage:
    python trade_pipeline.py --input "Sample Data 2.xlsx" --output cleaned_trade_data.csv

Requirements:
    pip install pandas numpy python-dateutil openpyxl
"""

import argparse
import re
import math
from dateutil import parser as dateparser # type: ignore
import pandas as pd # type: ignore
import numpy as np # type: ignore
from pathlib import Path

# -----------------------
# CONFIG: Edit as needed
# -----------------------
UNIT_MAP = {
    'pcs': 'PCS', 'piece': 'PCS', 'pieces': 'PCS', 'nos': 'PCS', 'no.': 'PCS', 'no': 'PCS', 'pc': 'PCS',
    'kg': 'KG', 'kgs': 'KG', 'kilogram': 'KG', 'mt': 'MT', 'tons': 'MT', 'ton': 'MT',
    'mtr': 'M', 'meter': 'M', 'meters': 'M', 'ltr': 'L', 'l': 'L', 'ml': 'ML'
}

# HSN prefix mapping -> (Category, SubCategory) (sample; extend for real taxonomy)
HSN_CATEGORY_MAP = {
    '70': ('Glass', 'General Glassware'),
    '84': ('Machinery', 'General Machinery'),
    '85': ('Electronics', 'Electrical Machinery'),
    '39': ('Plastics', 'Plastic Goods'),
    '44': ('Wood', 'Wood Products'),
}

# Keyword fallback map
KEYWORD_CATEGORY_MAP = {
    'borosilicate': ('Glass', 'Borosilicate'),
    'opalware': ('Glass', 'Opalware'),
    'tempered glass': ('Glass', 'Tempered'),
    'spoon': ('Utensils', 'Spoon/Fork'),
    'fork': ('Utensils', 'Spoon/Fork'),
    'polyhouse': ('Agriculture', 'Polyhouse'),
    'steel': ('Steel', 'Steel Product'),
    'stainless': ('Steel', 'Stainless Steel'),
    'motor': ('Machinery', 'Motor'),
    'pump': ('Machinery', 'Pump'),
    'led': ('Electronics', 'Lighting'),
}

# -----------------------
# Utility functions
# -----------------------
def normalize_unit(u):
    if pd.isna(u):
        return None
    s = str(u).strip().lower()
    s = re.sub(r'[^a-z0-9]+', '', s)
    return UNIT_MAP.get(s, s.upper())

def parse_date(val):
    if pd.isna(val):
        return pd.NaT
    if isinstance(val, pd.Timestamp):
        return val
    try:
        return dateparser.parse(str(val), dayfirst=True)
    except Exception:
        return pd.NaT

def to_float_safe(x):
    if pd.isna(x):
        return np.nan
    s = str(x)
    # remove common currency/commas
    s = s.replace(',', '').replace('INR', '').replace('Rs', '').replace('₹','').strip()
    # find first number pattern
    m = re.search(r'[-+]?\d*\.\d+|\d+', s)
    if m:
        try:
            return float(m.group(0))
        except:
            return np.nan
    return np.nan

def parse_goods_description(text):
    """
    Heuristic parser for goods description.
    Returns dict: model_name, model_number, capacity, material, embedded_qty, unit_price_usd
    """
    out = {'model_name': None, 'model_number': None, 'capacity': None, 'material': None, 'embedded_qty': None, 'unit_price_usd': None}
    if pd.isna(text):
        return out
    s = str(text)

    # Model number candidate: alnum sequences with digits and letters, often hyphenated
    m_modelnum = re.search(r'([A-Z0-9]{2,}-[A-Z0-9\-]{1,20}|[A-Z0-9]{3,20}[A-Z0-9])', s, flags=re.I)
    if m_modelnum:
        candidate = m_modelnum.group(1).strip()
        out['model_number'] = candidate

    # Model name: first chunk before model number or first 4 words
    if out['model_number']:
        parts = s.split(out['model_number'])
        out['model_name'] = parts[0].strip().strip(',- ')
    else:
        out['model_name'] = ' '.join(s.strip().split()[:6])

    # Capacity: look for patterns like 250ml, 250 ml, 2.5 L, 500g, 1000 ml
    cap = re.search(r'(\d+(?:\.\d+)?\s?(?:ml|l|ltr|litre|litres|g|kg|mm|cm|m|ton|t|mt))', s, flags=re.I)
    if cap:
        out['capacity'] = cap.group(1).strip()

    # Material: basic keyword match
    for word in ['borosilicate','opalware','tempered','glass','steel','stainless','plastic','polycarbonate','wood','brass','aluminium','aluminum','copper']:
        if re.search(r'\b' + re.escape(word) + r'\b', s, flags=re.I):
            out['material'] = word.capitalize()
            break

    # Embedded quantity: "pack of 6", "qty:6", "6pcs", "6 pcs"
    q = re.search(r'(?:pack\s?of\s?(\d+)|qty[:\s]?(\d+)|quantity[:\s]?(\d+)|(\d+)\s?pcs\b|(\d+)\s?nos\b|(\d+)\s?pieces\b|(\d+)\s?units\b)', s, flags=re.I)
    if q:
        # find first captured group with digits
        nums = [g for g in q.groups() if g and g.isdigit()]
        if nums:
            out['embedded_qty'] = int(nums[0])

    # Unit price USD patterns: $12.50 or USD 12.50
    up = re.search(r'\$\s*([0-9]+(?:\.[0-9]{1,2})?)', s)
    if up:
        try:
            out['unit_price_usd'] = float(up.group(1))
        except:
            out['unit_price_usd'] = None
    else:
        up2 = re.search(r'USD\s*([0-9]+(?:\.[0-9]{1,2})?)', s, flags=re.I)
        if up2:
            try:
                out['unit_price_usd'] = float(up2.group(1))
            except:
                out['unit_price_usd'] = None

    return out

def categorize_by_hsn(hsn_code, description):
    if pd.isna(hsn_code):
        hsn_code = ''
    hsn_str = str(hsn_code).strip()
    prefix = ''
    m = re.match(r'(\d{2})', hsn_str)
    if m:
        prefix = m.group(1)
    if prefix and prefix in HSN_CATEGORY_MAP:
        return HSN_CATEGORY_MAP[prefix]
    desc = str(description).lower() if pd.notna(description) else ''
    for k, v in KEYWORD_CATEGORY_MAP.items():
        if k in desc:
            return v
    return ('Other', 'Other')

# -----------------------
# Main processing
# -----------------------
def process_file(input_path: Path, output_path: Path, desc_col_candidates=None):
    print(f"Loading {input_path} ...")
    df = pd.read_excel(input_path, sheet_name=0, dtype=str, engine='openpyxl')
    df.columns = [c.strip() for c in df.columns]

    # Try to detect goods description column
    if desc_col_candidates is None:
        desc_col_candidates = ['Goods Description', 'Description', 'GoodsDescription', 'Item Description']
    desc_col = None
    for c in desc_col_candidates:
        if c in df.columns:
            desc_col = c
            break
    if desc_col is None:
        # fallback: take the longest text column
        text_cols = [c for c in df.columns if df[c].map(lambda x: 0 if pd.isna(x) else len(str(x))).sum() > 0]
        desc_col = text_cols[0] if text_cols else df.columns[0]
        print(f"Warning: couldn't auto-detect Goods Description, using column '{desc_col}'")

    # Date parsing (flexible)
    date_col_candidates = ['Date of Shipment', 'Date', 'Shipment Date', 'ShipmentDate']
    date_col = next((c for c in date_col_candidates if c in df.columns), None)
    if date_col:
        df['Date_of_Shipment'] = df[date_col].apply(parse_date)
    else:
        df['Date_of_Shipment'] = pd.NaT

    # Numeric clean helpers
    # Recognize possible names for numeric cols
    def find_col(possible_names):
        for n in possible_names:
            if n in df.columns:
                return n
        return None

    qty_col = find_col(['Quantity', 'Qty', 'QTY'])
    unit_col = find_col(['Unit', 'Units'])
    unit_price_inr_col = find_col(['Unit Price (INR)', 'Unit Price INR', 'UnitPriceINR', 'Unit Price'])
    total_value_col = find_col(['Total Value (INR)', 'TotalValue', 'Total Value', 'Assessable Value (INR)'])
    duty_paid_col = find_col(['Duty Paid (INR)', 'Duty Paid', 'Duty', 'DutyPaid'])

    # Parse numeric columns
    if qty_col:
        df['Quantity_clean'] = df[qty_col].apply(to_float_safe)
    else:
        df['Quantity_clean'] = np.nan

    if unit_price_inr_col:
        df['UnitPriceINR_clean'] = df[unit_price_inr_col].apply(to_float_safe)
    else:
        df['UnitPriceINR_clean'] = np.nan

    if total_value_col:
        df['TotalValue_INR'] = df[total_value_col].apply(to_float_safe)
    else:
        df['TotalValue_INR'] = np.nan

    if duty_paid_col:
        df['DutyPaid_INR'] = df[duty_paid_col].apply(to_float_safe)
    else:
        df['DutyPaid_INR'] = np.nan

    # Standardize unit
    if unit_col:
        df['Unit_std'] = df[unit_col].apply(normalize_unit)
    else:
        df['Unit_std'] = None

    # Parse goods description
    parsed = df[desc_col].apply(parse_goods_description)
    parsed_df = pd.json_normalize(parsed)
    df = pd.concat([df, parsed_df], axis=1)

    # embedded quantity fallback to main quantity if missing
    df['embedded_qty'] = df['embedded_qty'].fillna(df['Quantity_clean'])

    # Grand total
    df['TotalValue_INR'] = df['TotalValue_INR'].fillna(0.0)
    df['DutyPaid_INR'] = df['DutyPaid_INR'].fillna(0.0)
    df['GrandTotal_INR'] = df['TotalValue_INR'] + df['DutyPaid_INR']

    # Normalize supplier
    supplier_col = find_col(['Supplier Name and Address', 'Supplier', 'Supplier Name', 'Vendor'])
    if supplier_col:
        df['Supplier'] = df[supplier_col].astype(str)
        df['Supplier_norm'] = df['Supplier'].str.lower().str.replace(r'[^a-z0-9 ]','',regex=True).str.strip()
    else:
        df['Supplier'] = None
        df['Supplier_norm'] = None

    # Year
    df['Year'] = df['Date_of_Shipment'].dt.year

    # Categorize
    hsn_col = find_col(['HSN Code', 'HSN', 'HSN_Code', 'HSN Code '])
    if hsn_col:
        df['HSN_Code'] = df[hsn_col]
    else:
        df['HSN_Code'] = None

    def apply_category(row):
        h = row.get('HSN_Code')
        desc = row.get(desc_col, '')
        if pd.isna(h):
            h = ''
        hstr = str(h).strip()
        prefix = ''
        mm = re.match(r'(\d{2})', hstr)
        if mm:
            prefix = mm.group(1)
        if prefix and prefix in HSN_CATEGORY_MAP:
            return pd.Series(HSN_CATEGORY_MAP[prefix], index=['Category','SubCategory'])
        desc_lower = str(desc).lower()
        for k, v in KEYWORD_CATEGORY_MAP.items():
            if k in desc_lower:
                return pd.Series(v, index=['Category','SubCategory'])
        return pd.Series(('Other','Other'), index=['Category','SubCategory'])

    cat_df = df.apply(apply_category, axis=1)
    df = pd.concat([df, cat_df], axis=1)

    # Landed cost per unit
    def compute_landed(row):
        qty = row.get('embedded_qty')
        gt = row.get('GrandTotal_INR')
        try:
            if pd.notna(qty) and qty and qty > 0:
                return gt / qty
        except Exception:
            pass
        return np.nan

    df['LandedCostPerUnit_INR'] = df.apply(compute_landed, axis=1)

    # Duty percent and anomaly flag
    def duty_percent(row):
        tv = row.get('TotalValue_INR')
        dp = row.get('DutyPaid_INR')
        try:
            if pd.notna(tv) and tv > 0 and pd.notna(dp):
                return (dp / tv) * 100.0
        except:
            pass
        return np.nan

    df['DutyPercent'] = df.apply(duty_percent, axis=1)
    duty_mean = df['DutyPercent'].mean(skipna=True)
    duty_std = df['DutyPercent'].std(skipna=True)
    threshold = duty_mean + 3 * (duty_std if not math.isnan(duty_std) else 0)
    df['Duty_Anomaly'] = df['DutyPercent'].apply(lambda x: True if (pd.notna(x) and (x > threshold or x > 50)) else False)

    # Final selection of convenient export columns
    preferred_cols = [
        'Date_of_Shipment','Year','HSN_Code','HSN Description' if 'HSN Description' in df.columns else 'HSN Description',
        desc_col, 'model_name','model_number','capacity','material','embedded_qty','Quantity_clean','Unit_std',
        'UnitPriceINR_clean','unit_price_usd','TotalValue_INR','DutyPaid_INR','GrandTotal_INR','LandedCostPerUnit_INR',
        'DutyPercent','Duty_Anomaly','Supplier','Supplier_norm','Category','SubCategory'
    ]
    # keep only those present
    export_cols = [c for c in preferred_cols if c in df.columns]

    df_export = df[export_cols].copy()

    # Save CSV
    df_export.to_csv(output_path, index=False)
    print(f"Saved cleaned data to: {output_path}")
    return df_export

# -----------------------
# CLI
# -----------------------
def main():
    parser = argparse.ArgumentParser(description="Trade data parsing + cleaning pipeline")
    parser.add_argument('--input', '-i', type=str, required=True, help='Input Excel file (sample data)')
    parser.add_argument('--output', '-o', type=str, default='cleaned_trade_data.csv', help='Output CSV file')
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)
    if not input_path.exists():
        print(f"Error: input file not found: {input_path}")
        return

    df_out = process_file(input_path, output_path)
    # Print simple summary
    print("Summary:")
    print("Rows processed:", len(df_out))
    if 'Year' in df_out.columns:
        print("Years in data:", sorted(df_out['Year'].dropna().unique().tolist()))
    if 'Category' in df_out.columns:
        print("Top categories:\n", df_out['Category'].value_counts().head(10))

if __name__ == "__main__":
    main()