"""
STANDALONE PNEUS PARTS DETAIL REPORT GENERATOR
This creates a simple Excel report with all 56 parts records
Run independently of main.py
"""
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime

def clean_european_number(value):
    """Convert European format '1 234,56' to 1234.56"""
    if pd.isna(value):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    value_str = str(value).strip().replace(' ', '').replace(',', '.')
    try:
        return float(value_str)
    except:
        return 0.0

print("="*80)
print("PNEUS PARTS DETAIL REPORT GENERATOR")
print("="*80)

# 1. Read CSV
print("\n[1/6] Reading CSV file...")
df = pd.read_csv('vendasmes.csv', delimiter=';', encoding='utf-8-sig')
print(f"      Loaded {len(df)} records")

# 2. Filter for Pneus
print("\n[2/6] Filtering Pneus brands...")
pneus_brands = ['P', 'G', 'B', 'M', 'Q']
df_pneus = df[df['M'].isin(pneus_brands)].copy()
print(f"      Found {len(df_pneus)} Pneus records")

# 3. Clean numeric columns
print("\n[3/6] Converting European number format...")
df_pneus['Quantidade_clean'] = df_pneus['Quantidad'].apply(clean_european_number)
df_pneus['Sales_clean'] = df_pneus['P.Liq Total'].apply(clean_european_number)
df_pneus['Cost_clean'] = df_pneus['Custo Total'].apply(clean_european_number)
print(f"      Total sales: {df_pneus['Sales_clean'].sum():,.2f} Kz")

# 4. Group by part and PV
print("\n[4/6] Grouping by part reference and PV...")
parts_detail = df_pneus.groupby(['Refª da peça', 'PV'], as_index=False).agg({
    'Quantidade_clean': 'sum',
    'Sales_clean': 'sum',
    'Cost_clean': 'sum'
})

# Calculate GP%
parts_detail['GP%'] = np.where(
    parts_detail['Sales_clean'] > 0,
    ((parts_detail['Sales_clean'] - parts_detail['Cost_clean']) / parts_detail['Sales_clean']),
    0
)

# Sort by PV and sales
parts_detail['PV_num'] = pd.to_numeric(parts_detail['PV'], errors='coerce')
parts_detail = parts_detail.sort_values(['PV_num', 'Sales_clean'], ascending=[True, False])
parts_detail = parts_detail.drop('PV_num', axis=1)

print(f"      Created {len(parts_detail)} unique part/PV combinations")

# 5. Create Excel file
print("\n[5/6] Creating Excel file...")
wb = Workbook()
ws = wb.active
ws.title = "Parts Detail - Pneus"

# Styling
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
header_font = Font(color='FFFFFF', bold=True, size=11, name='Aptos Narrow')
good_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
bad_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Title
ws['A1'] = "DETALHAMENTO: REFª DA PEÇA POR PV - PNEUS"
ws['A1'].font = Font(size=16, bold=True, color='4472C4', name='Aptos Narrow')
ws.merge_cells('A1:F1')
ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws.row_dimensions[1].height = 40

# Headers (row 3)
headers = ['Refª da peça', 'PV', 'Quantidade', 'P.Liq Total (Kz)', 'GP%', 'Total (Kz)']
for col_idx, header in enumerate(headers, start=1):
    cell = ws.cell(row=3, column=col_idx, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.border = border
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws.row_dimensions[3].height = 30

# Write data (starting row 4)
print(f"      Writing {len(parts_detail)} rows...")
current_row = 4

for idx, row in parts_detail.iterrows():
    # Part reference
    cell = ws.cell(row=current_row, column=1, value=row['Refª da peça'])
    cell.font = Font(name='Aptos Narrow', size=10)
    cell.border = border
    cell.alignment = Alignment(horizontal='left', vertical='center')
    
    # PV
    cell = ws.cell(row=current_row, column=2, value=row['PV'])
    cell.font = Font(name='Aptos Narrow', size=10)
    cell.border = border
    cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Quantidade
    cell = ws.cell(row=current_row, column=3, value=int(row['Quantidade_clean']))
    cell.number_format = '#,##0'
    cell.font = Font(name='Aptos Narrow', size=10)
    cell.border = border
    cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Sales
    cell = ws.cell(row=current_row, column=4, value=int(row['Sales_clean']))
    cell.number_format = '#,##0'
    cell.font = Font(name='Aptos Narrow', size=10)
    cell.border = border
    cell.alignment = Alignment(horizontal='right', vertical='center')
    
    # GP%
    cell = ws.cell(row=current_row, column=5, value=row['GP%'])
    cell.number_format = '0.0%'
    cell.font = Font(name='Aptos Narrow', size=10)
    cell.border = border
    cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Color code GP%
    if row['GP%'] >= 0.20:
        cell.fill = good_fill
    elif row['GP%'] <= 0.15:
        cell.fill = bad_fill
    
    # Total
    cell = ws.cell(row=current_row, column=6, value=int(row['Sales_clean']))
    cell.number_format = '#,##0'
    cell.font = Font(name='Aptos Narrow', size=10)
    cell.border = border
    cell.alignment = Alignment(horizontal='right', vertical='center')
    
    current_row += 1

# Column widths
ws.column_dimensions['A'].width = 25
ws.column_dimensions['B'].width = 10
ws.column_dimensions['C'].width = 12
ws.column_dimensions['D'].width = 18
ws.column_dimensions['E'].width = 10
ws.column_dimensions['F'].width = 18

# 6. Save file
print("\n[6/6] Saving file...")
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
filename = f"Pneus_Parts_Detail_{timestamp}.xlsx"
wb.save(filename)

print("\n" + "="*80)
print("SUCCESS!")
print("="*80)
print(f"File created: {filename}")
print(f"Total records: {len(parts_detail)}")
print(f"Total sales: {parts_detail['Sales_clean'].sum():,.2f} Kz")
print("\nBreakdown by PV:")
for pv in sorted(parts_detail['PV'].unique()):
    pv_data = parts_detail[parts_detail['PV'] == pv]
    print(f"  PV {pv}: {len(pv_data)} parts, {pv_data['Sales_clean'].sum():,.2f} Kz")
print("\nOpen the file to view all 56 records!")
print("="*80)
