#!/usr/bin/env python3
"""
AUTOMATED FIX: Find dealer codes and update config.py
This script does everything in one step!
"""

import pandas as pd
import re
import shutil
from datetime import datetime

print("="*70)
print("AUTOMATED DEALER CODE FIX")
print("="*70)

# Dealer names to search for
dealer_search = {
    'MONTE CAR': ['MONTE CAR', 'MONTECAR'],
    'AJEFS': ['AJEFS', 'AJESF'],
    'LOGOS': ['LOGOS', 'LOGOS EQUIPEMENT'],
    'MEGAUTO': ['MEGAUTO', 'MEGA AUTO']
}

print("\n[1/3] Reading vendasmes.csv...")
try:
    df = pd.read_csv('vendasmes.csv', delimiter=';', encoding='utf-8-sig', low_memory=False)
    print(f"  ✓ Loaded {len(df)} records")
except Exception as e:
    print(f"  ❌ Error reading CSV: {e}")
    exit(1)

if 'Cliente' not in df.columns:
    print("  ❌ Cliente column not found!")
    exit(1)

# Find name columns
name_columns = [col for col in df.columns 
                if any(kw in col.lower() for kw in ['nome', 'name', 'descr'])]

print(f"  Searching in columns: {name_columns}")

print("\n[2/3] Searching for dealer codes...")

found_mapping = {}

for dealer_key, search_terms in dealer_search.items():
    print(f"\n  Searching for {dealer_key}...")
    
    for col in name_columns:
        if col not in df.columns:
            continue
        
        for term in search_terms:
            matches = df[df[col].astype(str).str.contains(term, case=False, na=False)]
            
            if len(matches) > 0:
                unique_codes = matches['Cliente'].unique()
                
                if len(unique_codes) > 0:
                    code = unique_codes[0]  # Take first code
                    found_mapping[code] = dealer_key
                    print(f"    ✓ Found: {code} = {dealer_key}")
                    print(f"      Records: {len(matches)}")
                    break
        
        if dealer_key in found_mapping.values():
            break

if not found_mapping:
    print("\n❌ Could not find dealer codes automatically")
    print("\nPlease run find_dealer_codes.py and update manually")
    exit(1)

print(f"\n  ✓ Found {len(found_mapping)} dealer codes")

print("\n[3/3] Updating config.py...")

try:
    # Backup config.py
    backup_path = f"config.py.backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    shutil.copy2('config.py', backup_path)
    print(f"  ✓ Backup created: {backup_path}")
    
    # Read config.py
    with open('config.py', 'r', encoding='utf-8') as f:
        config_content = f.read()
    
    # Update STRATEGIC_CLIENTS
    codes_list = list(found_mapping.keys())
    new_strategic_clients = "STRATEGIC_CLIENTS = [\n"
    for code in codes_list:
        new_strategic_clients += f"    '{code}',  # {found_mapping[code]}\n"
    new_strategic_clients += "]"
    
    # Replace STRATEGIC_CLIENTS
    pattern = r"STRATEGIC_CLIENTS\s*=\s*\[.*?\]"
    if re.search(pattern, config_content, re.DOTALL):
        config_content = re.sub(pattern, new_strategic_clients, config_content, flags=re.DOTALL)
        print("  ✓ Updated STRATEGIC_CLIENTS")
    else:
        print("  ⚠️  Could not find STRATEGIC_CLIENTS in config.py")
    
    # Update CLIENT_NAMES if it exists
    new_client_names = "CLIENT_NAMES = {\n"
    for code, name in found_mapping.items():
        new_client_names += f"    '{code}': '{name}',\n"
    new_client_names += "}"
    
    pattern = r"CLIENT_NAMES\s*=\s*\{.*?\}"
    if re.search(pattern, config_content, re.DOTALL):
        config_content = re.sub(pattern, new_client_names, config_content, flags=re.DOTALL)
        print("  ✓ Updated CLIENT_NAMES")
    else:
        # Add CLIENT_NAMES if it doesn't exist
        if 'CLIENT_NAMES' not in config_content:
            # Add after STRATEGIC_CLIENTS
            config_content = config_content.replace(
                new_strategic_clients,
                new_strategic_clients + "\n\n# Dealer name mapping\n" + new_client_names
            )
            print("  ✓ Added CLIENT_NAMES")
    
    # Write updated config.py
    with open('config.py', 'w', encoding='utf-8') as f:
        f.write(config_content)
    
    print("\n" + "="*70)
    print("✅ config.py UPDATED SUCCESSFULLY!")
    print("="*70)
    
    print("\nUpdated values:")
    print("\nSTRATEGIC_CLIENTS = [")
    for code, name in found_mapping.items():
        print(f"    '{code}',  # {name}")
    print("]")
    
    print("\nCLIENT_NAMES = {")
    for code, name in found_mapping.items():
        print(f"    '{code}': '{name}',")
    print("}")
    
    print("\n" + "="*70)
    print("NEXT STEPS:")
    print("="*70)
    print("\n1. Verify the dealer codes look correct")
    print("2. Run: python diagnose_dealer_sheet.py")
    print("3. If diagnostic passes, run: python main.py")
    print("\nThe 'Dealers Diários' sheet will now be created!")
    print("="*70)
    
except Exception as e:
    print(f"\n❌ Error updating config.py: {e}")
    import traceback
    traceback.print_exc()
    exit(1)
