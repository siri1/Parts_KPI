#!/usr/bin/env python3
"""
Find the actual Cliente codes for strategic dealers
Searches the CSV for dealer names and shows their codes
"""

import pandas as pd

print("="*70)
print("FINDING STRATEGIC DEALER CODES")
print("="*70)

# Dealer names to search for
dealer_names = ['MONTE CAR', 'AJEFS', 'AJESF', 'LOGOS', 'MEGAUTO']

print("\nReading vendasmes.csv...")
df = pd.read_csv('vendasmes.csv', delimiter=';', encoding='utf-8-sig', low_memory=False)

print(f"Total records: {len(df)}")
print(f"\nColumns in CSV: {df.columns.tolist()}")

# Find columns that might contain dealer names
name_columns = []
for col in df.columns:
    if any(keyword in col.lower() for keyword in ['nome', 'name', 'descr', 'cliente', 'dealer']):
        name_columns.append(col)

print(f"\nColumns that might have dealer names: {name_columns}")

if 'Cliente' not in df.columns:
    print("\n❌ Cliente column not found!")
    exit(1)

print("\n" + "="*70)
print("SEARCHING FOR DEALER NAMES...")
print("="*70)

found_dealers = {}

for dealer in dealer_names:
    print(f"\nSearching for: {dealer}")
    
    # Search in all name columns
    for col in name_columns:
        if col in df.columns:
            # Search for dealer name (case insensitive)
            matches = df[df[col].astype(str).str.contains(dealer, case=False, na=False)]
            
            if len(matches) > 0:
                # Get unique Cliente codes for this dealer
                unique_codes = matches['Cliente'].unique()
                
                print(f"  ✓ Found in column '{col}'")
                print(f"    Cliente codes: {unique_codes.tolist()}")
                print(f"    Total records: {len(matches)}")
                
                # Show sample records
                if col in matches.columns:
                    print(f"    Sample names:")
                    for name in matches[col].dropna().unique()[:3]:
                        print(f"      - {name}")
                
                found_dealers[dealer] = unique_codes.tolist()
                break

print("\n" + "="*70)
print("SUMMARY")
print("="*70)

if found_dealers:
    print("\n✅ Found dealer codes:")
    print("\nUpdate your config.py STRATEGIC_CLIENTS with these codes:\n")
    print("STRATEGIC_CLIENTS = [")
    for dealer, codes in found_dealers.items():
        for code in codes:
            print(f"    '{code}',  # {dealer}")
    print("]")
    
    print("\n" + "="*70)
    print("\nOR if you want to use the exact format from your earlier message:")
    print("\nSTRATEGIC_CLIENTS = [")
    all_codes = []
    for codes in found_dealers.values():
        all_codes.extend(codes)
    for code in all_codes:
        print(f"    '{code}',")
    print("]")
else:
    print("\n⚠️  No dealers found by name search")
    print("\nLet's try showing all unique Cliente values:")
    print("\nTop 50 Cliente codes:")
    print(df['Cliente'].value_counts().head(50))
    
    print("\n" + "="*70)
    print("\nMANUAL SEARCH NEEDED:")
    print("="*70)
    print("\n1. Open vendasmes.csv in Excel")
    print("2. Look for these dealer names:")
    for dealer in dealer_names:
        print(f"   - {dealer}")
    print("3. Note the Cliente code for each")
    print("4. Update config.py STRATEGIC_CLIENTS with those codes")

print("\n" + "="*70)
