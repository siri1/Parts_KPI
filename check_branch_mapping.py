#!/usr/bin/env python3
"""
Check branch mapping in config.py
"""

print("="*70)
print("CHECKING BRANCH MAPPING IN CONFIG.PY")
print("="*70)

try:
    from config import map_branch_names, PV_NAMES
    
    print("\n✓ map_branch_names function found")
    print("✓ PV_NAMES dictionary found")
    
    print("\n" + "="*70)
    print("BRANCH NAME MAPPINGS:")
    print("="*70)
    
    for pv_code, branch_name in sorted(PV_NAMES.items()):
        print(f"  {pv_code:10} → {branch_name}")
    
    print(f"\nTotal mappings: {len(PV_NAMES)}")
    
except ImportError as e:
    print(f"\n❌ Import error: {e}")
    print("\nChecking what's available in config.py...")
    
    try:
        import config
        attrs = [a for a in dir(config) if not a.startswith('_')]
        
        print("\nAvailable in config.py:")
        for attr in attrs:
            if 'branch' in attr.lower() or 'pv' in attr.lower() or 'map' in attr.lower():
                print(f"  • {attr}")
        
        # Check for PV mapping variations
        if hasattr(config, 'BRANCH_NAMES'):
            print("\n✓ Found BRANCH_NAMES")
            print(f"  Mappings: {len(config.BRANCH_NAMES)}")
        
        if hasattr(config, 'PV_NAMES'):
            print("\n✓ Found PV_NAMES")
            print(f"  Mappings: {len(config.PV_NAMES)}")
            
    except Exception as e2:
        print(f"\n❌ Error: {e2}")

print("\n" + "="*70)
print("WHAT NEEDS TO HAPPEN:")
print("="*70)
print("""
For email charts to show branch names instead of PV codes:

1. Charts must use map_branch_names() to convert PV codes
2. This should happen BEFORE creating the chart
3. The email_chart_generator.py needs to apply the mapping

Example:
  BEFORE: "PV 20", "PV 60"
  AFTER:  "Luanda Centro", "Viana"
""")
