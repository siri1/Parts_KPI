# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Enterprise sales reporting system for an automotive parts company (CFAO) in Angola. Generates daily Excel reports and email summaries from CSV sales data, tracking revenue, margins, targets, and performance by salesperson, brand, branch (PV), and department.

## Running the Project

```bash
# Generate the full sales report (main use case)
python main.py

# Year-to-date variant
python "main -ytd.py"

# Target vs. actual comparison
python target_comparison.py

# Brand/PV-level target comparison
python "brand_pv target comparison.py"

# Specialized tyre report
python generate_tyres_report.py
```

## Utility Scripts

```bash
python check_branch_mapping.py          # Verify PV→branch mappings
python files/find_dealer_codes.py       # Find dealer codes in CSV
python files/auto_fix_dealer_codes.py   # Auto-fix dealer codes in config
```

## Architecture

Data flows through a pipeline of focused modules:

1. **`data_processor.py`** — Loads `vendasmes.csv`, merges `users.csv`/`plano.csv`, maps codes, cleans data
2. **`analysis_engine.py`** — Calculates margins, groups by dimensions (salesperson, brand, PV, DT), builds summaries
3. **`excel_formatter.py`** — Formats multi-sheet Excel output with styles, colors, and charts (largest module, ~94KB)
4. **`chart_generator.py`** — Creates bar/pivot charts embedded in Excel sheets
5. **`email_sender.py`** — Sends SMTP emails with HTML body and embedded McKinsey-style charts
6. **`email_chart_generator.py`** — Generates professional charts specifically for email bodies
7. **`target_comparison.py`** — Standalone module comparing actuals vs. `plano.csv` targets
8. **`config.py`** — Single source of truth for all mappings, thresholds, paths, and utility functions
9. **`main.py`** — Orchestrates the full pipeline: load → analyze → format → export → email

## Key Configuration (`config.py`)

**Input files:** `vendasmes.csv` (main sales, semicolon-delimited, UTF-8-sig), `users.csv`, `plano.csv`, `brand_targets.csv`

**Output:** Excel reports to `C:\python\reports`, logs to `C:\python\reports\logs\sales_report.log`

**Critical mappings:**
- Brand: `T`/`Z` → Toyota, `H` → Hino, `P`/`G`/`B`/`M`/`Q` → Pneus, `S` → Sinotruk
- Department (DT): `1`/`2` → Workshop, `3` → Counter, `6` → BP, `7` → Canal Digital
- Branch (PV): PV20 → SEDE, PV60 → Morro Bento, PV70 → Retail Park, PV75 → FVE, PV80 → VLC, PV87 → CPD

**Business rules:**
- Good margin ≥ 44%, bad margin < 35%
- Currency: Angolan Kwanza (Kz), no decimals
- SMTP: `10.0.241.3:25`, sender `LST-AO-3659-PARTS-REPORT@cfao.com`

**Strategic clients** (tracked daily): `C004494` (AJEFS), `C000494` (MONTE CAR), `C000344` (LOGOS EQUIPEMENT), `C038541` (MEGAUTO)

## CSV Data Structure

`vendasmes.csv` key columns:
- `Cliente` — client code, `N` — client name
- `P.Liq Total` — net sales value, `Custo Total` — total cost
- `GP` — gross profit, `M` — brand indicator
- `DT` — department type, `PV` — point of sale (branch)
- `Oper` — salesperson code, `Dt moviment` — transaction date
- `R` — category code, `Desc` — product description

## Dependencies

```
pandas>=1.3.0
matplotlib>=3.5.0
seaborn>=0.11.0
reportlab>=3.6.0
openpyxl>=3.0.0
schedule>=1.1.0
```

Install: `pip install -r requirements.txt`

## Notes

- No formal test framework — validation is done via logging (`sales_report.log`, `target_comparison.log`)
- `main_fake.py` is a development/test version using synthetic data
- The `Nova pasta/` and `Working Scripts/` directories contain historical backups, not active code
- The `files/` directory contains one-time fix utilities, not part of the main pipeline
