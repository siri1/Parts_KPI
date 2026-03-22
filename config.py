#!/usr/bin/env python3
"""
Configuration module for Sales Report Generator
UPDATED: Added support for Top 5 Clients and Top 5 Products
UPDATED: Added PV to Branch Name mapping
UPDATED: Added map_branch_names function for main.py compatibility
"""

import os

# File paths configuration
FILE_PATHS = {
    'sales_data': 'vendasmes.csv',
    'users_data': 'users.csv',
    'output_filename': 'Relatorio_Vendas_Completo.xlsx',
    'output_directory': os.path.join('C:\\python', 'reports'),
    'temp_image_directory': os.path.join('C:\\python', 'reports', 'temp'),
    'log_directory': os.path.join('C:\\python', 'reports', 'logs'),
    'log_file': os.path.join('C:\\python', 'reports', 'logs', 'sales_report.log')
}
# Strategic clients for cumulative tracking
STRATEGIC_CLIENTS = [
    'C004494', 'C000494', 'C000344', 'C038541'
]
# Create convenience variables for backwards compatibility and new code
DATA_FILE = FILE_PATHS['sales_data']
OUTPUT_DIR = FILE_PATHS['output_directory']
TEMP_IMAGE_DIR = FILE_PATHS['temp_image_directory']
LOG_FILE = FILE_PATHS['log_file']

# CSV reading settings
CSV_SETTINGS = {
    'delimiter': ';',
    'encoding': 'utf-8-sig',
    'on_bad_lines': 'warn'
}

# Email configuration
EMAIL_SETTINGS = {
    'enable_email': True,
    'smtp_server': '10.0.241.3',
    'smtp_port': 25,
    'sender_email': 'LST-AO-3659-PARTS-REPORT@cfao.com',
    'sender_password': '',  # Leave empty if no authentication is required
    'recipient_emails': ['skassoka@cfao.com'],
    'subject': 'Daily Sales Report'
}

# Brand and department mappings
BRAND_MAPPING = {
    'T': 'Toyota', 'Z': 'Toyota', 'H': 'Hino',
    'P': 'Pneus', 'G': 'Pneus', 'B': 'Pneus', 'M': 'Pneus', 'Q': 'Pneus',
    'S': 'Sinotruk'
}

DEPARTMENT_MAPPING = {
    '1': 'W/shop',
    '2': 'Counter',
    '3': 'BP',
    '7': 'BP',
    '6': 'Canal Digital',
    'Unknown': 'Sem Departamento'  # Added by fix script
}

def get_department_name(dt_code):
    """
    Get the department name for a given DT code.
    
    Args:
        dt_code (str): The department type code (e.g., '1', '2', '3')
    
    Returns:
        str: The department name, or the original DT code if not found
    
    Examples:
        >>> get_department_name('1')
        'W/shop'
        >>> get_department_name('2')
        'Counter'
        >>> get_department_name('9')
        '9'
    """
    # Convert to string and strip whitespace
    dt_str = str(dt_code).strip()
    return DEPARTMENT_MAPPING.get(dt_str, dt_str)

def map_department_type(df, dt_column='DT', dept_column='Department'):
    """
    Add a Department column to a DataFrame based on DT codes.
    
    Args:
        df: pandas DataFrame containing DT data
        dt_column (str): Name of the column containing DT codes (default: 'DT')
        dept_column (str): Name of the new column to create (default: 'Department')
    
    Returns:
        pandas DataFrame: DataFrame with an additional Department column
    
    Example:
        >>> df = map_department_type(sales_df, dt_column='DT')
        >>> # Now df has both 'DT' and 'Department' columns
    """
    df_copy = df.copy()
    df_copy[dept_column] = df_copy[dt_column].map(lambda x: get_department_name(str(x)))
    return df_copy

# ============================================================================
# PV TO BRANCH NAME MAPPING
# ============================================================================

PV_BRANCH_MAPPING = {
    'PV20': 'SEDE',
    'PV60': 'Morro Bento',
    'PV70': 'Retail Park',
    'PV75': 'FVE',
    'PV80': 'VLC',
    'PV87': 'CPD'
}

def get_branch_name(pv_code):
    """
    Get the branch name for a given PV code.
    
    Args:
        pv_code (str): The PV code (e.g., 'PV20')
    
    Returns:
        str: The branch name, or the original PV code if not found
    
    Examples:
        >>> get_branch_name('PV20')
        'SEDE'
        >>> get_branch_name('PV60')
        'Morro Bento'
        >>> get_branch_name('PV99')
        'PV99'
    """
    return PV_BRANCH_MAPPING.get(pv_code, pv_code)

def map_pv_to_branch(df, pv_column='PV', branch_column='Branch'):
    """
    Add a Branch column to a DataFrame based on PV codes.
    
    Args:
        df: pandas DataFrame containing PV data
        pv_column (str): Name of the column containing PV codes (default: 'PV')
        branch_column (str): Name of the new column to create (default: 'Branch')
    
    Returns:
        pandas DataFrame: DataFrame with an additional Branch column
    
    Example:
        >>> df = map_pv_to_branch(sales_df, pv_column='PV')
        >>> # Now df has both 'PV' and 'Branch' columns
    """
    df_copy = df.copy()
    df_copy[branch_column] = df_copy[pv_column].map(lambda x: get_branch_name(str(x)))
    return df_copy

def map_branch_names(df, pv_column='PV'):
    """
    Add a Branch_Name column to a DataFrame based on PV codes.
    This is an alias for map_pv_to_branch with 'Branch_Name' as the output column.
    Used by main.py for email chart generation.
    
    Args:
        df: pandas DataFrame containing PV data
        pv_column (str): Name of the column containing PV codes (default: 'PV')
    
    Returns:
        pandas DataFrame: DataFrame with an additional Branch_Name column
    
    Example:
        >>> df = map_branch_names(sales_df)
        >>> # Now df has both 'PV' and 'Branch_Name' columns
    """
    df_copy = df.copy()
    
    # Handle PV column - add PV prefix if not present
    if pv_column in df_copy.columns:
        def format_pv_code(pv):
            pv_str = str(pv).strip()
            # If doesn't start with PV, add it
            if not pv_str.startswith('PV'):
                pv_str = 'PV' + pv_str
            return pv_str
        
        df_copy['Branch_Name'] = df_copy[pv_column].map(lambda x: get_branch_name(format_pv_code(x)))
    else:
        # If PV column doesn't exist, just return original df
        return df_copy
    
    return df_copy

# ============================================================================
# END PV TO BRANCH NAME MAPPING
# ============================================================================

# ============================================================================
# CLIENT CODE TO CLIENT NAME MAPPING
# ============================================================================

CLIENT_NAME_MAPPING = {
    'C000494': 'MONTE CAR',
    'C004494': 'AJEFS',
    'C000344': 'LOGOS EQUIPEMENT',
    'C038541': 'MEGAUTO'
}

def get_client_name(client_code):
    """
    Get the client name for a given client code.
    
    Args:
        client_code (str): The client code (e.g., 'C000494')
    
    Returns:
        str: The client name, or the original client code if not found
    
    Examples:
        >>> get_client_name('C000494')
        'MONTE CAR'
        >>> get_client_name('C004494')
        'AJEFS'
        >>> get_client_name('C999999')
        'C999999'
    """
    return CLIENT_NAME_MAPPING.get(client_code, client_code)

def map_client_codes(df, client_column='Cliente', name_column='Client_Name'):
    """
    Add a Client_Name column to a DataFrame based on client codes.
    Uses column N if available, otherwise uses CLIENT_NAME_MAPPING.
    
    Args:
        df: pandas DataFrame containing client data
        client_column (str): Name of the column containing client codes (default: 'Cliente')
        name_column (str): Name of the new column to create (default: 'Client_Name')
    
    Returns:
        pandas DataFrame: DataFrame with an additional Client_Name column
    
    Example:
        >>> df = map_client_codes(sales_df, client_column='Cliente')
        >>> # Now df has both 'Cliente' and 'Client_Name' columns
    """
    df_copy = df.copy()
    
    # First try to use column N if it exists
    if 'N' in df_copy.columns:
        df_copy[name_column] = df_copy['N']
        
        # For any empty/null names, use CLIENT_NAME_MAPPING
        import pandas as pd
        mask = df_copy[name_column].isna() | (df_copy[name_column].astype(str).str.strip() == '')
        df_copy.loc[mask, name_column] = df_copy.loc[mask, client_column].map(lambda x: get_client_name(str(x)))
    else:
        # No column N, use mapping directly
        df_copy[name_column] = df_copy[client_column].map(lambda x: get_client_name(str(x)))
    
    # Final fallback to client code
    df_copy[name_column] = df_copy[name_column].fillna(df_copy[client_column])
    
    return df_copy

# ============================================================================
# END CLIENT CODE TO CLIENT NAME MAPPING
# ============================================================================

# Data structure requirements
REQUIRED_COLUMNS = {
    'sales': ['Oper', 'M', 'PV', 'P.Liq Total', 'Custo Total', 'DT', 'Quantidad'],
    'users': ['Código', 'Nome']
}

NUMERIC_COLUMNS = ['P.Liq Total', 'Custo Total', 'Quantidad', 'Preço Custo']

# ============================================================================
# NEW: COLUMN MAPPINGS FOR TOP CLIENTS AND PRODUCTS
# ============================================================================
# Updated to match vendasmes.csv structure

COLUMN_MAPPINGS = {
    # Sales and financial columns
    'sales': 'P.Liq Total',         # Total sales value column
    'margin': 'GP',                  # Profit margin value
    'cost': 'Custo Total',           # Cost column
    'gp_percent': 'GP%',             # Gross profit percentage (calculated)
    
    # Identification columns - UPDATED TO MATCH YOUR CSV
    'client': 'Cliente',             # ✓ Client code column
    'client_name': 'Client_Name',    # Client name (mapped from Cliente)
    'product': 'Desc',               # ✓ Product description column (Desc, not Produto!)
    'salesperson': 'Oper',           # Salesperson/operator code
    'pv': 'PV',                      # Point of sale identifier
    'branch': 'Branch',              # Branch name (mapped from PV)
    'brand_indicator': 'M',          # Brand indicator column
    'department': 'D',               # Department
    'department_type': 'DT',         # Department Type code (1, 2, 3, 6, 7)
    'department_name': 'Department', # Department name (mapped from DT)
    
    # Date and quantity columns
    'date': 'DT',                    # Transaction date
    'quantity': 'Quantidad',         # Quantity sold
}

# ============================================================================
# NEW: TOP N SETTINGS
# ============================================================================

TOP_N_SETTINGS = {
    'top_clients': 5,      # Number of top clients to show
    'top_products': 5,     # Number of top products to show
    'top_salespersons': 10 # Number of top salespersons to show
}

# Styling and formatting - UPDATED FOR NO DECIMALS
CURRENCY_SETTINGS = {
    'symbol': 'Kz',
    'decimal_places': 0,  # Changed from 2 to 0 - NO DECIMALS
    'thousands_separator': ',',
    'decimal_separator': '.',
    'use_decimals': False  # Global setting to disable decimals
}

# NUMBER FORMATTING SETTINGS
NUMBER_FORMAT_SETTINGS = {
    'currency_no_decimals': True,  # Remove decimals from all currency values
    'percentage_no_decimals': True,  # Remove decimals from percentages (15% instead of 15.25%)
    'round_all_calculations': True,  # Round all calculations to whole numbers
    'margin_percentage_decimals': 0,  # Number of decimal places for margin percentages
    'chart_no_decimals': True,  # Remove decimals from chart labels and values
    'chart_currency_format': '#{value:,.0f} Kz',  # Chart currency format without decimals
    'chart_percentage_format': '{value:.0f}%'  # Chart percentage format without decimals
}

EXCEL_STYLES = {
    'header_color_start': "2E86C1",
    'header_color_end': "5DADE2",
    'header_font_color': "FFFFFF",
    'total_color': "D9D9D9",
    'good_margin_color': "C6EFCE",
    'bad_margin_color': "FFC7CE",
    'outlier_margin_color': "FFEB3B",
    'title_color': "1F4E78",
    'accent_color': "E6B8B7",
    'chart_color': "4472C4"
}

# Business rules - FIXED: Changed to decimal format (0.44 = 44%)
BUSINESS_RULES = {
    'good_margin_threshold': 0.44,   # 44% - Changed from 44.0 to 0.44
    'bad_margin_threshold': 0.35,    # 35% - Changed from 35.0 to 0.35
    'max_margin_threshold': 1.00     # 100% - Changed from 100.0 to 1.00
}

# Report configuration
REPORT_SETTINGS = {
    'show_zero_sales': True,
    'sort_by_sales': True,
    'include_summary': True,
    'include_salesperson_analysis': True,
    'include_charts': True,
    'include_brand_analysis': True,
    'include_pv_analysis': True,
    'include_brand_pv_analysis': False,
    'include_pivot_table': True,
    'include_pv_dt_analysis': True,
    'include_target_comparison': True,  # Enable/disable target vs actual comparison
    'include_brand_target_comparison': False,  # Enable/disable brand-PV target comparison
    'include_top_clients': True,        # NEW: Enable top clients in email
    'include_top_products': True,       # NEW: Enable top products in email
    'use_branch_names': True,           # NEW: Use branch names instead of PV codes in reports
    'use_client_names': True,           # NEW: Use client names instead of client codes in reports
    'use_department_names': True,       # NEW: Use department names instead of DT codes in reports
    'include_date_pv_marca_analysis': True,  # Enable Date x PV analysis
}

# BRAND TARGETS COMPARISON SETTINGS - FIXED: Changed to percentage values
BRAND_TARGET_SETTINGS = {
    'excellent_threshold': 110.0,  # Performance >= 110% = Excellent (Green)
    'good_threshold': 100.0,       # Performance >= 100% = Good (Blue)
    'warning_threshold': 80.0,     # Performance >= 80% = Warning (Yellow)
    # Performance < 80% = Poor (Red)
    'enable_color_coding': True,   # Enable color coding in Excel
    'show_variance_colors': True,  # Show positive/negative variance in different colors
}

# Constants
BRAND_ORDER = ['Toyota', 'Hino', 'Pneus', 'Sinotruk', 'Não Identificado']
DEFAULT_BRAND_NAME = 'Não Identificado'

# UTILITY FUNCTIONS FOR NUMBER FORMATTING
def format_currency(value, use_decimals=None):
    """Format currency values according to global settings"""
    if use_decimals is None:
        use_decimals = not NUMBER_FORMAT_SETTINGS['currency_no_decimals']
    
    if use_decimals:
        return f"{value:,.2f} {CURRENCY_SETTINGS['symbol']}"
    else:
        return f"{int(round(value)):,} {CURRENCY_SETTINGS['symbol']}"

def format_percentage(value, use_decimals=None):
    """Format percentage values according to global settings"""
    if use_decimals is None:
        use_decimals = not NUMBER_FORMAT_SETTINGS['percentage_no_decimals']
    
    if use_decimals:
        return f"{value:.2f}%"
    else:
        return f"{int(round(value))}%"

def round_if_enabled(value):
    """Round value to whole number if global rounding is enabled"""
    if NUMBER_FORMAT_SETTINGS['round_all_calculations']:
        return round(value)
    else:
        return value

# ============================================================================
# DIRECTORY CREATION
# ============================================================================

def ensure_directories():
    """Create necessary directories if they don't exist"""
    directories = [
        FILE_PATHS['output_directory'],
        FILE_PATHS['temp_image_directory'],
        FILE_PATHS['log_directory']
    ]
    
    for directory in directories:
        if directory and not os.path.exists(directory):
            try:
                os.makedirs(directory, exist_ok=True)
            except Exception as e:
                print(f"Warning: Could not create directory {directory}: {e}")

# Create directories on import
ensure_directories()