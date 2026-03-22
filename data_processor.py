#!/usr/bin/env python3
"""
Data processing module for Sales Report Generator
CORRECTED: Handles European format with SPACES (177 602,96)
FIXED: Merges Nome column from users data into sales data
UPDATED: Creates Department column while preserving original DT codes
"""

import pandas as pd
import numpy as np
import os
import logging
from config import *

class DataProcessor:
    """Handle data loading, cleaning, and processing"""
    
    def __init__(self):
        self.script_dir = os.path.dirname(os.path.abspath(__file__))
        self.sales_file = os.path.join(self.script_dir, FILE_PATHS['sales_data'])
        self.users_file = os.path.join(self.script_dir, FILE_PATHS['users_data'])
        self.sales_column = None
        self.df_vendas = None
        self.df_users = None
        self.user_map = {}
        self.logger = logging.getLogger(__name__)

    def load_data(self) -> bool:
        """Load and clean data from CSV files"""
        try:
            if not os.path.exists(self.sales_file):
                raise FileNotFoundError(f"Sales file not found at: {self.sales_file}")
            if not os.path.exists(self.users_file):
                raise FileNotFoundError(f"Users file not found at: {self.users_file}")

            self.df_vendas = pd.read_csv(self.sales_file, **CSV_SETTINGS)
            self.df_users = pd.read_csv(self.users_file, **CSV_SETTINGS)

            # Determine sales column
            self.sales_column = next((col for col in ['P.Liq Total', 'Preço Líquido'] 
                                    if col in self.df_vendas.columns), 'P.Liq Total')
            REQUIRED_COLUMNS['sales'][3] = self.sales_column
            self.logger.info(f"Using sales column: {self.sales_column}")

            # Validate required columns
            self._validate_columns()
            
            # Clean numeric columns
            self._clean_numeric_columns()
            
            # Clean operator codes
            self.df_vendas['Oper'] = self._clean_operator_code(self.df_vendas['Oper'])
            self.df_users['Código'] = self._clean_operator_code(self.df_users['Código'])

            # Map brands
            self.df_vendas['Marca'] = self.df_vendas['M'].apply(self.map_brand)
            
            # ================================================================
            # ✓✓✓ CRITICAL FIX: Create Department column while preserving DT
            # ================================================================
            self.logger.info(f"Processing DT column and creating Department mapping...")
            
            # Clean DT column first
            if 'DT' in self.df_vendas.columns:
                # Convert to string and strip whitespace
                self.df_vendas['DT'] = self.df_vendas['DT'].astype(str).str.strip()
                
                # ✓ Remove decimal formatting (,00) from DT values
                # CSV has '1,00', '2,00' but mapping expects '1', '2'
                self.df_vendas['DT'] = self.df_vendas['DT'].str.replace(',00', '', regex=False)
                self.df_vendas['DT'] = self.df_vendas['DT'].str.replace('.00', '', regex=False)
                self.df_vendas['DT'] = self.df_vendas['DT'].str.replace('.0', '', regex=False)
                
                # Log original DT values
                original_dt_values = self.df_vendas['DT'].unique()
                self.logger.info(f"  Original DT values in data: {sorted([str(v) for v in original_dt_values if str(v) not in ['nan', 'None', '']])}")
                
                # Replace empty strings and 'nan' with 'Unknown'
                self.df_vendas['DT'] = self.df_vendas['DT'].replace(['', 'nan', 'None'], 'Unknown')
                
                # Create Department column by mapping DT codes to names
                # This PRESERVES the original DT column
                self.df_vendas['Department'] = self.df_vendas['DT'].map(DEPARTMENT_MAPPING)
                
                # Fill unmapped values with 'Sem Departamento'
                unmapped_count = self.df_vendas['Department'].isna().sum()
                if unmapped_count > 0:
                    self.logger.warning(f"  ⚠️  {unmapped_count} records have unmapped DT codes")
                    unmapped_codes = self.df_vendas[self.df_vendas['Department'].isna()]['DT'].unique()
                    self.logger.warning(f"  Unmapped DT codes: {list(unmapped_codes)}")
                
                self.df_vendas['Department'].fillna('Sem Departamento', inplace=True)
                
                # Log department distribution
                dept_counts = self.df_vendas['Department'].value_counts()
                self.logger.info(f"  ✓ Department distribution:")
                for dept, count in dept_counts.items():
                    self.logger.info(f"    {dept}: {count} records")
                
                self.logger.info(f"  ✓ DT column preserved: {self.df_vendas['DT'].unique()}")
                self.logger.info(f"  ✓ Department column created: {self.df_vendas['Department'].unique()}")
            else:
                self.logger.warning("  ⚠️ DT column not found in data")
                self.df_vendas['DT'] = 'Unknown'
                self.df_vendas['Department'] = 'Sem Departamento'
            # ================================================================

            # Create user mapping
            self.user_map = dict(zip(self.df_users['Código'], self.df_users['Nome']))
            
            # ================================================================
            # ✓ CRITICAL FIX: Merge Nome into sales data
            # ================================================================
            self.logger.info(f"Merging user names from users file...")
            self.logger.info(f"  Sales records before merge: {len(self.df_vendas)}")
            self.logger.info(f"  Unique Oper codes in sales: {self.df_vendas['Oper'].nunique()}")
            self.logger.info(f"  User names available: {len(self.df_users)}")
            
            self.df_vendas = self.df_vendas.merge(
                self.df_users[['Código', 'Nome']], 
                left_on='Oper', 
                right_on='Código', 
                how='left'
            )
            
            # Fill missing names with 'Unknown'
            missing_names = self.df_vendas['Nome'].isna().sum()
            if missing_names > 0:
                self.logger.warning(f"  ⚠️  {missing_names} records without matching user names")
            
            self.df_vendas['Nome'].fillna('Unknown', inplace=True)
            
            matched_users = len(self.df_vendas[self.df_vendas['Nome'] != 'Unknown'])
            self.logger.info(f"  ✓ Merged user names: {matched_users} records matched")
            self.logger.info(f"  ✓ Nome column added to sales data")
            # ================================================================
            
            self.logger.info("Data loaded and processed successfully")
            return True

        except Exception as e:
            self.logger.error("Error loading data: %s", str(e))
            raise

    def _validate_columns(self):
        """Validate required columns exist"""
        missing_cols = {
            'sales': [col for col in REQUIRED_COLUMNS['sales'] if col not in self.df_vendas.columns],
            'users': [col for col in REQUIRED_COLUMNS['users'] if col not in self.df_users.columns]
        }
        
        for data_type, cols in missing_cols.items():
            if cols:
                available = list(self.df_vendas.columns if data_type == 'sales' else self.df_users.columns)
                self.logger.error(f"Missing {data_type} columns: {cols}. Available: {available}")
                raise ValueError(f"Missing required columns for {data_type}")

    def _clean_numeric_columns(self):
        """Clean and convert numeric columns - handles European format with spaces"""
        for col in NUMERIC_COLUMNS:
            if col in self.df_vendas.columns:
                # Convert to string first
                series = self.df_vendas[col].astype(str)
                
                # Remove any non-numeric characters except . , and -
                # This handles formats like: 177 602,96 or 1.234,56 or 1234.56
                series = series.str.strip()
                series = series.str.replace(' ', '')  # ← CRITICAL: Remove spaces EXPLICITLY
                series = series.str.replace(r'[^\d.,-]', '', regex=True)  # Remove other non-numeric
                
                # Convert European format: 1.234,56 -> 1234.56
                # Need to handle both . and , as separators
                def convert_european(val):
                    if val == '' or val == 'nan':
                        return np.nan
                    # If has both . and , then . is thousands and , is decimal
                    if '.' in val and ',' in val:
                        val = val.replace('.', '')  # Remove thousands separator
                        val = val.replace(',', '.')  # Replace decimal separator
                    # If has only , then it's decimal
                    elif ',' in val:
                        val = val.replace(',', '.')
                    # If has only . and appears to be decimal (less than 3 digits after)
                    # we leave it as is
                    return val
                
                series = series.apply(convert_european)
                
                # Convert to numeric
                self.df_vendas[col] = pd.to_numeric(series, errors='coerce')
                
                # Log and fill NaN
                nan_count = self.df_vendas[col].isna().sum()
                if nan_count > 0:
                    self.logger.warning(f"Non-numeric values in {col}: {nan_count} values, replaced with NaN")
                    self.df_vendas[col].fillna(0, inplace=True)

    def _clean_operator_code(self, series):
        """Clean operator codes"""
        return (
            series.astype(str)
            .str.replace(',', '.')
            .str.extract(r'(\d+)')[0]
            .astype(float)
            .astype('Int64')
        )

    def map_brand(self, codigo_marca):
        """Map brand codes to brand names"""
        if pd.isna(codigo_marca) or codigo_marca == '':
            return DEFAULT_BRAND_NAME
        codigo = str(codigo_marca).upper().strip()
        return BRAND_MAPPING.get(codigo, f'Outros ({codigo})')

    def get_sales_data(self):
        """Get processed sales data"""
        return self.df_vendas.copy()

    def get_users_data(self):
        """Get processed users data"""
        return self.df_users.copy()

    def get_user_mapping(self):
        """Get user ID to name mapping"""
        return self.user_map.copy()

    def get_sales_column(self):
        """Get the name of the sales column"""
        return self.sales_column