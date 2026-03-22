#!/usr/bin/env python3
"""
Brand-PV Target Comparison Module
Compares actual sales by brand and PV against targets by brand and PV
"""

import pandas as pd
import numpy as np
import logging
from config import *

class BrandPVTargetAnalyzer:
    """Analyze performance by Brand and PV against targets"""
    
    def __init__(self, sales_data, brand_targets_data):
        self.df_sales = sales_data
        self.df_brand_targets = brand_targets_data
        self.logger = logging.getLogger(__name__)
        self.brand_mapping = {
            'T': 'Toyota', 'Z': 'Toyota', 'H': 'Hino',
            'P': 'Tyres', 'G': 'Tyres', 'B': 'Tyres', 'M': 'Tyres', 'Q': 'Tyres',
            'S': 'Sino'
        }

    def load_and_clean_brand_targets(self, brand_targets_file):
        """Load and clean brand targets data from CSV"""
        try:
            self.logger.info("Loading brand targets data...")
            
            # Load the data
            df = pd.read_csv(brand_targets_file, sep=';', encoding='utf-8-sig')
            
            # Detect the structure - find PV rows and brand columns
            processed_data = []
            
            for _, row in df.iterrows():
                pv = str(row.iloc[0]).strip()  # First column should be PV
                if pv.startswith('PV') or pv.isdigit():
                    pv_clean = pv.replace('PV', '').strip()
                    
                    # Extract brand targets (assuming columns: PV, Toyota, Hino, Tyres, Sino)
                    brands = ['Toyota', 'Hino', 'Tyres', 'Sino']
                    for i, brand in enumerate(brands):
                        if i + 1 < len(row) and pd.notna(row.iloc[i + 1]):
                            target_value = self._parse_number(row.iloc[i + 1])
                            if target_value > 0:
                                processed_data.append({
                                    'PV': pv_clean,
                                    'Brand': brand,
                                    'Target_Sales': target_value
                                })
            
            self.df_brand_targets = pd.DataFrame(processed_data)
            self.logger.info(f"Loaded {len(self.df_brand_targets)} brand-PV target combinations")
            return True
            
        except Exception as e:
            self.logger.error(f"Error loading brand targets: {str(e)}")
            return False

    def _parse_number(self, value):
        """Parse numbers that might have spaces or formatting"""
        try:
            if pd.isna(value):
                return 0
            # Convert to string and clean
            clean_str = str(value).replace(' ', '').replace(',', '').replace('.', '')
            return float(clean_str) if clean_str.isdigit() else 0
        except:
            return 0

    def analyze_brand_pv_performance(self):
        """Analyze actual vs target performance by brand and PV"""
        try:
            self.logger.info("Analyzing brand-PV performance...")
            
            # Aggregate actual sales by PV and Brand
            actual_sales = self.df_sales.groupby(['PV', 'Marca']).agg({
                'P.Liq Total': 'sum',
                'Custo Total': 'sum',
                'Quantidad': 'sum'
            }).reset_index()
            
            actual_sales.columns = ['PV', 'Brand', 'Actual_Sales', 'Actual_Cost', 'Actual_Quantity']
            actual_sales['PV'] = actual_sales['PV'].astype(str)
            
            # Merge with targets
            comparison = pd.merge(
                self.df_brand_targets, 
                actual_sales, 
                on=['PV', 'Brand'], 
                how='outer'
            )
            
            # Fill missing values
            comparison['Target_Sales'] = comparison['Target_Sales'].fillna(0)
            comparison['Actual_Sales'] = comparison['Actual_Sales'].fillna(0)
            comparison['Actual_Cost'] = comparison['Actual_Cost'].fillna(0)
            comparison['Actual_Quantity'] = comparison['Actual_Quantity'].fillna(0)
            
            # Calculate performance metrics
            comparison['Variance'] = comparison['Actual_Sales'] - comparison['Target_Sales']
            comparison['Performance_%'] = np.where(
                comparison['Target_Sales'] > 0,
                (comparison['Actual_Sales'] / comparison['Target_Sales'] * 100).round(2),
                0
            )
            
            # Calculate margin
            comparison['Margin_Value'] = comparison['Actual_Sales'] - comparison['Actual_Cost']
            comparison['Margin_%'] = np.where(
                comparison['Actual_Sales'] > 0,
                (comparison['Margin_Value'] / comparison['Actual_Sales'] * 100).round(2),
                0
            )
            
            # Add performance categories
            comparison['Performance_Category'] = comparison['Performance_%'].apply(self._categorize_performance)
            
            # Sort by PV and Brand
            comparison = comparison.sort_values(['PV', 'Brand'])
            
            self.logger.info(f"Brand-PV analysis completed for {len(comparison)} combinations")
            return comparison
            
        except Exception as e:
            self.logger.error(f"Error in brand-PV analysis: {str(e)}")
            raise

    def _categorize_performance(self, performance):
        """Categorize performance level"""
        if performance >= 110:
            return 'Excellent'
        elif performance >= 100:
            return 'Good'
        elif performance >= 80:
            return 'Warning'
        else:
            return 'Poor'

    def create_brand_summary(self, comparison_data):
        """Create summary by brand across all PVs"""
        try:
            brand_summary = comparison_data.groupby('Brand').agg({
                'Target_Sales': 'sum',
                'Actual_Sales': 'sum',
                'Variance': 'sum',
                'Actual_Cost': 'sum',
                'Actual_Quantity': 'sum'
            }).reset_index()
            
            # Calculate overall performance
            brand_summary['Performance_%'] = np.where(
                brand_summary['Target_Sales'] > 0,
                (brand_summary['Actual_Sales'] / brand_summary['Target_Sales'] * 100).round(2),
                0
            )
            
            # Calculate margin
            brand_summary['Margin_Value'] = brand_summary['Actual_Sales'] - brand_summary['Actual_Cost']
            brand_summary['Margin_%'] = np.where(
                brand_summary['Actual_Sales'] > 0,
                (brand_summary['Margin_Value'] / brand_summary['Actual_Sales'] * 100).round(2),
                0
            )
            
            brand_summary['Performance_Category'] = brand_summary['Performance_%'].apply(self._categorize_performance)
            
            # Sort by performance
            brand_summary = brand_summary.sort_values('Performance_%', ascending=False)
            
            return brand_summary
            
        except Exception as e:
            self.logger.error(f"Error creating brand summary: {str(e)}")
            raise

    def create_pv_summary(self, comparison_data):
        """Create summary by PV across all brands"""
        try:
            pv_summary = comparison_data.groupby('PV').agg({
                'Target_Sales': 'sum',
                'Actual_Sales': 'sum',
                'Variance': 'sum',
                'Actual_Cost': 'sum',
                'Actual_Quantity': 'sum'
            }).reset_index()
            
            # Calculate overall performance
            pv_summary['Performance_%'] = np.where(
                pv_summary['Target_Sales'] > 0,
                (pv_summary['Actual_Sales'] / pv_summary['Target_Sales'] * 100).round(2),
                0
            )
            
            # Calculate margin
            pv_summary['Margin_Value'] = pv_summary['Actual_Sales'] - pv_summary['Actual_Cost']
            pv_summary['Margin_%'] = np.where(
                pv_summary['Actual_Sales'] > 0,
                (pv_summary['Margin_Value'] / pv_summary['Actual_Sales'] * 100).round(2),
                0
            )
            
            pv_summary['Performance_Category'] = pv_summary['Performance_%'].apply(self._categorize_performance)
            
            # Sort by PV number
            pv_summary['PV_num'] = pd.to_numeric(pv_summary['PV'], errors='coerce')
            pv_summary = pv_summary.sort_values('PV_num').drop('PV_num', axis=1)
            
            return pv_summary
            
        except Exception as e:
            self.logger.error(f"Error creating PV summary: {str(e)}")
            raise

    def create_performance_matrix(self, comparison_data):
        """Create performance matrix showing Brand vs PV performance"""
        try:
            # Create performance matrix
            performance_matrix = comparison_data.pivot_table(
                index='Brand',
                columns='PV',
                values='Performance_%',
                fill_value=0
            ).round(2)
            
            # Create sales matrix
            sales_matrix = comparison_data.pivot_table(
                index='Brand',
                columns='PV',
                values='Actual_Sales',
                fill_value=0
            ).round(0)
            
            # Create target matrix
            target_matrix = comparison_data.pivot_table(
                index='Brand',
                columns='PV',
                values='Target_Sales',
                fill_value=0
            ).round(0)
            
            return performance_matrix, sales_matrix, target_matrix
            
        except Exception as e:
            self.logger.error(f"Error creating performance matrix: {str(e)}")
            raise

def create_sample_brand_targets_file():
    """Create sample brand targets file based on the provided data"""
    sample_data = """PV;Toyota;Hino;Tyres;Sino
20;384144000;2500000;19172300;0
60;303151000;1250000;17319770;0
70;179135000;3750000;13614710;0
75;218173000;4250000;6822100;0
80;28191000;8750000;30974530;1667000
87;264662000;4500000;6204590;0"""
    
    with open('brand_targets.csv', 'w', encoding='utf-8-sig') as f:
        f.write(sample_data)
    
    print("✅ Sample brand_targets.csv created!")
    return True