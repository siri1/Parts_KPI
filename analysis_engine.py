#!/usr/bin/env python3
"""
Analysis Engine for Sales Report Generator
UPDATED: Enhanced Executive Summary with detailed brand breakdown (Toyota, Hino, Pneus, SINOTRUK)
"""

import pandas as pd
import numpy as np
import logging
from config import (
    BUSINESS_RULES, 
    REPORT_SETTINGS,
    map_department_type,
    DEPARTMENT_MAPPING
)

class AnalysisEngine:
    """Performs all sales data analysis and calculations"""
    
    def __init__(self, data_processor):
        self.data_processor = data_processor
        self.logger = logging.getLogger(__name__)
        self.sales_column = data_processor.get_sales_column()
    
    def analyze_by_salesperson(self):
        """Analyze sales by salesperson"""
        try:
            df_vendas = self.data_processor.get_sales_data()
            
            # Group by salesperson
            vendas_vendedor = df_vendas.groupby('Nome').agg({
                self.sales_column: 'sum',
                'Custo Total': 'sum',
                'Quantidad': 'sum'
            }).reset_index()
            
            # Calculate margins
            vendas_vendedor['Margem Valor'] = vendas_vendedor[self.sales_column] - vendas_vendedor['Custo Total']
            vendas_vendedor['Margem GP%'] = (
                (vendas_vendedor['Margem Valor'] / vendas_vendedor[self.sales_column]) * 100
            ).fillna(0).round(0).astype(int)
            
            # Sort by sales
            vendas_vendedor = vendas_vendedor.sort_values(self.sales_column, ascending=False)
            
            # Rename columns for display
            vendas_vendedor = vendas_vendedor.rename(columns={
                self.sales_column: 'Vendas',
                'Custo Total': 'Custo',
                'Quantidad': 'Quantidade'
            })
            
            self.logger.info(f"Analyzed {len(vendas_vendedor)} salespersons")
            return vendas_vendedor
            
        except Exception as e:
            self.logger.error(f"Error analyzing by salesperson: {str(e)}")
            raise
    
    def analyze_by_brand_and_pv(self):
        """Analyze sales by brand and PV"""
        try:
            df_vendas = self.data_processor.get_sales_data()
            
            # By brand (Marca)
            vendas_marca = df_vendas.groupby('Marca').agg({
                self.sales_column: 'sum',
                'Custo Total': 'sum',
                'Quantidad': 'sum'
            }).reset_index()
            
            vendas_marca['Margem Valor'] = vendas_marca[self.sales_column] - vendas_marca['Custo Total']
            vendas_marca['Margem GP%'] = (
                (vendas_marca['Margem Valor'] / vendas_marca[self.sales_column]) * 100
            ).fillna(0).round(0).astype(int)
            
            # By PV
            vendas_pv = df_vendas.groupby('PV').agg({
                self.sales_column: 'sum',
                'Custo Total': 'sum',
                'Quantidad': 'sum'
            }).reset_index()
            
            vendas_pv['Margem Valor'] = vendas_pv[self.sales_column] - vendas_pv['Custo Total']
            vendas_pv['Margem GP%'] = (
                (vendas_pv['Margem Valor'] / vendas_pv[self.sales_column]) * 100
            ).fillna(0).round(0).astype(int)
            
            # By brand and PV
            vendas_marca_pv = df_vendas.groupby(['Marca', 'PV']).agg({
                self.sales_column: 'sum',
                'Custo Total': 'sum',
                'Quantidad': 'sum'
            }).reset_index()
            
            self.logger.info(f"Analyzed {len(vendas_marca)} brands, {len(vendas_pv)} PVs")
            return vendas_marca, vendas_pv, vendas_marca_pv
            
        except Exception as e:
            self.logger.error(f"Error analyzing by brand/PV: {str(e)}")
            raise
    
    def create_brand_pv_pivot(self):
        """Create pivot tables for brand x PV"""
        try:
            df_vendas = self.data_processor.get_sales_data()
            
            # Sales pivot
            pivot_vendas = pd.pivot_table(
                df_vendas,
                values=self.sales_column,
                index='Marca',
                columns='PV',
                aggfunc='sum',
                fill_value=0
            )
            
            # Add TOTAL column and row
            pivot_vendas['TOTAL'] = pivot_vendas.sum(axis=1)
            pivot_vendas.loc['TOTAL'] = pivot_vendas.sum(axis=0)
            
            # Margin pivot
            df_vendas_margin = df_vendas.copy()
            df_vendas_margin['Margem Valor'] = df_vendas_margin[self.sales_column] - df_vendas_margin['Custo Total']
            df_vendas_margin['Margem GP%'] = (
                (df_vendas_margin['Margem Valor'] / df_vendas_margin[self.sales_column]) * 100
            ).fillna(0)
            
            pivot_margem = pd.pivot_table(
                df_vendas_margin,
                values='Margem GP%',
                index='Marca',
                columns='PV',
                aggfunc='mean',
                fill_value=0
            )
            
            # Round margins
            pivot_margem = pivot_margem.round(0).astype(int)
            
            self.logger.info(f"Created pivot tables: {pivot_vendas.shape}")
            return pivot_vendas, pivot_margem
            
        except Exception as e:
            self.logger.error(f"Error creating pivot tables: {str(e)}")
            raise
    
    def create_executive_summary(self, df_vendedor, vendas_marca, vendas_pv):
        """Create executive summary with KPIs and detailed brand breakdown (including SINOTRUK)"""
        try:
            df_vendas = self.data_processor.get_sales_data()
            
            # Calculate totals
            total_vendas = df_vendas[self.sales_column].sum()
            total_custo = df_vendas['Custo Total'].sum()
            total_quantidade = df_vendas['Quantidad'].sum()
            margem_total = total_vendas - total_custo
            gp_percent = (margem_total / total_vendas * 100) if total_vendas > 0 else 0
            
            # Top performers
            top_vendedor = df_vendedor.iloc[0]['Nome'] if len(df_vendedor) > 0 else 'N/A'
            top_vendedor_vendas = df_vendedor.iloc[0]['Vendas'] if len(df_vendedor) > 0 else 0
            
            top_marca = vendas_marca.sort_values(self.sales_column, ascending=False).iloc[0]['Marca'] if len(vendas_marca) > 0 else 'N/A'
            top_marca_vendas = vendas_marca.sort_values(self.sales_column, ascending=False).iloc[0][self.sales_column] if len(vendas_marca) > 0 else 0
            
            top_pv = vendas_pv.sort_values(self.sales_column, ascending=False).iloc[0]['PV'] if len(vendas_pv) > 0 else 'N/A'
            top_pv_vendas = vendas_pv.sort_values(self.sales_column, ascending=False).iloc[0][self.sales_column] if len(vendas_pv) > 0 else 0
            
            # Overall KPI evaluation
            if gp_percent >= BUSINESS_RULES['good_margin_threshold']:
                overall_kpi_status = "🟢 EXCELENTE"
            elif gp_percent >= BUSINESS_RULES['bad_margin_threshold']:
                overall_kpi_status = "🔵 BOM"
            else:
                overall_kpi_status = "🔴 CRÍTICO"
            
            # Build summary data
            summary_rows = []
            
            # Overall metrics
            summary_rows.extend([
                {'Métrica': 'Vendas Totais', 'Valor': int(round(total_vendas))},
                {'Métrica': 'Custo Total', 'Valor': int(round(total_custo))},
                {'Métrica': 'Margem Total (%)', 'Valor': gp_percent},
                {'Métrica': 'KPI: Margem', 'Valor': overall_kpi_status},
                {'Métrica': 'Quantidade Total', 'Valor': int(round(total_quantidade))},
                {'Métrica': 'Número de Vendedores', 'Valor': len(df_vendedor)},
                {'Métrica': 'Número de Marcas', 'Valor': len(vendas_marca)},
                {'Métrica': 'Número de Pontos de Venda', 'Valor': len(vendas_pv)},
                {'Métrica': '', 'Valor': ''},
            ])
            
            # ✓ ENHANCED: Detailed brand breakdown section (ALL brands including SINOTRUK)
            summary_rows.append({'Métrica': 'VENDAS POR MARCA', 'Valor': ''})
            
            # ✓ SORT BRANDS IN SPECIFIC ORDER: Toyota, Hino, Pneus, SINOTRUK
            BRAND_ORDER = ['TOYOTA', 'HINO', 'PNEUS', 'SINOTRUK']
            
            def brand_sort_key(marca):
                """Sort brands by predefined order"""
                marca_upper = str(marca).upper().strip()
                # Normalize variations
                if marca_upper in ['SINOTRUK', 'SINO TRUCK', 'SINO-TRUCK']:
                    marca_upper = 'SINOTRUK'
                
                if marca_upper in BRAND_ORDER:
                    return (0, BRAND_ORDER.index(marca_upper))
                return (1, marca_upper)  # Unknown brands last, alphabetically
            
            # Sort brands by custom order
            vendas_marca_sorted = vendas_marca.copy()
            vendas_marca_sorted['_sort_key'] = vendas_marca_sorted['Marca'].apply(brand_sort_key)
            vendas_marca_sorted = vendas_marca_sorted.sort_values('_sort_key').drop('_sort_key', axis=1)
            
            self.logger.info(f"✓ Brands sorted in order: {vendas_marca_sorted['Marca'].tolist()}")
            
            # Add each brand's details in order: Toyota, Hino, Pneus, SINOTRUK
            for _, brand_row in vendas_marca_sorted.iterrows():
                brand_name = brand_row['Marca']
                brand_sales = brand_row[self.sales_column]
                brand_gp = brand_row['Margem GP%']
                
                # Determine KPI status for this brand
                if brand_gp >= BUSINESS_RULES['good_margin_threshold']:
                    brand_kpi = "🟢 EXCELENTE"
                elif brand_gp >= BUSINESS_RULES['bad_margin_threshold']:
                    brand_kpi = "🔵 BOM"
                else:
                    brand_kpi = "🔴 CRÍTICO"
                
                summary_rows.extend([
                    {'Métrica': f'{brand_name.upper()} - Vendas', 'Valor': int(round(brand_sales))},
                    {'Métrica': f'{brand_name.upper()} - GP%', 'Valor': brand_gp},
                    {'Métrica': f'{brand_name.upper()} - KPI', 'Valor': brand_kpi},
                ])
            
            summary_rows.append({'Métrica': '', 'Valor': ''})
            
            # Top performers section
            summary_rows.extend([
                {'Métrica': 'TOP PERFORMERS', 'Valor': ''},
                {'Métrica': 'Top Vendedor', 'Valor': top_vendedor},
                {'Métrica': 'Vendas Top Vendedor', 'Valor': int(round(top_vendedor_vendas))},
                {'Métrica': 'Top Marca', 'Valor': top_marca},
                {'Métrica': 'Vendas Top Marca', 'Valor': int(round(top_marca_vendas))},
                {'Métrica': 'Top Ponto de Venda', 'Valor': f'PV {top_pv}'},
                {'Métrica': 'Vendas Top PV', 'Valor': int(round(top_pv_vendas))},
            ])
            
            resumo = pd.DataFrame(summary_rows)
            
            # Log which brands were included
            brand_names = vendas_marca['Marca'].tolist()
            self.logger.info(f"Executive summary created with brand breakdown: GP% = {gp_percent:.1f}%")
            self.logger.info(f"Brands included: {', '.join(brand_names)}")
            
            return resumo
            
        except Exception as e:
            self.logger.error(f"Error creating executive summary: {str(e)}")
            raise
    
    def analyze_pv_department(self):
        """Analyze sales by PV and Department Type with name mapping"""
        try:
            df_vendas = self.data_processor.get_sales_data()
            
            # Check if DT column exists
            if 'DT' not in df_vendas.columns:
                self.logger.warning("DT column not found in data")
                return None, None
            
            # Group by PV and DT
            vendas_pv_dt = df_vendas.groupby(['PV', 'DT']).agg({
                self.sales_column: 'sum',
                'Custo Total': 'sum',
                'Quantidad': 'sum'
            }).reset_index()
            
            # Convert DT to string and apply department mapping
            vendas_pv_dt['DT'] = vendas_pv_dt['DT'].astype(str).str.strip()
            
            self.logger.info(f"Before mapping - DT values: {sorted(vendas_pv_dt['DT'].unique())}")
            
            # Apply department mapping to add 'Department' column
            vendas_pv_dt = map_department_type(vendas_pv_dt)
            
            self.logger.info(f"✓ Department mapping applied")
            self.logger.info(f"  Columns after mapping: {vendas_pv_dt.columns.tolist()}")
            
            if 'Department' in vendas_pv_dt.columns:
                self.logger.info(f"  ✓ Department values: {vendas_pv_dt['Department'].unique()}")
            else:
                self.logger.error(f"  ✗ Department column NOT created by map_department_type!")
                # Create it manually as fallback
                from config import get_department_name, DEPARTMENT_MAPPING
                vendas_pv_dt['Department'] = vendas_pv_dt['DT'].apply(
                    lambda x: get_department_name(str(x))
                )
                # If still doesn't work, map directly
                if 'Department' not in vendas_pv_dt.columns or vendas_pv_dt['Department'].isna().all():
                    vendas_pv_dt['Department'] = vendas_pv_dt['DT'].map(DEPARTMENT_MAPPING)
                    vendas_pv_dt['Department'].fillna('Sem Departamento', inplace=True)
                self.logger.info(f"  ✓ Created Department column manually")
                self.logger.info(f"  ✓ Department values: {vendas_pv_dt['Department'].unique()}")
            
            # Calculate margins
            vendas_pv_dt['Margem Valor'] = vendas_pv_dt[self.sales_column] - vendas_pv_dt['Custo Total']
            vendas_pv_dt['Margem GP%'] = (
                (vendas_pv_dt['Margem Valor'] / vendas_pv_dt[self.sales_column]) * 100
            ).fillna(0).round(0).astype(int)
            
            # Rename for display
            vendas_pv_dt = vendas_pv_dt.rename(columns={
                self.sales_column: 'Vendas',
                'Custo Total': 'Custo',
                'Quantidad': 'Quantidade'
            })
            
            # Create pivot with 'Department' instead of 'DT'
            # ✓✓✓ FORCE Department column to exist and be used ✓✓✓
            if 'Department' not in vendas_pv_dt.columns:
                self.logger.warning("  ⚠️ Department column missing - creating it now!")
                from config import DEPARTMENT_MAPPING
                vendas_pv_dt['Department'] = vendas_pv_dt['DT'].map(DEPARTMENT_MAPPING)
                vendas_pv_dt['Department'].fillna('Sem Departamento', inplace=True)
                self.logger.info(f"  ✓ Created Department column: {vendas_pv_dt['Department'].unique()}")
            
            # Always use Department column (never DT)
            pivot_pv_dt = pd.pivot_table(
                vendas_pv_dt,
                values='Vendas',
                index='Department',  # ← ALWAYS use Department
                columns='PV',
                aggfunc='sum',
                fill_value=0
            )
            
            self.logger.info(f"✓ Pivot created with Department column")
            self.logger.info(f"  Pivot index (departments): {pivot_pv_dt.index.tolist()}")
            
            # Add totals
            pivot_pv_dt['TOTAL'] = pivot_pv_dt.sum(axis=1)
            pivot_pv_dt.loc['TOTAL'] = pivot_pv_dt.sum(axis=0)
            
            self.logger.info(f"PV x Department analysis completed: {len(vendas_pv_dt)} records")
            return vendas_pv_dt, pivot_pv_dt
            
        except Exception as e:
            self.logger.error(f"Error in PV x Department analysis: {str(e)}")
            import traceback
            traceback.print_exc()
            return None, None
    
    def analyze_pv_brand_actual_results(self):
        """Analyze PV x Brand actual results"""
        try:
            df_vendas = self.data_processor.get_sales_data()
            
            # Group by PV and Brand
            pv_brand_actual = df_vendas.groupby(['PV', 'Marca']).agg({
                self.sales_column: 'sum',
                'Custo Total': 'sum',
                'Quantidad': 'sum'
            }).reset_index()
            
            # Calculate margins
            pv_brand_actual['Margem Valor'] = pv_brand_actual[self.sales_column] - pv_brand_actual['Custo Total']
            pv_brand_actual['Margem GP%'] = (
                (pv_brand_actual['Margem Valor'] / pv_brand_actual[self.sales_column]) * 100
            ).fillna(0).round(0).astype(int)
            
            # Create pivot
            pivot_pv_brand = pd.pivot_table(
                pv_brand_actual,
                values=self.sales_column,
                index='PV',
                columns='Marca',
                aggfunc='sum',
                fill_value=0
            )
            
            # Add totals
            pivot_pv_brand['TOTAL'] = pivot_pv_brand.sum(axis=1)
            pivot_pv_brand.loc['TOTAL'] = pivot_pv_brand.sum(axis=0)
            
            self.logger.info(f"PV x Brand analysis completed")
            return pv_brand_actual, pivot_pv_brand
            
        except Exception as e:
            self.logger.error(f"Error in PV x Brand analysis: {str(e)}")
            return None, None
    
    def analyze_date_pv_sales(self):
        """Analyze sales by date and PV"""
        try:
            df_vendas = self.data_processor.get_sales_data()
            
            # Determine date column
            date_col = 'Dt moviment' if 'Dt moviment' in df_vendas.columns else 'Data'
            
            if date_col not in df_vendas.columns:
                self.logger.warning(f"Date column '{date_col}' not found")
                return None, None, None
            
            # Group by date and PV
            vendas_date_pv = df_vendas.groupby([date_col, 'PV']).agg({
                self.sales_column: 'sum',
                'Custo Total': 'sum',
                'Quantidad': 'sum'
            }).reset_index()
            
            # Calculate margins
            vendas_date_pv['Margem Valor'] = vendas_date_pv[self.sales_column] - vendas_date_pv['Custo Total']
            vendas_date_pv['Margem GP%'] = (
                (vendas_date_pv['Margem Valor'] / vendas_date_pv[self.sales_column]) * 100
            ).fillna(0).round(0).astype(int)
            
            # Create pivot by date and PV
            pivot_date_pv = pd.pivot_table(
                vendas_date_pv,
                values=self.sales_column,
                index=date_col,
                columns='PV',
                aggfunc='sum',
                fill_value=0
            )
            
            # Add totals
            pivot_date_pv['TOTAL'] = pivot_date_pv.sum(axis=1)
            pivot_date_pv.loc['TOTAL'] = pivot_date_pv.sum(axis=0)
            
            # Create brand pivot by date
            pivot_brand_daily = pd.pivot_table(
                df_vendas,
                values=self.sales_column,
                index=date_col,
                columns='Marca',
                aggfunc='sum',
                fill_value=0
            )
            
            pivot_brand_daily['TOTAL'] = pivot_brand_daily.sum(axis=1)
            pivot_brand_daily.loc['TOTAL'] = pivot_brand_daily.sum(axis=0)
            
            self.logger.info(f"Date x PV analysis completed: {len(vendas_date_pv)} records")
            return vendas_date_pv, pivot_date_pv, pivot_brand_daily
            
        except Exception as e:
            self.logger.error(f"Error in Date x PV analysis: {str(e)}")
            return None, None, None
    
    def analyze_date_pv_sales_by_department(self, department):
        """
        Analyze sales by date and PV for specific department (brand)
        UPDATED: Supports Toyota, Hino, Pneus, and SINOTRUK
        """
        try:
            df_vendas = self.data_processor.get_sales_data()
            
            # Filter by brand (M column or Marca column)
            # ENHANCED: Support both M column (first letter) and Marca column (full name)
            
            # Try filtering by M column first (T, H, P, S, etc.)
            if 'M' in df_vendas.columns:
                # Map department name to M column code
                dept_code_map = {
                    'Toyota': 'T',
                    'Hino': 'H',
                    'Pneus': 'P',
                    'SINOTRUK': 'S'  # NEW: SINOTRUK support
                }
                
                dept_code = dept_code_map.get(department, department[0] if department else None)
                
                if dept_code:
                    df_dept = df_vendas[df_vendas['M'] == dept_code].copy()
                    self.logger.info(f"Filtering by M column: {dept_code} for {department}")
                else:
                    df_dept = pd.DataFrame()
            else:
                self.logger.warning("M column not found, trying Marca column")
                df_dept = pd.DataFrame()
            
            # Fallback: Try filtering by Marca column if M column filtering failed
            if len(df_dept) == 0 and 'Marca' in df_vendas.columns:
                # Try exact match or partial match
                df_dept = df_vendas[
                    df_vendas['Marca'].str.upper().str.contains(department.upper(), na=False)
                ].copy()
                self.logger.info(f"Filtering by Marca column: {department}")
            
            if len(df_dept) == 0:
                self.logger.warning(f"No data found for department {department}")
                return None, None, None
            
            self.logger.info(f"Found {len(df_dept)} records for {department}")
            
            date_col = 'Dt moviment' if 'Dt moviment' in df_dept.columns else 'Data'
            
            # Group by date and PV
            vendas_date_pv = df_dept.groupby([date_col, 'PV']).agg({
                self.sales_column: 'sum',
                'Custo Total': 'sum',
                'Quantidad': 'sum'
            }).reset_index()
            
            # Calculate margins
            vendas_date_pv['Margem Valor'] = vendas_date_pv[self.sales_column] - vendas_date_pv['Custo Total']
            vendas_date_pv['Margem GP%'] = (
                (vendas_date_pv['Margem Valor'] / vendas_date_pv[self.sales_column]) * 100
            ).fillna(0).round(0).astype(int)
            
            # Create pivots
            pivot_date_pv = pd.pivot_table(
                vendas_date_pv,
                values=self.sales_column,
                index=date_col,
                columns='PV',
                aggfunc='sum',
                fill_value=0
            )
            
            pivot_date_pv['TOTAL'] = pivot_date_pv.sum(axis=1)
            pivot_date_pv.loc['TOTAL'] = pivot_date_pv.sum(axis=0)
            
            # Brand pivot for this department
            pivot_brand = pd.pivot_table(
                df_dept,
                values=self.sales_column,
                index=date_col,
                columns='Marca',
                aggfunc='sum',
                fill_value=0
            )
            
            pivot_brand['TOTAL'] = pivot_brand.sum(axis=1)
            pivot_brand.loc['TOTAL'] = pivot_brand.sum(axis=0)
            
            self.logger.info(f"Date x PV analysis for {department} completed: {len(vendas_date_pv)} records")
            return vendas_date_pv, pivot_date_pv, pivot_brand
            
        except Exception as e:
            self.logger.error(f"Error in Date x PV analysis for {department}: {str(e)}")
            import traceback
            traceback.print_exc()
            return None, None, None
    
    def analyze_pneus_quantity_sales(self):
        """
        Analyze Pneus quantity sales with parts detail
        EXACTLY REPLICATES STANDALONE SCRIPT LOGIC
        """
        try:
            df_vendas = self.data_processor.get_sales_data()
            
            # Filter for Pneus - MULTIPLE BRANDS (exactly like standalone)
            if 'M' not in df_vendas.columns:
                self.logger.warning("M column not found for Pneus filtering")
                return None, None
            
            pneus_brands = ['P', 'G', 'B', 'M', 'Q']
            df_pneus = df_vendas[df_vendas['M'].isin(pneus_brands)].copy()
            
            if len(df_pneus) == 0:
                self.logger.warning("No Pneus data found")
                return None, None
            
            self.logger.info(f"✓ Found {len(df_pneus)} Pneus records (brands: {pneus_brands})")
            
            date_col = 'Dt moviment' if 'Dt moviment' in df_pneus.columns else 'Data'
            
            # Create quantity pivot by date and PV
            pivot_qty = pd.pivot_table(
                df_pneus,
                values='Quantidad',
                index=date_col,
                columns='PV',
                aggfunc='sum',
                fill_value=0
            )
            
            # Add totals
            pivot_qty['TOTAL'] = pivot_qty.sum(axis=1)
            pivot_qty.loc['TOTAL'] = pivot_qty.sum(axis=0)
            
            # Parts detail - REPLICATE STANDALONE SCRIPT EXACTLY
            if 'Refª da peça' not in df_pneus.columns:
                self.logger.error("❌ 'Refª da peça' column not found!")
                self.logger.info(f"Available columns: {df_pneus.columns.tolist()}")
                return pivot_qty, None
            
            self.logger.info(f"✓ 'Refª da peça' column found")
            self.logger.info(f"  Non-null part refs: {df_pneus['Refª da peça'].notna().sum()}")
            
            # Ensure numeric columns are actually numeric (like standalone clean_european_number)
            for col in ['Quantidad', self.sales_column, 'Custo Total']:
                if col in df_pneus.columns:
                    df_pneus[col] = pd.to_numeric(df_pneus[col], errors='coerce').fillna(0)
            
            # Group by part and PV - EXACTLY like standalone
            self.logger.info(f"  Grouping by 'Refª da peça' and 'PV'...")
            parts_detail = df_pneus.groupby(['Refª da peça', 'PV'], as_index=False).agg({
                'Quantidad': 'sum',
                self.sales_column: 'sum',
                'Custo Total': 'sum'
            })
            
            self.logger.info(f"  ✓ Grouped into {len(parts_detail)} part/PV combinations")
            
            # Rename columns to match standalone output
            parts_detail = parts_detail.rename(columns={
                'Quantidad': 'Quantidade',
                self.sales_column: 'P.Liq Total'
            })
            
            # Calculate GP% (exactly like standalone: percentage 0-100, not 0-1)
            parts_detail['GP%'] = np.where(
                parts_detail['P.Liq Total'] > 0,
                ((parts_detail['P.Liq Total'] - parts_detail['Custo Total']) / parts_detail['P.Liq Total']) * 100,
                0
            ).round(1)
            
            parts_detail['Total'] = parts_detail['P.Liq Total']
            
            # Sort by PV and sales (exactly like standalone)
            parts_detail['PV_num'] = pd.to_numeric(parts_detail['PV'], errors='coerce')
            parts_detail = parts_detail.sort_values(['PV_num', 'P.Liq Total'], ascending=[True, False])
            parts_detail = parts_detail.drop('PV_num', axis=1)
            
            total_sales = parts_detail['P.Liq Total'].sum()
            self.logger.info(f"✓ Pneus parts analysis completed successfully!")
            self.logger.info(f"  Records: {len(parts_detail)}")
            self.logger.info(f"  Total sales: {total_sales:,.2f} Kz")
            self.logger.info(f"  Columns: {parts_detail.columns.tolist()}")
            
            return pivot_qty, parts_detail
            
        except Exception as e:
            self.logger.error(f"❌ Error in Pneus quantity analysis: {str(e)}")
            import traceback
            traceback.print_exc()
            return None, None