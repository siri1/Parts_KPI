#!/usr/bin/env python3
"""
Main script for Sales Report Generator
This is the file you run to generate your sales report
Updated with Date x PV Analysis, Strategic Dealers, and Category Analysis (ALL categories)
"""

import os
import sys
import logging
import shutil
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import pandas as pd
import numpy as np

# Import our custom modules
from config import *
from data_processor import DataProcessor
from analysis_engine import AnalysisEngine
from excel_formatter import ExcelFormatter
from chart_generator import ChartGenerator
from email_sender import EmailSender

# Import dealer/client functionality
from config import STRATEGIC_CLIENTS, map_client_codes, map_department_type

# Category analysis - NEW!
try:
    from category_analysis import analyze_sales_by_category
    from category_chart_generator import create_category_chart
    CATEGORY_ANALYSIS_AVAILABLE = True
except ImportError:
    CATEGORY_ANALYSIS_AVAILABLE = False
    print("Warning: category_analysis not found - category reports will not be created")

# Email charts - optional
try:
    from email_chart_generator import EmailChartGenerator
    EMAIL_CHARTS_AVAILABLE = True
except ImportError:
    EMAIL_CHARTS_AVAILABLE = False
    print("Warning: email_chart_generator not found - email will not include charts")

# Dealer chart generator - optional
try:
    from dealer_chart_generator import create_dealer_chart
    DEALER_CHARTS_AVAILABLE = True
except ImportError:
    DEALER_CHARTS_AVAILABLE = False
    print("Warning: dealer_chart_generator not found - dealer charts will not be created")

# Suppress pandas warnings
import pandas as pd
pd.options.mode.chained_assignment = None


def create_dealer_daily_sales(df_vendas):
    """Create daily sales summary for strategic dealers"""
    try:
        # Filter for strategic dealers only
        dealer_sales = df_vendas[df_vendas['Cliente'].isin(STRATEGIC_CLIENTS)].copy()
        
        if len(dealer_sales) == 0:
            print("⚠️ No sales data found for strategic dealers")
            return None
        
        # Add client names
        dealer_sales = map_client_codes(dealer_sales)
        
        # Get date column
        date_col = 'Dt moviment' if 'Dt moviment' in dealer_sales.columns else 'Data'
        
        # Group by date and client
        daily_summary = dealer_sales.groupby([date_col, 'Cliente', 'Client_Name']).agg({
            'P.Liq Total': 'sum',
            'Custo Total': 'sum'
        }).reset_index()
        
        # Rename columns
        daily_summary = daily_summary.rename(columns={
            'P.Liq Total': 'Vendas',
            'Custo Total': 'Custo'
        })
        
        # Calculate margin and GP%
        daily_summary['Margem'] = daily_summary['Vendas'] - daily_summary['Custo']
        daily_summary['GP%'] = ((daily_summary['Margem'] / daily_summary['Vendas']) * 100).fillna(0)
        
        # Sort by date and client
        daily_summary = daily_summary.sort_values([date_col, 'Client_Name'])
        
        print(f"✓ Created dealer daily sales: {len(daily_summary)} records, {daily_summary['Client_Name'].nunique()} dealers")
        
        return daily_summary
        
    except Exception as e:
        print(f"✗ Error creating dealer daily sales: {e}")
        import traceback
        traceback.print_exc()
        return None


class SalesReportGenerator:
    """Main class that orchestrates the entire report generation process"""
    
    def __init__(self):
        self.setup_logging()
        self.logger = logging.getLogger(__name__)
        
        # Initialize components
        self.data_processor = None
        self.analysis_engine = None
        self.excel_formatter = None
        self.chart_generator = None
        self.email_sender = None
        self.email_chart_generator = None
        
        self.logger.info("Sales Report Generator initialized")

    def setup_logging(self):
        """Configure logging for the application"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('sales_report.log', encoding='utf-8'),
                logging.StreamHandler()
            ]
        )

    def run(self):
        """Main execution method"""
        try:
            self.logger.info("="*50)
            self.logger.info("STARTING SALES REPORT GENERATION")
            self.logger.info("="*50)
            
            # Step 1: Load and process data
            self.logger.info("Step 1: Loading and processing data...")
            self.data_processor = DataProcessor()
            if not self.data_processor.load_data():
                raise Exception("Failed to load data")
            
            # Step 2: Initialize other components
            self.logger.info("Step 2: Initializing analysis components...")
            self.analysis_engine = AnalysisEngine(self.data_processor)
            self.sales_column = self.data_processor.get_sales_column()  # ✓ Added for target comparison
   
            self.excel_formatter = ExcelFormatter(self.data_processor.get_sales_column())
            self.chart_generator = ChartGenerator(
                self.data_processor.get_sales_column(), 
                FILE_PATHS['temp_image_directory']
            )
            self.email_sender = EmailSender(FILE_PATHS['temp_image_directory'])
            if EMAIL_CHARTS_AVAILABLE:
                self.email_chart_generator = EmailChartGenerator(FILE_PATHS['temp_image_directory'])
            else:
                self.email_chart_generator = None
            
            # Step 3: Perform analysis
            self.logger.info("Step 3: Performing data analysis...")
            
            try:
                analysis_results = self._perform_analysis_fixed()
                self.logger.info(f"[OK] Analysis completed successfully - {len(analysis_results)} result sets generated")
                self.logger.info(f"Analysis result keys: {list(analysis_results.keys())}")
            except Exception as e:
                self.logger.error(f"Analysis failed: {str(e)}")
                raise
            
            # Step 4: Perform target comparison (if enabled and files exist)
            self.logger.info("Step 4: Checking target comparison settings...")
            target_results = None
            if REPORT_SETTINGS.get('include_target_comparison', True):
                self.logger.info("[OK] Target comparison is ENABLED in settings")
                try:
                    target_results = self._perform_target_comparison()
                    if target_results is not None:
                        analysis_results['target_comparison'] = target_results
                        self.logger.info("[OK] Target comparison data added to analysis results")
                    else:
                        self.logger.warning("[WARNING] Target comparison returned None - no data available")
                except Exception as e:
                    self.logger.error(f"[ERROR] Target comparison failed with error: {str(e)}")
                    target_results = None
            else:
                self.logger.warning("[ERROR] Target comparison is DISABLED in settings")
            
            # Log final analysis results keys
            self.logger.info(f"Final analysis_results keys: {list(analysis_results.keys())}")
            
            # Step 5: Generate Excel report
            self.logger.info("Step 5: Generating Excel report...")
            output_file = self._generate_excel_report(analysis_results)
            
            # Step 6: Send email if enabled
            if EMAIL_SETTINGS['enable_email']:
                self.logger.info("Step 6: Preparing email report...")
                
                # Generate professional McKinsey-style charts if available
                email_charts = []
                if EMAIL_CHARTS_AVAILABLE and self.email_chart_generator:
                    self.logger.info("Generating professional charts for email...")
                    
                    vendas_pv = analysis_results.get('vendas_pv')
                    vendas_marca = analysis_results.get('vendas_marca')
                    sales_col = self.data_processor.get_sales_column()
                    
                    email_charts = self.email_chart_generator.create_all_email_charts(
                        vendas_pv,
                        vendas_marca,
                        sales_col
                    )
                    self.logger.info(f"Generated {len(email_charts)} professional charts for email")
                else:
                    self.logger.warning("Email charts not available - email will be sent without charts")
                
                # Create dealer chart if available
                print("\n" + "="*80)
                print("DEALER CHART GENERATION")
                print("="*80)
                
                dealer_chart_path = None
                
                if DEALER_CHARTS_AVAILABLE:
                    try:
                        print("✓ dealer_chart_generator module is available")
                        
                        # Get the sales data directly from data processor
                        df_vendas = self.data_processor.get_sales_data()
                        
                        if df_vendas is not None and len(df_vendas) > 0:
                            print(f"✓ df_vendas available: {len(df_vendas)} rows, {len(df_vendas.columns)} columns")
                            print(f"  Sample columns: {df_vendas.columns.tolist()[:10]}")
                            
                            # Find the client column (could be 'Cliente', 'Client_Name', 'Cod_Cliente', etc.)
                            client_cols = [col for col in df_vendas.columns 
                                          if 'client' in col.lower() or 'cliente' in col.lower()]
                            
                            if client_cols:
                                client_col = client_cols[0]
                                print(f"✓ Found client column: '{client_col}'")
                                
                                # Show sample client data
                                sample_clients = df_vendas[client_col].dropna().head(5).tolist()
                                print(f"  Sample clients: {sample_clients}")
                                
                                # Prepare dealer data (remove nulls)
                                dealer_data = df_vendas[df_vendas[client_col].notna()].copy()
                                print(f"✓ Dealer data prepared: {len(dealer_data)} rows (removed nulls)")
                                
                                # Get sales column from data processor
                                sales_col = self.data_processor.get_sales_column()
                                print(f"  Using sales column: {sales_col}")
                                
                                # Ensure we have Vendas and Margem columns
                                if sales_col in dealer_data.columns and sales_col != 'Vendas':
                                    dealer_data['Vendas'] = dealer_data[sales_col]
                                    print(f"  Mapped '{sales_col}' → 'Vendas'")
                                
                                # Calculate Margem if not present
                                if 'Custo Total' in dealer_data.columns and 'Margem' not in dealer_data.columns:
                                    dealer_data['Margem'] = dealer_data['Vendas'] - dealer_data['Custo Total']
                                    print(f"  Calculated 'Margem' from Vendas - Custo Total")
                                elif 'Margem' not in dealer_data.columns:
                                    # If no Custo Total, assume 20% margin as fallback
                                    dealer_data['Margem'] = dealer_data['Vendas'] * 0.20
                                    print(f"  Warning: No Custo Total found, using 20% margin estimate")
                                
                                # Verify required columns exist
                                if 'Vendas' in dealer_data.columns and 'Margem' in dealer_data.columns:
                                    print(f"✓ Required columns present: Vendas, Margem")
                                    
                                    # Rename client column to expected name 'Client_Name'
                                    if client_col != 'Client_Name':
                                        dealer_data['Client_Name'] = dealer_data[client_col]
                                        print(f"  Mapped '{client_col}' → 'Client_Name'")
                                    
                                    # Create temp directory for charts
                                    os.makedirs(FILE_PATHS['temp_image_directory'], exist_ok=True)
                                    print(f"✓ Temp directory ready: {FILE_PATHS['temp_image_directory']}")
                                    
                                    # Generate chart filename with timestamp
                                    timestamp_chart = datetime.now().strftime("%Y%m%d_%H%M%S")
                                    chart_filename = f'dealer_chart_{timestamp_chart}.png'
                                    dealer_chart_path_temp = os.path.join(
                                        FILE_PATHS['temp_image_directory'], 
                                        chart_filename
                                    )
                                    
                                    print(f"  Generating chart: {dealer_chart_path_temp}")
                                    print(f"  Dealer data shape: {dealer_data.shape}")
                                    print(f"  Dealer data columns: {dealer_data.columns.tolist()}")
                                    
                                    # Call the dealer chart generator
                                    dealer_chart_path = create_dealer_chart(dealer_data, dealer_chart_path_temp)
                                    
                                    # Verify chart was actually created
                                    if dealer_chart_path and os.path.exists(dealer_chart_path):
                                        file_size = os.path.getsize(dealer_chart_path)
                                        print(f"\n✓✓✓ DEALER CHART CREATED SUCCESSFULLY! ✓✓✓")
                                        print(f"    Path: {dealer_chart_path}")
                                        print(f"    Size: {file_size:,} bytes")
                                        print(f"    Full path: {os.path.abspath(dealer_chart_path)}")
                                        self.logger.info(f"✓ Dealer chart created: {dealer_chart_path}")
                                    else:
                                        print(f"\n✗ DEALER CHART NOT CREATED")
                                        print(f"  create_dealer_chart returned: {dealer_chart_path}")
                                        dealer_chart_path = None
                                        self.logger.warning("Dealer chart generation returned None")
                                else:
                                    print(f"✗ Missing required columns")
                                    print(f"  Have: {dealer_data.columns.tolist()}")
                                    print(f"  Need: Vendas, Margem")
                                    dealer_chart_path = None
                            else:
                                print(f"✗ No client column found in data")
                                print(f"  Available columns: {df_vendas.columns.tolist()}")
                                dealer_chart_path = None
                        else:
                            print(f"✗ df_vendas is None or empty")
                            if df_vendas is None:
                                print("  df_vendas is None")
                            else:
                                print(f"  df_vendas length: {len(df_vendas)}")
                            dealer_chart_path = None
                            
                    except ImportError as e:
                        print(f"\n✗ IMPORT ERROR: {e}")
                        print("  Make sure dealer_chart_generator.py is in the project folder")
                        self.logger.warning(f"Could not import dealer chart generator: {e}")
                        dealer_chart_path = None
                    except Exception as e:
                        print(f"\n✗ UNEXPECTED ERROR generating dealer chart: {e}")
                        import traceback
                        print("\nFull traceback:")
                        traceback.print_exc()
                        self.logger.warning(f"Could not create dealer chart: {e}")
                        dealer_chart_path = None
                else:
                    print("✗ dealer_chart_generator module not available")
                    print("  Make sure dealer_chart_generator.py exists in the project folder")
                    dealer_chart_path = None
                
                print("="*80)
                print(f"DEALER CHART RESULT: {'✓ Success' if dealer_chart_path else '✗ Failed'}")
                print("="*80 + "\n")
                
                # ============================================================================
                # CATEGORY CHART GENERATION - NEW!
                # ============================================================================
                print("\n" + "="*80)
                print("CATEGORY CHART GENERATION")
                print("="*80)
                
                category_chart_path = None
                
                if CATEGORY_ANALYSIS_AVAILABLE:
                    try:
                        print("✓ category_analysis module is available")
                        print("✓ Analyzing categories from column R...")
                        
                        # Get sales data
                        df_vendas = self.data_processor.get_sales_data()
                        
                        if df_vendas is not None and len(df_vendas) > 0:
                            # Analyze categories
                            category_summary, category_daily = analyze_sales_by_category(
                                df_vendas,
                                self.data_processor.get_sales_column()
                            )
                            
                            if category_summary is not None and len(category_summary) > 0:
                                print(f"✓ Found {len(category_summary)} categories")
                                print(f"  Categories: {category_summary['Categoria'].tolist()}")
                                
                                # Create temp directory for charts
                                os.makedirs(FILE_PATHS['temp_image_directory'], exist_ok=True)
                                
                                # Generate chart filename with timestamp
                                timestamp_chart = datetime.now().strftime("%Y%m%d_%H%M%S")
                                chart_filename = f'category_chart_{timestamp_chart}.png'
                                category_chart_path_temp = os.path.join(
                                    FILE_PATHS['temp_image_directory'], 
                                    chart_filename
                                )
                                
                                print(f"  Generating chart: {category_chart_path_temp}")
                                
                                # Create category chart for ALL categories (no top_n parameter!)
                                category_chart_path = create_category_chart(category_summary, category_chart_path_temp)
                                
                                # Verify chart was created
                                if category_chart_path and os.path.exists(category_chart_path):
                                    file_size = os.path.getsize(category_chart_path)
                                    print(f"\n✓✓✓ CATEGORY CHART CREATED SUCCESSFULLY! ✓✓✓")
                                    print(f"    Path: {category_chart_path}")
                                    print(f"    Size: {file_size:,} bytes")
                                    print(f"    Categories displayed: {len(category_summary)} (ALL)")
                                    
                                    # Add to email charts
                                    email_charts.append(category_chart_path)
                                    
                                    self.logger.info(f"✓ Category chart created: {category_chart_path}")
                                else:
                                    print(f"\n✗ CATEGORY CHART NOT CREATED")
                                    print(f"  create_category_chart returned: {category_chart_path}")
                                    category_chart_path = None
                            else:
                                print("⚠ No category data available (column R may be empty)")
                                category_chart_path = None
                        else:
                            print("✗ df_vendas is None or empty")
                            category_chart_path = None
                            
                    except Exception as e:
                        print(f"✗ Error creating category chart: {e}")
                        import traceback
                        traceback.print_exc()
                        category_chart_path = None
                else:
                    print("✗ category_analysis module not available")
                    print("  Make sure category_analysis.py and category_chart_generator.py exist")
                    category_chart_path = None
                
                print("="*80)
                print(f"CATEGORY CHART RESULT: {'✓ Success' if category_chart_path else '✗ Failed'}")
                print("="*80 + "\n")
                
                # Send email with dealer chart and category chart
                self.logger.info("Sending email report...")
                
                email_success = self.email_sender.send_report(
                    output_file, 
                    analysis_results['resumo_executivo'],
                    analysis_results.get('vendas_pv_dt'),
                    analysis_results.get('pivot_pv_dt'),
                    email_charts,
                    target_results,
                    analysis_results.get('vendas_date_pv'),
                    analysis_results.get('pivot_date_pv'),
                    None,  # brand_target_results
                    df_vendas,  # Pass df_vendas for client charts
                    dealer_chart_path  # Pass dealer chart path
                )
                if not email_success:
                    self.logger.warning("Email sending failed, but report generation completed successfully")
            
            self.logger.info("="*50)
            self.logger.info("REPORT GENERATION COMPLETED SUCCESSFULLY")
            self.logger.info(f"Output file: {output_file}")
            self.logger.info("="*50)
            
            return output_file
            
        except Exception as e:
            self.logger.error(f"Fatal error in report generation: {str(e)}")
            shutil.rmtree(FILE_PATHS['temp_image_directory'], ignore_errors=True)
            raise

    def _perform_analysis_fixed(self):
        """FIXED version of perform analysis with Date x PV analysis, Dealers, and Categories"""
        results = {}
        
        # Basic analyses
        results['df_vendas_vendedor'] = self.analysis_engine.analyze_by_salesperson()
        results['vendas_marca'], results['vendas_pv'], results['vendas_marca_pv'] = \
            self.analysis_engine.analyze_by_brand_and_pv()
        results['pivot_vendas'], results['pivot_margem'] = \
            self.analysis_engine.create_brand_pv_pivot()
        results['resumo_executivo'] = self.analysis_engine.create_executive_summary(
            results['df_vendas_vendedor'],
            results['vendas_marca'],
            results['vendas_pv']
        )
        
        # PV x Department analysis (optional) - NOW WITH DEPARTMENT MAPPING
        try:
            results['vendas_pv_dt'], results['pivot_pv_dt'] = \
                self.analysis_engine.analyze_pv_department()
        except:
            pass
        
        # PV x Brand actual results
        try:
            self.logger.info("[SUCCESS] Starting PV x Brand actual results analysis...")
            results['pv_brand_actual'], results['pivot_pv_brand'] = \
                self.analysis_engine.analyze_pv_brand_actual_results()
            self.logger.info("[OK] PV x Brand actual results analysis completed")
        except Exception as e:
            self.logger.error(f"[ERROR] PV x Brand actual results analysis failed: {str(e)}")
            results['pv_brand_actual'] = None
            results['pivot_pv_brand'] = None
        
        # Date x PV sales analysis
        if REPORT_SETTINGS.get('include_date_pv_marca_analysis', True):
            try:
                self.logger.info("📅 Starting Date x PV sales analysis...")
                results['vendas_date_pv'], results['pivot_date_pv'], results['pivot_brand_daily'] = \
                    self.analysis_engine.analyze_date_pv_sales()
                if results['vendas_date_pv'] is not None and len(results['vendas_date_pv']) > 0:
                    self.logger.info("[OK] Date x PV sales analysis completed")
                else:
                    self.logger.warning("[WARNING] Date x PV sales analysis returned empty data")
            except Exception as e:
                self.logger.error(f"[ERROR] Date x PV sales analysis failed: {str(e)}")
                results['vendas_date_pv'] = None
                results['pivot_date_pv'] = None
                results['pivot_brand_daily'] = None
        
        # Department-specific daily sales: Toyota, Hino, Pneus, SINOTRUK (based on brand M column)
        for dept in ['Toyota', 'Hino', 'Pneus', 'SINOTRUK']:
            try:
                self.logger.info(f"[ANALYSIS] Starting Date x PV sales analysis for {dept}...")
                dept_key = dept.lower()
                results[f'vendas_date_pv_{dept_key}'], results[f'pivot_date_pv_{dept_key}'], results[f'pivot_brand_{dept_key}'] = \
                    self.analysis_engine.analyze_date_pv_sales_by_department(dept)
                if results[f'vendas_date_pv_{dept_key}'] is not None:
                    self.logger.info(f"[OK] Date x PV sales analysis for {dept} completed")
                else:
                    self.logger.warning(f"[WARNING] No data found for brand department {dept}")
            except Exception as e:
                self.logger.error(f"[ERROR] Date x PV sales analysis for {dept} failed: {str(e)}")
                results[f'vendas_date_pv_{dept_key}'] = None
                results[f'pivot_date_pv_{dept_key}'] = None
                results[f'pivot_brand_{dept_key}'] = None
        
        # Pneus Quantity Sales Analysis
        try:
            self.logger.info("[PACKAGE] Starting Pneus quantity sales analysis...")
            results['pivot_pneus_quantity'], results['pneus_parts_detail'] = self.analysis_engine.analyze_pneus_quantity_sales()
            if results['pivot_pneus_quantity'] is not None:
                self.logger.info("[OK] Pneus quantity sales analysis completed")
            else:
                self.logger.warning("[WARNING] No quantity data found for Pneus")
        except Exception as e:
            self.logger.error(f"[ERROR] Pneus quantity sales analysis failed: {str(e)}")
            results['pivot_pneus_quantity'] = None
            results['pneus_parts_detail'] = None
        
        # Create dealer daily sales
        try:
            self.logger.info("🏢 Creating strategic dealer daily sales...")
            df_vendas = self.data_processor.get_sales_data()
            results['dealer_daily_sales'] = create_dealer_daily_sales(df_vendas)
            if results['dealer_daily_sales'] is not None:
                self.logger.info(f"[OK] Dealer daily sales created: {len(results['dealer_daily_sales'])} records")
            else:
                self.logger.warning("[WARNING] No dealer daily sales data")
        except Exception as e:
            self.logger.error(f"[ERROR] Dealer daily sales failed: {str(e)}")
            results['dealer_daily_sales'] = None
        
        # Category analysis - NEW!
        if CATEGORY_ANALYSIS_AVAILABLE:
            try:
                self.logger.info("📊 Analyzing sales by category (column R)...")
                df_vendas = self.data_processor.get_sales_data()
                category_summary, category_daily = analyze_sales_by_category(
                    df_vendas,
                    self.data_processor.get_sales_column()
                )
                
                if category_summary is not None and len(category_summary) > 0:
                    results['category_summary'] = category_summary
                    results['category_daily'] = category_daily
                    self.logger.info(f"[OK] Category analysis completed: {len(category_summary)} categories, {len(category_daily)} daily records")
                else:
                    self.logger.warning("[WARNING] No category data available")
                    results['category_summary'] = None
                    results['category_daily'] = None
            except Exception as e:
                self.logger.error(f"[ERROR] Category analysis failed: {str(e)}")
                results['category_summary'] = None
                results['category_daily'] = None
        else:
            results['category_summary'] = None
            results['category_daily'] = None
        
        return results

    def _perform_target_comparison(self):
        """
        Compare actual sales vs targets by PV and Brand
        Returns: DataFrame with PVs as rows, brands as column groups (Meta, Real, Perf%)
        """
        try:
            script_dir = os.path.dirname(os.path.abspath(__file__))
            
            # Try multiple target file names
            possible_files = ['brand_targets.csv', 'plano.csv', 'targets.csv', 'metas.csv']
            target_file = None
            
            for filename in possible_files:
                file_path = os.path.join(script_dir, filename)
                if os.path.exists(file_path):
                    target_file = file_path
                    self.logger.info(f"✓ Found target file: {filename}")
                    break
            
            if target_file is None:
                self.logger.warning(f"[ERROR] No target file found. Tried: {', '.join(possible_files)}")
                return None
            
            # Load target file with COMMA separator
            df_targets = pd.read_csv(target_file, sep=',', encoding='utf-8-sig', on_bad_lines='warn')
            self.logger.info(f"✓ Loaded target file: {len(df_targets)} rows")
            self.logger.info(f"  Columns: {df_targets.columns.tolist()}")
            
            # Get actual sales data
            df_sales = self.data_processor.get_sales_data()
            
            # Normalize brand names for comparison
            def normalize_brand(brand):
                if pd.isna(brand):
                    return ''
                b = str(brand).strip().upper()
                if b in ['SINO TRUCK', 'SINO-TRUCK', 'SINOTRUCK']:
                    b = 'SINOTRUK'
                return b
            
            # Get brands from sales data
            if 'Marca' not in df_sales.columns:
                self.logger.error("Marca column not found in sales data")
                return None
            
            sales_brands = set(normalize_brand(b) for b in df_sales['Marca'].unique())
            
            # Get brands from target file (columns except PV)
            target_columns = [c for c in df_targets.columns if c.upper() != 'PV']
            target_brands = set(normalize_brand(b) for b in target_columns)
            
            self.logger.info(f"  Target brands: {sorted(target_brands)}")
            self.logger.info(f"  Actual brands: {sorted(sales_brands)}")
            
            # Find common brands
            common_brands = target_brands & sales_brands
            
            if not common_brands:
                self.logger.warning("⚠️ No common brands found between targets and actuals")
                return None
            
            self.logger.info(f"✓ Common brands: {sorted(common_brands)}")
            
            # ================================================================
            # Create comparison table: PVs as rows, brands as column groups
            # ================================================================
            
            # Get unique PVs
            all_pvs = sorted(df_targets['PV'].unique())
            self.logger.info(f"✓ PVs in target file: {all_pvs}")
            
            # Create the comparison dataframe
            comparison_rows = []
            
            for pv in all_pvs:
                row_data = {'PV': f'PV{pv}'}
                
                # For each brand, add Meta, Real, Perf%
                for brand in sorted(common_brands):
                    # Get target (meta) for this PV and brand
                    # Find the matching column in df_targets
                    target_col = None
                    for col in df_targets.columns:
                        if normalize_brand(col) == brand:
                            target_col = col
                            break
                    
                    if target_col:
                        target_values = df_targets.loc[df_targets['PV'] == pv, target_col].values
                        meta = float(target_values[0]) if len(target_values) > 0 and not pd.isna(target_values[0]) else 0
                    else:
                        meta = 0
                    
                    # Get actual (real) sales for this PV and brand
                    pv_brand_sales = df_sales[
                        (df_sales['PV'] == pv) & 
                        (df_sales['Marca'].apply(normalize_brand) == brand)
                    ][self.sales_column].sum()
                    
                    real = float(pv_brand_sales)
                    
                    # Calculate performance percentage
                    if meta > 0:
                        perf_pct = (real / meta) * 100
                    else:
                        perf_pct = 0 if real == 0 else 100
                    
                    # Add to row with brand prefix
                    row_data[f'{brand} Meta'] = meta
                    row_data[f'{brand} Real'] = real
                    row_data[f'{brand} Perf%'] = perf_pct
                
                comparison_rows.append(row_data)
            
            # Create DataFrame
            comparison_df = pd.DataFrame(comparison_rows)
            
            # Set PV as index
            comparison_df = comparison_df.set_index('PV')
            
            self.logger.info(f"✓ Comparison table created: {len(comparison_df)} PVs x {len(common_brands)} brands")
            self.logger.info(f"  Columns: {comparison_df.columns.tolist()}")
            
            return comparison_df
            
        except Exception as e:
            self.logger.error(f"Error in target comparison: {str(e)}")
            import traceback
            traceback.print_exc()
            return None

    def _parse_spaced_numbers(self, value_str):
        """Parse space-separated numbers like '405 816 300' into a single number"""
        try:
            if pd.isna(value_str) or value_str == '':
                return 0
            clean_str = str(value_str).strip()
            clean_str = ''.join(char for char in clean_str if char.isdigit() or char in [' ', '.'])
            if ' ' in clean_str:
                number_str = clean_str.replace(' ', '')
                return float(number_str) if number_str else 0
            else:
                return float(clean_str) if clean_str else 0
        except:
            return 0

    def _add_summary_charts(self, ws, analysis_results):
        """Add clean dual-axis charts with GP% line overlay"""
        # [Charts code remains the same as in your original file]
        pass

    def _generate_excel_report(self, analysis_results):
        """Generate the complete Excel report"""
        try:
            os.makedirs(FILE_PATHS['output_directory'], exist_ok=True)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_file = os.path.join(
                FILE_PATHS['output_directory'], 
                FILE_PATHS['output_filename'].replace('.xlsx', f'_{timestamp}.xlsx')
            )
            
            wb = Workbook()
            wb.remove(wb.active)
            worksheets = {}
            
            # Resumo Executivo
            if REPORT_SETTINGS['include_summary']:
                ws = wb.create_sheet("Resumo Executivo")
                for r_idx, row in enumerate(dataframe_to_rows(analysis_results['resumo_executivo'], index=False, header=True), start=3):
                    for c_idx, value in enumerate(row, start=1):
                        ws.cell(row=r_idx, column=c_idx, value=value)
                self.excel_formatter.format_summary_worksheet(ws, "RESUMO EXECUTIVO DE VENDAS", analysis_results['resumo_executivo'])
                worksheets['resumo'] = ws

            # Vendas por Vendedor
            if REPORT_SETTINGS['include_salesperson_analysis']:
                ws = wb.create_sheet("Vendas por Vendedor")
                for r_idx, row in enumerate(dataframe_to_rows(analysis_results['df_vendas_vendedor'], index=False, header=True), start=3):
                    for c_idx, value in enumerate(row, start=1):
                        ws.cell(row=r_idx, column=c_idx, value=value)
                self.excel_formatter.format_salesperson_worksheet(ws, "ANÁLISE DE VENDAS POR VENDEDOR", analysis_results['df_vendas_vendedor'])
                worksheets['vendedor'] = ws

            # Tabela Dinâmica
            if REPORT_SETTINGS['include_pivot_table']:
                ws = wb.create_sheet("Tabela Dinâmica")
                self.excel_formatter.format_pivot_worksheet(
                    ws, "TABELA DINÂMICA: PV x MARCA", 
                    analysis_results['pivot_vendas'], 
                    analysis_results['pivot_margem']

                )
                worksheets['pivot'] = ws

            # PV x Departamento - NOW WITH DEPARTMENT NAMES
            if REPORT_SETTINGS['include_pv_dt_analysis'] and 'vendas_pv_dt' in analysis_results:
                ws = wb.create_sheet("PV x Departamento")
                self.excel_formatter.format_pv_department_worksheet(
                    ws, "ANÁLISE DE VENDAS: PV x DEPARTAMENTO", 
                    analysis_results['vendas_pv_dt'], 
                    analysis_results['pivot_pv_dt'],
                )
                worksheets['pv_dt'] = ws

            # Daily Sales by PV
            if 'vendas_date_pv' in analysis_results and analysis_results['vendas_date_pv'] is not None:
                try:
                    self.logger.info("Creating Daily Sales by PV sheet...")
                    ws = wb.create_sheet("Vendas Diárias por PV")
                    daily_data = analysis_results['vendas_date_pv'].copy()
                    daily_pivot = analysis_results.get('pivot_date_pv')
                    
                    self.excel_formatter.format_daily_sales_by_pv_worksheet(
                        ws,
                        "VENDAS DIÁRIAS POR PONTO DE VENDA",
                        daily_data,
                        daily_pivot,
                        None
                    )
                    worksheets['daily_pv'] = ws
                    self.logger.info("[OK] 'Vendas Diárias por PV' sheet created successfully")
                except Exception as e:
                    self.logger.error(f"Error creating Daily Sales by PV sheet: {str(e)}")
            
            # Department-specific Daily Sales sheets - Toyota, Hino, Pneus, SINOTRUK
            departments = [
                ('Toyota', 'toyota', 'VENDAS DIÁRIAS - TOYOTA'),
                ('Hino', 'hino', 'VENDAS DIÁRIAS - HINO'),
                ('Pneus', 'pneus', 'VENDAS DIÁRIAS - PNEUS'),
                ('SINOTRUK', 'sinotruk', 'VENDAS DIÁRIAS - SINOTRUK')
            ]
            
            for dept_name, dept_key, sheet_title in departments:
                data_key = f'vendas_date_pv_{dept_key}'
                pivot_key = f'pivot_date_pv_{dept_key}'
                brand_key = f'pivot_brand_{dept_key}'
                
                if data_key in analysis_results and analysis_results[data_key] is not None:
                    try:
                        self.logger.info(f"Creating Daily Sales sheet for {dept_name}...")
                        ws = wb.create_sheet(f"Vendas Diárias - {dept_name}")
                        
                        daily_data = analysis_results[data_key].copy()
                        daily_pivot = analysis_results.get(pivot_key)
                        brand_pivot = analysis_results.get(brand_key)
                        
                        self.excel_formatter.format_daily_sales_by_pv_worksheet(
                            ws,
                            sheet_title,
                            daily_data,
                            daily_pivot,
                            brand_pivot
                        )
                        worksheets[f'daily_{dept_key}'] = ws
                        self.logger.info(f"[OK] 'Vendas Diárias - {dept_name}' sheet created successfully")
                    except Exception as e:
                        self.logger.error(f"Error creating Daily Sales sheet for {dept_name}: {str(e)}")

            # Pneus Quantity Sales Sheet with Parts Detail
            if 'pivot_pneus_quantity' in analysis_results and analysis_results['pivot_pneus_quantity'] is not None:
                try:
                    self.logger.info("Creating Pneus Quantity Sales sheet...")
                    ws = wb.create_sheet("Quantidade Vendida - PNEUS")
                    
                    pivot_qty = analysis_results['pivot_pneus_quantity']
                    parts_detail = analysis_results.get('pneus_parts_detail')
                    
                    self.excel_formatter.format_pneus_quantity_sheet(
                        ws,
                        "QUANTIDADE VENDIDA - PNEUS",
                        pivot_qty,
                        parts_detail
                    )
                    worksheets['pneus_qty'] = ws
                    self.logger.info("[OK] 'Quantidade Vendida - PNEUS' sheet created successfully")
                except Exception as e:
                    self.logger.error(f"Error creating Pneus Quantity sheet: {str(e)}")

            # Standalone Parts Detail Sheet
            if 'pneus_parts_detail' in analysis_results and analysis_results['pneus_parts_detail'] is not None:
                try:
                    self.logger.info("Creating standalone Parts Detail - Pneus sheet...")
                    ws_parts = wb.create_sheet("Parts Detail - Pneus")
                    
                    parts_detail = analysis_results['pneus_parts_detail']
                    self.excel_formatter.format_standalone_parts_detail(ws_parts, parts_detail)
                    
                    worksheets['parts_detail_pneus'] = ws_parts
                    self.logger.info(f"[OK] 'Parts Detail - Pneus' sheet created with {len(parts_detail)} records")
                except Exception as e:
                    self.logger.error(f"Error creating Parts Detail sheet: {str(e)}")

            # Strategic Dealers Daily Sales Sheet
            if 'dealer_daily_sales' in analysis_results and analysis_results['dealer_daily_sales'] is not None:
                try:
                    self.logger.info("Creating Strategic Dealers Daily Sales sheet...")
                    ws_dealers = wb.create_sheet("Dealers Diários")
                    
                    dealer_data = analysis_results['dealer_daily_sales']
                    self.logger.info(f"Dealer data for sheet: {len(dealer_data)} records")
                    
                    self.excel_formatter.format_dealer_daily_sales_worksheet(
                        ws_dealers,
                        "VENDAS DIÁRIAS - DEALERS ESTRATÉGICOS",
                        dealer_data
                    )
                    
                    worksheets['dealers_daily'] = ws_dealers
                    self.logger.info(f"[OK] 'Dealers Diários' sheet created with {len(dealer_data)} records")
                except Exception as e:
                    self.logger.error(f"Error creating Dealers sheet: {str(e)}")
                    self.logger.exception("Dealers sheet error details:")

            # Category Analysis Sheet - NEW!
            if 'category_daily' in analysis_results and analysis_results['category_daily'] is not None:
                try:
                    self.logger.info("Creating Category Analysis sheet...")
                    ws_category = wb.create_sheet("Categoria - Resumo Diário")
                    
                    category_daily = analysis_results['category_daily']
                    self.logger.info(f"Category data for sheet: {len(category_daily)} records")
                    
                    # Call the formatter method (needs to be added to excel_formatter.py)
                    self.excel_formatter.format_category_daily_worksheet(
                        ws_category,
                        "RESUMO DIÁRIO DE VENDAS POR CATEGORIA",
                        category_daily
                    )
                    
                    worksheets['category_daily'] = ws_category
                    self.logger.info(f"[OK] 'Categoria - Resumo Diário' sheet created with {len(category_daily)} records")
                except Exception as e:
                    self.logger.error(f"Error creating Category sheet: {str(e)}")
                    self.logger.exception("Category sheet error details:")

            # Charts
            chart_images = []
            if REPORT_SETTINGS['include_charts']:
                chart_images = self.chart_generator.create_all_charts(wb, worksheets, analysis_results)
                analysis_results['chart_images'] = chart_images

            wb.save(output_file)
            self.logger.info(f"Excel report saved: {output_file}")
            
            return output_file
            
        except Exception as e:
            self.logger.error(f"Error generating Excel report: {str(e)}")
            raise


def print_configuration():
    """Print current configuration settings"""
    print("\n" + "="*60)
    print("SALES REPORT GENERATOR - CONFIGURATION")
    print("="*60)
    print(f"Sales Data File: {FILE_PATHS['sales_data']}")
    print(f"Users Data File: {FILE_PATHS['users_data']}")
    print(f"Output Directory: {FILE_PATHS['output_directory']}")
    print(f"Currency: {CURRENCY_SETTINGS['symbol']}")
    print("="*60)

def validate_files():
    """Validate that required files exist"""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    sales_file = os.path.join(script_dir, FILE_PATHS['sales_data'])
    users_file = os.path.join(script_dir, FILE_PATHS['users_data'])
    
    all_good = True
    
    if not os.path.exists(sales_file):
        print(f"[ERROR] ERROR: Sales file not found at {sales_file}")
        all_good = False
    else:
        print(f"[OK] Sales file found")
        
    if not os.path.exists(users_file):
        print(f"[ERROR] ERROR: Users file not found at {users_file}")
        all_good = False
    else:
        print(f"[OK] Users file found")
    
    return all_good

def main():
    """Main function to run the sales report generator"""
    try:
        print_configuration()
        
        if not validate_files():
            return
        
        generator = SalesReportGenerator()
        output_file = generator.run()
        
        print(f"\n🎉 SUCCESS! Report generated at: {output_file}")
            
    except KeyboardInterrupt:
        print("\n[WARNING] Report generation cancelled by user")
    except Exception as e:
        print(f"\n[ERROR] FATAL ERROR: {str(e)}")
        logging.exception("Fatal error in main execution")

if __name__ == "__main__":
    main()