#!/usr/bin/env python3
"""
Sales Target vs Actual Comparison Module
Compares sales targets from plano.csv with actual sales from vendasmes.csv
Handles daily sales data by PV (Point of Sale)
"""

import pandas as pd
import numpy as np
import os
import logging
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, PatternFill, GradientFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.cell.cell import MergedCell
import matplotlib.pyplot as plt

# Import configuration (assuming config.py exists)
try:
    from config import *
except ImportError:
    # Fallback configuration if config.py doesn't exist
    CSV_SETTINGS = {'delimiter': ';', 'encoding': 'utf-8-sig', 'on_bad_lines': 'warn'}
    CURRENCY_SETTINGS = {'symbol': 'Kz'}
    EXCEL_STYLES = {
        'header_color_start': "2E86C1", 'header_color_end': "5DADE2",
        'header_font_color': "FFFFFF", 'title_color': "1F4E78",
        'good_performance_color': "C6EFCE", 'bad_performance_color': "FFC7CE",
        'warning_performance_color': "FFEB3B", 'total_color': "D9D9D9"
    }

# Target comparison specific settings
TARGET_COMPARISON_SETTINGS = {
    'target_file': 'plano.csv',
    'sales_file': 'vendasmes.csv',
    'output_file': 'Target_vs_Actual_Analysis.xlsx',
    'performance_thresholds': {
        'excellent': 110,    # >= 110% of target
        'good': 100,         # >= 100% of target
        'warning': 80,       # >= 80% of target
        'poor': 80           # < 80% of target
    }
}

class TargetComparisonAnalyzer:
    """Analyze sales performance against targets"""
    
    def __init__(self):
        self.script_dir = os.path.dirname(os.path.abspath(__file__))
        self.target_file = os.path.join(self.script_dir, TARGET_COMPARISON_SETTINGS['target_file'])
        self.sales_file = os.path.join(self.script_dir, TARGET_COMPARISON_SETTINGS['sales_file'])
        self.logger = self._setup_logging()
        
        self.df_targets = None
        self.df_sales = None
        self.comparison_results = None
        
    def _setup_logging(self):
        """Setup logging for the analyzer"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('target_comparison.log', encoding='utf-8'),
                logging.StreamHandler()
            ]
        )
        return logging.getLogger(__name__)

    def load_data(self):
        """Load target and sales data from CSV files"""
        try:
            self.logger.info("Loading target and sales data...")
            
            # Check if files exist
            if not os.path.exists(self.target_file):
                raise FileNotFoundError(f"Target file not found: {self.target_file}")
            if not os.path.exists(self.sales_file):
                raise FileNotFoundError(f"Sales file not found: {self.sales_file}")
            
            # Load target data (plano.csv)
            self.df_targets = pd.read_csv(self.target_file, **CSV_SETTINGS)
            self.logger.info(f"Loaded target data: {len(self.df_targets)} records")
            self.logger.info(f"Target columns: {list(self.df_targets.columns)}")
            
            # Load sales data (vendasmes.csv)
            self.df_sales = pd.read_csv(self.sales_file, **CSV_SETTINGS)
            self.logger.info(f"Loaded sales data: {len(self.df_sales)} records")
            self.logger.info(f"Sales columns: {list(self.df_sales.columns)}")
            
            # Clean and standardize data
            self._clean_data()
            
            return True
            
        except Exception as e:
            self.logger.error(f"Error loading data: {str(e)}")
            raise

    def _clean_data(self):
        """Clean and standardize the data"""
        try:
            self.logger.info("Cleaning and standardizing data...")
            
            # Clean target data
            if 'PV' in self.df_targets.columns:
                self.df_targets['PV'] = self.df_targets['PV'].astype(str).str.replace('PV', '').str.strip()
            
            # Clean sales data
            if 'PV' in self.df_sales.columns:
                self.df_sales['PV'] = self.df_sales['PV'].astype(str).str.strip()
            
            # Handle sales amount column (detect P.Liq Total or similar)
            sales_column = None
            for col in ['P.Liq Total', 'Preço Líquido', 'Vendas', 'Sales', 'Amount']:
                if col in self.df_sales.columns:
                    sales_column = col
                    break
            
            if sales_column is None:
                # If no standard column found, try to find numeric columns
                numeric_cols = self.df_sales.select_dtypes(include=[np.number]).columns
                if len(numeric_cols) > 0:
                    sales_column = numeric_cols[0]
                    self.logger.warning(f"No standard sales column found, using: {sales_column}")
                else:
                    raise ValueError("No suitable sales amount column found in sales data")
            
            self.sales_column = sales_column
            self.logger.info(f"Using sales column: {self.sales_column}")
            
            # Clean numeric values
            for df, name in [(self.df_targets, 'targets'), (self.df_sales, 'sales')]:
                numeric_columns = df.select_dtypes(include=[np.number]).columns
                for col in numeric_columns:
                    if col in df.columns:
                        # Handle string representations of numbers
                        if df[col].dtype == 'object':
                            df[col] = (df[col].astype(str)
                                     .str.replace(r'[^\d.,-]', '', regex=True)
                                     .str.replace(',', '.')
                                     .replace('', np.nan))
                            df[col] = pd.to_numeric(df[col], errors='coerce')
                        
                        df[col] = df[col].fillna(0)
            
            self.logger.info("Data cleaning completed")
            
        except Exception as e:
            self.logger.error(f"Error cleaning data: {str(e)}")
            raise

    def analyze_performance(self):
        """Perform target vs actual analysis"""
        try:
            self.logger.info("Performing target vs actual analysis...")
            
            # Aggregate sales by PV
            sales_by_pv = self._aggregate_sales_by_pv()
            
            # Aggregate targets by PV
            targets_by_pv = self._aggregate_targets_by_pv()
            
            # Merge targets and actuals
            comparison = self._merge_targets_and_actuals(targets_by_pv, sales_by_pv)
            
            # Calculate performance metrics
            comparison = self._calculate_performance_metrics(comparison)
            
            # Add performance categories
            comparison = self._categorize_performance(comparison)
            
            self.comparison_results = comparison
            self.logger.info(f"Analysis completed for {len(comparison)} PVs")
            
            return comparison
            
        except Exception as e:
            self.logger.error(f"Error in performance analysis: {str(e)}")
            raise

    def _aggregate_sales_by_pv(self):
        """Aggregate actual sales by PV"""
        try:
            # Group by PV and sum sales
            sales_agg = self.df_sales.groupby('PV').agg({
                self.sales_column: 'sum',
                'Quantidad': 'sum' if 'Quantidad' in self.df_sales.columns else lambda x: 0
            }).reset_index()
            
            sales_agg.columns = ['PV', 'Actual_Sales', 'Actual_Quantity']
            
            # Ensure PV is string for consistent merging
            sales_agg['PV'] = sales_agg['PV'].astype(str)
            
            self.logger.info(f"Sales aggregated for {len(sales_agg)} PVs")
            return sales_agg
            
        except Exception as e:
            self.logger.error(f"Error aggregating sales: {str(e)}")
            raise

    def _aggregate_targets_by_pv(self):
        """Aggregate targets by PV"""
        try:
            # Detect target columns (usually numeric columns)
            target_columns = []
            
            # Common target column names
            common_target_names = ['Target', 'Meta', 'Objetivo', 'Plan', 'Budget', 'Orcamento']
            
            for col in self.df_targets.columns:
                if any(name.lower() in col.lower() for name in common_target_names):
                    target_columns.append(col)
                elif self.df_targets[col].dtype in ['int64', 'float64'] and col != 'PV':
                    target_columns.append(col)
            
            if not target_columns:
                # If no obvious target columns, use all numeric columns except PV
                target_columns = [col for col in self.df_targets.select_dtypes(include=[np.number]).columns 
                                if col != 'PV']
            
            if not target_columns:
                raise ValueError("No target columns found in target data")
            
            self.logger.info(f"Using target columns: {target_columns}")
            
            # Aggregate targets
            if 'PV' in self.df_targets.columns:
                # Group by PV
                targets_agg = self.df_targets.groupby('PV')[target_columns].sum().reset_index()
                targets_agg['Target_Sales'] = targets_agg[target_columns].sum(axis=1)
            else:
                # If no PV column, assume each row is a different PV
                targets_agg = self.df_targets.copy()
                targets_agg['PV'] = range(len(targets_agg))
                targets_agg['Target_Sales'] = targets_agg[target_columns].sum(axis=1)
            
            # Keep only PV and Target_Sales
            targets_agg = targets_agg[['PV', 'Target_Sales']]
            targets_agg['PV'] = targets_agg['PV'].astype(str)
            
            self.logger.info(f"Targets aggregated for {len(targets_agg)} PVs")
            return targets_agg
            
        except Exception as e:
            self.logger.error(f"Error aggregating targets: {str(e)}")
            raise

    def _merge_targets_and_actuals(self, targets, actuals):
        """Merge target and actual data"""
        try:
            # Merge on PV
            comparison = pd.merge(targets, actuals, on='PV', how='outer')
            
            # Fill missing values
            comparison['Target_Sales'] = comparison['Target_Sales'].fillna(0)
            comparison['Actual_Sales'] = comparison['Actual_Sales'].fillna(0)
            comparison['Actual_Quantity'] = comparison['Actual_Quantity'].fillna(0)
            
            # Sort by PV
            comparison['PV_numeric'] = pd.to_numeric(comparison['PV'], errors='coerce')
            comparison = comparison.sort_values('PV_numeric').drop('PV_numeric', axis=1)
            
            self.logger.info(f"Merged data for {len(comparison)} PVs")
            return comparison
            
        except Exception as e:
            self.logger.error(f"Error merging data: {str(e)}")
            raise

    def _calculate_performance_metrics(self, comparison):
        """Calculate performance metrics"""
        try:
            # Calculate variance and percentage
            comparison['Variance'] = comparison['Actual_Sales'] - comparison['Target_Sales']
            comparison['Performance_%'] = np.where(
                comparison['Target_Sales'] > 0,
                (comparison['Actual_Sales'] / comparison['Target_Sales'] * 100).round(2),
                0
            )
            
            # Calculate absolute variance percentage
            comparison['Variance_%'] = np.where(
                comparison['Target_Sales'] > 0,
                (comparison['Variance'] / comparison['Target_Sales'] * 100).round(2),
                0
            )
            
            self.logger.info("Performance metrics calculated")
            return comparison
            
        except Exception as e:
            self.logger.error(f"Error calculating performance metrics: {str(e)}")
            raise

    def _categorize_performance(self, comparison):
        """Categorize performance based on thresholds"""
        try:
            thresholds = TARGET_COMPARISON_SETTINGS['performance_thresholds']
            
            def categorize(performance):
                if performance >= thresholds['excellent']:
                    return 'Excellent'
                elif performance >= thresholds['good']:
                    return 'Good'
                elif performance >= thresholds['warning']:
                    return 'Warning'
                else:
                    return 'Poor'
            
            comparison['Performance_Category'] = comparison['Performance_%'].apply(categorize)
            
            self.logger.info("Performance categorization completed")
            return comparison
            
        except Exception as e:
            self.logger.error(f"Error categorizing performance: {str(e)}")
            raise

    def create_summary_statistics(self):
        """Create summary statistics"""
        try:
            if self.comparison_results is None:
                raise ValueError("No comparison results available. Run analyze_performance() first.")
            
            summary = {
                'Total_PVs': len(self.comparison_results),
                'Total_Target': self.comparison_results['Target_Sales'].sum(),
                'Total_Actual': self.comparison_results['Actual_Sales'].sum(),
                'Total_Variance': self.comparison_results['Variance'].sum(),
                'Overall_Performance_%': 0,
                'PVs_Above_Target': 0,
                'PVs_Below_Target': 0,
                'Best_Performer': '',
                'Worst_Performer': '',
                'Average_Performance_%': 0
            }
            
            # Calculate overall performance
            if summary['Total_Target'] > 0:
                summary['Overall_Performance_%'] = round(
                    (summary['Total_Actual'] / summary['Total_Target'] * 100), 2
                )
            
            # Count PVs above/below target
            summary['PVs_Above_Target'] = len(
                self.comparison_results[self.comparison_results['Performance_%'] >= 100]
            )
            summary['PVs_Below_Target'] = len(
                self.comparison_results[self.comparison_results['Performance_%'] < 100]
            )
            
            # Find best and worst performers
            if len(self.comparison_results) > 0:
                best_idx = self.comparison_results['Performance_%'].idxmax()
                worst_idx = self.comparison_results['Performance_%'].idxmin()
                
                summary['Best_Performer'] = f"PV{self.comparison_results.loc[best_idx, 'PV']} ({self.comparison_results.loc[best_idx, 'Performance_%']:.1f}%)"
                summary['Worst_Performer'] = f"PV{self.comparison_results.loc[worst_idx, 'PV']} ({self.comparison_results.loc[worst_idx, 'Performance_%']:.1f}%)"
            
            # Calculate average performance
            summary['Average_Performance_%'] = round(self.comparison_results['Performance_%'].mean(), 2)
            
            # Performance category breakdown
            category_counts = self.comparison_results['Performance_Category'].value_counts()
            for category in ['Excellent', 'Good', 'Warning', 'Poor']:
                summary[f'{category}_Count'] = category_counts.get(category, 0)
            
            self.logger.info("Summary statistics created")
            return summary
            
        except Exception as e:
            self.logger.error(f"Error creating summary statistics: {str(e)}")
            raise

    def generate_excel_report(self, output_dir='reports'):
        """Generate comprehensive Excel report"""
        try:
            self.logger.info("Generating Excel report...")
            
            # Create output directory
            os.makedirs(output_dir, exist_ok=True)
            
            # Create output file path
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_file = os.path.join(
                output_dir, 
                TARGET_COMPARISON_SETTINGS['output_file'].replace('.xlsx', f'_{timestamp}.xlsx')
            )
            
            # Create workbook
            wb = Workbook()
            wb.remove(wb.active)
            
            # Create summary sheet
            self._create_summary_sheet(wb)
            
            # Create detailed comparison sheet
            self._create_detailed_sheet(wb)
            
            # Create performance analysis sheet
            self._create_performance_sheet(wb)
            
            # Create charts sheet
            self._create_charts_sheet(wb)
            
            # Save workbook
            wb.save(output_file)
            self.logger.info(f"Excel report saved: {output_file}")
            
            return output_file
            
        except Exception as e:
            self.logger.error(f"Error generating Excel report: {str(e)}")
            raise

    def _create_summary_sheet(self, wb):
        """Create summary sheet with key metrics"""
        try:
            ws = wb.create_sheet("Summary")
            
            # Get summary statistics
            summary = self.create_summary_statistics()
            
            # Create summary data
            summary_data = [
                ['Métrica', 'Valor'],
                ['Total de PVs', summary['Total_PVs']],
                ['Meta Total', f"{summary['Total_Target']:,.2f} {CURRENCY_SETTINGS['symbol']}"],
                ['Vendas Totais', f"{summary['Total_Actual']:,.2f} {CURRENCY_SETTINGS['symbol']}"],
                ['Variação Total', f"{summary['Total_Variance']:,.2f} {CURRENCY_SETTINGS['symbol']}"],
                ['Performance Geral (%)', f"{summary['Overall_Performance_%']:.2f}%"],
                ['PVs Acima da Meta', summary['PVs_Above_Target']],
                ['PVs Abaixo da Meta', summary['PVs_Below_Target']],
                ['Melhor Performance', summary['Best_Performer']],
                ['Pior Performance', summary['Worst_Performer']],
                ['Performance Média (%)', f"{summary['Average_Performance_%']:.2f}%"],
                ['', ''],
                ['Categorias de Performance', ''],
                ['Excelente', summary.get('Excellent_Count', 0)],
                ['Bom', summary.get('Good_Count', 0)],
                ['Atenção', summary.get('Warning_Count', 0)],
                ['Ruim', summary.get('Poor_Count', 0)]
            ]
            
            # Add data to worksheet
            for row in summary_data:
                ws.append(row)
            
            # Format the sheet
            self._format_summary_sheet(ws)
            
            self.logger.info("Summary sheet created")
            
        except Exception as e:
            self.logger.error(f"Error creating summary sheet: {str(e)}")
            raise

    def _create_detailed_sheet(self, wb):
        """Create detailed comparison sheet"""
        try:
            ws = wb.create_sheet("Detailed Comparison")
            
            # Prepare data for output
            output_data = self.comparison_results.copy()
            output_data['PV'] = 'PV' + output_data['PV'].astype(str)
            
            # Format currency columns
            for col in ['Target_Sales', 'Actual_Sales', 'Variance']:
                output_data[col] = output_data[col].apply(
                    lambda x: f"{x:,.2f} {CURRENCY_SETTINGS['symbol']}"
                )
            
            # Format percentage columns
            for col in ['Performance_%', 'Variance_%']:
                output_data[col] = output_data[col].apply(lambda x: f"{x:.2f}%")
            
            # Rename columns for better presentation
            output_data = output_data.rename(columns={
                'PV': 'Ponto de Venda',
                'Target_Sales': 'Meta',
                'Actual_Sales': 'Vendas Reais',
                'Actual_Quantity': 'Quantidade',
                'Variance': 'Variação',
                'Performance_%': 'Performance (%)',
                'Variance_%': 'Variação (%)',
                'Performance_Category': 'Categoria'
            })
            
            # Add data to worksheet
            for row in dataframe_to_rows(output_data, index=False, header=True):
                ws.append(row)
            
            # Format the sheet
            self._format_detailed_sheet(ws)
            
            self.logger.info("Detailed comparison sheet created")
            
        except Exception as e:
            self.logger.error(f"Error creating detailed sheet: {str(e)}")
            raise

    def _create_performance_sheet(self, wb):
        """Create performance analysis sheet"""
        try:
            ws = wb.create_sheet("Performance Analysis")
            
            # Create performance category summary
            category_summary = self.comparison_results.groupby('Performance_Category').agg({
                'PV': 'count',
                'Target_Sales': 'sum',
                'Actual_Sales': 'sum',
                'Variance': 'sum'
            }).reset_index()
            
            category_summary.columns = ['Categoria', 'Quantidade_PVs', 'Meta_Total', 'Vendas_Total', 'Variação_Total']
            
            # Add performance percentage
            category_summary['Performance_%'] = np.where(
                category_summary['Meta_Total'] > 0,
                (category_summary['Vendas_Total'] / category_summary['Meta_Total'] * 100).round(2),
                0
            )
            
            # Format currency columns
            for col in ['Meta_Total', 'Vendas_Total', 'Variação_Total']:
                category_summary[col] = category_summary[col].apply(
                    lambda x: f"{x:,.2f} {CURRENCY_SETTINGS['symbol']}"
                )
            
            category_summary['Performance_%'] = category_summary['Performance_%'].apply(lambda x: f"{x:.2f}%")
            
            # Rename columns
            category_summary = category_summary.rename(columns={
                'Categoria': 'Categoria de Performance',
                'Quantidade_PVs': 'Quantidade de PVs',
                'Meta_Total': 'Meta Total',
                'Vendas_Total': 'Vendas Total',
                'Variação_Total': 'Variação Total',
                'Performance_%': 'Performance (%)'
            })
            
            # Add data to worksheet
            for row in dataframe_to_rows(category_summary, index=False, header=True):
                ws.append(row)
            
            # Format the sheet
            self._format_performance_sheet(ws)
            
            self.logger.info("Performance analysis sheet created")
            
        except Exception as e:
            self.logger.error(f"Error creating performance sheet: {str(e)}")
            raise

    def _create_charts_sheet(self, wb):
        """Create charts sheet with visualizations"""
        try:
            ws = wb.create_sheet("Charts")
            
            # Prepare chart data
            chart_data = self.comparison_results.copy()
            chart_data['PV_Label'] = 'PV' + chart_data['PV'].astype(str)
            
            # Sort by performance for better visualization
            chart_data = chart_data.sort_values('Performance_%', ascending=False)
            
            # Limit to top 15 PVs for chart readability
            top_pvs = chart_data.head(15)
            
            # Add chart data to worksheet
            ws.append(['PV', 'Meta', 'Vendas Reais', 'Performance (%)'])
            for _, row in top_pvs.iterrows():
                ws.append([
                    row['PV_Label'],
                    row['Target_Sales'],
                    row['Actual_Sales'],
                    row['Performance_%']
                ])
            
            # Create bar chart for Target vs Actual
            chart = BarChart()
            chart.type = "col"
            chart.style = 12
            chart.title = "Target vs Actual Sales (Top 15 PVs)"
            chart.y_axis.title = f"Sales ({CURRENCY_SETTINGS['symbol']})"
            chart.x_axis.title = "Point of Sale"
            chart.height = 15
            chart.width = 25
            
            # Add data to chart
            data = Reference(ws, min_col=2, max_col=3, min_row=1, max_row=len(top_pvs) + 1)
            cats = Reference(ws, min_col=1, min_row=2, max_row=len(top_pvs) + 1)
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            
            ws.add_chart(chart, "F2")
            
            self.logger.info("Charts sheet created")
            
        except Exception as e:
            self.logger.error(f"Error creating charts sheet: {str(e)}")
            raise

    def _format_summary_sheet(self, ws):
        """Format summary sheet"""
        self._apply_basic_formatting(ws, "RESUMO: TARGET vs ACTUAL")

    def _format_detailed_sheet(self, ws):
        """Format detailed sheet with conditional formatting"""
        self._apply_basic_formatting(ws, "COMPARAÇÃO DETALHADA: TARGET vs ACTUAL")
        
        # Apply conditional formatting based on performance
        try:
            excellent_fill = PatternFill(start_color=EXCEL_STYLES['good_performance_color'], 
                                       end_color=EXCEL_STYLES['good_performance_color'], 
                                       fill_type="solid")
            warning_fill = PatternFill(start_color=EXCEL_STYLES['warning_performance_color'], 
                                     end_color=EXCEL_STYLES['warning_performance_color'], 
                                     fill_type="solid")
            poor_fill = PatternFill(start_color=EXCEL_STYLES['bad_performance_color'], 
                                  end_color=EXCEL_STYLES['bad_performance_color'], 
                                  fill_type="solid")
            
            # Find performance category column
            category_col = None
            for idx, cell in enumerate(ws[3], 1):
                if cell.value and 'categoria' in str(cell.value).lower():
                    category_col = idx
                    break
            
            if category_col:
                for row in range(4, ws.max_row + 1):
                    cell = ws.cell(row=row, column=category_col)
                    if cell.value:
                        if 'excellent' in str(cell.value).lower() or 'bom' in str(cell.value).lower():
                            cell.fill = excellent_fill
                        elif 'warning' in str(cell.value).lower() or 'atenção' in str(cell.value).lower():
                            cell.fill = warning_fill
                        elif 'poor' in str(cell.value).lower() or 'ruim' in str(cell.value).lower():
                            cell.fill = poor_fill
                            
        except Exception as e:
            self.logger.warning(f"Could not apply conditional formatting: {str(e)}")

    def _format_performance_sheet(self, ws):
        """Format performance sheet"""
        self._apply_basic_formatting(ws, "ANÁLISE DE PERFORMANCE POR CATEGORIA")

    def _apply_basic_formatting(self, ws, title):
        """Apply basic formatting to worksheet"""
        try:
            # Define styles
            header_fill = GradientFill(
                stop=(EXCEL_STYLES['header_color_start'], EXCEL_STYLES['header_color_end']), 
                type="linear"
            )
            header_font = Font(color=EXCEL_STYLES['header_font_color'], bold=True, size=12)
            title_font = Font(size=16, bold=True, color=EXCEL_STYLES['title_color'])
            border = Border(
                left=Side(style='thin'), right=Side(style='thin'), 
                top=Side(style='thin'), bottom=Side(style='thin')
            )

            # Set title
            ws.insert_rows(1)
            ws['A1'] = title
            ws['A1'].font = title_font
            ws.merge_cells(f'A1:{chr(64 + ws.max_column)}1')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].fill = GradientFill(
                stop=(EXCEL_STYLES['title_color'], "E6B8B7"), 
                type="linear"
            )

            # Format headers (now in row 3)
            if ws.max_row >= 3:
                for cell in ws[3]:
                    if cell.value:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                        cell.border = border

            # Format data cells
            for row in ws.iter_rows(min_row=4, max_row=ws.max_row):
                for cell in row:
                    if cell.value is not None:
                        cell.border = border
                        cell.alignment = Alignment(horizontal='center', vertical='center')

            # Adjust column widths
            for column in ws.columns:
                max_length = 0
                column_letter = None
                for cell in column:
                    if not isinstance(cell, MergedCell) and cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                        if column_letter is None:
                            column_letter = cell.column_letter
                if column_letter:
                    ws.column_dimensions[column_letter].width = min(max(max_length + 4, 15), 40)

            # Set row heights
            ws.row_dimensions[1].height = 30
            
        except Exception as e:
            self.logger.error(f"Error applying basic formatting: {str(e)}")

    def run_analysis(self):
        """Run complete target vs actual analysis"""
        try:
            self.logger.info("="*60)
            self.logger.info("STARTING TARGET vs ACTUAL ANALYSIS")
            self.logger.info("="*60)
            
            # Load data
            self.load_data()
            
            # Perform analysis
            self.analyze_performance()
            
            # Generate Excel report
            output_file = self.generate_excel_report()
            
            # Print summary to console
            self._print_summary_to_console()
            
            self.logger.info("="*60)
            self.logger.info("TARGET vs ACTUAL ANALYSIS COMPLETED")
            self.logger.info(f"Report saved: {output_file}")
            self.logger.info("="*60)
            
            return output_file
            
        except Exception as e:
            self.logger.error(f"Error in analysis: {str(e)}")
            raise

    def _print_summary_to_console(self):
        """Print analysis summary to console"""
        try:
            summary = self.create_summary_statistics()
            
            print("\n" + "="*60)
            print("TARGET vs ACTUAL ANALYSIS SUMMARY")
            print("="*60)
            print(f"Total PVs Analyzed: {summary['Total_PVs']}")
            print(f"Total Target: {summary['Total_Target']:,.2f} {CURRENCY_SETTINGS['symbol']}")
            print(f"Total Actual: {summary['Total_Actual']:,.2f} {CURRENCY_SETTINGS['symbol']}")
            print(f"Overall Performance: {summary['Overall_Performance_%']:.2f}%")
            print(f"PVs Above Target: {summary['PVs_Above_Target']}")
            print(f"PVs Below Target: {summary['PVs_Below_Target']}")
            print(f"Best Performer: {summary['Best_Performer']}")
            print(f"Worst Performer: {summary['Worst_Performer']}")
            print("\nPerformance Categories:")
            print(f"  Excellent: {summary.get('Excellent_Count', 0)} PVs")
            print(f"  Good: {summary.get('Good_Count', 0)} PVs") 
            print(f"  Warning: {summary.get('Warning_Count', 0)} PVs")
            print(f"  Poor: {summary.get('Poor_Count', 0)} PVs")
            print("="*60)
            
        except Exception as e:
            self.logger.error(f"Error printing summary: {str(e)}")


# Utility functions for handling daily sales data format
def parse_daily_sales_data(data_string):
    """
    Parse daily sales data from string format like:
    'PV VENDAS DIARIA PV20 405 816 300 17 644 187 PV60 321 720 770 13 987 860'
    """
    try:
        # Split the string into tokens
        tokens = data_string.strip().split()
        
        # Find PV entries
        pv_data = []
        current_pv = None
        values = []
        
        for token in tokens:
            if token.startswith('PV') and len(token) > 2:
                # Save previous PV data if exists
                if current_pv is not None and values:
                    pv_data.append({
                        'PV': current_pv,
                        'Daily_Sales': values
                    })
                
                # Start new PV
                current_pv = token[2:]  # Remove 'PV' prefix
                values = []
            else:
                # Try to parse as number
                try:
                    # Handle space-separated numbers (like '405 816 300')
                    num_value = float(token.replace(' ', ''))
                    values.append(num_value)
                except ValueError:
                    continue
        
        # Don't forget the last PV
        if current_pv is not None and values:
            pv_data.append({
                'PV': current_pv,
                'Daily_Sales': values
            })
        
        return pv_data
        
    except Exception as e:
        logging.error(f"Error parsing daily sales data: {str(e)}")
        return []


def create_sample_files():
    """Create sample CSV files for testing"""
    try:
        # Sample target data (plano.csv)
        target_data = {
            'PV': ['20', '60', '70', '75', '80', '87'],
            'Target_Monthly': [15000000, 12000000, 8000000, 9000000, 3500000, 11000000],
            'Target_Daily': [500000, 400000, 266667, 300000, 116667, 366667]
        }
        
        df_targets = pd.DataFrame(target_data)
        df_targets.to_csv('plano.csv', sep=';', index=False, encoding='utf-8-sig')
        
        # Sample sales data (vendasmes.csv) - simplified version
        sales_data = {
            'PV': ['20', '20', '60', '60', '70', '70', '75', '75', '80', '80', '87', '87'],
            'P.Liq Total': [405816300, 17644187, 321720770, 13987860, 196499710, 8543466, 
                           229245100, 9967178, 69582530, 3025327, 275366590, 11972460],
            'Custo Total': [300000000, 12000000, 250000000, 10000000, 150000000, 6000000,
                           180000000, 7000000, 50000000, 2000000, 200000000, 8000000],
            'Quantidad': [100, 50, 80, 40, 60, 30, 70, 35, 25, 15, 85, 45],
            'Oper': [1, 2, 1, 3, 2, 1, 3, 2, 1, 3, 2, 1],
            'M': ['T', 'T', 'H', 'H', 'P', 'P', 'T', 'T', 'H', 'H', 'P', 'P'],
            'DT': ['1', '2', '1', '2', '1', '2', '1', '2', '1', '2', '1', '2']
        }
        
        df_sales = pd.DataFrame(sales_data)
        df_sales.to_csv('vendasmes.csv', sep=';', index=False, encoding='utf-8-sig')
        
        print("✅ Sample files created:")
        print("  - plano.csv (target data)")
        print("  - vendasmes.csv (sales data)")
        print("You can now run the target comparison analysis!")
        
        return True
        
    except Exception as e:
        logging.error(f"Error creating sample files: {str(e)}")
        return False


# Main execution function
def main():
    """Main function to run target comparison analysis"""
    try:
        print("TARGET vs ACTUAL SALES ANALYSIS")
        print("="*40)
        
        # Check if files exist, create samples if not
        if not os.path.exists('plano.csv') or not os.path.exists('vendasmes.csv'):
            print("Required files not found. Creating sample files...")
            if create_sample_files():
                print("Sample files created successfully!")
            else:
                print("Failed to create sample files.")
                return
        
        # Run the analysis
        analyzer = TargetComparisonAnalyzer()
        output_file = analyzer.run_analysis()
        
        print(f"\n🎉 SUCCESS! Target comparison report generated:")
        print(f"📊 {output_file}")
        
    except KeyboardInterrupt:
        print("\n⚠️ Analysis cancelled by user")
    except Exception as e:
        print(f"\n❌ ERROR: {str(e)}")
        logging.exception("Fatal error in target comparison analysis")


if __name__ == "__main__":
    main()