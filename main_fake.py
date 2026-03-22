#!/usr/bin/env python3
"""
Sales Report Generator - Main Module (SIMPLIFIED VERSION)
Works with basic Excel formatting to avoid method compatibility issues
"""

import os
import sys
import logging
import pandas as pd
import numpy as np
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

# Import custom modules
from data_processor import DataProcessor
from analysis_engine import AnalysisEngine
from chart_generator import ChartGenerator
from email_sender import EmailSender
from config import *

class SalesReportGenerator:
    """Main class for generating sales reports"""
    
    def __init__(self):
        """Initialize the report generator"""
        self.setup_logging()
        self.logger = logging.getLogger(__name__)
        self.data_processor = DataProcessor()
        self.analysis_engine = None
        self.chart_generator = None
        self.email_sender = None
        
    def setup_logging(self):
        """Configure logging"""
        log_format = '%(asctime)s - %(levelname)s - %(message)s'
        logging.basicConfig(
            level=logging.INFO,
            format=log_format,
            handlers=[
                logging.FileHandler(FILE_PATHS['log_file'], encoding='utf-8'),
                logging.StreamHandler(sys.stdout)
            ]
        )
    
    def run(self):
        """Main execution flow"""
        try:
            self.logger.info("="*80)
            self.logger.info("STARTING SALES REPORT GENERATION")
            self.logger.info("="*80)
            
            # Step 1: Load and process data
            self.logger.info("\nStep 1: Loading and processing data...")
            if not self.data_processor.load_data():
                raise Exception("Failed to load data")
            self.logger.info("[OK] Data loaded successfully")
            
            # Step 2: Initialize analysis engine
            self.logger.info("\nStep 2: Initializing analysis engine...")
            self.analysis_engine = AnalysisEngine(self.data_processor)
            self.logger.info("[OK] Analysis engine initialized")
            
            # Step 3: Perform all analyses
            self.logger.info("\nStep 3: Performing sales analyses...")
            analysis_results = self._perform_analyses()
            self.logger.info("[OK] All analyses completed")
            
            # Step 4: Generate Excel report
            self.logger.info("\nStep 4: Generating Excel report...")
            output_file = self._generate_excel_report(analysis_results)
            self.logger.info(f"[OK] Excel report generated: {output_file}")
            
            # Step 5: Send email report
            self.logger.info("\nStep 5: Sending email report...")
            self._send_email_report(output_file, analysis_results)
            
            self.logger.info("\n" + "="*80)
            self.logger.info("REPORT GENERATION COMPLETED SUCCESSFULLY")
            self.logger.info("="*80)
            
            return True
            
        except Exception as e:
            self.logger.error(f"\n{'='*80}")
            self.logger.error(f"CRITICAL ERROR: {str(e)}")
            self.logger.error(f"{'='*80}")
            raise
    
    def _perform_analyses(self):
        """Perform all sales analyses"""
        results = {}
        
        try:
            # Sales by Salesperson (needed for executive summary)
            self.logger.info("[PACKAGE] Starting salesperson analysis...")
            results['vendas_vendedor'] = self.analysis_engine.analyze_by_salesperson()
            if results['vendas_vendedor'] is not None:
                self.logger.info("[OK] Salesperson analysis completed")
            
            # Sales by Brand and PV (needed for executive summary)
            self.logger.info("[PACKAGE] Starting brand and PV analysis...")
            vendas_marca, vendas_pv, vendas_marca_pv = self.analysis_engine.analyze_by_brand_and_pv()
            results['vendas_marca'] = vendas_marca
            results['vendas_pv'] = vendas_pv
            results['vendas_marca_pv'] = vendas_marca_pv
            self.logger.info("[OK] Brand and PV analysis completed")
            
            # Executive Summary (AFTER getting the required data)
            self.logger.info("[PACKAGE] Starting executive summary analysis...")
            results['resumo_executivo'] = self.analysis_engine.create_executive_summary(
                results['vendas_vendedor'],
                results['vendas_marca'],
                results['vendas_pv']
            )
            if results['resumo_executivo'] is not None:
                self.logger.info("[OK] Executive summary created")
            
            # Sales by Date and PV
            self.logger.info("[PACKAGE] Starting date x PV analysis...")
            results['pivot_date_pv'] = self.analysis_engine.analyze_date_pv_sales()
            if results['pivot_date_pv'] is not None:
                self.logger.info("[OK] Date x PV analysis completed")
            
            # Sales by PV and Department
            self.logger.info("[PACKAGE] Starting PV x Department analysis...")
            results['vendas_pv_dt'] = self.analysis_engine.analyze_pv_department()
            if results['vendas_pv_dt'] is not None:
                self.logger.info("[OK] PV x Department analysis completed")
            
            # Daily Sales by Department (Toyota, Hino, Pneus)
            self.logger.info("[PACKAGE] Starting daily sales by department analysis...")
            results['daily_sales_toyota'] = self.analysis_engine.analyze_date_pv_sales_by_department('Toyota')
            results['daily_sales_hino'] = self.analysis_engine.analyze_date_pv_sales_by_department('Hino')
            results['daily_sales_pneus'] = self.analysis_engine.analyze_date_pv_sales_by_department('Pneus')
            self.logger.info("[OK] Daily sales by department completed")
            
            # Pneus Quantity Sales Analysis
            self.logger.info("[PACKAGE] Starting Pneus quantity sales analysis...")
            results['pivot_pneus_quantity'], results['pneus_parts_detail'] = self.analysis_engine.analyze_pneus_quantity_sales()
            if results['pivot_pneus_quantity'] is not None:
                self.logger.info("[OK] Pneus quantity sales analysis completed")
            else:
                self.logger.warning("[WARNING] No quantity data found for Pneus")
            
            # Brand x PV Pivot (consolidated for all brands)
            self.logger.info("[PACKAGE] Starting Brand x PV consolidated pivot...")
            results['pivot_brand_pv'] = self.analysis_engine.create_brand_pv_pivot()
            if results['pivot_brand_pv'] is not None:
                self.logger.info("[OK] Brand x PV consolidated pivot created")
            
            # Top 5 Clients and Products (if available)
            if hasattr(self.analysis_engine, 'get_top_clients'):
                self.logger.info("[PACKAGE] Getting top 5 clients...")
                results['top_clients'] = self.analysis_engine.get_top_clients(top_n=5)
                if results['top_clients'] is not None:
                    self.logger.info(f"[OK] Top 5 clients identified: {len(results['top_clients'])} records")
            
            if hasattr(self.analysis_engine, 'get_top_products'):
                self.logger.info("[PACKAGE] Getting top 5 products...")
                results['top_products'] = self.analysis_engine.get_top_products(top_n=5)
                if results['top_products'] is not None:
                    self.logger.info(f"[OK] Top 5 products identified: {len(results['top_products'])} records")
            
            return results
            
        except Exception as e:
            self.logger.error(f"Error during analysis: {str(e)}")
            raise
    
    def _generate_excel_report(self, analysis_results):
        """Generate Excel report with basic formatting"""
        try:
            # Create workbook
            wb = Workbook()
            wb.remove(wb.active)  # Remove default sheet
            
            # Initialize chart generator
            self.chart_generator = ChartGenerator(
                self.data_processor.get_sales_column(),
                FILE_PATHS['temp_image_directory']
            )
            
            # Generate timestamp for filename
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_file = os.path.join(
                FILE_PATHS['output_directory'],
                f"Relatorio_Vendas_Completo_{timestamp}.xlsx"
            )
            
            # Ensure output directory exists
            os.makedirs(FILE_PATHS['output_directory'], exist_ok=True)
            
            # 1. Executive Summary Sheet
            if 'resumo_executivo' in analysis_results and analysis_results['resumo_executivo'] is not None:
                self.logger.info("Creating Executive Summary sheet...")
                ws = wb.create_sheet("Resumo Executivo")
                self._write_dataframe_to_sheet(ws, analysis_results['resumo_executivo'], "Executive Summary")
                self.logger.info("[OK] 'Resumo Executivo' sheet created")
                
                # Export summary charts for email
                try:
                    email_chart_images = self._export_summary_charts_for_email(analysis_results)
                    if email_chart_images:
                        if 'chart_images' not in analysis_results:
                            analysis_results['chart_images'] = []
                        analysis_results['chart_images'].extend(email_chart_images)
                        self.logger.info(f"[OK] Exported {len(email_chart_images)} summary charts for email")
                except Exception as e:
                    self.logger.error(f"Could not export summary charts for email: {str(e)}")
            
            # 2. Sales by Salesperson
            if 'vendas_vendedor' in analysis_results and analysis_results['vendas_vendedor'] is not None:
                self.logger.info("Creating Salesperson Sales sheet...")
                ws = wb.create_sheet("Vendas por Vendedor")
                self._write_dataframe_to_sheet(ws, analysis_results['vendas_vendedor'], "Sales by Salesperson")
                self.logger.info("[OK] 'Vendas por Vendedor' sheet created")
            
            # 3. Sales by PV
            if 'vendas_pv' in analysis_results and analysis_results['vendas_pv'] is not None:
                self.logger.info("Creating PV Sales sheet...")
                ws = wb.create_sheet("Vendas por PV")
                self._write_dataframe_to_sheet(ws, analysis_results['vendas_pv'], "Sales by PV")
                self.logger.info("[OK] 'Vendas por PV' sheet created")
            
            # 4. Sales by Marca
            if 'vendas_marca' in analysis_results and analysis_results['vendas_marca'] is not None:
                self.logger.info("Creating Brand Sales sheet...")
                ws = wb.create_sheet("Vendas por Marca")
                self._write_dataframe_to_sheet(ws, analysis_results['vendas_marca'], "Sales by Brand")
                self.logger.info("[OK] 'Vendas por Marca' sheet created")
            
            # 5. Pneus Quantity Sales
            if 'pivot_pneus_quantity' in analysis_results and analysis_results['pivot_pneus_quantity'] is not None:
                self.logger.info("Creating Pneus Quantity Sales sheet...")
                ws = wb.create_sheet("Quantidade Vendida - PNEUS")
                self._write_dataframe_to_sheet(ws, analysis_results['pivot_pneus_quantity'], "Pneus Quantity Sales")
                self.logger.info("[OK] 'Quantidade Vendida - PNEUS' sheet created")
            
            # 6. Parts Detail - Pneus
            if 'pneus_parts_detail' in analysis_results and analysis_results['pneus_parts_detail'] is not None:
                self.logger.info("Creating Parts Detail - Pneus sheet...")
                ws = wb.create_sheet("Parts Detail - Pneus")
                self._write_dataframe_to_sheet(ws, analysis_results['pneus_parts_detail'], "Pneus Parts Detail")
                self.logger.info(f"[OK] 'Parts Detail - Pneus' sheet created with {len(analysis_results['pneus_parts_detail'])} records")
            
            # Save workbook
            wb.save(output_file)
            self.logger.info(f"Excel report saved: {output_file}")
            
            return output_file
            
        except Exception as e:
            self.logger.error(f"Error generating Excel report: {str(e)}")
            raise
    
    def _write_dataframe_to_sheet(self, ws, df, title):
        """Write DataFrame to worksheet with basic formatting"""
        try:
            # Write title
            ws['A1'] = title
            ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
            ws['A1'].fill = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
            ws['A1'].alignment = Alignment(horizontal='center')
            
            # Merge title row
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
            
            # Write data
            for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 3):
                for c_idx, value in enumerate(row, 1):
                    cell = ws.cell(row=r_idx, column=c_idx, value=value)
                    
                    # Header formatting
                    if r_idx == 3:
                        cell.font = Font(bold=True, color="FFFFFF")
                        cell.fill = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
                        cell.alignment = Alignment(horizontal='center')
                    
                    # Add border
                    cell.border = Border(
                        left=Side(style='thin'),
                        right=Side(style='thin'),
                        top=Side(style='thin'),
                        bottom=Side(style='thin')
                    )
            
            # Auto-adjust column widths
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
                
        except Exception as e:
            self.logger.error(f"Error writing dataframe to sheet: {str(e)}")
    
    def _export_summary_charts_for_email(self, analysis_results):
        """Export summary charts as images for email inclusion"""
        try:
            import matplotlib.pyplot as plt
            import matplotlib
            matplotlib.use('Agg')  # Non-interactive backend
            
            sales_column = self.data_processor.get_sales_column()
            
            # Get data
            vendas_pv = analysis_results.get('vendas_pv')
            vendas_marca = analysis_results.get('vendas_marca')
            
            if vendas_pv is None or vendas_marca is None:
                self.logger.warning("No data available for chart export")
                return []
            
            chart_images = []
            temp_dir = FILE_PATHS['temp_image_directory']
            os.makedirs(temp_dir, exist_ok=True)
            
            # ============================================================
            # CHART 1: Sales and GP% by PV
            # ============================================================
            
            vendas_pv_sorted = vendas_pv.sort_values(sales_column, ascending=False).head(10).copy()
            
            # Calculate GP%
            vendas_pv_sorted['GP%'] = np.where(
                vendas_pv_sorted[sales_column] > 0,
                ((vendas_pv_sorted[sales_column] - vendas_pv_sorted['Custo Total']) / vendas_pv_sorted[sales_column] * 100),
                0
            )
            
            # Create figure with dual axis
            fig, ax1 = plt.subplots(figsize=(12, 6))
            
            # Bar chart for sales
            x_pos = np.arange(len(vendas_pv_sorted))
            bars = ax1.bar(x_pos, vendas_pv_sorted[sales_column] / 1000, 
                           color='#002060', alpha=0.8, label='Vendas (milhares Kz)')
            
            # Add value labels on bars
            for i, (idx, row) in enumerate(vendas_pv_sorted.iterrows()):
                ax1.text(i, row[sales_column] / 1000, f'{int(row[sales_column]/1000):,}', 
                        ha='center', va='bottom', fontsize=9, fontweight='bold')
            
            ax1.set_xlabel('Ponto de Venda', fontsize=11, fontweight='bold')
            ax1.set_ylabel('Vendas (milhares Kz)', fontsize=11, fontweight='bold', color='#002060')
            ax1.tick_params(axis='y', labelcolor='#002060')
            ax1.set_xticks(x_pos)
            ax1.set_xticklabels([f'PV {pv}' for pv in vendas_pv_sorted['PV']], rotation=0)
            ax1.grid(axis='y', alpha=0.3, linestyle='--')
            
            # Line chart for GP%
            ax2 = ax1.twinx()
            line = ax2.plot(x_pos, vendas_pv_sorted['GP%'], 
                           color='#FF6600', marker='o', linewidth=2.5, 
                           markersize=8, label='GP%')
            
            # Add value labels on line
            for i, (idx, row) in enumerate(vendas_pv_sorted.iterrows()):
                ax2.text(i, row['GP%'], f"{int(row['GP%'])}%", 
                        ha='center', va='bottom', fontsize=9, 
                        fontweight='bold', color='#FF6600')
            
            ax2.set_ylabel('Margem GP%', fontsize=11, fontweight='bold', color='#FF6600')
            ax2.tick_params(axis='y', labelcolor='#FF6600')
            ax2.set_ylim(0, max(vendas_pv_sorted['GP%']) * 1.2)
            
            # Title and legend
            plt.title('Vendas e Margem GP% por Ponto de Venda', 
                     fontsize=14, fontweight='bold', pad=20)
            
            # Combine legends
            lines1, labels1 = ax1.get_legend_handles_labels()
            lines2, labels2 = ax2.get_legend_handles_labels()
            ax1.legend(lines1 + lines2, labels1 + labels2, loc='upper right', framealpha=0.9)
            
            plt.tight_layout()
            
            # Save
            chart1_path = os.path.join(temp_dir, 'vendas_gp_pv.png')
            plt.savefig(chart1_path, dpi=150, bbox_inches='tight', facecolor='white')
            plt.close()
            chart_images.append(chart1_path)
            self.logger.info(f"Exported PV chart: {chart1_path}")
            
            # ============================================================
            # CHART 2: Sales and GP% by Marca
            # ============================================================
            
            vendas_marca_sorted = vendas_marca.sort_values(sales_column, ascending=False).copy()
            
            # Calculate GP%
            vendas_marca_sorted['GP%'] = np.where(
                vendas_marca_sorted[sales_column] > 0,
                ((vendas_marca_sorted[sales_column] - vendas_marca_sorted['Custo Total']) / vendas_marca_sorted[sales_column] * 100),
                0
            )
            
            # Create figure with dual axis
            fig, ax1 = plt.subplots(figsize=(10, 6))
            
            # Bar chart for sales
            x_pos = np.arange(len(vendas_marca_sorted))
            bars = ax1.bar(x_pos, vendas_marca_sorted[sales_column] / 1000000, 
                           color='#002060', alpha=0.8, label='Vendas (milhões Kz)')
            
            # Add value labels on bars
            for i, (idx, row) in enumerate(vendas_marca_sorted.iterrows()):
                ax1.text(i, row[sales_column] / 1000000, f'{row[sales_column]/1000000:.1f}M', 
                        ha='center', va='bottom', fontsize=10, fontweight='bold')
            
            ax1.set_xlabel('Marca', fontsize=11, fontweight='bold')
            ax1.set_ylabel('Vendas (milhões Kz)', fontsize=11, fontweight='bold', color='#002060')
            ax1.tick_params(axis='y', labelcolor='#002060')
            ax1.set_xticks(x_pos)
            ax1.set_xticklabels(vendas_marca_sorted['Marca'], rotation=0, fontsize=11)
            ax1.grid(axis='y', alpha=0.3, linestyle='--')
            
            # Line chart for GP%
            ax2 = ax1.twinx()
            line = ax2.plot(x_pos, vendas_marca_sorted['GP%'], 
                           color='#C00000', marker='o', linewidth=2.5, 
                           markersize=8, label='GP%')
            
            # Add value labels on line
            for i, (idx, row) in enumerate(vendas_marca_sorted.iterrows()):
                ax2.text(i, row['GP%'], f"{int(row['GP%'])}%", 
                        ha='center', va='bottom', fontsize=10, 
                        fontweight='bold', color='#C00000')
            
            ax2.set_ylabel('Margem GP%', fontsize=11, fontweight='bold', color='#C00000')
            ax2.tick_params(axis='y', labelcolor='#C00000')
            ax2.set_ylim(0, max(vendas_marca_sorted['GP%']) * 1.2)
            
            # Title and legend
            plt.title('Vendas e Margem GP% por Marca', 
                     fontsize=14, fontweight='bold', pad=20)
            
            # Combine legends
            lines1, labels1 = ax1.get_legend_handles_labels()
            lines2, labels2 = ax2.get_legend_handles_labels()
            ax1.legend(lines1 + lines2, labels1 + labels2, loc='upper right', framealpha=0.9)
            
            plt.tight_layout()
            
            # Save
            chart2_path = os.path.join(temp_dir, 'vendas_gp_marca.png')
            plt.savefig(chart2_path, dpi=150, bbox_inches='tight', facecolor='white')
            plt.close()
            chart_images.append(chart2_path)
            self.logger.info(f"Exported Marca chart: {chart2_path}")
            
            return chart_images
            
        except Exception as e:
            self.logger.error(f"Error exporting summary charts: {str(e)}")
            return []
    
    def _send_email_report(self, output_file, analysis_results):
        """Send email with report attachment and charts"""
        try:
            # Initialize email sender
            self.email_sender = EmailSender(FILE_PATHS['temp_image_directory'])
            
            # Get data for email
            resumo_executivo = analysis_results.get('resumo_executivo')
            vendas_pv_dt = analysis_results.get('vendas_pv_dt')
            chart_images = analysis_results.get('chart_images', [])
            top_clients = analysis_results.get('top_clients')
            top_products = analysis_results.get('top_products')
            
            # Send email
            success = self.email_sender.send_report(
                output_file=output_file,
                resumo_executivo=resumo_executivo,
                vendas_pv_dt=vendas_pv_dt,
                chart_images=chart_images,
                top_clients=top_clients,
                top_products=top_products
            )
            
            if success:
                self.logger.info("[OK] Email sent successfully")
            else:
                self.logger.warning("[WARNING] Email sending failed or disabled")
            
        except Exception as e:
            self.logger.error(f"Error sending email: {str(e)}")
            self.logger.info("Continuing despite email failure")


def main():
    """Main entry point"""
    try:
        generator = SalesReportGenerator()
        generator.run()
        return 0
    except Exception as e:
        logging.error(f"Application failed: {str(e)}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
