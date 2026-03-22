# -*- coding: utf-8 -*-
#!/usr/bin/env python3
"""
Chart generation module for Sales Report Generator
"""

import os
import logging
import numpy as np
import matplotlib.pyplot as plt
from openpyxl.chart import BarChart, Reference, LineChart, PieChart
from openpyxl.styles import Font
from config import *

class ChartGenerator:
    """Handle chart creation for Excel and email"""
    
    def __init__(self, sales_column, temp_image_dir):
        self.sales_column = sales_column
        self.temp_image_dir = temp_image_dir
        self.logger = logging.getLogger(__name__)

    def create_all_charts(self, wb, worksheets, data_dict):
        """Create all charts for worksheets and generate images for email"""
        chart_images = []
        
        try:
            os.makedirs(self.temp_image_dir, exist_ok=True)
            
            # Extract worksheets
            ws_resumo = worksheets.get('resumo')
            ws_vendedor = worksheets.get('vendedor')
            ws_marca = worksheets.get('marca')
            ws_pv = worksheets.get('pv')
            ws_marca_pv = worksheets.get('marca_pv')
            ws_pivot = worksheets.get('pivot')
            ws_pv_dt = worksheets.get('pv_dt')
            
            # Extract data
            resumo_executivo = data_dict.get('resumo_executivo')
            df_vendas_vendedor = data_dict.get('df_vendas_vendedor')
            vendas_marca = data_dict.get('vendas_marca')
            vendas_pv = data_dict.get('vendas_pv')
            vendas_marca_pv = data_dict.get('vendas_marca_pv')
            pivot_vendas = data_dict.get('pivot_vendas')
            vendas_pv_dt = data_dict.get('vendas_pv_dt')

            # Executive Summary Chart
            if REPORT_SETTINGS['include_summary'] and resumo_executivo is not None:
                chart_images.extend(self._create_summary_charts(ws_resumo, resumo_executivo))

            # Salesperson Charts
            if REPORT_SETTINGS['include_salesperson_analysis'] and df_vendas_vendedor is not None:
                chart_images.extend(self._create_salesperson_charts(ws_vendedor, df_vendas_vendedor))

            # Brand Charts
            if REPORT_SETTINGS['include_brand_analysis'] and vendas_marca is not None:
                chart_images.extend(self._create_brand_charts(ws_marca, vendas_marca))

            # PV Charts
            if REPORT_SETTINGS['include_pv_analysis'] and vendas_pv is not None:
                chart_images.extend(self._create_pv_charts(ws_pv, vendas_pv))

            # Brand x PV Charts
            if REPORT_SETTINGS['include_brand_pv_analysis'] and vendas_marca_pv is not None:
                chart_images.extend(self._create_brand_pv_charts(ws_marca_pv, vendas_marca_pv))

            # Pivot Charts
            if REPORT_SETTINGS['include_pivot_table'] and pivot_vendas is not None:
                chart_images.extend(self._create_pivot_charts(ws_pivot, pivot_vendas))

            # PV x Department Charts
            if REPORT_SETTINGS['include_pv_dt_analysis'] and vendas_pv_dt is not None:
                chart_images.extend(self._create_pv_department_charts(ws_pv_dt, vendas_pv_dt))

        except Exception as e:
            self.logger.error(f"Error creating charts: {str(e)}")
            raise
        
        return chart_images

    def _create_summary_charts(self, ws, resumo_executivo):
        """Create charts for executive summary"""
        chart_images = []
        
        try:
            # Use column name that exists in your data - check if it uses accents or not
            metric_col = 'Métrica' if 'Métrica' in resumo_executivo.columns else 'Metrica'
            metrics = resumo_executivo[resumo_executivo[metric_col].isin(['Vendas Totais', 'Custo Total'])]
            if len(metrics) > 0:
                x_data = metrics[metric_col].tolist()
                y_data = [float(val.replace(f" {CURRENCY_SETTINGS['symbol']}", "").replace(",", "")) 
                         for val in metrics['Valor']]
                
                # Excel data table (no chart)
                start_row = ws.max_row + 5
                self._create_excel_bar_chart(ws, "Resumo de Vendas", metric_col, "Valor", 
                                           x_data, y_data, start_row, "D" + str(start_row))
                
                # Matplotlib chart for email
                image_path = self._create_matplotlib_bar_chart(
                    "Resumo de Vendas", metric_col, "Valor", x_data, y_data, 
                    os.path.join(self.temp_image_dir, "resumo.png")
                )
                chart_images.append(image_path)
                
        except Exception as e:
            self.logger.error(f"Error creating summary charts: {str(e)}")
        
        return chart_images

    def _create_salesperson_charts(self, ws, df_vendas_vendedor):
        """Create charts for salesperson analysis - REMOVED from email"""
        chart_images = []
        
        try:
            if len(df_vendas_vendedor) > 0:
                start_row = ws.max_row + 5
                x_data = df_vendas_vendedor['Nome'].tolist()
                y_data = df_vendas_vendedor[self.sales_column].tolist()
                
                # Excel data table only (not for email)
                self._create_excel_bar_chart(ws, "Vendas por Vendedor", "Vendedor", "Vendas", 
                                           x_data, y_data, start_row, "D" + str(start_row))
                
                self.logger.info("Salesperson DATA TABLE created for Excel only (excluded from email)")
                
        except Exception as e:
            self.logger.error(f"Error creating salesperson charts: {str(e)}")
        
        return chart_images

    def _create_brand_charts(self, ws, vendas_marca):
        """Create charts for brand analysis"""
        chart_images = []
        
        try:
            if len(vendas_marca) > 0:
                start_row = ws.max_row + 5
                x_data = vendas_marca['Marca'].tolist()
                y_data = vendas_marca[self.sales_column].tolist()
                
                # Excel data table
                self._create_excel_bar_chart(ws, "Vendas por Marca", "Marca", "Vendas", 
                                           x_data, y_data, start_row, "D" + str(start_row))
                
                # Matplotlib chart for email
                image_path = self._create_matplotlib_bar_chart(
                    "Vendas por Marca", "Marca", "Vendas", x_data, y_data, 
                    os.path.join(self.temp_image_dir, "marca.png")
                )
                chart_images.append(image_path)
                
        except Exception as e:
            self.logger.error(f"Error creating brand charts: {str(e)}")
        
        return chart_images

    def _create_pv_charts(self, ws, vendas_pv):
        """Create charts for PV analysis"""
        chart_images = []
        
        try:
            if len(vendas_pv) > 0:
                start_row = ws.max_row + 5
                x_data = [f"PV {pv}" for pv in vendas_pv['PV'].tolist()]
                y_data = vendas_pv[self.sales_column].tolist()
                
                # Excel data table
                self._create_excel_bar_chart(ws, "Vendas por Ponto de Venda", "Ponto de Venda", "Vendas", 
                                           x_data, y_data, start_row, "D" + str(start_row))
                
                # Matplotlib chart for email
                image_path = self._create_matplotlib_bar_chart(
                    "Vendas por Ponto de Venda", "Ponto de Venda", "Vendas", x_data, y_data, 
                    os.path.join(self.temp_image_dir, "pv.png")
                )
                chart_images.append(image_path)
                
        except Exception as e:
            self.logger.error(f"Error creating PV charts: {str(e)}")
        
        return chart_images

    def _create_brand_pv_charts(self, ws, vendas_marca_pv):
        """Create charts for brand x PV analysis"""
        chart_images = []
        
        try:
            if len(vendas_marca_pv) > 0:
                start_row = ws.max_row + 5
                
                # Create pivot for stacked chart
                pivoted = vendas_marca_pv.pivot(index='PV', columns='Marca', values=self.sales_column).fillna(0)
                existing_brands = [b for b in BRAND_ORDER if b in pivoted.columns] + \
                                [b for b in pivoted.columns if b not in BRAND_ORDER]
                
                # Excel data table (no chart for this one due to complexity)
                ws.cell(row=start_row, column=1, value="Vendas por Marca e PV")
                ws.cell(row=start_row, column=1).font = Font(bold=True, size=14)
                
                ws.cell(row=start_row + 1, column=1, value="PV")
                for col_idx, marca in enumerate(existing_brands, start=2):
                    ws.cell(row=start_row + 1, column=col_idx, value=marca)
                
                for row_idx, pv in enumerate(pivoted.index, start=start_row + 2):
                    ws.cell(row=row_idx, column=1, value=f"PV {pv}")
                    for col_idx, marca in enumerate(existing_brands, start=2):
                        ws.cell(row=row_idx, column=col_idx, value=pivoted.loc[pv, marca])
                
                # Matplotlib stacked bar chart for email - REDUCED SIZE
                image_path = os.path.join(self.temp_image_dir, "marca_pv.png")
                plt.figure(figsize=(8, 4.5))  # Increased height slightly
                bottom = None
                for marca in existing_brands:
                    values = pivoted[marca].values
                    plt.bar(pivoted.index.map(lambda x: f"PV {x}"), values, bottom=bottom, label=marca)
                    bottom = values if bottom is None else bottom + values
                
                plt.title("Vendas por Marca e PV", fontsize=11, pad=20)  # Increased pad
                plt.xlabel("Ponto de Venda", fontsize=9)
                plt.ylabel(f"Vendas ({CURRENCY_SETTINGS['symbol']})", fontsize=9)
                plt.xticks(fontsize=8, rotation=45, ha='right')
                plt.yticks(fontsize=8)
                plt.legend(fontsize=8, loc='upper right')
                plt.tight_layout(pad=1.5)
                plt.savefig(image_path, bbox_inches='tight', dpi=80)
                plt.close()
                
                chart_images.append(image_path)
                
        except Exception as e:
            self.logger.error(f"Error creating brand x PV charts: {str(e)}")
        
        return chart_images

    def _create_pivot_charts(self, ws, pivot_vendas):
        """Create charts for pivot table"""
        chart_images = []
        
        try:
            if len(pivot_vendas) > 0:
                start_row = ws.max_row + 5
                x_data = pivot_vendas.index[:-1].map(lambda x: f"PV {x}").tolist()
                y_data = pivot_vendas['TOTAL'][:-1].tolist()
                
                # Excel data table
                self._create_excel_bar_chart(ws, "Vendas Totais por PV", "Ponto de Venda", "Vendas", 
                                           x_data, y_data, start_row, "D" + str(start_row))
                
                # Matplotlib chart for email
                image_path = self._create_matplotlib_bar_chart(
                    "Vendas Totais por PV", "Ponto de Venda", "Vendas", x_data, y_data, 
                    os.path.join(self.temp_image_dir, "pivot.png")
                )
                chart_images.append(image_path)
                
        except Exception as e:
            self.logger.error(f"Error creating pivot charts: {str(e)}")
        
        return chart_images

    def _create_pv_department_charts(self, ws, vendas_pv_dt):
        """Create charts for PV x Department analysis"""
        chart_images = []
        
        try:
            if len(vendas_pv_dt) > 0:
                start_row = ws.max_row + 5
                x_data = [str(x) for x in vendas_pv_dt['DT'].tolist()]
                y_data = vendas_pv_dt[self.sales_column].tolist()
                
                # Excel data table
                self._create_excel_bar_chart(ws, "Vendas por Departamento", "Departamento", "Vendas", 
                                           x_data, y_data, start_row, "D" + str(start_row))
                
                # Matplotlib chart for email
                image_path = self._create_matplotlib_bar_chart(
                    "Vendas por Departamento", "Departamento", "Vendas", x_data, y_data, 
                    os.path.join(self.temp_image_dir, "pv_dt.png")
                )
                chart_images.append(image_path)
                
        except Exception as e:
            self.logger.error(f"Error creating PV x Department charts: {str(e)}")
        
        return chart_images

    def _create_excel_bar_chart(self, ws, title, x_col, y_col, x_data, y_data, start_row, anchor):
        """Add formatted data table to worksheet (Excel charts disabled to avoid openpyxl bugs)"""
        
        # DEBUG OUTPUT
        print("\n" + "="*80)
        print(">>> USING NEW CODE VERSION 2025-09-30 <<<")
        print(">>> DATA TABLES ONLY - NO EXCEL CHARTS <<<")
        print("="*80 + "\n")
        
        try:
            # Add title as merged cell
            ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=2)
            title_cell = ws.cell(row=start_row, column=1, value=title)
            title_cell.font = Font(bold=True, size=14)
            
            # Add headers
            header_row = start_row + 2
            ws.cell(row=header_row, column=2, value=x_col)
            ws.cell(row=header_row, column=3, value=y_col)
            ws.cell(row=header_row, column=2).font = Font(bold=True)
            ws.cell(row=header_row, column=3).font = Font(bold=True)
            
            # Add data
            for idx, (x_val, y_val) in enumerate(zip(x_data, y_data), start=header_row + 2):
                ws.cell(row=idx, column=1, value=x_val)
                ws.cell(row=idx, column=2, value=y_val)
            
            return start_row + len(x_data) + 4
            
        except Exception as e:
            self.logger.error(f"Error adding DATA TABLE (NEW CODE): {str(e)}")
            return start_row

    def _create_matplotlib_bar_chart(self, title, x_col, y_col, x_data, y_data, filename):
        """Create a professional bar chart using matplotlib with data labels - REDUCED SIZE"""
        try:
            # Ensure x_data is string for proper display
            x_data = [str(x) for x in x_data]
            
            # Professional styling
            plt.style.use('default')
            fig, ax = plt.subplots(figsize=(8, 4.5))  # Increased height slightly to prevent overlap
            
            # Create bars with professional color
            bars = ax.bar(x_data, y_data, color='#4472C4', alpha=0.8, edgecolor='white', linewidth=0.5)
            
            # Add data labels on top of bars with smaller font
            for bar in bars:
                height = bar.get_height()
                if height > 0:
                    label = f'{height:,.0f}' if height >= 1000 else f'{height:.1f}'
                    ax.text(bar.get_x() + bar.get_width()/2., height,
                           label, ha='center', va='bottom', fontsize=7)  # Reduced fontsize and removed bold
            
            # Professional styling with reduced font sizes and more padding
            ax.set_title(title, fontsize=11, fontweight='bold', pad=20)  # Increased pad to prevent overlap
            ax.set_xlabel(x_col, fontsize=9)
            ax.set_ylabel(f"Vendas ({CURRENCY_SETTINGS['symbol']})", fontsize=9)
            
            # Format y-axis with thousands separator and add margin at top
            ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x:,.0f}'))
            ax.set_ylim(0, max(y_data) * 1.15)  # Add 15% margin at top for data labels
            
            # Rotate x-axis labels for better readability
            plt.xticks(rotation=45, ha='right', fontsize=8)
            plt.yticks(fontsize=8)
            
            # Add grid for better readability
            ax.grid(axis='y', alpha=0.3, linestyle='-', linewidth=0.5)
            ax.set_axisbelow(True)
            
            # Professional layout with padding
            plt.tight_layout(pad=1.5)
            plt.savefig(filename, bbox_inches='tight', dpi=80, facecolor='white')
            plt.close()
            
            return filename
            
        except Exception as e:
            self.logger.error(f"Error creating matplotlib chart: {str(e)}")
            return None

    def create_target_comparison_charts(self, ws, target_data):
        """Create charts for target comparison analysis"""
        chart_images = []
        
        try:
            if target_data and 'comparison_data' in target_data:
                comparison_df = target_data['comparison_data']
                
                if len(comparison_df) > 0:
                    start_row = ws.max_row + 5
                    
                    # Prepare data for charting
                    chart_data = comparison_df.copy()
                    chart_data = chart_data.sort_values('Performance_%', ascending=False)
                    
                    # Limit to top 10 PVs for readability
                    top_pvs = chart_data.head(10)
                    
                    x_data = [f"PV{pv}" for pv in top_pvs['PV'].tolist()]
                    target_data_values = top_pvs['Target_Sales'].tolist()
                    actual_data_values = top_pvs['Actual_Sales'].tolist()
                    
                    # Excel data table - Target vs Actual comparison
                    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=3)
                    title_cell = ws.cell(row=start_row, column=1, value="Target vs Actual Sales (Top 10 PVs)")
                    title_cell.font = Font(bold=True, size=14)
                    
                    ws.cell(row=start_row + 1, column=1, value="PV")
                    ws.cell(row=start_row + 1, column=2, value="Target")
                    ws.cell(row=start_row + 1, column=3, value="Actual")
                    
                    for idx, (pv, target, actual) in enumerate(zip(x_data, target_data_values, actual_data_values), start=start_row + 2):
                        ws.cell(row=idx, column=1, value=pv)
                        ws.cell(row=idx, column=2, value=target)
                        ws.cell(row=idx, column=3, value=actual)
                    
                    # Matplotlib chart for email - REDUCED SIZE
                    image_path = os.path.join(self.temp_image_dir, "target_comparison.png")
                    plt.figure(figsize=(8, 4.5))  # Increased height slightly
                    
                    x_pos = np.arange(len(x_data))
                    width = 0.35
                    
                    plt.bar(x_pos - width/2, target_data_values, width, label='Target', color='#FF6B6B', alpha=0.8)
                    plt.bar(x_pos + width/2, actual_data_values, width, label='Actual', color='#4ECDC4', alpha=0.8)
                    
                    plt.xlabel('Point of Sale', fontsize=9)
                    plt.ylabel(f'Vendas ({CURRENCY_SETTINGS["symbol"]})', fontsize=9)
                    plt.title('Target vs Actual Sales Comparison (Top 10 PVs)', fontsize=11, pad=20)
                    plt.xticks(x_pos, x_data, rotation=45, ha='right', fontsize=8)
                    plt.yticks(fontsize=8)
                    plt.legend(fontsize=8)
                    plt.tight_layout(pad=1.5)
                    plt.savefig(image_path, bbox_inches='tight', dpi=80)
                    plt.close()
                    
                    chart_images.append(image_path)
                    
                    # Performance percentage data table
                    start_row += len(top_pvs) + 5
                    performance_data = top_pvs['Performance_%'].tolist()
                    
                    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=2)
                    perf_title_cell = ws.cell(row=start_row, column=1, value="Performance Percentage by PV")
                    perf_title_cell.font = Font(bold=True, size=14)
                    
                    ws.cell(row=start_row + 1, column=1, value="PV")
                    ws.cell(row=start_row + 1, column=2, value="Performance_%")
                    
                    for idx, (pv, perf) in enumerate(zip(x_data, performance_data), start=start_row + 2):
                        ws.cell(row=idx, column=1, value=pv)
                        ws.cell(row=idx, column=2, value=perf)
                    
                    # Matplotlib performance chart - REDUCED SIZE
                    perf_image_path = os.path.join(self.temp_image_dir, "performance_chart.png")
                    plt.figure(figsize=(8, 4.5))  # Increased height slightly
                    
                    # Color bars based on performance thresholds
                    colors = []
                    for perf in performance_data:
                        if perf >= 110:
                            colors.append('#2ECC71')
                        elif perf >= 100:
                            colors.append('#F1C40F')
                        elif perf >= 80:
                            colors.append('#E67E22')
                        else:
                            colors.append('#E74C3C')
                    
                    bars = plt.bar(x_data, performance_data, color=colors, alpha=0.8)
                    
                    # Add percentage labels on bars
                    for bar, perf in zip(bars, performance_data):
                        height = bar.get_height()
                        plt.text(bar.get_x() + bar.get_width()/2., height + 1,
                                f'{perf:.1f}%', ha='center', va='bottom', fontsize=7)
                    
                    # Add reference lines
                    plt.axhline(y=100, color='black', linestyle='--', alpha=0.7, label='Target (100%)')
                    plt.axhline(y=110, color='green', linestyle='--', alpha=0.5, label='Excellent (110%)')
                    plt.axhline(y=80, color='orange', linestyle='--', alpha=0.5, label='Warning (80%)')
                    
                    plt.xlabel('Point of Sale', fontsize=9)
                    plt.ylabel('Performance (%)', fontsize=9)
                    plt.title('Sales Performance vs Target by PV', fontsize=11, pad=20)
                    plt.xticks(rotation=45, ha='right', fontsize=8)
                    plt.yticks(fontsize=8)
                    plt.legend(fontsize=8)
                    plt.grid(axis='y', alpha=0.3)
                    plt.ylim(0, max(performance_data) * 1.15)  # Add margin at top
                    plt.tight_layout(pad=1.5)
                    plt.savefig(perf_image_path, bbox_inches='tight', dpi=80)
                    plt.close()
                    
                    chart_images.append(perf_image_path)
                    
        except Exception as e:
            self.logger.error(f"Error creating target comparison charts: {str(e)}")
        
        return chart_images

    def create_trend_analysis_chart(self, ws, data, title, x_column, y_column, chart_type='line'):
        """Create trend analysis data table (charts disabled)"""
        try:
            if len(data) == 0:
                return None
                
            start_row = ws.max_row + 5
            
            # Add title
            ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=2)
            title_cell = ws.cell(row=start_row, column=1, value=title)
            title_cell.font = Font(bold=True, size=14)
            
            # Add data
            ws.cell(row=start_row + 1, column=1, value=x_column)
            ws.cell(row=start_row + 1, column=2, value=y_column)
            
            for idx, (x_val, y_val) in enumerate(data, start=start_row + 2):
                ws.cell(row=idx, column=1, value=x_val)
                ws.cell(row=idx, column=2, value=y_val)
            
            return start_row + len(data) + 4
            
        except Exception as e:
            self.logger.error(f"Error creating trend data table: {str(e)}")
            return start_row

    def create_pie_chart(self, ws, data, title, start_row=None):
        """Create pie chart data table (charts disabled)"""
        try:
            if start_row is None:
                start_row = ws.max_row + 5
            
            # Add title
            ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=2)
            title_cell = ws.cell(row=start_row, column=1, value=title)
            title_cell.font = Font(bold=True, size=14)
            
            # Add data
            ws.cell(row=start_row + 1, column=1, value="Category")
            ws.cell(row=start_row + 1, column=2, value="Value")
            
            for idx, (category, value) in enumerate(data, start=start_row + 2):
                ws.cell(row=idx, column=1, value=category)
                ws.cell(row=idx, column=2, value=value)
            
            return start_row + len(data) + 4
            
        except Exception as e:
            self.logger.error(f"Error creating pie chart data table: {str(e)}")
            return start_row

    def create_performance_dashboard_chart(self, ws, comparison_data, start_row=None):
        """Create a comprehensive performance dashboard chart - REDUCED SIZE"""
        try:
            if start_row is None:
                start_row = ws.max_row + 5
            
            # Performance category counts
            category_counts = comparison_data['Performance_Category'].value_counts()
            categories = ['Excellent', 'Good', 'Warning', 'Poor']
            counts = [category_counts.get(cat, 0) for cat in categories]
            
            # Create data table for performance distribution
            pie_data = list(zip(categories, counts))
            self.create_pie_chart(ws, pie_data, "Performance Distribution", start_row)
            
            # Create matplotlib dashboard for email - REDUCED SIZE
            dashboard_path = os.path.join(self.temp_image_dir, "performance_dashboard.png")
            
            fig, ((ax1, ax2), (ax3, ax4)) = plt.subplots(2, 2, figsize=(12, 9))  # REDUCED from (15, 12)
            fig.suptitle('Sales Performance Dashboard', fontsize=14, fontweight='bold')  # Reduced fontsize
            
            # 1. Performance Category Distribution (Pie Chart)
            colors = ['#2ECC71', '#F1C40F', '#E67E22', '#E74C3C']
            wedges, texts, autotexts = ax1.pie(counts, labels=categories, colors=colors, autopct='%1.1f%%', 
                                                startangle=90, textprops={'fontsize': 8})
            ax1.set_title('Performance Category Distribution', fontsize=10)
            
            # 2. Top 10 PV Performance (Bar Chart)
            top_10 = comparison_data.nlargest(10, 'Performance_%')
            bars = ax2.bar(range(len(top_10)), top_10['Performance_%'], 
                          color=[colors[0] if x >= 110 else colors[1] if x >= 100 else colors[2] if x >= 80 else colors[3] 
                                for x in top_10['Performance_%']])
            ax2.set_title('Top 10 PV Performance', fontsize=10)
            ax2.set_ylabel('Performance (%)', fontsize=9)
            ax2.set_xlabel('PV Rank', fontsize=9)
            ax2.tick_params(labelsize=8)
            ax2.axhline(y=100, color='black', linestyle='--', alpha=0.7)
            
            # Add value labels on bars
            for i, bar in enumerate(bars):
                height = bar.get_height()
                ax2.text(bar.get_x() + bar.get_width()/2., height + 1,
                        f'{height:.1f}%', ha='center', va='bottom', fontsize=7)
            
            # 3. Target vs Actual Scatter Plot
            ax3.scatter(comparison_data['Target_Sales'], comparison_data['Actual_Sales'], 
                       c=[colors[0] if x >= 110 else colors[1] if x >= 100 else colors[2] if x >= 80 else colors[3] 
                          for x in comparison_data['Performance_%']], alpha=0.7)
            
            # Add diagonal line (perfect performance)
            max_val = max(comparison_data['Target_Sales'].max(), comparison_data['Actual_Sales'].max())
            ax3.plot([0, max_val], [0, max_val], 'k--', alpha=0.5, label='Perfect Performance')
            ax3.set_xlabel(f'Target Sales ({CURRENCY_SETTINGS["symbol"]})', fontsize=9)
            ax3.set_ylabel(f'Actual Sales ({CURRENCY_SETTINGS["symbol"]})', fontsize=9)
            ax3.set_title('Target vs Actual Sales', fontsize=10)
            ax3.tick_params(labelsize=8)
            ax3.legend(fontsize=8)
            
            # 4. Performance Distribution Histogram
            ax4.hist(comparison_data['Performance_%'], bins=20, color=colors[1], alpha=0.7, edgecolor='black')
            ax4.axvline(x=100, color='red', linestyle='--', linewidth=2, label='Target (100%)')
            ax4.axvline(x=comparison_data['Performance_%'].mean(), color='blue', linestyle='-', linewidth=2, label='Average')
            ax4.set_xlabel('Performance (%)', fontsize=9)
            ax4.set_ylabel('Number of PVs', fontsize=9)
            ax4.set_title('Performance Distribution', fontsize=10)
            ax4.tick_params(labelsize=8)
            ax4.legend(fontsize=8)
            
            plt.tight_layout()
            plt.savefig(dashboard_path, bbox_inches='tight', dpi=80)  # REDUCED from 100
            plt.close()
            
            return dashboard_path
            
        except Exception as e:
            self.logger.error(f"Error creating performance dashboard: {str(e)}")
            return None

    def cleanup_temp_images(self):
        """Clean up temporary image files"""
        try:
            import shutil
            if os.path.exists(self.temp_image_dir):
                shutil.rmtree(self.temp_image_dir)
                self.logger.info("Temporary image files cleaned up")
        except Exception as e:
            self.logger.warning(f"Could not clean up temp images: {str(e)}")

    def __del__(self):
        """Cleanup when object is destroyed"""
        self.cleanup_temp_images()