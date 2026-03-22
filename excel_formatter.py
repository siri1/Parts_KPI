#!/usr/bin/env python3
"""
Excel formatting module for Sales Report Generator - PROFESSIONAL VERSION
Refactored for better spacing, consistent color theme, and cleaner code
UPDATED: Added department name mapping (DT → Department names)
"""

import logging
import pandas as pd
import os
from datetime import datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from config import *

# Import mapping functions for PV→Branch and DT→Department
try:
    from config import map_pv_to_branch, map_department_type, REPORT_SETTINGS
    MAPPINGS_AVAILABLE = True
except ImportError:
    MAPPINGS_AVAILABLE = False
    print("⚠️ Warning: Mapping functions not available. Will use original column names.")

class ExcelFormatter:
    """Handle Excel formatting and styling with professional corporate appearance"""
    
    # Professional color palette
    COLORS = {
        'primary': '1F4E78',
        'header_bg': '1F4E78',
        'header_text': 'FFFFFF',
        'title': '1F4E78',
        'border': 'D0D0D0',
        'good': 'C6EFCE',
        'bad': 'FFC7CE',
        'warning': 'FFEB9C',
        'total_bg': 'E7E6E6',
        'section_bg': 'F2F2F2',
        'excellent': 'C6EFCE',
        'poor': 'FFC7CE',
        'good_margin': 'C6EFCE',
        'bad_margin': 'FFC7CE'
    }
    
    def __init__(self, sales_column):
        self.sales_column = sales_column
        self.logger = logging.getLogger(__name__)
        
        # Check if we should use mapped names
        self.use_department_names = REPORT_SETTINGS.get('use_department_names', True) if MAPPINGS_AVAILABLE else False
        self.use_branch_names = REPORT_SETTINGS.get('use_branch_names', True) if MAPPINGS_AVAILABLE else False
        
        if self.use_department_names:
            self.logger.info("✓ Department name mapping enabled")
        if self.use_branch_names:
            self.logger.info("✓ Branch name mapping enabled")

    def _apply_mappings(self, df):
        """Apply PV→Branch and DT→Department mappings to DataFrame"""
        if not MAPPINGS_AVAILABLE or df is None:
            return df
        
        df_mapped = df.copy()
        
        if self.use_branch_names and 'PV' in df_mapped.columns and 'Branch' not in df_mapped.columns:
            try:
                df_mapped = map_pv_to_branch(df_mapped)
                self.logger.info("✓ Applied PV → Branch mapping")
            except Exception as e:
                self.logger.warning(f"Could not apply PV mapping: {e}")
        
        if self.use_department_names and 'DT' in df_mapped.columns and 'Department' not in df_mapped.columns:
            try:
                df_mapped = map_department_type(df_mapped)
                self.logger.info("✓ Applied DT → Department mapping")
            except Exception as e:
                self.logger.warning(f"Could not apply department mapping: {e}")
        
        return df_mapped

    def _get_border(self):
        """Return standard border style"""
        return Border(
            left=Side(style='thin', color=self.COLORS['border']),
            right=Side(style='thin', color=self.COLORS['border']),
            top=Side(style='thin', color=self.COLORS['border']),
            bottom=Side(style='thin', color=self.COLORS['border'])
        )

    def _format_title(self, ws, titulo, max_column):
        """Format worksheet title with consistent styling"""
        ws['A1'] = titulo
        ws['A1'].font = Font(size=16, bold=True, color=self.COLORS['title'], name='Calibri')
        ws.merge_cells(f'A1:{chr(64 + max_column)}1')
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws['A1'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        ws.row_dimensions[1].height = 40
        ws.row_dimensions[2].height = 5

    def _format_section_title(self, ws, row, title):
        """Format section title"""
        cell = ws[f'A{row}']
        cell.value = title
        cell.font = Font(size=12, bold=True, color=self.COLORS['primary'], name='Calibri')
        cell.alignment = Alignment(horizontal='left', vertical='center')
        cell.fill = PatternFill(start_color=self.COLORS['section_bg'], end_color=self.COLORS['section_bg'], fill_type="solid")
        ws.row_dimensions[row].height = 25

    def _add_footer(self, ws):
        """Add consistent footer to worksheet"""
        footer_row = ws.max_row + 3
        ws.row_dimensions[footer_row].height = 20
        footer_cell = ws[f'A{footer_row}']
        footer_cell.value = f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
        footer_cell.font = Font(size=9, italic=True, color='808080', name='Calibri')
        footer_cell.alignment = Alignment(horizontal='right')

    def format_worksheet(self, ws, titulo):
        """Professional worksheet formatting - NO DECIMALS"""
        try:
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Calibri')
            border = self._get_border()

            ws['A1'] = titulo
            ws['A1'].font = Font(size=16, bold=True, color=self.COLORS['title'], name='Calibri')
            ws.merge_cells(f'A1:{chr(64 + ws.max_column)}1')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws.row_dimensions[1].height = 40
            ws.row_dimensions[2].height = 5

            header_row = 3
            
            for cell in ws[header_row]:
                if cell.value:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = border
            ws.row_dimensions[header_row].height = 30

            for col in ws.columns:
                first_cell = col[0]
                if hasattr(first_cell, 'column_letter'):
                    col_letter = first_cell.column_letter
                    max_len = 0
                    
                    header = None
                    if len(col) >= 3 and col[2].value:
                        header = col[2].value
                        max_len = len(str(header))
                    
                    for cell in col[3:]:
                        if cell.value and not isinstance(cell, MergedCell):
                            if isinstance(cell.value, (int, float)):
                                formatted_len = len(f"{int(cell.value):,}") + 5
                                max_len = max(max_len, formatted_len)
                            else:
                                max_len = max(max_len, len(str(cell.value)))
                            
                            cell.border = border
                            cell.alignment = Alignment(horizontal='center', vertical='center')
                            cell.font = Font(name='Calibri', size=10)
                            
                            if header and header in [self.sales_column, 'Custo Total', 'Margem Valor', 'Custo', 'Vendas', 'P.Liq Total']:
                                if isinstance(cell.value, (int, float)):
                                    cell.value = int(round(cell.value))
                                cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                            elif header and 'Margem' in str(header) and '%' in str(header):
                                if isinstance(cell.value, (int, float)):
                                    if cell.value > 1:
                                        cell.value = cell.value / 100
                                    cell.number_format = '0%'
                                    if cell.value > BUSINESS_RULES['max_margin_threshold']:
                                        cell.fill = PatternFill(start_color=self.COLORS['warning'], end_color=self.COLORS['warning'], fill_type="solid")
                                    elif cell.value > BUSINESS_RULES['good_margin_threshold']:
                                        cell.fill = PatternFill(start_color=self.COLORS['good'], end_color=self.COLORS['good'], fill_type="solid")
                                    elif cell.value < BUSINESS_RULES['bad_margin_threshold']:
                                        cell.fill = PatternFill(start_color=self.COLORS['bad'], end_color=self.COLORS['bad'], fill_type="solid")
                            elif header and 'Quantidad' in str(header):
                                if isinstance(cell.value, (int, float)):
                                    cell.value = int(round(cell.value))
                                cell.number_format = '#,##0'
                    
                    ws.column_dimensions[col_letter].width = min(max(max_len + 2, 16), 55)

            self._add_footer(ws)

        except Exception as e:
            self.logger.error(f"Error formatting worksheet: {str(e)}")
            raise

    def format_summary_worksheet(self, ws, titulo, resumo_executivo):
        """Format executive summary worksheet with brand metrics"""
        try:
            title_font = Font(size=16, bold=True, color=self.COLORS['title'], name='Aptos Narrow')
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Aptos Narrow')
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            data_font = Font(size=10, name='Aptos Narrow')
            bold_data_font = Font(size=10, name='Aptos Narrow', bold=True)
            section_header_font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            section_header_fill = PatternFill(start_color='002060', end_color='002060', fill_type="solid")
            border = self._get_border()

            ws['A1'] = titulo
            ws['A1'].font = title_font
            ws.merge_cells('A1:D1')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws.row_dimensions[1].height = 40
            ws.row_dimensions[2].height = 5

            current_row = 3
            
            if resumo_executivo is not None:
                metric_header = ws.cell(row=current_row, column=1, value='Métrica')
                metric_header.font = header_font
                metric_header.alignment = Alignment(horizontal='center', vertical='center')
                metric_header.border = border
                metric_header.fill = header_fill
                
                value_header = ws.cell(row=current_row, column=2, value='Valor')
                value_header.font = header_font
                value_header.alignment = Alignment(horizontal='center', vertical='center')
                value_header.border = border
                value_header.fill = header_fill
                
                ws.row_dimensions[current_row].height = 30
                current_row += 1
                
                for _, row_data in resumo_executivo.iterrows():
                    metric_text = str(row_data['Métrica']).strip()
                    value_text = row_data['Valor']
                    
                    if metric_text == '' and (value_text == '' or pd.isna(value_text)):
                        current_row += 1
                        continue
                    
                    if metric_text in ['VENDAS POR MARCA', 'TOP PERFORMERS']:
                        ws.merge_cells(f'A{current_row}:B{current_row}')
                        section_cell = ws.cell(row=current_row, column=1, value=metric_text)
                        section_cell.font = section_header_font
                        section_cell.alignment = Alignment(horizontal='center', vertical='center')
                        section_cell.fill = section_header_fill
                        section_cell.border = border
                        ws.row_dimensions[current_row].height = 25
                        current_row += 1
                        continue
                    
                    metric_cell = ws.cell(row=current_row, column=1, value=metric_text)
                    metric_cell.border = border
                    metric_cell.font = data_font
                    metric_cell.alignment = Alignment(horizontal='left', vertical='center')
                    
                    value_cell = ws.cell(row=current_row, column=2, value=value_text)
                    value_cell.border = border
                    value_cell.alignment = Alignment(horizontal='right', vertical='center')
                    
                    if 'KPI' in metric_text:
                        value_cell.font = Font(size=12, name='Aptos Narrow', bold=True)
                        value_cell.alignment = Alignment(horizontal='center', vertical='center')
                        
                        if isinstance(value_text, str):
                            if '🟢' in value_text or 'EXCELENTE' in value_text:
                                value_cell.fill = PatternFill(start_color='D4EDDA', end_color='D4EDDA', fill_type='solid')
                            elif '🔵' in value_text or 'BOM' in value_text:
                                value_cell.fill = PatternFill(start_color='D1ECF1', end_color='D1ECF1', fill_type='solid')
                            elif '🟡' in value_text or 'ATENÇÃO' in value_text:
                                value_cell.fill = PatternFill(start_color='FFF3CD', end_color='FFF3CD', fill_type='solid')
                            elif '🔴' in value_text or 'CRÍTICO' in value_text:
                                value_cell.fill = PatternFill(start_color='F8D7DA', end_color='F8D7DA', fill_type='solid')
                        
                        ws.row_dimensions[current_row].height = 25
                    
                    elif 'GP%' in metric_text or 'Margem' in metric_text:
                        value_cell.font = bold_data_font
                        if isinstance(value_text, (int, float)):
                            value_cell.value = value_text
                            value_cell.number_format = '0"%"'
                        ws.row_dimensions[current_row].height = 22
                    
                    elif 'Vendas' in metric_text or metric_text in ['Vendas Totais', 'Custo Total']:
                        value_cell.font = bold_data_font
                        if isinstance(value_text, (int, float)):
                            value_cell.value = int(round(value_text))
                            value_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                        ws.row_dimensions[current_row].height = 22
                    
                    elif 'Quantidade' in metric_text:
                        value_cell.font = bold_data_font
                        if isinstance(value_text, (int, float)):
                            value_cell.value = int(round(value_text))
                            value_cell.number_format = '#,##0'
                        ws.row_dimensions[current_row].height = 22
                    
                    elif 'Número' in metric_text:
                        value_cell.font = bold_data_font
                        if isinstance(value_text, (int, float)):
                            value_cell.value = int(value_text)
                            value_cell.number_format = '0'
                        ws.row_dimensions[current_row].height = 22
                    
                    else:
                        value_cell.font = bold_data_font
                        ws.row_dimensions[current_row].height = 22
                    
                    current_row += 1
            
            ws.column_dimensions['A'].width = 35
            ws.column_dimensions['B'].width = 30

            self._add_footer(ws)

        except Exception as e:
            self.logger.error(f"Error formatting summary worksheet: {str(e)}")
            raise

    def format_salesperson_worksheet(self, ws, titulo, df_vendas_vendedor):
        """Format salesperson worksheet"""
        try:
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Calibri')
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            data_font = Font(size=10, name='Calibri')
            border = self._get_border()

            ws['A1'] = titulo
            ws['A1'].font = Font(size=16, bold=True, color=self.COLORS['title'], name='Calibri')
            ws.merge_cells(f'A1:{chr(64 + len(df_vendas_vendedor.columns))}1')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws.row_dimensions[1].height = 40
            ws.row_dimensions[2].height = 5
            
            headers_row = 3
            for col_idx, column_name in enumerate(df_vendas_vendedor.columns, start=1):
                header_cell = ws.cell(row=headers_row, column=col_idx, value=column_name)
                header_cell.font = header_font
                header_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                header_cell.border = border
                header_cell.fill = header_fill
            ws.row_dimensions[headers_row].height = 30
            
            for row_idx, (_, row_data) in enumerate(df_vendas_vendedor.iterrows(), start=4):
                for col_idx, (column_name, value) in enumerate(row_data.items(), start=1):
                    cell = ws.cell(row=row_idx, column=col_idx, value=value)
                    cell.font = data_font
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = border
                    
                    if column_name in [self.sales_column, 'Custo Total', 'Margem Valor', 'P.Liq Total']:
                        if isinstance(value, (int, float)):
                            cell.value = int(round(value))
                        cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                    elif column_name == 'Margem GP%':
                        if isinstance(value, (int, float)):
                            if value > 1:
                                cell.value = value / 100
                            else:
                                cell.value = value
                        cell.number_format = '0%'
                    elif isinstance(value, (int, float)) and column_name != 'Nome':
                        cell.value = int(round(value))
                        cell.number_format = '#,##0'
            
            for col_idx, column_name in enumerate(df_vendas_vendedor.columns, start=1):
                max_len = len(str(column_name))
                for value in df_vendas_vendedor[column_name]:
                    if value is not None:
                        if isinstance(value, (int, float)):
                            formatted_len = len(f"{int(value):,}") + 5
                            max_len = max(max_len, formatted_len)
                        else:
                            max_len = max(max_len, len(str(value)))
                optimal_width = min(max(max_len + 3, 16), 55)
                ws.column_dimensions[get_column_letter(col_idx)].width = optimal_width
            
            self._add_footer(ws)

        except Exception as e:
            self.logger.error(f"Error formatting salesperson worksheet: {str(e)}")
            raise

    def _load_brand_targets(self):
        """Load brand targets from CSV file"""
        try:
            script_dir = os.path.dirname(os.path.abspath(__file__))
            brand_targets_file = os.path.join(script_dir, 'brand_targets.csv')
            
            if not os.path.exists(brand_targets_file):
                return None
            
            df_temp = pd.read_csv(brand_targets_file)
            
            first_col = df_temp.columns[0]
            if first_col.upper() == 'PV' or 'pv' in first_col.lower():
                df_targets = df_temp.set_index('PV')
            else:
                df_targets = df_temp.set_index(df_temp.columns[0])
            
            df_targets.index = df_targets.index.astype(str).str.strip()
            df_targets.columns = df_targets.columns.str.strip()
            
            for col in df_targets.columns:
                df_targets[col] = df_targets[col].astype(str).str.replace(',', '').str.replace(' ', '')
                df_targets[col] = pd.to_numeric(df_targets[col], errors='coerce').fillna(0)
            
            return df_targets
            
        except Exception as e:
            self.logger.error(f"Error loading brand targets: {str(e)}")
            return None

    def format_pivot_worksheet(self, ws, titulo, pivot_vendas, pivot_margem, target_comparison=None):
        """Enhanced pivot table formatting"""
        try:
            brand_targets = self._load_brand_targets()
            
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Calibri')
            total_fill = PatternFill(start_color=self.COLORS['total_bg'], end_color=self.COLORS['total_bg'], fill_type="solid")
            total_font = Font(bold=True, size=11, name='Calibri')
            border = self._get_border()

            self._format_title(ws, titulo, max(len(pivot_vendas.columns) + 1, 10))

            row_start = 3
            section_cell = ws[f'A{row_start}']
            section_cell.value = f"VENDAS POR PV E MARCA ({CURRENCY_SETTINGS['symbol']})"
            section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Calibri')
            section_cell.alignment = Alignment(horizontal='left', vertical='center')
            ws.row_dimensions[row_start].height = 30

            pv_header = ws.cell(row=row_start + 2, column=1, value="PV")
            pv_header.font = header_font
            pv_header.fill = header_fill
            pv_header.border = border
            pv_header.alignment = Alignment(horizontal='center', vertical='center')
            ws.row_dimensions[row_start + 2].height = 30
            
            for col_idx, marca in enumerate(pivot_vendas.columns, start=2):
                cell = ws.cell(row=row_start + 2, column=col_idx, value=marca)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border

            for row_idx, pv in enumerate(pivot_vendas.index, start=row_start + 3):
                pv_cell = ws.cell(row=row_idx, column=1, value=pv)
                pv_cell.border = border
                pv_cell.font = Font(name='Calibri', size=10, bold=(pv=='TOTAL'))
                pv_cell.alignment = Alignment(horizontal='center', vertical='center')
                
                for col_idx, marca in enumerate(pivot_vendas.columns, start=2):
                    value = pivot_vendas.loc[pv, marca]
                    cell = ws.cell(row=row_idx, column=col_idx, value=int(round(value)))
                    cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                    cell.border = border
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.font = Font(name='Calibri', size=10)
                    
                    if pv == 'TOTAL' or marca == 'TOTAL':
                        cell.fill = total_fill
                        cell.font = total_font

            if brand_targets is not None:
                comparison_start = row_start + len(pivot_vendas) + 6
                self._add_brand_targets_comparison(ws, comparison_start, pivot_vendas, brand_targets, 
                                                 header_font, header_fill, border)

            margin_start = row_start + len(pivot_vendas) + (30 if brand_targets is not None else 15)
            section_cell = ws[f'A{margin_start}']
            section_cell.value = "MARGEM GP% POR PV E MARCA"
            section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Calibri')
            section_cell.alignment = Alignment(horizontal='left', vertical='center')
            ws.row_dimensions[margin_start].height = 30

            margin_pv_header = ws.cell(row=margin_start + 2, column=1, value="PV")
            margin_pv_header.font = header_font
            margin_pv_header.fill = header_fill
            margin_pv_header.border = border
            margin_pv_header.alignment = Alignment(horizontal='center', vertical='center')
            ws.row_dimensions[margin_start + 2].height = 30
            
            for col_idx, marca in enumerate(pivot_margem.columns, start=2):
                cell = ws.cell(row=margin_start + 2, column=col_idx, value=marca)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border

            for row_idx, pv in enumerate(pivot_margem.index, start=margin_start + 3):
                pv_cell = ws.cell(row=row_idx, column=1, value=pv)
                pv_cell.border = border
                pv_cell.font = Font(name='Calibri', size=10)
                pv_cell.alignment = Alignment(horizontal='center', vertical='center')
                
                for col_idx, marca in enumerate(pivot_margem.columns, start=2):
                    value = pivot_margem.loc[pv, marca]
                    cell = ws.cell(row=row_idx, column=col_idx, value=int(round(value)) / 100)
                    cell.number_format = '0%'
                    cell.border = border
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.font = Font(name='Calibri', size=10)
                    
                    if value > BUSINESS_RULES['max_margin_threshold']:
                        cell.fill = PatternFill(start_color=self.COLORS['warning'], end_color=self.COLORS['warning'], fill_type="solid")
                    elif value > BUSINESS_RULES['good_margin_threshold']:
                        cell.fill = PatternFill(start_color=self.COLORS['good'], end_color=self.COLORS['good'], fill_type="solid")
                    elif value < BUSINESS_RULES['bad_margin_threshold']:
                        cell.fill = PatternFill(start_color=self.COLORS['bad'], end_color=self.COLORS['bad'], fill_type="solid")


            # ============================================================
            # TARGET COMPARISON SECTION
            # ============================================================
            if target_comparison is not None and len(target_comparison) > 0:
                try:
                    current_row = ws.max_row + 3
                    
                    # Section title
                    ws.merge_cells(f'A{current_row}:G{current_row}')
                    title_cell = ws[f'A{current_row}']
                    title_cell.value = "COMPARAÇÃO: VENDAS REAIS vs METAS POR MARCA"
                    title_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'])
                    title_cell.alignment = Alignment(horizontal='center', vertical='center')
                    ws.row_dimensions[current_row].height = 30
                    current_row += 2
                    
                    # Headers
                    headers = list(target_comparison.columns)
                    headers.insert(0, 'PV')
                    
                    for col_idx, header in enumerate(headers, start=1):
                        cell = ws.cell(row=current_row, column=col_idx, value=header)
                        cell.font = Font(bold=True, color=self.COLORS['header_text'])
                        cell.fill = PatternFill(start_color=self.COLORS['header_bg'],
                                               end_color=self.COLORS['header_bg'],
                                               fill_type="solid")
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                        cell.border = self._get_border()
                    ws.row_dimensions[current_row].height = 30
                    current_row += 1
                    
                    # Data rows
                    for pv_code, row_data in target_comparison.iterrows():
                        # PV column
                        pv_cell = ws.cell(row=current_row, column=1, value=f"PV{pv_code}")
                        pv_cell.border = self._get_border()
                        pv_cell.alignment = Alignment(horizontal='center', vertical='center')
                        
                        # Data columns
                        for col_idx, value in enumerate(row_data, start=2):
                            cell = ws.cell(row=current_row, column=col_idx, value=value)
                            cell.border = self._get_border()
                            cell.alignment = Alignment(horizontal='center', vertical='center')
                            
                            # Format based on column type
                            col_name = headers[col_idx-1]
                            if 'Perf%' in col_name:
                                cell.number_format = '0.00"%"'
                                # Color code performance
                                if value >= 100:
                                    cell.fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type="solid")
                                elif value >= 80:
                                    cell.fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type="solid")
                                else:
                                    cell.fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type="solid")
                            else:
                                cell.number_format = '#,##0'
                        
                        current_row += 1
                    
                    print(f"  ✓ Target comparison written to worksheet ({len(target_comparison)} rows)")
                    
                except Exception as e:
                    print(f"  ✗ Error writing target comparison: {e}")
            
            self._adjust_column_widths(ws)
            self._add_footer(ws)

        except Exception as e:
            self.logger.error(f"Error formatting pivot table: {str(e)}")
            raise

    def _add_brand_targets_comparison(self, ws, start_row, pivot_vendas, brand_targets, 
                                    header_font, header_fill, border):
        """Add brand targets comparison section"""
        try:
            section_cell = ws[f'A{start_row}']
            section_cell.value = "COMPARAÇÃO: VENDAS REAIS vs METAS POR MARCA"
            section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Calibri')
            section_cell.alignment = Alignment(horizontal='left', vertical='center')
            ws.row_dimensions[start_row].height = 30
            
            excellent_fill = PatternFill(start_color=self.COLORS['excellent'], end_color=self.COLORS['excellent'], fill_type="solid")
            good_fill = PatternFill(start_color='D1ECF1', end_color='D1ECF1', fill_type="solid")
            warning_fill = PatternFill(start_color=self.COLORS['warning'], end_color=self.COLORS['warning'], fill_type="solid")
            poor_fill = PatternFill(start_color=self.COLORS['poor'], end_color=self.COLORS['poor'], fill_type="solid")
            
            sales_brands = [col for col in pivot_vendas.columns if col != 'TOTAL']
            target_brands = list(brand_targets.columns)
            common_brands = [brand for brand in sales_brands if brand in target_brands]
            
            if not common_brands:
                ws[f'A{start_row + 2}'].value = "Nenhuma marca em comum encontrada"
                ws[f'A{start_row + 2}'].font = Font(italic=True, color='FF0000', name='Calibri')
                return
            
            headers = ['PV']
            for brand in common_brands:
                headers.extend([f'{brand} Meta', f'{brand} Real', f'{brand} Perf%'])
            
            col_idx = 1
            for header in headers:
                cell = ws.cell(row=start_row + 2, column=col_idx, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border
                col_idx += 1
            ws.row_dimensions[start_row + 2].height = 30
            
            row_idx = start_row + 3
            
            for pv in pivot_vendas.index:
                if pv == 'TOTAL':
                    continue
                
                pv_str = str(pv)
                if pv_str not in brand_targets.index:
                    continue
                
                has_sales = any(pivot_vendas.loc[pv, brand] > 0 for brand in common_brands)
                if not has_sales:
                    continue
                
                pv_cell = ws.cell(row=row_idx, column=1, value=f"PV{pv}")
                pv_cell.border = border
                pv_cell.font = Font(name='Calibri', size=10)
                pv_cell.alignment = Alignment(horizontal='center', vertical='center')
                
                col_idx = 2
                pv_has_data = False
                
                for brand in common_brands:
                    actual_sales = pivot_vendas.loc[pv, brand]
                    target_sales = float(brand_targets.loc[pv_str, brand])
                    
                    if actual_sales > 0 and target_sales > 0:
                        performance = (actual_sales / target_sales * 100)
                        
                        if performance >= BRAND_TARGET_SETTINGS['excellent_threshold']:
                            perf_fill = excellent_fill
                        elif performance >= BRAND_TARGET_SETTINGS['good_threshold']:
                            perf_fill = good_fill
                        elif performance >= BRAND_TARGET_SETTINGS['warning_threshold']:
                            perf_fill = warning_fill
                        else:
                            perf_fill = poor_fill
                        
                        target_cell = ws.cell(row=row_idx, column=col_idx, value=int(round(target_sales)))
                        target_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                        target_cell.border = border
                        target_cell.alignment = Alignment(horizontal='center', vertical='center')
                        target_cell.font = Font(name='Calibri', size=10)
                        
                        actual_cell = ws.cell(row=row_idx, column=col_idx + 1, value=int(round(actual_sales)))
                        actual_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                        actual_cell.border = border
                        actual_cell.alignment = Alignment(horizontal='center', vertical='center')
                        actual_cell.font = Font(name='Calibri', size=10)
                        
                        perf_cell = ws.cell(row=row_idx, column=col_idx + 2, value=int(round(performance)) / 100)
                        perf_cell.number_format = '0%'
                        perf_cell.border = border
                        perf_cell.alignment = Alignment(horizontal='center', vertical='center')
                        perf_cell.fill = perf_fill
                        perf_cell.font = Font(bold=True, name='Calibri', size=10)
                        
                        pv_has_data = True
                    else:
                        for i in range(3):
                            empty_cell = ws.cell(row=row_idx, column=col_idx + i, value="-")
                            empty_cell.border = border
                            empty_cell.alignment = Alignment(horizontal='center', vertical='center')
                            empty_cell.font = Font(name='Calibri', size=10, color='999999')
                    
                    col_idx += 3
                
                if pv_has_data:
                    row_idx += 1

        except Exception as e:
            self.logger.error(f"Error adding brand targets comparison: {str(e)}")

    def format_pv_department_worksheet(self, ws, titulo, vendas_pv_dt, pivot_pv_dt=None):
        """Format PV x Department analysis sheet - NO DECIMALS"""
        try:
            # Apply mappings to get Department and Branch columns
            if vendas_pv_dt is not None and len(vendas_pv_dt) > 0:
                vendas_pv_dt = self._apply_mappings(vendas_pv_dt)
                self.logger.info(f"vendas_pv_dt columns after mapping: {vendas_pv_dt.columns.tolist()}")
                
                if 'Department' in vendas_pv_dt.columns:
                    self.logger.info(f"✓ Department column present. Sample values: {vendas_pv_dt['Department'].unique()[:5]}")
                else:
                    self.logger.warning("⚠️ Department column NOT found after mapping!")
            
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Calibri')
            border = self._get_border()

            max_cols = max(7, len(pivot_pv_dt.columns) if pivot_pv_dt is not None else 7)
            self._format_title(ws, titulo, max_cols)

            row_start = 3
            section_cell = ws[f'A{row_start}']
            section_cell.value = "VENDAS DETALHADAS POR PV E DEPARTAMENTO"
            section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Calibri')
            section_cell.alignment = Alignment(horizontal='left', vertical='center')
            ws.row_dimensions[row_start].height = 30
            
            if vendas_pv_dt is not None and len(vendas_pv_dt) > 0:
                detail_start = row_start + 2
                headers = ['PV', 'Departamento', f'Vendas ({CURRENCY_SETTINGS["symbol"]})', 
                          f'Custo ({CURRENCY_SETTINGS["symbol"]})', 'Quantidade', 
                          f'Margem Valor ({CURRENCY_SETTINGS["symbol"]})', 'Margem GP%']
                
                for col_idx, header in enumerate(headers, start=1):
                    cell = ws.cell(row=detail_start, column=col_idx, value=header)
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = border
                ws.row_dimensions[detail_start].height = 30
                
                self._format_pv_department_data(ws, vendas_pv_dt, detail_start, border)
                
                if pivot_pv_dt is not None and len(pivot_pv_dt) > 0:
                    self._format_pv_department_pivot(ws, pivot_pv_dt, detail_start, 
                                                   len(vendas_pv_dt), header_font, 
                                                   header_fill, border)

            self._adjust_column_widths(ws)
            self._add_footer(ws)

        except Exception as e:
            self.logger.error(f"Error formatting PV x DT sheet: {str(e)}")
            raise

    def _format_pv_department_data(self, ws, vendas_pv_dt, detail_start, border):
        """Format detailed PV x Department data - NO DECIMALS"""
        good_fill = PatternFill(start_color=self.COLORS['good'], end_color=self.COLORS['good'], fill_type="solid")
        bad_fill = PatternFill(start_color=self.COLORS['bad'], end_color=self.COLORS['bad'], fill_type="solid")
        warning_fill = PatternFill(start_color=self.COLORS['warning'], end_color=self.COLORS['warning'], fill_type="solid")

        for row_idx, (_, row_data) in enumerate(vendas_pv_dt.iterrows(), start=detail_start + 1):
            pv_cell = ws.cell(row=row_idx, column=1, value=f"PV {row_data['PV']}")
            pv_cell.border = border
            pv_cell.font = Font(name='Calibri', size=10)
            pv_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Department - use Department column if available, fallback to DT
            dept_column = 'Department' if 'Department' in row_data.index else 'DT'
            dept_value = row_data[dept_column]
            
            dt_cell = ws.cell(row=row_idx, column=2, value=dept_value)
            dt_cell.border = border
            dt_cell.font = Font(name='Calibri', size=10)
            dt_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            sales_cell = ws.cell(row=row_idx, column=3, value=int(round(row_data['Vendas'])))
            sales_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            sales_cell.border = border
            sales_cell.font = Font(name='Calibri', size=10)
            sales_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            cost_cell = ws.cell(row=row_idx, column=4, value=int(round(row_data['Custo'])))
            cost_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            cost_cell.border = border
            cost_cell.font = Font(name='Calibri', size=10)
            cost_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            qty_cell = ws.cell(row=row_idx, column=5, value=int(round(row_data['Quantidade'])))
            qty_cell.number_format = '#,##0'
            qty_cell.border = border
            qty_cell.font = Font(name='Calibri', size=10)
            qty_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            margin_val_cell = ws.cell(row=row_idx, column=6, value=int(round(row_data['Margem Valor'])))
            margin_val_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            margin_val_cell.border = border
            margin_val_cell.font = Font(name='Calibri', size=10)
            margin_val_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            margin_pct_cell = ws.cell(row=row_idx, column=7, value=int(round(row_data['Margem GP%'])) / 100)
            margin_pct_cell.number_format = '0%'
            margin_pct_cell.border = border
            margin_pct_cell.font = Font(name='Calibri', size=10)
            margin_pct_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            if row_data['Margem GP%'] > BUSINESS_RULES['max_margin_threshold']:
                margin_pct_cell.fill = warning_fill
            elif row_data['Margem GP%'] > BUSINESS_RULES['good_margin_threshold']:
                margin_pct_cell.fill = good_fill
            elif row_data['Margem GP%'] < BUSINESS_RULES['bad_margin_threshold']:
                margin_pct_cell.fill = bad_fill

    def _format_pv_department_pivot(self, ws, pivot_pv_dt, detail_start, detail_rows, 
                                   header_font, header_fill, border):
        """Format PV x Department pivot table - NO DECIMALS"""
        total_fill = PatternFill(start_color=self.COLORS['total_bg'], end_color=self.COLORS['total_bg'], fill_type="solid")
        total_font = Font(bold=True, size=11, name='Calibri')

        pivot_start = detail_start + detail_rows + 5
        
        section_cell = ws[f'A{pivot_start}']
        section_cell.value = f"TABELA RESUMO: VENDAS POR DEPARTAMENTO E PV ({CURRENCY_SETTINGS['symbol']})"
        section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Calibri')
        section_cell.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[pivot_start].height = 30
        
        dept_header = ws.cell(row=pivot_start + 2, column=1, value="Departamento")
        dept_header.font = header_font
        dept_header.fill = header_fill
        dept_header.border = border
        dept_header.alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[pivot_start + 2].height = 30
        
        for col_idx, pv in enumerate(pivot_pv_dt.columns, start=2):
            pv_header = ws.cell(row=pivot_start + 2, column=col_idx, value=f"PV {pv}")
            pv_header.font = header_font
            pv_header.fill = header_fill
            pv_header.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            pv_header.border = border
        
        for row_idx, (dept_val, row_data) in enumerate(pivot_pv_dt.iterrows(), start=pivot_start + 3):
            dept_cell = ws.cell(row=row_idx, column=1, value=str(dept_val))
            dept_cell.border = border
            dept_cell.font = Font(name='Calibri', size=10, bold=(str(dept_val)=='TOTAL'))
            dept_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            for col_idx, pv in enumerate(pivot_pv_dt.columns, start=2):
                value = row_data[pv]
                value_cell = ws.cell(row=row_idx, column=col_idx, value=int(round(value)))
                value_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                value_cell.border = border
                value_cell.alignment = Alignment(horizontal='center', vertical='center')
                value_cell.font = Font(name='Calibri', size=10)
                
                if str(dept_val) == 'TOTAL' or pv == 'TOTAL':
                    value_cell.fill = total_fill
                    value_cell.font = total_font

    def format_daily_sales_by_pv_worksheet(self, ws, titulo, daily_sales_pv, pivot_daily_pv=None, pivot_brand=None):
        """Format Daily Sales by PV analysis sheet"""
        try:
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Aptos Narrow')
            border = self._get_border()

            max_cols = max(7, len(pivot_daily_pv.columns) if pivot_daily_pv is not None else 7)
            ws['A1'] = titulo
            ws['A1'].font = Font(size=16, bold=True, color=self.COLORS['title'], name='Aptos Narrow')
            ws.merge_cells(f'A1:{chr(64 + max_cols)}1')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws.row_dimensions[1].height = 40
            ws.row_dimensions[2].height = 5

            if pivot_daily_pv is not None and len(pivot_daily_pv) > 0:
                detail_start = 3
                detail_rows = 0
                
                self._format_daily_sales_pv_pivot(ws, pivot_daily_pv, detail_start, 
                                               detail_rows, header_font, 
                                               header_fill, border)

            self._adjust_column_widths(ws)
            self._add_footer(ws)

        except Exception as e:
            self.logger.error(f"Error formatting Daily Sales x PV sheet: {str(e)}")
            raise

    def _format_daily_sales_pv_pivot(self, ws, pivot_daily_pv, detail_start, detail_rows, 
                                   header_font, header_fill, border):
        """Format Daily Sales by PV pivot table"""
        total_fill = PatternFill(start_color=self.COLORS['total_bg'], end_color=self.COLORS['total_bg'], fill_type="solid")
        total_font = Font(bold=True, size=11, name='Aptos Narrow')

        pivot_start = detail_start + detail_rows + 5
        
        section_cell = ws[f'A{pivot_start}']
        section_cell.value = f"TABELA RESUMO: VENDAS DIÁRIAS POR PV ({CURRENCY_SETTINGS['symbol']})"
        section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Aptos Narrow')
        section_cell.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[pivot_start].height = 30
        
        date_header = ws.cell(row=pivot_start + 2, column=1, value="Data")
        date_header.font = header_font
        date_header.fill = header_fill
        date_header.border = border
        date_header.alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[pivot_start + 2].height = 30
        
        for col_idx, pv in enumerate(pivot_daily_pv.columns, start=2):
            pv_header = ws.cell(row=pivot_start + 2, column=col_idx, value=f"PV {pv}")
            pv_header.font = header_font
            pv_header.fill = header_fill
            pv_header.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            pv_header.border = border
        
        for row_idx, (date_val, row_data) in enumerate(pivot_daily_pv.iterrows(), start=pivot_start + 3):
            date_cell = ws.cell(row=row_idx, column=1, value=str(date_val))
            date_cell.border = border
            date_cell.font = Font(name='Aptos Narrow', size=10, bold=(str(date_val)=='TOTAL'))
            date_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            for col_idx, pv in enumerate(pivot_daily_pv.columns, start=2):
                value = row_data[pv]
                value_cell = ws.cell(row=row_idx, column=col_idx, value=int(round(value)))
                value_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                value_cell.border = border
                value_cell.alignment = Alignment(horizontal='center', vertical='center')
                value_cell.font = Font(name='Aptos Narrow', size=10)
                
                if str(date_val) == 'TOTAL' or pv == 'TOTAL':
                    value_cell.fill = total_fill
                    value_cell.font = total_font

    def _adjust_column_widths(self, ws):
        """Adjust column widths for optimal display"""
        for column in ws.columns:
            max_length = 0
            column_letter = None
            for cell in column:
                if not isinstance(cell, MergedCell) and cell.value:
                    if isinstance(cell.value, (int, float)):
                        formatted_len = len(f"{int(cell.value):,}") + 5
                        max_length = max(max_length, formatted_len)
                    else:
                        max_length = max(max_length, len(str(cell.value)))
                    if column_letter is None:
                        column_letter = cell.column_letter
            if column_letter:
                optimal_width = min(max(max_length + 3, 16), 55)
                ws.column_dimensions[column_letter].width = optimal_width

    def format_pneus_quantity_sheet(self, ws, titulo, pivot_qty, parts_detail=None):
        """Format Pneus quantity sheet with pivot table and parts detail"""
        try:
            self.logger.info(f"Formatting Pneus quantity sheet...")
            
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Aptos Narrow')
            total_fill = PatternFill(start_color=self.COLORS['total_bg'], end_color=self.COLORS['total_bg'], fill_type="solid")
            total_font = Font(bold=True, size=11, name='Aptos Narrow')
            border = self._get_border()

            max_cols = max(len(pivot_qty.columns) + 1, 7) if pivot_qty is not None else 7
            ws['A1'] = titulo
            ws['A1'].font = Font(size=16, bold=True, color=self.COLORS['title'], name='Aptos Narrow')
            ws.merge_cells(f'A1:{chr(64 + max_cols)}1')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws.row_dimensions[1].height = 40
            ws.row_dimensions[2].height = 5

            current_row = 3
            
            if pivot_qty is not None and len(pivot_qty) > 0:
                section_cell = ws[f'A{current_row}']
                section_cell.value = "TABELA RESUMO: QUANTIDADE POR DATA E PV"
                section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Aptos Narrow')
                section_cell.alignment = Alignment(horizontal='left', vertical='center')
                ws.row_dimensions[current_row].height = 30
                current_row += 2

                header_row = current_row
                
                date_header = ws.cell(row=header_row, column=1, value='Data')
                date_header.font = header_font
                date_header.fill = header_fill
                date_header.border = border
                date_header.alignment = Alignment(horizontal='center', vertical='center')
                
                for col_idx, col_name in enumerate(pivot_qty.columns, start=2):
                    header_cell = ws.cell(row=header_row, column=col_idx, value=str(col_name))
                    header_cell.font = header_font
                    header_cell.fill = header_fill
                    header_cell.border = border
                    header_cell.alignment = Alignment(horizontal='center', vertical='center')
                
                ws.row_dimensions[header_row].height = 30
                current_row += 1

                for date_val, row_data in pivot_qty.iterrows():
                    date_cell = ws.cell(row=current_row, column=1, value=date_val)
                    date_cell.border = border
                    date_cell.font = Font(name='Aptos Narrow', size=10, bold=(str(date_val)=='TOTAL'))
                    date_cell.alignment = Alignment(horizontal='center', vertical='center')
                    
                    for col_idx, col_name in enumerate(pivot_qty.columns, start=2):
                        value = row_data[col_name]
                        value_cell = ws.cell(row=current_row, column=col_idx, value=int(round(value)))
                        value_cell.number_format = '#,##0'
                        value_cell.border = border
                        value_cell.alignment = Alignment(horizontal='center', vertical='center')
                        value_cell.font = Font(name='Aptos Narrow', size=10)
                        
                        if str(date_val) == 'TOTAL' or col_name == 'TOTAL':
                            value_cell.fill = total_fill
                            value_cell.font = total_font
                    
                    current_row += 1

                ws.column_dimensions['A'].width = 15
                for col_idx in range(2, len(pivot_qty.columns) + 2):
                    ws.column_dimensions[chr(64 + col_idx)].width = 12
                
                current_row += 3

            if parts_detail is not None and len(parts_detail) > 0:
                section_cell = ws[f'A{current_row}']
                section_cell.value = "DETALHAMENTO: REFª DA PEÇA POR PV"
                section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Aptos Narrow')
                section_cell.alignment = Alignment(horizontal='left', vertical='center')
                ws.row_dimensions[current_row].height = 30
                current_row += 2

                headers = ['Refª da peça', 'PV', 'Quantidade', 'P.Liq Total', 'GP%', 'Total']
                header_row = current_row
                
                for col_idx, header in enumerate(headers, start=1):
                    cell = ws.cell(row=header_row, column=col_idx, value=header)
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = border
                ws.row_dimensions[header_row].height = 30
                current_row += 1

                for idx, (_, row) in enumerate(parts_detail.iterrows(), start=1):
                    ref_cell = ws.cell(row=current_row, column=1, value=row['Refª da peça'])
                    ref_cell.border = border
                    ref_cell.font = Font(name='Aptos Narrow', size=10)
                    ref_cell.alignment = Alignment(horizontal='left', vertical='center')
                    
                    pv_cell = ws.cell(row=current_row, column=2, value=row['PV'])
                    pv_cell.border = border
                    pv_cell.font = Font(name='Aptos Narrow', size=10)
                    pv_cell.alignment = Alignment(horizontal='center', vertical='center')
                    
                    qty_cell = ws.cell(row=current_row, column=3, value=int(round(row['Quantidade'])))
                    qty_cell.number_format = '#,##0'
                    qty_cell.border = border
                    qty_cell.alignment = Alignment(horizontal='center', vertical='center')
                    qty_cell.font = Font(name='Aptos Narrow', size=10)
                    
                    sales_cell = ws.cell(row=current_row, column=4, value=int(round(row['P.Liq Total'])))
                    sales_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                    sales_cell.border = border
                    sales_cell.alignment = Alignment(horizontal='right', vertical='center')
                    sales_cell.font = Font(name='Aptos Narrow', size=10)
                    
                    gp_cell = ws.cell(row=current_row, column=5, value=row['GP%'])
                    gp_cell.number_format = '0%'
                    gp_cell.border = border
                    gp_cell.alignment = Alignment(horizontal='center', vertical='center')
                    gp_cell.font = Font(name='Aptos Narrow', size=10)
                    
                    gp_value = row['GP%'] / 100 if row['GP%'] > 1 else row['GP%']
                    if gp_value >= BUSINESS_RULES['good_margin_threshold']:
                        gp_cell.fill = PatternFill(start_color=self.COLORS['good_margin'], end_color=self.COLORS['good_margin'], fill_type="solid")
                    elif gp_value <= BUSINESS_RULES['bad_margin_threshold']:
                        gp_cell.fill = PatternFill(start_color=self.COLORS['bad_margin'], end_color=self.COLORS['bad_margin'], fill_type="solid")
                    
                    total_cell = ws.cell(row=current_row, column=6, value=int(round(row['Total'])))
                    total_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                    total_cell.border = border
                    total_cell.alignment = Alignment(horizontal='right', vertical='center')
                    total_cell.font = Font(name='Aptos Narrow', size=10)
                    
                    current_row += 1

                ws.column_dimensions['A'].width = 25
                ws.column_dimensions['B'].width = 10
                ws.column_dimensions['C'].width = 12
                ws.column_dimensions['D'].width = 18
                ws.column_dimensions['E'].width = 10
                ws.column_dimensions['F'].width = 18

            self._add_footer(ws)

        except Exception as e:
            self.logger.error(f"Error formatting Pneus quantity sheet: {str(e)}")
            raise

    def format_standalone_parts_detail(self, ws, parts_detail):
        """Format standalone parts detail sheet"""
        try:
            header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            header_font = Font(color='FFFFFF', bold=True, size=11, name='Aptos Narrow')
            good_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
            bad_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
            border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            
            ws['A1'] = "DETALHAMENTO: REFª DA PEÇA POR PV - PNEUS"
            ws['A1'].font = Font(size=16, bold=True, color='4472C4', name='Aptos Narrow')
            ws.merge_cells('A1:F1')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws.row_dimensions[1].height = 40
            
            headers = ['Refª da peça', 'PV', 'Quantidade', 'P.Liq Total (Kz)', 'GP%', 'Total (Kz)']
            for col_idx, header in enumerate(headers, start=1):
                cell = ws.cell(row=3, column=col_idx, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.border = border
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            ws.row_dimensions[3].height = 30
            
            current_row = 4
            
            for idx, row in parts_detail.iterrows():
                cell = ws.cell(row=current_row, column=1, value=row['Refª da peça'])
                cell.font = Font(name='Aptos Narrow', size=10)
                cell.border = border
                cell.alignment = Alignment(horizontal='left', vertical='center')
                
                cell = ws.cell(row=current_row, column=2, value=row['PV'])
                cell.font = Font(name='Aptos Narrow', size=10)
                cell.border = border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                cell = ws.cell(row=current_row, column=3, value=int(round(row['Quantidade'])))
                cell.number_format = '#,##0'
                cell.font = Font(name='Aptos Narrow', size=10)
                cell.border = border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                cell = ws.cell(row=current_row, column=4, value=int(round(row['P.Liq Total'])))
                cell.number_format = '#,##0'
                cell.font = Font(name='Aptos Narrow', size=10)
                cell.border = border
                cell.alignment = Alignment(horizontal='right', vertical='center')
                
                gp_value = row['GP%'] / 100 if row['GP%'] > 1 else row['GP%']
                cell = ws.cell(row=current_row, column=5, value=gp_value)
                cell.number_format = '0.0%'
                cell.font = Font(name='Aptos Narrow', size=10)
                cell.border = border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                if gp_value >= BUSINESS_RULES['good_margin_threshold']:
                    cell.fill = good_fill
                elif gp_value <= BUSINESS_RULES['bad_margin_threshold']:
                    cell.fill = bad_fill
                
                cell = ws.cell(row=current_row, column=6, value=int(round(row['P.Liq Total'])))
                cell.number_format = '#,##0'
                cell.font = Font(name='Aptos Narrow', size=10)
                cell.border = border
                cell.alignment = Alignment(horizontal='right', vertical='center')
                
                current_row += 1
            
            total_row = current_row + 1
            total_qty = parts_detail['Quantidade'].sum()
            total_sales = parts_detail['P.Liq Total'].sum()
            
            cell = ws.cell(row=total_row, column=1, value='TOTAL')
            cell.font = Font(name='Aptos Narrow', size=11, bold=True, color='FFFFFF')
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            cell = ws.cell(row=total_row, column=2, value='')
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.border = border
            
            cell = ws.cell(row=total_row, column=3, value=int(round(total_qty)))
            cell.number_format = '#,##0'
            cell.font = Font(name='Aptos Narrow', size=11, bold=True, color='FFFFFF')
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            cell = ws.cell(row=total_row, column=4, value=int(round(total_sales)))
            cell.number_format = '#,##0'
            cell.font = Font(name='Aptos Narrow', size=11, bold=True, color='FFFFFF')
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.border = border
            cell.alignment = Alignment(horizontal='right', vertical='center')
            
            cell = ws.cell(row=total_row, column=5, value='')
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.border = border
            
            cell = ws.cell(row=total_row, column=6, value=int(round(total_sales)))
            cell.number_format = '#,##0'
            cell.font = Font(name='Aptos Narrow', size=11, bold=True, color='FFFFFF')
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.border = border
            cell.alignment = Alignment(horizontal='right', vertical='center')
            
            ws.row_dimensions[total_row].height = 25
            
            ws.column_dimensions['A'].width = 25
            ws.column_dimensions['B'].width = 10
            ws.column_dimensions['C'].width = 12
            ws.column_dimensions['D'].width = 18
            ws.column_dimensions['E'].width = 10
            ws.column_dimensions['F'].width = 18
            
        except Exception as e:
            self.logger.error(f"Error formatting standalone parts detail sheet: {str(e)}")
            raise

    def apply_professional_theme(self, workbook):
        """Apply professional theme to entire workbook"""
        try:
            workbook.properties.creator = "Sistema Automático de Relatórios"
            workbook.properties.company = "Empresa"
            workbook.properties.category = "Relatórios de Vendas"
            
            for ws in workbook.worksheets:
                ws.sheet_format.defaultRowHeight = 15
                ws.page_setup.orientation = 'landscape'
                ws.page_setup.paperSize = 9
                ws.page_setup.fitToPage = True
                ws.page_setup.fitToWidth = 1
                ws.page_setup.fitToHeight = 0
                ws.page_margins.left = 0.7
                ws.page_margins.right = 0.7
                ws.page_margins.top = 0.75
                ws.page_margins.bottom = 0.75

        except Exception as e:
            self.logger.error(f"Error applying theme: {str(e)}")

    def format_date_pv_sales_worksheet(self, ws, titulo, vendas_date_pv, pivot_date_pv=None):
        """Format Date x PV sales analysis sheet - NO DECIMALS"""
        try:
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Calibri')
            border = self._get_border()

            # Title
            max_cols = max(7, len(pivot_date_pv.columns) if pivot_date_pv is not None else 7)
            self._format_title(ws, titulo, max_cols)

            # Detailed sales section - plain title (no blue)
            row_start = 3
            section_cell = ws[f'A{row_start}']
            section_cell.value = "VENDAS DETALHADAS POR DATA E PV"
            section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Calibri')
            section_cell.alignment = Alignment(horizontal='left', vertical='center')
            ws.row_dimensions[row_start].height = 30
            
            if vendas_date_pv is not None and len(vendas_date_pv) > 0:
                detail_start = row_start + 2
                headers = ['Data', 'PV', f'Vendas ({CURRENCY_SETTINGS["symbol"]})', 
                          f'Custo ({CURRENCY_SETTINGS["symbol"]})', 'Quantidade', 
                          f'Margem Valor ({CURRENCY_SETTINGS["symbol"]})', 'Margem GP%']
                
                # Headers with blue
                for col_idx, header in enumerate(headers, start=1):
                    cell = ws.cell(row=detail_start, column=col_idx, value=header)
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = border
                ws.row_dimensions[detail_start].height = 30
                
                # Data rows
                self._format_date_pv_data(ws, vendas_date_pv, detail_start, border)
                
                # Pivot table - ONLY if pivot_date_pv is provided (not None)
                if pivot_date_pv is not None and len(pivot_date_pv) > 0:
                    self._format_date_pv_pivot(ws, pivot_date_pv, detail_start, 
                                                   len(vendas_date_pv), header_font, 
                                                   header_fill, border)

            # Adjust widths and add footer
            self._adjust_column_widths(ws)
            self._add_footer(ws)

        except Exception as e:
            self.logger.error(f"Error formatting Date x PV sheet: {str(e)}")
            raise

    def _format_date_pv_data(self, ws, vendas_date_pv, detail_start, border):
        """Format detailed Date x PV data - NO DECIMALS"""
        good_fill = PatternFill(start_color=self.COLORS['good'], end_color=self.COLORS['good'], fill_type="solid")
        bad_fill = PatternFill(start_color=self.COLORS['bad'], end_color=self.COLORS['bad'], fill_type="solid")
        warning_fill = PatternFill(start_color=self.COLORS['warning'], end_color=self.COLORS['warning'], fill_type="solid")

        for row_idx, (_, row_data) in enumerate(vendas_date_pv.iterrows(), start=detail_start + 1):
            # Date
            date_cell = ws.cell(row=row_idx, column=1, value=row_data.get('Dt moviment', row_data.get('Data', '')))
            date_cell.border = border
            date_cell.font = Font(name='Calibri', size=10)
            date_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # PV
            pv_cell = ws.cell(row=row_idx, column=2, value=f"PV {row_data['PV']}")
            pv_cell.border = border
            pv_cell.font = Font(name='Calibri', size=10)
            pv_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Sales
            sales_cell = ws.cell(row=row_idx, column=3, value=int(round(row_data[self.sales_column])))
            sales_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            sales_cell.border = border
            sales_cell.font = Font(name='Calibri', size=10)
            sales_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Cost
            cost_cell = ws.cell(row=row_idx, column=4, value=int(round(row_data['Custo Total'])))
            cost_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            cost_cell.border = border
            cost_cell.font = Font(name='Calibri', size=10)
            cost_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Quantity
            qty_cell = ws.cell(row=row_idx, column=5, value=int(round(row_data['Quantidad'])))
            qty_cell.number_format = '#,##0'
            qty_cell.border = border
            qty_cell.font = Font(name='Calibri', size=10)
            qty_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Margin Value
            margin_val_cell = ws.cell(row=row_idx, column=6, value=int(round(row_data['Margem Valor'])))
            margin_val_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            margin_val_cell.border = border
            margin_val_cell.font = Font(name='Calibri', size=10)
            margin_val_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Margin %
            margin_pct_cell = ws.cell(row=row_idx, column=7, value=int(round(row_data['Margem GP%'])) / 100)
            margin_pct_cell.number_format = '0%'
            margin_pct_cell.border = border
            margin_pct_cell.font = Font(name='Calibri', size=10)
            margin_pct_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Conditional formatting
            if row_data['Margem GP%'] > BUSINESS_RULES['max_margin_threshold']:
                margin_pct_cell.fill = warning_fill
            elif row_data['Margem GP%'] > BUSINESS_RULES['good_margin_threshold']:
                margin_pct_cell.fill = good_fill
            elif row_data['Margem GP%'] < BUSINESS_RULES['bad_margin_threshold']:
                margin_pct_cell.fill = bad_fill

    def _format_date_pv_pivot(self, ws, pivot_date_pv, detail_start, detail_rows, 
                                   header_font, header_fill, border):
        """Format Date x PV pivot table - NO DECIMALS"""
        total_fill = PatternFill(start_color=self.COLORS['total_bg'], end_color=self.COLORS['total_bg'], fill_type="solid")
        total_font = Font(bold=True, size=11, name='Calibri')

        pivot_start = detail_start + detail_rows + 5
        
        # Section title - plain (no blue)
        section_cell = ws[f'A{pivot_start}']
        section_cell.value = f"TABELA RESUMO: VENDAS POR DATA E PV ({CURRENCY_SETTINGS['symbol']})"
        section_cell.font = Font(size=13, bold=True, color=self.COLORS['primary'], name='Calibri')
        section_cell.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[pivot_start].height = 30
        
        # Headers with blue
        date_header = ws.cell(row=pivot_start + 2, column=1, value="Data")
        date_header.font = header_font
        date_header.fill = header_fill
        date_header.border = border
        date_header.alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[pivot_start + 2].height = 30
        
        for col_idx, pv in enumerate(pivot_date_pv.columns, start=2):
            pv_header = ws.cell(row=pivot_start + 2, column=col_idx, value=f"PV {pv}")
            pv_header.font = header_font
            pv_header.fill = header_fill
            pv_header.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            pv_header.border = border
        
        # Data
        for row_idx, (date_val, row_data) in enumerate(pivot_date_pv.iterrows(), start=pivot_start + 3):
            date_cell = ws.cell(row=row_idx, column=1, value=str(date_val))
            date_cell.border = border
            date_cell.font = Font(name='Calibri', size=10, bold=(str(date_val)=='TOTAL'))
            date_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            for col_idx, pv in enumerate(pivot_date_pv.columns, start=2):
                value = row_data[pv]
                value_cell = ws.cell(row=row_idx, column=col_idx, value=int(round(value)))
                value_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                value_cell.border = border
                value_cell.alignment = Alignment(horizontal='center', vertical='center')
                value_cell.font = Font(name='Calibri', size=10)
                
                if str(date_val) == 'TOTAL' or pv == 'TOTAL':
                    value_cell.fill = total_fill
                    value_cell.font = total_font

    def format_client_analysis_worksheet(self, ws, titulo, client_analysis_df):
        """Format Top 4 Clients Analysis sheet with sales, cost, and GP%"""
        try:
            self.logger.info("Formatting Top 4 Clients Analysis worksheet...")
            
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Aptos Narrow')
            data_font = Font(size=10, name='Aptos Narrow')
            bold_data_font = Font(size=11, name='Aptos Narrow', bold=True)
            border = self._get_border()
            
            # Title
            ws['A1'] = titulo
            ws['A1'].font = Font(size=16, bold=True, color=self.COLORS['title'], name='Aptos Narrow')
            ws.merge_cells('A1:E1')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws.row_dimensions[1].height = 40
            ws.row_dimensions[2].height = 5
            
            # Headers on row 3
            headers = ['Cliente', f'Vendas ({CURRENCY_SETTINGS["symbol"]})', 
                      f'Custo ({CURRENCY_SETTINGS["symbol"]})', 'GP%', 'Ranking']
            
            for col_idx, header in enumerate(headers, start=1):
                cell = ws.cell(row=3, column=col_idx, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border
            ws.row_dimensions[3].height = 30
            
            # Data rows starting from row 4
            for row_idx, (_, row_data) in enumerate(client_analysis_df.iterrows(), start=4):
                # Client name
                client_cell = ws.cell(row=row_idx, column=1, value=row_data['Cliente'])
                client_cell.border = border
                client_cell.font = bold_data_font
                client_cell.alignment = Alignment(horizontal='left', vertical='center')
                
                # Sales
                sales_cell = ws.cell(row=row_idx, column=2, value=int(round(row_data['Vendas'])))
                sales_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                sales_cell.border = border
                sales_cell.font = data_font
                sales_cell.alignment = Alignment(horizontal='right', vertical='center')
                
                # Cost
                cost_cell = ws.cell(row=row_idx, column=3, value=int(round(row_data['Custo'])))
                cost_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                cost_cell.border = border
                cost_cell.font = data_font
                cost_cell.alignment = Alignment(horizontal='right', vertical='center')
                
                # GP%
                gp_value = row_data['GP%'] / 100 if row_data['GP%'] > 1 else row_data['GP%']
                gp_cell = ws.cell(row=row_idx, column=4, value=gp_value)
                gp_cell.number_format = '0.0%'
                gp_cell.border = border
                gp_cell.font = bold_data_font
                gp_cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # Color code GP%
                if gp_value >= BUSINESS_RULES['good_margin_threshold']:
                    gp_cell.fill = PatternFill(start_color=self.COLORS['good'], end_color=self.COLORS['good'], fill_type="solid")
                elif gp_value <= BUSINESS_RULES['bad_margin_threshold']:
                    gp_cell.fill = PatternFill(start_color=self.COLORS['bad'], end_color=self.COLORS['bad'], fill_type="solid")
                
                # Ranking (medals)
                ranking = row_data.get('Ranking', row_idx - 3)
                if ranking == 1:
                    medal = '🥇 1º'
                elif ranking == 2:
                    medal = '🥈 2º'
                elif ranking == 3:
                    medal = '🥉 3º'
                elif ranking == 4:
                    medal = '4º'
                else:
                    medal = f'{ranking}º'
                
                ranking_cell = ws.cell(row=row_idx, column=5, value=medal)
                ranking_cell.border = border
                ranking_cell.font = Font(size=12, name='Aptos Narrow', bold=True)
                ranking_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Add TOTAL row
            total_row = len(client_analysis_df) + 5
            
            total_cell = ws.cell(row=total_row, column=1, value='TOTAL')
            total_cell.border = border
            total_cell.font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            total_cell.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            total_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            total_sales = client_analysis_df['Vendas'].sum()
            total_sales_cell = ws.cell(row=total_row, column=2, value=int(round(total_sales)))
            total_sales_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            total_sales_cell.border = border
            total_sales_cell.font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            total_sales_cell.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            total_sales_cell.alignment = Alignment(horizontal='right', vertical='center')
            
            total_cost = client_analysis_df['Custo'].sum()
            total_cost_cell = ws.cell(row=total_row, column=3, value=int(round(total_cost)))
            total_cost_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            total_cost_cell.border = border
            total_cost_cell.font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            total_cost_cell.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            total_cost_cell.alignment = Alignment(horizontal='right', vertical='center')
            
            avg_gp = (total_sales - total_cost) / total_sales if total_sales > 0 else 0
            avg_gp_cell = ws.cell(row=total_row, column=4, value=avg_gp)
            avg_gp_cell.number_format = '0.0%'
            avg_gp_cell.border = border
            avg_gp_cell.font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            avg_gp_cell.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            avg_gp_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            empty_cell = ws.cell(row=total_row, column=5, value='')
            empty_cell.border = border
            empty_cell.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            
            ws.row_dimensions[total_row].height = 25
            
            # Column widths
            ws.column_dimensions['A'].width = 25
            ws.column_dimensions['B'].width = 20
            ws.column_dimensions['C'].width = 20
            ws.column_dimensions['D'].width = 12
            ws.column_dimensions['E'].width = 12
            
            # Footer
            self._add_footer(ws)
            
            self.logger.info("✓ Top 4 Clients Analysis worksheet formatted successfully")

        except Exception as e:
            self.logger.error(f"Error formatting client analysis worksheet: {str(e)}")
            raise

    def format_dealer_daily_sales_worksheet(self, ws, titulo, dealer_daily_sales):
        """Format Daily Sales for Strategic Dealers sheet with sales, cost, and GP%"""
        try:
            self.logger.info("Formatting Strategic Dealers Daily Sales worksheet...")
            
            header_fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            header_font = Font(color=self.COLORS['header_text'], bold=True, size=11, name='Aptos Narrow')
            data_font = Font(size=10, name='Aptos Narrow')
            border = self._get_border()
            total_fill = PatternFill(start_color=self.COLORS['total_bg'], end_color=self.COLORS['total_bg'], fill_type="solid")
            total_font = Font(bold=True, size=11, name='Aptos Narrow')
            
            # Title
            ws['A1'] = titulo
            ws['A1'].font = Font(size=16, bold=True, color=self.COLORS['title'], name='Aptos Narrow')
            ws.merge_cells('A1:F1')
            ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws['A1'].fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            ws.row_dimensions[1].height = 40
            ws.row_dimensions[2].height = 5
            
            # Headers on row 3
            headers = ['Data', 'Cliente', f'Vendas ({CURRENCY_SETTINGS["symbol"]})', 
                      f'Custo ({CURRENCY_SETTINGS["symbol"]})', 
                      f'Margem ({CURRENCY_SETTINGS["symbol"]})', 'GP%']
            
            for col_idx, header in enumerate(headers, start=1):
                cell = ws.cell(row=3, column=col_idx, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border
            ws.row_dimensions[3].height = 30
            
            # Data rows starting from row 4
            current_date = None
            for row_idx, (_, row_data) in enumerate(dealer_daily_sales.iterrows(), start=4):
                # Date
                date_val = row_data.get('Dt moviment', row_data.get('Data', ''))
                date_cell = ws.cell(row=row_idx, column=1, value=date_val)
                date_cell.border = border
                date_cell.font = data_font
                date_cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # Highlight date changes
                if current_date != date_val:
                    date_cell.font = Font(size=10, name='Aptos Narrow', bold=True)
                    date_cell.fill = PatternFill(start_color='F0F0F0', end_color='F0F0F0', fill_type='solid')
                    current_date = date_val
                
                # Client name
                client_cell = ws.cell(row=row_idx, column=2, value=row_data.get('Client_Name', row_data.get('Cliente', '')))
                client_cell.border = border
                client_cell.font = data_font
                client_cell.alignment = Alignment(horizontal='left', vertical='center')
                
                # Sales
                sales_cell = ws.cell(row=row_idx, column=3, value=int(round(row_data['Vendas'])))
                sales_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                sales_cell.border = border
                sales_cell.font = data_font
                sales_cell.alignment = Alignment(horizontal='right', vertical='center')
                
                # Cost
                cost_cell = ws.cell(row=row_idx, column=4, value=int(round(row_data['Custo'])))
                cost_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                cost_cell.border = border
                cost_cell.font = data_font
                cost_cell.alignment = Alignment(horizontal='right', vertical='center')
                
                # Margin
                margin_cell = ws.cell(row=row_idx, column=5, value=int(round(row_data['Margem'])))
                margin_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
                margin_cell.border = border
                margin_cell.font = data_font
                margin_cell.alignment = Alignment(horizontal='right', vertical='center')
                
                # GP%
                gp_value = row_data['GP%'] / 100 if row_data['GP%'] > 1 else row_data['GP%']
                gp_cell = ws.cell(row=row_idx, column=6, value=gp_value)
                gp_cell.number_format = '0.0%'
                gp_cell.border = border
                gp_cell.font = Font(size=10, name='Aptos Narrow', bold=True)
                gp_cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # Color code GP%
                if gp_value >= BUSINESS_RULES['good_margin_threshold']:
                    gp_cell.fill = PatternFill(start_color=self.COLORS['good'], end_color=self.COLORS['good'], fill_type="solid")
                elif gp_value <= BUSINESS_RULES['bad_margin_threshold']:
                    gp_cell.fill = PatternFill(start_color=self.COLORS['bad'], end_color=self.COLORS['bad'], fill_type="solid")
            
            # Add TOTAL row
            total_row = len(dealer_daily_sales) + 5
            
            total_label = ws.cell(row=total_row, column=1, value='TOTAL')
            total_label.border = border
            total_label.font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            total_label.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            total_label.alignment = Alignment(horizontal='center', vertical='center')
            
            empty = ws.cell(row=total_row, column=2, value='')
            empty.border = border
            empty.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            
            total_sales = dealer_daily_sales['Vendas'].sum()
            total_sales_cell = ws.cell(row=total_row, column=3, value=int(round(total_sales)))
            total_sales_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            total_sales_cell.border = border
            total_sales_cell.font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            total_sales_cell.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            total_sales_cell.alignment = Alignment(horizontal='right', vertical='center')
            
            total_cost = dealer_daily_sales['Custo'].sum()
            total_cost_cell = ws.cell(row=total_row, column=4, value=int(round(total_cost)))
            total_cost_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            total_cost_cell.border = border
            total_cost_cell.font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            total_cost_cell.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            total_cost_cell.alignment = Alignment(horizontal='right', vertical='center')
            
            total_margin = dealer_daily_sales['Margem'].sum()
            total_margin_cell = ws.cell(row=total_row, column=5, value=int(round(total_margin)))
            total_margin_cell.number_format = f'#,##0 "{CURRENCY_SETTINGS["symbol"]}"'
            total_margin_cell.border = border
            total_margin_cell.font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            total_margin_cell.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            total_margin_cell.alignment = Alignment(horizontal='right', vertical='center')
            
            avg_gp = (total_sales - total_cost) / total_sales if total_sales > 0 else 0
            avg_gp_cell = ws.cell(row=total_row, column=6, value=avg_gp)
            avg_gp_cell.number_format = '0.0%'
            avg_gp_cell.border = border
            avg_gp_cell.font = Font(size=11, name='Aptos Narrow', bold=True, color='FFFFFF')
            avg_gp_cell.fill = PatternFill(start_color=self.COLORS['header_bg'], end_color=self.COLORS['header_bg'], fill_type="solid")
            avg_gp_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            ws.row_dimensions[total_row].height = 25
            
            # Column widths
            ws.column_dimensions['A'].width = 12
            ws.column_dimensions['B'].width = 30
            ws.column_dimensions['C'].width = 20
            ws.column_dimensions['D'].width = 20
            ws.column_dimensions['E'].width = 20
            ws.column_dimensions['F'].width = 12
            
            # Footer
            self._add_footer(ws)
            
            self.logger.info("✓ Strategic Dealers Daily Sales worksheet formatted successfully")

        except Exception as e:
            self.logger.error(f"Error formatting dealer daily sales worksheet: {str(e)}")
            raise