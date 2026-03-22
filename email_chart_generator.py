#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Email Chart Generator for Sales Report
Creates professional McKinsey-style charts for email embedding with PV NAME MAPPING
UPDATED: Now uses existing PV_BRANCH_MAPPING from config.py
"""

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import pandas as pd
import numpy as np
from datetime import datetime
import os

# Import PV name mapping from config
try:
    from config import PV_BRANCH_MAPPING, get_branch_name
    PV_MAPPING_AVAILABLE = True
    print("✓ PV_BRANCH_MAPPING imported from config.py")
except ImportError:
    PV_BRANCH_MAPPING = {}
    PV_MAPPING_AVAILABLE = False
    print("⚠️ Warning: PV_BRANCH_MAPPING not found in config.py - using PV numbers")
    
    def get_branch_name(pv_code):
        """Fallback function if config import fails"""
        return pv_code

class EmailChartGenerator:
    """Generate professional charts for email reports with PV name mapping"""
    
    def __init__(self, temp_image_dir):
        self.temp_image_dir = temp_image_dir
        os.makedirs(temp_image_dir, exist_ok=True)
        
        # McKinsey color palette
        self.colors = {
            'primary': '#0047AB',      # Deep blue
            'secondary': '#FF6B35',    # Orange
            'accent': '#2ECC71',       # Green
            'neutral': '#95A5A6'       # Gray
        }
    
    def map_pv_name(self, pv_code):
        """
        Map PV code to branch name using config.PV_BRANCH_MAPPING
        Handles codes with or without 'PV' prefix
        Examples: '20' → 'SEDE', 'PV20' → 'SEDE', '60' → 'Morro Bento'
        """
        if not PV_MAPPING_AVAILABLE:
            return f"PV {pv_code}"
        
        # Convert to string and strip
        pv_str = str(pv_code).strip()
        
        # Try with PV prefix first (matches your config format: 'PV20', 'PV60')
        if not pv_str.startswith('PV'):
            pv_with_prefix = 'PV' + pv_str
        else:
            pv_with_prefix = pv_str
        
        # Use the get_branch_name function from config
        branch_name = get_branch_name(pv_with_prefix)
        
        # If it returns the same code (not found), return formatted version
        if branch_name == pv_with_prefix:
            return f"PV {pv_str.replace('PV', '')}"
        
        return branch_name
    
    def create_all_email_charts(self, vendas_pv, vendas_marca, sales_col):
        """Create all professional charts for email"""
        chart_paths = []
        
        if vendas_pv is not None and len(vendas_pv) > 0:
            pv_chart = self.create_pv_sales_chart(vendas_pv, sales_col)
            if pv_chart:
                chart_paths.append(pv_chart)
        
        if vendas_marca is not None and len(vendas_marca) > 0:
            marca_chart = self.create_marca_sales_chart(vendas_marca, sales_col)
            if marca_chart:
                chart_paths.append(marca_chart)
        
        return chart_paths
    
    def create_pv_sales_chart(self, vendas_pv, sales_col):
        """
        Create PV sales chart with MAPPED NAMES (SEDE, Morro Bento, etc.)
        Dual axis: Bars for sales, Line for GP%
        """
        try:
            print("\n" + "="*70)
            print("CREATING PV SALES CHART WITH NAME MAPPING")
            print("="*70)
            
            # Prepare data
            df = vendas_pv.copy()
            
            # Map PV codes to names
            print(f"Original PV codes: {df['PV'].tolist()}")
            df['PV_Name'] = df['PV'].apply(self.map_pv_name)
            print(f"Mapped PV names: {df['PV_Name'].tolist()}")
            
            # Sort by sales
            df = df.sort_values(sales_col, ascending=False)
            
            # Create figure
            fig, ax1 = plt.subplots(figsize=(12, 6))
            
            x = np.arange(len(df))
            pv_names = df['PV_Name'].tolist()
            vendas = df[sales_col].tolist()
            gp_percent = df['Margem GP%'].tolist()
            
            # Plot bars (Sales)
            bars = ax1.bar(x, vendas, color=self.colors['primary'], alpha=0.85, width=0.6)
            ax1.set_ylabel('Vendas (Kz)', fontsize=11, fontweight='bold', 
                          color=self.colors['primary'])
            ax1.tick_params(axis='y', labelcolor=self.colors['primary'], labelsize=9)
            
            # Format y-axis
            ax1.yaxis.set_major_formatter(
                plt.FuncFormatter(lambda x, p: f'{x/1e6:.1f}M'.replace('.', ','))
            )
            
            # Second axis for GP%
            ax2 = ax1.twinx()
            line = ax2.plot(x, gp_percent, color=self.colors['secondary'], 
                           marker='o', linewidth=2.5, markersize=6, zorder=5)
            ax2.set_ylabel('GP%', fontsize=11, fontweight='bold', 
                          color=self.colors['secondary'])
            ax2.tick_params(axis='y', labelcolor=self.colors['secondary'], labelsize=9)
            
            # Set GP% limits with padding
            if gp_percent:
                max_gp = max(gp_percent)
                min_gp = min(gp_percent)
                padding = (max_gp - min_gp) * 0.2 if max_gp > min_gp else 10
                ax2.set_ylim(max(0, min_gp - padding), max_gp + padding)
            
            # Add value labels on bars
            for bar, val in zip(bars, vendas):
                height = bar.get_height()
                label = f'{val/1e6:.1f}M'.replace('.', ',')
                ax1.text(bar.get_x() + bar.get_width()/2., height,
                        label, ha='center', va='bottom', fontsize=8, fontweight='bold')
            
            # Add value labels on line
            for i, (xval, yval) in enumerate(zip(x, gp_percent)):
                ax2.text(xval, yval, f'{yval:.0f}%',
                        ha='center', va='bottom', fontsize=8, fontweight='bold',
                        color=self.colors['secondary'])
            
            # Set x-axis with MAPPED NAMES
            ax1.set_xticks(x)
            ax1.set_xticklabels(pv_names, rotation=45, ha='right', fontsize=10, fontweight='bold')
            
            # Title
            plt.title('VENDAS E GP% POR PONTO DE VENDA', 
                     fontsize=13, fontweight='bold', pad=20)
            
            # Legend
            bar_patch = mpatches.Patch(color=self.colors['primary'], label='Vendas (Kz)')
            line_patch = mpatches.Patch(color=self.colors['secondary'], label='GP%')
            fig.legend(handles=[bar_patch, line_patch], loc='upper right',
                      bbox_to_anchor=(0.98, 0.98), ncol=1, fontsize=10, frameon=True,
                      facecolor='white', edgecolor='#cccccc')
            
            # Grid
            ax1.grid(axis='y', alpha=0.3, linestyle='--', linewidth=0.5)
            ax1.set_axisbelow(True)
            
            # Tight layout
            plt.tight_layout()
            
            # Save
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f'pv_sales_chart_{timestamp}.png'
            filepath = os.path.join(self.temp_image_dir, filename)
            plt.savefig(filepath, dpi=80, bbox_inches='tight', facecolor='white')
            plt.close()
            
            print(f"✓ PV chart created with mapped names: {filepath}")
            print(f"  PV names shown: {', '.join(pv_names)}")
            print("="*70 + "\n")
            
            return filepath
            
        except Exception as e:
            print(f"✗ Error creating PV chart: {e}")
            import traceback
            traceback.print_exc()
            return None
    
    def create_marca_sales_chart(self, vendas_marca, sales_col):
        """
        Create brand (Marca) sales chart
        Dual axis: Bars for sales, Line for GP%
        """
        try:
            print("\n" + "="*70)
            print("CREATING MARCA SALES CHART")
            print("="*70)
            
            # Prepare data
            df = vendas_marca.copy()
            df = df.sort_values(sales_col, ascending=False)
            
            # Create figure
            fig, ax1 = plt.subplots(figsize=(12, 6))
            
            x = np.arange(len(df))
            marcas = df['Marca'].tolist()
            vendas = df[sales_col].tolist()
            gp_percent = df['Margem GP%'].tolist()
            
            # Plot bars (Sales)
            bars = ax1.bar(x, vendas, color=self.colors['accent'], alpha=0.85, width=0.6)
            ax1.set_ylabel('Vendas (Kz)', fontsize=11, fontweight='bold', 
                          color=self.colors['accent'])
            ax1.tick_params(axis='y', labelcolor=self.colors['accent'], labelsize=9)
            
            # Format y-axis
            ax1.yaxis.set_major_formatter(
                plt.FuncFormatter(lambda x, p: f'{x/1e6:.1f}M'.replace('.', ','))
            )
            
            # Second axis for GP%
            ax2 = ax1.twinx()
            line = ax2.plot(x, gp_percent, color=self.colors['secondary'], 
                           marker='o', linewidth=2.5, markersize=6, zorder=5)
            ax2.set_ylabel('GP%', fontsize=11, fontweight='bold', 
                          color=self.colors['secondary'])
            ax2.tick_params(axis='y', labelcolor=self.colors['secondary'], labelsize=9)
            
            # Set GP% limits with padding
            if gp_percent:
                max_gp = max(gp_percent)
                min_gp = min(gp_percent)
                padding = (max_gp - min_gp) * 0.2 if max_gp > min_gp else 10
                ax2.set_ylim(max(0, min_gp - padding), max_gp + padding)
            
            # Add value labels on bars
            for bar, val in zip(bars, vendas):
                height = bar.get_height()
                label = f'{val/1e6:.1f}M'.replace('.', ',')
                ax1.text(bar.get_x() + bar.get_width()/2., height,
                        label, ha='center', va='bottom', fontsize=8, fontweight='bold')
            
            # Add value labels on line
            for i, (xval, yval) in enumerate(zip(x, gp_percent)):
                ax2.text(xval, yval, f'{yval:.0f}%',
                        ha='center', va='bottom', fontsize=8, fontweight='bold',
                        color=self.colors['secondary'])
            
            # Set x-axis
            ax1.set_xticks(x)
            ax1.set_xticklabels(marcas, rotation=0, ha='center', fontsize=11, fontweight='bold')
            
            # Title
            plt.title('VENDAS E GP% POR MARCA', 
                     fontsize=13, fontweight='bold', pad=20)
            
            # Legend
            bar_patch = mpatches.Patch(color=self.colors['accent'], label='Vendas (Kz)')
            line_patch = mpatches.Patch(color=self.colors['secondary'], label='GP%')
            fig.legend(handles=[bar_patch, line_patch], loc='upper right',
                      bbox_to_anchor=(0.98, 0.98), ncol=1, fontsize=10, frameon=True,
                      facecolor='white', edgecolor='#cccccc')
            
            # Grid
            ax1.grid(axis='y', alpha=0.3, linestyle='--', linewidth=0.5)
            ax1.set_axisbelow(True)
            
            # Tight layout
            plt.tight_layout()
            
            # Save
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f'marca_sales_chart_{timestamp}.png'
            filepath = os.path.join(self.temp_image_dir, filename)
            plt.savefig(filepath, dpi=80, bbox_inches='tight', facecolor='white')
            plt.close()
            
            print(f"✓ Marca chart created: {filepath}")
            print(f"  Brands shown: {', '.join(marcas)}")
            print("="*70 + "\n")
            
            return filepath
            
        except Exception as e:
            print(f"✗ Error creating Marca chart: {e}")
            import traceback
            traceback.print_exc()
            return None