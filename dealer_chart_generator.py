#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DEALER CHART GENERATOR - FIXED FOR LIST FORMAT
Creates a professional bar+line chart showing:
- Bars: Sales (Vendas) for each STRATEGIC dealer
- Line: GP% for each dealer
- Uses VERTICAL bars with mapped names for clarity
- HANDLES STRATEGIC_CLIENTS AS LIST OR DICT
"""

import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np
import os

def create_dealer_chart(dealer_data, output_path):
    """
    Create dealer sales chart with VERTICAL bars (Vendas) and line (GP%)
    Uses strategic dealers from config file
    
    Args:
        dealer_data: DataFrame with dealer daily sales
        output_path: Path to save the chart
        
    Returns:
        output_path if successful, None if failed
    """
    try:
        # Import config function to get mapped names
        try:
            from config import get_client_name, STRATEGIC_CLIENTS
        except ImportError:
            print("⚠ Warning: Could not import get_client_name or STRATEGIC_CLIENTS from config")
            get_client_name = lambda x: str(x)
            STRATEGIC_CLIENTS = None
        
        print(f"\n=== DEALER CHART DEBUG ===")
        print(f"Total dealers in data: {dealer_data['Client_Name'].nunique()}")
        
        # Check format of STRATEGIC_CLIENTS
        strategic_codes = set()
        strategic_names = set()
        
        if STRATEGIC_CLIENTS:
            if isinstance(STRATEGIC_CLIENTS, dict):
                # Dictionary format: {code: name}
                strategic_codes = set(STRATEGIC_CLIENTS.keys())
                strategic_names = set(STRATEGIC_CLIENTS.values())
                print(f"Strategic clients in config: {len(STRATEGIC_CLIENTS)} (dict format)")
            elif isinstance(STRATEGIC_CLIENTS, (list, tuple)):
                # List format: [code1, code2, ...]
                strategic_codes = set(STRATEGIC_CLIENTS)
                print(f"Strategic clients in config: {len(STRATEGIC_CLIENTS)} (list format)")
            else:
                print(f"⚠ Warning: STRATEGIC_CLIENTS has unexpected format: {type(STRATEGIC_CLIENTS)}")
                STRATEGIC_CLIENTS = None
        
        # Check if Client_Name column exists, might be different
        client_col = 'Client_Name' if 'Client_Name' in dealer_data.columns else 'Cliente'
        if client_col not in dealer_data.columns:
            # Try to find the right column
            possible_cols = [col for col in dealer_data.columns if 'client' in col.lower() or 'cliente' in col.lower()]
            if possible_cols:
                client_col = possible_cols[0]
            else:
                print(f"✗ Could not find client name column. Available columns: {dealer_data.columns.tolist()}")
                return None
        
        print(f"Using client column: {client_col}")
        print(f"Sample client names: {dealer_data[client_col].head(3).tolist()}")
        
        # Strategy 1: Try to filter using strategic client codes/names from config
        if STRATEGIC_CLIENTS and (strategic_codes or strategic_names):
            # Filter by code or mapped name
            strategic_mask = (
                dealer_data[client_col].astype(str).isin(strategic_codes) |
                dealer_data[client_col].astype(str).isin(strategic_names)
            )
            
            strategic_dealers = dealer_data[strategic_mask].copy()
            
            if len(strategic_dealers) > 0:
                print(f"✓ Found {len(strategic_dealers)} rows for strategic dealers")
                # Apply mapping if available
                try:
                    strategic_dealers['Display_Name'] = strategic_dealers[client_col].apply(get_client_name)
                except:
                    # If get_client_name fails, use the client column as-is
                    strategic_dealers['Display_Name'] = strategic_dealers[client_col]
            else:
                print("⚠ No strategic dealers found by code/name matching, using top 10 dealers")
                strategic_dealers = dealer_data.copy()
                strategic_dealers['Display_Name'] = strategic_dealers[client_col]
        else:
            print("⚠ No STRATEGIC_CLIENTS config found, using top 10 dealers by sales")
            strategic_dealers = dealer_data.copy()
            strategic_dealers['Display_Name'] = strategic_dealers[client_col]
        
        # Aggregate by display name
        dealer_summary = strategic_dealers.groupby('Display_Name').agg({
            'Vendas': 'sum',
            'Margem': 'sum'
        }).reset_index()
        
        print(f"Dealers to display: {dealer_summary['Display_Name'].tolist()}")
        
        if len(dealer_summary) == 0:
            print("✗ No dealers to display after grouping")
            return None
        
        # Calculate GP%
        dealer_summary['GP%'] = ((dealer_summary['Margem'] / dealer_summary['Vendas']) * 100).round(1)
        
        # Sort by sales (descending)
        dealer_summary = dealer_summary.sort_values('Vendas', ascending=False)
        
        # Limit to top 10 if too many
        if len(dealer_summary) > 10:
            print(f"⚠ Too many dealers ({len(dealer_summary)}), showing top 10")
            dealer_summary = dealer_summary.head(10)
        
        # Create figure
        fig, ax1 = plt.subplots(figsize=(10, 6))
            
        # Color palette (McKinsey style)
        bar_color = "#07B8EEFF"  # Blue for bars
        line_color = '#FF6B35'  # Orange for line
        
        x = np.arange(len(dealer_summary))
        dealers = dealer_summary['Display_Name'].tolist()
        vendas = dealer_summary['Vendas'].tolist()
        gp_percent = dealer_summary['GP%'].tolist()
        
        # Plot VERTICAL bars (Vendas)
        bars = ax1.bar(x, vendas, color=bar_color, alpha=0.85, width=0.6)
        ax1.set_ylabel('Vendas (Kz)', fontsize=11, fontweight='bold', color=bar_color)
        ax1.tick_params(axis='y', labelcolor=bar_color, labelsize=9)
        ax1.set_xlabel('Dealer', fontsize=11, fontweight='bold')
        
        # Format y-axis for sales (millions with European spacing)
        ax1.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x/1e6:.1f}M'.replace('.', ',')))
        
        # Create second y-axis for GP%
        ax2 = ax1.twinx()
        line = ax2.plot(x, gp_percent, color=line_color, marker='o', linewidth=2.5, 
                        markersize=7, label='GP%', zorder=5)
        ax2.set_ylabel('GP%', fontsize=11, fontweight='bold', color=line_color)
        ax2.tick_params(axis='y', labelcolor=line_color, labelsize=9)
        ax2.set_ylim(0, max(gp_percent) * 1.25 if gp_percent else 100)
        
        # Add value labels on bars
        for i, (bar, val) in enumerate(zip(bars, vendas)):
            height = bar.get_height()
            label_text = f'{val/1e6:.1f}M'.replace('.', ',')
            ax1.text(bar.get_x() + bar.get_width()/2., height,
                    label_text,
                    ha='center', va='bottom', fontsize=8, fontweight='bold')
        
        # Add value labels on line
        for i, (xval, yval) in enumerate(zip(x, gp_percent)):
            ax2.text(xval, yval + max(gp_percent)*0.06 if gp_percent else 0,
                    f'{yval:.1f}%'.replace('.', ','),
                    ha='center', va='bottom', fontsize=8, fontweight='bold',
                    color=line_color)
        
        # Set x-axis labels - VERTICAL rotation for clarity
        ax1.set_xticks(x)
        ax1.set_xticklabels(dealers, rotation=0, ha='center', fontsize=9)
        
        # Title
        plt.title('VENDAS POR DEALER ESTRATÉGICO', 
                 fontsize=13, fontweight='bold', pad=20)
        
        # Legend with better positioning
     # Legend on the right side (vertical layout)
        bar_patch = mpatches.Patch(color=bar_color, label='Vendas (Kz)')
        line_patch = mpatches.Patch(color=line_color, label='GP%')
        fig.legend(handles=[bar_patch, line_patch], loc='center left', 
          bbox_to_anchor=(1.02, 0.5), ncol=1, fontsize=10, frameon=True,
          facecolor='white', edgecolor='#cccccc')
        # Grid for better readability
        ax1.grid(axis='y', alpha=0.3, linestyle='--', linewidth=0.5)
        ax1.set_axisbelow(True)
        
        # Tight layout with extra bottom space for vertical labels
        plt.tight_layout(pad=1.5)
        plt.subplots_adjust(bottom=0.25)  # Extra space for vertical labels
        
        # Save with optimized settings for email
        plt.savefig(output_path, dpi=80, bbox_inches='tight', facecolor='white')
        plt.close()
        
        print(f"✓ Dealer chart created: {output_path}")
        print(f"  → {len(dealer_summary)} dealers displayed")
        print("=========================\n")
        return output_path
        
    except Exception as e:
        print(f"✗ Error creating dealer chart: {e}")
        import traceback
        traceback.print_exc()
        return None

# ============================================================================
# UPDATED VERSION - NOW HANDLES STRATEGIC_CLIENTS AS LIST OR DICT
# ============================================================================
# 
# This version works with BOTH formats:
#
# FORMAT 1: List (your current format)
# STRATEGIC_CLIENTS = [
#     'C004494', 'C000494', 'C000344', 'C038541'
# ]
#
# FORMAT 2: Dictionary (with names)
# STRATEGIC_CLIENTS = {
#     'C004494': 'MEGAUTO',
#     'C000494': 'AJEFS',
#     'C000344': 'LOGOS EQUIPEMENT',
#     'C038541': 'MONTE CAR',
# }
#
# The chart will automatically detect which format you're using!
# ============================================================================