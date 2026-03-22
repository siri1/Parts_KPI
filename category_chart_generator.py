#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CATEGORY CHART GENERATOR - ALL CATEGORIES VERSION
Creates a professional bar+line chart showing:
- Bars: Sales (Vendas) for EACH category (A, B, C, D, E, F, G, etc.)
- Line: GP% for each category
- Shows ALL categories, sorted alphabetically
"""

import matplotlib.pyplot as plt#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CATEGORY CHART GENERATOR - ALL CATEGORIES VERSION
Creates a professional bar+line chart showing:
- Bars: Sales (Vendas) for EACH category (A, B, C, D, E, F, G, etc.)
- Line: GP% for each category
- Shows ALL categories, sorted alphabetically
"""

import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np
import os

def create_category_chart(category_summary, output_path):
    """
    Create category sales chart with ALL categories (A, B, C, D, E, F, G, etc.)
    
    Args:
        category_summary: DataFrame with category summary (Categoria, Vendas, Margem, GP%)
        output_path: Path to save the chart
        
    Returns:
        output_path if successful, None if failed
    """
    try:
        print(f"\n=== CATEGORY CHART GENERATION ===")
        
        if category_summary is None or len(category_summary) == 0:
            print("✗ No category data to chart")
            return None
        
        # Sort alphabetically by category (A, B, C, D, E, F, G, etc.)
        category_summary_sorted = category_summary.sort_values('Categoria').copy()
        
        print(f"Categories to display: {len(category_summary_sorted)} (ALL)")
        print(f"Categories: {category_summary_sorted['Categoria'].tolist()}")
        
        # Determine figure width based on number of categories
        num_categories = len(category_summary_sorted)
        if num_categories <= 10:
            fig_width = 12
        elif num_categories <= 15:
            fig_width = 14
        else:
            fig_width = 16
        
        # Create figure
        fig, ax1 = plt.subplots(figsize=(fig_width, 6))
        
        # Color palette (McKinsey style)
        bar_color = "#0047AB"  # Deep blue for bars
        line_color = '#FF6B35'  # Orange for line
        
        x = np.arange(len(category_summary_sorted))
        categories = category_summary_sorted['Categoria'].tolist()
        vendas = category_summary_sorted['Vendas'].tolist()
        gp_percent = category_summary_sorted['GP%'].tolist()
        
        # Plot VERTICAL bars (Vendas)
        bars = ax1.bar(x, vendas, color=bar_color, alpha=0.85, width=0.7)
        ax1.set_ylabel('Vendas (Kz)', fontsize=11, fontweight='bold', color=bar_color)
        ax1.tick_params(axis='y', labelcolor=bar_color, labelsize=9)
        ax1.set_xlabel('Categoria', fontsize=11, fontweight='bold')
        
        # Format y-axis for sales (millions with European spacing)
        ax1.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x/1e6:.1f}M'.replace('.', ',')))
        
        # Create second y-axis for GP%
        ax2 = ax1.twinx()
        line = ax2.plot(x, gp_percent, color=line_color, marker='o', linewidth=2.5, 
                        markersize=6, label='GP%', zorder=5)
        ax2.set_ylabel('GP%', fontsize=11, fontweight='bold', color=line_color)
        ax2.tick_params(axis='y', labelcolor=line_color, labelsize=9)
        
        # Set GP% limits
        if gp_percent:
            max_gp = max(gp_percent)
            min_gp = min(gp_percent)
            # Add padding to y-axis
            padding = (max_gp - min_gp) * 0.2 if max_gp > min_gp else 10
            ax2.set_ylim(max(0, min_gp - padding), max_gp + padding)
        else:
            ax2.set_ylim(0, 100)
        
        # Add value labels on bars
        for i, (bar, val) in enumerate(zip(bars, vendas)):
            height = bar.get_height()
            label_text = f'{val/1e6:.1f}M'.replace('.', ',')
            ax1.text(bar.get_x() + bar.get_width()/2., height,
                    label_text,
                    ha='center', va='bottom', fontsize=7, fontweight='bold',
                    rotation=0 if num_categories <= 12 else 90)
        
        # Add value labels on line
        if gp_percent:
            for i, (xval, yval) in enumerate(zip(x, gp_percent)):
                ax2.text(xval, yval,
                        f'{yval:.1f}%'.replace('.', ','),
                        ha='center', va='bottom', fontsize=7, fontweight='bold',
                        color=line_color)
        
        # Set x-axis labels - Category codes (A, B, C, D, E, F, G, etc.)
        ax1.set_xticks(x)
        ax1.set_xticklabels(categories, rotation=0, ha='center', fontsize=10, fontweight='bold')
        
        # Title
        plt.title('VENDAS POR CATEGORIA', 
                 fontsize=13, fontweight='bold', pad=20)
        
        # Legend on the RIGHT SIDE
        bar_patch = mpatches.Patch(color=bar_color, label='Vendas (Kz)')
        line_patch = mpatches.Patch(color=line_color, label='GP%')
        fig.legend(handles=[bar_patch, line_patch], loc='center left', 
                  bbox_to_anchor=(1.02, 0.5), ncol=1, fontsize=10, frameon=True,
                  facecolor='white', edgecolor='#cccccc')
        
        # Grid for better readability
        ax1.grid(axis='y', alpha=0.3, linestyle='--', linewidth=0.5)
        ax1.set_axisbelow(True)
        
        # Tight layout
        plt.tight_layout(pad=1.5)
        plt.subplots_adjust(right=0.90)  # Space for right legend
        
        # Save with optimized settings for email
        plt.savefig(output_path, dpi=80, bbox_inches='tight', facecolor='white')
        plt.close()
        
        print(f"✓ Category chart created: {output_path}")
        print(f"  → {len(category_summary_sorted)} categories displayed (ALL)")
        print(f"  → Categories: {', '.join(categories)}")
        print("==================================\n")
        return output_path
        
    except Exception as e:
        print(f"✗ Error creating category chart: {e}")
        import traceback
        traceback.print_exc()
        return None

# ============================================================================
# UPDATED VERSION - ALL CATEGORIES (A, B, C, D, E, F, G, etc.)
# ============================================================================
# 
# Changes from previous version:
# • Shows ALL categories (not top 10)
# • Sorts alphabetically (A, B, C, D, E, F, G, etc.)
# • Optimized for single-letter category codes
# • No truncation or filtering
# • Dynamic figure width based on number of categories
# • Cleaner labels for letter codes
# 
# ============================================================================
import matplotlib.patches as mpatches
import numpy as np
import os

def create_category_chart(category_summary, output_path):
    """
    Create category sales chart with ALL categories (A, B, C, D, E, F, G, etc.)
    
    Args:
        category_summary: DataFrame with category summary (Categoria, Vendas, Margem, GP%)
        output_path: Path to save the chart
        
    Returns:
        output_path if successful, None if failed
    """
    try:
        print(f"\n=== CATEGORY CHART GENERATION ===")
        
        if category_summary is None or len(category_summary) == 0:
            print("✗ No category data to chart")
            return None
        
        # Sort alphabetically by category (A, B, C, D, E, F, G, etc.)
        category_summary_sorted = category_summary.sort_values('Categoria').copy()
        
        print(f"Categories to display: {len(category_summary_sorted)} (ALL)")
        print(f"Categories: {category_summary_sorted['Categoria'].tolist()}")
        
        # Determine figure width based on number of categories
        num_categories = len(category_summary_sorted)
        if num_categories <= 10:
            fig_width = 12
        elif num_categories <= 15:
            fig_width = 14
        else:
            fig_width = 16
        
        # Create figure
        fig, ax1 = plt.subplots(figsize=(fig_width, 6))
        
        # Color palette (McKinsey style)
        bar_color = "#0047AB"  # Deep blue for bars
        line_color = '#FF6B35'  # Orange for line
        
        x = np.arange(len(category_summary_sorted))
        categories = category_summary_sorted['Categoria'].tolist()
        vendas = category_summary_sorted['Vendas'].tolist()
        gp_percent = category_summary_sorted['GP%'].tolist()
        
        # Plot VERTICAL bars (Vendas)
        bars = ax1.bar(x, vendas, color=bar_color, alpha=0.85, width=0.7)
        ax1.set_ylabel('Vendas (Kz)', fontsize=11, fontweight='bold', color=bar_color)
        ax1.tick_params(axis='y', labelcolor=bar_color, labelsize=9)
        ax1.set_xlabel('Categoria', fontsize=11, fontweight='bold')
        
        # Format y-axis for sales (millions with European spacing)
        ax1.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x/1e6:.1f}M'.replace('.', ',')))
        
        # Create second y-axis for GP%
        ax2 = ax1.twinx()
        line = ax2.plot(x, gp_percent, color=line_color, marker='o', linewidth=2.5, 
                        markersize=6, label='GP%', zorder=5)
        ax2.set_ylabel('GP%', fontsize=11, fontweight='bold', color=line_color)
        ax2.tick_params(axis='y', labelcolor=line_color, labelsize=9)
        
        # Set GP% limits
        if gp_percent:
            max_gp = max(gp_percent)
            min_gp = min(gp_percent)
            # Add padding to y-axis
            padding = (max_gp - min_gp) * 0.2 if max_gp > min_gp else 10
            ax2.set_ylim(max(0, min_gp - padding), max_gp + padding)
        else:
            ax2.set_ylim(0, 100)
        
        # Add value labels on bars
        for i, (bar, val) in enumerate(zip(bars, vendas)):
            height = bar.get_height()
            label_text = f'{val/1e6:.1f}M'.replace('.', ',')
            ax1.text(bar.get_x() + bar.get_width()/2., height,
                    label_text,
                    ha='center', va='bottom', fontsize=7, fontweight='bold',
                    rotation=0 if num_categories <= 12 else 90)
        
        # Add value labels on line
        if gp_percent:
            for i, (xval, yval) in enumerate(zip(x, gp_percent)):
                ax2.text(xval, yval,
                        f'{yval:.1f}%'.replace('.', ','),
                        ha='center', va='bottom', fontsize=7, fontweight='bold',
                        color=line_color)
        
        # Set x-axis labels - Category codes (A, B, C, D, E, F, G, etc.)
        ax1.set_xticks(x)
        ax1.set_xticklabels(categories, rotation=0, ha='center', fontsize=10, fontweight='bold')
        
        # Title
        plt.title('VENDAS POR CATEGORIA', 
                 fontsize=13, fontweight='bold', pad=20)
        
        # Legend on the RIGHT SIDE
        bar_patch = mpatches.Patch(color=bar_color, label='Vendas (Kz)')
        line_patch = mpatches.Patch(color=line_color, label='GP%')
        fig.legend(handles=[bar_patch, line_patch], loc='center left', 
                  bbox_to_anchor=(1.02, 0.5), ncol=1, fontsize=10, frameon=True,
                  facecolor='white', edgecolor='#cccccc')
        
        # Grid for better readability
        ax1.grid(axis='y', alpha=0.3, linestyle='--', linewidth=0.5)
        ax1.set_axisbelow(True)
        
        # Tight layout
        plt.tight_layout(pad=1.5)
        plt.subplots_adjust(right=0.90)  # Space for right legend
        
        # Save with optimized settings for email
        plt.savefig(output_path, dpi=80, bbox_inches='tight', facecolor='white')
        plt.close()
        
        print(f"✓ Category chart created: {output_path}")
        print(f"  → {len(category_summary_sorted)} categories displayed (ALL)")
        print(f"  → Categories: {', '.join(categories)}")
        print("==================================\n")
        return output_path
        
    except Exception as e:
        print(f"✗ Error creating category chart: {e}")
        import traceback
        traceback.print_exc()
        return None

# ============================================================================
# UPDATED VERSION - ALL CATEGORIES (A, B, C, D, E, F, G, etc.)
# ============================================================================
# 
# Changes from previous version:
# • Shows ALL categories (not top 10)
# • Sorts alphabetically (A, B, C, D, E, F, G, etc.)
# • Optimized for single-letter category codes
# • No truncation or filtering
# • Dynamic figure width based on number of categories
# • Cleaner labels for letter codes
# 
# ============================================================================
