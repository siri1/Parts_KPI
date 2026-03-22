#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Fleet Chart Generator
Creates McKinsey-style professional charts for fleet customer email report:
  1. Fleet daily sales over time (bar + trend line)
  2. Fleet daily sales by brand (stacked bars)
  3. Top 10 fleet customers by revenue (horizontal bar)
"""

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import matplotlib.patches as mpatches
import pandas as pd
import numpy as np
import os
from datetime import datetime


# ── McKinsey palette ──────────────────────────────────────────────────────────
MCKINSEY = {
    'navy':     '#002060',
    'blue':     '#0047AB',
    'orange':   '#E8600A',
    'teal':     '#00A693',
    'purple':   '#7B2D8B',
    'gray':     '#4A4A4A',
    'light':    '#F2F2F2',
    'grid':     '#DDDDDD',
    'white':    '#FFFFFF',
}

BRAND_COLORS = {
    'Toyota':   '#0047AB',
    'Hino':     '#E8600A',
    'Pneus':    '#00A693',
    'Sinotruk': '#7B2D8B',
    'Outro':    '#95A5A6',
}

FONT = 'DejaVu Sans'


def _apply_mckinsey_spine(ax):
    """Remove chart junk, keep only bottom spine."""
    for spine in ax.spines.values():
        spine.set_visible(False)
    ax.spines['bottom'].set_visible(True)
    ax.spines['bottom'].set_color(MCKINSEY['grid'])
    ax.tick_params(axis='both', which='both', length=0)
    ax.yaxis.grid(True, color=MCKINSEY['grid'], linewidth=0.6, linestyle='--', alpha=0.7)
    ax.set_axisbelow(True)


def _fmt_kz(value, _=None):
    """Format axis labels as compact Kz values (M/K)."""
    if value >= 1_000_000:
        return f"{value/1_000_000:.1f}M"
    if value >= 1_000:
        return f"{value/1_000:.0f}K"
    return f"{value:.0f}"


def _fleet_brand(brand_str):
    """Normalise brand string to one of the known brands."""
    s = str(brand_str).strip().title()
    for k in BRAND_COLORS:
        if k.lower() == s.lower():
            return k
    return 'Outro'


# ── Chart 1: Fleet daily sales ────────────────────────────────────────────────
def create_fleet_daily_sales_chart(df_fleet, output_path):
    """
    Bar chart of total fleet sales per day with 7-day moving-average line.
    df_fleet must have columns: date_col (datetime), 'P.Liq Total'
    """
    try:
        date_col = 'Dt moviment' if 'Dt moviment' in df_fleet.columns else 'Data'
        df = df_fleet.copy()
        df[date_col] = pd.to_datetime(df[date_col], errors='coerce')
        df = df.dropna(subset=[date_col])

        daily = (
            df.groupby(date_col)['P.Liq Total']
            .sum()
            .sort_index()
            .reset_index()
        )
        daily.columns = ['Date', 'Sales']

        if len(daily) == 0:
            return None

        fig, ax = plt.subplots(figsize=(12, 5))
        fig.patch.set_facecolor(MCKINSEY['white'])
        ax.set_facecolor(MCKINSEY['white'])

        x = np.arange(len(daily))
        bars = ax.bar(x, daily['Sales'], color=MCKINSEY['blue'], width=0.65,
                      alpha=0.85, zorder=3)

        # 7-day MA line
        if len(daily) >= 3:
            window = min(7, len(daily))
            ma = daily['Sales'].rolling(window=window, center=True).mean()
            ax.plot(x, ma, color=MCKINSEY['orange'], linewidth=2.2,
                    linestyle='-', marker='o', markersize=4, zorder=4,
                    label=f'{window}-day avg')
            ax.legend(frameon=False, fontsize=10, labelcolor=MCKINSEY['gray'])

        # Value labels on bars
        max_val = daily['Sales'].max()
        for bar, val in zip(bars, daily['Sales']):
            if val > 0:
                ax.text(bar.get_x() + bar.get_width() / 2,
                        bar.get_height() + max_val * 0.012,
                        _fmt_kz(val), ha='center', va='bottom',
                        fontsize=7.5, color=MCKINSEY['gray'], fontweight='bold')

        # X-axis dates
        labels = [d.strftime('%d/%m') for d in daily['Date']]
        ax.set_xticks(x)
        ax.set_xticklabels(labels, rotation=45, ha='right',
                           fontsize=9, color=MCKINSEY['gray'])

        ax.yaxis.set_major_formatter(mticker.FuncFormatter(_fmt_kz))
        ax.tick_params(axis='y', labelsize=9, labelcolor=MCKINSEY['gray'])

        _apply_mckinsey_spine(ax)

        ax.set_title('Fleet Sales — Daily Revenue (Kz)',
                     fontsize=14, fontweight='bold', color=MCKINSEY['navy'],
                     pad=14, loc='left')
        ax.set_xlabel('Date', fontsize=10, color=MCKINSEY['gray'], labelpad=6)
        ax.set_ylabel('Revenue (Kz)', fontsize=10, color=MCKINSEY['gray'], labelpad=6)

        # Footer
        fig.text(0.99, 0.01,
                 f'Generated {datetime.now().strftime("%d/%m/%Y %H:%M")}',
                 ha='right', va='bottom', fontsize=7, color='#AAAAAA',
                 style='italic')

        plt.tight_layout()
        os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else '.', exist_ok=True)
        fig.savefig(output_path, dpi=150, bbox_inches='tight',
                    facecolor=MCKINSEY['white'])
        plt.close(fig)
        print(f"✓ Fleet daily sales chart saved: {output_path}")
        return output_path

    except Exception as e:
        print(f"✗ Error creating fleet daily chart: {e}")
        import traceback; traceback.print_exc()
        return None


# ── Chart 2: Fleet daily sales by brand ──────────────────────────────────────
def create_fleet_daily_brand_chart(df_fleet, output_path):
    """
    Stacked bar chart showing each day's fleet revenue split by brand.
    Requires column 'Brand' (mapped from 'M') in df_fleet.
    """
    try:
        from config import BRAND_MAPPING

        date_col = 'Dt moviment' if 'Dt moviment' in df_fleet.columns else 'Data'
        df = df_fleet.copy()
        df[date_col] = pd.to_datetime(df[date_col], errors='coerce')
        df = df.dropna(subset=[date_col])
        df['Brand'] = df['M'].astype(str).str.upper().map(
            lambda c: BRAND_MAPPING.get(c, 'Outro').title()
        )

        pivot = (
            df.groupby([date_col, 'Brand'])['P.Liq Total']
            .sum()
            .unstack(fill_value=0)
            .sort_index()
        )

        if pivot.empty:
            return None

        # Order brands by total, keep known brands first
        known_order = ['Toyota', 'Hino', 'Pneus', 'Sinotruk']
        cols = [c for c in known_order if c in pivot.columns] + \
               [c for c in pivot.columns if c not in known_order]
        pivot = pivot[cols]

        fig, ax = plt.subplots(figsize=(12, 5.5))
        fig.patch.set_facecolor(MCKINSEY['white'])
        ax.set_facecolor(MCKINSEY['white'])

        x = np.arange(len(pivot))
        bottom = np.zeros(len(pivot))
        bar_handles = []

        for brand in pivot.columns:
            color = BRAND_COLORS.get(brand, MCKINSEY['gray'])
            vals = pivot[brand].values
            bars = ax.bar(x, vals, bottom=bottom, color=color,
                          width=0.65, alpha=0.88, zorder=3, label=brand)
            bottom += vals
            bar_handles.append(mpatches.Patch(color=color, label=brand))

        labels = [d.strftime('%d/%m') for d in pivot.index]
        ax.set_xticks(x)
        ax.set_xticklabels(labels, rotation=45, ha='right',
                           fontsize=9, color=MCKINSEY['gray'])
        ax.yaxis.set_major_formatter(mticker.FuncFormatter(_fmt_kz))
        ax.tick_params(axis='y', labelsize=9, labelcolor=MCKINSEY['gray'])

        _apply_mckinsey_spine(ax)

        ax.legend(handles=bar_handles, frameon=False,
                  fontsize=9, loc='upper left', labelcolor=MCKINSEY['gray'])

        ax.set_title('Fleet Sales by Brand — Daily (Kz)',
                     fontsize=14, fontweight='bold', color=MCKINSEY['navy'],
                     pad=14, loc='left')
        ax.set_xlabel('Date', fontsize=10, color=MCKINSEY['gray'], labelpad=6)
        ax.set_ylabel('Revenue (Kz)', fontsize=10, color=MCKINSEY['gray'], labelpad=6)

        fig.text(0.99, 0.01,
                 f'Generated {datetime.now().strftime("%d/%m/%Y %H:%M")}',
                 ha='right', va='bottom', fontsize=7, color='#AAAAAA',
                 style='italic')

        plt.tight_layout()
        fig.savefig(output_path, dpi=150, bbox_inches='tight',
                    facecolor=MCKINSEY['white'])
        plt.close(fig)
        print(f"✓ Fleet daily brand chart saved: {output_path}")
        return output_path

    except Exception as e:
        print(f"✗ Error creating fleet brand chart: {e}")
        import traceback; traceback.print_exc()
        return None


# ── Chart 3: Top 10 fleet customers ──────────────────────────────────────────
def create_fleet_top10_customers_chart(df_fleet, fleet_map, output_path):
    """
    Horizontal McKinsey bar chart showing Top 10 fleet customers by total revenue.
    fleet_map: dict {account_code: company_name}
    """
    try:
        df = df_fleet.copy()

        # Map account codes to company names
        df['Company'] = df['Cliente'].map(fleet_map).fillna(df['Cliente'])

        top10 = (
            df.groupby('Company')['P.Liq Total']
            .sum()
            .sort_values(ascending=False)
            .head(10)
            .reset_index()
        )
        top10.columns = ['Company', 'Sales']

        if len(top10) == 0:
            return None

        # Reverse so largest is on top
        top10 = top10.iloc[::-1].reset_index(drop=True)

        # GP% per customer (for annotation)
        gp_map = {}
        if 'Custo Total' in df.columns:
            gp_df = df.groupby('Company').agg(
                Sales=('P.Liq Total', 'sum'),
                Cost=('Custo Total', 'sum')
            )
            gp_df['GP%'] = ((gp_df['Sales'] - gp_df['Cost']) / gp_df['Sales'] * 100).fillna(0)
            gp_map = gp_df['GP%'].to_dict()

        fig, ax = plt.subplots(figsize=(13, max(5, len(top10) * 0.72 + 1.5)))
        fig.patch.set_facecolor(MCKINSEY['white'])
        ax.set_facecolor(MCKINSEY['white'])

        y = np.arange(len(top10))
        max_val = top10['Sales'].max()

        # Color gradient: top bar is navy, rest are blue shading to lighter
        n = len(top10)
        palette = [
            (0 + (68 - 0) * i / max(n - 1, 1),
             32 + (111 - 32) * i / max(n - 1, 1),
             96 + (171 - 96) * i / max(n - 1, 1))
            for i in range(n)
        ]
        bar_colors = [
            (r / 255, g / 255, b / 255) for r, g, b in palette
        ]

        bars = ax.barh(y, top10['Sales'], color=bar_colors, height=0.62,
                       alpha=0.92, zorder=3)

        # Value labels
        for i, (bar, row) in enumerate(zip(bars, top10.itertuples())):
            val_str = f"  {_fmt_kz(row.Sales)} Kz"
            gp = gp_map.get(row.Company)
            if gp is not None:
                val_str += f"  |  GP: {gp:.1f}%"
            ax.text(bar.get_width() + max_val * 0.005,
                    bar.get_y() + bar.get_height() / 2,
                    val_str, va='center', ha='left',
                    fontsize=8.5, color=MCKINSEY['gray'], fontweight='bold')

        # Rank badge on bars
        for i, bar in enumerate(bars):
            rank = n - i  # 1 = top
            ax.text(max_val * 0.008,
                    bar.get_y() + bar.get_height() / 2,
                    f'#{rank}', va='center', ha='left',
                    fontsize=8, color='white', fontweight='bold')

        ax.set_yticks(y)
        ax.set_yticklabels(top10['Company'], fontsize=9.5, color=MCKINSEY['gray'])
        ax.xaxis.set_major_formatter(mticker.FuncFormatter(_fmt_kz))
        ax.tick_params(axis='x', labelsize=9, labelcolor=MCKINSEY['gray'])

        # Extend xlim to fit labels
        ax.set_xlim(0, max_val * 1.45)

        # Remove all spines except bottom
        for spine in ax.spines.values():
            spine.set_visible(False)
        ax.spines['bottom'].set_visible(True)
        ax.spines['bottom'].set_color(MCKINSEY['grid'])
        ax.tick_params(length=0)
        ax.xaxis.grid(True, color=MCKINSEY['grid'],
                      linewidth=0.6, linestyle='--', alpha=0.7)
        ax.set_axisbelow(True)

        ax.set_title('Top 10 Fleet Customers — Total Revenue (Kz)',
                     fontsize=14, fontweight='bold', color=MCKINSEY['navy'],
                     pad=14, loc='left')
        ax.set_xlabel('Revenue (Kz)', fontsize=10, color=MCKINSEY['gray'], labelpad=6)

        # Divider line under title
        ax.axhline(y=n - 0.5, color=MCKINSEY['navy'], linewidth=1.2, alpha=0.3)

        fig.text(0.99, 0.01,
                 f'Generated {datetime.now().strftime("%d/%m/%Y %H:%M")} · MTD Fleet Report',
                 ha='right', va='bottom', fontsize=7, color='#AAAAAA',
                 style='italic')

        plt.tight_layout()
        fig.savefig(output_path, dpi=150, bbox_inches='tight',
                    facecolor=MCKINSEY['white'])
        plt.close(fig)
        print(f"✓ Fleet top-10 chart saved: {output_path}")
        return output_path

    except Exception as e:
        print(f"✗ Error creating fleet top-10 chart: {e}")
        import traceback; traceback.print_exc()
        return None


# ── Convenience: generate all three charts ────────────────────────────────────
def generate_all_fleet_charts(df_fleet, fleet_map, temp_dir):
    """
    Generate all three fleet charts.  Returns dict with keys:
      'daily_sales', 'daily_brand', 'top10_customers'
    Values are file paths (or None on failure).
    """
    os.makedirs(temp_dir, exist_ok=True)
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')

    paths = {}

    paths['daily_sales'] = create_fleet_daily_sales_chart(
        df_fleet,
        os.path.join(temp_dir, f'fleet_daily_sales_{ts}.png')
    )
    paths['daily_brand'] = create_fleet_daily_brand_chart(
        df_fleet,
        os.path.join(temp_dir, f'fleet_daily_brand_{ts}.png')
    )
    paths['top10_customers'] = create_fleet_top10_customers_chart(
        df_fleet, fleet_map,
        os.path.join(temp_dir, f'fleet_top10_{ts}.png')
    )

    return paths
