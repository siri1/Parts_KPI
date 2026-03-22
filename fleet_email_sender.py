#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Fleet Email Sender
Sends a dedicated second email with fleet customer sales analytics:
  • Fleet sales by date
  • Fleet daily sales by brand
  • Top 10 fleet customers (McKinsey chart embedded in body)
"""

import os
import logging
import smtplib
import pandas as pd
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage

from config import EMAIL_SETTINGS, BRAND_MAPPING, CURRENCY_SETTINGS, FILE_PATHS

FLEET_CSV = os.path.join(os.path.dirname(__file__), 'Clientes_Frotistas.csv')


# ── Data helpers ──────────────────────────────────────────────────────────────

def load_fleet_map():
    """
    Load Clientes_Frotistas.csv → {account_code: company_name}.
    File uses semicolon delimiter; columns: Item;Employee;Empresa;Account #
    """
    try:
        df = pd.read_csv(FLEET_CSV, sep=';', encoding='utf-8-sig',
                         dtype=str, on_bad_lines='skip')
        df.columns = [c.strip() for c in df.columns]
        # Drop rows missing account
        df = df.dropna(subset=['Account #'])
        df['Account #'] = df['Account #'].str.strip()
        df['Empresa'] = df['Empresa'].fillna('').str.strip()
        fleet_map = dict(zip(df['Account #'], df['Empresa']))
        print(f"✓ Fleet map loaded: {len(fleet_map)} accounts from {FLEET_CSV}")
        return fleet_map
    except Exception as e:
        print(f"✗ Could not load fleet CSV: {e}")
        return {}


def filter_fleet_sales(df_vendas, fleet_map):
    """Return rows of df_vendas whose 'Cliente' is in the fleet map."""
    if not fleet_map:
        return pd.DataFrame()
    fleet_codes = set(fleet_map.keys())
    df_fleet = df_vendas[df_vendas['Cliente'].isin(fleet_codes)].copy()
    print(f"✓ Fleet sales filtered: {len(df_fleet)} rows "
          f"({df_fleet['Cliente'].nunique()} unique accounts)")
    return df_fleet


# ── HTML helpers ──────────────────────────────────────────────────────────────

def _fmt_kz(value):
    if isinstance(value, (int, float)):
        return f"{int(round(value)):,} {CURRENCY_SETTINGS['symbol']}".replace(',', ' ')
    return str(value)


def _fmt_pct(value):
    if isinstance(value, (int, float)):
        return f"{value:.1f}%"
    return str(value)


def _fmt_compact(value):
    """Return M/K compact string for summary cards."""
    try:
        v = float(value)
    except (TypeError, ValueError):
        return str(value)
    if v >= 1_000_000:
        return f"{v/1_000_000:.1f}M Kz"
    if v >= 1_000:
        return f"{v/1_000:.0f}K Kz"
    return f"{v:.0f} Kz"


def _build_kpi_cards(df_fleet, fleet_map):
    """Build HTML KPI summary cards."""
    total_sales = df_fleet['P.Liq Total'].sum()
    total_accounts = df_fleet['Cliente'].nunique()
    last_date = ""

    date_col = 'Dt moviment' if 'Dt moviment' in df_fleet.columns else 'Data'
    try:
        last_dt = df_fleet[date_col].max()
        if pd.notna(last_dt):
            last_date = pd.to_datetime(last_dt).strftime('%d/%m/%Y')
    except Exception:
        pass

    gp_pct = 0.0
    if 'Custo Total' in df_fleet.columns:
        cost = df_fleet['Custo Total'].sum()
        if total_sales > 0:
            gp_pct = (total_sales - cost) / total_sales * 100

    card_style = (
        "display:inline-block; min-width:180px; padding:16px 22px; "
        "margin:8px; background:#002060; color:#FFFFFF; "
        "border-radius:6px; text-align:center; vertical-align:top;"
    )
    label_style = "font-size:11px; color:#A8C4E0; text-transform:uppercase; letter-spacing:1px;"
    value_style = "font-size:22px; font-weight:bold; margin-top:6px;"

    return f"""
<div style="margin:20px 0;">
  <div style="{card_style}">
    <div style="{label_style}">MTD Fleet Revenue</div>
    <div style="{value_style}">{_fmt_compact(total_sales)}</div>
  </div>
  <div style="{card_style}">
    <div style="{label_style}">Active Fleet Accounts</div>
    <div style="{value_style}">{total_accounts}</div>
  </div>
  <div style="{card_style}">
    <div style="{label_style}">Gross Margin</div>
    <div style="{value_style}">{_fmt_pct(gp_pct)}</div>
  </div>
  <div style="{card_style}">
    <div style="{label_style}">Last Transaction</div>
    <div style="{value_style}">{last_date}</div>
  </div>
</div>
"""


def _build_top10_table(df_fleet, fleet_map):
    """Build an HTML table for the top 10 fleet customers."""
    df = df_fleet.copy()
    df['Company'] = df['Cliente'].map(fleet_map).fillna(df['Cliente'])

    agg = df.groupby('Company').agg(
        Sales=('P.Liq Total', 'sum'),
        Txns=('P.Liq Total', 'count'),
    )
    if 'Custo Total' in df.columns:
        cost_agg = df.groupby('Company')['Custo Total'].sum()
        agg['Cost'] = cost_agg
        agg['GP%'] = ((agg['Sales'] - agg['Cost']) / agg['Sales'] * 100).fillna(0)
    else:
        agg['GP%'] = 0.0

    agg = agg.sort_values('Sales', ascending=False).head(10).reset_index()

    medals = ['🥇', '🥈', '🥉']
    rows_html = ''
    for i, row in agg.iterrows():
        rank = i + 1
        medal = medals[i] if i < 3 else f'{rank}.'
        bg = '#FFF9E6' if rank == 1 else ('#F5F5F5' if rank % 2 == 0 else '#FFFFFF')
        rows_html += f"""
        <tr style="background:{bg};">
            <td style="text-align:center;font-weight:bold;">{medal}</td>
            <td><strong>{row['Company']}</strong></td>
            <td style="text-align:right;">{_fmt_kz(row['Sales'])}</td>
            <td style="text-align:center;">{_fmt_pct(row['GP%'])}</td>
            <td style="text-align:center;">{int(row['Txns'])}</td>
        </tr>"""

    return f"""
<h3 style="color:#002060;border-bottom:2px solid #002060;padding-bottom:5px;">
  Top 10 Fleet Customers — Month-to-Date
</h3>
<table style="border-collapse:collapse;width:100%;margin-bottom:20px;
              box-shadow:0 2px 4px rgba(0,0,0,0.08);">
  <thead>
    <tr style="background:#002060;color:#FFFFFF;">
      <th style="padding:10px;text-align:center;">#</th>
      <th style="padding:10px;text-align:left;">Company</th>
      <th style="padding:10px;text-align:right;">Revenue (Kz)</th>
      <th style="padding:10px;text-align:center;">GP%</th>
      <th style="padding:10px;text-align:center;">Transactions</th>
    </tr>
  </thead>
  <tbody>{rows_html}
  </tbody>
</table>
"""


def _build_brand_table(df_fleet):
    """Build an HTML brand summary table for fleet."""
    try:
        df = df_fleet.copy()
        df['Brand'] = df['M'].astype(str).str.upper().map(
            lambda c: BRAND_MAPPING.get(c, 'Other').title()
        )
        agg = df.groupby('Brand').agg(Sales=('P.Liq Total', 'sum'))
        if 'Custo Total' in df.columns:
            cost = df.groupby('Brand')['Custo Total'].sum()
            agg['Cost'] = cost
            agg['GP%'] = ((agg['Sales'] - agg['Cost']) / agg['Sales'] * 100).fillna(0)
        else:
            agg['GP%'] = 0.0
        agg = agg.sort_values('Sales', ascending=False).reset_index()

        rows = ''
        for _, row in agg.iterrows():
            rows += f"""
        <tr>
          <td><strong>{row['Brand']}</strong></td>
          <td style="text-align:right;">{_fmt_kz(row['Sales'])}</td>
          <td style="text-align:center;">{_fmt_pct(row['GP%'])}</td>
        </tr>"""

        return f"""
<h3 style="color:#002060;border-bottom:2px solid #002060;padding-bottom:5px;margin-top:25px;">
  Fleet Revenue by Brand
</h3>
<table style="border-collapse:collapse;width:100%;margin-bottom:20px;
              box-shadow:0 2px 4px rgba(0,0,0,0.08);">
  <thead>
    <tr style="background:#002060;color:#FFFFFF;">
      <th style="padding:10px;text-align:left;">Brand</th>
      <th style="padding:10px;text-align:right;">Revenue (Kz)</th>
      <th style="padding:10px;text-align:center;">GP%</th>
    </tr>
  </thead>
  <tbody>{rows}
  </tbody>
</table>
"""
    except Exception as e:
        return f"<p><em>Brand table unavailable: {e}</em></p>"


def _embed_chart(cid, alt, caption=''):
    """Return HTML img block for an embedded chart."""
    cap_html = (f'<p style="font-size:11px;color:#888;font-style:italic;'
                f'margin-top:6px;">{caption}</p>') if caption else ''
    return f"""
<div style="background:#F8F9FA;padding:16px;border-radius:8px;margin:20px 0;">
  <img src="cid:{cid}" alt="{alt}"
       style="max-width:100%;height:auto;border:1px solid #DEE2E6;border-radius:4px;">
  {cap_html}
</div>
"""


def build_fleet_html(df_fleet, fleet_map, chart_paths):
    """Assemble the full fleet email HTML body."""
    now_str = datetime.now().strftime('%d/%m/%Y %H:%M')

    kpi_cards = _build_kpi_cards(df_fleet, fleet_map)
    top10_table = _build_top10_table(df_fleet, fleet_map)
    brand_table = _build_brand_table(df_fleet)

    # Chart sections — only include charts that were successfully generated
    daily_sales_section = ''
    if chart_paths.get('daily_sales') and os.path.exists(chart_paths['daily_sales']):
        cid = os.path.basename(chart_paths['daily_sales'])
        daily_sales_section = (
            '<h3 style="color:#002060;border-bottom:2px solid #002060;'
            'padding-bottom:5px;margin-top:25px;">Fleet Daily Sales</h3>'
            + _embed_chart(cid, 'Fleet Daily Sales',
                           'Total fleet revenue per day with moving-average trend line')
        )

    daily_brand_section = ''
    if chart_paths.get('daily_brand') and os.path.exists(chart_paths['daily_brand']):
        cid = os.path.basename(chart_paths['daily_brand'])
        daily_brand_section = (
            '<h3 style="color:#002060;border-bottom:2px solid #002060;'
            'padding-bottom:5px;margin-top:25px;">Fleet Daily Sales by Brand</h3>'
            + _embed_chart(cid, 'Fleet Daily Sales by Brand',
                           'Daily fleet revenue stacked by brand (Toyota / Hino / Pneus / Sinotruk)')
        )

    top10_chart_section = ''
    if chart_paths.get('top10_customers') and os.path.exists(chart_paths['top10_customers']):
        cid = os.path.basename(chart_paths['top10_customers'])
        top10_chart_section = (
            '<h3 style="color:#002060;border-bottom:2px solid #002060;'
            'padding-bottom:5px;margin-top:25px;">Top 10 Fleet Customers — Chart</h3>'
            + _embed_chart(cid, 'Top 10 Fleet Customers',
                           'Ranked by month-to-date revenue · bars show revenue · annotation shows GP%')
        )

    divider = '<div style="height:2px;background:linear-gradient(to right,#002060,#E8600A);margin:25px 0;"></div>'

    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body {{
    font-family: 'Aptos Narrow','Segoe UI',Tahoma,Geneva,Verdana,sans-serif;
    font-size:14px; color:#333333; line-height:1.6; max-width:900px; margin:auto;
  }}
  h2 {{ color:#002060; }}
  p  {{ margin-bottom:14px; }}
</style>
</head>
<body>

<p>Dear Team,</p>
<p>Please find below the <strong>Fleet Customer Sales Report</strong> generated on
<strong>{now_str}</strong>.</p>

{kpi_cards}

{divider}

{daily_sales_section}

{divider}

{daily_brand_section}

{divider}

{top10_chart_section}

{top10_table}

{divider}

{brand_table}

{divider}

<p><strong>Regards,</strong><br>
Automated Sales Reporting System — CFAO Angola Parts</p>

</body>
</html>
"""


# ── Sender ────────────────────────────────────────────────────────────────────

class FleetEmailSender:
    """Send the dedicated fleet customer email report."""

    def __init__(self, temp_image_dir=None):
        self.temp_image_dir = temp_image_dir or FILE_PATHS.get(
            'temp_image_directory',
            os.path.join('C:\\python', 'reports', 'temp_fleet')
        )
        self.logger = logging.getLogger(__name__)

    def send(self, df_vendas):
        """
        Main entry point.
        df_vendas: the full sales DataFrame (same one used by the main report).
        Returns True on success, False on failure.
        """
        if not EMAIL_SETTINGS.get('enable_email', True):
            self.logger.info("Email disabled — fleet email skipped")
            return True

        fleet_temp_dir = self.temp_image_dir
        os.makedirs(fleet_temp_dir, exist_ok=True)

        try:
            # 1. Load fleet account map
            fleet_map = load_fleet_map()
            if not fleet_map:
                self.logger.warning("Fleet map is empty — skipping fleet email")
                return False

            # 2. Filter sales to fleet accounts only
            df_fleet = filter_fleet_sales(df_vendas, fleet_map)
            if df_fleet.empty:
                self.logger.warning("No fleet sales found in current data — skipping fleet email")
                return False

            # 3. Generate charts
            print("\n" + "="*70)
            print("GENERATING FLEET CHARTS")
            print("="*70)

            from fleet_chart_generator import generate_all_fleet_charts
            chart_paths = generate_all_fleet_charts(df_fleet, fleet_map, fleet_temp_dir)
            generated = [k for k, v in chart_paths.items() if v]
            print(f"✓ Generated {len(generated)}/{len(chart_paths)} fleet charts: {generated}")
            print("="*70 + "\n")

            # 4. Build email
            subject = (
                f"Fleet Customer Sales Report — "
                f"{datetime.now().strftime('%d/%m/%Y')}"
            )
            html_body = build_fleet_html(df_fleet, fleet_map, chart_paths)

            msg = MIMEMultipart('related')
            msg['From']    = EMAIL_SETTINGS['sender_email']
            msg['To']      = ", ".join(EMAIL_SETTINGS['recipient_emails'])
            msg['Subject'] = subject

            alt_part = MIMEMultipart('alternative')
            alt_part.attach(MIMEText(html_body, 'html', 'utf-8'))
            msg.attach(alt_part)

            # Attach inline chart images
            for key, path in chart_paths.items():
                if path and os.path.exists(path):
                    with open(path, 'rb') as f:
                        img = MIMEImage(f.read())
                    cid = os.path.basename(path)
                    img.add_header('Content-ID', f'<{cid}>')
                    img.add_header('Content-Disposition', 'inline', filename=cid)
                    msg.attach(img)

            # 5. Send
            self.logger.info(
                f"Sending fleet email to "
                f"{', '.join(EMAIL_SETTINGS['recipient_emails'])} ..."
            )
            with smtplib.SMTP(
                EMAIL_SETTINGS['smtp_server'],
                EMAIL_SETTINGS['smtp_port'],
                timeout=30
            ) as server:
                if EMAIL_SETTINGS.get('sender_password'):
                    server.starttls()
                    server.login(
                        EMAIL_SETTINGS['sender_email'],
                        EMAIL_SETTINGS['sender_password']
                    )
                server.sendmail(
                    EMAIL_SETTINGS['sender_email'],
                    EMAIL_SETTINGS['recipient_emails'],
                    msg.as_string()
                )

            self.logger.info("✓ Fleet email sent successfully")
            return True

        except Exception as e:
            self.logger.error(f"Fleet email failed: {e}")
            import traceback; traceback.print_exc()
            return False
