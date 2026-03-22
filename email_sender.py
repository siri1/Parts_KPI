#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Email sending module for Sales Report Generator
UPDATED: Added client sales chart generation and embedding + Dealer chart support + SINOTRUK brand
"""

import os
import uuid
import logging
import shutil
import smtplib
import pandas as pd
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email.mime.image import MIMEImage
from email import encoders
from config import *

# Import client chart generator
try:
    from client_chart_generator import generate_client_sales_chart_horizontal, get_client_sales_summary
    CLIENT_CHART_AVAILABLE = True
except ImportError:
    CLIENT_CHART_AVAILABLE = False
    print("⚠️ Warning: client_chart_generator not available. Client charts will be skipped.")

class EmailSender:
    """Handle email report sending"""
    
    def __init__(self, temp_image_dir):
        self.temp_image_dir = temp_image_dir
        self.logger = logging.getLogger(__name__)

    def send_report(self, output_file, resumo_executivo, vendas_vendedor=None, pivot_pv_dt=None, chart_images=None, target_results=None, pv_brand_data=None, pivot_pv_brand=None, brand_target_results=None, df_vendas=None, dealer_chart=None):
        """Send the generated report via email with embedded charts and dealer chart"""
        if not EMAIL_SETTINGS['enable_email']:
            self.logger.info("Email sending disabled in configuration")
            self._cleanup_temp_files()
            return True

        try:
            self.logger.info(f"Attempting to send email to {', '.join(EMAIL_SETTINGS['recipient_emails'])} via {EMAIL_SETTINGS['smtp_server']}:{EMAIL_SETTINGS['smtp_port']}")
            
            # Always calculate vendedor data fresh
            try:
                print("\n" + "="*70)
                print("CALCULATING VENDEDOR DATA USING ANALYSIS ENGINE")
                print("="*70)
                
                from data_processor import DataProcessor
                from analysis_engine import AnalysisEngine
                
                processor = DataProcessor()
                result = processor.load_data()
                
                if isinstance(result, tuple):
                    df_vendas, df_users = result
                else:
                    df_vendas = processor.df_vendas
                    df_users = processor.df_users
                
                print(f"✓ Loaded {len(df_vendas)} sales records")
                
                sales_column = processor.get_sales_column()
                engine = AnalysisEngine(processor)
                vendas_vendedor = engine.analyze_by_salesperson()
                
                if sales_column in vendas_vendedor.columns and sales_column != 'P.Liq Total':
                    vendas_vendedor = vendas_vendedor.rename(columns={sales_column: 'P.Liq Total'})
                
                print(f"✓ Calculated {len(vendas_vendedor)} vendedor records")
                print("="*70 + "\n")
                
            except Exception as e:
                print(f"❌ Could not calculate vendedor data: {e}")
                vendas_vendedor = None
            
            # Generate client sales chart
            client_chart_path = None
            if CLIENT_CHART_AVAILABLE and df_vendas is not None:
                try:
                    print("\n" + "="*70)
                    print("GENERATING CLIENT SALES CHART")
                    print("="*70)
                    
                    client_chart_filename = f'client_sales_chart_{datetime.now().strftime("%Y%m%d_%H%M%S")}.png'
                    client_chart_path = os.path.join(self.temp_image_dir, client_chart_filename)
                    
                    generate_client_sales_chart_horizontal(df_vendas, client_chart_path, top_n=4)
                    
                    if os.path.exists(client_chart_path):
                        print(f"✓ Client chart generated: {client_chart_path}")
                        if chart_images is None:
                            chart_images = []
                        chart_images.append(client_chart_path)
                    else:
                        client_chart_path = None
                    
                    print("="*70 + "\n")
                    
                except Exception as e:
                    print(f"⚠️ Could not generate client chart: {e}")
                    client_chart_path = None
            
            # Create email message
            msg = MIMEMultipart()
            msg['From'] = EMAIL_SETTINGS['sender_email']
            msg['To'] = ", ".join(EMAIL_SETTINGS['recipient_emails'])
            msg['Subject'] = EMAIL_SETTINGS['subject']

            # Create HTML body with client chart and dealer chart
            html_body = self._create_html_body(
                resumo_executivo, 
                chart_images or [], 
                vendas_vendedor,
                df_vendas,
                client_chart_path,
                dealer_chart
            )
            msg.attach(MIMEText(html_body, 'html', 'utf-8'))

            # Attach chart images
            if chart_images:
                for img_path in chart_images:
                    if os.path.exists(img_path):
                        with open(img_path, 'rb') as img_file:
                            img = MIMEImage(img_file.read())
                            img.add_header('Content-ID', f"<{os.path.basename(img_path)}>")
                            img.add_header('Content-Disposition', 'inline', filename=os.path.basename(img_path))
                            msg.attach(img)
            
            # Attach dealer chart image
            if dealer_chart and os.path.exists(dealer_chart):
                with open(dealer_chart, 'rb') as img_file:
                    dealer_img = MIMEImage(img_file.read())
                    dealer_img.add_header('Content-ID', f"<{os.path.basename(dealer_chart)}>")
                    dealer_img.add_header('Content-Disposition', 'inline', filename=os.path.basename(dealer_chart))
                    msg.attach(dealer_img)
                self.logger.info("✓ Dealer chart attached to email")

            # Attach Excel file
            with open(output_file, 'rb') as attachment:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(attachment.read())
            encoders.encode_base64(part)
            part.add_header(
                'Content-Disposition',
                f'attachment; filename={os.path.basename(output_file)}'
            )
            msg.attach(part)

            # Send email
            with smtplib.SMTP(EMAIL_SETTINGS['smtp_server'], EMAIL_SETTINGS['smtp_port'], timeout=30) as server:
                if EMAIL_SETTINGS.get('sender_password'):
                    self.logger.info("Attempting TLS and authentication")
                    server.starttls()
                    server.login(EMAIL_SETTINGS['sender_email'], EMAIL_SETTINGS['sender_password'])
                else:
                    self.logger.info("No password provided; attempting connection without authentication")
                
                server.sendmail(
                    EMAIL_SETTINGS['sender_email'],
                    EMAIL_SETTINGS['recipient_emails'],
                    msg.as_string()
                )
            
            self.logger.info(f"Email sent successfully to {', '.join(EMAIL_SETTINGS['recipient_emails'])}")
            self._cleanup_temp_files()
            return True
            
        except Exception as e:
            self.logger.error(f"Failed to send email: {str(e)}")
            self._cleanup_temp_files()
            return False

    def _create_html_body(self, resumo_executivo, chart_images, vendas_vendedor=None, df_vendas=None, client_chart_path=None, dealer_chart=None):
        """Create HTML email body with client chart, dealer chart, and SINOTRUK brand"""
        
        # Extract summary information
        total_sales = resumo_executivo[resumo_executivo['Métrica'] == 'Vendas Totais']['Valor'].iloc[0]
        total_margin = resumo_executivo[resumo_executivo['Métrica'] == 'Margem Total (%)']['Valor'].iloc[0]
        top_seller = resumo_executivo[resumo_executivo['Métrica'] == 'Top Vendedor']['Valor'].iloc[0]
        top_brand = resumo_executivo[resumo_executivo['Métrica'] == 'Top Marca']['Valor'].iloc[0]
        
        # Extract brand metrics - TOYOTA
        toyota_sales_row = resumo_executivo[resumo_executivo['Métrica'] == 'TOYOTA - Vendas']
        toyota_sales = toyota_sales_row['Valor'].iloc[0] if len(toyota_sales_row) > 0 else 0
        toyota_gp_row = resumo_executivo[resumo_executivo['Métrica'] == 'TOYOTA - GP%']
        toyota_gp = toyota_gp_row['Valor'].iloc[0] if len(toyota_gp_row) > 0 else 0
        
        # Extract brand metrics - HINO
        hino_sales_row = resumo_executivo[resumo_executivo['Métrica'] == 'HINO - Vendas']
        hino_sales = hino_sales_row['Valor'].iloc[0] if len(hino_sales_row) > 0 else 0
        hino_gp_row = resumo_executivo[resumo_executivo['Métrica'] == 'HINO - GP%']
        hino_gp = hino_gp_row['Valor'].iloc[0] if len(hino_gp_row) > 0 else 0
        
        # Extract brand metrics - PNEUS
        pneus_sales_row = resumo_executivo[resumo_executivo['Métrica'] == 'PNEUS - Vendas']
        pneus_sales = pneus_sales_row['Valor'].iloc[0] if len(pneus_sales_row) > 0 else 0
        pneus_gp_row = resumo_executivo[resumo_executivo['Métrica'] == 'PNEUS - GP%']
        pneus_gp = pneus_gp_row['Valor'].iloc[0] if len(pneus_gp_row) > 0 else 0
        
        # Extract brand metrics - SINOTRUK (NEW!)
        sinotruk_sales_row = resumo_executivo[resumo_executivo['Métrica'] == 'SINOTRUK - Vendas']
        sinotruk_sales = sinotruk_sales_row['Valor'].iloc[0] if len(sinotruk_sales_row) > 0 else 0
        sinotruk_gp_row = resumo_executivo[resumo_executivo['Métrica'] == 'SINOTRUK - GP%']
        sinotruk_gp = sinotruk_gp_row['Valor'].iloc[0] if len(sinotruk_gp_row) > 0 else 0
        
        # Get Pneus quantity
        pneus_qty_row = resumo_executivo[resumo_executivo['Métrica'].str.contains('PNEUS.*Quantidade|Quantidade.*PNEUS', case=False, na=False, regex=True)]
        if len(pneus_qty_row) > 0:
            pneus_quantity = pneus_qty_row['Valor'].iloc[0]
        else:
            pneus_quantity = 0
        
        # Calculate last day's sales
        last_day_sales = 0
        last_date = ""
        if df_vendas is not None and len(df_vendas) > 0:
            try:
                date_col = 'Dt moviment' if 'Dt moviment' in df_vendas.columns else 'Data'
                sales_col = 'P.Liq Total'
                
                # Get the last date
                last_date_val = df_vendas[date_col].max()
                
                # Calculate total sales for last date
                last_day_data = df_vendas[df_vendas[date_col] == last_date_val]
                last_day_sales = last_day_data[sales_col].sum()
                
                # Format the date
                if pd.notna(last_date_val):
                    if isinstance(last_date_val, str):
                        last_date = last_date_val
                    else:
                        last_date = last_date_val.strftime('%d/%m/%Y')
                
                self.logger.info(f"Last day sales calculated: {last_day_sales:,.0f} Kz on {last_date}")
            except Exception as e:
                self.logger.warning(f"Could not calculate last day sales: {e}")
                last_day_sales = 0
                last_date = ""

        # Create sections - NOW INCLUDING SINOTRUK
        brand_table = self._create_brand_sales_table(toyota_sales, toyota_gp, hino_sales, hino_gp, pneus_sales, pneus_gp, sinotruk_sales, sinotruk_gp)
        top_vendedores_section = self._create_top_vendedores_html(vendas_vendedor)
        client_chart_section = self._create_client_chart_html(df_vendas, client_chart_path)
        dealer_chart_section = self._create_dealer_chart_html(dealer_chart)
        charts_html = self._create_professional_charts_html(chart_images, client_chart_path)

        html_body = f"""
<html>
<head>
    <style>
        body {{ font-family: 'Aptos Narrow', 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; font-size: 14px; color: #333333; line-height: 1.6; }}
        h3 {{ color: #002060; border-bottom: 2px solid #002060; padding-bottom: 5px; margin-top: 25px; }}
        h4 {{ color: #002060; margin-top: 20px; }}
        table {{ border-collapse: collapse; width: 100%; margin-bottom: 20px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }}
        th, td {{ border: 1px solid #bdc3c7; padding: 10px; }}
        th {{ background: #002060; color: #FFFFFF; font-weight: bold; }}
        tr:nth-child(even) {{ background-color: #f8f9fa; }}
        tr:hover {{ background-color: #e3f2fd; }}
        p {{ margin-bottom: 15px; }}
        img {{ max-width: 400px; width: 100%; height: auto; margin: 10px 0 20px 0; border-radius: 4px; box-shadow: 0 2px 8px rgba(0,0,0,0.1); }}
        .rank-1 {{ background-color: #FFD700 !important; color: #000000; font-weight: bold; }}
        .rank-2 {{ background-color: #C0C0C0 !important; color: #000000; font-weight: bold; }}
        .rank-3 {{ background-color: #CD7F32 !important; color: #FFFFFF; font-weight: bold; }}
        .section-divider {{ height: 2px; background: linear-gradient(to right, #002060, #FF6600); margin: 25px 0; }}
        .highlights-box {{ background-color: #f8f9fa; border-left: 4px solid #002060; padding: 15px; margin: 20px 0; }}
        .client-chart-container {{ background-color: #f9f9fa; padding: 20px; border-radius: 8px; margin: 20px 0; }}
    </style>
</head>
<body>
<p>Prezados,</p>
<p>Em anexo, segue o relatório de vendas gerado em <strong>{datetime.now().strftime('%d/%m/%Y %H:%M')}</strong>.</p>

<div class="highlights-box" style="background-color: #FFEB3B; padding: 15px; margin: 10px 0;">
<h2 style="margin: 0; color: #000;">Vendas do dia ({last_date}): {self._format_currency(last_day_sales)}</h2>
</div>
<div class="highlights-box">
<h3>Destaques Executivos:</h3>
<ul>
    <li><strong>Vendas Totais:</strong> {self._format_currency(total_sales)}</li>
    <li><strong>Vendas do Último Dia ({last_date}):</strong> {self._format_currency(last_day_sales)}</li>
    <li><strong>Margem Total:</strong> {self._format_percentage(total_margin)}</li>
    <li><strong>Total de Pneus Vendidos:</strong> {self._format_number(pneus_quantity)}</li>
    <li><strong>Top Vendedor:</strong> {top_seller}</li>
    <li><strong>Top Marca:</strong> {top_brand}</li>
</ul>
</div>

<div class="section-divider"></div>

<h3> VENDAS E MARGEM POR MARCA:</h3>
{brand_table}

<div class="section-divider"></div>

{top_vendedores_section}

<div class="section-divider"></div>

{client_chart_section}

<div class="section-divider"></div>

{charts_html}

<div class="section-divider"></div>

{dealer_chart_section}

<div class="section-divider"></div>

<p>O relatório completo em anexo inclui análises detalhadas por vendedor, marca, ponto de venda e departamento, com tabelas dinâmicas e gráficos profissionais.</p>

<p><strong>Atenciosamente,</strong><br>Sistema Automático de Relatórios de Vendas</p>
</body>
</html>
"""
        return html_body

    def _create_client_chart_html(self, df_vendas, client_chart_path):
        """Create HTML section for client sales chart"""
        if not CLIENT_CHART_AVAILABLE or df_vendas is None or client_chart_path is None or not os.path.exists(client_chart_path):
            return ""
        
        try:
            client_summary_html = get_client_sales_summary(df_vendas)
            
            chart_html = f"""
<h3>👥 Top 4 Clientes - Performance de Vendas:</h3>
<div class="client-chart-container">
    <div style="text-align: center; margin: 20px 0;">
        <img src="cid:{os.path.basename(client_chart_path)}" alt="Client Sales Chart" style="max-width: 100%; border: 1px solid #ddd;">
    </div>
    {client_summary_html}
    <p style="font-size: 12px; color: #666; font-style: italic; margin-top: 15px;">
    Gráfico mostra vendas totais para: MONTE CAR, AJEFS, LOGOS EQUIPEMENT, e MEGAUTO
    </p>
</div>
"""
            return chart_html
            
        except Exception as e:
            self.logger.error(f"Error creating client chart HTML: {str(e)}")
            return ""

    def _create_dealer_chart_html(self, dealer_chart):
        """Create HTML section for dealer sales chart"""
        if dealer_chart is None or not os.path.exists(dealer_chart):
            return ""
        
        try:
            chart_html = f"""
<h3> DEALERS:</h3>
<div style="background: #ffffff; padding: 5px; border-radius: 8px; box-shadow: 0 2px 8px rgba(0,0,0,0.1); margin: 20px 0;">
    <div style="text-align: left; margin: 20px 0;">
        <img src="cid:{os.path.basename(dealer_chart)}" alt="Dealer Sales Chart" style="max-width: 100%; height: auto; border-radius: 4px; border: 1px solid #ddd;">
    </div>
    <p style="font-size: 12px; color: #666; font-style: italic; margin-top: 15px; text-align: center;">
    Gráfico mostra vendas (barras azuis) e GP% (linha laranja) para os dealers estratégicos
    </p>
</div>
"""
            self.logger.info("✓ Dealer chart HTML created")
            return chart_html
            
        except Exception as e:
            self.logger.error(f"Error creating dealer chart HTML: {str(e)}")
            return ""

    def _format_currency(self, value):
        """Format value as currency"""
        if isinstance(value, (int, float)):
            return f"{int(round(value)):,} {CURRENCY_SETTINGS['symbol']}".replace(',', ' ')
        return str(value)
    
    def _format_percentage(self, value):
        """Format value as percentage"""
        if isinstance(value, (int, float)):
            return f"{int(round(value))}%"
        return str(value)
    
    def _format_number(self, value):
        """Format value as number"""
        if isinstance(value, (int, float)):
            return f"{int(round(value)):,}".replace(',', ' ')
        return str(value)

    def _create_brand_sales_table(self, toyota_sales, toyota_gp, hino_sales, hino_gp, pneus_sales, pneus_gp, sinotruk_sales=0, sinotruk_gp=0):
        """Create brand sales table with SINOTRUK"""
        return f"""
<table>
    <thead>
        <tr>
            <th>Marca</th>
            <th style="text-align: right;">Vendas Totais</th>
            <th style="text-align: center;">GP%</th>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td><strong>TOYOTA</strong></td>
            <td style="text-align: right;">{self._format_currency(toyota_sales)}</td>
            <td style="text-align: center;"><strong>{self._format_percentage(toyota_gp)}</strong></td>
        </tr>
        <tr>
            <td><strong>HINO</strong></td>
            <td style="text-align: right;">{self._format_currency(hino_sales)}</td>
            <td style="text-align: center;"><strong>{self._format_percentage(hino_gp)}</strong></td>
        </tr>
        <tr>
            <td><strong>PNEUS</strong></td>
            <td style="text-align: right;">{self._format_currency(pneus_sales)}</td>
            <td style="text-align: center;"><strong>{self._format_percentage(pneus_gp)}</strong></td>
        </tr>
        <tr>
            <td><strong>SINOTRUK</strong></td>
            <td style="text-align: right;">{self._format_currency(sinotruk_sales)}</td>
            <td style="text-align: center;"><strong>{self._format_percentage(sinotruk_gp)}</strong></td>
        </tr>
    </tbody>
</table>
"""

    def _create_top_vendedores_html(self, vendas_vendedor):
        """Create top 5 vendedores section"""
        if vendas_vendedor is None or len(vendas_vendedor) == 0:
            return "<h3>🏆 Top 5 Vendedores:</h3><p><em>Dados não disponíveis.</em></p>"
        
        try:
            top_5 = vendas_vendedor.head(5).copy()
            
            table_html = """
<h3>🏆 Top 5 VENDEDORES:</h3>
<table>
    <thead>
        <tr>
            <th style="text-align: center;">Ranking</th>
            <th>Vendedor</th>
            <th style="text-align: right;">Vendas Totais</th>
            <th style="text-align: center;">GP%</th>
        </tr>
    </thead>
    <tbody>
"""
            
            for idx, (i, row) in enumerate(top_5.iterrows(), 1):
                vendedor = None
                if 'Nome' in row.index and pd.notna(row['Nome']):
                    vendedor = str(row['Nome']).strip()
                if not vendedor or vendedor == '' or vendedor == 'nan':
                    if 'Vendedor' in row.index and pd.notna(row['Vendedor']):
                        vendedor = str(row['Vendedor']).strip()
                    elif 'Oper' in row.index and pd.notna(row['Oper']):
                        vendedor = str(row['Oper']).strip()
                if not vendedor or vendedor == '' or vendedor == 'nan':
                    vendedor = f"Vendedor {idx}"
                
                sales = row.get('P.Liq Total', row.get('Vendas', 0))
                gp = row.get('Margem GP%', row.get('GP%', 0))
                
                if idx == 1:
                    rank_class, medal = "rank-1", "🥇"
                elif idx == 2:
                    rank_class, medal = "rank-2", "🥈"
                elif idx == 3:
                    rank_class, medal = "rank-3", "🥉"
                else:
                    rank_class, medal = "", f"{idx}º"
                
                table_html += f"""
        <tr>
            <td class="{rank_class}" style="text-align: center;"><strong>{medal}</strong></td>
            <td><strong>{vendedor}</strong></td>
            <td style="text-align: right;">{self._format_currency(sales)}</td>
            <td style="text-align: center;"><strong>{self._format_percentage(gp)}</strong></td>
        </tr>
"""
            
            table_html += "</tbody></table>"
            return table_html
            
        except Exception as e:
            self.logger.error(f"Error creating top vendedores HTML: {str(e)}")
            return "<h3>🏆 Top 5 Vendedores:</h3><p><em>Informação disponível no relatório em anexo.</em></p>"

    def _create_professional_charts_html(self, chart_images, client_chart_path=None):
        """Create charts section"""
        if not chart_images:
            return "<h3>📈 Análise Visual:</h3><p><em>Gráficos disponíveis no relatório em anexo.</em></p>"

        charts_html = """
<h3>📈 Análise Visual - Vendas e Margem:</h3>
<p style="font-style: italic; color: #666; font-size: 13px;">
Gráficos profissionais mostrando vendas (barras) e margem GP% (linha) por ponto de venda e marca.
</p>
"""
        
        chart_count = 0
        for img_path in chart_images:
            if client_chart_path and os.path.basename(img_path) == os.path.basename(client_chart_path):
                continue
                
            if os.path.exists(img_path):
                chart_name = os.path.basename(img_path).replace('.png', '').replace('_', ' ')
                title = " ".join(word.capitalize() for word in chart_name.split())
                
                charts_html += f"""
<div style="margin: 30px 0; padding: 20px; background: #f8f9fa; border-radius: 8px;">
    <h4 style="margin-top: 0; color: #002060;"> {title}</h4>
    <img src="cid:{os.path.basename(img_path)}" alt="{title}" style="border: 1px solid #dee2e6;">
    <p style="font-size: 12px; color: #666; margin-top: 10px; font-style: italic;">
    Barras indicam volume de vendas | Linha indica margem GP%
    </p>
</div>
"""
                chart_count += 1
        
        if chart_count == 0:
            charts_html += "<p><em>Gráficos serão incluídos no próximo relatório.</em></p>"
        
        return charts_html

    def _cleanup_temp_files(self):
        """Clean up temporary files"""
        try:
            if os.path.exists(self.temp_image_dir):
                shutil.rmtree(self.temp_image_dir)
                self.logger.info("Temporary files cleaned up")
        except Exception as e:
            self.logger.warning(f"Could not clean up temp files: {str(e)}")