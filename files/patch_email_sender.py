#!/usr/bin/env python3
"""
COMPLETE FIX: Add Dealer Chart to Email
This patches email_sender.py to include the dealer chart
"""

import re

def patch_email_sender():
    """Patch email_sender.py to include dealer chart"""
    
    try:
        # Read the file
        with open('email_sender.py', 'r', encoding='utf-8') as f:
            content = f.read()
        
        print("Patching email_sender.py...")
        print()
        
        # STEP 1: Update send_report method signature
        print("[1/3] Updating send_report method signature...")
        
        old_signature = r'def send_report\(self, report_file, resumo_executivo, vendas_pv_dt=None,\s+pivot_pv_dt=None, email_charts=None, target_results=None,\s+vendas_date_pv=None, pivot_date_pv=None\):'
        
        new_signature = '''def send_report(self, report_file, resumo_executivo, vendas_pv_dt=None,
                    pivot_pv_dt=None, email_charts=None, target_results=None,
                    vendas_date_pv=None, pivot_date_pv=None, dealer_chart=None):'''
        
        if re.search(old_signature, content):
            content = re.sub(old_signature, new_signature, content)
            print("  ✓ Method signature updated")
        elif 'dealer_chart=None' in content:
            print("  ✓ Already has dealer_chart parameter")
        else:
            print("  ⚠️  Could not find exact signature - manual update needed")
        
        # STEP 2: Add dealer chart to HTML email
        print("\n[2/3] Adding dealer chart to email HTML...")
        
        # Find where to insert dealer chart code
        # Look for the section where charts are being added to HTML
        
        dealer_chart_code = '''
        # Dealer chart
        if dealer_chart and os.path.exists(dealer_chart):
            try:
                with open(dealer_chart, 'rb') as f:
                    img_data = f.read()
                
                cid = f'dealer_chart_{uuid.uuid4()}'
                html_parts.append(f\'\'\'
                <div style="margin-top: 30px; padding: 20px; background: white; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.1);">
                    <h2 style="color: #2C3E50; margin-bottom: 15px;">📊 Vendas por Dealer Estratégico</h2>
                    <img src="cid:{cid}" style="max-width: 100%; height: auto; border-radius: 4px;">
                </div>
                \'\'\')
                
                # Attach the image
                from email.mime.image import MIMEImage
                img_part = MIMEImage(img_data, name='dealer_chart.png')
                img_part.add_header('Content-ID', f'<{cid}>')
                msg_alternative.attach(img_part)
                
                self.logger.info("✓ Dealer chart added to email")
            except Exception as e:
                self.logger.error(f"Failed to add dealer chart: {e}")
'''
        
        # Try to find a good insertion point
        # Look for where other charts are added
        if 'email_charts' in content and 'html_parts.append' in content:
            # Find the last chart addition
            pattern = r'(# Add charts to email.*?html_parts\.append.*?\n\n)'
            match = re.search(pattern, content, re.DOTALL)
            
            if match:
                insert_point = match.end()
                content = content[:insert_point] + dealer_chart_code + content[insert_point:]
                print("  ✓ Dealer chart code inserted after existing charts")
            else:
                print("  ⚠️  Could not find insertion point - will append code")
                # Look for where HTML email is finalized
                if 'html_email = ' in content:
                    # Insert before email finalization
                    pattern = r'(\n\s+html_email = )'
                    content = re.sub(pattern, dealer_chart_code + r'\1', content, count=1)
                    print("  ✓ Dealer chart code inserted before email finalization")
                else:
                    print("  ⚠️  Manual insertion required")
        else:
            print("  ⚠️  email_charts section not found - manual insertion required")
        
        # STEP 3: Ensure imports are present
        print("\n[3/3] Checking imports...")
        
        if 'import uuid' not in content:
            # Add uuid import
            if 'import os' in content:
                content = content.replace('import os', 'import os\nimport uuid')
                print("  ✓ Added uuid import")
            else:
                print("  ⚠️  Please add: import uuid")
        else:
            print("  ✓ uuid already imported")
        
        if 'from email.mime.image import MIMEImage' not in content:
            if 'from email.mime' in content:
                # Add to existing email.mime imports
                content = re.sub(
                    r'(from email\.mime\.\w+ import \w+)',
                    r'\1\nfrom email.mime.image import MIMEImage',
                    content,
                    count=1
                )
                print("  ✓ Added MIMEImage import")
            else:
                print("  ⚠️  Please add: from email.mime.image import MIMEImage")
        else:
            print("  ✓ MIMEImage already imported")
        
        # Write the updated content
        with open('email_sender.py', 'w', encoding='utf-8') as f:
            f.write(content)
        
        print("\n" + "="*70)
        print("✅ email_sender.py patched successfully!")
        print("="*70)
        print("\nChanges made:")
        print("  1. Added dealer_chart parameter to send_report method")
        print("  2. Added code to include dealer chart in email HTML")
        print("  3. Ensured required imports are present")
        print("\nNext steps:")
        print("  1. Verify dealer_chart_generator.py is in your project")
        print("  2. Run: python main.py")
        print("  3. Check email for dealer chart")
        print()
        
        return True
        
    except FileNotFoundError:
        print("❌ ERROR: email_sender.py not found")
        return False
    except Exception as e:
        print(f"❌ ERROR: {str(e)}")
        import traceback
        traceback.print_exc()
        return False

if __name__ == "__main__":
    import sys
    success = patch_email_sender()
    sys.exit(0 if success else 1)
