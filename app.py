# app.py - Flask Backend with Background Processing & Rate Limiting

from flask import Flask, render_template, request, jsonify, send_file
from flask_cors import CORS
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import pandas as pd
import os
from datetime import datetime
import threading
import time
import json

app = Flask(__name__)
CORS(app)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['LOG_FOLDER'] = 'logs'

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['LOG_FOLDER'], exist_ok=True)

email_accounts = []
recipients_data = []

# Background job tracking
background_jobs = {}

class EmailLogger:
    """Comprehensive logging system for email sending operations"""
    
    def __init__(self, log_folder='logs'):
        self.log_folder = log_folder
        self.session_start = datetime.now()
        timestamp = self.session_start.strftime('%Y%m%d_%H%M%S')
        self.log_filename = os.path.join(log_folder, f'email_log_{timestamp}.txt')
        self.excel_filename = os.path.join(log_folder, f'email_log_{timestamp}.xlsx')
        self.logs = []
        
    def log_session_start(self, total_recipients, total_accounts):
        """Log the start of email sending session"""
        log_entry = f"""
{'='*80}
EMAIL SENDING SESSION STARTED
{'='*80}
Session Time: {self.session_start.strftime('%Y-%m-%d %H:%M:%S')}
Total Recipients: {total_recipients}
Total Email Accounts: {total_accounts}
Log File: {self.log_filename}
{'='*80}

"""
        self._write_to_file(log_entry)
        print(log_entry)
    
    def log_email_attempt(self, index, recipient_email, recipient_name, order_id, 
                          status, error=None, account_used=None):
        """Log individual email sending attempt"""
        timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        
        # Store in memory for Excel export
        log_data = {
            'Row': index + 1,
            'Timestamp': timestamp,
            'Status': status,
            'Recipient Name': recipient_name,
            'Recipient Email': recipient_email,
            'Order ID': order_id,
            'Account Used': account_used or 'N/A',
            'Error': error or 'N/A'
        }
        self.logs.append(log_data)
        
        # Console and file logging
        status_symbol = '✓' if status == 'SUCCESS' else '✗'
        log_entry = f"""[{timestamp}] Row #{index + 1} | {status_symbol} {status}
  → Recipient: {recipient_name} <{recipient_email}>
  → Order ID: {order_id}
  → Account: {account_used}"""
        
        if error:
            log_entry += f"\n  → Error: {error}"
        
        log_entry += f"\n{'-'*80}\n"
        
        self._write_to_file(log_entry)
        print(log_entry)
    
    def log_session_summary(self, success_count, failed_count, total_time):
        """Log session summary and create Excel report"""
        total = success_count + failed_count
        success_rate = (success_count / total * 100) if total > 0 else 0
        
        summary = f"""
{'='*80}
EMAIL SENDING SESSION COMPLETED
{'='*80}
✓ Emails Sent Successfully: {success_count}
✗ Emails Failed: {failed_count}
━ Total Processed: {total}
% Success Rate: {success_rate:.2f}%
⏱ Total Time: {total_time:.2f} seconds ({total_time/60:.2f} minutes)
⏱ Session End: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
{'='*80}

📄 Text Log: {self.log_filename}
📊 Excel Report: {self.excel_filename}
"""
        self._write_to_file(summary)
        print(summary)
        
        # Create Excel report
        self._create_excel_report(success_count, failed_count)
    
    def _write_to_file(self, content):
        """Write content to log file"""
        with open(self.log_filename, 'a', encoding='utf-8') as f:
            f.write(content)
    
    def _create_excel_report(self, success_count, failed_count):
        """Create formatted Excel report with color coding"""
        if not self.logs:
            return
        
        df = pd.DataFrame(self.logs)
        
        with pd.ExcelWriter(self.excel_filename, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Email Log', index=False)
            
            workbook = writer.book
            worksheet = writer.sheets['Email Log']
            
            # Auto-adjust column widths
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        cell_len = len(str(cell.value))
                        if cell_len > max_length:
                            max_length = cell_len
                    except:
                        pass
                adjusted_width = min(max_length + 2, 60)
                worksheet.column_dimensions[column_letter].width = adjusted_width
            
            # Color code status cells
            from openpyxl.styles import PatternFill, Font, Alignment
            green_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
            red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
            header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            
            # Format header
            for cell in worksheet[1]:
                cell.fill = header_fill
                cell.font = Font(color='FFFFFF', bold=True, size=11)
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Format status column
            for row in range(2, len(df) + 2):
                status_cell = worksheet[f'C{row}']
                if status_cell.value == 'SUCCESS':
                    status_cell.fill = green_fill
                    status_cell.font = Font(color='006100', bold=True)
                elif status_cell.value == 'FAILED':
                    status_cell.fill = red_fill
                    status_cell.font = Font(color='9C0006', bold=True)
            
            # Add summary sheet
            summary_data = {
                'Metric': ['Total Emails Sent', 'Total Failed', 'Total Processed', 
                          'Success Rate', 'Session Start', 'Session End'],
                'Value': [
                    success_count,
                    failed_count,
                    success_count + failed_count,
                    f"{(success_count / (success_count + failed_count) * 100):.2f}%" if (success_count + failed_count) > 0 else "0%",
                    self.session_start.strftime('%Y-%m-%d %H:%M:%S'),
                    datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                ]
            }
            
            summary_df = pd.DataFrame(summary_data)
            summary_df.to_excel(writer, sheet_name='Summary', index=False)
            
            summary_ws = writer.sheets['Summary']
            for cell in summary_ws[1]:
                cell.fill = header_fill
                cell.font = Font(color='FFFFFF', bold=True, size=11)
            
            summary_ws.column_dimensions['A'].width = 20
            summary_ws.column_dimensions['B'].width = 30
        
        print(f"✓ Excel report created: {self.excel_filename}")

def send_emails_background(job_id, smtp_config, email_type, custom_subject, custom_body):
    """Background task to send emails with rate limiting"""
    
    email_logger = EmailLogger(app.config['LOG_FOLDER'])
    email_logger.log_session_start(len(recipients_data), len(email_accounts))
    
    start_time = datetime.now()
    
    results = {
        'success': 0,
        'failed': 0,
        'errors': [],
        'total': len(recipients_data),
        'processed': 0,
        'status': 'running'
    }
    
    background_jobs[job_id] = results
    
    account_index = 0
    emails_sent_this_account = 0
    MAX_EMAILS_PER_ACCOUNT_PER_HOUR = 90  # Conservative limit (Gmail allows ~100-500/day)
    DELAY_BETWEEN_EMAILS = 2  # 2 seconds between emails
    DELAY_AFTER_BATCH = 60  # 60 seconds after every 90 emails from same account
    
    smtp_host = smtp_config.get('smtp_host', 'smtp.gmail.com')
    smtp_port = int(smtp_config.get('smtp_port', 587))
    
    for i, recipient in enumerate(recipients_data):
        recipient_email = recipient.get('Reviewer Email', recipient.get('reviewer_email', 'Unknown'))
        recipient_name = recipient.get('Reviewer Name', recipient.get('reviewer_name', 'Unknown'))
        order_id = recipient.get('Order ID', recipient.get('order_id', 'N/A'))
        
        try:
            # Rate limiting logic
            if emails_sent_this_account >= MAX_EMAILS_PER_ACCOUNT_PER_HOUR:
                print(f"\n⏸ Reached limit for account {email_accounts[account_index]['email']}")
                print(f"⏸ Waiting {DELAY_AFTER_BATCH} seconds before switching account...\n")
                time.sleep(DELAY_AFTER_BATCH)
                account_index = (account_index + 1) % len(email_accounts)
                emails_sent_this_account = 0
            
            account = email_accounts[account_index]
            
            # Generate email content
            if custom_subject and custom_body:
                subject = replace_placeholders(custom_subject, recipient)
                html_body = replace_placeholders(custom_body, recipient)
                text_body = html_body
            else:
                email_content = generate_html_email_template(recipient, email_type, account['name'])
                subject = email_content['subject']
                html_body = email_content['html']
                text_body = email_content['text']
            
            # Create and send email
            msg = MIMEMultipart('alternative')
            msg['From'] = f"{account['name']} <{account['email']}>"
            msg['To'] = recipient_email
            msg['Subject'] = subject
            
            part1 = MIMEText(text_body, 'plain')
            part2 = MIMEText(html_body, 'html')
            msg.attach(part1)
            msg.attach(part2)
            
            with smtplib.SMTP(smtp_host, smtp_port) as server:
                server.starttls()
                server.login(account['email'], account['password'])
                server.send_message(msg)
            
            results['success'] += 1
            emails_sent_this_account += 1
            
            email_logger.log_email_attempt(
                i, recipient_email, recipient_name, order_id,
                'SUCCESS', account_used=account['email']
            )
            
            # Small delay between emails
            time.sleep(DELAY_BETWEEN_EMAILS)
            
        except Exception as e:
            results['failed'] += 1
            error_msg = str(e)
            results['errors'].append({
                'row': i + 1,
                'recipient': recipient_email,
                'error': error_msg
            })
            
            email_logger.log_email_attempt(
                i, recipient_email, recipient_name, order_id,
                'FAILED', error=error_msg, account_used=account.get('email', 'Unknown')
            )
        
        # Update progress
        results['processed'] = i + 1
        background_jobs[job_id] = results
    
    # Calculate total time and log summary
    end_time = datetime.now()
    total_time = (end_time - start_time).total_seconds()
    
    email_logger.log_session_summary(results['success'], results['failed'], total_time)
    
    # Mark job as completed
    results['status'] = 'completed'
    results['log_files'] = {
        'text_log': os.path.basename(email_logger.log_filename),
        'excel_report': os.path.basename(email_logger.excel_filename)
    }
    results['total_time'] = total_time
    
    background_jobs[job_id] = results
    
    print(f"\n✅ Background job {job_id} completed!")

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/upload-accounts', methods=['POST'])
def upload_accounts():
    try:
        if 'file' not in request.files:
            return jsonify({'error': 'No file provided'}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({'error': 'No file selected'}), 400
        
        df = pd.read_excel(file)
        df.columns = df.columns.str.strip().str.lower()
        df = df.fillna('')
        
        global email_accounts
        email_accounts = []
        
        for _, row in df.iterrows():
            account = {
                'email': str(row.get('email', '')).strip(),
                'password': str(row.get('app password', row.get('password', ''))).strip(),
                'name': str(row.get('sender name', row.get('name', 'BrandCrafter Team'))).strip()
            }
            
            if account['email'] and account['password'] and account['email'] != 'nan' and account['password'] != 'nan':
                email_accounts.append(account)
        
        if not email_accounts:
            return jsonify({'error': 'No valid accounts found'}), 400
        
        return jsonify({
            'success': True,
            'count': len(email_accounts),
            'accounts': [{'email': acc['email'], 'name': acc['name']} for acc in email_accounts]
        })
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/upload-recipients', methods=['POST'])
def upload_recipients():
    try:
        if 'file' not in request.files:
            return jsonify({'error': 'No file provided'}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({'error': 'No file selected'}), 400
        
        df = pd.read_excel(file)
        df.columns = df.columns.str.strip()
        df = df.fillna('')
        
        global recipients_data
        recipients_data = df.to_dict('records')
        
        for recipient in recipients_data:
            for key, value in recipient.items():
                if pd.isna(value) or value == 'nan':
                    recipient[key] = ''
                else:
                    recipient[key] = str(value)
        
        return jsonify({
            'success': True,
            'count': len(recipients_data),
            'data': recipients_data
        })
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/send-bulk-emails', methods=['POST'])
def send_bulk_emails():
    try:
        data = request.json
        
        if not email_accounts:
            return jsonify({'error': 'No email accounts loaded'}), 400
        
        if not recipients_data:
            return jsonify({'error': 'No recipients loaded'}), 400
        
        # Generate unique job ID
        job_id = f"job_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        
        smtp_config = {
            'smtp_host': data.get('smtp_host', 'smtp.gmail.com'),
            'smtp_port': data.get('smtp_port', 587)
        }
        
        email_type = data.get('email_type', 'pending')
        custom_subject = data.get('custom_subject', '')
        custom_body = data.get('custom_body', '')
        
        # Start background thread
        thread = threading.Thread(
            target=send_emails_background,
            args=(job_id, smtp_config, email_type, custom_subject, custom_body)
        )
        thread.daemon = True
        thread.start()
        
        return jsonify({
            'success': True,
            'job_id': job_id,
            'message': f'Email sending started in background. Total emails: {len(recipients_data)}',
            'total_emails': len(recipients_data)
        })
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/job-status/<job_id>')
def job_status(job_id):
    """Get status of background email sending job"""
    if job_id not in background_jobs:
        return jsonify({'error': 'Job not found'}), 404
    
    job = background_jobs[job_id]
    
    progress_percentage = (job['processed'] / job['total'] * 100) if job['total'] > 0 else 0
    
    return jsonify({
        'job_id': job_id,
        'status': job['status'],
        'total': job['total'],
        'processed': job['processed'],
        'success': job['success'],
        'failed': job['failed'],
        'progress': round(progress_percentage, 2),
        'errors': job.get('errors', [])[-5:],  # Last 5 errors only
        'log_files': job.get('log_files', {}),
        'total_time': job.get('total_time', 0)
    })

@app.route('/api/download-log/<filename>')
def download_log(filename):
    """Download log files"""
    try:
        log_path = os.path.join(app.config['LOG_FOLDER'], filename)
        if os.path.exists(log_path):
            return send_file(log_path, as_attachment=True)
        return jsonify({'error': 'File not found'}), 404
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/list-logs')
def list_logs():
    """List all available log files"""
    try:
        log_files = []
        for filename in os.listdir(app.config['LOG_FOLDER']):
            if filename.endswith(('.txt', '.xlsx')):
                filepath = os.path.join(app.config['LOG_FOLDER'], filename)
                log_files.append({
                    'filename': filename,
                    'size': f"{os.path.getsize(filepath) / 1024:.2f} KB",
                    'created': datetime.fromtimestamp(os.path.getctime(filepath)).strftime('%Y-%m-%d %H:%M:%S'),
                    'type': 'Excel Report' if filename.endswith('.xlsx') else 'Text Log'
                })
        
        log_files.sort(key=lambda x: x['created'], reverse=True)
        return jsonify({'logs': log_files})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

# Keep your original helper functions
def replace_placeholders(text, recipient):
    """Replace placeholders in custom templates"""
    clean_recipient = {str(k).strip().lower(): v for k, v in recipient.items()}
    
    def get_value(*keys):
        for key in keys:
            value = clean_recipient.get(key.lower())
            if value and str(value).strip() and str(value).lower() != 'nan':
                return value
        return ''
    
    replacements = {
        '{name}': get_value('reviewer name', 'name'),
        '{orderId}': get_value('order id', 'orderid'),
        '{brand}': get_value('brand'),
        '{orderDate}': get_value('order date', 'orderdate'),
        '{closingDate}': get_value('closing date', 'submission deadline'),
        '{mediator}': get_value('mediator name', 'mediator')
    }
    
    for placeholder, value in replacements.items():
        text = text.replace(placeholder, str(value))
    
    return text

# def generate_html_email_template(recipient, email_type, sender_name):
#     """Generate HTML email template - keeping your original implementation"""
#     # Your original template generation code here
#     # (I'm keeping this as a placeholder - use your existing implementation)
#     return {
#         'subject': 'Test Subject',
#         'html': '<html><body>Test HTML</body></html>',
#         'text': 'Test Text'
#     }

# if __name__ == '__main__':
#     app.run(debug=True, host='0.0.0.0', port=5000)

def generate_test_html_template():
    """Generate HTML template for test email"""
    return """
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
    </head>
    <body style="margin: 0; padding: 0; font-family: Arial, sans-serif; background-color: #f5f5f5;">
        <table role="presentation" style="width: 100%; border-collapse: collapse;">
            <tr>
                <td align="center" style="padding: 40px 0;">
                    <table role="presentation" style="width: 600px; border-collapse: collapse; background-color: #ffffff; box-shadow: 0 2px 4px rgba(0,0,0,0.1);">
                        <tr>
                            <td style="padding: 30px; text-align: center; background-color: #ffffff;">
                                <h1 style="margin: 0; color: #333333; font-size: 28px; font-weight: bold;">
                                    <span style="color: #333333;">Brand</span><span style="color: #FF9500;">Crafter</span>
                                </h1>
                            </td>
                        </tr>
                        <tr>
                            <td style="padding: 40px 30px; background-color: #ffffff;">
                                <h2 style="margin: 0 0 20px 0; color: #333333; font-size: 22px;">Test Email Successful! ✅</h2>
                                <p style="margin: 0 0 15px 0; color: #666666; font-size: 16px; line-height: 1.6;">
                                    This is a test email from your BrandCrafter SMTP Bulk Email Sender.
                                </p>
                                <div style="margin: 30px 0; padding: 20px; background-color: #f8f9fa; border-left: 4px solid #28a745; border-radius: 4px;">
                                    <p style="margin: 0 0 10px 0; color: #28a745; font-weight: bold;">✅ SMTP Host: Connected</p>
                                    <p style="margin: 0 0 10px 0; color: #28a745; font-weight: bold;">✅ Authentication: Successful</p>
                                    <p style="margin: 0; color: #28a745; font-weight: bold;">✅ Email Delivery: Working</p>
                                </div>
                            </td>
                        </tr>
                        <tr>
                            <td style="padding: 30px; background-color: #f8f9fa; text-align: center; border-top: 1px solid #e0e0e0;">
                                <p style="margin: 0; color: #999999; font-size: 14px;">© 2025 <span style="color: #333333; font-weight: bold;">BrandCrafter</span>. All rights reserved.</p>
                            </td>
                        </tr>
                    </table>
                </td>
            </tr>
        </table>
    </body>
    </html>
    """

def format_date(date_str):
    """Format date to dd/mm/yyyy hh:mm:ss"""
    if not date_str or date_str == '':
        return ''
    try:
        from datetime import datetime
        if isinstance(date_str, str):
            for fmt in ['%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y %H:%M:%S', '%d/%m/%Y', '%m/%d/%Y']:
                try:
                    dt = datetime.strptime(date_str, fmt)
                    return dt.strftime('%d/%m/%Y %H:%M:%S')
                except:
                    continue
        elif hasattr(date_str, 'strftime'):
            return date_str.strftime('%d/%m/%Y %H:%M:%S')
    except:
        pass
    return str(date_str)

def format_deadline_date(date_str):
    """Format date to DD Mon YYYY (e.g., 04 Feb 2025)"""
    if not date_str or date_str == '':
        return ''
    try:
        from datetime import datetime
        if isinstance(date_str, str):
            for fmt in ['%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y %H:%M:%S', '%d/%m/%Y', '%m/%d/%Y']:
                try:
                    dt = datetime.strptime(date_str, fmt)
                    return dt.strftime('%d %b %Y')
                except:
                    continue
        elif hasattr(date_str, 'strftime'):
            return date_str.strftime('%d %b %Y')
    except:
        pass
    return str(date_str)


from urllib.parse import quote
def generate_html_email_template(recipient, email_type, sender_name):
    """Generate HTML email template based on email type"""

    # 1️⃣ Normalize keys (strip spaces + lowercase)
    clean_recipient = {
        str(k).strip().lower(): v for k, v in recipient.items()
    }

    # 2️⃣ Safe getter
    def get_value(*keys):
        for key in keys:
            value = clean_recipient.get(key.lower())
            if value is not None and str(value).strip() != '' and str(value).lower() != 'nan':
                return value
        return ''

    # 3️⃣ Fetch values safely
    order_id = get_value('order id', 'orderid')
    reviewer_name = get_value('reviewer name', 'name')
    brand = get_value('brand')
    order_date_raw = get_value('order date', 'orderdate')
    closing_date_raw = get_value('closing date', 'submission deadline')
    mediator = get_value('mediator name', 'mediator')

    # 🔥 THIS WILL NEVER MISS
    form_link = get_value('form link', 'formlink')
    print(form_link)

    print("Mediator:", mediator)
    print("Form Link:", form_link)

    # 4️⃣ Format dates
    order_date = format_date(order_date_raw)
    closing_date = format_deadline_date(closing_date_raw)

    # 5️⃣ First name
    first_name = reviewer_name.split()[0] if reviewer_name else 'Valued Customer'

    # 6️⃣ Build Google Form URL
    form_url = ''
    if form_link:
        params = []
        if order_id:
            params.append(f'entry.ORDER_ID={quote(str(order_id))}')
        if reviewer_name:
            params.append(f'entry.REVIEWER_NAME={quote(str(reviewer_name))}')

        separator = '&' if '?' in form_link else '?'
        form_url = f"{form_link}{separator}{'&'.join(params)}"
  
    # form_url = ''
    # if form_link and form_link != '':
    #     from urllib.parse import quote
    #     params = []
    #     if order_id:
    #         params.append(f'entry.ORDER_ID={quote(str(order_id))}')
    #     if reviewer_name:
    #         params.append(f'entry.REVIEWER_NAME={quote(str(reviewer_name))}')
    #     if brand:
    #         params.append(f'entry.BRAND={quote(str(brand))}')
    #     if order_date:
    #         params.append(f'entry.ORDER_DATE={quote(str(order_date))}')
    #     if mediator:
    #         params.append(f'entry.MEDIATOR={quote(str(mediator))}')
        
    #     separator = '&' if '?' in form_link else '?'
    #     form_url = f"{form_link}{separator}{'&'.join(params)}" if params else form_link
    
    if email_type == 'pending':
        subject = f"Action Required: Your Refund Form is Still Pending"
        status_color = "#FF9500"
        status_text = "PENDING"
        status_icon = "⏳"
        main_message = f"Your <strong>refund form</strong> is still pending submission for Order ID <strong>{order_id}</strong>. Please find the attached order details below and submit your refund form today."
        deadline_text = f"The deadline to submit the refund form is <strong>{closing_date}</strong>"
        action_text = "Please complete your submission at your earliest convenience to avoid any delays in processing your refund."
    else:
        subject = f"Important: Your Refund Form has been Rejected"
        status_color = "#dc3545"
        status_text = "REJECTED"
        status_icon = "❌"
        main_message = f"We regret to inform you that your refund form submission for Order ID <strong>{order_id}</strong> has been rejected."
        deadline_text = "Please review the submission guidelines carefully and resubmit your form with the necessary corrections."
        action_text = "If you need clarification on why your form was rejected, please contact your assigned mediator."
    
    # Build the submit button HTML (only for pending with form link)
    submit_button_html = ''
    print("here")
    if email_type == 'pending':
        submit_button_html = f'''
                        <tr>
                            <td style="padding: 0 30px 30px 30px; background-color: #ffffff; text-align: center;">
                                <a href="{form_url}" style="display: inline-block; padding: 16px 40px; background: linear-gradient(135deg, #FF9500 0%, #FF7700 100%); color: #ffffff; text-decoration: none; border-radius: 30px; font-weight: 700; font-size: 16px; box-shadow: 0 4px 12px rgba(255, 149, 0, 0.3); text-align: center; min-width: 200px;">
                                    📝 Submit Refund Form Now
                                </a>
                                <p style="margin: 12px 0 0 0; color: #999999; font-size: 12px; font-style: italic;">
                                    Click the button above to fill out your refund form
                                </p>
                            </td>
                        </tr>'''
    
    # HTML template
    html_body = f'''<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Arial, sans-serif; background-color: #f4f7fa;">
    <table role="presentation" style="width: 100%; border-collapse: collapse; background-color: #f4f7fa;">
        <tr>
            <td align="center" style="padding: 30px 15px;">
                <table role="presentation" style="max-width: 600px; width: 100%; border-collapse: collapse; background-color: #ffffff; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.08); overflow: hidden;">
                    
                    <tr>
                        <td style="padding: 35px 30px; text-align: center; background: linear-gradient(135deg, #1a1a1a 0%, #2d2d2d 100%); border-bottom: 4px solid #FF9500;">
                            <h1 style="margin: 0; font-size: 32px; font-weight: 700; letter-spacing: 1px;">
                                <span style="color: #ffffff;">Brand</span><span style="color: #FF9500;">Crafter</span>
                            </h1>
                        </td>
                    </tr>
                    
                    <tr>
                        <td style="padding: 25px 30px; background-color: #f8f9fb; border-bottom: 1px solid #e1e5eb;">
                            <h2 style="margin: 0; color: #2c3e50; font-size: 20px; text-align: center; font-weight: 600;">Update on Your Order</h2>
                        </td>
                    </tr>
                    
                    <tr>
                        <td style="padding: 30px 30px 20px 30px; background-color: #ffffff;">
                            <p style="margin: 0; color: #2c3e50; font-size: 16px; line-height: 1.6; font-weight: 500;">
                                Hello <strong style="color: #1a1a1a;">{first_name}</strong>,
                            </p>
                        </td>
                    </tr>
                    
                    <tr>
                        <td style="padding: 0 30px 25px 30px; background-color: #ffffff;">
                            <div style="padding: 20px 24px; background-color: #fffbf0; border-left: 5px solid {status_color}; border-radius: 6px; box-shadow: 0 2px 6px rgba(0,0,0,0.05);">
                                <p style="margin: 0; color: #5a4d2e; font-size: 15px; line-height: 1.7;">
                                    {main_message}
                                </p>
                            </div>
                        </td>
                    </tr>
                    
                    <tr>
                        <td style="padding: 0 30px 30px 30px; background-color: #ffffff;">
                            <div style="padding: 20px; background: linear-gradient(135deg, #fff5f5 0%, #ffe8e8 100%); border: 2px solid {status_color}; border-radius: 10px; text-align: center; box-shadow: 0 3px 8px rgba(0,0,0,0.06);">
                                <p style="margin: 0 0 8px 0; color: {status_color}; font-size: 20px; font-weight: 700;">
                                    {status_icon} {status_text}
                                </p>
                                <p style="margin: 0; color: #5a5a5a; font-size: 14px; line-height: 1.5;">
                                    {deadline_text}
                                </p>
                            </div>
                        </td>
                    </tr>
                    
                    <tr>
                        <td style="padding: 0 30px 20px 30px; background-color: #ffffff;">
                            <div style="background-color: #f8f9fb; padding: 4px 0; border-radius: 8px 8px 0 0;">
                                <h3 style="margin: 0; padding: 16px 20px; color: #2c3e50; font-size: 18px; font-weight: 600; text-align: center; background-color: #e8ecf1; border-radius: 8px 8px 0 0;">
                                    📋 Order Details
                                </h3>
                            </div>
                            
                            <table style="width: 100%; border-collapse: collapse; background-color: #ffffff; border: 1px solid #e1e5eb; border-top: none; border-radius: 0 0 8px 8px; overflow: hidden;">
                                <tr style="background-color: #fafbfc;">
                                    <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb; width: 35%;">
                                        <span style="color: #6c757d; font-size: 13px; font-weight: 500; display: block;">Order ID</span>
                                    </td>
                                    <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb; width: 65%;">
                                        <span style="color: #1a1a1a; font-size: 13px; font-weight: 600; word-break: break-all; display: block; text-align: right;">{order_id}</span>
                                    </td>
                                </tr>
                                <tr style="background-color: #ffffff;">
                                    <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb;">
                                        <span style="color: #6c757d; font-size: 13px; font-weight: 500; display: block;">Reviewer</span>
                                    </td>
                                    <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb;">
                                        <span style="color: #1a1a1a; font-size: 13px; word-break: break-word; display: block; text-align: right;">{reviewer_name}</span>
                                    </td>
                                </tr>
                                <tr style="background-color: #fafbfc;">
                                    <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb;">
                                        <span style="color: #6c757d; font-size: 13px; font-weight: 500; display: block;">Brand</span>
                                    </td>
                                    <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb;">
                                        <span style="color: #FF9500; font-size: 13px; font-weight: 700; display: block; text-align: right;">{brand}</span>
                                    </td>
                                </tr>
                                <tr style="background-color: #ffffff;">
                                    <td style="padding: 14px 20px;">
                                        <span style="color: #6c757d; font-size: 13px; font-weight: 500; display: block;">Mediator</span>
                                    </td>
                                    <td style="padding: 14px 20px;">
                                        <span style="color: #1a1a1a; font-size: 13px; word-break: break-word; display: block; text-align: right;">{mediator}</span>
                                    </td>
                                </tr>
                            </table>
                        </td>
                    </tr>
                    
                    <tr>
                        <td style="padding: 25px 30px 20px 30px; background-color: #ffffff;">
                            <p style="margin: 0; color: #5a5a5a; font-size: 15px; line-height: 1.7;">
                                {action_text}
                            </p>
                        </td>
                    </tr>
                    
                    {submit_button_html}
                    
                    <tr>
                        <td style="padding: 0 30px 30px 30px; background-color: #ffffff;">
                            <div style="padding: 20px 24px; background: linear-gradient(135deg, #e3f2fd 0%, #f0f7ff 100%); border-radius: 8px; border: 1px solid #90caf9; box-shadow: 0 2px 6px rgba(0,0,0,0.04);">
                                <p style="margin: 0 0 8px 0; color: #1976d2; font-size: 14px; font-weight: 600;">
                                    💬 Need Assistance?
                                </p>
                                <p style="margin: 0; color: #424242; font-size: 13px; line-height: 1.6;">
                                    Contact your mediator: <strong style="color: #0d47a1; word-break: break-word;">{mediator}</strong>
                                </p>
                            </div>
                        </td>
                    </tr>
                    
                    <tr>
                        <td style="padding: 0 30px 30px 30px; background-color: #ffffff;">
                            <p style="margin: 0; color: #dc3545; font-size: 12px; text-align: center; font-style: italic; padding: 12px; background-color: #fff5f5; border-radius: 6px;">
                                ⚠️ This email is for contact purposes only
                            </p>
                        </td>
                    </tr>
                    
                    <tr>
                        <td style="padding: 25px 30px; background-color: #f8f9fb; text-align: center; border-top: 1px solid #e1e5eb;">
                            <h2 style="margin: 0 0 8px 0; font-size: 26px; font-weight: 700; letter-spacing: 0.5px;">
                                <span style="color: #1a1a1a;">Brand</span><span style="color: #FF9500;">Crafter</span>
                            </h2>
                        </td>
                    </tr>
                    
                    <tr>
                        <td style="padding: 20px 30px; background-color: #2c3e50; text-align: center;">
                            <p style="margin: 0; color: #ecf0f1; font-size: 12px;">
                                © 2025 <strong style="color: #ffffff;">BrandCrafter</strong>. All rights reserved.
                            </p>
                        </td>
                    </tr>
                    
                </table>
            </td>
        </tr>
    </table>
</body>
</html>'''
    
    # Plain text version
    text_body = f"""Hello {first_name},

{main_message}

{status_icon} Status: {status_text}

{deadline_text}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Order Details:
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Order ID:        {order_id}
Reviewer Name:   {reviewer_name}
Brand:           {brand}
Mediator:        {mediator}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

{action_text}

{"Submit Form: " + form_url if form_url else ""}

For any further assistance, contact your mediator: {mediator}

This email is for contact purposes only.

Best regards,
BrandCrafter Team"""
    
    # return {'subject': subject, 'html': html_body,
    
    return {'subject': subject, 'html': html_body, 'text': text_body}

def replace_placeholders(text, recipient):
    """Replace placeholders in custom templates"""
    replacements = {
        '{name}': str(recipient.get('Reviewer Name', recipient.get('reviewer_name', recipient.get('ReviewerName', recipient.get('Name', recipient.get('name', '')))))),
        '{orderId}': str(recipient.get('Order ID', recipient.get('order_id', recipient.get('OrderID', recipient.get('order id', ''))))),
        '{brand}': str(recipient.get('Brand', recipient.get('brand', recipient.get('BRAND', '')))),
        '{orderDate}': str(recipient.get('Order Date', recipient.get('order_date', recipient.get('OrderDate', '')))),
        '{closingDate}': str(recipient.get('Closing Date', recipient.get('closing_date', recipient.get('ClosingDate', recipient.get('Submission Deadline', recipient.get('submission_deadline', '')))))),
        '{mediator}': str(recipient.get('Mediator Name', recipient.get('mediator_name', recipient.get('MediatorName', recipient.get('Mediator', recipient.get('mediator', ''))))))
    }
    
    for placeholder, value in replacements.items():
        text = text.replace(placeholder, value)
    
    return text

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)



# from flask import Flask, render_template, request, jsonify, send_file
# from flask_cors import CORS
# import smtplib
# from email.mime.text import MIMEText
# from email.mime.multipart import MIMEMultipart
# import pandas as pd
# import os
# from datetime import datetime
# import threading
# import time
# import json

# app = Flask(__name__)
# CORS(app)
# app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
# app.config['UPLOAD_FOLDER'] = 'uploads'
# app.config['LOG_FOLDER'] = 'logs'

# os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
# os.makedirs(app.config['LOG_FOLDER'], exist_ok=True)

# email_accounts = []
# recipients_data = []
# background_jobs = {}

# class EmailLogger:
#     """Comprehensive logging system for email sending operations"""
    
#     def __init__(self, log_folder='logs'):
#         self.log_folder = log_folder
#         self.session_start = datetime.now()
#         timestamp = self.session_start.strftime('%Y%m%d_%H%M%S')
#         self.log_filename = os.path.join(log_folder, f'email_log_{timestamp}.txt')
#         self.excel_filename = os.path.join(log_folder, f'email_log_{timestamp}.xlsx')
#         self.logs = []
        
#     def log_session_start(self, total_recipients, total_accounts):
#         log_entry = f"""
# {'='*80}
# EMAIL SENDING SESSION STARTED
# {'='*80}
# Session Time: {self.session_start.strftime('%Y-%m-%d %H:%M:%S')}
# Total Recipients: {total_recipients}
# Total Email Accounts: {total_accounts}
# Rate Limit: 50 emails per account per batch
# Log File: {self.log_filename}
# {'='*80}

# """
#         self._write_to_file(log_entry)
#         print(log_entry)
    
#     def log_email_attempt(self, index, recipient_email, recipient_name, order_id, 
#                           status, error=None, account_used=None):
#         timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        
#         log_data = {
#             'Row': index + 1,
#             'Timestamp': timestamp,
#             'Status': status,
#             'Recipient Name': recipient_name,
#             'Recipient Email': recipient_email,
#             'Order ID': order_id,
#             'Account Used': account_used or 'N/A',
#             'Error': error or 'N/A'
#         }
#         self.logs.append(log_data)
        
#         status_symbol = '✓' if status == 'SUCCESS' else '✗'
#         log_entry = f"""[{timestamp}] Row #{index + 1} | {status_symbol} {status}
#   → Recipient: {recipient_name} <{recipient_email}>
#   → Order ID: {order_id}
#   → Account: {account_used}"""
        
#         if error:
#             log_entry += f"\n  → Error: {error}"
        
#         log_entry += f"\n{'-'*80}\n"
        
#         self._write_to_file(log_entry)
#         print(log_entry)
    
#     def log_account_switch(self, old_account, new_account, reason):
#         """Log when switching between accounts"""
#         log_entry = f"""
# {'='*80}
# ⚠️ SWITCHING EMAIL ACCOUNT
# Old Account: {old_account}
# New Account: {new_account}
# Reason: {reason}
# Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
# {'='*80}

# """
#         self._write_to_file(log_entry)
#         print(log_entry)
    
#     def log_session_summary(self, success_count, failed_count, total_time):
#         total = success_count + failed_count
#         success_rate = (success_count / total * 100) if total > 0 else 0
        
#         summary = f"""
# {'='*80}
# EMAIL SENDING SESSION COMPLETED
# {'='*80}
# ✓ Emails Sent Successfully: {success_count}
# ✗ Emails Failed: {failed_count}
# ━ Total Processed: {total}
# % Success Rate: {success_rate:.2f}%
# ⏱ Total Time: {total_time:.2f} seconds ({total_time/60:.2f} minutes)
# ⏱ Session End: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
# {'='*80}

# 📄 Text Log: {self.log_filename}
# 📊 Excel Report: {self.excel_filename}
# """
#         self._write_to_file(summary)
#         print(summary)
        
#         self._create_excel_report(success_count, failed_count)
    
#     def _write_to_file(self, content):
#         with open(self.log_filename, 'a', encoding='utf-8') as f:
#             f.write(content)
    
#     def _create_excel_report(self, success_count, failed_count):
#         if not self.logs:
#             return
        
#         df = pd.DataFrame(self.logs)
        
#         with pd.ExcelWriter(self.excel_filename, engine='openpyxl') as writer:
#             df.to_excel(writer, sheet_name='Email Log', index=False)
            
#             workbook = writer.book
#             worksheet = writer.sheets['Email Log']
            
#             for column in worksheet.columns:
#                 max_length = 0
#                 column_letter = column[0].column_letter
#                 for cell in column:
#                     try:
#                         cell_len = len(str(cell.value))
#                         if cell_len > max_length:
#                             max_length = cell_len
#                     except:
#                         pass
#                 adjusted_width = min(max_length + 2, 60)
#                 worksheet.column_dimensions[column_letter].width = adjusted_width
            
#             from openpyxl.styles import PatternFill, Font, Alignment
#             green_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
#             red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
#             header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            
#             for cell in worksheet[1]:
#                 cell.fill = header_fill
#                 cell.font = Font(color='FFFFFF', bold=True, size=11)
#                 cell.alignment = Alignment(horizontal='center', vertical='center')
            
#             for row in range(2, len(df) + 2):
#                 status_cell = worksheet[f'C{row}']
#                 if status_cell.value == 'SUCCESS':
#                     status_cell.fill = green_fill
#                     status_cell.font = Font(color='006100', bold=True)
#                 elif status_cell.value == 'FAILED':
#                     status_cell.fill = red_fill
#                     status_cell.font = Font(color='9C0006', bold=True)
            
#             summary_data = {
#                 'Metric': ['Total Emails Sent', 'Total Failed', 'Total Processed', 
#                           'Success Rate', 'Session Start', 'Session End'],
#                 'Value': [
#                     success_count,
#                     failed_count,
#                     success_count + failed_count,
#                     f"{(success_count / (success_count + failed_count) * 100):.2f}%" if (success_count + failed_count) > 0 else "0%",
#                     self.session_start.strftime('%Y-%m-%d %H:%M:%S'),
#                     datetime.now().strftime('%Y-%m-%d %H:%M:%S')
#                 ]
#             }
            
#             summary_df = pd.DataFrame(summary_data)
#             summary_df.to_excel(writer, sheet_name='Summary', index=False)
            
#             summary_ws = writer.sheets['Summary']
#             for cell in summary_ws[1]:
#                 cell.fill = header_fill
#                 cell.font = Font(color='FFFFFF', bold=True, size=11)
            
#             summary_ws.column_dimensions['A'].width = 20
#             summary_ws.column_dimensions['B'].width = 30
        
#         print(f"✓ Excel report created: {self.excel_filename}")

# def is_gmail_limit_error(error_msg):
#     """Check if error is a Gmail sending limit error"""
#     error_str = str(error_msg).lower()
#     limit_keywords = [
#         'daily sending limit',
#         'daily user sending limit',
#         'sending quota exceeded',
#         'user sending quota exceeded',
#         '550 5.4.5'
#     ]
#     return any(keyword in error_str for keyword in limit_keywords)

# def send_emails_background(job_id, smtp_config, email_type, custom_subject, custom_body):
#     """Background task with smart Gmail limit handling"""
    
#     email_logger = EmailLogger(app.config['LOG_FOLDER'])
#     email_logger.log_session_start(len(recipients_data), len(email_accounts))
    
#     start_time = datetime.now()
    
#     results = {
#         'success': 0,
#         'failed': 0,
#         'errors': [],
#         'total': len(recipients_data),
#         'processed': 0,
#         'status': 'running'
#     }
    
#     background_jobs[job_id] = results
    
#     # Track emails sent per account
#     account_email_count = {i: 0 for i in range(len(email_accounts))}
#     account_index = 0
    
#     # Conservative limits
#     MAX_EMAILS_PER_ACCOUNT = 50  # Very conservative (Gmail allows 500/day but we play safe)
#     DELAY_BETWEEN_EMAILS = 3  # 3 seconds between emails
#     DELAY_AFTER_LIMIT = 5  # 5 seconds when switching accounts
    
#     smtp_host = smtp_config.get('smtp_host', 'smtp.gmail.com')
#     smtp_port = int(smtp_config.get('smtp_port', 587))
    
#     for i, recipient in enumerate(recipients_data):
#         recipient_email = recipient.get('Reviewer Email', recipient.get('reviewer_email', 'Unknown'))
#         recipient_name = recipient.get('Reviewer Name', recipient.get('reviewer_name', 'Unknown'))
#         order_id = recipient.get('Order ID', recipient.get('order_id', 'N/A'))
        
#         # Find an account that hasn't hit the limit
#         attempts = 0
#         max_attempts = len(email_accounts)
#         email_sent = False
        
#         while not email_sent and attempts < max_attempts:
#             # Check if current account has reached limit
#             if account_email_count[account_index] >= MAX_EMAILS_PER_ACCOUNT:
#                 old_account = email_accounts[account_index]['email']
                
#                 # Try next account
#                 original_index = account_index
#                 account_index = (account_index + 1) % len(email_accounts)
                
#                 # Check if all accounts are exhausted
#                 if all(count >= MAX_EMAILS_PER_ACCOUNT for count in account_email_count.values()):
#                     print(f"\n⚠️ All accounts have reached their limits!")
#                     print(f"⏸️ Waiting 120 seconds before resetting counters...\n")
#                     time.sleep(120)
#                     # Reset all counters
#                     account_email_count = {j: 0 for j in range(len(email_accounts))}
#                     account_index = 0
                
#                 new_account = email_accounts[account_index]['email']
#                 email_logger.log_account_switch(old_account, new_account, f"Reached {MAX_EMAILS_PER_ACCOUNT} email limit")
                
#                 time.sleep(DELAY_AFTER_LIMIT)
            
#             account = email_accounts[account_index]
            
#             try:
#                 # Generate email content
#                 if custom_subject and custom_body:
#                     subject = replace_placeholders(custom_subject, recipient)
#                     html_body = replace_placeholders(custom_body, recipient)
#                     text_body = html_body
#                 else:
#                     email_content = generate_html_email_template(recipient, email_type, account['name'])
#                     subject = email_content['subject']
#                     html_body = email_content['html']
#                     text_body = email_content['text']
                
#                 # Clean and encode email content to handle special characters
#                 def clean_text(text):
#                     """Remove or replace problematic characters"""
#                     if text is None:
#                         return ''
#                     # Replace non-breaking spaces and other problematic Unicode
#                     text = str(text).replace('\xa0', ' ').replace('\u200b', '')
#                     # Remove other invisible/problematic characters
#                     text = ''.join(char if ord(char) < 65536 else ' ' for char in text)
#                     return text
                
#                 # Clean all content
#                 subject_clean = clean_text(subject)
#                 text_body_clean = clean_text(text_body)
#                 html_body_clean = clean_text(html_body)
#                 recipient_email_clean = clean_text(recipient_email)
#                 account_name_clean = clean_text(account['name'])
#                 account_email_clean = clean_text(account['email'])
                
#                 # Create and send email with UTF-8 encoding
#                 msg = MIMEMultipart('alternative')
#                 msg['From'] = f"{account_name_clean} <{account_email_clean}>"
#                 msg['To'] = recipient_email_clean
#                 msg['Subject'] = subject_clean
                
#                 part1 = MIMEText(text_body_clean, 'plain', 'utf-8')
#                 part2 = MIMEText(html_body_clean, 'html', 'utf-8')
#                 msg.attach(part1)
#                 msg.attach(part2)
                
#                 with smtplib.SMTP(smtp_host, smtp_port) as server:
#                     server.starttls()
#                     server.login(account['email'], account['password'])
#                     server.send_message(msg)
                
#                 results['success'] += 1
#                 account_email_count[account_index] += 1
#                 email_sent = True
                
#                 email_logger.log_email_attempt(
#                     i, recipient_email, recipient_name, order_id,
#                     'SUCCESS', account_used=account['email']
#                 )
                
#                 # Small delay between emails
#                 time.sleep(DELAY_BETWEEN_EMAILS)
                
#             except Exception as e:
#                 error_msg = str(e)
                
#                 # Check if it's a Gmail limit error
#                 if is_gmail_limit_error(error_msg):
#                     print(f"\n⚠️ Gmail limit hit for {account['email']} at email #{account_email_count[account_index] + 1}")
                    
#                     # Mark this account as exhausted
#                     account_email_count[account_index] = MAX_EMAILS_PER_ACCOUNT
                    
#                     old_account = account['email']
#                     account_index = (account_index + 1) % len(email_accounts)
#                     new_account = email_accounts[account_index]['email']
                    
#                     email_logger.log_account_switch(old_account, new_account, "Gmail daily limit error detected")
                    
#                     attempts += 1
#                     time.sleep(DELAY_AFTER_LIMIT)
#                     # Don't log as failed yet, will retry with next account
#                     continue
                    
#                 else:
#                     # Other error - log and move on
#                     results['failed'] += 1
#                     results['errors'].append({
#                         'row': i + 1,
#                         'recipient': recipient_email,
#                         'error': error_msg
#                     })
                    
#                     email_logger.log_email_attempt(
#                         i, recipient_email, recipient_name, order_id,
#                         'FAILED', error=error_msg, account_used=account.get('email', 'Unknown')
#                     )
                    
#                     email_sent = True  # Don't retry for non-limit errors
#                     attempts += 1
        
#         # If we exhausted all attempts
#         if not email_sent:
#             results['failed'] += 1
#             results['errors'].append({
#                 'row': i + 1,
#                 'recipient': recipient_email,
#                 'error': 'All accounts exhausted their daily limits'
#             })
            
#             email_logger.log_email_attempt(
#                 i, recipient_email, recipient_name, order_id,
#                 'FAILED', error='All accounts exhausted', account_used='N/A'
#             )
        
#         # Update progress
#         results['processed'] = i + 1
#         background_jobs[job_id] = results
    
#     # Calculate total time and log summary
#     end_time = datetime.now()
#     total_time = (end_time - start_time).total_seconds()
    
#     email_logger.log_session_summary(results['success'], results['failed'], total_time)
    
#     # Mark job as completed
#     results['status'] = 'completed'
#     results['log_files'] = {
#         'text_log': os.path.basename(email_logger.log_filename),
#         'excel_report': os.path.basename(email_logger.excel_filename)
#     }
#     results['total_time'] = total_time
    
#     background_jobs[job_id] = results
    
#     print(f"\n✅ Background job {job_id} completed!")

# @app.route('/')
# def index():
#     return render_template('index.html')

# @app.route('/api/upload-accounts', methods=['POST'])
# def upload_accounts():
#     try:
#         if 'file' not in request.files:
#             return jsonify({'error': 'No file provided'}), 400
        
#         file = request.files['file']
#         if file.filename == '':
#             return jsonify({'error': 'No file selected'}), 400
        
#         df = pd.read_excel(file)
#         df.columns = df.columns.str.strip().str.lower()
#         df = df.fillna('')
        
#         global email_accounts
#         email_accounts = []
        
#         for _, row in df.iterrows():
#             account = {
#                 'email': str(row.get('email', '')).strip(),
#                 'password': str(row.get('app password', row.get('password', ''))).strip(),
#                 'name': str(row.get('sender name', row.get('name', 'BrandCrafter Team'))).strip()
#             }
            
#             if account['email'] and account['password'] and account['email'] != 'nan' and account['password'] != 'nan':
#                 email_accounts.append(account)
        
#         if not email_accounts:
#             return jsonify({'error': 'No valid accounts found'}), 400
        
#         return jsonify({
#             'success': True,
#             'count': len(email_accounts),
#             'accounts': [{'email': acc['email'], 'name': acc['name']} for acc in email_accounts]
#         })
    
#     except Exception as e:
#         return jsonify({'error': str(e)}), 500

# @app.route('/api/upload-recipients', methods=['POST'])
# def upload_recipients():
#     try:
#         if 'file' not in request.files:
#             return jsonify({'error': 'No file provided'}), 400
        
#         file = request.files['file']
#         if file.filename == '':
#             return jsonify({'error': 'No file selected'}), 400
        
#         # Read Excel file with proper encoding
#         df = pd.read_excel(file, dtype=str)
#         df.columns = df.columns.str.strip()
#         df = df.fillna('')
        
#         global recipients_data
#         recipients_data = df.to_dict('records')
        
#         # Clean all data - remove problematic Unicode characters
#         for recipient in recipients_data:
#             for key, value in recipient.items():
#                 if pd.isna(value) or value == 'nan':
#                     recipient[key] = ''
#                 else:
#                     # Clean Unicode characters
#                     clean_value = str(value).replace('\xa0', ' ').replace('\u200b', '').strip()
#                     recipient[key] = clean_value
        
#         return jsonify({
#             'success': True,
#             'count': len(recipients_data),
#             'data': recipients_data
#         })
    
#     except Exception as e:
#         return jsonify({'error': str(e)}), 500

# @app.route('/api/send-bulk-emails', methods=['POST'])
# def send_bulk_emails():
#     try:
#         data = request.json
        
#         if not email_accounts:
#             return jsonify({'error': 'No email accounts loaded'}), 400
        
#         if not recipients_data:
#             return jsonify({'error': 'No recipients loaded'}), 400
        
#         job_id = f"job_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        
#         smtp_config = {
#             'smtp_host': data.get('smtp_host', 'smtp.gmail.com'),
#             'smtp_port': data.get('smtp_port', 587)
#         }
        
#         email_type = data.get('email_type', 'pending')
#         custom_subject = data.get('custom_subject', '')
#         custom_body = data.get('custom_body', '')
        
#         thread = threading.Thread(
#             target=send_emails_background,
#             args=(job_id, smtp_config, email_type, custom_subject, custom_body)
#         )
#         thread.daemon = True
#         thread.start()
        
#         return jsonify({
#             'success': True,
#             'job_id': job_id,
#             'message': f'Email sending started. Limit: 50 emails per account. Total: {len(recipients_data)}',
#             'total_emails': len(recipients_data)
#         })
    
#     except Exception as e:
#         return jsonify({'error': str(e)}), 500

# @app.route('/api/job-status/<job_id>')
# def job_status(job_id):
#     if job_id not in background_jobs:
#         return jsonify({'error': 'Job not found'}), 404
    
#     job = background_jobs[job_id]
#     progress_percentage = (job['processed'] / job['total'] * 100) if job['total'] > 0 else 0
    
#     return jsonify({
#         'job_id': job_id,
#         'status': job['status'],
#         'total': job['total'],
#         'processed': job['processed'],
#         'success': job['success'],
#         'failed': job['failed'],
#         'progress': round(progress_percentage, 2),
#         'errors': job.get('errors', [])[-5:],
#         'log_files': job.get('log_files', {}),
#         'total_time': job.get('total_time', 0)
#     })

# @app.route('/api/download-log/<filename>')
# def download_log(filename):
#     try:
#         log_path = os.path.join(app.config['LOG_FOLDER'], filename)
#         if os.path.exists(log_path):
#             return send_file(log_path, as_attachment=True)
#         return jsonify({'error': 'File not found'}), 404
#     except Exception as e:
#         return jsonify({'error': str(e)}), 500

# @app.route('/api/list-logs')
# def list_logs():
#     try:
#         log_files = []
#         for filename in os.listdir(app.config['LOG_FOLDER']):
#             if filename.endswith(('.txt', '.xlsx')):
#                 filepath = os.path.join(app.config['LOG_FOLDER'], filename)
#                 log_files.append({
#                     'filename': filename,
#                     'size': f"{os.path.getsize(filepath) / 1024:.2f} KB",
#                     'created': datetime.fromtimestamp(os.path.getctime(filepath)).strftime('%Y-%m-%d %H:%M:%S'),
#                     'type': 'Excel Report' if filename.endswith('.xlsx') else 'Text Log'
#                 })
        
#         log_files.sort(key=lambda x: x['created'], reverse=True)
#         return jsonify({'logs': log_files})
#     except Exception as e:
#         return jsonify({'error': str(e)}), 500

# def replace_placeholders(text, recipient):
#     clean_recipient = {str(k).strip().lower(): v for k, v in recipient.items()}
    
#     def get_value(*keys):
#         for key in keys:
#             value = clean_recipient.get(key.lower())
#             if value and str(value).strip() and str(value).lower() != 'nan':
#                 return value
#         return ''
    
#     replacements = {
#         '{name}': get_value('reviewer name', 'name'),
#         '{orderId}': get_value('order id', 'orderid'),
#         '{brand}': get_value('brand'),
#         '{orderDate}': get_value('order date', 'orderdate'),
#         '{closingDate}': get_value('closing date', 'submission deadline'),
#         '{mediator}': get_value('mediator name', 'mediator')
#     }
    
#     for placeholder, value in replacements.items():
#         text = text.replace(placeholder, str(value))
    
#     return text

# from urllib.parse import quote

# def format_date(date_str):
#     """Format date to dd/mm/yyyy hh:mm:ss"""
#     if not date_str or date_str == '':
#         return ''
#     try:
#         from datetime import datetime as dt
#         if isinstance(date_str, str):
#             for fmt in ['%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y %H:%M:%S', '%d/%m/%Y', '%m/%d/%Y']:
#                 try:
#                     d = dt.strptime(date_str, fmt)
#                     return d.strftime('%d/%m/%Y %H:%M:%S')
#                 except:
#                     continue
#         elif hasattr(date_str, 'strftime'):
#             return date_str.strftime('%d/%m/%Y %H:%M:%S')
#     except:
#         pass
#     return str(date_str)

# def format_deadline_date(date_str):
#     """Format date to DD Mon YYYY"""
#     if not date_str or date_str == '':
#         return ''
#     try:
#         from datetime import datetime as dt
#         if isinstance(date_str, str):
#             for fmt in ['%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y %H:%M:%S', '%d/%m/%Y', '%m/%d/%Y']:
#                 try:
#                     d = dt.strptime(date_str, fmt)
#                     return d.strftime('%d %b %Y')
#                 except:
#                     continue
#         elif hasattr(date_str, 'strftime'):
#             return date_str.strftime('%d %b %Y')
#     except:
#         pass
#     return str(date_str)

# def generate_html_email_template(recipient, email_type, sender_name):
#     """Generate HTML email template with prefilled Google Form link"""
    
#     # Helper to clean text
#     def clean_text(text):
#         if not text or text == '':
#             return ''
#         # Remove non-breaking spaces and other problematic Unicode
#         text = str(text).replace('\xa0', ' ').replace('\u200b', '').strip()
#         return text
    
#     # Normalize keys
#     clean_recipient = {str(k).strip().lower(): clean_text(v) for k, v in recipient.items()}
    
#     def get_value(*keys):
#         for key in keys:
#             value = clean_recipient.get(key.lower())
#             if value and value != '' and value.lower() != 'nan':
#                 return value
#         return ''
    
#     # Extract values
#     order_id = get_value('order id', 'orderid')
#     reviewer_name = get_value('reviewer name', 'name')
#     brand = get_value('brand')
#     order_date_raw = get_value('order date', 'orderdate')
#     closing_date_raw = get_value('closing date', 'submission deadline')
#     mediator = get_value('mediator name', 'mediator')
#     form_link = get_value('form link', 'formlink')
#     reviewer_email = get_value('reviewer email', 'email')
    
#     # Format dates
#     order_date = format_date(order_date_raw)
#     closing_date = format_deadline_date(closing_date_raw)
#     first_name = reviewer_name.split()[0] if reviewer_name else 'Valued Customer'
    
#     # Build prefilled Google Form URL
#     form_url = ''
#     if form_link:
#         # Google Forms prefill format: entry.FIELD_ID=VALUE
#         params = []
        
#         # Add all available data as prefill parameters
#         if order_id:
#             params.append(f'entry.1234567890={quote(str(order_id))}')  # Replace 1234567890 with actual entry ID
#         if reviewer_name:
#             params.append(f'entry.9876543210={quote(str(reviewer_name))}')  # Replace with actual entry ID
#         if reviewer_email:
#             params.append(f'entry.1111111111={quote(str(reviewer_email))}')  # Replace with actual entry ID
#         if brand:
#             params.append(f'entry.2222222222={quote(str(brand))}')  # Replace with actual entry ID
#         if order_date:
#             params.append(f'entry.3333333333={quote(str(order_date))}')  # Replace with actual entry ID
#         if mediator:
#             params.append(f'entry.4444444444={quote(str(mediator))}')  # Replace with actual entry ID
        
#         # Combine form link with parameters
#         separator = '&' if '?' in form_link else '?'
#         form_url = f"{form_link}{separator}{'&'.join(params)}" if params else form_link
    
#     # Email content based on type
#     if email_type == 'pending':
#         subject = f"Action Required: Your Refund Form is Still Pending"
#         status_color = "#FF9500"
#         status_text = "PENDING"
#         status_icon = "⏳"
#         main_message = f"Your <strong>refund form</strong> is still pending submission for Order ID <strong>{order_id}</strong>. Please find the attached order details below and submit your refund form today."
#         deadline_text = f"The deadline to submit the refund form is <strong>{closing_date}</strong>"
#         action_text = "Please complete your submission at your earliest convenience to avoid any delays in processing your refund."
#     else:
#         subject = f"Important: Your Refund Form has been Rejected"
#         status_color = "#dc3545"
#         status_text = "REJECTED"
#         status_icon = "❌"
#         main_message = f"We regret to inform you that your refund form submission for Order ID <strong>{order_id}</strong> has been rejected."
#         deadline_text = "Please review the submission guidelines carefully and resubmit your form with the necessary corrections."
#         action_text = "If you need clarification on why your form was rejected, please contact your assigned mediator."
    
#     # Build submit button (only for pending with form link)
#     submit_button_html = ''
#     if email_type == 'pending' and form_url:
#         submit_button_html = f'''
#                         <tr>
#                             <td style="padding: 0 30px 30px 30px; background-color: #ffffff; text-align: center;">
#                                 <a href="{form_url}" style="display: inline-block; padding: 16px 40px; background: linear-gradient(135deg, #FF9500 0%, #FF7700 100%); color: #ffffff; text-decoration: none; border-radius: 30px; font-weight: 700; font-size: 16px; box-shadow: 0 4px 12px rgba(255, 149, 0, 0.3); text-align: center; min-width: 200px;">
#                                     📝 Submit Refund Form Now
#                                 </a>
#                                 <p style="margin: 12px 0 0 0; color: #999999; font-size: 12px; font-style: italic;">
#                                     Click the button above - your details will be automatically filled
#                                 </p>
#                             </td>
#                         </tr>'''
    
#     # HTML template
#     html_body = f'''<!DOCTYPE html>
# <html>
# <head>
#     <meta charset="UTF-8">
#     <meta name="viewport" content="width=device-width, initial-scale=1.0">
# </head>
# <body style="margin: 0; padding: 0; font-family: 'Segoe UI', Arial, sans-serif; background-color: #f4f7fa;">
#     <table role="presentation" style="width: 100%; border-collapse: collapse; background-color: #f4f7fa;">
#         <tr>
#             <td align="center" style="padding: 30px 15px;">
#                 <table role="presentation" style="max-width: 600px; width: 100%; border-collapse: collapse; background-color: #ffffff; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.08); overflow: hidden;">
                    
#                     <tr>
#                         <td style="padding: 35px 30px; text-align: center; background: linear-gradient(135deg, #1a1a1a 0%, #2d2d2d 100%); border-bottom: 4px solid #FF9500;">
#                             <h1 style="margin: 0; font-size: 32px; font-weight: 700; letter-spacing: 1px;">
#                                 <span style="color: #ffffff;">Brand</span><span style="color: #FF9500;">Crafter</span>
#                             </h1>
#                         </td>
#                     </tr>
                    
#                     <tr>
#                         <td style="padding: 25px 30px; background-color: #f8f9fb; border-bottom: 1px solid #e1e5eb;">
#                             <h2 style="margin: 0; color: #2c3e50; font-size: 20px; text-align: center; font-weight: 600;">Update on Your Order</h2>
#                         </td>
#                     </tr>
                    
#                     <tr>
#                         <td style="padding: 30px 30px 20px 30px; background-color: #ffffff;">
#                             <p style="margin: 0; color: #2c3e50; font-size: 16px; line-height: 1.6; font-weight: 500;">
#                                 Hello <strong style="color: #1a1a1a;">{first_name}</strong>,
#                             </p>
#                         </td>
#                     </tr>
                    
#                     <tr>
#                         <td style="padding: 0 30px 25px 30px; background-color: #ffffff;">
#                             <div style="padding: 20px 24px; background-color: #fffbf0; border-left: 5px solid {status_color}; border-radius: 6px; box-shadow: 0 2px 6px rgba(0,0,0,0.05);">
#                                 <p style="margin: 0; color: #5a4d2e; font-size: 15px; line-height: 1.7;">
#                                     {main_message}
#                                 </p>
#                             </div>
#                         </td>
#                     </tr>
                    
#                     <tr>
#                         <td style="padding: 0 30px 30px 30px; background-color: #ffffff;">
#                             <div style="padding: 20px; background: linear-gradient(135deg, #fff5f5 0%, #ffe8e8 100%); border: 2px solid {status_color}; border-radius: 10px; text-align: center; box-shadow: 0 3px 8px rgba(0,0,0,0.06);">
#                                 <p style="margin: 0 0 8px 0; color: {status_color}; font-size: 20px; font-weight: 700;">
#                                     {status_icon} {status_text}
#                                 </p>
#                                 <p style="margin: 0; color: #5a5a5a; font-size: 14px; line-height: 1.5;">
#                                     {deadline_text}
#                                 </p>
#                             </div>
#                         </td>
#                     </tr>
                    
#                     <tr>
#                         <td style="padding: 0 30px 20px 30px; background-color: #ffffff;">
#                             <div style="background-color: #f8f9fb; padding: 4px 0; border-radius: 8px 8px 0 0;">
#                                 <h3 style="margin: 0; padding: 16px 20px; color: #2c3e50; font-size: 18px; font-weight: 600; text-align: center; background-color: #e8ecf1; border-radius: 8px 8px 0 0;">
#                                     📋 Order Details
#                                 </h3>
#                             </div>
                            
#                             <table style="width: 100%; border-collapse: collapse; background-color: #ffffff; border: 1px solid #e1e5eb; border-top: none; border-radius: 0 0 8px 8px; overflow: hidden;">
#                                 <tr style="background-color: #fafbfc;">
#                                     <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb; width: 35%;">
#                                         <span style="color: #6c757d; font-size: 13px; font-weight: 500; display: block;">Order ID</span>
#                                     </td>
#                                     <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb; width: 65%;">
#                                         <span style="color: #1a1a1a; font-size: 13px; font-weight: 600; word-break: break-all; display: block; text-align: right;">{order_id}</span>
#                                     </td>
#                                 </tr>
#                                 <tr style="background-color: #ffffff;">
#                                     <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb;">
#                                         <span style="color: #6c757d; font-size: 13px; font-weight: 500; display: block;">Reviewer</span>
#                                     </td>
#                                     <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb;">
#                                         <span style="color: #1a1a1a; font-size: 13px; word-break: break-word; display: block; text-align: right;">{reviewer_name}</span>
#                                     </td>
#                                 </tr>
#                                 <tr style="background-color: #fafbfc;">
#                                     <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb;">
#                                         <span style="color: #6c757d; font-size: 13px; font-weight: 500; display: block;">Brand</span>
#                                     </td>
#                                     <td style="padding: 14px 20px; border-bottom: 1px solid #e1e5eb;">
#                                         <span style="color: #FF9500; font-size: 13px; font-weight: 700; display: block; text-align: right;">{brand}</span>
#                                     </td>
#                                 </tr>
#                                 <tr style="background-color: #ffffff;">
#                                     <td style="padding: 14px 20px;">
#                                         <span style="color: #6c757d; font-size: 13px; font-weight: 500; display: block;">Mediator</span>
#                                     </td>
#                                     <td style="padding: 14px 20px;">
#                                         <span style="color: #1a1a1a; font-size: 13px; word-break: break-word; display: block; text-align: right;">{mediator}</span>
#                                     </td>
#                                 </tr>
#                             </table>
#                         </td>
#                     </tr>
                    
#                     <tr>
#                         <td style="padding: 25px 30px 20px 30px; background-color: #ffffff;">
#                             <p style="margin: 0; color: #5a5a5a; font-size: 15px; line-height: 1.7;">
#                                 {action_text}
#                             </p>
#                         </td>
#                     </tr>
                    
#                     {submit_button_html}
                    
#                     <tr>
#                         <td style="padding: 0 30px 30px 30px; background-color: #ffffff;">
#                             <div style="padding: 20px 24px; background: linear-gradient(135deg, #e3f2fd 0%, #f0f7ff 100%); border-radius: 8px; border: 1px solid #90caf9; box-shadow: 0 2px 6px rgba(0,0,0,0.04);">
#                                 <p style="margin: 0 0 8px 0; color: #1976d2; font-size: 14px; font-weight: 600;">
#                                     💬 Need Assistance?
#                                 </p>
#                                 <p style="margin: 0; color: #424242; font-size: 13px; line-height: 1.6;">
#                                     Contact your mediator: <strong style="color: #0d47a1; word-break: break-word;">{mediator}</strong>
#                                 </p>
#                             </div>
#                         </td>
#                     </tr>
                    
#                     <tr>
#                         <td style="padding: 0 30px 30px 30px; background-color: #ffffff;">
#                             <p style="margin: 0; color: #dc3545; font-size: 12px; text-align: center; font-style: italic; padding: 12px; background-color: #fff5f5; border-radius: 6px;">
#                                 ⚠️ This email is for contact purposes only
#                             </p>
#                         </td>
#                     </tr>
                    
#                     <tr>
#                         <td style="padding: 25px 30px; background-color: #f8f9fb; text-align: center; border-top: 1px solid #e1e5eb;">
#                             <h2 style="margin: 0 0 8px 0; font-size: 26px; font-weight: 700; letter-spacing: 0.5px;">
#                                 <span style="color: #1a1a1a;">Brand</span><span style="color: #FF9500;">Crafter</span>
#                             </h2>
#                         </td>
#                     </tr>
                    
#                     <tr>
#                         <td style="padding: 20px 30px; background-color: #2c3e50; text-align: center;">
#                             <p style="margin: 0; color: #ecf0f1; font-size: 12px;">
#                                 © 2025 <strong style="color: #ffffff;">BrandCrafter</strong>. All rights reserved.
#                             </p>
#                         </td>
#                     </tr>
                    
#                 </table>
#             </td>
#         </tr>
#     </table>
# </body>
# </html>'''
    
#     # Plain text version
#     text_body = f"""Hello {first_name},

# {main_message}

# {status_icon} Status: {status_text}

# {deadline_text}

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# Order Details:
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

# Order ID:        {order_id}
# Reviewer Name:   {reviewer_name}
# Brand:           {brand}
# Mediator:        {mediator}

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

# {action_text}

# {"Submit Form (Your details will be prefilled): " + form_url if form_url else ""}

# For any further assistance, contact your mediator: {mediator}

# This email is for contact purposes only.

# Best regards,
# BrandCrafter Team"""
    
#     return {'subject': subject, 'html': html_body, 'text': text_body}

# if __name__ == '__main__':
#     app.run(debug=True, host='0.0.0.0', port=5000)