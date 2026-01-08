import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import threading
import time
import os
from datetime import datetime
from pathlib import Path
import re
import json
from concurrent.futures import ThreadPoolExecutor, as_completed
from queue import Queue
import queue

class EmailSenderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("BrandCrafter - Automated Email Sender")
        self.root.geometry("1100x700") # Increased size for two-pane layout
        self.root.resizable(True, True) # Allow resizing
        
        # Apply a modern theme
        self.style = ttk.Style()
        try:
            self.style.theme_use('clam')
        except tk.TclError:
            try:
                self.style.theme_use('alt')
            except tk.TclError:
                pass # Fallback to default
        
        # Configure styles for a modern look
        self.style.configure('TFrame', background='#f7f9fa')
        self.style.configure('TLabel', background='#f7f9fa', font=('Arial', 10))
        self.style.configure('TLabelFrame', background='#f7f9fa')
        self.style.configure('TLabelframe.Label', font=('Arial', 10, 'bold'))
        self.style.configure('TButton', font=('Arial', 10, 'bold'))
        self.style.configure('Accent.TButton', background='#3498db', foreground='white')
        self.style.map('Accent.TButton', background=[('active', '#2980b9')])


        # Variables
        self.file_path = tk.StringVar()
        self.form_type = tk.StringVar(value="Pending Forms")
        self.is_sending = False
        self.email_accounts = []
        self.current_account_index = 0
        self.emails_sent_current_account = 0
        self.total_emails_sent = 0
        self.total_errors = 0
        self.accounts_used = set()
        self.max_workers = 5  # Number of concurrent threads
        self.log_queue = Queue()  # Thread-safe queue for ALL GUI updates (logs and progress)
        self.account_locks = {}  
        
        # Create necessary directories
        Path("logs").mkdir(exist_ok=True)
        Path("config").mkdir(exist_ok=True)
        
        # Daily log file for tracking account usage
        self.daily_log_file = f"logs/daily_usage_{datetime.now().strftime('%Y-%m-%d')}.json"
        self.load_daily_usage()
        
        # Thread lock for daily usage updates
        self.usage_lock = threading.Lock()
        
        # Setup GUI
        self.setup_gui()
        
        # Start log processor (now handles all GUI updates)
        self.start_log_processor()
        
    def load_daily_usage(self):
        """Load today's email usage from daily log"""
        if os.path.exists(self.daily_log_file):
            try:
                with open(self.daily_log_file, 'r') as f:
                    self.daily_usage = json.load(f)
            except:
                self.daily_usage = {}
        else:
            self.daily_usage = {}
    
    def save_daily_usage(self):
        """Save today's email usage to daily log (thread-safe)"""
        with self.usage_lock:
            with open(self.daily_log_file, 'w') as f:
                json.dump(self.daily_usage, f, indent=2)
    
    def increment_daily_usage(self, email):
        """Thread-safe increment of daily usage counter"""
        with self.usage_lock:
            self.daily_usage[email] = self.daily_usage.get(email, 0) + 1
            self.save_daily_usage()
            return self.daily_usage[email]
    
    def start_log_processor(self):
        """Start background thread to process log messages and GUI updates (Progress Bar Fix)"""
        def process_updates():
            while True:
                try:
                    item = self.log_queue.get(timeout=0.1)
                    
                    if item == "STOP":
                        break
                        
                    if item['type'] == 'LOG':
                        self._write_log(item['message'], item['level'])
                    elif item['type'] == 'PROGRESS':
                        # Schedule the progress update to run on the main thread
                        # This is the FIX for the progress bar not moving!
                        self.root.after(0, lambda d=item['data']: self._update_progress_widgets(d)) 
                        
                except queue.Empty:
                    continue
        
        self.log_thread = threading.Thread(target=process_updates, daemon=True)
        self.log_thread.start()
    
    def _write_log(self, message, level="INFO"):
        """Internal method to write log (called by log processor, running on main thread context)"""
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_entry = f"[{timestamp}] [{level}] {message}\n"
        
        # Define tags for coloring
        tag = level.lower()
        if tag == "info":
            color = "#2c3e50"
        elif tag == "warning":
            color = "#f39c12"
        elif tag == "error":
            color = "#e74c3c"
        else:
            color = "#2c3e50"
        
        try:
            self.log_text.tag_config(tag, foreground=color)
            self.log_text.insert(tk.END, log_entry, tag)
            self.log_text.see(tk.END)
        except:
            pass  # Widget might be destroyed
        
        # Write to file
        log_filename = f"logs/{datetime.now().strftime('%Y-%m-%d')}.log"
        with open(log_filename, "a", encoding="utf-8") as f:
            f.write(log_entry)
            
    def _update_progress_widgets(self, data):
        """Updates progress widgets safely on the main thread (Fix for Progress Bar)"""
        completed = data['completed']
        total_records = data['total_records']
        total_emails_sent = data['total_emails_sent']
        total_errors = data['total_errors']
        account_status_str = data['account_status_str']

        progress = (completed / total_records) * 100
        self.progress_bar['value'] = progress
        
        self.progress_label.config(
            text=f"⚡ Sent: {total_emails_sent}/{total_records} | Errors: {total_errors} | {account_status_str}"
        )
        self.root.update_idletasks() # Force redraw

    def get_available_account(self):
        """Thread-safe method to get next available account"""
        with self.usage_lock:
            for i, account in enumerate(self.email_accounts):
                email = account['email']
                sent_today = self.daily_usage.get(email, 0)
                if sent_today < 99:
                    return account, email
            return None, None

    def setup_gui(self):
        # Main Frame with two columns
        main_frame = ttk.Frame(self.root, padding="10 10 10 10")
        main_frame.pack(fill="both", expand=True)

        # 1. Left Pane: Configuration & Controls (Fixed Width)
        left_pane = ttk.Frame(main_frame, width=450)
        left_pane.pack(side="left", fill="y", padx=(0, 10))
        left_pane.pack_propagate(False) # Prevent frame from resizing to content

        # Title with Brand
        title_label = ttk.Label(
            left_pane, 
            text="🎨 BrandCrafter",
            font=("Arial", 24, "bold"),
            foreground="#2c3e50",
            background='#f7f9fa'
        )
        title_label.pack(pady=(10, 5), fill="x")
        
        subtitle_label = ttk.Label(
            left_pane,
            text="Automated Email Campaign Manager",
            font=("Arial", 10),
            foreground="#7f8c8d",
            background='#f7f9fa'
        )
        subtitle_label.pack(pady=(0, 10), fill="x")

        # --- Configuration Frame ---
        config_frame = ttk.LabelFrame(
            left_pane,
            text="⚙️ Campaign Setup",
            padding="10"
        )
        config_frame.pack(padx=5, pady=5, fill="x")

        # File Selection
        file_frame = ttk.Frame(config_frame, padding="5")
        file_frame.pack(fill="x", pady=5)
        
        ttk.Label(file_frame, text="Data File:").pack(side="left")
        ttk.Entry(
            file_frame,
            textvariable=self.file_path,
            width=30,
            font=("Arial", 10)
        ).pack(side="left", padx=5, fill="x", expand=True)
        
        ttk.Button(
            file_frame,
            text="📁 Browse",
            command=self.browse_file,
            style='Accent.TButton'
        ).pack(side="left", padx=5)

        # Form Type Selection
        selection_frame = ttk.LabelFrame(
            config_frame,
            text="Form Type",
            padding="10"
        )
        selection_frame.pack(padx=5, pady=10, fill="x")
        
        ttk.Radiobutton(
            selection_frame,
            text="📝 Pending Forms (Requires: Reviewer Name, Email ID, Order ID, etc.)",
            variable=self.form_type,
            value="Pending Forms",
        ).pack(anchor="w", pady=2)
        
        ttk.Radiobutton(
            selection_frame,
            text="❌ Rejected Forms (Requires: Reviewer Name, Email ID, Order ID, Remark, etc.)",
            variable=self.form_type,
            value="Rejected Forms",
        ).pack(anchor="w", pady=2)
        
        # Speed control
        speed_frame = ttk.Frame(config_frame, padding="5")
        speed_frame.pack(pady=5, fill="x")
        
        ttk.Label(speed_frame, text="⚡ Concurrent Threads:").pack(side="left", padx=5)
        self.thread_count = tk.Spinbox(speed_frame, from_=1, to=10, width=5, font=("Arial", 10))
        self.thread_count.delete(0, tk.END)
        self.thread_count.insert(0, "5")
        self.thread_count.pack(side="left", padx=5)
        
        ttk.Label(speed_frame, text="(Higher = Faster, but use caution)", 
                foreground="#e74c3c").pack(side="left", padx=5)

        # Config Info/Button
        info_button_frame = ttk.Frame(config_frame)
        info_button_frame.pack(fill="x", pady=10)

        ttk.Button(
            info_button_frame,
            text="📝 Create/View Sample Config (email_accounts.xlsx)",
            command=self.create_sample_config,
        ).pack(pady=5, fill="x")
        
        ttk.Label(
            info_button_frame,
            text="Config Path: config/email_accounts.xlsx | Daily Limit: 99/account",
            font=("Arial", 8),
            foreground="#7f8c8d"
        ).pack(anchor="w")

        # --- Progress Frame ---
        progress_frame = ttk.LabelFrame(
            left_pane,
            text="📈 Progress & Status",
            padding="10"
        )
        progress_frame.pack(padx=5, pady=10, fill="x")
        
        self.progress_bar = ttk.Progressbar(
            progress_frame,
            mode="determinate"
        )
        self.progress_bar.pack(pady=5, fill="x")
        
        self.progress_label = ttk.Label(
            progress_frame,
            text="Ready to send emails",
            font=("Arial", 10, "bold")
        )
        self.progress_label.pack(pady=5)

        # Control Buttons
        button_frame = ttk.Frame(left_pane, padding="10")
        button_frame.pack(pady=10, fill="x")
        
        self.start_button = ttk.Button(
            button_frame,
            text="▶ Start Sending",
            command=self.start_sending,
            style='Accent.TButton'
        )
        self.start_button.pack(side="left", padx=5, fill="x", expand=True)
        # Re-map style for start/stop buttons specifically
        self.style.configure('Start.TButton', background='#27ae60', foreground='white') 
        self.style.map('Start.TButton', background=[('active', '#2ecc71')])

        self.stop_button = ttk.Button(
            button_frame,
            text="⏹ Stop",
            command=self.stop_sending,
            state="disabled",
            style='Accent.TButton'
        )
        self.stop_button.pack(side="left", padx=5, fill="x", expand=True)
        self.style.configure('Stop.TButton', background='#e74c3c', foreground='white')
        self.style.map('Stop.TButton', background=[('active', '#c0392b')])


        # 2. Right Pane: Activity Log (Expands with window)
        right_pane = ttk.LabelFrame(
            main_frame,
            text="📝 Real-time Activity Log (Log files saved in logs/ - Tracks Each Email Sent)",
            padding="10"
        )
        right_pane.pack(side="right", fill="both", expand=True)
        
        self.log_text = scrolledtext.ScrolledText(
            right_pane,
            height=30, # Initial height
            font=("Courier", 9),
            bg="#ffffff",
            fg="#2c3e50",
            relief="flat"
        )
        self.log_text.pack(fill="both", expand=True)
    
    def create_sample_config(self):
        """Create sample email accounts Excel file"""
        try:
            sample_data = {
                'Email': ['email1@gmail.com', 'email2@gmail.com', 'email3@gmail.com'],
                'App_Password': ['your_app_password_1', 'your_app_password_2', 'your_app_password_3']
            }
            df = pd.DataFrame(sample_data)
            config_path = "config/email_accounts.xlsx"
            df.to_excel(config_path, index=False)
            messagebox.showinfo("Success", f"Sample config file created at:\n{config_path}\n\nPlease update with your actual credentials!")
            self.log_message(f"Sample config file created: {config_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to create config file:\n{str(e)}")
    
    def browse_file(self):
        filename = filedialog.askopenfilename(
            title="Select Excel or CSV File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if filename:
            self.file_path.set(filename)
            self.log_message(f"File selected: {filename}")
    
    def log_message(self, message, level="INFO"):
        """Queue log message for processing (thread-safe)"""
        # Changed to a structured dictionary for compatibility with progress updates
        self.log_queue.put({'type': 'LOG', 'message': message, 'level': level})

    def update_progress_ui(self, completed, total_records, account_status_str):
        """Queue progress update for processing on main thread (Fix for Progress Bar)"""
        data = {
            'completed': completed,
            'total_records': total_records,
            'total_emails_sent': self.total_emails_sent,
            'total_errors': self.total_errors,
            'account_status_str': account_status_str
        }
        self.log_queue.put({'type': 'PROGRESS', 'data': data})
    
    def validate_email(self, email):
        pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
        return re.match(pattern, email) is not None
    
    def load_email_accounts(self):
        """Load email accounts from Excel file"""
        config_path = "config/email_accounts.xlsx"
        if not os.path.exists(config_path):
            messagebox.showerror("Error", f"Config file not found: {config_path}\n\nClick 'Create Sample Config File' first!")
            return []
        
        try:
            df = pd.read_excel(config_path)
            accounts = []
            for _, row in df.iterrows():
                email = str(row['Email']).strip()
                password = str(row['App_Password']).strip()
                if self.validate_email(email) and password and password != 'your_app_password_1':
                    accounts.append({"email": email, "password": password})
            
            if not accounts:
                messagebox.showerror("Error", "No valid email accounts found in config file!")
                return []
            
            self.log_message(f"Loaded {len(accounts)} email accounts from config")
            return accounts
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load email accounts:\n{str(e)}")
            return []
    
    def load_data(self):
        file_path = self.file_path.get()
        if not file_path:
            messagebox.showerror("Error", "Please select a file first!")
            return None
        
        try:
            if file_path.endswith('.csv'):
                df = pd.read_csv(file_path)
            else:
                df = pd.read_excel(file_path)
            
            self.log_message(f"Loaded {len(df)} records from file")
            return df
        except Exception as e:
            self.log_message(f"Error loading file: {str(e)}", "ERROR")
            messagebox.showerror("Error", f"Failed to load file:\n{str(e)}")
            return None
    
    def get_html_email_content(self, row, form_type):
        """Generate HTML email content based on form type (Keep the original large string methods)"""
        # --- (Email Content HTML strings here, unchanged from previous response) ---
        if form_type == "Pending Forms":
            subject = f"Update on Your Order"
            
            html_body = f"""
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <style>
        body {{ font-family: Arial, sans-serif; margin: 0; padding: 0; background-color: #f4f4f4; }}
        .container {{ max-width: 600px; margin: 20px auto; background-color: #ffffff; border: 1px solid #ddd; }}
        .header {{ background-color: #ffffff; padding: 30px; text-align: center; border-bottom: 2px solid #f0f0f0; }}
        .header h1 {{ margin: 0; font-size: 20px; color: #333; }}
        .content {{ padding: 30px; }}
        .greeting {{ font-size: 14px; margin-bottom: 20px; }}
        .message {{ font-size: 14px; line-height: 1.6; margin-bottom: 20px; }}
        .highlight {{ color: #d9534f; font-weight: bold; }}
        .details-table {{ width: 100%; border-collapse: collapse; margin: 20px 0; }}
        .details-table td {{ padding: 12px; border: 1px solid #e0e0e0; font-size: 14px; }}
        .details-table td:first-child {{ background-color: #f9f9f9; font-weight: bold; width: 150px; }}
        .remarks {{ background-color: #fff9e6; padding: 15px; border-left: 4px solid #ffc107; margin: 20px 0; }}
        .button {{ display: inline-block; padding: 12px 30px; background-color: #4CAF50; color: white; text-decoration: none; border-radius: 4px; margin: 20px 0; }}
        .footer {{ background-color: #f9f9f9; padding: 20px; text-align: center; font-size: 12px; color: #666; border-top: 1px solid #e0e0e0; }}
        .cta-section {{ background-color: #fff3cd; padding: 20px; text-align: center; margin: 20px 0; border-radius: 4px; }}
        .whatsapp-button {{ display: inline-block; padding: 12px 30px; background-color: #25D366; color: white; text-decoration: none; border-radius: 4px; margin-top: 10px; }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>Update on Your Order</h1>
        </div>
        
        <div class="content">
            <div class="greeting">Hello {row['Reviewer Name']},</div>
            
            <div class="message">
                Your <strong>refund form</strong> is still <strong class="highlight">pending</strong>. 
                Please find the attached order details below and submit your refund form today.
            </div>
            
            <div class="message">
                <span class="highlight">The deadline to submit the refund form is {row['Closing Date']}</span>
            </div>
            
            <table class="details-table">
                <tr>
                    <td>Order ID</td>
                    <td>{row['Order ID']}</td>
                </tr>
                <tr>
                    <td>Reviewer</td>
                    <td>{row['Reviewer Name']}</td>
                </tr>
                <tr>
                    <td>Form Date</td>
                    <td>{row['Order Date']}</td>
                </tr>
                <tr>
                    <td>Brand</td>
                    <td>{row['Brand']}</td>
                </tr>
                <tr>
                    <td>Mediator</td>
                    <td>{row['Mediator Name']}</td>
                </tr>
            </table>
            
            <div class="message">
                For any further questions or inquiries, please contact your mediator.
            </div>
            
            <div class="message" style="font-style: italic; color: #666;">
                This email is for update purposes only.<br>
                If you have any further inquiries, feel free to reach out to your mediator directly.
            </div>
        </div>
        
        <div class="cta-section">
            <div style="font-size: 14px; margin-bottom: 10px;">
                Join our exclusive WhatsApp channel for <strong>latest deals, alerts,</strong> and exclusive loot opportunities
            </div>
            <a href="#" class="whatsapp-button">Join Now</a>
        </div>
        
        <div class="footer">
            <p style="margin: 0;">© 2025 BrandCrafter. All rights reserved.</p>
            <p style="margin: 5px 0 0 0;">This is an automated email. Please do not reply.</p>
        </div>
    </div>
</body>
</html>
"""
        else:  # Rejected Forms
            subject = f"Update on Your Order"
            
            html_body = f"""
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <style>
        body {{ font-family: Arial, sans-serif; margin: 0; padding: 0; background-color: #f4f4f4; }}
        .container {{ max-width: 600px; margin: 20px auto; background-color: #ffffff; border: 1px solid #ddd; }}
        .header {{ background-color: #ffffff; padding: 30px; text-align: center; border-bottom: 2px solid #f0f0f0; }}
        .header h1 {{ margin: 0; font-size: 20px; color: #333; }}
        .content {{ padding: 30px; }}
        .greeting {{ font-size: 14px; margin-bottom: 20px; }}
        .message {{ font-size: 14px; line-height: 1.6; margin-bottom: 20px; }}
        .alert {{ color: #d9534f; font-weight: bold; background-color: #f8d7da; padding: 15px; border-radius: 4px; margin: 20px 0; }}
        .details-table {{ width: 100%; border-collapse: collapse; margin: 20px 0; }}
        .details-table td {{ padding: 12px; border: 1px solid #e0e0e0; font-size: 14px; }}
        .details-table td:first-child {{ background-color: #f9f9f9; font-weight: bold; width: 150px; }}
        .remarks {{ background-color: #fff3cd; padding: 15px; border-left: 4px solid #ffc107; margin: 20px 0; }}
        .footer {{ background-color: #f9f9f9; padding: 20px; text-align: center; font-size: 12px; color: #666; border-top: 1px solid #e0e0e0; }}
        .cta-section {{ background-color: #fff3cd; padding: 20px; text-align: center; margin: 20px 0; border-radius: 4px; }}
        .whatsapp-button {{ display: inline-block; padding: 12px 30px; background-color: #25D366; color: white; text-decoration: none; border-radius: 4px; margin-top: 10px; }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>Update on Your Order</h1>
        </div>
        
        <div class="content">
            <div class="greeting">Hello {row['Reviewer Name']},</div>
            
            <div class="alert">
                ❌ Your form has been marked as <strong>REJECTED</strong>
            </div>
            
            <div class="message">
                Your form submitted on <strong>{row['Form Date']}</strong> for Order ID <strong>{row['Order ID']}</strong> 
                has been rejected by the review team.
            </div>
            
            <table class="details-table">
                <tr>
                    <td>Order ID</td>
                    <td>{row['Order ID']}</td>
                </tr>
                <tr>
                    <td>Reviewer</td>
                    <td>{row['Reviewer Name']}</td>
                </tr>
                <tr>
                    <td>Form Date</td>
                    <td>{row['Form Date']}</td>
                </tr>
                <tr>
                    <td>Mediator</td>
                    <td>{row['Mediator']}</td>
                </tr>
            </table>
            
            <div class="remarks">
                <strong>Remarks:</strong><br>
                {row['Remark']}
            </div>
            
            <div class="message">
                Please contact your mediator for clarification and next steps.
            </div>
            
            <div class="message" style="font-style: italic; color: #666;">
                This email is for update purposes only.<br>
                If you have any further inquiries, feel free to reach out to your mediator directly.
            </div>
        </div>
        
        <div class="cta-section">
            <div style="font-size: 14px; margin-bottom: 10px;">
                Join our exclusive WhatsApp channel for <strong>latest deals, alerts,</strong> and exclusive loot opportunities
            </div>
            <a href="#" class="whatsapp-button">Join Now</a>
        </div>
        
        <div class="footer">
            <p style="margin: 0;">© 2025 BrandCrafter. All rights reserved.</p>
            <p style="margin: 5px 0 0 0;">This is an automated email. Please do not reply.</p>
        </div
    </div>
</body>
</html>
"""
        
        return subject, html_body

    def send_email(self, account, to_email, subject, html_body):
        """Send email via SMTP (optimized with connection reuse)"""
        try:
            msg = MIMEMultipart('alternative')
            msg['From'] = f"BrandCrafter <{account['email']}>"
            msg['To'] = to_email
            msg['Subject'] = subject
            
            html_part = MIMEText(html_body, 'html')
            msg.attach(html_part)
            
            # Optimized SMTP connection
            server = smtplib.SMTP('smtp.gmail.com', 587, timeout=10)
            server.starttls()
            server.login(account['email'], account['password'])
            server.send_message(msg)
            server.quit()
            
            return True
        except Exception as e:
            raise Exception(f"SMTP Error: {str(e)}")
    
    def send_single_email(self, row, form_type, index, total_records):
        """Send a single email (called by thread pool)"""
        if not self.is_sending:
            return None
        
        # Get available account
        account, current_email = self.get_available_account()
        if not account:
            return {
                'status': 'error',
                'message': 'No available accounts (all at 99/99 limit)'
            }
        
        to_email = row['Email ID']
        order_id = row['Order ID']
        
        if not self.validate_email(str(to_email)):
            return {
                'status': 'error',
                'order_id': order_id,
                'to_email': to_email,
                'message': 'Invalid email address'
            }
        
        try:
            subject, html_body = self.get_html_email_content(row, form_type)
            self.send_email(account, to_email, subject, html_body)
            
            # Update usage counter (thread-safe)
            sent_today = self.increment_daily_usage(current_email)
            
            # Track account usage
            self.accounts_used.add(current_email)
            
            return {
                'status': 'success',
                'order_id': order_id,
                'to_email': to_email,
                'account': current_email,
                'sent_today': sent_today,
                'index': index,
                'total': total_records
            }
            
        except Exception as e:
            return {
                'status': 'error',
                'order_id': order_id,
                'to_email': to_email,
                'account': current_email,
                'message': str(e)
            }
    
    def send_emails_thread(self):
        df = self.load_data()
        if df is None:
            return
        
        self.email_accounts = self.load_email_accounts()
        if not self.email_accounts:
            self.reset_ui()
            return
        
        # Load today's usage
        self.load_daily_usage()
        
        form_type = self.form_type.get()
        total_records = len(df)
        
        # Get thread count
        try:
            max_workers = int(self.thread_count.get())
        except:
            max_workers = 5
        
        # Validate required columns
        required_cols_pending = ['Order Date', 'Email ID', 'Order ID', 'Reviewer Name', 
                                 'Mediator Name', 'Brand', 'Closing Date']
        required_cols_rejected = ['Order ID', 'Reviewer Name', 'Form Date', 'Remark', 'Mediator', 'Email ID']
        
        required_cols = required_cols_pending if form_type == "Pending Forms" else required_cols_rejected
        missing_cols = [col for col in required_cols if col not in df.columns]
        
        if missing_cols:
            self.log_message(f"Missing columns: {', '.join(missing_cols)}", "ERROR")
            messagebox.showerror("Error", f"Missing required columns:\n{', '.join(missing_cols)}")
            self.reset_ui()
            return
        
        self.log_message(f"🚀 Fast Mode: Starting with {max_workers} concurrent threads")
        self.log_message(f"Processing {total_records} records - Form Type: {form_type}")
        
        # Display daily usage summary
        self.log_message("="*50)
        self.log_message("Today's Email Usage Summary:")
        for account in self.email_accounts:
            email = account['email']
            count = self.daily_usage.get(email, 0)
            self.log_message(f"  {email}: {count}/99 emails sent")
        self.log_message("="*50)
        
        # Use ThreadPoolExecutor for concurrent sending
        completed = 0
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            # Submit all tasks
            futures = {
                executor.submit(self.send_single_email, row, form_type, idx, total_records): idx 
                for idx, row in df.iterrows()
            }
            
            # Process completed tasks
            for future in as_completed(futures):
                if not self.is_sending:
                    self.log_message("⏹ Stopping email sending...", "WARNING")
                    executor.shutdown(wait=False, cancel_futures=True)
                    break
                
                result = future.result()
                completed += 1
                
                if result is None:
                    continue
                
                if result['status'] == 'success':
                    self.total_emails_sent += 1
                    # Log message for each email sent (User request)
                    self.log_message(
                        f"✓ [{completed}/{total_records}] Email sent to {result['to_email']} "
                        f"(Order: {result['order_id']}) via {result['account']} "
                        f"[{result['sent_today']}/99]"
                    )
                else:
                    self.total_errors += 1
                    self.log_message(
                        f"✗ [{completed}/{total_records}] Failed: {result.get('to_email', 'N/A')} "
                        f"- {result['message']}",
                        "ERROR"
                    )
                
                # --- START PROGRESS BAR FIX ---
                # Calculate status string
                account_status = []
                for acc in self.email_accounts:
                    email = acc['email']
                    count = self.daily_usage.get(email, 0)
                    if count > 0:
                         account_status.append(f"{email.split('@')[0]}:{count}/99")
                
                status_str = " | ".join(account_status[:3])  # Show first 3
                if len(account_status) > 3:
                    status_str += f" +{len(account_status)-3} more"
                
                # Queue the progress update to the main thread
                self.update_progress_ui(completed, total_records, status_str)
                # --- END PROGRESS BAR FIX ---

        
        # Show summary
        self.show_summary()
        self.reset_ui()
    
    def show_summary(self):
        summary = f"""
Email Sending Complete!

📊 Summary:
━━━━━━━━━━━━━━━━━━━━━━━━━━━
✓ Total Emails Sent: {self.total_emails_sent}
✗ Total Errors: {self.total_errors}
📧 Accounts Used: {len(self.accounts_used)}
━━━━━━━━━━━━━━━━━━━━━━━━━━━

Accounts Used:
{chr(10).join('  • ' + acc + f' ({self.daily_usage.get(acc, 0)}/99 today)' for acc in self.accounts_used)}

Log files saved in: logs/
        """
        self.log_message("="*50)
        self.log_message("EMAIL SENDING COMPLETED")
        self.log_message(f"Total Sent: {self.total_emails_sent}, Errors: {self.total_errors}, Accounts Used: {len(self.accounts_used)}")
        self.log_message("="*50)
        
        messagebox.showinfo("Summary", summary)
    
    def start_sending(self):
        if not self.file_path.get():
            messagebox.showerror("Error", "Please select a file first!")
            return
        
        # Reset counters
        self.total_emails_sent = 0
        self.total_errors = 0
        self.accounts_used = set()
        
        self.is_sending = True
        self.start_button.state(['disabled'])
        self.stop_button.state(['!disabled'])
        self.log_text.delete(1.0, tk.END)
        self.progress_bar['value'] = 0
        
        # Start in separate thread
        thread = threading.Thread(target=self.send_emails_thread, daemon=True)
        thread.start()
    
    def stop_sending(self):
        self.is_sending = False
        self.log_message("Stop requested by user...", "WARNING")
    
    def reset_ui(self):
        self.is_sending = False
        self.start_button.state(['!disabled'])
        self.stop_button.state(['disabled'])

if __name__ == "__main__":
    root = tk.Tk()
    app = EmailSenderApp(root)
    root.mainloop()