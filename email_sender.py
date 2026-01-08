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
# Removed: from concurrent.futures import ThreadPoolExecutor, as_completed
from queue import Queue
import queue
import sys

# --- Custom Widget (Modern Button) ---
class ModernButton(tk.Button):
    """Custom modern button with hover effects and a subtle raised relief (3D look)."""
    def __init__(self, master=None, **kwargs):
        self.bg_color = kwargs.pop('bg', '#4f46e5') # Primary/Indigo
        self.hover_color = kwargs.pop('hover_color', '#4338ca') 
        self.text_color = kwargs.pop('fg', 'white')

        super().__init__(master, **kwargs)
        self.config(
            bg=self.bg_color,
            fg=self.text_color,
            activebackground=self.hover_color,
            activeforeground=self.text_color,
            relief=tk.RAISED,           # RAISED gives the subtle '3D'/elevated look
            borderwidth=1,              
            padx=15,
            pady=8,
            font=("Segoe UI", 10, "bold"),
            cursor="hand2"
        )
        
        # Bind hover events
        self.bind("<Enter>", self.on_enter)
        self.bind("<Leave>", self.on_leave)
    
    def on_enter(self, e):
        self.config(bg=self.hover_color, relief=tk.FLAT) 
    
    def on_leave(self, e):
        self.config(bg=self.bg_color, relief=tk.RAISED) 

# --- Main Application Class ---
class EmailSenderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("BrandCrafter - Campaign Manager 2.0 (Synchronous)")
        self.root.geometry("1100x750")
        
        self.colors = {
            'primary': '#4f46e5', 'primary_dark': '#4338ca', 'success': '#10b981',
            'danger': '#ef4444', 'warning': '#f59e0b', 'bg_main': '#f8fafc',
            'card_bg': '#ffffff', 'text_dark': '#0f172a', 'text_light': '#64748b',
            'border': '#e2e8f0'
        }
        
        self.root.configure(bg=self.colors['bg_main'])
        
        # Variables
        self.file_path = tk.StringVar()
        self.form_type = tk.StringVar(value="Pending Forms")
        self.is_sending = False
        self.email_accounts = []
        self.total_emails_sent = 0
        self.total_errors = 0
        self.total_records = 0
        
        # Threading/Locking variables
        self.log_queue = Queue()
        self.usage_lock = threading.Lock() 
        
        self.critical_columns = ['Reviewer Email']
        
        self.all_columns = {
            "Pending Forms": [
                'Order ID', 'Reviewer Name', 'Reviewer Email', 
                'Order Date', 'Closing Date', 'Brand', 'Mediator Name'
            ],
            "Rejected Forms": [
                'Order ID', 'Reviewer Name', 'Reviewer Email', 
                'Form Date', 'Brand', 'Mediator', 'Remark'
            ]
        }
        
        # Create necessary directories
        Path("logs").mkdir(exist_ok=True)
        Path("config").mkdir(exist_ok=True)
        
        # Daily usage tracking
        self.daily_log_file = f"logs/daily_usage_{datetime.now().strftime('%Y-%m-%d')}.json"
        self.load_daily_usage() # <--- This calls the function defined below
        
        # Setup GUI
        self.setup_gui()
        
        # Start log processor
        self.start_log_processor()
        
        # Handle window close
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    # --------------------------------------------------------------------------------------------------
    # --- Utility Methods (Critical: These must be inside the EmailSenderApp class) ---
    # --------------------------------------------------------------------------------------------------

    def on_closing(self):
        """Called when the window is closed."""
        if self.is_sending:
            if messagebox.askyesno("Quit", "A campaign is running. Do you want to stop and exit?"):
                self.stop_sending()
                self.root.after(50, self._destroy_app)
        else:
            self._destroy_app()
            
    def _destroy_app(self):
        """Cleanly stop log thread and destroy root."""
        if hasattr(self, 'log_queue'):
            # 1. Signal log thread to stop
            self.log_queue.put(("STOP", "STOP"))
            
            # 2. Wait for the log thread to finish processing existing queue items (Fix for missing final log)
            try:
                self.log_thread.join(timeout=0.5) 
            except Exception:
                pass 
        
        self.root.quit()
        self.root.destroy()
            
    def load_daily_usage(self):
        """Load today's email usage"""
        if os.path.exists(self.daily_log_file):
            try:
                with open(self.daily_log_file, 'r') as f:
                    self.daily_usage = json.load(f)
            except:
                self.daily_usage = {}
        else:
            self.daily_usage = {}
    
    def save_daily_usage(self):
        """Save today's email usage"""
        with self.usage_lock:
            with open(self.daily_log_file, 'w') as f:
                json.dump(self.daily_usage, f, indent=2)
    
    def increment_daily_usage(self, email):
        """Increment usage counter (uses self.usage_lock)"""
        with self.usage_lock:
            self.daily_usage[email] = self.daily_usage.get(email, 0) + 1
            self.save_daily_usage()
            return self.daily_usage[email]
            
    def get_available_account(self):
        """Get next available account (Rate Limit: 99 per day per account)"""
        with self.usage_lock:
            # Sort accounts to prioritize those with lower usage
            sorted_accounts = sorted(self.email_accounts, key=lambda x: self.daily_usage.get(x['email'], 0))
            
            for account in sorted_accounts:
                email = account['email']
                sent_today = self.daily_usage.get(email, 0)
                if sent_today < 99:
                    return account, email
            return None, None
            
    def create_card(self, parent, title="", **kwargs):
        """Create a modern card container with a title"""
        card = tk.Frame(
            parent, bg=self.colors['card_bg'], relief=tk.FLAT,
            highlightbackground=self.colors['border'], highlightthickness=1,
            padx=15, pady=15
        )
        if title:
            tk.Label(card, text=title, font=("Segoe UI", 12, "bold"), fg=self.colors['text_dark'], bg=self.colors['card_bg']).pack(anchor="w", pady=(0, 10))
        
        content_frame = tk.Frame(card, bg=self.colors['card_bg'])
        content_frame.pack(fill="both", expand=True)
        return card, content_frame

    # --- Logging & UI Update ---

    def start_log_processor(self):
        """Start background thread to process logs (keeps GUI responsive)"""
        def process_logs():
            while True:
                try:
                    message, level = self.log_queue.get(timeout=0.1)
                    if message == "STOP":
                        break
                    self._write_log(message, level)
                    self.log_queue.task_done()
                except queue.Empty:
                    continue
                except Exception:
                    break 
        
        self.log_thread = threading.Thread(target=process_logs, daemon=True)
        self.log_thread.start()
        
    def log_message(self, message, level="INFO"):
        """Queue log message (ensures 'one by one' printing)"""
        self.log_queue.put((message, level))
        
    def _write_log(self, message, level="INFO"):
        """Write log message to Text widget, file, AND console."""
        timestamp = datetime.now().strftime("%H:%M:%S")
        log_entry = f"[{timestamp}] [{level}] {message}\n"
        
        # 1. Print to Console
        print(log_entry.strip()) 
        
        # 2. Define tags for color coding (for GUI)
        if level not in self.log_text.tag_names():
            colors = {
                "INFO": "#3b82f6", "ERROR": "#ef4444", "WARNING": "#f59e0b",
                "SUCCESS": "#10b981", "CRITICAL": "#be123c"
            }
            self.log_text.tag_config(level, foreground=colors.get(level, self.colors['text_dark']))
        
        # 3. Write to GUI Text widget
        try:
            self.log_text.insert(tk.END, log_entry, level)
            self.log_text.see(tk.END)
        except Exception:
            pass 
        
        # 4. Write to File
        log_filename = f"logs/{datetime.now().strftime('%Y-%m-%d')}.log"
        with open(log_filename, "a", encoding="utf-8") as f:
            f.write(f"[{timestamp}] [{level}] {message}\n")

    def update_progress(self):
        """Update progress bar and label"""
        # Read counters safely using the lock
        with self.usage_lock:
            current_value = self.total_emails_sent + self.total_errors
            total_records = self.total_records
            total_emails_sent = self.total_emails_sent
            total_errors = self.total_errors
        
        if total_records == 0: return

        self.progress_bar.config(value=current_value)
        percentage = (current_value / total_records) * 100
        
        status_text = f"Sending... {current_value}/{total_records} ({percentage:.1f}%)"
        
        if self.is_sending and current_value == total_records:
            status_text = "Finishing up..."

        self.progress_label.config(
            text=f"Sent: {total_emails_sent} | Errors: {total_errors} | {status_text}"
        )

    # --- Data & Config Handlers (No Changes) ---
    def create_sample_config(self):
        try:
            config_path = "config/email_accounts.xlsx"
            sample_data_path = "config/sample_data.xlsx"
            
            config_data = {'Email': ['email1@gmail.com', 'email2@gmail.com'], 'App_Password': ['your_app_password_1', 'your_app_password_2']}
            pd.DataFrame(config_data).to_excel(config_path, index=False)
            
            pending_data = {'Status': ['Pending', 'Pending', 'Approved'], 'Order ID': ['12345', '12346', '12347'], 'Reviewer Name': ['Alice Smith', 'Bob Johnson', 'Charlie Brown'], 'Reviewer Email': ['alice@example.com', 'bob@example.com', 'charlie@example.com'], 'Order Date': ['2025-01-15', '2025-01-16', '2025-01-17'], 'Closing Date': ['2025-02-01', '2025-02-02', '2025-02-03'], 'Brand': ['Brand A', 'Brand B', 'Brand C'], 'Mediator Name': ['Charlie', 'Dana', 'Eve'], 'Internal Notes': ['Client followed up.', 'No response yet.', 'Internal: OK.']}
            rejected_data = {'Status': ['Rejected', 'Rejected', 'Pending'], 'Order ID': ['R1234', 'R1235', 'R1236'], 'Reviewer Name': ['Greg Green', 'Ian Blue', 'Kelly White'], 'Reviewer Email': ['greg@example.com', 'ian@example.com', 'kelly@example.com'], 'Form Date': ['2025-01-17', '2025-01-18', '2025-01-19'], 'Brand': ['Brand D', 'Brand E', 'Brand F'], 'Mediator': ['Hannah', 'Jane', 'Leo'], 'Remark': ['Photo proof blurry.', 'Missing required signature.', 'Duplicate submission.'], 'Location Code': ['NY', 'TX', 'CA']}

            with pd.ExcelWriter(sample_data_path) as writer:
                pd.DataFrame(pending_data).to_excel(writer, sheet_name='Pending Forms Sample', index=False)
                pd.DataFrame(rejected_data).to_excel(writer, sheet_name='Rejected Forms Sample', index=False)

            messagebox.showinfo("Success", f"Sample files created:\n\n1. Sender Config: {config_path}\n2. Sample Data: {sample_data_path}\n\nUPDATE YOUR CREDENTIALS BEFORE RUNNING!")
            self.log_message(f"Sample files created. Update credentials in {config_path}", "SUCCESS")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to create sample files:\n{str(e)}")
            self.log_message(f"Failed to create sample files: {str(e)}", "ERROR")
    
    def browse_file(self):
        filename = filedialog.askopenfilename(title="Select Data File", filetypes=[("Excel files", "*.xlsx *.xls")])
        if filename:
            self.file_path.set(filename)
            self.log_message(f"File selected: {os.path.basename(filename)}", "INFO")
    
    def validate_email(self, email):
        pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
        return re.match(pattern, str(email)) is not None
    
    def load_email_accounts(self):
        config_path = "config/email_accounts.xlsx"
        if not os.path.exists(config_path):
            messagebox.showerror("Error", f"Config file not found: {config_path}"); return []
        
        try:
            df = pd.read_excel(config_path); df.columns = df.columns.astype(str).str.strip()
            accounts = []
            for _, row in df.iterrows():
                email = str(row.get('Email', '')).strip(); password = str(row.get('App_Password', '')).strip()
                if self.validate_email(email) and len(password) > 5 and 'your_app_password' not in password.lower():
                    accounts.append({"email": email, "password": password})
            
            if not accounts:
                messagebox.showerror("Error", "No valid, updated accounts found in config file. Please check 'Email' and 'App_Password' columns."); return []
            
            self.log_message(f"Loaded {len(accounts)} email accounts", "SUCCESS")
            return accounts
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load accounts:\n{str(e)}"); self.log_message(f"Failed to load accounts: {str(e)}", "ERROR"); return []

    def load_data(self):
        file_path = self.file_path.get()
        if not file_path: messagebox.showerror("Error", "Please select an Excel file!"); return None
        
        form_type = self.form_type.get(); all_cols_needed = self.all_columns[form_type]
        
        try:
            xl = pd.ExcelFile(file_path)
            sheet_name_target = 'Pending Forms Sample' if form_type == "Pending Forms" else 'Rejected Forms Sample'
            sheet_name_used = sheet_name_target if sheet_name_target in xl.sheet_names else xl.sheet_names[0]
            df = xl.parse(sheet_name_used)
            self.log_message(f"Reading data from sheet: '{sheet_name_used}'", "INFO")
            df.columns = df.columns.astype(str).str.strip()
            
            df_working = df.copy()
            missing_critical_cols = [col for col in self.critical_columns if col not in df_working.columns]
            
            if missing_critical_cols:
                messagebox.showerror("CRITICAL Error", f"Missing critical column: {', '.join(missing_critical_cols)}"); return None
            
            for col in all_cols_needed:
                if col not in df_working.columns and col != 'Status':
                    df_working[col] = 'N/A'; self.log_message(f"Missing column '{col}' defaulted to 'N/A' in data.", "WARNING")

            valid_email_mask = df_working['Reviewer Email'].apply(lambda x: self.validate_email(str(x)))
            df_final = df_working[valid_email_mask].reset_index(drop=True)
            
            dropped_rows = len(df_working) - len(df_final)
            if dropped_rows > 0: self.log_message(f"Dropped {dropped_rows} rows due to missing or invalid Reviewer Email.", "WARNING")

            if df_final.empty:
                self.log_message(f"No valid records found in the sheet to process.", "WARNING")
                messagebox.showinfo("Info", f"No valid records found after checking Reviewer Email.")
                return None
                
            df_final = df_final[self.critical_columns + [c for c in all_cols_needed if c not in self.critical_columns]]
            self.log_message(f"Loaded {len(df_final)} records for sending. All rows in this sheet will be processed.", "SUCCESS")
            return df_final
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load or parse data file:\n{str(e)}"); self.log_message(f"Failed to load or parse data file: {str(e)}", "ERROR"); return None

    # --- Email Content Generation (Re-included for completeness) ---
    def get_html_email_content(self, row, form_type):
        """Generate HTML email content and recipient based on row data."""
        MEDIATOR_FALLBACK_EMAIL = "support@brandcrafter.com"
        reviewer_name = str(row.get('Reviewer Name', 'Valued Customer')).split()[0]
        recipient_email = str(row['Reviewer Email']) 
        mediator_name_display = str(row.get('Mediator Name') or row.get('Mediator', 'Your Mediator'))
        
        if form_type == "Pending Forms":
            subject = f"Action Required: Your Refund Form is Still Pending"
            data = {'Reviewer Name': reviewer_name,'Order ID': str(row.get('Order ID', 'N/A')), 'Closing Date': str(row.get('Closing Date', 'N/A')), 'Order Date': str(row.get('Order Date', 'N/A')), 'Brand': str(row.get('Brand', 'N/A')), 'Mediator Name': mediator_name_display}
            html_body = f"""<!DOCTYPE html><html><head><meta charset="UTF-8"><style>body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 0; padding: 0; background-color: #f8fafc; }}.container {{ max-width: 600px; margin: 20px auto; background-color: #ffffff; border: 1px solid #e2e8f0; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 6px rgba(0, 0, 0, 0.05); }}.header {{ background-color: #4f46e5; padding: 30px; text-align: center; }}.header h1 {{ margin: 0; font-size: 24px; color: white; font-weight: 600; }}.content {{ padding: 30px; }}.greeting {{ font-size: 16px; margin-bottom: 20px; color: #0f172a; }}.message {{ font-size: 14px; line-height: 1.6; margin-bottom: 20px; color: #333; }}.highlight {{ color: #d9534f; font-weight: bold; font-size: 16px; }}.details-table {{ width: 100%; border-collapse: separate; border-spacing: 0 5px; margin: 20px 0; }}.details-table td {{ padding: 10px 15px; background-color: #f9fafb; border-bottom: 1px solid #e5e7eb; font-size: 14px; }}.details-table td:first-child {{ font-weight: bold; width: 150px; color: #4b5563; background-color: #f3f4f6; border-right: 1px solid #e5e7eb; }}.cta-section {{ background-color: #f0f4f8; padding: 25px; text-align: center; border-top: 1px dashed #c0d1e3; }}.cta-button {{ display: inline-block; padding: 12px 30px; background-color: #10b981; color: white; text-decoration: none; border-radius: 6px; margin-top: 15px; font-weight: bold; font-size: 15px; }}.footer {{ background-color: #f9f9f9; padding: 15px; text-align: center; font-size: 11px; color: #9ca3af; border-top: 1px solid #e5e7eb; }}</style></head><body><div class="container"><div class="header"><h1>{subject}</h1></div><div class="content"><div class="greeting">Hello {data['Reviewer Name']},</div><div class="message">This is a friendly reminder that your <strong>refund form</strong> is still <strong style="color: #4f46e5;">pending submission</strong> for Order ID <strong>{data['Order ID']}</strong>. To proceed with your refund, please ensure the form is submitted promptly.</div><div class="message" style="border: 1px solid #f0f0f0; padding: 15px; background-color: #fffbeb;">🚨 <strong>Submission Deadline:</strong> <span class="highlight">{data['Closing Date']}</span></div><table class="details-table"><tr><td>Order ID</td><td>{data['Order ID']}</td></tr><tr><td>Reviewer Name</td><td>{row.get('Reviewer Name', 'N/A')}</td></tr><tr><td>Order Date</td><td>{data['Order Date']}</td></tr><tr><td>Brand</td><td>{data['Brand']}</td></tr><tr><td>Mediator</td><td>{data['Mediator Name']}</td></tr></table></div><div class="cta-section"><div style="font-size: 14px; margin-bottom: 10px; color: #4b5563;">If you have submitted the form or require assistance:</div><a href="mailto:{MEDIATOR_FALLBACK_EMAIL}" class="cta-button">Contact {data['Mediator Name']}</a></div><div class="footer"><p style="margin: 0;">© 2025 BrandCrafter. This is an automated reminder.</p></div></div></body></html>"""
            return subject, html_body, recipient_email
            
        else: # Rejected Forms
            subject = f"Important Update: Your Refund Form ({row.get('Order ID', 'N/A')}) has been Rejected"
            data = {'Reviewer Name': reviewer_name, 'Order ID': str(row.get('Order ID', 'N/A')), 'Form Date': str(row.get('Form Date', 'N/A')), 'Mediator': mediator_name_display, 'Remark': str(row.get('Remark', 'No specific reason provided.'))}
            html_body = f"""<!DOCTYPE html><html><head><meta charset="UTF-8"><style>body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 0; padding: 0; background-color: #f8fafc; }}.container {{ max-width: 600px; margin: 20px auto; background-color: #ffffff; border: 1px solid #e2e8f0; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 6px rgba(0, 0, 0, 0.05); }}.header {{ background-color: #4f46e5; padding: 30px; text-align: center; }}.header h1 {{ margin: 0; font-size: 24px; color: white; font-weight: 600; }}.content {{ padding: 30px; }}.greeting {{ font-size: 16px; margin-bottom: 20px; color: #0f172a; }}.message {{ font-size: 14px; line-height: 1.6; margin-bottom: 20px; color: #333; }}.alert {{ color: #a94442; font-weight: bold; background-color: #fef2f2; padding: 15px; border-radius: 4px; margin: 20px 0; border: 1px solid #fecaca; text-align: center; }}.details-table {{ width: 100%; border-collapse: separate; border-spacing: 0 5px; margin: 20px 0; }}.details-table td {{ padding: 10px 15px; background-color: #f9fafb; border-bottom: 1px solid #e5e7eb; font-size: 14px; }}.details-table td:first-child {{ font-weight: bold; width: 150px; color: #4b5563; background-color: #f3f4f6; border-right: 1px solid #e5e7eb; }}.remarks {{ background-color: #fff8e1; padding: 15px; border-left: 4px solid #f59e0b; margin: 20px 0; font-style: italic; border-radius: 4px; }}.cta-section {{ background-color: #f0f4f8; padding: 25px; text-align: center; border-top: 1px dashed #c0d1e3; }}.cta-button {{ display: inline-block; padding: 12px 30px; background-color: #4f46e5; color: white; text-decoration: none; border-radius: 6px; margin-top: 15px; font-weight: bold; font-size: 15px; }}.footer {{ background-color: #f9f9f9; padding: 15px; text-align: center; font-size: 11px; color: #9ca3af; border-top: 1px solid #e5e7eb; }}</style></head><body><div class="container"><div class="header"><h1>{subject}</h1></div><div class="content"><div class="greeting">Hello {data['Reviewer Name']},</div><div class="alert">❌ Your refund form submission for Order ID <strong>{data['Order ID']}</strong> has been <strong>REJECTED</strong>.</div><div class="message">The form you submitted on <strong>{data['Form Date']}</strong> was reviewed by our team. Please see the rejection details below:</div><div class="remarks"><strong>Rejection Reason:</strong><br>{data['Remark']}</div><table class="details-table"><tr><td>Order ID</td><td>{data['Order ID']}</td></tr><tr><td>Reviewer</td><td>{row.get('Reviewer Name', 'N/A')}</td></tr><tr><td>Form Date</td><td>{data['Form Date']}</td></tr><tr><td>Mediator</td><td>{data['Mediator']}</td></tr></table></div><div class="cta-section"><div style="font-size: 14px; margin-bottom: 10px; color: #4b5563;">Please contact your mediator to discuss resubmission.</div><a href="mailto:{MEDIATOR_FALLBACK_EMAIL}" class="cta-button">Contact {data['Mediator']}</a></div><div class="footer"><p style="margin: 0;">© 2025 BrandCrafter. This is an automated update.</p></div></div></body></html>"""
            return subject, html_body, recipient_email

    # --- Email Sender Core (Synchronous) ---

    def send_email(self, recipient, subject, html_body, sender_account):
        """Send a single email using SMTP"""
        sender_email = sender_account['email']; password = sender_account['password']
        smtp_server = "smtp.gmail.com"; smtp_port = 587 
        
        msg = MIMEMultipart("alternative")
        msg['Subject'] = subject; msg['From'] = sender_email; msg['To'] = recipient
        msg.attach(MIMEText(html_body, 'html'))
        
        try:
            with smtplib.SMTP(smtp_server, smtp_port, timeout=10) as server:
                server.starttls()
                server.login(sender_email, password)
                server.sendmail(sender_email, recipient, msg.as_string())
            
            # Update success counters safely
            with self.usage_lock:
                sent_count = self.increment_daily_usage(sender_email)
                self.total_emails_sent += 1
            
            self.log_message(
                f"SUCCESS: Sent to {recipient}. Account {sender_email} (Today's use: {sent_count})",
                "SUCCESS"
            )
            return True
            
        except smtplib.SMTPAuthenticationError:
            with self.usage_lock: self.total_errors += 1
            self.log_message(f"AUTH ERROR: Failed to log in with {sender_email}. Check App Password.", "ERROR")
            return False
        except Exception as e:
            with self.usage_lock: self.total_errors += 1
            self.log_message(f"SEND ERROR: Failed to send to {recipient} using {sender_email}: {str(e)}", "ERROR")
            return False

    def _run_campaign_synchronous(self, df_to_send, form_type):
        """Runs the synchronous email sending loop in a separate thread."""
        
        # Iterate over the data rows sequentially
        for index, row in df_to_send.iterrows():
            if not self.is_sending:
                self.log_message("Stopping campaign loop due to stop signal.", "INFO")
                break

            order_id = str(row.get('Order ID', f'Row {index}'))
            
            try:
                subject, html_body, recipient = self.get_html_email_content(row, form_type)
                
                if not self.validate_email(recipient):
                    self.log_message(f"SKIP: Invalid recipient email for Order ID {order_id}: {recipient}", "WARNING")
                    with self.usage_lock: self.total_errors += 1
                    self.root.after(0, self.update_progress)
                    continue
                
                account, email = self.get_available_account()
                if not account:
                    self.log_message(f"WAIT: No available accounts for Order ID {order_id}. Campaign stopping.", "CRITICAL")
                    self.is_sending = False
                    # We break the loop and proceed to cleanup
                    break 

                # SYNC SEND: This call blocks until the email is sent/failed
                self.send_email(recipient, subject, html_body, account)
                
                # Update progress on the main thread after each send
                self.root.after(0, self.update_progress)
                
            except Exception as e:
                self.log_message(f"CRITICAL ERROR processing Order ID {order_id}: {str(e)}", "CRITICAL")
                with self.usage_lock: self.total_errors += 1
                self.root.after(0, self.update_progress)

        # When the loop finishes (all emails processed or stopped)
        self.root.after(0, self._cleanup_campaign)


    def start_sending(self):
        """Main process to start the email campaign"""
        if self.is_sending:
            messagebox.showinfo("Info", "Email sending is already in progress."); return

        self.email_accounts = self.load_email_accounts(); 
        if not self.email_accounts: return
        
        df_to_send = self.load_data(); 
        if df_to_send is None: return

        # Initialize state 
        with self.usage_lock:
            self.total_records = len(df_to_send)
            self.total_emails_sent = 0
            self.total_errors = 0
            self.is_sending = True
            
        self.form_type_val = self.form_type.get()
            
        self.log_message(f"Starting synchronous campaign for **{self.form_type_val}**. Processing {self.total_records} records.", "INFO")

        # Update GUI controls
        self.start_button.config(state="disabled", bg=self.colors['text_light'])
        self.stop_button.config(state="normal")
        self.create_config_button.config(state="disabled")
        self.browse_button.config(state="disabled")
        self.progress_bar.config(maximum=self.total_records, value=0)
        self.update_progress()

        # Start sending process in a new thread to keep the GUI responsive
        threading.Thread(target=self._run_campaign_synchronous, args=(df_to_send, self.form_type_val), daemon=True).start()
        
    def stop_sending(self):
        """Signal to stop the sending process instantly"""
        if self.is_sending:
            self.is_sending = False
            self.log_message("Stop signal issued. Campaign halting immediately...", "CRITICAL")

    def _cleanup_campaign(self):
        """
        Final cleanup, reporting, and automated shutdown.
        This is called when the synchronous campaign loop finishes.
        """
        
        # 1. Capture state and force stop flag
        was_running = self.is_sending
        self.is_sending = False 
        
        with self.usage_lock:
            total_processed = self.total_emails_sent + self.total_errors
            total_records = self.total_records
            total_emails_sent = self.total_emails_sent
            total_errors = self.total_errors
            
        is_finished_naturally = (total_processed == total_records)

        # 2. Logging
        if is_finished_naturally:
            self.log_message(f"Campaign FINISHED. Total Sent: {total_emails_sent} / Total Errors: {total_errors}", "SUCCESS")
        else: 
             self.log_message(f"Campaign HALTED. Total Processed: {total_processed}/{total_records}. App remains open for review.", "WARNING")
        
        # 3. Reset GUI state
        self.start_button.config(state="normal", bg=self.colors['success'])
        self.stop_button.config(state="disabled")
        self.create_config_button.config(state="normal")
        self.browse_button.config(state="normal")
        self.progress_bar.config(value=total_processed)
        self.update_progress() # Final UI update

        
        # 4. AUTOMATIC SHUTDOWN (Triggers ONLY on natural completion)
        if is_finished_naturally:
            self.log_message("All records processed. Shutting down application automatically...", "INFO")
            # Schedule the shutdown after a very brief moment (100ms) to ensure final logs are written/flushed.
            self.root.after(100, self._destroy_app)


    # --- GUI Layout (Simplified) ---

    def setup_gui(self):
        self.root.grid_columnconfigure(0, weight=1); self.root.grid_columnconfigure(1, weight=2); self.root.grid_rowconfigure(0, weight=1)

        main_frame = tk.Frame(self.root, bg=self.colors['bg_main'], padx=15, pady=15)
        main_frame.grid(row=0, column=0, columnspan=2, sticky="nsew")
        main_frame.grid_columnconfigure(0, weight=1, minsize=400); main_frame.grid_columnconfigure(1, weight=2); main_frame.grid_rowconfigure(0, weight=1)

        left_panel = tk.Frame(main_frame, bg=self.colors['bg_main'])
        left_panel.grid(row=0, column=0, sticky="nsew", padx=(0, 15))

        row_idx = 0
        
        # 1. CONFIG CARD (Removed Thread/Delay Inputs)
        config_card, config_content = self.create_card(left_panel, title="⚙️ SMTP/Account Configuration (Synchronous Mode)")
        config_card.grid(row=row_idx, column=0, sticky="ew", pady=(0, 15)); row_idx += 1
        
        tk.Label(config_content, text="Sender Accounts File:", fg=self.colors['text_light'], bg=self.colors['card_bg'], font=("Segoe UI", 9, "bold")).pack(anchor="w")
        tk.Label(config_content, text="config/email_accounts.xlsx", fg=self.colors['primary'], bg=self.colors['card_bg'], font=("Segoe UI", 9, "italic")).pack(anchor="w", padx=10)
        
        tk.Label(config_content, text="Mode: Emails are sent sequentially one after the other. No delay/threads.", fg=self.colors['text_dark'], bg=self.colors['card_bg'], font=("Segoe UI", 9, "italic")).pack(anchor="w", pady=(5, 10))

        self.create_config_button = ModernButton(
            config_content, text="📝 Create Sample Files (Config & Data)", command=self.create_sample_config, bg=self.colors['warning'], hover_color='#d97706', fg="white", font=("Segoe UI", 10, "bold")
        )
        self.create_config_button.pack(fill="x", pady=(5, 0))


        # 2. FORM TYPE CARD
        form_card, form_content = self.create_card(left_panel, title="📋 Campaign Type Selection")
        form_card.grid(row=row_idx, column=0, sticky="ew", pady=(0, 15)); row_idx += 1
        
        tk.Radiobutton(form_content, text="📝 Pending Forms (Reminder/Follow-up)", variable=self.form_type, value="Pending Forms", font=("Segoe UI", 10), bg=self.colors['card_bg'], fg=self.colors['text_dark'], selectcolor=self.colors['bg_main'], activebackground=self.colors['card_bg']).pack(anchor="w", pady=3)
        tk.Radiobutton(form_content, text="❌ Rejected Forms (Rejection Notice)", variable=self.form_type, value="Rejected Forms", font=("Segoe UI", 10), bg=self.colors['card_bg'], fg=self.colors['text_dark'], selectcolor=self.colors['bg_main'], activebackground=self.colors['card_bg']).pack(anchor="w", pady=3)

        # 3. FILE SELECTION CARD
        file_card, file_content = self.create_card(left_panel, title="📂 Data File Selection")
        file_card.grid(row=row_idx, column=0, sticky="ew", pady=(0, 15)); row_idx += 1
        
        file_input_frame = tk.Frame(file_content, bg=self.colors['card_bg'])
        file_input_frame.pack(fill="x")
        
        file_entry = tk.Entry(file_input_frame, textvariable=self.file_path, font=("Segoe UI", 9), relief=tk.FLAT, borderwidth=1, highlightbackground=self.colors['border'], highlightthickness=1)
        file_entry.pack(side="left", fill="x", expand=True, ipady=5, padx=(0, 10))
        
        self.browse_button = ModernButton(
            file_input_frame, text="Browse", command=self.browse_file, bg=self.colors['primary'], fg="white", font=("Segoe UI", 9, "bold"), padx=10, pady=5
        )
        self.browse_button.pack(side="right")


        # 4. PROGRESS CARD
        progress_card, progress_content = self.create_card(left_panel, title="📊 Campaign Progress")
        progress_card.grid(row=row_idx, column=0, sticky="ew", pady=(0, 15)); row_idx += 1
        
        style = ttk.Style()
        style.theme_use('default')
        style.configure("Custom.Horizontal.TProgressbar", troughcolor=self.colors['bg_main'], background=self.colors['primary'], borderwidth=0, thickness=20)
        
        self.progress_bar = ttk.Progressbar(progress_content, style="Custom.Horizontal.TProgressbar", mode="determinate", length=400)
        self.progress_bar.pack(fill="x", pady=(0, 10))
        
        self.progress_label = tk.Label(progress_content, text="Ready to load configuration", font=("Segoe UI", 9), fg=self.colors['text_light'], bg=self.colors['card_bg'])
        self.progress_label.pack()


        # 5. CONTROL BUTTONS
        button_frame = tk.Frame(left_panel, bg=self.colors['bg_main'])
        button_frame.grid(row=row_idx, column=0, sticky="ew", pady=(5, 0)); row_idx += 1
        button_frame.grid_columnconfigure(0, weight=1); button_frame.grid_columnconfigure(1, weight=1)
        
        self.start_button = ModernButton(button_frame, text="▶ Start Campaign", command=self.start_sending, bg=self.colors['success'], fg="white", font=("Segoe UI", 11, "bold"))
        self.start_button.grid(row=0, column=0, sticky="ew", padx=(0, 5))
        
        self.stop_button = ModernButton(button_frame, text="⏹ Stop", command=self.stop_sending, bg=self.colors['danger'], fg="white", font=("Segoe UI", 11, "bold"), state="disabled")
        self.stop_button.grid(row=0, column=1, sticky="ew", padx=(5, 0))


        # --- RIGHT PANEL (Logs) ---
        log_card, log_content = self.create_card(main_frame, title="📝 Activity Log")
        log_card.grid(row=0, column=1, sticky="nsew")
        log_content.grid_rowconfigure(0, weight=1); log_content.grid_columnconfigure(0, weight=1)
        
        self.log_text = scrolledtext.ScrolledText(log_content, font=("Consolas", 9), bg="#f0f4f8", fg=self.colors['text_dark'], relief=tk.FLAT, borderwidth=0, padx=10, pady=10)
        self.log_text.grid(row=0, column=0, sticky="nsew")

if __name__ == "__main__":
    try:
        root = tk.Tk()
        try:
            from ctypes import windll
            # Fix for high-DPI scaling on Windows
            windll.shcore.SetProcessDpiAwareness(1)
        except:
            pass
            
        app = EmailSenderApp(root)
        app.log_message("Application started. Click 'Create Sample Files' or 'Browse' to begin.", "INFO")
        root.mainloop()
    except Exception as e:
        # This catches any unhandled system-level errors that shut down the app
        print(f"CRITICAL SYSTEM ERROR: An unhandled exception occurred: {e}", file=sys.stderr)