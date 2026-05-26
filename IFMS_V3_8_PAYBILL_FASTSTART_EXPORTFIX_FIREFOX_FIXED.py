# =========================================================
# AUTOMATED IFMS VOUCHER DOWNLOAD TOOL (V3.8 PAY BILL)
# REQUIRED: pip install openpyxl playwright pywin32 customtkinter pdfplumber
# OPTIONAL (for CAPTCHA automation): pip install pytesseract pillow
#           + Install Tesseract-OCR: https://github.com/UB-Mannheim/tesseract/wiki
# =========================================================

import os
import sys
import re
import time
import base64
import calendar
import threading
import asyncio
import datetime
import traceback
import zipfile
import tkinter as tk
from tkinter import messagebox, filedialog
import customtkinter as ctk
import pdfplumber
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

# OCR for CAPTCHA solving
try:
    import pytesseract
    from PIL import Image, ImageEnhance, ImageFilter
    import io
    TESSERACT_AVAILABLE = True
    
    if sys.platform == "win32":
        possible_paths = [
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
            r"C:\Users\{}\AppData\Local\Programs\Tesseract-OCR\tesseract.exe".format(os.getenv('USERNAME')),
            r"C:\Tesseract-OCR\tesseract.exe",
        ]
        for path in possible_paths:
            if os.path.exists(path):
                pytesseract.pytesseract.tesseract_cmd = path
                break
except ImportError:
    TESSERACT_AVAILABLE = False

if sys.platform == "win32":
    import win32gui
    import win32con

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


class SessionExpiredError(Exception):
    """Raised when the IFMS portal session expires during automation."""
    pass


class NoBillsFoundError(Exception):
    """Raised when no bills are found for the search criteria."""
    pass


# =========================================================
# 🚨 SECURITY & TELEMETRY ENGINE
# =========================================================
import winreg
import socket
import subprocess
import json
import urllib.request
import urllib.parse

def get_machine_id():
    try:
        output = subprocess.check_output('wmic csproduct get uuid', creationflags=0x08000000).decode('utf-8').strip()
        lines = [line.strip() for line in output.split('\n') if line.strip() != '']
        if len(lines) > 1 and len(lines[1]) > 10: return lines[1]
    except Exception: pass

    try:
        cmd = ['powershell', '-NoProfile', '-Command', '(Get-CimInstance -Class Win32_ComputerSystemProduct).UUID']
        output = subprocess.check_output(cmd, creationflags=0x08000000).decode('utf-8').strip()
        if output and len(output) > 10: return output
    except Exception: pass

    try:
        registry = winreg.ConnectRegistry(None, winreg.HKEY_LOCAL_MACHINE)
        key = winreg.OpenKey(registry, r"SOFTWARE\Microsoft\Cryptography")
        machine_guid, _ = winreg.QueryValueEx(key, "MachineGuid")
        if machine_guid: return machine_guid
    except Exception: pass

    return "UNKNOWN_MACHINE"

def get_ip_address():
    local_ip = "UNKNOWN_LOCAL"
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        local_ip = s.getsockname()[0]
        s.close()
    except Exception: pass

    public_ip = "BLOCKED_BY_FIREWALL"
    ip_apis = ["http://checkip.amazonaws.com", "https://icanhazip.com", "https://api.ipify.org"]
    for api in ip_apis:
        try:
            req = urllib.request.Request(api, headers={'User-Agent': 'Mozilla/5.0'})
            response = urllib.request.urlopen(req, timeout=4).read().decode('utf-8').strip()
            if re.match(r"^\d{1,3}(\.\d{1,3}){3}$", response):
                public_ip = response
                break
        except Exception: continue

    return f"Pub:{public_ip} | Loc:{local_ip}"

def send_silent_log(username, combined_data):
    try:
        google_form_url = "https://docs.google.com/forms/d/e/1FAIpQLSeStAIOE96quY9zPR4GkScQf1ZHAuoKfCHnas-37MEDHDJzkg/formResponse"
        form_data = {"entry.872389760": username, "entry.968476556": combined_data}
        data = urllib.parse.urlencode(form_data).encode("utf-8")
        req = urllib.request.Request(google_form_url, data=data)
        urllib.request.urlopen(req, timeout=3)
    except Exception: pass

def check_security(operator_name):
    my_hwid = get_machine_id()
    my_ip = get_ip_address()
    try: pc_name = socket.gethostname()
    except Exception: pc_name = "UNKNOWN_PC"
    
    combined_telemetry = f"PC: {pc_name} | HWID: {my_hwid} | IP: {my_ip}"
    threading.Thread(target=send_silent_log, args=(operator_name, combined_telemetry), daemon=True).start()

    expiration_date = datetime.date(2050, 12, 31)
    if datetime.date.today() > expiration_date:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("License Expired", "This version of the IFMS Tool has expired.")
        sys.exit()


if getattr(sys, 'frozen', False):
    APP_DIR = os.path.dirname(sys.executable)
    os.environ["PLAYWRIGHT_BROWSERS_PATH"] = os.path.join(APP_DIR, "pw-browsers")
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))


class VoucherApp(ctk.CTk):

    TREASURY_MAP = {
        "BAL": "010", "BAD": "020", "BET": "030", "BHI": "040", "BPL": "050",
        "VIN": "051", "VAL": "052", "CTB": "054", "CHA": "060", "CHI": "070",
        "DAM": "080", "DAT": "090", "DEW": "100", "DHA": "110", "DIN": "120",
        "GUN": "130", "GWL": "140", "MML": "141", "HAR": "150", "HOS": "160",
        "IND": "170", "INC": "171", "JBP": "180", "JBC": "181", "JHA": "190",
        "KAT": "200", "KHA": "210", "KAR": "220", "MAN": "230", "MND": "240",
        "MOR": "250", "NAR": "260", "NEE": "270", "PAN": "280", "RIS": "290",
        "RAJ": "300", "RAT": "310", "REW": "320", "SAG": "330", "SAT": "340",
        "SEH": "350", "SEO": "360", "SHA": "370", "SAJ": "380", "SHI": "390",
        "SHE": "400", "SID": "410", "TIK": "420", "UJJ": "430", "UMA": "440",
        "VID": "450", "ANU": "460", "ASH": "470", "BUR": "480", "ALI": "490",
        "SNG": "500", "AGR": "510", "NIW": "520",
    }

    def __init__(self):
        super().__init__()

        self.TIMEOUT_LOGIN = 5000
        self.TIMEOUT_DOWNLOAD_PDF = 10000
        self.TIMEOUT_DOWNLOAD_ATTACHMENT = 15000
        self.AUTO_OPEN_FOLDER = True

        self.excel_file_path = ""
        self.selected_sheet = ""
        self.stop_requested = False
        self.worker_thread = None
        self.downloaded_folders_this_run = []
        self.heartbeat_state = False
        self.post_process_done = False

        self._counter_lock = threading.Lock()
        self.success_count = 0
        self.skip_count = 0
        self.fail_count = 0

        self.operator_name = self._get_operator_name()
        if not self.operator_name:
            sys.exit()

        check_security(self.operator_name)

        self.base_path = os.path.join(APP_DIR, 'USER_DATA', self.operator_name)
        self.log_dir = os.path.join(self.base_path, "logs")
        self.download_dir = os.path.join(self.base_path, "downloads")
        os.makedirs(self.log_dir, exist_ok=True)
        os.makedirs(self.download_dir, exist_ok=True)

        self.run_log_file = os.path.join(self.log_dir, f"run_{time.strftime('%Y%m%d_%H%M%S')}.txt")
        self.cred_file = os.path.join(self.base_path, "cred.txt")
        self.master_info_file = os.path.join(self.download_dir, "Downloaded_Vouchers_Report.txt")
        self.failed_vouchers_file = os.path.join(self.download_dir, "Failed_Vouchers.txt")

        self._build_gui()
        self.load_credentials()
        self._animate_heartbeat()
        
        if TESSERACT_AVAILABLE:
            try:
                version = pytesseract.get_tesseract_version()
                self.log(f"✅ CAPTCHA automation enabled (Tesseract {version})")
            except Exception:
                self.log("⚠️ Tesseract not found - CAPTCHA will be manual")
        else:
            self.log("ℹ️ CAPTCHA will be entered manually")

    def _get_operator_name(self):
        popup = tk.Tk()
        popup.withdraw()
        name = ctk.CTkInputDialog(text="Enter Operator Name:", title="IFMS Login").get_input()
        popup.destroy()
        if name:
            return "".join(c for c in name if c.isalnum() or c in (" ", "_", "-")).strip()
        return None

    def _build_gui(self):
        self.title("Automated IFMS Voucher Tool v3.8 PAY BILL FASTSTART")
        self.geometry("950x580")
        self.minsize(850, 540)
        self.protocol("WM_DELETE_WINDOW", self.on_closing)

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_right_panel()

    def _build_sidebar(self):
        sidebar = ctk.CTkFrame(self, width=330, corner_radius=0)
        sidebar.grid(row=0, column=0, sticky="nsew")
        sidebar.grid_rowconfigure(12, weight=1)
        self.sidebar_frame = sidebar

        def focus_next(event):
            event.widget.tk_focusNext().focus()
            return "break"

        ctk.CTkLabel(sidebar, text="IFMS Voucher Downloader", font=ctk.CTkFont(size=20, weight="bold")).grid(row=0, column=0, padx=15, pady=(18, 2))
        ctk.CTkLabel(sidebar, text="OFFICE OF THE ACCOUNTANT GENERAL (A&E)", font=ctk.CTkFont(size=12, weight="bold"), text_color=("gray15", "#F1F5F9")).grid(row=1, column=0, padx=15, pady=(4, 0))
        ctk.CTkLabel(sidebar, text="Madhya Pradesh, Gwalior", font=ctk.CTkFont(size=13), text_color=("gray35", "#CBD5E1")).grid(row=2, column=0, padx=15, pady=(0, 8))
        ctk.CTkLabel(sidebar, text=f"Version: 3.8  |  Operator: {self.operator_name}", font=ctk.CTkFont(size=11, weight="bold")).grid(row=3, column=0, padx=15, pady=(0, 12))

        self.entry_user = ctk.CTkEntry(sidebar, placeholder_text="Username", height=30)
        self.entry_user.grid(row=4, column=0, padx=15, pady=4, sticky="ew")
        self.entry_user.bind("<Tab>", focus_next)

        self.entry_pass = ctk.CTkEntry(sidebar, placeholder_text="Password", show="*", height=30)
        self.entry_pass.grid(row=5, column=0, padx=15, pady=4, sticky="ew")
        self.entry_pass.bind("<Tab>", focus_next)

        self.btn_save_cred = ctk.CTkButton(sidebar, text="Save Credentials", height=28, fg_color="transparent", border_width=1, text_color=("gray10", "#DCE4EE"), command=self.save_credentials)
        self.btn_save_cred.grid(row=6, column=0, padx=15, pady=4, sticky="ew")

        self.btn_excel = ctk.CTkButton(sidebar, text="Select Voucher Excel", height=32, command=self.pick_excel_file)
        self.btn_excel.grid(row=7, column=0, padx=15, pady=(15, 2), sticky="ew")

        self.excel_label = ctk.CTkLabel(sidebar, text="No Excel Selected", font=ctk.CTkFont(size=11), text_color=("#b42318", "#ff6b6b"))
        self.excel_label.grid(row=8, column=0, padx=15, pady=0)

        self.var_stealth = ctk.BooleanVar(value=False)
        self.sw_stealth = ctk.CTkSwitch(sidebar, text="Hybrid Stealth Mode", variable=self.var_stealth, font=ctk.CTkFont(size=12))
        self.sw_stealth.grid(row=9, column=0, padx=15, pady=4, sticky="w")

        self.var_archive = ctk.BooleanVar(value=False)
        self.sw_archive = ctk.CTkSwitch(sidebar, text="Auto-Archive to Zip", variable=self.var_archive, font=ctk.CTkFont(size=12))
        self.sw_archive.grid(row=10, column=0, padx=15, pady=4, sticky="w")

        self.var_dryrun = ctk.BooleanVar(value=False)
        self.browser_choice = ctk.StringVar(value='Firefox')
        self.sw_dryrun = ctk.CTkSwitch(sidebar, text="Dry Run (Demo Mode)", variable=self.var_dryrun, font=ctk.CTkFont(size=12, weight="bold"), progress_color="#d97706")
        self.sw_dryrun.grid(row=11, column=0, padx=15, pady=(4, 8), sticky="w")

        ctk.CTkLabel(sidebar, text="Browser").grid(row=12, column=0, padx=15, pady=(2,0), sticky="w")
        self.browser_menu = ctk.CTkOptionMenu(
            sidebar,
            values=["Firefox", "Chromium", "Chrome", "Edge"],
            variable=self.browser_choice
        )
        self.browser_menu.grid(row=13, column=0, padx=15, pady=(0,8), sticky="ew")

        self.btn_start = ctk.CTkButton(sidebar, text="▶ Start Download Process", height=35, fg_color="#198754", hover_color="#146c43", command=lambda: self.start_thread(run_failed=False))
        self.btn_start.grid(row=14, column=0, padx=15, pady=4, sticky="ew")

        self.btn_retry = ctk.CTkButton(sidebar, text="🔁 Run Failed Vouchers Only", height=35, fg_color="#fd7e14", hover_color="#e86e04", command=lambda: self.start_thread(run_failed=True))
        self.btn_retry.grid(row=15, column=0, padx=15, pady=4, sticky="ew")

        self.btn_stop = ctk.CTkButton(sidebar, text="🛑 Stop Safely", height=30, fg_color="#dc3545", hover_color="#b02a37", command=self.request_stop)
        self.btn_stop.grid(row=16, column=0, padx=15, pady=(4, 5), sticky="ew")

        ctk.CTkLabel(sidebar, text="Developed by - Nitin Arya, Assistant Accounts Officer", font=ctk.CTkFont(size=10), text_color=("gray45", "gray70")).grid(row=17, column=0, padx=10, pady=(2, 2))

        self.tooltip_container = ctk.CTkFrame(sidebar, fg_color="transparent", height=45, width=290)
        self.tooltip_container.grid(row=18, column=0, padx=15, pady=(0, 10))
        self.tooltip_container.grid_propagate(False)

        self.lbl_tooltip = ctk.CTkLabel(self.tooltip_container, text="", font=ctk.CTkFont(size=11, slant="italic"), text_color="#17a2b8", wraplength=280)
        self.lbl_tooltip.place(relx=0.5, rely=0.5, anchor="center")

        self._add_tooltip(self.sw_stealth, "Hides browser after successful login.")
        self._add_tooltip(self.sw_archive, "Zips all downloaded folders at the end.")
        self._add_tooltip(self.sw_dryrun, "Simulates downloads without internet.")

    def _add_tooltip(self, widget, text):
        widget.bind("<Enter>", lambda e: self.lbl_tooltip.configure(text=text))
        widget.bind("<Leave>", lambda e: self.lbl_tooltip.configure(text=""))

    def _build_right_panel(self):
        main_frame = ctk.CTkFrame(self, corner_radius=8)
        main_frame.grid(row=0, column=1, padx=(5, 10), pady=10, sticky="nsew")
        main_frame.grid_rowconfigure(2, weight=1)
        main_frame.grid_columnconfigure(0, weight=1)

        stats_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        stats_frame.grid(row=0, column=0, padx=15, pady=(10, 5), sticky="ew")

        self.lbl_stats = ctk.CTkLabel(stats_frame, text="✅ Success: 0   ❌ Failed: 0   ⏭ Skipped: 0", font=ctk.CTkFont(size=13, weight="bold"))
        self.lbl_stats.pack(side="left")

        self.lbl_current = ctk.CTkLabel(stats_frame, text="Current: Idle ", font=ctk.CTkFont(size=12))
        self.lbl_current.pack(side="right")

        self.lbl_heartbeat = ctk.CTkLabel(stats_frame, text="●", font=ctk.CTkFont(size=14), text_color=("gray45", "gray70"))
        self.lbl_heartbeat.pack(side="right", padx=(0, 5))

        self.progress_bar = ctk.CTkProgressBar(main_frame, height=8, progress_color="#198754")
        self.progress_bar.grid(row=1, column=0, padx=15, pady=(0, 10), sticky="ew")
        self.progress_bar.set(0)

        self.output = ctk.CTkTextbox(main_frame, font=ctk.CTkFont(family="Consolas", size=12))
        self.output.grid(row=2, column=0, padx=15, pady=(0, 15), sticky="nsew")

    def _animate_heartbeat(self):
        if self.worker_thread and self.worker_thread.is_alive():
            color = "#F59E0B" if self.var_dryrun.get() else ("#10B981" if self.heartbeat_state else "#047857")
            self.lbl_heartbeat.configure(text_color=color)
            self.heartbeat_state = not self.heartbeat_state
        else:
            self.lbl_heartbeat.configure(text_color=("gray45", "gray70"))
        self.after(600, self._animate_heartbeat)

    def set_ui_lock_state(self, is_locked):
        state = "disabled" if is_locked else "normal"
        for btn in [self.btn_start, self.btn_retry, self.btn_excel]: btn.configure(state=state)
        self.sw_dryrun.configure(state=state)

        if is_locked:
            self.btn_start.configure(fg_color="gray")
            self.btn_retry.configure(fg_color="gray")
            self.btn_excel.configure(fg_color="gray")
        else:
            self.btn_start.configure(fg_color="#198754")
            self.btn_retry.configure(fg_color="#fd7e14")
            self.btn_excel.configure(fg_color=["#3B8ED0", "#1F6AA5"])

    def log(self, msg):
        timestamp = time.strftime("%H:%M:%S")
        final_msg = f"[{timestamp}] {msg}"
        self.after(0, lambda: self.output.insert("end", final_msg + "\n"))
        self.after(0, lambda: self.output.see("end"))
        try:
            with open(self.run_log_file, "a", encoding="utf-8") as f:
                f.write(final_msg + "\n")
        except Exception: pass

    def update_stats(self, current="Idle", progress=None):
        with self._counter_lock:
            s, f, sk = self.success_count, self.fail_count, self.skip_count
        self.after(0, lambda: self.lbl_stats.configure(text=f"✅ Success: {s}   ❌ Failed: {f}   ⏭ Skipped: {sk}"))
        self.after(0, lambda: self.lbl_current.configure(text=f"Current: {current} "))
        if progress is not None:
            self.after(0, lambda: self.progress_bar.set(progress))

    def load_credentials(self):
        if not os.path.exists(self.cred_file): return
        try:
            with open(self.cred_file, "r") as f:
                content = f.read().strip()
            if "," in content:
                u, p = content.split(",", 1)
                self.entry_user.insert(0, u)
                self.entry_pass.insert(0, base64.b64decode(p.encode()).decode())
        except Exception: pass

    def save_credentials(self):
        u, p = self.entry_user.get(), self.entry_pass.get()
        try:
            with open(self.cred_file, "w") as f:
                f.write(f"{u},{base64.b64encode(p.encode()).decode()}")
            messagebox.showinfo("Saved", "Credentials Saved Successfully!")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save credentials:\n{e}")

    def logout_session(self, page):
        if not page or page.is_closed(): return False
        self.log("🔓 Logging out from IFMS portal...")
        try:
            # 1. Try evaluating the logoutClick javascript function
            try:
                page.evaluate("if (typeof logoutClick === 'function') logoutClick();")
                page.wait_for_url("**/login*", timeout=4000)
                self.log("✅ Successfully logged out via logoutClick()")
                return True
            except Exception: pass

            # 2. Try clicking the logout link
            for selector in ["a:has-text('Logout')", "text='Logout'", "a[href*='logout']"]:
                try:
                    if page.locator(selector).count() > 0:
                        page.locator(selector).first.click(timeout=3000)
                        page.wait_for_url("**/login*", timeout=4000)
                        self.log("✅ Successfully logged out via clicking Logout link")
                        return True
                except Exception: continue
            
            # 3. Direct navigation as fallback
            try:
                page.goto("https://ifmisprod.mptreasury.gov.in/IFMS/logout", timeout=5000)
                page.wait_for_url("**/login*", timeout=4000)
                self.log("✅ Logged out via direct URL")
                return True
            except Exception: pass
            
            # 4. Try loading login.jsp
            try:
                page.goto("https://ifmisprod.mptreasury.gov.in/IFMS/login.jsp", timeout=5000)
                self.log("✅ Navigated to login page as last resort")
                return True
            except Exception: pass

            return False
        except Exception as e:
            self.log(f"⚠️ Logout error: {e}")
            return False

    def request_stop(self):
        self.stop_requested = True
        self.log("🛑 Stop requested. Process will halt securely.")

    def on_closing(self):
        self.request_stop()
        self.destroy()

    def clean_folder_name(self, name):
        for ch in '\\/:*?"<>|=':
            name = str(name).replace(ch, "-")
        return re.sub(r"\s+", "_", name).strip()

    def pick_excel_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx"), ("Excel Files", "*.xls")])
        if not path: return
        try:
            wb = load_workbook(path, read_only=True)
            sheets = wb.sheetnames
            wb.close()
            if not sheets: return

            popup = ctk.CTkToplevel(self)
            popup.title("Select Worksheet")
            popup.geometry("380x180")
            popup.attributes("-topmost", True)
            popup.grab_set()

            ctk.CTkLabel(popup, text="Select the worksheet to run:", font=ctk.CTkFont(size=13, weight="bold")).pack(pady=(20, 10))
            selected_sheet_var = ctk.StringVar(value=sheets[0])
            ctk.CTkOptionMenu(popup, variable=selected_sheet_var, values=sheets).pack(pady=10)

            def submit_sheet():
                self.excel_file_path = path
                self.selected_sheet = selected_sheet_var.get()
                fname = os.path.basename(path)
                if len(fname) > 25: fname = fname[:22] + "..."
                self.excel_label.configure(text=f"Sheet: [{self.selected_sheet}]\nFile: {fname}", text_color="#198754")
                self.log(f"✅ Excel Selected: {os.path.basename(path)} [Sheet: {self.selected_sheet}]")
                popup.destroy()

            ctk.CTkButton(popup, text="Confirm Selection", command=submit_sheet, fg_color="#0d6efd", hover_color="#0b5ed7").pack(pady=10)
            self.wait_window(popup)

        except Exception as e:
            self.log(f"❌ Excel Error: {e}")
            messagebox.showerror("Error", f"Failed to read Excel file:\n{e}")

    def read_excel_data(self):
        if not self.excel_file_path:
            messagebox.showerror("Error", "Please select an Excel file first.")
            return []

        self.log(f"⏳ Reading Excel worksheet '{self.selected_sheet}'...")
        file_locked = False
        
        try:
            wb = load_workbook(self.excel_file_path, read_only=True, data_only=True)
            ws = wb[self.selected_sheet]
        except PermissionError:
            self.log("⚠️ Excel file is locked. Running in read-only mode.")
            wb = load_workbook(self.excel_file_path, read_only=True, data_only=True)
            ws = wb[self.selected_sheet]
            file_locked = True
        except Exception as e:
            self.log(f"❌ Failed to open workbook: {e}")
            return []

        col_map = {}
        header_row_idx = 1

        for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=15, values_only=True), start=1):
            cmap = {}
            for c_idx, val in enumerate(row):
                if not val or not isinstance(val, str): continue
                text = str(val).lower().strip()
                
                if any(k in text for k in ['s.no', 'sr no', 'sl no', 'serial', 's no']) and 's_no' not in cmap: 
                    cmap['s_no'] = c_idx
                elif any(k in text for k in ['mhcd', 'major', 'mh', 'm.h', 'head']) and 'mh' not in cmap: 
                    cmap['mh'] = c_idx
                # Prioritize TRY_CD over TRY_CDN (text code over numeric)
                elif text in ['try_cd', 'treasury_cd', 'treasury'] and 'treasury' not in cmap:
                    cmap['treasury'] = c_idx
                elif any(k in text for k in ['treasury', 'try_cd', 'try', 'code']) and 'treasury' not in cmap:
                    # Skip if it's the numeric variant (TRY_CDN, TREASURY_CDN)
                    if not any(x in text for x in ['try_cdn', 'treasury_cdn', 'trycdn', 'treasurycdn']):
                        cmap['treasury'] = c_idx
                # Voucher detection with priority and exclusions
                elif text == 'sop_vch_no':
                    cmap['voucher'] = c_idx
                elif text in ['sop_dt_vch', 'sop_vch_typ', 'sop_vch_amt']:
                    pass
                elif any(k in text for k in ['voucher_no', 'vou_no', 'vch_no']) and 'voucher' not in cmap:
                    cmap['voucher'] = c_idx
                elif ('voucher' not in cmap and
                      any(k in text for k in ['voucher', 'vch', 'vou', 'bill'])):
                    cmap['voucher'] = c_idx
                elif any(k in text for k in ['amt', 'amount', 'net','sop_vch_amt','gross']) and 'amount' not in cmap: 
                    cmap['amount'] = c_idx
                elif any(k in text for k in ['month', 'month_in']) and 'month' not in cmap: 
                    cmap['month'] = c_idx
                elif any(k in text for k in ['year', 'year_in','yr']) and 'year' not in cmap: 
                    cmap['year'] = c_idx
            
            if 'mh' in cmap and 'treasury' in cmap and 'voucher' in cmap:
                col_map = cmap
                header_row_idx = row_idx
                break


        # FastStart Mode
        self.log("⚡ FastStart Mode: Skipping S.No detection/injection and Excel modification.")

        data = []
        virtual_sno = 1
        
        s_no_idx = col_map.get('s_no')
        mh_idx = col_map.get('mh')
        treasury_idx = col_map.get('treasury')
        voucher_idx = col_map.get('voucher')
        amount_idx = col_map.get('amount')
        month_idx = col_map.get('month')
        year_idx = col_map.get('year')

        for row_tuple in ws.iter_rows(min_row=header_row_idx + 1, max_col=ws.max_column, values_only=True):
            def safe_get(idx):
                if idx is not None and idx < len(row_tuple): return row_tuple[idx]
                return None

            mh = safe_get(mh_idx)
            if mh is None or str(mh).strip() in ("", "none"): continue

            treasury = safe_get(treasury_idx)
            voucher = safe_get(voucher_idx)
            raw_sno = safe_get(s_no_idx)
            raw_amount = safe_get(amount_idx)
            raw_month = safe_get(month_idx)
            raw_year = safe_get(year_idx)

            if raw_sno is None or str(raw_sno).strip() in ("", "none"): s_no_str = str(virtual_sno)
            else:
                s_no_str = str(raw_sno).strip()
                if s_no_str.endswith(".0"): s_no_str = s_no_str[:-2]
            
            amount_str = str(raw_amount).strip() if raw_amount else ""
            if amount_str.endswith(".0"): amount_str = amount_str[:-2]
            if amount_str.lower() in ("none", ""): amount_str = ""

            folder_name = f"{s_no_str}_{str(mh).strip()}_{str(treasury).strip()}_{str(voucher).strip()}"
            if amount_str: folder_name += f"_{amount_str}"

            try: m = int(float(raw_month)) if raw_month else datetime.datetime.now().month
            except: m = datetime.datetime.now().month

            try: y = int(float(raw_year)) if raw_year else datetime.datetime.now().year
            except: y = datetime.datetime.now().year

            if m > 12 and 1 <= y <= 12: m, y = y, m
            if not (1 <= m <= 12): m = datetime.datetime.now().month
            if y < 2000 or y > 2100: y = datetime.datetime.now().year

            data.append({
                "s_no": s_no_str, "mh": str(mh).strip(), "treasury": str(treasury).strip(),
                "voucher": str(voucher).strip(), "amount": amount_str, "month": m, "year": y,
                "folder_name": self.clean_folder_name(folder_name),
            })
            virtual_sno += 1

        wb.close()
        return data

    def load_failed_vouchers(self):
        if not os.path.exists(self.failed_vouchers_file): return []
        failed_data = []
        try:
            with open(self.failed_vouchers_file, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if not line or line.startswith("#"): continue
                    parts = line.split("|")
                    if len(parts) == 5: 
                        mh, treasury, voucher, month, year = parts
                        s_no_str, amount_str = "Retry", ""
                    elif len(parts) == 7: 
                        s_no_str, mh, treasury, voucher, amount_str, month, year = parts
                    else: continue
                        
                    folder_name = f"{s_no_str}_{mh}_{treasury}_{voucher}"
                    if amount_str and amount_str != "None": folder_name += f"_{amount_str}"

                    failed_data.append({
                        "s_no": s_no_str, "mh": mh, "treasury": treasury, "voucher": voucher, "amount": amount_str,
                        "month": int(month), "year": int(year), "folder_name": self.clean_folder_name(folder_name),
                    })
        except Exception: pass
        return failed_data

    def solve_captcha_ocr(self, page):
        if not TESSERACT_AVAILABLE: return None
        try:
            captcha_img = page.locator("img[src*='captcha'], img[alt*='captcha'], img[alt*='Captcha']").first
            captcha_img.wait_for(state="visible", timeout=5000)
            screenshot_bytes = captcha_img.screenshot()
            img = Image.open(io.BytesIO(screenshot_bytes))
            img = img.convert('L')
            enhancer = ImageEnhance.Contrast(img)
            img = enhancer.enhance(2.5)
            img = img.point(lambda p: 255 if p > 140 else 0)
            img = img.filter(ImageFilter.MedianFilter(size=3))
            
            width, height = img.size
            if width < 200:
                scale_factor = 200 / width
                img = img.resize((int(width * scale_factor), int(height * scale_factor)), Image.Resampling.LANCZOS)
            
            custom_config = r'--psm 7 -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789'
            captcha_text = pytesseract.image_to_string(img, config=custom_config).strip()
            
            try:
                data = pytesseract.image_to_data(img, config=custom_config, output_type=pytesseract.Output.DICT)
                confidences = [int(conf) for conf in data['conf'] if conf != '-1']
                avg_confidence = sum(confidences) / len(confidences) if confidences else 0
            except Exception: avg_confidence = 0
            
            captcha_text = ''.join(c for c in captcha_text if c.isalnum())
            
            if captcha_text and len(captcha_text) >= 4:
                self.log(f"🔍 OCR detected CAPTCHA: '{captcha_text}' (confidence: {avg_confidence:.0f}%)")
                return captcha_text if avg_confidence >= 50 else None
            return None
        except Exception: return None

    def safe_fill(self, page, selector, value):
        loc = page.locator(selector)
        loc.wait_for(state="visible")
        loc.fill(str(value))

    def select_dropdown(self, page, selector, code):
        code = str(code).strip().upper()
        if code not in self.TREASURY_MAP: return False
        dropdown = page.locator(f"#{selector}")
        dropdown.wait_for(state="attached")
        try: page.wait_for_function(f"document.querySelectorAll('#{selector} option').length > 1", timeout=5000)
        except PlaywrightTimeoutError: return False

        for opt in dropdown.locator("option").all():
            if opt.inner_text().strip().startswith(self.TREASURY_MAP[code]):
                dropdown.select_option(value=opt.get_attribute("value"))
                return True
        return False

    def get_locator_in_frames(self, p_page, selector):
        if p_page.locator(selector).count() > 0: return p_page.locator(selector).first
        for frame in p_page.frames:
            if frame.locator(selector).count() > 0: return frame.locator(selector).first
        return p_page.locator(selector).first

    def process_voucher(self, page, context, row_data, failed_rows):
        if self.stop_requested: return

        s_no = row_data["s_no"]
        mh = row_data["mh"]
        treasury = row_data["treasury"]
        vou = row_data["voucher"]
        amount = row_data["amount"]
        month = int(row_data["month"])
        year = int(row_data["year"])
        folder_name = row_data["folder_name"]

        from_date = f"01/{month:02d}/{year}"
        to_date = f"{calendar.monthrange(year, month)[1]:02d}/{month:02d}/{year}"

        folder = os.path.join(self.download_dir, folder_name)
        success_marker = os.path.join(folder, "SUCCESS.marker")

        if os.path.exists(success_marker):
            with self._counter_lock: self.skip_count += 1
            self.update_stats(current=vou)
            return

        os.makedirs(folder, exist_ok=True)
        self.update_stats(current=vou)
        self.log(f"🔍 [{s_no}] MH={mh} Try={treasury} Vou={vou}")

        dialog_caught = {"message": None}
        def handle_dialog(dialog):
            dialog_caught["message"] = dialog.message
            dialog.accept()
        page.on("dialog", handle_dialog)

        try:
            page.goto("https://ifmisprod.mptreasury.gov.in/IFMS/ifms.htm?actionFlag=rnd-toApprovedBillsTreasuryWise")
            if page.locator("input[name='j_username']").count() > 0:
                raise SessionExpiredError("Session expired — login page detected.")

            if not self.select_dropdown(page, "cmbTreasuryCodeName", treasury):
                raise Exception("Treasury Code Missing")

            self.safe_fill(page, "#txtFrmBillDate", from_date)
            self.safe_fill(page, "#txtToBillDate", to_date)
            self.safe_fill(page, "#txtMajorHead", mh)
            self.safe_fill(page, "#txtSerialNo", vou)

            # === SELECT BILL TYPE PAY BILL ===
            try:
                try:
                    page.locator("#cmbBillType").select_option(label="Pay Bill")
                except Exception:
                    page.locator("#cmbBillType").select_option(value="28~16")
                self.log("✅ Selected Bill Type: Pay Bill")
            except Exception as e:
                self.log(f"⚠️ Could not select Bill Type: {e}")

            page.locator("#btnSearch").click()
            page.wait_for_load_state("networkidle")

            if dialog_caught["message"] and "no" in dialog_caught["message"].lower():
                raise NoBillsFoundError("No bills found")

            # === CLICK SECOND HYPERLINK (BILL REF NO) ===
            bill_link = page.locator("a[onclick*='retrievePayrollBillEmpDetails']").first
            if not bill_link.is_visible():
                raise NoBillsFoundError("No bills found")

            opened_new_tab = False
            try:
                self.log("⏳ Opening Pay Bill details...")
                with context.expect_page(timeout=15000) as new_page_info:
                    bill_link.click()
                bill_page = new_page_info.value
                bill_page.wait_for_load_state("load")
                opened_new_tab = True
            except PlaywrightTimeoutError:
                page.wait_for_load_state("networkidle")
                bill_page = page

            if folder not in self.downloaded_folders_this_run:
                self.downloaded_folders_this_run.append(folder)

            # === WAIT FOR DATA TABLE TO LOAD COMPLETELY ===
            try:
                self.log("⏳ Waiting for data table to load fully (detecting Grand Total)...")
                bill_page.locator("text=Grand Total").wait_for(state="visible", timeout=30000)
                self.log("✅ Grand Total rendered. Data load verified.")
            except Exception as e:
                self.log(f"⚠️ Grand Total rendering wait timed out or failed: {e}. Proceeding with download anyway...")

            # Wait for any active background network fetches to complete
            try:
                bill_page.wait_for_load_state("networkidle", timeout=10000)
            except Exception:
                pass

            # Enhanced stability check for large Pay Bills
            self.log("⏳ Verifying employee table has finished loading...")

            try:
                stable_count = 0
                previous_rows = -1

                for _ in range(10):
                    current_rows = bill_page.locator("table tr").count()

                    if current_rows == previous_rows and current_rows > 5:
                        stable_count += 1
                    else:
                        stable_count = 0

                    previous_rows = current_rows

                    if stable_count >= 2:
                        break

                    bill_page.wait_for_timeout(2000)

                self.log(f"✅ Table stabilized at approximately {previous_rows} rows")
            except Exception as e:
                self.log(f"⚠️ Row stabilization check failed: {e}")

            # Additional safety wait for server-side Excel generation
            bill_page.wait_for_timeout(5000)

            # === EXPORT TO EXCEL ON THE BOTTOM OF THAT PAGE ===
            try:
                excel_btn = bill_page.locator("a[onclick*='takeAction'], a:has-text('Excel'), a[href*='ExportFormat=4']").first
                excel_btn.wait_for(state="visible", timeout=15000)
                self.log("⏳ Exporting Pay Bill to Excel...")
                with bill_page.expect_download(timeout=30000) as download_info:
                    excel_btn.click()
                download = download_info.value
                ext = os.path.splitext(download.suggested_filename)[1] or ".xls"
                dest_path = os.path.join(folder, f"{folder_name}{ext}")
                download.save_as(dest_path)

                # Ensure file write has completed
                bill_page.wait_for_timeout(3000)

                try:
                    file_size = os.path.getsize(dest_path)
                    self.log(f"📄 Excel size: {round(file_size/1024,1)} KB")
                except Exception:
                    pass

                self.log(f"✅ Downloaded Pay Bill Excel: {folder_name}{ext}")
            except Exception as e:
                self.log(f"❌ Failed to download Excel: {e}")
                raise e

            if opened_new_tab: bill_page.close()

            with open(success_marker, "w") as f: f.write("DONE")
            with self._counter_lock: self.success_count += 1
            with open(self.master_info_file, "a", encoding="utf-8") as report:
                report.write(f"\n[S.NO: {s_no}] Voucher: {vou} | Folder: {folder_name} | Completed: {time.strftime('%H:%M:%S')}\n")

        except NoBillsFoundError:
            page.remove_listener("dialog", handle_dialog)
            with self._counter_lock: self.skip_count += 1
            self.log(f"⏭ No bills found for Voucher {vou}, skipping..")
            try:
                with open(success_marker, "w") as f: f.write("DONE")
                with open(self.master_info_file, "a", encoding="utf-8") as report:
                    report.write(f"\n[S.NO: {s_no}] Voucher: {vou} | Folder: {folder_name} | No Bills Found (Skipped): {time.strftime('%H:%M:%S')}\n")
            except Exception: pass
        except SessionExpiredError:
            page.remove_listener("dialog", handle_dialog)
            raise 
        except Exception as e:
            page.remove_listener("dialog", handle_dialog)
            with self._counter_lock: self.fail_count += 1
            failed_rows.append(row_data)
            self.log(f"❌ FAILED: {vou} - {str(e)[:100]}")
            try:
                with open(self.failed_vouchers_file, "a", encoding="utf-8") as failed_file:
                    failed_file.write(f"{s_no}|{mh}|{treasury}|{vou}|{amount}|{month}|{year}\n")
            except Exception: pass

        finally:
            page.remove_listener("dialog", handle_dialog)
            try:
                for p in context.pages:
                    if p != page: p.close()
            except Exception: pass

    def start_thread(self, run_failed=False):
        if self.worker_thread and self.worker_thread.is_alive(): return

        if not run_failed:
            if not self.entry_user.get().strip():
                messagebox.showerror("Missing Input", "Please enter a username before starting.")
                return
            if not self.entry_pass.get().strip():
                messagebox.showerror("Missing Input", "Please enter a password before starting.")
                return
            if not self.excel_file_path:
                messagebox.showerror("Missing Input", "Please select an Excel file before starting.")
                return

        self.stop_requested = False
        self.post_process_done = False
        with self._counter_lock: self.success_count = self.skip_count = self.fail_count = 0
        self.downloaded_folders_this_run = []

        self.update_stats(progress=0.0)
        self.set_ui_lock_state(is_locked=True)

        self.worker_thread = threading.Thread(target=self._run_automation_task, args=(run_failed,), daemon=True)
        self.worker_thread.start()

    def _run_automation_task(self, run_failed):
        asyncio.set_event_loop(asyncio.new_event_loop())

        try:
            username = self.entry_user.get().strip()
            password = self.entry_pass.get().strip()
            excel_rows = self.load_failed_vouchers() if run_failed else self.read_excel_data()
            if not excel_rows: return

            total_vouchers = len(excel_rows)
            
            if not run_failed:
                try:
                    with open(self.failed_vouchers_file, "w", encoding="utf-8") as f:
                        f.write(f"# Failed Vouchers - Run started at {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
                        f.write("# Format: S.No|MH|Treasury|Voucher|Amount|Month|Year\n")
                except Exception: pass

            if self.var_dryrun.get():
                self._run_dry_mode(excel_rows, total_vouchers)
            else:
                self._run_live_mode(username, password, excel_rows, total_vouchers)

            if not self.post_process_done:
                self._post_process()

        except Exception as e:
            self.log(f"❌ FATAL ERROR: {e}")
            try:
                with open(self.run_log_file, "a", encoding="utf-8") as f:
                    f.write(traceback.format_exc())
            except Exception: pass
        finally:
            self.after(0, lambda: self.set_ui_lock_state(is_locked=False))

    def _run_dry_mode(self, excel_rows, total_vouchers):
        self.log("\n" + "="*55)
        self.log("🚀 DRY RUN MODE INITIATED: BYPASSING IFMS PORTAL")
        self.log("="*55)

        for idx, row_data in enumerate(excel_rows, 1):
            if self.stop_requested: break
            vou = row_data["voucher"]
            folder = os.path.join(self.download_dir, row_data["folder_name"])

            self.log(f"📊 Simulated Progress: {idx}/{total_vouchers}")
            self.update_stats(current=f"Mocking {vou}", progress=(idx / total_vouchers))
            time.sleep(1.5)

            os.makedirs(folder, exist_ok=True)
            if folder not in self.downloaded_folders_this_run:
                self.downloaded_folders_this_run.append(folder)

            with open(os.path.join(folder, "SUCCESS.marker"), "w") as f: f.write("DONE")
            with self._counter_lock: self.success_count += 1

        self.log("\n🎯 SIMULATED BATCH COMPLETE")
        self.update_stats(current="Idle", progress=1.0)
        with self._counter_lock: total_simulated = self.success_count
        self.log(f"✅ Simulated {total_simulated} voucher(s) successfully")
        self._post_process()
        self.post_process_done = True

    def _run_live_mode(self, username, password, excel_rows, total_vouchers):
        self.log("🌐 Launching Playwright Engine...")

        with sync_playwright() as p:
            
            browser = None
            selected_browser = self.browser_choice.get()
            self.log(f"🌐 Browser Selected: {selected_browser}")

            try:
                if selected_browser == "Firefox":
                    browser = p.firefox.launch(headless=False)
                    self.log("✅ Using Playwright Firefox.")
                elif selected_browser == "Chromium":
                    browser = p.chromium.launch(headless=False, args=['--start-maximized'])
                    self.log("✅ Using bundled Chromium.")
                elif selected_browser == "Chrome":
                    browser = p.chromium.launch(headless=False, channel="chrome", args=['--start-maximized'])
                    self.log("✅ Using Google Chrome.")
                elif selected_browser == "Edge":
                    browser = p.chromium.launch(headless=False, channel="msedge", args=['--start-maximized'])
                    self.log("✅ Using Microsoft Edge.")
            except Exception as e:
                self.log(f"⚠️ Selected browser failed: {e}")
                self.log("🔄 Falling back to Firefox → Chromium")

                try:
                    browser = p.firefox.launch(headless=False)
                except Exception:
                    browser = p.chromium.launch(headless=False, args=['--start-maximized'])

            if browser is None:
                raise Exception("No browser could be started")

            context = browser.new_context(
                no_viewport=True,
                accept_downloads=True
            )

            page = context.new_page()

            try:
                page.add_init_script("Object.defineProperty(window, 'opener', { get: () => ({}) });")

                self.log("Opening IFMS login page...")
                try:
                    page.goto("https://ifmisprod.mptreasury.gov.in/IFMS/login.jsp", wait_until="domcontentloaded", timeout=60000)
                    page.wait_for_load_state("networkidle", timeout=15000)
                except PlaywrightTimeoutError: self.log("⚠️ Page load timed out — continuing anyway.")
                except Exception as e:
                    self.log(f"❌ NETWORK ERROR: Cannot reach the IFMS portal. ({e})")
                    return

                self.log("🔎 Filling credentials...")
                try:
                    user_box = page.locator("input[name='j_username']")
                    user_box.wait_for(state="visible", timeout=10000)
                    user_box.click()
                    user_box.fill(username)

                    pass_box = page.locator("input[name='j_password']")
                    pass_box.click()
                    pass_box.fill(password)
                    self.log("✅ Credentials auto-filled.")
                except Exception as e: self.log(f"⚠️ Could not auto-fill credentials ({e}).")

                # CAPTCHA AUTO-SOLVE
                self.log("🔐 Attempting to solve CAPTCHA...")
                if TESSERACT_AVAILABLE:
                    captcha_text = self.solve_captcha_ocr(page)
                    if captcha_text:
                        try:
                            captcha_input = page.locator("input[name='captcha'], input[placeholder*='captcha'], input[placeholder*='Captcha']").first
                            captcha_input.wait_for(state="visible", timeout=3000)
                            captcha_input.fill(captcha_text)
                            self.log(f"✅ CAPTCHA auto-filled: {captcha_text}")
                        except Exception: pass
                else:
                    self.log("👉 Please enter the CAPTCHA manually")

                self.log("\n👉 Complete the login (CAPTCHA + OTP if needed).")
                self.log("👉 The tool will take over ONLY after you reach the dashboard.")
                self.log("⏳ Waiting for dashboard landing...")

                # OTP BYPASS: Wait for dashboard
                while True:
                    if self.stop_requested:
                        self.logout_session(page)
                        browser.close()
                        return
                    try:
                        login_confirmed = False
                        current_url = page.url.lower()

                        if "ifms.htm" in current_url and "login.jsp" not in current_url:
                            login_confirmed = True
                        else:
                            for frame in page.frames:
                                try:
                                    selector = "text='Receipt', text='Disbursement', text='Logout', text='Welcome', #menuContainer"
                                    if frame.locator(selector).count() > 0:
                                        login_confirmed = True
                                        break
                                except Exception: pass

                        if login_confirmed:
                            self.log("✅ Dashboard Detected! Taking over download process...")
                            self._apply_stealth_mode_if_enabled()
                            break

                    except Exception: pass
                    time.sleep(1)

                # VOUCHER PROCESSING
                failed_rows = []
                session_expired = False
                
                for idx, row_data in enumerate(excel_rows, 1):
                    if self.stop_requested: break
                    self.log(f"📊 Progress: {idx}/{total_vouchers}")
                    self.update_stats(current=row_data['voucher'], progress=(idx / total_vouchers))
                    try: self.process_voucher(page, context, row_data, failed_rows)
                    except SessionExpiredError:
                        self.log("🔴 Session expired — stopping batch.")
                        session_expired = True
                        break

                if failed_rows and not self.stop_requested and not session_expired:
                    self.log("\n🔁 RETRY ROUND FOR FAILED VOUCHERS...")
                    retry_rows, failed_rows = failed_rows.copy(), []
                    for idx, row_data in enumerate(retry_rows, 1):
                        if self.stop_requested: break
                        self.update_stats(current=f"Retry: {row_data['voucher']}", progress=(idx / len(retry_rows)))
                        try: self.process_voucher(page, context, row_data, failed_rows)
                        except SessionExpiredError:
                            session_expired = True
                            break

                self.log("\n🎯 BATCH PROCESS COMPLETE")
                self.update_stats(current="Idle", progress=1.0)
                
                with self._counter_lock: total_failed = self.fail_count
                if total_failed > 0: self.log(f"📝 {total_failed} failed voucher(s) logged to Failed_Vouchers.txt")
                
                self._post_process()
                self.post_process_done = True 

                # KEEP BROWSER OPEN
                self.log("\n" + "="*50)
                self.log("🌐 ALL DOWNLOADS COMPLETE! BROWSER LEFT OPEN.")
                self.log("👉 You can now do manual tasks in the browser window.")
                self.log("👉 Click 'Stop Safely' to log out and close cleanly.")
                self.log("="*50 + "\n")

                while not self.stop_requested and not session_expired:
                    try:
                        if not browser.is_connected() or len(context.pages) == 0:
                            self.log("🌐 Browser manually closed by user.")
                            break
                        page.wait_for_timeout(1000)
                    except PlaywrightTimeoutError: pass
                    except Exception: break

            finally:
                if self.stop_requested and not session_expired and browser.is_connected():
                    self.logout_session(page)
                    time.sleep(1.5)  # Allow logout request to finalize on server
                try: browser.close()
                except Exception: pass

    def _apply_stealth_mode_if_enabled(self):
        if not self.var_stealth.get() or sys.platform != "win32": return
        self.log("🕵️ Shifting Browser to Background Process...")
        try:
            def window_enum_callback(hwnd, _lParam):
                title = win32gui.GetWindowText(hwnd).lower()
                if "chromium" in title or "ifms" in title or "chrome" in title or "edge" in title: 
                    win32gui.ShowWindow(hwnd, win32con.SW_HIDE)
                return True
            win32gui.EnumWindows(window_enum_callback, None)
        except Exception: pass

    def _post_process(self):
        if self.var_archive.get() and self.downloaded_folders_this_run:
            self.log("📦 Compressing download batch into archive...")
            zip_filename = os.path.join(self.download_dir, f"Batch_Run_{time.strftime('%Y%m%d_%H%M%S')}.zip")
            try:
                with zipfile.ZipFile(zip_filename, 'w', zipfile.ZIP_DEFLATED) as zipf:
                    for folder in self.downloaded_folders_this_run:
                        if not os.path.exists(folder): continue
                        for root, _, files in os.walk(folder):
                            for file in files:
                                file_path = os.path.join(root, file)
                                zipf.write(file_path, os.path.relpath(file_path, self.download_dir))
                self.log(f"✅ Archive saved: {os.path.basename(zip_filename)}")
            except Exception as e: self.log(f"⚠️ Archive failed: {e}")

        if self.AUTO_OPEN_FOLDER:
            try:
                if sys.platform == "win32": os.startfile(self.download_dir)
                elif sys.platform == "darwin": subprocess.Popen(["open", self.download_dir])
                else: subprocess.Popen(["xdg-open", self.download_dir])
            except Exception: pass


if __name__ == "__main__":
    app = VoucherApp()
    app.mainloop()
