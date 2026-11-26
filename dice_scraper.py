"""
Dice Job Scraper with GUI, All Filters, and Profile Save/Load
--------------------------------------------------------------
Requirements:
    pip install selenium pandas openpyxl webdriver-manager pyautogui
"""

import os
import sys
import json
import random
import time
import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
import pyautogui
from datetime import datetime
import threading
from urllib.parse import urlparse, parse_qs, unquote

from module.open_chrome import create_driver

# ── Profile directory (auto-created next to script) ─────────────────────────

# ── Base path helpers ───────────────────────────────────────────────────────
def get_base_path() -> str:
    """For user data (profiles, outputs) — always next to the exe."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

PROFILES_DIR = os.path.join(get_base_path(), "profiles")
os.makedirs(PROFILES_DIR, exist_ok=True)

# ── Output directory helper ──────────────────────────────────────────────────
def get_output_path() -> str:
    now = datetime.now()
    year  = now.strftime("%Y")
    month = now.strftime("%B")
    fname = f"dice_jobs_{now.strftime('%d')}_{month}.xlsx"
    folder = os.path.join(get_base_path(), "outputs", year, month)
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, fname)


# ===========================
# FILTER CONFIRMATION POPUP
# ===========================
class FilterConfirmPopup:
    def __init__(self, parent, keyword, location, max_pages, output, filters):
        self.result = False

        self.win = tk.Toplevel(parent)
        self.win.title("Confirm Search Settings")
        self.win.geometry("520x560")
        self.win.resizable(False, False)
        self.win.grab_set()
        self.win.focus_force()

        ttk.Label(self.win, text="Review Search Settings",
                  font=('Arial', 13, 'bold')).pack(pady=(18, 4))
        ttk.Label(self.win, text="Filters have been applied. Everything look correct?",
                  font=('Arial', 9), foreground='gray').pack(pady=(0, 10))
        ttk.Separator(self.win, orient='horizontal').pack(fill=tk.X, padx=20, pady=4)

        container = ttk.Frame(self.win)
        container.pack(fill=tk.BOTH, expand=True, padx=20, pady=6)

        canvas = tk.Canvas(container, highlightthickness=0)
        sb = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas, padding=(10, 6))
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        def row(label, value, good=True):
            color = '#1a7f37' if good else '#b08000'
            f = ttk.Frame(inner)
            f.pack(fill=tk.X, pady=2)
            ttk.Label(f, text=f"{label}:", width=22, anchor=tk.W,
                      font=('Arial', 9, 'bold')).pack(side=tk.LEFT)
            ttk.Label(f, text=value, foreground=color,
                      font=('Arial', 9)).pack(side=tk.LEFT)

        def section(title):
            ttk.Label(inner, text=title, font=('Arial', 9, 'bold', 'underline'),
                      foreground='#333').pack(anchor=tk.W, pady=(10, 2))

        section("Search")
        row("Keyword",   keyword   or "—")
        row("Location",  location  or "—")
        row("Max Pages", max_pages if max_pages else "All")
        row("Output File", output  or "—")

        section("Filters Applied")
        row("Easy Apply", "Yes" if filters.get("easy_apply") else "No",
            good=bool(filters.get("easy_apply")))

        posted_map = {"": "No preference", "NO_PREFERENCE": "No preference",
                      "ONE": "Today", "THREE": "Last 3 days", "SEVEN": "Last 7 days"}
        row("Posted Date", posted_map.get(filters.get("posted_date", ""), "No preference"))

        wt = filters.get("workplace_types") or []
        row("Work Settings",   ", ".join(wt) if wt else "Any")

        et = filters.get("employment_types") or []
        row("Employment Type", ", ".join(et) if et else "Any")

        er = filters.get("employer_types") or []
        row("Employer Type",   ", ".join(er) if er else "Any")

        row("Willing to Sponsor", "Yes" if filters.get("willing_to_sponsor") else "No",
            good=bool(filters.get("willing_to_sponsor")))

        ttk.Separator(self.win, orient='horizontal').pack(fill=tk.X, padx=20, pady=8)
        btn_frame = ttk.Frame(self.win)
        btn_frame.pack(pady=(0, 16))

        tk.Button(btn_frame, text="✅  Continue Scraping",
                  bg='#1a7f37', fg='white', font=('Arial', 10, 'bold'),
                  width=20, relief=tk.FLAT, cursor='hand2',
                  command=self._continue).grid(row=0, column=0, padx=10)

        tk.Button(btn_frame, text="✖  Cancel",
                  bg='#cc2200', fg='white', font=('Arial', 10, 'bold'),
                  width=12, relief=tk.FLAT, cursor='hand2',
                  command=self._cancel).grid(row=0, column=1, padx=10)

        parent.wait_window(self.win)

    def _continue(self):
        self.result = True
        self.win.destroy()

    def _cancel(self):
        self.result = False
        self.win.destroy()


# ===========================
# GUI CLASS
# ===========================
class DiceScraperGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Dice Job Scraper - Advanced Filters")
        self.root.geometry("700x950")
        self.root.resizable(False, False)
        style = ttk.Style()
        style.theme_use('clam')

        canvas = tk.Canvas(root)
        scrollbar = ttk.Scrollbar(root, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas, padding="20")
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        main_frame = scrollable_frame

        ttk.Label(main_frame, text="Dice Job Scraper", font=('Arial', 16, 'bold')).grid(
            row=0, column=0, columnspan=2, pady=(0, 8))

        # ── Credentials Section ──────────────────────────────────────────────
        cred_frame = ttk.LabelFrame(main_frame, text=" Dice Account Credentials ", padding=(12, 8))
        cred_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 6), padx=4)

        ttk.Label(cred_frame, text="Email:", font=('Arial', 9, 'bold')).grid(
            row=0, column=0, sticky=tk.W, pady=4)
        self.email_var = tk.StringVar()
        ttk.Entry(cred_frame, textvariable=self.email_var, width=40).grid(
            row=0, column=1, sticky=tk.W, padx=(10, 0))

        ttk.Label(cred_frame, text="Password:", font=('Arial', 9, 'bold')).grid(
            row=1, column=0, sticky=tk.W, pady=4)
        self.password_var = tk.StringVar()
        self.password_entry = ttk.Entry(cred_frame, textvariable=self.password_var, width=40, show="\u25cf")
        self.password_entry.grid(row=1, column=1, sticky=tk.W, padx=(10, 0))

        self.show_pw_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(cred_frame, text="Show", variable=self.show_pw_var,
                        command=self._toggle_password_visibility).grid(row=1, column=2, padx=(8, 0))

        self.logged_in_label_var = tk.StringVar(value="")
        ttk.Label(cred_frame, textvariable=self.logged_in_label_var,
                  font=('Arial', 8), foreground='green').grid(
            row=2, column=0, columnspan=3, sticky=tk.W, pady=(2, 0))

        ttk.Label(cred_frame,
                  text="\u26a0  Credentials are used for this session only and never saved to disk.",
                  font=('Arial', 8), foreground='gray').grid(
            row=3, column=0, columnspan=3, sticky=tk.W)


        ttk.Separator(main_frame, orient='horizontal').grid(
            row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=8)

        profile_bar = ttk.Frame(main_frame)
        profile_bar.grid(row=3, column=0, columnspan=2, pady=(0, 8))
        ttk.Label(profile_bar, text="Profile:", font=('Arial', 9, 'bold')).grid(row=0, column=0, padx=(0, 6))
        self.profile_name_var = tk.StringVar(value="my_profile")
        ttk.Entry(profile_bar, textvariable=self.profile_name_var, width=20).grid(row=0, column=1, padx=(0, 6))
        ttk.Button(profile_bar, text="💾  Save Profile", command=self.save_profile, width=16).grid(row=0, column=2, padx=(0, 6))
        ttk.Button(profile_bar, text="📂  Load Profile", command=self.load_profile, width=16).grid(row=0, column=3)

        ttk.Separator(main_frame, orient='horizontal').grid(
            row=4, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=8)

        ttk.Label(main_frame, text="Search Parameters", font=('Arial', 11, 'bold')).grid(
            row=5, column=0, columnspan=2, sticky=tk.W, pady=(0, 8))

        ttk.Label(main_frame, text="Job Keyword:").grid(row=6, column=0, sticky=tk.W, pady=4)
        self.keyword_var = tk.StringVar(value="Python Developer")
        ttk.Entry(main_frame, textvariable=self.keyword_var, width=50).grid(row=6, column=1, sticky=tk.W, padx=(10, 0))

        ttk.Label(main_frame, text="Location:").grid(row=7, column=0, sticky=tk.W, pady=4)
        self.location_var = tk.StringVar(value="New York, NY")
        ttk.Entry(main_frame, textvariable=self.location_var, width=50).grid(row=7, column=1, sticky=tk.W, padx=(10, 0))

        ttk.Label(main_frame, text="Max Pages:").grid(row=8, column=0, sticky=tk.W, pady=4)
        self.max_pages_var = tk.StringVar(value="10")
        ttk.Entry(main_frame, textvariable=self.max_pages_var, width=50).grid(row=8, column=1, sticky=tk.W, padx=(10, 0))
        ttk.Label(main_frame, text="(Leave empty or 0 for all pages)", font=('Arial', 8)).grid(
            row=9, column=1, sticky=tk.W, padx=(10, 0))

        ttk.Separator(main_frame, orient='horizontal').grid(
            row=10, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=12)

        ttk.Label(main_frame, text="Filters", font=('Arial', 11, 'bold')).grid(
            row=11, column=0, columnspan=2, sticky=tk.W, pady=(0, 8))

        ttk.Label(main_frame, text="Job Post Features:", font=('Arial', 9, 'bold')).grid(
            row=12, column=0, columnspan=2, sticky=tk.W)
        self.easy_apply_var = tk.BooleanVar()
        ttk.Checkbutton(main_frame, text="Easy Apply", variable=self.easy_apply_var).grid(
            row=13, column=0, columnspan=2, sticky=tk.W, padx=(20, 0))

        ttk.Label(main_frame, text="Posted Date:", font=('Arial', 9, 'bold')).grid(
            row=14, column=0, columnspan=2, sticky=tk.W, pady=(8, 0))
        self.posted_date_var = tk.StringVar(value="")
        posted_frame = ttk.Frame(main_frame)
        posted_frame.grid(row=15, column=0, columnspan=2, sticky=tk.W, padx=(20, 0))
        for label, val in [("No preference", ""), ("Today", "ONE"),
                           ("Last 3 days", "THREE"), ("Last 7 days", "SEVEN")]:
            ttk.Radiobutton(posted_frame, text=label, variable=self.posted_date_var, value=val).pack(anchor=tk.W)

        ttk.Label(main_frame, text="Work Settings:", font=('Arial', 9, 'bold')).grid(
            row=16, column=0, columnspan=2, sticky=tk.W, pady=(8, 0))
        wp_frame = ttk.Frame(main_frame)
        wp_frame.grid(row=17, column=0, columnspan=2, sticky=tk.W, padx=(20, 0))
        self.remote_var = tk.BooleanVar()
        self.hybrid_var = tk.BooleanVar()
        self.onsite_var = tk.BooleanVar()
        ttk.Checkbutton(wp_frame, text="Remote",  variable=self.remote_var).pack(anchor=tk.W)
        ttk.Checkbutton(wp_frame, text="Hybrid",  variable=self.hybrid_var).pack(anchor=tk.W)
        ttk.Checkbutton(wp_frame, text="On-Site", variable=self.onsite_var).pack(anchor=tk.W)

        ttk.Label(main_frame, text="Employment Type:", font=('Arial', 9, 'bold')).grid(
            row=18, column=0, columnspan=2, sticky=tk.W, pady=(8, 0))
        em_frame = ttk.Frame(main_frame)
        em_frame.grid(row=19, column=0, columnspan=2, sticky=tk.W, padx=(20, 0))
        self.fulltime_var   = tk.BooleanVar()
        self.parttime_var   = tk.BooleanVar()
        self.contract_var   = tk.BooleanVar()
        self.thirdparty_var = tk.BooleanVar()
        self.internship_var = tk.BooleanVar()
        for text, var in [("Full time",   self.fulltime_var),
                          ("Part time",   self.parttime_var),
                          ("Contract",    self.contract_var),
                          ("Third Party", self.thirdparty_var),
                          ("Internship",  self.internship_var)]:
            ttk.Checkbutton(em_frame, text=text, variable=var).pack(anchor=tk.W)

        ttk.Label(main_frame, text="Employer Type:", font=('Arial', 9, 'bold')).grid(
            row=20, column=0, columnspan=2, sticky=tk.W, pady=(8, 0))
        er_frame = ttk.Frame(main_frame)
        er_frame.grid(row=21, column=0, columnspan=2, sticky=tk.W, padx=(20, 0))
        self.directhire_var = tk.BooleanVar()
        self.recruiter_var  = tk.BooleanVar()
        self.other_var      = tk.BooleanVar()
        for text, var in [("Direct hire", self.directhire_var),
                          ("Recruiter",   self.recruiter_var),
                          ("Other",       self.other_var)]:
            ttk.Checkbutton(er_frame, text=text, variable=var).pack(anchor=tk.W)

        ttk.Label(main_frame, text="Work Authorization:", font=('Arial', 9, 'bold')).grid(
            row=22, column=0, columnspan=2, sticky=tk.W, pady=(8, 0))
        self.sponsor_var = tk.BooleanVar()
        ttk.Checkbutton(main_frame, text="Willing to sponsor", variable=self.sponsor_var).grid(
            row=23, column=0, columnspan=2, sticky=tk.W, padx=(20, 0))

        ttk.Separator(main_frame, orient='horizontal').grid(
            row=24, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=12)

        ttk.Label(main_frame, text="Output File:").grid(row=25, column=0, sticky=tk.W, pady=4)
        out_frame = ttk.Frame(main_frame)
        out_frame.grid(row=25, column=1, sticky=tk.W, padx=(10, 0))
        self.output_var = tk.StringVar(value=get_output_path())
        ttk.Entry(out_frame, textvariable=self.output_var, width=35).grid(row=0, column=0)
        ttk.Button(out_frame, text="Browse", command=self.browse_output).grid(row=0, column=1, padx=(5, 0))

        self.headless_var = tk.BooleanVar()
        ttk.Checkbutton(main_frame, text="Run in headless mode", variable=self.headless_var).grid(
            row=26, column=0, columnspan=2, sticky=tk.W, pady=8)

        ttk.Separator(main_frame, orient='horizontal').grid(
            row=27, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=8)

        self.status_var = tk.StringVar(value="Ready to start scraping...")
        ttk.Label(main_frame, textvariable=self.status_var, font=('Arial', 9), foreground='blue').grid(
            row=28, column=0, columnspan=2, pady=4)
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate', length=600)
        self.progress.grid(row=29, column=0, columnspan=2, pady=4)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.grid(row=30, column=0, columnspan=2, pady=16)
        self.start_btn = ttk.Button(btn_frame, text="Start Scraping", command=self.start_scraping, width=20)
        self.start_btn.grid(row=0, column=0, padx=5)
        self.stop_btn = ttk.Button(btn_frame, text="Stop", command=self.stop_scraping,
                                   state=tk.DISABLED, width=20)
        self.stop_btn.grid(row=0, column=1, padx=5)

        self.scraper = None
        self.scraping_thread = None
        self.stop_flag = False

    # =========================================================================
    # CREDENTIAL HELPERS
    # =========================================================================
    def _toggle_password_visibility(self):
        self.password_entry.config(show="" if self.show_pw_var.get() else "\u25cf")

    # =========================================================================
    # PROFILE SAVE / LOAD
    # =========================================================================
    def _collect_inputs(self) -> dict:
        return {
            "keyword":            self.keyword_var.get(),
            "location":           self.location_var.get(),
            "max_pages":          self.max_pages_var.get(),
            "output":             self.output_var.get(),
            "headless":           self.headless_var.get(),
            "easy_apply":         self.easy_apply_var.get(),
            "posted_date":        self.posted_date_var.get(),
            "remote":             self.remote_var.get(),
            "hybrid":             self.hybrid_var.get(),
            "onsite":             self.onsite_var.get(),
            "fulltime":           self.fulltime_var.get(),
            "parttime":           self.parttime_var.get(),
            "contract":           self.contract_var.get(),
            "thirdparty":         self.thirdparty_var.get(),
            "internship":         self.internship_var.get(),
            "directhire":         self.directhire_var.get(),
            "recruiter":          self.recruiter_var.get(),
            "other":              self.other_var.get(),
            "willing_to_sponsor": self.sponsor_var.get(),
        }

    def _apply_inputs(self, data: dict):
        self.keyword_var.set(data.get("keyword", ""))
        self.location_var.set(data.get("location", ""))
        self.max_pages_var.set(data.get("max_pages", "10"))
        self.output_var.set(data.get("output", get_output_path()))
        self.headless_var.set(data.get("headless", False))
        self.easy_apply_var.set(data.get("easy_apply", False))
        self.posted_date_var.set(data.get("posted_date", ""))
        self.remote_var.set(data.get("remote", False))
        self.hybrid_var.set(data.get("hybrid", False))
        self.onsite_var.set(data.get("onsite", False))
        self.fulltime_var.set(data.get("fulltime", False))
        self.parttime_var.set(data.get("parttime", False))
        self.contract_var.set(data.get("contract", False))
        self.thirdparty_var.set(data.get("thirdparty", False))
        self.internship_var.set(data.get("internship", False))
        self.directhire_var.set(data.get("directhire", False))
        self.recruiter_var.set(data.get("recruiter", False))
        self.other_var.set(data.get("other", False))
        self.sponsor_var.set(data.get("willing_to_sponsor", False))

    def save_profile(self):
        name = self.profile_name_var.get().strip()
        if not name:
            messagebox.showerror("Error", "Please enter a profile name before saving.")
            return
        safe_name = "".join(c for c in name if c.isalnum() or c in (' ', '_', '-')).strip()
        if not safe_name:
            messagebox.showerror("Error", "Profile name contains invalid characters.")
            return
        filepath = os.path.join(PROFILES_DIR, f"{safe_name}.json")
        if os.path.exists(filepath):
            if not messagebox.askyesno("Overwrite?", f"Profile '{safe_name}' already exists.\nOverwrite it?"):
                return
        with open(filepath, "w", encoding="utf-8") as f:
            json.dump(self._collect_inputs(), f, indent=2)
        self.update_status(f"Profile saved: profiles/{safe_name}.json")
        messagebox.showinfo("Saved", f"Profile saved to:\n{filepath}")

    def load_profile(self):
        filepath = filedialog.askopenfilename(
            title="Load Profile",
            initialdir=PROFILES_DIR,
            filetypes=[("Profile files", "*.json"), ("All files", "*.*")]
        )
        if not filepath:
            return
        try:
            with open(filepath, "r", encoding="utf-8") as f:
                data = json.load(f)
            self._apply_inputs(data)
            loaded_name = os.path.splitext(os.path.basename(filepath))[0]
            self.profile_name_var.set(loaded_name)
            self.update_status(f"Profile loaded: {os.path.basename(filepath)}")
            messagebox.showinfo("Loaded", f"Profile loaded:\n{filepath}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load profile:\n{e}")

    # =========================================================================
    # HELPERS
    # =========================================================================
    def browse_output(self):
        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=self.output_var.get()
        )
        if filename:
            self.output_var.set(filename)

    def validate_inputs(self):
        if not self.email_var.get().strip():
            messagebox.showerror("Error", "Please enter your Dice email address.")
            return False
        if not self.password_var.get():
            messagebox.showerror("Error", "Please enter your Dice password.")
            return False
        for field, name in [(self.keyword_var, "job keyword"),
                            (self.location_var, "location"),
                            (self.output_var,   "output file")]:
            if not field.get():
                messagebox.showerror("Error", f"Please enter a {name}")
                return False
        return True

    def get_filters(self):
        f = {
            'easy_apply':         self.easy_apply_var.get(),
            'posted_date':        self.posted_date_var.get(),
            'workplace_types':    [],
            'employment_types':   [],
            'employer_types':     [],
            'willing_to_sponsor': self.sponsor_var.get()
        }
        if self.remote_var.get():     f['workplace_types'].append('Remote')
        if self.hybrid_var.get():     f['workplace_types'].append('Hybrid')
        if self.onsite_var.get():     f['workplace_types'].append('On-Site')
        if self.fulltime_var.get():   f['employment_types'].append('FULLTIME')
        if self.parttime_var.get():   f['employment_types'].append('PARTTIME')
        if self.contract_var.get():   f['employment_types'].append('CONTRACTS')
        if self.thirdparty_var.get(): f['employment_types'].append('THIRD_PARTY')
        if self.internship_var.get(): f['employment_types'].append('INTERNSHIP')
        if self.directhire_var.get(): f['employer_types'].append('Direct Hire')
        if self.recruiter_var.get():  f['employer_types'].append('Recruiter')
        if self.other_var.get():      f['employer_types'].append('Other')
        return f

    def _show_confirm_popup(self, filters) -> bool:
        result_holder = [False]

        def open_popup():
            popup = FilterConfirmPopup(
                self.root,
                keyword=self.keyword_var.get(),
                location=self.location_var.get(),
                max_pages=self.max_pages_var.get() or "All",
                output=self.output_var.get(),
                filters=filters
            )
            result_holder[0] = popup.result

        self.root.after(0, open_popup)
        import time as _time
        _time.sleep(0.2)
        while self.root.winfo_exists():
            try:
                toplevels = [w for w in self.root.winfo_children()
                             if isinstance(w, tk.Toplevel) and w.winfo_exists()]
                if not toplevels:
                    break
            except Exception:
                break
            _time.sleep(0.1)
        return result_holder[0]

    def _show_manual_apply_popup(self, job_title, job_url) -> str:
        result_holder = ["skip"]

        def open_popup():
            win = tk.Toplevel(self.root)
            win.title("Manual Apply Required")
            win.geometry("480x220")
            win.resizable(False, False)
            win.grab_set()
            win.focus_force()

            ttk.Label(win, text="External Apply Detected",
                      font=('Arial', 12, 'bold')).pack(pady=(16, 4))
            ttk.Label(win, text=f"Job: {job_title[:60]}",
                      font=('Arial', 9)).pack(pady=(0, 2))
            ttk.Label(win, text="Please apply manually in the browser, then choose below.",
                      font=('Arial', 9), foreground='gray').pack(pady=(0, 12))
            ttk.Separator(win, orient='horizontal').pack(fill=tk.X, padx=20, pady=4)

            bf = ttk.Frame(win)
            bf.pack(pady=10)

            def on(val):
                result_holder[0] = val
                win.destroy()

            tk.Button(bf, text="✅ I Applied — Next Job",
                      bg='#1a7f37', fg='white', font=('Arial', 9, 'bold'),
                      width=18, relief=tk.FLAT, cursor='hand2',
                      command=lambda: on("done")).grid(row=0, column=0, padx=6)
            tk.Button(bf, text="⏭ Skip This Job",
                      bg='#b08000', fg='white', font=('Arial', 9, 'bold'),
                      width=15, relief=tk.FLAT, cursor='hand2',
                      command=lambda: on("skip")).grid(row=0, column=1, padx=6)
            tk.Button(bf, text="⛔ Stop All",
                      bg='#cc2200', fg='white', font=('Arial', 9, 'bold'),
                      width=10, relief=tk.FLAT, cursor='hand2',
                      command=lambda: on("stop")).grid(row=0, column=2, padx=6)

            self.root.wait_window(win)

        self.root.after(0, open_popup)
        import time as _t
        _t.sleep(0.2)
        while self.root.winfo_exists():
            try:
                tops = [w for w in self.root.winfo_children()
                        if isinstance(w, tk.Toplevel) and w.winfo_exists()]
                if not tops:
                    break
            except Exception:
                break
            _t.sleep(0.1)
        return result_holder[0]

    def _start_browser_watcher(self):
        def watch():
            import time as _t
            _t.sleep(3)
            while self.scraper and not self.stop_flag:
                _t.sleep(1)
                if self.scraper and self.scraper.driver:
                    if not self.scraper.is_browser_alive():
                        self.stop_flag = True
                        self.root.after(0, self._on_browser_closed)
                        break

        threading.Thread(target=watch, daemon=True).start()

    def _on_browser_closed(self):
        self.progress.stop()
        self.start_btn.config(state=tk.NORMAL)
        self.stop_btn.config(state=tk.DISABLED)
        self.update_status("⚠️ Browser was closed manually.")

        win = tk.Toplevel(self.root)
        win.title("Browser Closed")
        win.geometry("360x160")
        win.resizable(False, False)
        win.grab_set()
        win.focus_force()

        ttk.Label(win, text="⚠️  Browser Closed",
                  font=('Arial', 13, 'bold'), foreground='#cc2200').pack(pady=(20, 6))
        ttk.Label(win, text="You closed the browser manually.\nAll progress up to this point has been saved.",
                  font=('Arial', 9), justify='center').pack(pady=(0, 16))
        ttk.Button(win, text="OK", command=win.destroy, width=12).pack()

        try:
            if self.scraper and self.scraper.jobs_data:
                self.scraper.save_to_excel(self.output_var.get())
                self.update_status(f"Auto-saved {len(self.scraper.jobs_data)} jobs after browser close.")
        except Exception as e:
            self.update_status(f"Auto-save failed: {e}")

    def update_status(self, message):
        self.status_var.set(message)
        self.root.update()

    def start_scraping(self):
        if not self.validate_inputs():
            return
        try:
            s = self.max_pages_var.get().strip()
            max_pages = None if not s or s == "0" else int(s)
        except ValueError:
            messagebox.showerror("Error", "Max pages must be a number")
            return
        self.start_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        self.progress.start()
        self.stop_flag = False
        self.scraping_thread = threading.Thread(
            target=self.run_scraper, args=(max_pages, self.get_filters()), daemon=True
        )
        self.scraping_thread.start()

    def run_scraper(self, max_pages, filters):
        try:
            self.scraper = DiceJobScraper(
                self.email_var.get().strip(), self.password_var.get(),
                self.headless_var.get(),
                self.update_status,
                lambda: self.stop_flag
            )
            self.update_status("Setting up browser...")
            self.scraper.setup_driver()
            self._start_browser_watcher()
            self.update_status("Logging in...")
            self.scraper.login()
            self.root.after(0, lambda: self.logged_in_label_var.set(
                f"\u2714 Logged in as: {self.email_var.get().strip()}"))
            self.update_status("Searching for jobs...")
            self.scraper.search_jobs(self.keyword_var.get(), self.location_var.get(), filters)

            self.update_status("Waiting for your confirmation...")
            confirmed = self._show_confirm_popup(filters)
            if not confirmed:
                self.update_status("Cancelled by user after filter review.")
                messagebox.showinfo("Cancelled", "Scraping cancelled. No data was collected.")
                return

            self.update_status("Collecting job links...")
            job_links = self.scraper.collect_all_job_links(max_pages=max_pages)
            self.update_status(f"Found {len(job_links)} job links. Starting applications...")

            self.scraper.apply_to_all_jobs(
                job_links,
                manual_continue_callback=self._show_manual_apply_popup
            )

            self.update_status("Saving to Excel...")
            self.scraper.save_to_excel(self.output_var.get())
            if not self.stop_flag:
                applied = len([j for j in self.scraper.jobs_data if j.get("Apply Status") == "Applied"])
                manual  = len([j for j in self.scraper.jobs_data if j.get("Apply Status") == "Manual"])
                skipped = len([j for j in self.scraper.jobs_data if j.get("Apply Status") == "Skipped"])
                self.update_status(f"Done! Applied: {applied} | Manual: {manual} | Skipped: {skipped}")
                messagebox.showinfo("Done",
                    f"Applied: {applied}\nManual apply: {manual}\nSkipped: {skipped}\n\n"
                    f"Saved to: {self.output_var.get()}")
            else:
                self.update_status("Stopped by user")
                messagebox.showinfo("Stopped", "Scraping stopped by user")
        except Exception as e:
            self.update_status(f"Error: {str(e)}")
            messagebox.showerror("Error", f"An error occurred:\n\n{str(e)}")
        finally:
            if self.scraper:
                self.scraper.close()
            self.progress.stop()
            self.start_btn.config(state=tk.NORMAL)
            self.stop_btn.config(state=tk.DISABLED)

    def stop_scraping(self):
        if messagebox.askyesno("Confirm", "Stop scraping?"):
            self.stop_flag = True
            self.update_status("Stopping...")


# ===========================
# SCRAPER CLASS
# ===========================
class DiceJobScraper:
    def __init__(self, email, password, headless=False, status_callback=None, stop_check=None):
        self.email = email
        self.password = password
        self.headless = headless
        self.status_callback = status_callback
        self.stop_check = stop_check
        self.driver = None
        self.wait = None
        self.jobs_data = []

    def setup_driver(self):
        self.driver, self.wait = create_driver(headless=self.headless, log_func=self.status_callback)

    def log(self, msg):
        print(msg)
        if self.status_callback:
            self.status_callback(msg)

    def should_stop(self):
        return self.stop_check and self.stop_check()

    def is_browser_alive(self) -> bool:
        try:
            _ = self.driver.window_handles
            return True
        except:
            return False

    def _is_tab_alive(self, tab_handle: str) -> bool:
        """Returns True if the given tab handle still exists in the browser."""
        try:
            return tab_handle in self.driver.window_handles
        except:
            return False

    def _skip_record(self, job: dict, status: str) -> dict:
        """Build a minimal skipped-job record without needing the page open."""
        return {
            'Job Title':       job['title'],
            'Company':         job['company'],
            'Company Link':    job['company_link'],
            'Apply Status':    status,
            'Apply Type':      'N/A',
            'Job Link':        job['link'],
            'Applied Date':    datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'Location':        'N/A',
            'Salary':          'N/A',
            'Employment Type': 'N/A',
            'Work Setting':    'N/A',
            'Skills':          'N/A',
            'Description':     'N/A',
        }

    def login(self):
        self.log("Checking login status...")
        self.driver.get("https://www.dice.com/dashboard")
        time.sleep(4)

        if "/login" not in self.driver.current_url and "/sign-in" not in self.driver.current_url:
            self.log("Already logged in — skipping login step!")
            return

        self.log("Not logged in, proceeding with login...")
        self.driver.get("https://www.dice.com/dashboard/login")
        time.sleep(3)

        f = self.wait.until(EC.presence_of_element_located((By.NAME, "email")))
        try:
            f.clear(); self._human_type(f, self.email)
        except Exception:
            self.log("  Email field: using pyautogui fallback...")
            self._pyautogui_type(f, self.email)

        btn = self.wait.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, "button[data-testid='sign-in-button']")))
        try:
            self.driver.execute_script("arguments[0].click();", btn)
        except Exception:
            self._pyautogui_click_element(btn)
        time.sleep(2)

        p = self.wait.until(EC.presence_of_element_located((By.NAME, "password")))
        try:
            p.clear(); self._human_type(p, self.password)
        except Exception:
            self.log("  Password field: using pyautogui fallback...")
            self._pyautogui_type(p, self.password)

        s = self.wait.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, "button[data-testid='submit-password']")))
        try:
            self.driver.execute_script("arguments[0].click();", s)
        except Exception:
            self._pyautogui_click_element(s)
        time.sleep(5)
        self.log("Login successful!")

    def search_jobs(self, keyword, location, filters):
        self.log(f"Searching '{keyword}' in '{location}'...")
        self.driver.get("https://www.dice.com/jobs")
        time.sleep(3)

        kf = self.wait.until(EC.presence_of_element_located((By.NAME, "q")))
        kf.clear(); self._human_type(kf, keyword)
        time.sleep(random.uniform(0.5, 1.2))
        lf = self.wait.until(EC.presence_of_element_located((By.NAME, "location")))
        lf.clear(); self._human_type(lf, location)
        time.sleep(random.uniform(0.5, 1.2))
        self.wait.until(EC.element_to_be_clickable(
            (By.CSS_SELECTOR, "button[aria-label='Search']"))).click()
        time.sleep(5)
        self.apply_filters(filters)

    def _pyautogui_click_element(self, element):
        try:
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
            time.sleep(0.3)
            rect = self.driver.execute_script(
                "const r = arguments[0].getBoundingClientRect();"
                "return {x: r.left, y: r.top, w: r.width, h: r.height};", element)
            win_x = self.driver.execute_script("return window.screenX || window.screenLeft;")
            win_y = self.driver.execute_script("return window.screenY || window.screenTop;")
            screen_x = win_x + rect['x'] + rect['w'] / 2
            screen_y = win_y + rect['y'] + rect['h'] / 2 + 90
            pyautogui.click(screen_x, screen_y)
            time.sleep(0.4)
            self.log(f"  pyautogui fallback click at ({int(screen_x)}, {int(screen_y)})")
            return True
        except Exception as e:
            self.log(f"  pyautogui click failed: {e}")
            return False

    def _pyautogui_type(self, element, text):
        try:
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
            time.sleep(0.3)
            rect = self.driver.execute_script(
                "const r = arguments[0].getBoundingClientRect();"
                "return {x: r.left, y: r.top, w: r.width, h: r.height};", element)
            win_x  = self.driver.execute_script("return window.screenX || window.screenLeft;")
            win_y  = self.driver.execute_script("return window.screenY || window.screenTop;")
            screen_x = win_x + rect['x'] + rect['w'] / 2
            screen_y = win_y + rect['y'] + rect['h'] / 2 + 90
            pyautogui.click(screen_x, screen_y)
            time.sleep(0.2)
            pyautogui.hotkey('ctrl', 'a')
            pyautogui.typewrite(text, interval=0.05)
            self.log(f"  pyautogui fallback type: '{text}'")
            return True
        except Exception as e:
            self.log(f"  pyautogui type failed: {e}")
            return False

    def _dismiss_any_overlay(self):
        try:
            pyautogui.press('escape')
            time.sleep(0.5)
        except Exception as e:
            self.log(f"  pyautogui escape failed: {e}")

    def _human_type(self, element, text: str):
        def type_char(ch):
            time.sleep(random.uniform(0.05, 0.22))
            element.send_keys(ch)

        try:
            element.click()
            time.sleep(random.uniform(0.2, 0.5))
            element.clear()
            time.sleep(random.uniform(0.1, 0.3))

            for ch in text:
                if random.random() < 0.08 and ch.isalpha():
                    wrong = random.choice('qwertyuiopasdfghjklzxcvbnm')
                    type_char(wrong)
                    time.sleep(random.uniform(0.1, 0.3))
                    element.send_keys('\ue003')
                    time.sleep(random.uniform(0.05, 0.15))
                type_char(ch)
                if random.random() < 0.05:
                    time.sleep(random.uniform(0.3, 0.8))

            self.log(f"  Human typed: '{text}'")

        except Exception:
            self.log("  Selenium typing failed, using pyautogui human type...")
            try:
                self._pyautogui_click_element(element)
                time.sleep(random.uniform(0.2, 0.5))
                pyautogui.hotkey('ctrl', 'a')
                time.sleep(0.1)
                for ch in text:
                    pyautogui.typewrite(ch, interval=random.uniform(0.05, 0.22))
                    if random.random() < 0.05:
                        time.sleep(random.uniform(0.3, 0.7))
            except Exception as e:
                self.log(f"  Human type fallback failed: {e}")

    # =========================================================================
    # APPLY FILTERS
    # =========================================================================
    def apply_filters(self, filters):
        self.log("Opening filter panel...")
        time.sleep(2)

        try:
            all_filters_btn = self.wait.until(EC.element_to_be_clickable((
                By.XPATH, "//button[.//span[contains(text(),'All filters')]]"
            )))
            try:
                all_filters_btn.click()
            except Exception:
                self.driver.execute_script("arguments[0].click();", all_filters_btn)
            time.sleep(2)
            self.log("  ✔ Filter panel opened.")
        except Exception as e:
            self.log(f"  Could not open filter panel: {e}")
            return

        def try_checkbox(name):
            try:
                cb = self.wait.until(EC.presence_of_element_located((
                    By.CSS_SELECTOR, f"input[type='checkbox'][name='{name}']"
                )))
                if not cb.is_selected():
                    try:
                        self.driver.execute_script("arguments[0].click();", cb)
                    except Exception:
                        self._dismiss_any_overlay()
                        self._pyautogui_click_element(cb)
                time.sleep(0.5)
                self.log(f"  ✔ Checked: {name}")
            except Exception as e:
                self.log(f"  Checkbox not found: {name} — {e}")

        def try_radio(name, value):
            try:
                rb = self.wait.until(EC.presence_of_element_located((
                    By.CSS_SELECTOR,
                    f"input[type='radio'][name='{name}'][value='{value}']"
                )))
                try:
                    self.driver.execute_script("arguments[0].click();", rb)
                except Exception:
                    self._dismiss_any_overlay()
                    self._pyautogui_click_element(rb)
                time.sleep(0.5)
                self.log(f"  ✔ Radio: {name} = {value}")
            except Exception as e:
                self.log(f"  Radio not found: {name}={value} — {e}")

        if filters.get('easy_apply'):
            try_checkbox("easyApply")

        posted = filters.get('posted_date', '')
        if posted and posted not in ('', 'NO_PREFERENCE'):
            try_radio("postedDateOption", posted)

        for label, name in [('Remote',  'workPlaceTypeOptions.remote'),
                             ('Hybrid',  'workPlaceTypeOptions.hybrid'),
                             ('On-Site', 'workPlaceTypeOptions.onsite')]:
            if label in filters.get('workplace_types', []):
                try_checkbox(name)

        for key, name in [('FULLTIME',    'employmentTypeOptions.fullTime'),
                          ('PARTTIME',    'employmentTypeOptions.partTime'),
                          ('CONTRACTS',   'employmentTypeOptions.contract'),
                          ('THIRD_PARTY', 'employmentTypeOptions.thirdParty'),
                          ('INTERNSHIP',  'employmentTypeOptions.internship')]:
            if key in filters.get('employment_types', []):
                try_checkbox(name)

        for label, name in [('Direct Hire', 'employerTypeOptions.directHire'),
                             ('Recruiter',   'employerTypeOptions.recruiter'),
                             ('Other',       'employerTypeOptions.other')]:
            if label in filters.get('employer_types', []):
                try_checkbox(name)

        if filters.get('willing_to_sponsor'):
            try_checkbox("willingToSponsor")

        time.sleep(1)
        try:
            apply_btn = self.wait.until(EC.element_to_be_clickable((
                By.XPATH, "//button[.//span[contains(text(),'Apply filters')]]"
            )))
            try:
                apply_btn.click()
            except Exception:
                self.driver.execute_script("arguments[0].click();", apply_btn)
            self.log("  ✔ 'Apply filters' clicked — waiting for results to load...")
            time.sleep(4)
        except Exception as e:
            self.log(f"  Could not click 'Apply filters': {e}")

    # =========================================================================
    # PHASE 1 — Collect all job links
    # =========================================================================
    def _collect_links_from_page(self) -> list:
        links = []
        try:
            cards = self.wait.until(EC.presence_of_all_elements_located(
                (By.CSS_SELECTOR, "div[data-testid='job-card']")))
            for card in cards:
                try:
                    el    = card.find_element(By.CSS_SELECTOR,
                                "a[data-testid='job-search-job-detail-link']")
                    title = el.text.strip()
                    link  = el.get_attribute('href')
                    try:
                        cel   = card.find_element(By.CSS_SELECTOR, "a[href*='/company-profile/']")
                        clink = cel.get_attribute('href')
                        if not clink.startswith('http'):
                            clink = "https://www.dice.com" + clink
                        params  = parse_qs(urlparse(clink).query)
                        company = unquote(params['companyname'][0]) \
                                  if 'companyname' in params else cel.text.strip()
                    except:
                        company, clink = "N/A", "N/A"
                    links.append({'title': title, 'link': link,
                                  'company': company, 'company_link': clink})
                except:
                    pass
        except Exception as e:
            self.log(f"Error collecting links: {e}")
        return links

    def _has_next_page(self) -> bool:
        try:
            btn = self.driver.find_element(By.CSS_SELECTOR, "span[aria-label='Next']")
            return btn.get_attribute('aria-disabled') != 'true'
        except:
            return False

    def _go_to_next_page(self) -> bool:
        try:
            btn = self.driver.find_element(By.CSS_SELECTOR, "span[aria-label='Next']")
            try:
                btn.click()
            except Exception:
                self._dismiss_any_overlay()
                self._pyautogui_click_element(btn)
            time.sleep(4)
            return True
        except:
            return False

    def _get_page_info(self):
        try:
            parts = self.driver.find_element(
                By.CSS_SELECTOR, "section[aria-label*='Page']"
            ).get_attribute('aria-label').split()
            if len(parts) >= 4:
                return int(parts[1]), int(parts[3])
        except:
            pass
        return None, None

    def collect_all_job_links(self, max_pages=None) -> list:
        all_links = []
        page_num  = 1

        while True:
            if self.should_stop():
                self.log("Stopped by user")
                break
            cur, total = self._get_page_info()
            self.log(f"Collecting links — Page {cur or page_num}"
                     f"{f' of {total}' if total else ''}...")
            page_links = self._collect_links_from_page()
            all_links.extend(page_links)
            self.log(f"  {len(page_links)} links found | Total so far: {len(all_links)}")

            if max_pages and page_num >= max_pages:
                self.log(f"Reached max pages ({max_pages})")
                break
            if not self._has_next_page():
                self.log("No more listing pages")
                break
            if not self._go_to_next_page():
                self.log("Could not navigate to next listing page")
                break
            page_num += 1

        self.log(f"Link collection complete. Total: {len(all_links)} jobs")
        return all_links

    # =========================================================================
    # PHASE 2 — Visit each job and apply
    # =========================================================================
    def _extract_job_details(self) -> dict:
        details = {}
        try:
            for sel in ["h1[data-testid='jobTitle']", "h1.jobTitle", "h1"]:
                try:
                    details['Job Title'] = self.driver.find_element(
                        By.CSS_SELECTOR, sel).text.strip()
                    break
                except: pass

            for sel in ["a[data-testid='companyNameLink']", "[data-testid='companyName']",
                        ".company-header-name"]:
                try:
                    details['Company'] = self.driver.find_element(
                        By.CSS_SELECTOR, sel).text.strip()
                    break
                except: pass

            for sel in ["li[data-testid='location']", "[data-testid='location']",
                        ".location", "span.location"]:
                try:
                    details['Location'] = self.driver.find_element(
                        By.CSS_SELECTOR, sel).text.strip()
                    break
                except: pass

            for sel in ["li[data-testid='pay-range']", "[data-testid='pay-range']",
                        ".salary", "[data-cy='compensation']"]:
                try:
                    details['Salary'] = self.driver.find_element(
                        By.CSS_SELECTOR, sel).text.strip()
                    break
                except: pass
            if 'Salary' not in details: details['Salary'] = "N/A"

            for sel in ["li[data-testid='employment-type']", "[data-testid='employment-type']"]:
                try:
                    details['Employment Type'] = self.driver.find_element(
                        By.CSS_SELECTOR, sel).text.strip()
                    break
                except: pass
            if 'Employment Type' not in details: details['Employment Type'] = "N/A"

            for sel in ["li[data-testid='work-setting']", "[data-testid='work-setting']"]:
                try:
                    details['Work Setting'] = self.driver.find_element(
                        By.CSS_SELECTOR, sel).text.strip()
                    break
                except: pass
            if 'Work Setting' not in details: details['Work Setting'] = "N/A"

            try:
                skill_els = self.driver.find_elements(By.CSS_SELECTOR,
                    "[data-testid='skillsList'] li, .skills-section li, [data-cy='skills'] li")
                details['Skills'] = ", ".join(
                    [s.text.strip() for s in skill_els if s.text.strip()])
            except:
                details['Skills'] = "N/A"

            for sel in ["div[data-testid='jobDescription']", ".job-description", "#jobDescription"]:
                try:
                    desc = self.driver.find_element(By.CSS_SELECTOR, sel).text.strip()
                    details['Description'] = desc[:500] + ("..." if len(desc) > 500 else "")
                    break
                except: pass
            if 'Description' not in details: details['Description'] = "N/A"

        except Exception as e:
            self.log(f"  Error extracting details: {e}")

        details['Job Link']     = self.driver.current_url
        details['Applied Date'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        return details

    def _wait_for_apply_button_or_tab_closed(self, job_tab: str, timeout: int = 60) -> str:
        """
        Poll every 2 seconds for:
          'tab_closed'      — user manually closed the tab
          'already_applied' — disabled Applied button detected → close tab immediately
          'easy_apply'      — Dice native Apply button found
          'external'        — external apply link found
          'unknown'         — nothing found within timeout
        """
        self.log(f"  Waiting up to {timeout}s for apply button (or tab close)...")
        deadline      = time.time() + timeout
        poll_interval = 2

        while time.time() < deadline:

            # ── 1. Tab closed manually ────────────────────────────────────
            if not self._is_tab_alive(job_tab):
                self.log("  Tab was closed manually by user.")
                return 'tab_closed'

            # ── 2. Already applied — disabled button ──────────────────────
            # Matches: <button data-testid="apply-button" disabled>Applied</button>
            try:
                btn = self.driver.find_element(
                    By.CSS_SELECTOR,
                    "button[data-testid='apply-button'][disabled], "
                    "button[data-testid='apply-button'][data-disabled='true']"
                )
                if "applied" in btn.text.strip().lower():
                    self.log("  ✔ Already applied — closing tab immediately.")
                    return 'already_applied'
            except: pass

            # ── 3. Dice native Apply button (wizard flow) ─────────────────
            try:
                self.driver.find_element(
                    By.CSS_SELECTOR,
                    "a[data-testid='apply-button'][href*='/job-applications/']"
                )
                self.log("  ✔ Dice Apply button detected.")
                return 'easy_apply'
            except: pass

            # ── 4. Fallback: legacy apply web component ───────────────────
            try:
                self.driver.find_element(By.CSS_SELECTOR, "apply-button-wc, apply-button")
                self.log("  ✔ Apply web-component detected.")
                return 'easy_apply'
            except: pass

            # ── 5. External apply ─────────────────────────────────────────
            try:
                el   = self.driver.find_element(
                    By.CSS_SELECTOR, "a[data-testid='apply-button']")
                href = el.get_attribute('href') or ''
                if '/job-applications/' not in href:
                    self.log("  ✔ External apply button detected.")
                    return 'external'
            except: pass

            remaining = max(0, int(deadline - time.time()))
            self.log(f"  No apply button yet — {remaining}s remaining...")
            time.sleep(poll_interval)

        self.log("  ⚠ Apply button not found within timeout.")
        return 'unknown'

    def _click_with_fallback(self, element, label: str = "button"):
        try:
            self.driver.execute_script(
                "arguments[0].scrollIntoView({block:'center'});", element)
            time.sleep(0.3)
            self.driver.execute_script("arguments[0].click();", element)
            self.log(f"  ✔ JS click: {label}")
        except Exception:
            self.log(f"  JS click failed on {label}, trying pyautogui...")
            self._pyautogui_click_element(element)

    def _do_easy_apply(self) -> bool:
        """Step 1: Apply link → Step 2: Next → Step 3: Submit"""
        try:
            self.log("  Clicking Apply button...")
            apply_link = self.wait.until(EC.presence_of_element_located((
                By.CSS_SELECTOR,
                "a[data-testid='apply-button'][href*='/job-applications/'], "
                "apply-button-wc button, apply-button button"
            )))
            self._click_with_fallback(apply_link, "Apply link")
            time.sleep(3)

            self.log("  Clicking Next button...")
            next_btn = None
            for _ in range(10):
                try:
                    for c in self.driver.find_elements(By.CSS_SELECTOR, "button[type='submit']"):
                        if c.text.strip().lower() == "next":
                            next_btn = c
                            break
                    if next_btn:
                        break
                except: pass
                time.sleep(1)

            if not next_btn:
                try:
                    next_btn = self.driver.find_element(
                        By.XPATH, "//button[normalize-space(text())='Next']")
                except: pass

            if next_btn:
                self._click_with_fallback(next_btn, "Next button")
                time.sleep(3)
            else:
                self.log("  ⚠ Next button not found — attempting Submit anyway...")

            self.log("  Clicking Submit button...")
            submit_btn = None
            for _ in range(10):
                try:
                    for c in self.driver.find_elements(By.CSS_SELECTOR, "button[type='button']"):
                        if c.text.strip().lower() == "submit":
                            submit_btn = c
                            break
                    if submit_btn:
                        break
                except: pass
                time.sleep(1)

            if not submit_btn:
                try:
                    submit_btn = self.driver.find_element(
                        By.XPATH, "//button[normalize-space(text())='Submit']")
                except: pass

            if submit_btn:
                self._click_with_fallback(submit_btn, "Submit button")
                time.sleep(2)
                self.log("  ✔ Application submitted!")
                return True
            else:
                self.log("  ⚠ Submit button not found.")
                return False

        except Exception as e:
            self.log(f"  Easy Apply error: {e}")
            return False

    def _close_job_tab_and_return(self, job_tab: str, listing_tab: str):
        """Safely close the job tab (if still open) and switch back to listing tab."""
        try:
            if self._is_tab_alive(job_tab):
                self.driver.close()
        except Exception as e:
            self.log(f"  Warning: could not close job tab — {e}")
        if self._is_tab_alive(listing_tab):
            self.driver.switch_to.window(listing_tab)
        time.sleep(1)

    def apply_to_all_jobs(self, job_links: list, manual_continue_callback=None):
        """
        Phase 2 — For every collected job link:
          1. Open job in a new tab
          2. Switch to it (with crash guard if tab already gone)
          3. Poll for: tab_closed / already_applied / easy_apply / external / unknown
          4. Act accordingly — tab_closed and already_applied skip immediately
          5. Wrap all page interactions in try/except for mid-process tab loss
          6. Close job tab and return to listing tab
        """
        listing_tab = self.driver.current_window_handle
        total       = len(job_links)

        for idx, job in enumerate(job_links, 1):
            if self.should_stop():
                self.log("Stopped by user")
                break

            self.log(f"── Job {idx}/{total}: {job['title'][:60]} ──")
            self.log(f"  Opening in new tab: {job['link']}")

            # ── 1. Open job in a new tab ──────────────────────────────────
            self.driver.execute_script("window.open(arguments[0], '_blank');", job['link'])
            time.sleep(1)

            # ── 2. Switch to the new tab (crash guard) ────────────────────
            all_tabs = self.driver.window_handles
            job_tab  = [t for t in all_tabs if t != listing_tab][-1]

            try:
                self.driver.switch_to.window(job_tab)
            except Exception as e:
                self.log(f"  Could not switch to job tab (already closed?): {e}")
                self.jobs_data.append(self._skip_record(job, 'Skipped — Tab Closed'))
                if self._is_tab_alive(listing_tab):
                    self.driver.switch_to.window(listing_tab)
                continue

            self.log("  Switched to job tab.")
            time.sleep(2)

            # ── 3. Poll for apply button / special states ─────────────────
            apply_type = self._wait_for_apply_button_or_tab_closed(job_tab, timeout=10)
            self.log(f"  Apply type resolved: {apply_type}")

            # ── 4a. Tab closed manually — skip immediately ────────────────
            if apply_type == 'tab_closed':
                self.log("  User closed the tab — skipping to next job.")
                self.jobs_data.append(self._skip_record(job, 'Skipped — Tab Closed'))
                if self._is_tab_alive(listing_tab):
                    self.driver.switch_to.window(listing_tab)
                time.sleep(1)
                continue

            # ── 4b. Already applied — close tab immediately ───────────────
            if apply_type == 'already_applied':
                self.log("  Already applied — closing tab and moving on.")
                self.jobs_data.append(self._skip_record(job, 'Skipped — Already Applied'))
                self._close_job_tab_and_return(job_tab, listing_tab)
                continue

            # ── 4c–e. All remaining apply types (page must stay open) ─────
            # Wrap in try/except to handle tab being closed mid-process
            try:
                if not self._is_tab_alive(job_tab):
                    raise Exception("Job tab closed unexpectedly before extraction")

                details = self._extract_job_details()
                details.setdefault('Job Title',    job['title'])
                details.setdefault('Company',      job['company'])
                details.setdefault('Company Link', job['company_link'])

                stop_all = False

                if apply_type == 'easy_apply':
                    success = self._do_easy_apply()
                    details['Apply Status'] = "Applied" if success else "Easy Apply Failed"
                    details['Apply Type']   = "Easy Apply"

                elif apply_type == 'external':
                    details['Apply Type'] = "External"
                    if manual_continue_callback:
                        self.log("  External apply — waiting for manual action...")
                        action = manual_continue_callback(job['title'], job['link'])
                        if action == "done":
                            details['Apply Status'] = "Manual"
                        elif action == "skip":
                            details['Apply Status'] = "Skipped"
                            self.log("  Skipped by user.")
                        elif action == "stop":
                            details['Apply Status'] = "Skipped"
                            self.log("  Stop requested by user.")
                            stop_all = True
                    else:
                        details['Apply Status'] = "External — No Handler"

                else:  # 'unknown'
                    details['Apply Status'] = "Skipped — No Apply Button Found"
                    details['Apply Type']   = "Unknown"
                    self.log("  No apply button detected, skipping.")

                self.jobs_data.append(details)
                self.log(f"  Status: {details['Apply Status']}")

            except Exception as e:
                self.log(f"  Job tab lost mid-process: {e}")
                self.jobs_data.append(self._skip_record(job, 'Skipped — Tab Closed'))
                if self._is_tab_alive(listing_tab):
                    self.driver.switch_to.window(listing_tab)
                time.sleep(1)
                continue

            # ── 5. Close job tab and return to listing ────────────────────
            self._close_job_tab_and_return(job_tab, listing_tab)

            if stop_all:
                break

        self.log(f"All jobs processed. Total recorded: {len(self.jobs_data)}")

    # =========================================================================
    # SAVE & CLOSE
    # =========================================================================
    def save_to_excel(self, filename):
        if not self.jobs_data:
            self.log("No jobs to save!")
            return
        cols = ['Job Title', 'Company', 'Company Link', 'Location', 'Salary',
                'Employment Type', 'Work Setting', 'Skills', 'Description',
                'Apply Status', 'Apply Type', 'Job Link', 'Applied Date']
        df = pd.DataFrame(self.jobs_data)
        for col in cols:
            if col not in df.columns:
                df[col] = "N/A"
        df = df[cols]
        df.to_excel(filename, index=False, sheet_name='Applied Jobs')
        self.log(f"Saved {len(self.jobs_data)} jobs to {filename}")

    def close(self):
        if self.driver:
            self.driver.quit()
            self.log("Browser closed")


def main():
    root = tk.Tk()
    DiceScraperGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()