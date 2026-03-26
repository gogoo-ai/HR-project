#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Interna Kadrovska Evidencija
Sustav za upravljanje zaposlenicima s cybersecurity dizajnom
Verzija 2.1 – refaktorirana (popravljen bug s pack=False)
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import os
import shutil
from datetime import datetime, timedelta
import webbrowser
import subprocess
import sys
import time
import gc
import win32com.client as win32
import pythoncom

# ---------- Opcionalni importi ----------

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

try:
    from tkcalendar import DateEntry
    CALENDAR_AVAILABLE = True
except ImportError:
    CALENDAR_AVAILABLE = False

try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False

# ---------- Helper za parsiranje datuma iz Excela ----------
def parse_excel_date(value):
    """
    Pretvara Excel vrijednost (Timestamp, datetime, string) u date objekt.
    Vraća None ako ne može parsirati.
    """
    if pd.isna(value):
        return None
    if hasattr(value, 'to_pydatetime'):
        return value.to_pydatetime().date()
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, str):
        s = value.strip()
        for fmt in ['%d.%m.%Y', '%Y-%m-%d', '%d/%m/%Y', '%d.%m.%Y.']:
            try:
                return datetime.strptime(s, fmt).date()
            except:
                continue
    return None

# ============== KONFIGURACIJA ==============
COLORS = {
    'bg_dark': '#0a0e17',
    'bg_medium': '#131a29',
    'bg_light': '#1a2332',
    'bg_card': '#1e2a3a',
    'accent_cyan': '#00d4ff',
    'accent_green': '#00ff88',
    'accent_purple': '#8b5cf6',
    'accent_red': '#ff4757',
    'accent_orange': '#ff9f43',
    'accent_yellow': '#ffd700',
    'text_primary': '#ffffff',
    'text_secondary': '#a0aec0',
    'text_muted': '#4a5568',
    'border': '#2d3748',
    'success': '#48bb78',
    'warning': '#ecc94b',
    'error': '#fc8181',
}

OSTALO_FOLDER = "app_data"
if not os.path.exists(OSTALO_FOLDER):
    os.makedirs(OSTALO_FOLDER)

DATA_FILE = os.path.join(OSTALO_FOLDER, "zaposlenici.json")
DOCUMENTS_FOLDER = "dokumenti zaposlenika"
if not os.path.exists(DOCUMENTS_FOLDER):
    os.makedirs(DOCUMENTS_FOLDER)

# ============== POMOĆNE FUNKCIJE ZA DATUME I PRAZNIKE ==============
def calculate_easter(year):
    a = year % 19
    b = year // 100
    c = year % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    month = (h + l - 7 * m + 114) // 31
    day = ((h + l - 7 * m + 114) % 31) + 1
    return datetime(year, month, day).date()

def calculate_corpus_christi(year):
    return calculate_easter(year) + timedelta(days=60)

def get_croatian_holidays(year):
    filename = os.path.join(OSTALO_FOLDER, f"blagdani_{year}.json")
    if os.path.exists(filename):
        try:
            with open(filename, 'r', encoding='utf-8') as f:
                saved = json.load(f)
                return [datetime.strptime(d, '%d.%m.%Y').date() for d in saved.values()]
        except:
            pass

    fixed = [
        (1,1), (1,6), (5,1), (5,30), (6,22), (8,5), (8,15),
        (11,1), (11,18), (12,25), (12,26)
    ]
    holidays = [datetime(year, m, d).date() for m, d in fixed]
    easter = calculate_easter(year)
    holidays.extend([easter, easter + timedelta(days=1), calculate_corpus_christi(year)])
    return holidays

def calculate_working_days(start_date, end_date):
    start = parse_date(start_date)
    end = parse_date(end_date)
    if not start or not end:
        return 0
    holidays = set()
    for y in range(start.year, end.year + 1):
        holidays.update(get_croatian_holidays(y))
    days = 0
    cur = start
    while cur <= end:
        if cur.weekday() < 5 and cur.date() not in holidays:
            days += 1
        cur += timedelta(days=1)
    return days

def format_date(date_str):
    if not date_str:
        return ""
    for fmt in ['%Y-%m-%d', '%d.%m.%Y', '%d/%m/%Y']:
        try:
            return datetime.strptime(date_str, fmt).strftime('%d.%m.%Y')
        except:
            continue
    return date_str

def parse_date(date_str):
    if not date_str:
        return None
    for fmt in ['%d.%m.%Y', '%Y-%m-%d', '%d/%m/%Y']:
        try:
            return datetime.strptime(date_str, fmt)
        except:
            continue
    return None

def calculate_duration_months(start, end):
    s = parse_date(start)
    e = parse_date(end)
    if not s or not e:
        return 0
    months = (e.year - s.year) * 12 + (e.month - s.month)
    if e.day < s.day:
        months -= 1
    return max(0, months)

def calculate_work_experience(start_date):
    start = parse_date(start_date)
    if not start:
        return "N/A"
    today = datetime.now()
    years = today.year - start.year
    months = today.month - start.month
    days = today.day - start.day
    if days < 0:
        months -= 1
        prev_month = today.month - 1 or 12
        prev_year = today.year if today.month > 1 else today.year - 1
        days_in_prev = 29 if (prev_year % 4 == 0 and (prev_year % 100 != 0 or prev_year % 400 == 0)) else \
                       (31 if prev_month in (1,3,5,7,8,10,12) else 30 if prev_month in (4,6,9,11) else 28)
        days += days_in_prev
    if months < 0:
        years -= 1
        months += 12
    return f"{years} god. {months} mj. {days} d."

def remove_croatian_chars(text):
    repl = {'č':'c','ć':'c','ž':'z','š':'s','đ':'d','Č':'C','Ć':'C','Ž':'Z','Š':'S','Đ':'D'}
    for c, l in repl.items():
        text = text.replace(c, l)
    return text

def get_sheet_name_for_employee(employee_name):
    parts = employee_name.strip().split()
    if len(parts) < 2:
        return remove_croatian_chars(employee_name)
    first = parts[0][0].upper()
    surname = remove_croatian_chars(' '.join(parts[1:]))
    return f"{first}. {surname}"

# ============== UPDATE EXCELLA ==============

def get_base_path():
    # Determine if running as a script or Frozen EXE
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    else:
        return os.path.dirname(os.path.abspath(__file__))

def excell():
    target_folder = "certifikati"
    # We will look for these files in order. The first one found is used.
    possible_files = ["TablicaCertifikata.xlsx", "Copy of TablicaCertifikata.xlsx"]
    
    base_dir = get_base_path()
    
    # 1. Detect which file exists
    target_file_path = None
    target_filename = None

    for fname in possible_files:
        full_path = os.path.join(base_dir, target_folder, fname)
        if os.path.exists(full_path):
            target_file_path = full_path
            target_filename = fname
            break
    
    if not target_file_path:
        return

    names_to_close = [f.lower() for f in possible_files]
    
    excel = None
    wb = None
    opened_by_script = False

    try:
        try:
            excel = win32.GetActiveObject("Excel.Application")
        except Exception:
            excel = win32.Dispatch("Excel.Application")
            opened_by_script = True
        
        # Retry loop for initial interaction
        attempts = 0
        while attempts < 10:
            try:
                # Requested: Visible = False for background operation
                excel.Visible = False
                excel.DisplayAlerts = False
                break
            except Exception as e:
                attempts += 1
                time.sleep(1)
                if attempts == 10: raise e

        # Close ANY of the possible target files if they are currently open
        for i in range(excel.Workbooks.Count, 0, -1):
            try:
                curr_wb = excel.Workbooks(i)
                if curr_wb.Name.lower() in names_to_close:
                    curr_wb.Close(SaveChanges=False)
            except:
                pass

        wb = excel.Workbooks.Open(target_file_path, UpdateLinks=3)       
        time.sleep(0.5)    
        wb.Save()
        wb.Close()
        wb = None
        
    except Exception as e:
        print ("")
    finally:
        if excel:
            excel.DisplayAlerts = True
            try:
                if opened_by_script or excel.Workbooks.Count == 0:
                    excel.Quit()
            except:
                pass
            del excel
            gc.collect()



# ============== POMOĆNE UI METODE ==============
class ScrollableDialog:
    @staticmethod
    def create(parent, title, geometry, form_callback):
        dialog = tk.Toplevel(parent)
        dialog.title(title)
        dialog.geometry(geometry)
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(parent)
        dialog.grab_set()

        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])

        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0,0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        form_callback(scrollable, dialog)
        return dialog

# ============== GLAVNA APLIKACIJA ==============
class EmployeeManagementApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Interna Kadrovska Evidencija")
        self.root.geometry("1400x1000")
        self.root.configure(bg=COLORS['bg_dark'])

        self.data = load_data()
        self.setup_styles()
        self.show_main_page()

    # ---------- Stilovi ----------
    def setup_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("Treeview",
                       background=COLORS['bg_card'],
                       foreground=COLORS['text_primary'],
                       fieldbackground=COLORS['bg_card'],
                       borderwidth=0,
                       font=('Segoe UI', 10))
        style.configure("Treeview.Heading",
                       background=COLORS['bg_light'],
                       foreground=COLORS['accent_cyan'],
                       font=('Segoe UI', 10, 'bold'))
        style.map("Treeview",
                 background=[('selected', COLORS['accent_cyan'])],
                 foreground=[('selected', COLORS['bg_dark'])])
        style.configure("TNotebook",
                       background=COLORS['bg_dark'],
                       borderwidth=0)
        style.configure("TNotebook.Tab",
                       background=COLORS['bg_light'],
                       foreground=COLORS['text_secondary'],
                       padding=[15,8],
                       font=('Segoe UI', 10))
        style.map("TNotebook.Tab",
                 background=[('selected', COLORS['bg_card'])],
                 foreground=[('selected', COLORS['accent_cyan'])])

    # ---------- Univerzalni UI helperi ----------
    def clear_window(self):
        for w in self.root.winfo_children():
            w.destroy()

    def create_button(self, parent, text, command, style="primary", width=None):
        colors = {
            "primary": (COLORS['accent_cyan'], COLORS['bg_dark']),
            "success": (COLORS['accent_green'], COLORS['bg_dark']),
            "danger": (COLORS['accent_red'], COLORS['text_primary']),
            "secondary": (COLORS['bg_light'], COLORS['text_primary']),
            "purple": (COLORS['accent_purple'], COLORS['text_primary']),
        }
        bg, fg = colors.get(style, colors["primary"])
        btn = tk.Button(parent, text=text, command=command,
                       bg=bg, fg=fg,
                       font=('Segoe UI', 11, 'bold'),
                       relief='flat', cursor='hand2',
                       padx=20, pady=10,
                       activebackground=COLORS['bg_light'],
                       activeforeground=COLORS['text_primary'])
        if width:
            btn.configure(width=width)

        def on_enter(e): btn.configure(bg=COLORS['bg_light'])
        def on_leave(e): btn.configure(bg=bg)
        btn.bind('<Enter>', on_enter)
        btn.bind('<Leave>', on_leave)
        return btn

    def create_entry(self, parent, width=30):
        return tk.Entry(parent,
                       bg=COLORS['bg_light'],
                       fg=COLORS['text_primary'],
                       insertbackground=COLORS['accent_cyan'],
                       font=('Segoe UI', 11),
                       relief='flat',
                       width=width)

    def create_label(self, parent, text, size=11, bold=False, color=None):
        return tk.Label(parent, text=text,
                       bg=COLORS['bg_dark'],
                       fg=color or COLORS['text_primary'],
                       font=('Segoe UI', size, 'bold' if bold else 'normal'))

    def create_date_entry(self, parent, width=15):
        frame = tk.Frame(parent, bg=COLORS['bg_dark'])
        entry = self.create_entry(frame, width=width)
        entry.pack(side='left')
        btn = tk.Button(frame, text="📅",
                       command=lambda: self.show_calendar_dialog(entry),
                       bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                       font=('Segoe UI', 10), relief='flat', cursor='hand2')
        btn.pack(side='left', padx=(5,0))
        return frame, entry

    # ---------- Kalendar dijalog ----------
    def show_calendar_dialog(self, entry_widget):
        dialog = tk.Toplevel(self.root)
        dialog.title("Odaberi datum")
        dialog.geometry("340x400")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()

        current = parse_date(entry_widget.get()) or datetime.now()
        sel_year = tk.IntVar(value=current.year)
        sel_month = tk.IntVar(value=current.month)
        sel_day = tk.IntVar(value=current.day)

        months = ['Siječanj','Veljača','Ožujak','Travanj','Svibanj','Lipanj',
                  'Srpanj','Kolovoz','Rujan','Listopad','Studeni','Prosinac']

        # Godina
        yf = tk.Frame(dialog, bg=COLORS['bg_dark'])
        yf.pack(pady=(15,5))
        tk.Button(yf, text="◀◀", command=lambda: self._change_year(-10),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'], font=('Segoe UI',10), relief='flat').pack(side='left', padx=3)
        tk.Button(yf, text="◀", command=lambda: self._change_year(-1),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'], font=('Segoe UI',10), relief='flat').pack(side='left', padx=3)
        year_lbl = tk.Label(yf, text=str(sel_year.get()), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                           font=('Segoe UI',16,'bold'), width=6)
        year_lbl.pack(side='left', padx=15)
        tk.Button(yf, text="▶", command=lambda: self._change_year(1),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'], font=('Segoe UI',10), relief='flat').pack(side='left', padx=3)
        tk.Button(yf, text="▶▶", command=lambda: self._change_year(10),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'], font=('Segoe UI',10), relief='flat').pack(side='left', padx=3)

        # Mjesec
        mf = tk.Frame(dialog, bg=COLORS['bg_dark'])
        mf.pack(pady=5)
        tk.Button(mf, text="◀", command=lambda: self._change_month(-1),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'], font=('Segoe UI',12), relief='flat').pack(side='left', padx=5)
        month_lbl = tk.Label(mf, text=months[sel_month.get()-1], bg=COLORS['bg_dark'], fg=COLORS['accent_green'],
                            font=('Segoe UI',14,'bold'), width=12)
        month_lbl.pack(side='left', padx=15)
        tk.Button(mf, text="▶", command=lambda: self._change_month(1),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'], font=('Segoe UI',12), relief='flat').pack(side='left', padx=5)

        # Dani u tjednu
        df = tk.Frame(dialog, bg=COLORS['bg_dark'])
        df.pack(pady=10)
        for d in ['Pon','Uto','Sri','Čet','Pet','Sub','Ned']:
            tk.Label(df, text=d, bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI',9,'bold'), width=4, anchor='center').pack(side='left', padx=4)

        # Kalendar okvir
        cal_frame = tk.Frame(dialog, bg=COLORS['bg_dark'])
        cal_frame.pack(pady=5)

        def update_calendar():
            for w in cal_frame.winfo_children():
                w.destroy()
            import calendar as calmod
            cal = calmod.monthcalendar(sel_year.get(), sel_month.get())
            holidays = set((m,d) for h in get_croatian_holidays(sel_year.get()) for m,d in [(h.month, h.day)])
            today = datetime.now().date()
            for week in cal:
                wf = tk.Frame(cal_frame, bg=COLORS['bg_dark'])
                wf.pack()
                for idx, day in enumerate(week):
                    if day == 0:
                        tk.Label(wf, text="", bg=COLORS['bg_dark'], width=4, height=2).pack(side='left', padx=4)
                    else:
                        is_today = (day == today.day and sel_month.get() == today.month and sel_year.get() == today.year)
                        is_weekend = idx >= 5
                        is_holiday = (sel_month.get(), day) in holidays
                        if is_today:
                            bg, fg = COLORS['accent_cyan'], COLORS['bg_dark']
                        elif is_weekend or is_holiday:
                            bg, fg = COLORS['accent_red'], COLORS['text_primary']
                        else:
                            bg, fg = COLORS['bg_light'], COLORS['text_primary']
                        btn = tk.Button(wf, text=str(day),
                                       command=lambda d=day: self._select_day(d, entry_widget, sel_day, sel_month, sel_year, dialog),
                                       bg=bg, fg=fg, font=('Segoe UI',10), relief='flat', width=4, height=1, cursor='hand2')
                        btn.pack(side='left', padx=4, pady=1)

        def _change_year(delta):
            sel_year.set(sel_year.get()+delta)
            year_lbl.config(text=str(sel_year.get()))
            month_lbl.config(text=months[sel_month.get()-1])
            update_calendar()

        def _change_month(delta):
            new = sel_month.get()+delta
            if new < 1:
                new = 12
                sel_year.set(sel_year.get()-1)
                year_lbl.config(text=str(sel_year.get()))
            elif new > 12:
                new = 1
                sel_year.set(sel_year.get()+1)
                year_lbl.config(text=str(sel_year.get()))
            sel_month.set(new)
            month_lbl.config(text=months[new-1])
            update_calendar()

        self._change_year = _change_year
        self._change_month = _change_month
        self._select_day = lambda d, e, sd, sm, sy, dlg: (sd.set(d), e.delete(0,tk.END), e.insert(0,f"{d:02d}.{sm.get():02d}.{sy.get()}"), dlg.destroy())

        update_calendar()
        tk.Button(dialog, text="Danas",
                 command=lambda: self._select_day(datetime.now().day, entry_widget, sel_day, sel_month, sel_year, dialog),
                 bg=COLORS['accent_green'], fg=COLORS['bg_dark'],
                 font=('Segoe UI',10,'bold'), relief='flat', cursor='hand2').pack(pady=10)

    # ---------- Glavna stranica ----------
    def show_main_page(self):
        self.clear_window()
        main = tk.Frame(self.root, bg=COLORS['bg_dark'])
        main.pack(fill='both', expand=True)
        center = tk.Frame(main, bg=COLORS['bg_dark'])
        center.place(relx=0.5, rely=0.5, anchor='center')

        # Logo
        logo_loaded = False
        if PIL_AVAILABLE:
            for f in [os.path.join(OSTALO_FOLDER, '__Cyber Security.jpg'),
                      os.path.join(OSTALO_FOLDER, 'Cyber Security.jpg'),
                      os.path.join(OSTALO_FOLDER, 'logo.jpg'),
                      '__Cyber Security.jpg', 'Cyber Security.jpg']:
                if os.path.exists(f):
                    try:
                        img = Image.open(f)
                        ratio = 800 / img.width
                        img = img.resize((800, int(img.height*ratio)), Image.Resampling.LANCZOS)
                        self.logo_image = ImageTk.PhotoImage(img)
                        tk.Label(center, image=self.logo_image, bg=COLORS['bg_dark']).pack(pady=(0,30))
                        logo_loaded = True
                        break
                    except:
                        pass
        if not logo_loaded:
            logo_f = tk.Frame(center, bg=COLORS['bg_dark'])
            logo_f.pack(pady=(0,10))
            tk.Label(logo_f, text="🛡️", font=('Segoe UI',72), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack()
            tk.Label(logo_f, text="CYBER SECURITY", font=('Segoe UI',24,'bold'),
                    bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack()

        tk.Label(center, text="INTERNA KADROVSKA EVIDENCIJA",
                font=('Segoe UI',24,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=(0,30))
        #tk.Label(center, text="Sustav za upravljanje zaposlenicima",
                #font=('Segoe UI',14), bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(pady=(0,40))

        btn_w = 35
        bf = tk.Frame(center, bg=COLORS['bg_dark'])
        bf.pack()
        self.create_button(bf, "👥  Upravljanje zaposlenicima", self.show_employee_management, "success", btn_w).pack(pady=10)
        self.create_button(bf, "🏖  Evidencija godišnjih odmora", self.show_vacation_list, "success", btn_w).pack(pady=10)
        self.create_button(bf, "📊  Pregled svih zaposlenika", self.show_employee_overview, "success", btn_w).pack(pady=10)
        self.create_button(bf, "🚪  Izlaz", self.exit_application, "danger", btn_w).pack(pady=(30,10))

        tk.Label(self.root, text="© 2026 Cyber Security d.o.o.",
                font=('Segoe UI',10), bg=COLORS['bg_dark'], fg=COLORS['text_muted']).pack(side='bottom', pady=20)

    def exit_application(self):
        if messagebox.askyesno("Izlaz", "Jeste li sigurni?"):
            self.root.quit()
            self.root.destroy()

    # ---------- UPRAVLJANJE ZAPOSLENICIMA ----------
    def show_employee_management(self):
        self.clear_window()
        # Header
        hdr = tk.Frame(self.root, bg=COLORS['bg_medium'], height=60)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Button(hdr, text="← Natrag", command=self.show_main_page,
                 bg=COLORS['bg_medium'], fg=COLORS['accent_cyan'],
                 font=('Segoe UI',11), relief='flat', cursor='hand2').pack(side='left', padx=20, pady=15)
        tk.Label(hdr, text="👥 Upravljanje zaposlenicima",
                font=('Segoe UI',16,'bold'), bg=COLORS['bg_medium'], fg=COLORS['text_primary']).pack(side='left', padx=20, pady=15)

        # Glavni sadržaj
        content = tk.Frame(self.root, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=20)

        # Lijeva strana – lista
        left = tk.Frame(content, bg=COLORS['bg_card'], width=250)
        left.pack(side='left', fill='y', padx=(0,20))
        left.pack_propagate(False)

        # Pretraga
        sf = tk.Frame(left, bg=COLORS['bg_card'])
        sf.pack(fill='x', padx=15, pady=15)
        tk.Label(sf, text="🔍", bg=COLORS['bg_card'], fg=COLORS['text_secondary'], font=('Segoe UI',12)).pack(side='left')
        self.search_var = tk.StringVar()
        self.search_var.trace('w', self.filter_employees)
        tk.Entry(sf, textvariable=self.search_var,
                bg=COLORS['bg_light'], fg=COLORS['text_primary'],
                font=('Segoe UI',11), relief='flat', width=25,
                insertbackground=COLORS['accent_cyan']).pack(side='left', padx=10, ipady=5)

        # Listbox
        self.employee_listbox = tk.Listbox(left,
                                          bg=COLORS['bg_card'],
                                          fg=COLORS['text_primary'],
                                          font=('Segoe UI',11),
                                          relief='flat',
                                          selectmode='single',
                                          selectbackground=COLORS['accent_cyan'],
                                          selectforeground=COLORS['bg_dark'],
                                          highlightthickness=0,
                                          activestyle='none')
        self.employee_listbox.pack(fill='both', expand=True, padx=15)
        self.employee_listbox.bind('<<ListboxSelect>>', self.on_employee_select)
        self.employee_listbox.bind('<MouseWheel>', lambda e: self.employee_listbox.yview_scroll(int(-1*(e.delta/120)), "units"))

        # Gumbi ispod liste
        bf_left = tk.Frame(left, bg=COLORS['bg_card'])
        bf_left.pack(fill='x', padx=15, pady=15)
        self.create_button(bf_left, "+ Dodaj", self.add_employee, "success").pack(side='left', padx=(0,10))
        self.create_button(bf_left, "🗑️ Obriši", self.delete_employee, "danger").pack(side='left')

        # Desna strana – detalji
        self.detail_frame = tk.Frame(content, bg=COLORS['bg_card'])
        self.detail_frame.pack(side='left', fill='both', expand=True)
        self.show_employee_placeholder()

        self.refresh_employee_list()

    def show_employee_placeholder(self):
        for w in self.detail_frame.winfo_children():
            w.destroy()
        tk.Label(self.detail_frame,
                text="👈 Odaberite zaposlenika iz liste",
                font=('Segoe UI',14),
                bg=COLORS['bg_card'], fg=COLORS['text_secondary']).place(relx=0.5, rely=0.5, anchor='center')

    def refresh_employee_list(self):
        self.employee_listbox.delete(0, tk.END)
        term = self.search_var.get().lower() if hasattr(self,'search_var') else ""
        for e in self.data["employees"]:
            if term and term not in e["name"].lower() and term not in e.get("department","").lower() and term not in e.get("email","").lower():
                continue
            self.employee_listbox.insert(tk.END, f"  {e['name']}")

    def filter_employees(self, *args):
        self.refresh_employee_list()

    def on_employee_select(self, event):
        sel = self.employee_listbox.curselection()
        if not sel:
            return
        term = self.search_var.get().lower() if hasattr(self,'search_var') else ""
        filtered = [e for e in self.data["employees"] if not term or
                   term in e["name"].lower() or term in e.get("department","").lower() or term in e.get("email","").lower()]
        if sel[0] < len(filtered):
            self.show_employee_details(filtered[sel[0]])

    def show_employee_details(self, employee, editable=True):
        """Prikaži detalje zaposlenika s tabovima. editable=False za read-only."""
        for w in self.detail_frame.winfo_children():
            w.destroy()
        self.current_employee = employee

        # Header
        hdr = tk.Frame(self.detail_frame, bg=COLORS['bg_card'])
        hdr.pack(fill='x', padx=20, pady=20)
        avatar_colors = [COLORS['accent_cyan'], COLORS['accent_green'], COLORS['accent_purple'], COLORS['accent_orange']]
        ac = avatar_colors[employee['id'] % len(avatar_colors)]
        initials = ''.join([n[0].upper() for n in employee['name'].split()[:2]])
        tk.Label(hdr, text=initials, font=('Segoe UI',20,'bold'),
                bg=ac, fg=COLORS['bg_dark'], width=4, height=2).pack(side='left')
        inf = tk.Frame(hdr, bg=COLORS['bg_card'])
        inf.pack(side='left', padx=15)
        tk.Label(inf, text=employee['name'],
                font=('Segoe UI',18,'bold'), bg=COLORS['bg_card'], fg=COLORS['text_primary']).pack(anchor='w')
        tk.Label(inf, text=f"{employee.get('position','')} • {employee.get('department','')}",
                font=('Segoe UI',11), bg=COLORS['bg_card'], fg=COLORS['text_secondary']).pack(anchor='w')

        # Notebook tabovi
        nb = ttk.Notebook(self.detail_frame)
        nb.pack(fill='both', expand=True, padx=10, pady=10)

        # Tab 1: Osnovni podaci
        tab1 = tk.Frame(nb, bg=COLORS['bg_dark'])
        nb.add(tab1, text="📋 Osnovni podaci")
        self._create_basic_info_tab(tab1, employee, editable)

        # Tab 2: Certifikati (uvijek read-only)
        tab2 = tk.Frame(nb, bg=COLORS['bg_dark'])
        nb.add(tab2, text="📜 Certifikati")
        self._create_certificates_tab(tab2, employee)

        # Tab 3: Projekti
        tab3 = tk.Frame(nb, bg=COLORS['bg_dark'])
        nb.add(tab3, text="📊 Projekti")
        self._create_projects_tab(tab3, employee, editable)

        # Tab 4: Dokumenti
        tab4 = tk.Frame(nb, bg=COLORS['bg_dark'])
        nb.add(tab4, text="📄 Dokumenti")
        self._create_documents_tab(tab4, employee, editable)

        # Tab 5: Oprema
        tab5 = tk.Frame(nb, bg=COLORS['bg_dark'])
        nb.add(tab5, text="💻 Oprema")
        self._create_equipment_tab(tab5, employee, editable)

        # Tab 6: Bilješke
        tab6 = tk.Frame(nb, bg=COLORS['bg_dark'])
        nb.add(tab6, text="📝 Bilješke")
        self._create_notes_tab(tab6, employee, editable)

    # ---------- Tab: Osnovni podaci ----------
    def _create_basic_info_tab(self, parent, employee, editable):
        canvas, scrollable = self._create_scrollable_frame(parent)

        if editable:
            btnf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            btnf.pack(fill='x', padx=20, pady=(10,0))
            self.create_button(btnf, "✏️ Uredi osnovne podatke",
                              lambda: self.edit_basic_info(employee), "primary").pack(side='left')

        # Osobni podaci
        sec1 = self._labeled_section(scrollable, "👤 Osobni podaci", COLORS['accent_cyan'])
        for l, v in [("E-mail:", employee.get('email','')),
                     ("Mobitel:", employee.get('mobile','')),
                     ("Odjel:", employee.get('department','')),
                     ("Pozicija:", employee.get('position','')),
                     ("Datum početka rada:", format_date(employee.get('start_date','')))]:
            self._info_row(sec1, l, v)

        # Radno iskustvo
        sec2 = self._labeled_section(scrollable, "📅 Radno iskustvo", COLORS['accent_green'])
        # Izračuni
        start = parse_date(employee.get('start_date',''))
        cs_y, cs_m, cs_d = 0,0,0
        if start:
            today = datetime.now()
            cs_y = today.year - start.year
            cs_m = today.month - start.month
            cs_d = today.day - start.day
            if cs_d < 0:
                cs_m -= 1
                cs_d += 30
            if cs_m < 0:
                cs_y -= 1
                cs_m += 12

        total_y = employee.get('total_experience_years',0) + cs_y
        total_m = employee.get('total_experience_months',0) + cs_m
        total_d = employee.get('total_experience_days',0) + cs_d
        total_m += total_d // 30; total_d %= 30
        total_y += total_m // 12; total_m %= 12

        sec_y = employee.get('security_experience_years',0) + cs_y
        sec_m = employee.get('security_experience_months',0) + cs_m
        sec_d = employee.get('security_experience_days',0) + cs_d
        sec_m += sec_d // 30; sec_d %= 30
        sec_y += sec_m // 12; sec_m %= 12

        exp_rows = [
            ("Ukupni radni staž:", f"{total_y} god. {total_m} mj. {total_d} d."),
            ("Radni staž (CS):", calculate_work_experience(employee.get('start_date',''))),
            ("Radni staž (inf. sigurnost):", f"{sec_y} god. {sec_m} mj. {sec_d} d.")
        ]
        for l, v in exp_rows:
            self._info_row(sec2, l, v, value_color=COLORS['accent_cyan'])

        # Kontakt za hitne
        sec3 = self._labeled_section(scrollable, "🚨 Kontakt za hitne slučajeve", COLORS['accent_red'])
        for l, v in [("Ime i prezime:", employee.get('emergency_contact','')),
                     ("Srodstvo:", employee.get('emergency_relation','')),
                     ("Telefon:", employee.get('emergency_phone',''))]:
            self._info_row(sec3, l, v)

    def _labeled_section(self, parent, title, color):
        f = tk.LabelFrame(parent, text=f" {title} ",
                         bg=COLORS['bg_dark'], fg=color,
                         font=('Segoe UI',12,'bold'))
        f.pack(fill='x', padx=20, pady=10)
        return f

    def _info_row(self, parent, label, value, label_width=20, value_color=None):
        row = tk.Frame(parent, bg=COLORS['bg_dark'])
        row.pack(fill='x', padx=15, pady=5)
        tk.Label(row, text=label, width=label_width, anchor='w',
                bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                font=('Segoe UI',10)).pack(side='left')
        tk.Label(row, text=value, anchor='w',
                bg=COLORS['bg_dark'], fg=value_color or COLORS['text_primary'],
                font=('Segoe UI',10,'bold')).pack(side='left')

    # ---------- Uređivanje osnovnih podataka ----------
    def edit_basic_info(self, employee):
        def build_form(scrollable, dialog):
            tk.Label(scrollable, text="✏️ Uredi osnovne podatke",
                    font=('Segoe UI',16,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
            form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            form.pack(fill='x', padx=30)

            entries = {}
            # Osobni
            tk.Label(form, text="👤 Osobni podaci", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(10, 5))
            for k, lbl in [('name','Ime i prezime:'), ('email','E-mail:'), ('mobile','Mobitel:'),
                           ('department','Odjel:'), ('position','Pozicija:')]:
                self._form_row(form, lbl, entries, k, default=employee.get(k,''))

            # Datum početka
            tk.Label(form, text="Datum početka rada:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            fr, en = self.create_date_entry(form)
            fr.pack(anchor='w', pady=(0,10))
            en.insert(0, employee.get('start_date',''))
            entries['start_date'] = en

            # Radno iskustvo
            tk.Label(form, text="📅 Radno iskustvo", font=('Segoe UI', 12, 'bold'),
                    bg=COLORS['bg_dark'], fg=COLORS['accent_green']).pack(anchor='w', pady=(15, 5))
            for prefix, lbl in [('total_experience','Ukupni radni staž (bez CS)'),
                                ('security_experience','Radni staž (inf. sigurnost - bez CS)')]:
                tk.Label(form, text=f"{lbl}:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
                ef = tk.Frame(form, bg=COLORS['bg_dark'])
                ef.pack(fill='x', pady=(0,10))
                y = self.create_entry(ef,5); y.pack(side='left'); y.insert(0, employee.get(f'{prefix}_years',0))
                tk.Label(ef, text="god.", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(side='left', padx=5)
                m = self.create_entry(ef,5); m.pack(side='left'); m.insert(0, employee.get(f'{prefix}_months',0))
                tk.Label(ef, text="mj.", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(side='left', padx=5)
                d = self.create_entry(ef,5); d.pack(side='left'); d.insert(0, employee.get(f'{prefix}_days',0))
                tk.Label(ef, text="d.", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(side='left', padx=5)
                entries[f'{prefix}_years'] = y
                entries[f'{prefix}_months'] = m
                entries[f'{prefix}_days'] = d

            # Kontakt za hitne
            tk.Label(form, text="🚨 Kontakt za hitne slučajeve", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_red']).pack(anchor='w', pady=(15, 5))
            for k, lbl in [('emergency_contact','Ime i prezime:'),
                           ('emergency_relation','Srodstvo:'),
                           ('emergency_phone','Telefon:')]:
                self._form_row(form, lbl, entries, k, default=employee.get(k,''))

            # Gumbi
            bf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            bf.pack(pady=20)
            self.create_button(bf, "Spremi", lambda: self._save_basic_info(employee, entries, dialog), "success").pack(side='left', padx=5)
            self.create_button(bf, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)

        ScrollableDialog.create(self.root, "Uredi osnovne podatke", "450x880", build_form)

    def _form_row(self, parent, label, entries_dict, key, default=''):
        tk.Label(parent, text=label, bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
        e = self.create_entry(parent, 45)
        e.pack(fill='x', pady=(0,5))
        e.insert(0, default)
        entries_dict[key] = e

    def _save_basic_info(self, employee, entries, dialog):
        employee['name'] = entries['name'].get()
        employee['email'] = entries['email'].get()
        employee['mobile'] = entries['mobile'].get()
        employee['department'] = entries['department'].get()
        employee['position'] = entries['position'].get()
        employee['start_date'] = entries['start_date'].get()
        def get_int(e):
            try: return int(e.get()) or 0
            except: return 0
        employee['total_experience_years'] = get_int(entries['total_experience_years'])
        employee['total_experience_months'] = get_int(entries['total_experience_months'])
        employee['total_experience_days'] = get_int(entries['total_experience_days'])
        employee['security_experience_years'] = get_int(entries['security_experience_years'])
        employee['security_experience_months'] = get_int(entries['security_experience_months'])
        employee['security_experience_days'] = get_int(entries['security_experience_days'])
        employee['emergency_contact'] = entries['emergency_contact'].get()
        employee['emergency_relation'] = entries['emergency_relation'].get()
        employee['emergency_phone'] = entries['emergency_phone'].get()
        save_data(self.data)
        dialog.destroy()
        self.refresh_employee_list()
        self.show_employee_details(employee)
        messagebox.showinfo("Spremljeno", "Podaci su uspješno spremljeni!")

    # ---------- Tab: Certifikati (Excel) ----------
    def _create_certificates_tab(self, parent, employee):
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=20)

        tk.Label(content, text="📜 Popis certifikata",
                font=('Segoe UI',14,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(0,10))

        sheet = get_sheet_name_for_employee(employee.get('name',''))
        tk.Label(content, text=f"📋 Sheet: {sheet}",
                font=('Segoe UI',11), bg=COLORS['bg_dark'], fg=COLORS['accent_green']).pack(anchor='w', pady=(0,10))

        folder = "certifikati"
        path = None
        for fn in ["TablicaCertifikata.xlsx", "Copy of TablicaCertifikata.xlsx"]:
            p = os.path.join(folder, fn)
            if os.path.exists(p):
                path = p
                break

        if not path:
            tk.Label(content, text="TablicaCertifikata.xlsx nije pronađena",
                    bg=COLORS['bg_dark'], fg=COLORS['text_muted']).pack(pady=20)
            tk.Label(content, text=f"Stavite datoteku u mapu 'certifikati'.\nSheet: '{sheet}'",
                    font=('Segoe UI',10), bg=COLORS['bg_dark'], fg=COLORS['text_muted']).pack(pady=5)
            return

        if not PANDAS_AVAILABLE:
            tk.Label(content, text="⚠️ Potrebno instalirati pandas i openpyxl",
                    bg=COLORS['bg_dark'], fg=COLORS['accent_orange']).pack(pady=20)
            return

        try:
            df = pd.read_excel(path, sheet_name=sheet)
        except ValueError:
            tk.Label(content, text=f"⚠️ Sheet '{sheet}' nije pronađen.",
                    bg=COLORS['bg_dark'], fg=COLORS['accent_orange']).pack(pady=20)
            return
        except Exception as e:
            tk.Label(content, text=f"⚠️ Greška pri učitavanju: {str(e)}",
                    bg=COLORS['bg_dark'], fg=COLORS['accent_red']).pack(pady=20)
            return

        # Treeview
        tree_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        tree_frame.pack(fill='both', expand=True)
        cols = list(df.columns)
        tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=12)
        vsb = ttk.Scrollbar(tree_frame, orient='vertical', command=tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        for c in cols:
            print (c)
            tree.heading(c, text=c)
            maxw = max(len(str(c))*10, 100)
            for _, r in df.iterrows():
                w = len(str(r[c]))*8 if pd.notna(r[c]) else 0
                maxw = max(maxw, w)
            tree.column(c, width=min(maxw, 500), anchor='w')

        # Pronađi stupac s datumom isteka
        date_col_idx = None
        for i, c in enumerate(cols):
            if any(x in str(c).lower() for x in ['istek','expir','valid']):
                date_col_idx = i
                break
        if date_col_idx is None and len(cols)>1:
            date_col_idx = 1

        today = datetime.now().date()
        tree.tag_configure('expired', foreground=COLORS['accent_red'])
        tree.tag_configure('valid', foreground=COLORS['text_primary'])

        for _, row in df.iterrows():
            vals = [str(v) if pd.notna(v) else '' for v in row]
            tag = 'valid'
            if date_col_idx is not None:
                d = row.iloc[date_col_idx]
                date_obj = parse_excel_date(d)
                if date_obj and date_obj < today:
                    tag = 'expired'
            tree.insert('', 'end', values=vals, tags=(tag,))

        tree.pack(side='left', fill='both', expand=True)
        vsb.pack(side='right', fill='y')
        hsb.pack(side='bottom', fill='x')
        tree.bind('<MouseWheel>', lambda e: tree.yview_scroll(int(-1*(e.delta/120)), "units"))

    # ---------- Tab: Projekti ----------
    def _create_projects_tab(self, parent, employee, editable):
        canvas, scrollable = self._create_scrollable_frame(parent)

        if editable:
            btnf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            btnf.pack(fill='x', padx=20, pady=(10,10))
            self.create_button(btnf, "+ Dodaj projekt", lambda: self.add_project(employee), "success").pack(side='left', padx=(0,10))
            self.create_button(btnf, "📄 Ispis projekata u TXT", lambda: self.export_projects_to_txt(employee), "primary").pack(side='left')

        for proj in employee.get('projects', []):
            self._render_project(scrollable, proj, employee, editable)

    def _render_project(self, parent, project, employee, editable):
        f = tk.LabelFrame(parent, text=f" 📊 {project.get('name','Projekt')} ",
                         bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                         font=('Segoe UI',11,'bold'))
        f.pack(fill='x', padx=20, pady=5)

        info = tk.Frame(f, bg=COLORS['bg_dark'])
        info.pack(fill='x', padx=15, pady=10)

        # Opis
        self._project_row(info, "Opis projekta:", project.get('description',''), wrap=500)
        self._project_row(info, "Uloga na projektu:", project.get('role',''), value_color=COLORS['accent_purple'])
        if project.get('opis_poslova'):
            self._project_row(info, "Opis poslova:", project.get('opis_poslova',''), wrap=500)

        # Datumi
        dr = tk.Frame(info, bg=COLORS['bg_dark'])
        dr.pack(fill='x', pady=2)
        tk.Label(dr, text="Početak:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary'], font=('Segoe UI',10)).pack(side='left')
        tk.Label(dr, text=format_date(project.get('start_date','')), bg=COLORS['bg_dark'], fg=COLORS['text_primary'], font=('Segoe UI',10)).pack(side='left', padx=(5,20))
        tk.Label(dr, text="Završetak:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary'], font=('Segoe UI',10)).pack(side='left')
        tk.Label(dr, text=format_date(project.get('end_date','')), bg=COLORS['bg_dark'], fg=COLORS['text_primary'], font=('Segoe UI',10)).pack(side='left', padx=(5,0))

        # Trajanje
        dur = calculate_duration_months(project.get('start_date'), project.get('end_date'))
        self._project_row(info, "Trajanje:", f"{dur} mjeseci", value_color=COLORS['accent_cyan'])
        self._project_row(info, "Vrijednost:", f"{project.get('value',0):,.2f} €", value_color=COLORS['accent_yellow'])

        if project.get('ostalo'):
            self._project_row(info, "Ostalo:", project.get('ostalo',''), wrap=400)

        # Kontakt
        contact = tk.LabelFrame(f, text=" 📞 Kontakt za verifikaciju ",
                               bg=COLORS['bg_dark'], fg=COLORS['accent_green'],
                               font=('Segoe UI',10))
        contact.pack(fill='x', padx=15, pady=(5,10))
        ci = tk.Frame(contact, bg=COLORS['bg_dark'])
        ci.pack(fill='x', padx=10, pady=10)
        for l, v in [("Ime:", project.get('contact_name','')),
                     ("E-mail:", project.get('contact_email','')),
                     ("Telefon:", project.get('contact_phone',''))]:
            row = tk.Frame(ci, bg=COLORS['bg_dark'])
            row.pack(fill='x', pady=2)
            tk.Label(row, text=l, width=10, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI',10)).pack(side='left')
            tk.Label(row, text=v, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI',10)).pack(side='left')

        if editable:
            btnr = tk.Frame(f, bg=COLORS['bg_dark'])
            btnr.pack(fill='x', padx=15, pady=(0,10))
            tk.Button(btnr, text="✏️ Uredi",
                     command=lambda p=project: self.edit_project(p, employee),
                     bg=COLORS['accent_cyan'], fg=COLORS['bg_dark'],
                     font=('Segoe UI',9,'bold'), relief='flat', cursor='hand2').pack(side='left', padx=2)
            tk.Button(btnr, text="🗑️ Obriši",
                     command=lambda p=project: self.delete_project(p, employee),
                     bg=COLORS['accent_red'], fg=COLORS['text_primary'],
                     font=('Segoe UI',9,'bold'), relief='flat', cursor='hand2').pack(side='left', padx=2)

    def _project_row(self, parent, label, value, value_color=None, wrap=None):
        row = tk.Frame(parent, bg=COLORS['bg_dark'])
        row.pack(fill='x', pady=2, anchor='w')
        tk.Label(row, text=label, anchor='w',
                bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                font=('Segoe UI',10)).pack(side='left', anchor='n')
        tk.Label(row, text=value, anchor='w', justify='left',
                bg=COLORS['bg_dark'], fg=value_color or COLORS['text_primary'],
                font=('Segoe UI',10,'bold' if value_color else 'normal'),
                wraplength=wrap).pack(side='left', padx=(5,0), anchor='n')

    # ---------- Dijalozi za projekte ----------
    def add_project(self, employee):
        def build(scrollable, dialog):
            self._project_form(scrollable, dialog, employee, None)
        ScrollableDialog.create(self.root, "Dodaj projekt", "640x920", build)

    def edit_project(self, project, employee):
        def build(scrollable, dialog):
            self._project_form(scrollable, dialog, employee, project)
        ScrollableDialog.create(self.root, "Uredi projekt", "640x920", build)

    def _project_form(self, scrollable, dialog, employee, project):
        is_edit = project is not None
        tk.Label(scrollable, text="✏️ Uredi projekt" if is_edit else "📊 Dodaj projekt",
                font=('Segoe UI',16,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        form.pack(fill='x', padx=30)

        entries = {}
        # Naziv
        self._form_row(form, "Naziv projekta:", entries, 'name')
        if is_edit: entries['name'].insert(0, project.get('name',''))
        # Opis
        tk.Label(form, text="Opis projekta:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
        desc = tk.Text(form, height=5, bg=COLORS['bg_light'], fg=COLORS['text_primary'],
                      font=('Segoe UI',10), relief='flat')
        desc.pack(fill='x', pady=(0,10))
        if is_edit: desc.insert('1.0', project.get('description',''))
        entries['description'] = desc
        # Uloga
        self._form_row(form, "Uloga na projektu:", entries, 'role')
        if is_edit: entries['role'].insert(0, project.get('role',''))
        # Opis poslova
        tk.Label(form, text="Opis poslova:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
        opis = tk.Text(form, height=3, bg=COLORS['bg_light'], fg=COLORS['text_primary'],
                      font=('Segoe UI',10), relief='flat')
        opis.pack(fill='x', pady=(0,10))
        if is_edit: opis.insert('1.0', project.get('opis_poslova',''))
        entries['opis_poslova'] = opis
        # Datumi
        tk.Label(form, text="Datum početka:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
        sf, se = self.create_date_entry(form)
        sf.pack(anchor='w', pady=(0,10))
        if is_edit: se.insert(0, project.get('start_date',''))
        entries['start_date'] = se
        tk.Label(form, text="Datum završetka:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
        ef, ee = self.create_date_entry(form)
        ef.pack(anchor='w', pady=(0,10))
        if is_edit: ee.insert(0, project.get('end_date',''))
        entries['end_date'] = ee
        # Vrijednost
        self._form_row(form, "Vrijednost (€):", entries, 'value')
        if is_edit: entries['value'].insert(0, str(project.get('value',0)))
        # Ostalo
        tk.Label(form, text="Ostalo:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
        ost = tk.Text(form, height=3, bg=COLORS['bg_light'], fg=COLORS['text_primary'],
                     font=('Segoe UI',10), relief='flat')
        ost.pack(fill='x', pady=(0,10))
        if is_edit: ost.insert('1.0', project.get('ostalo',''))
        entries['ostalo'] = ost
        # Kontakt
        tk.Label(form, text="Kontakt za verifikaciju:", bg=COLORS['bg_dark'],
                fg=COLORS['accent_green'], font=('Segoe UI',11,'bold')).pack(anchor='w', pady=(10,5))
        self._form_row(form, "Ime i prezime:", entries, 'contact_name')
        if is_edit: entries['contact_name'].insert(0, project.get('contact_name',''))
        self._form_row(form, "E-mail:", entries, 'contact_email')
        if is_edit: entries['contact_email'].insert(0, project.get('contact_email',''))
        self._form_row(form, "Telefon:", entries, 'contact_phone')
        if is_edit: entries['contact_phone'].insert(0, project.get('contact_phone',''))

        def save():
            if not entries['name'].get():
                messagebox.showwarning("Upozorenje", "Unesite naziv projekta!")
                return
            try:
                val = float(entries['value'].get().replace(',','.')) if entries['value'].get() else 0
            except:
                val = 0
            proj_data = {
                'id': project['id'] if is_edit else (max([p.get('id',0) for p in employee.get('projects',[])], default=0)+1),
                'name': entries['name'].get(),
                'description': entries['description'].get('1.0','end-1c'),
                'role': entries['role'].get(),
                'opis_poslova': entries['opis_poslova'].get('1.0','end-1c'),
                'value': val,
                'ostalo': entries['ostalo'].get('1.0','end-1c'),
                'start_date': entries['start_date'].get(),
                'end_date': entries['end_date'].get(),
                'contact_name': entries['contact_name'].get(),
                'contact_email': entries['contact_email'].get(),
                'contact_phone': entries['contact_phone'].get()
            }
            if is_edit:
                project.update(proj_data)
            else:
                if 'projects' not in employee:
                    employee['projects'] = []
                employee['projects'].append(proj_data)
            save_data(self.data)
            dialog.destroy()
            self.show_employee_details(employee)

        bf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        bf.pack(pady=20)
        self.create_button(bf, "Spremi", save, "success").pack(side='left', padx=5)
        self.create_button(bf, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)

    def delete_project(self, project, employee):
        if messagebox.askyesno("Potvrda", f"Obrisati projekt '{project.get('name')}'?"):
            employee['projects'] = [p for p in employee['projects'] if p['id'] != project['id']]
            save_data(self.data)
            self.show_employee_details(employee)

    def export_projects_to_txt(self, employee):
        if not employee.get('projects'):
            messagebox.showinfo("Info", "Nema projekata za izvoz.")
            return
        fn = filedialog.asksaveasfilename(defaultextension=".txt", filetypes=[("Text files","*.txt")],
                                          initialfile=f"Projekti - {employee['name']}.txt")
        if not fn:
            return
        try:
            with open(fn, 'w', encoding='utf-8') as f:
                f.write("="*70 + "\n")
                f.write(f"POPIS PROJEKATA - {employee['name'].upper()}\n")
                f.write("="*70 + "\n\n")
                for i, p in enumerate(employee['projects'],1):
                    f.write(f"PROJEKT {i}: {p.get('name','N/A')}\n")
                    f.write("-"*40 + "\n")
                    f.write(f"Opis:               {p.get('description','N/A')}\n")
                    f.write(f"Uloga na projektu:  {p.get('role','N/A')}\n")
                    f.write(f"Početak:            {format_date(p.get('start_date',''))}\n")
                    f.write(f"Završetak:          {format_date(p.get('end_date',''))}\n")
                    f.write(f"Trajanje:           {calculate_duration_months(p.get('start_date'), p.get('end_date'))} mjeseci\n")
                    f.write(f"Vrijednost:         {p.get('value',0):,.2f} €\n\n")
                    f.write("Kontakt za verifikaciju:\n")
                    f.write(f"  Ime:      {p.get('contact_name','N/A')}\n")
                    f.write(f"  E-mail:   {p.get('contact_email','N/A')}\n")
                    f.write(f"  Telefon:  {p.get('contact_phone','N/A')}\n\n")
                    f.write("-"*70 + "\n\n")
            messagebox.showinfo("Uspjeh", f"Izvezeno u {fn}")
            if messagebox.askyesno("Otvori?", "Otvoriti datoteku?"):
                os.startfile(fn) if sys.platform == 'win32' else subprocess.call(['open', fn])
        except Exception as e:
            messagebox.showerror("Greška", f"Greška pri izvozu: {e}")

    # ---------- Tab: Dokumenti ----------
    def _create_documents_tab(self, parent, employee, editable):
        canvas, scrollable = self._create_scrollable_frame(parent)

        if editable:
            btnf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            btnf.pack(fill='x', padx=20, pady=10)
            self.create_button(btnf, "📁 Dodaj datoteku", lambda: self.add_document(employee, False), "success").pack(side='left', padx=5)
            # SharePoint gumb uklonjen prema zahtjevu
            # self.create_button(btnf, "🔗 Dodaj SharePoint link", lambda: self.add_document(employee, True), "primary").pack(side='left', padx=5)

        doc_types = ['Životopis', 'Diploma', 'Certifikat', 'Ugovor', 'Izjava', 'Ostalo']
        docs_by_type = {t: [d for d in employee.get('documents',[]) if d.get('type')==t] for t in doc_types}

        for t in doc_types:
            sec = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            sec.pack(fill='x', padx=20, pady=5)
            hdr = tk.Frame(sec, bg=COLORS['bg_light'], cursor='hand2')
            hdr.pack(fill='x')
            arrow = tk.Label(hdr, text="▶", bg=COLORS['bg_light'], fg=COLORS['accent_cyan'], font=('Segoe UI',12,'bold'))
            arrow.pack(side='left', padx=10, pady=10)
            tk.Label(hdr, text=f"{t} ({len(docs_by_type[t])})",
                    bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                    font=('Segoe UI',11,'bold')).pack(side='left', pady=10)
            content = tk.Frame(sec, bg=COLORS['bg_card'])
            expanded = tk.BooleanVar(value=False)
            def toggle(c=content, a=arrow, ev=expanded):
                if ev.get():
                    c.pack_forget()
                    a.config(text="▶")
                    ev.set(False)
                else:
                    c.pack(fill='x', pady=5)
                    a.config(text="▼")
                    ev.set(True)
            for w in (hdr, arrow):
                w.bind('<Button-1>', lambda e, c=content, a=arrow, ev=expanded: toggle(c,a,ev))
            if docs_by_type[t]:
                for d in docs_by_type[t]:
                    row = tk.Frame(content, bg=COLORS['bg_card'])
                    row.pack(fill='x', padx=10, pady=5)
                    icon = "🔗" if d.get('is_sharepoint') else "📄"
                    tk.Label(row, text=icon, bg=COLORS['bg_card'], fg=COLORS['accent_cyan'], font=('Segoe UI',12)).pack(side='left')
                    tk.Label(row, text=d.get('name','Bez naziva'), bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                            font=('Segoe UI',10)).pack(side='left', padx=10)
                    if editable:
                        tk.Button(row, text="🗑️", command=lambda d=d: self.delete_document(d, employee),
                                 bg=COLORS['bg_light'], fg=COLORS['accent_red'], relief='flat', cursor='hand2').pack(side='right', padx=2)
                    tk.Button(row, text="⬇️", command=lambda d=d: self.download_document(d),
                             bg=COLORS['bg_light'], fg=COLORS['accent_green'], relief='flat', cursor='hand2').pack(side='right', padx=2)
                    tk.Button(row, text="👁️", command=lambda d=d: self.preview_document(d),
                             bg=COLORS['bg_light'], fg=COLORS['accent_cyan'], relief='flat', cursor='hand2').pack(side='right', padx=2)
            else:
                tk.Label(content, text="Nema dokumenata", bg=COLORS['bg_card'], fg=COLORS['text_muted'],
                        font=('Segoe UI',10,'italic')).pack(pady=10)

    # ---------- Dodavanje dokumenata ----------
    def add_document(self, employee, is_sharepoint):
        def build(scrollable, dialog):
            tk.Label(scrollable, text="🔗 Dodaj SharePoint link" if is_sharepoint else "📁 Dodaj datoteke",
                    font=('Segoe UI',16,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
            form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            form.pack(fill='x', padx=30)

            # Vrsta dokumenta
            tk.Label(form, text="Vrsta dokumenta:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            doc_types = ['Životopis', 'Diploma', 'Certifikat', 'Ugovor', 'Izjava', 'Ostalo']
            type_var = tk.StringVar(value=doc_types[0])
            ttk.Combobox(form, textvariable=type_var, values=doc_types, state='readonly').pack(fill='x', pady=(0,15))

            selected_files = []

            if is_sharepoint:
                tk.Label(form, text="SharePoint URL:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
                url_entry = self.create_entry(form, 50)
                url_entry.pack(fill='x', pady=(0,15))
            else:
                tk.Label(form, text="Datoteke (možete odabrati više):", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
                lb = tk.Listbox(form, height=5, bg=COLORS['bg_light'], fg=COLORS['text_primary'],
                               font=('Segoe UI',10), relief='flat')
                lb.pack(fill='x', pady=(0,5))
                btnr = tk.Frame(form, bg=COLORS['bg_dark'])
                btnr.pack(fill='x')
                def browse():
                    paths = filedialog.askopenfilenames(title="Odaberite datoteke")
                    for p in paths:
                        fn = os.path.basename(p)
                        if fn not in [os.path.basename(f) for f in selected_files] and \
                           fn not in [d.get('name','') for d in employee.get('documents',[])]:
                            selected_files.append(p)
                            lb.insert(tk.END, fn)
                def remove_sel():
                    sel = lb.curselection()
                    if sel:
                        idx = sel[0]
                        lb.delete(idx)
                        selected_files.pop(idx)
                self.create_button(btnr, "📁 Pregledaj", browse, "secondary").pack(side='left', padx=(0,10))
                self.create_button(btnr, "🗑️ Ukloni", remove_sel, "danger").pack(side='left')
                tk.Label(form, text="💡 Ctrl+klik za višestruki odabir",
                        bg=COLORS['bg_dark'], fg=COLORS['text_muted'],
                        font=('Segoe UI',9,'italic')).pack(anchor='w', pady=(5,0))

            def save():
                if 'documents' not in employee:
                    employee['documents'] = []
                existing_names = [d.get('name','') for d in employee['documents']]

                if is_sharepoint:
                    url = url_entry.get()
                    if not url:
                        messagebox.showwarning("Upozorenje", "Unesite URL!")
                        return
                    doc_id = max([d.get('id',0) for d in employee['documents']], default=0)+1
                    name = url.split('/')[-1] if '/' in url else url
                    employee['documents'].append({
                        'id': doc_id,
                        'name': name,
                        'type': type_var.get(),
                        'path': url,
                        'is_sharepoint': True
                    })
                else:
                    if not selected_files:
                        messagebox.showwarning("Upozorenje", "Odaberite barem jednu datoteku!")
                        return
                    emp_folder = os.path.join(DOCUMENTS_FOLDER, employee['name'].replace('/','-').replace('\\','-'))
                    os.makedirs(emp_folder, exist_ok=True)
                    added = 0
                    for src in selected_files:
                        fn = os.path.basename(src)
                        if fn in existing_names:
                            continue
                        dst = os.path.join(emp_folder, fn)
                        try:
                            shutil.copy2(src, dst)
                            doc_id = max([d.get('id',0) for d in employee['documents']], default=0)+1
                            employee['documents'].append({
                                'id': doc_id,
                                'name': fn,
                                'type': type_var.get(),
                                'path': dst,
                                'is_sharepoint': False
                            })
                            existing_names.append(fn)
                            added += 1
                        except Exception as e:
                            messagebox.showerror("Greška", f"Kopiranje {fn} nije uspjelo:\n{e}")
                    if added:
                        messagebox.showinfo("Uspjeh", f"Dodano {added} datoteka.")
                save_data(self.data)
                dialog.destroy()
                self.show_employee_details(employee)

            bf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            bf.pack(pady=20)
            self.create_button(bf, "Spremi", save, "success").pack(side='left', padx=5)
            self.create_button(bf, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)

        ScrollableDialog.create(self.root, "Dodaj dokument", "390x450" if is_sharepoint else "390x500", build)

    def preview_document(self, doc):
        p = doc.get('path','')
        if doc.get('is_sharepoint'):
            webbrowser.open(p)
        elif os.path.exists(p):
            if sys.platform == 'win32':
                os.startfile(p)
            elif sys.platform == 'darwin':
                subprocess.call(['open', p])
            else:
                subprocess.call(['xdg-open', p])
        else:
            messagebox.showerror("Greška", "Datoteka ne postoji!")

    def download_document(self, doc):
        if doc.get('is_sharepoint'):
            webbrowser.open(doc['path'])
        else:
            src = doc.get('path','')
            if os.path.exists(src):
                dst = filedialog.asksaveasfilename(defaultextension=os.path.splitext(src)[1],
                                                   initialfile=doc.get('name','dokument'))
                if dst:
                    try:
                        shutil.copy2(src, dst)
                        messagebox.showinfo("Uspjeh", "Datoteka je preuzeta!")
                    except Exception as e:
                        messagebox.showerror("Greška", f"Greška pri preuzimanju: {e}")
            else:
                messagebox.showerror("Greška", "Datoteka ne postoji!")

    def delete_document(self, doc, employee):
        if messagebox.askyesno("Potvrda", f"Obrisati '{doc.get('name')}'?"):
            employee['documents'] = [d for d in employee['documents'] if d['id'] != doc['id']]
            if not doc.get('is_sharepoint') and os.path.exists(doc.get('path','')):
                try:
                    os.remove(doc['path'])
                except:
                    pass
            save_data(self.data)
            self.show_employee_details(employee)

    # ---------- Tab: Oprema ----------
    def _create_equipment_tab(self, parent, employee, editable):
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)

        if editable:
            btnf = tk.Frame(content, bg=COLORS['bg_dark'])
            btnf.pack(fill='x', pady=(0,10))
            self.create_button(btnf, "+ Dodaj opremu", lambda: self.add_equipment(employee), "success").pack(side='left')

        cols = ('Naziv', 'Serijski broj', 'Datum dodjele', 'Status', 'Napomene')
        tree = ttk.Treeview(content, columns=cols, show='headings', height=10)
        for c in cols:
            tree.heading(c, text=c)
        tree.column('Naziv', width=180)
        tree.column('Serijski broj', width=130)
        tree.column('Datum dodjele', width=110)
        tree.column('Status', width=100)
        tree.column('Napomene', width=180)

        for eq in employee.get('equipment', []):
            status = eq.get('status', 'Zaduženo')
            tag = 'active' if status == 'Zaduženo' else 'returned'
            tree.insert('', 'end', values=(
                eq.get('name',''),
                eq.get('serial',''),
                format_date(eq.get('date','')),
                status,
                eq.get('notes','')
            ), tags=(tag,))
        tree.tag_configure('active', foreground=COLORS['accent_green'])
        tree.tag_configure('returned', foreground=COLORS['accent_orange'])
        tree.pack(fill='both', expand=True)
        tree.bind('<MouseWheel>', lambda e: tree.yview_scroll(int(-1*(e.delta/120)), "units"))

        if editable:
            def delete_sel():
                sel = tree.selection()
                if sel:
                    item = tree.item(sel[0])
                    name, serial = item['values'][0], item['values'][1]
                    if messagebox.askyesno("Potvrda", f"Obrisati opremu '{name}'?"):
                        employee['equipment'] = [e for e in employee['equipment'] if not (e.get('name')==name and e.get('serial')==serial)]
                        save_data(self.data)
                        self.show_employee_details(employee)
            self.create_button(content, "🗑️ Obriši odabrano", delete_sel, "danger").pack(pady=10)

    def add_equipment(self, employee):
        def build(scrollable, dialog):
            tk.Label(scrollable, text="💻 Dodaj opremu",
                    font=('Segoe UI',16,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
            form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            form.pack(fill='x', padx=30)

            entries = {}
            self._form_row(form, "Naziv opreme:", entries, 'name')
            self._form_row(form, "Serijski broj:", entries, 'serial')
            tk.Label(form, text="Datum dodjele:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            df, de = self.create_date_entry(form)
            df.pack(anchor='w', pady=(0,10))
            entries['date'] = de
            tk.Label(form, text="Status:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            status_var = tk.StringVar(value="Zaduženo")
            ttk.Combobox(form, textvariable=status_var, values=["Zaduženo","Vraćeno"], state='readonly').pack(fill='x', pady=(0,10))
            entries['status'] = status_var
            self._form_row(form, "Napomene:", entries, 'notes')

            def save():
                if not entries['name'].get():
                    messagebox.showwarning("Upozorenje", "Unesite naziv opreme!")
                    return
                if 'equipment' not in employee:
                    employee['equipment'] = []
                eq_id = max([e.get('id',0) for e in employee['equipment']], default=0)+1
                employee['equipment'].append({
                    'id': eq_id,
                    'name': entries['name'].get(),
                    'serial': entries['serial'].get(),
                    'date': entries['date'].get(),
                    'status': entries['status'].get(),
                    'notes': entries['notes'].get()
                })
                save_data(self.data)
                dialog.destroy()
                self.show_employee_details(employee)

            bf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            bf.pack(pady=20)
            self.create_button(bf, "Spremi", save, "success").pack(side='left', padx=5)
            self.create_button(bf, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)

        ScrollableDialog.create(self.root, "Dodaj opremu", "400x450", build)

    # ---------- Tab: Bilješke ----------
    def _create_notes_tab(self, parent, employee, editable):
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)

        tk.Label(content, text="📝 Bilješke o zaposleniku",
                font=('Segoe UI',12,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(0,10))

        notes_text = tk.Text(content, bg=COLORS['bg_light'], fg=COLORS['text_primary'],
                            font=('Segoe UI',11), relief='flat', wrap='word',
                            state='normal' if editable else 'disabled',
                            insertbackground=COLORS['accent_cyan'])
        notes_text.pack(fill='both', expand=True)
        notes_text.insert('1.0', employee.get('notes',''))
        if not editable:
            notes_text.configure(state='disabled')
        notes_text.bind('<MouseWheel>', lambda e: notes_text.yview_scroll(int(-1*(e.delta/120)), "units"))

        if editable:
            def save_notes():
                employee['notes'] = notes_text.get('1.0','end-1c')
                save_data(self.data)
                messagebox.showinfo("Spremljeno", "Bilješke su spremljene!")
            self.create_button(content, "💾 Spremi bilješke", save_notes, "success").pack(pady=10)

    # ---------- Dodavanje i brisanje zaposlenika ----------
    def add_employee(self):
        def build(scrollable, dialog):
            tk.Label(scrollable, text="👤 Dodaj novog zaposlenika",
                    font=('Segoe UI',16,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
            form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            form.pack(fill='x', padx=30)

            entries = {}
            # Osobni
            tk.Label(form, text="👤 Osobni podaci", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(10, 5))
            for k, lbl in [('name','Ime i prezime:'), ('email','E-mail:'), ('mobile','Mobitel:'),
                           ('department','Odjel:'), ('position','Pozicija:')]:
                self._form_row(form, lbl, entries, k)

            # Datum početka
            tk.Label(form, text="Datum početka rada:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            df, de = self.create_date_entry(form)
            df.pack(anchor='w', pady=(0,10))
            entries['start_date'] = de

            # Radno iskustvo
            tk.Label(form, text="📅 Radno iskustvo", font=('Segoe UI', 12, 'bold'),
                    bg=COLORS['bg_dark'], fg=COLORS['accent_green']).pack(anchor='w', pady=(15, 5))
            for prefix, lbl in [('total_experience','Ukupni radni staž (bez CS)'),
                                ('security_experience','Radni staž (inf. sigurnost - bez CS)')]:
                tk.Label(form, text=f"{lbl}:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
                ef = tk.Frame(form, bg=COLORS['bg_dark'])
                ef.pack(fill='x', pady=(0,10))
                y = self.create_entry(ef,5); y.pack(side='left')
                tk.Label(ef, text="god.", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(side='left', padx=5)
                m = self.create_entry(ef,5); m.pack(side='left')
                tk.Label(ef, text="mj.", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(side='left', padx=5)
                d = self.create_entry(ef,5); d.pack(side='left')
                tk.Label(ef, text="d.", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(side='left', padx=5)
                entries[f'{prefix}_years'] = y
                entries[f'{prefix}_months'] = m
                entries[f'{prefix}_days'] = d

            # Kontakt za hitne
            tk.Label(form, text="🚨 Kontakt za hitne slučajeve", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_red']).pack(anchor='w', pady=(15, 5))
            for k, lbl in [('emergency_contact','Ime i prezime:'),
                           ('emergency_relation','Srodstvo:'),
                           ('emergency_phone','Telefon:')]:
                self._form_row(form, lbl, entries, k)

            def save():
                if not entries['name'].get():
                    messagebox.showwarning("Upozorenje", "Unesite ime!")
                    return
                new_id = self.data.get('next_id',1)
                self.data['next_id'] = new_id + 1
                def get_int(e):
                    try: return int(e.get()) or 0
                    except: return 0
                emp = {
                    'id': new_id,
                    'name': entries['name'].get(),
                    'email': entries['email'].get(),
                    'mobile': entries['mobile'].get(),
                    'department': entries['department'].get(),
                    'position': entries['position'].get(),
                    'start_date': entries['start_date'].get(),
                    'total_experience_years': get_int(entries['total_experience_years']),
                    'total_experience_months': get_int(entries['total_experience_months']),
                    'total_experience_days': get_int(entries['total_experience_days']),
                    'security_experience_years': get_int(entries['security_experience_years']),
                    'security_experience_months': get_int(entries['security_experience_months']),
                    'security_experience_days': get_int(entries['security_experience_days']),
                    'emergency_contact': entries['emergency_contact'].get(),
                    'emergency_relation': entries['emergency_relation'].get(),
                    'emergency_phone': entries['emergency_phone'].get(),
                    'vacation_days': 20,
                    'documents': [],
                    'projects': [],
                    'equipment': [],
                    'certificates': [],
                    'notes': '',
                    'certificates_url': ''
                }
                self.data['employees'].append(emp)
                save_data(self.data)
                dialog.destroy()
                self.refresh_employee_list()
                messagebox.showinfo("Uspjeh", f"Zaposlenik '{emp['name']}' je dodan!")

            bf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            bf.pack(pady=20)
            self.create_button(bf, "Spremi", save, "success").pack(side='left', padx=5)
            self.create_button(bf, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)

        ScrollableDialog.create(self.root, "Dodaj zaposlenika", "450x880", build)

    def delete_employee(self):
        sel = self.employee_listbox.curselection()
        if not sel:
            messagebox.showwarning("Upozorenje", "Odaberite zaposlenika!")
            return
        name = self.employee_listbox.get(sel[0]).strip()
        if messagebox.askyesno("Potvrda", f"Obrisati '{name}'?"):
            self.data['employees'] = [e for e in self.data['employees'] if e['name'] != name]
            save_data(self.data)
            self.refresh_employee_list()
            self.show_employee_placeholder()

    # ---------- Pregled svih zaposlenika ----------
    def show_employee_overview(self):
        self.clear_window()
        hdr = tk.Frame(self.root, bg=COLORS['bg_medium'], height=60)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Button(hdr, text="← Natrag", command=self.show_main_page,
                 bg=COLORS['bg_medium'], fg=COLORS['accent_cyan'],
                 font=('Segoe UI',11), relief='flat', cursor='hand2').pack(side='left', padx=20, pady=15)
        tk.Label(hdr, text="📊 Pregled svih zaposlenika",
                font=('Segoe UI',16,'bold'), bg=COLORS['bg_medium'], fg=COLORS['text_primary']).pack(side='left', padx=20, pady=15)

        self.overview_notebook = ttk.Notebook(self.root)
        self.overview_notebook.pack(fill='both', expand=True, padx=20, pady=20)

        tab1 = tk.Frame(self.overview_notebook, bg=COLORS['bg_dark'])
        self.overview_notebook.add(tab1, text="📋 Pregled svih zaposlenika")
        self._create_employee_table_tab(tab1)

    def _create_employee_table_tab(self, parent):
        canvas, scrollable = self._create_scrollable_frame(parent)

        # Zaglavlje
        hdr = tk.Frame(scrollable, bg=COLORS['bg_light'])
        hdr.pack(fill='x', padx=5, pady=5)
        headers = [
            ('Ime i prezime', 20, 'w', 5),
            ('Ukupni radni staž', 16, 'center', 2),
            ('Radni staž (inf. sig.)', 20, 'center', 2),
            ('Radni staž (CS)', 15, 'center', 2),
            ('Certifikati', 12, 'center', 2),
            ('Projekti', 12, 'center', 2)
        ]
        for h, w, a, p in headers:
            tk.Label(hdr, text=h, width=w, anchor=a,
                    bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                    font=('Segoe UI',10,'bold')).pack(side='left', padx=p, pady=8)

        for emp in self.data['employees']:
            self._create_employee_row_with_certs(scrollable, emp, canvas)

    def _add_project_field(self, parent, label, value, label_width, value_color=None, wrap=None, indent=0):
        """Pomoćna funkcija za dodavanje reda s labelom i vrijednošću, poravnato lijevo."""
        if not value and value != 0:
            return
        row = tk.Frame(parent, bg=COLORS['bg_dark'])
        row.pack(fill='x', padx=10, pady=2, anchor='w')
        if indent:
            # Dodaj prazan prostor za indentaciju (npr. za kontakt podatke)
            tk.Label(row, text=" " * indent, bg=COLORS['bg_dark']).pack(side='left')
        lbl = tk.Label(row, text=label, width=label_width if label_width>0 else None, anchor='w',
                       bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                       font=('Segoe UI',9,'bold'))
        lbl.pack(side='left')
        val_lbl = tk.Label(row, text=value, anchor='w', justify='left',
                           bg=COLORS['bg_dark'], fg=value_color or COLORS['text_primary'],
                           font=('Segoe UI',9), wraplength=wrap)
        val_lbl.pack(side='left', padx=(5,0), fill='x', expand=True)

    def _create_employee_row_with_certs(self, parent, emp, canvas):
        row = tk.Frame(parent, bg=COLORS['bg_card'])
        row.pack(fill='x', padx=5, pady=2)

        # Izračuni radnog staža
        start = parse_date(emp.get('start_date',''))
        cs_y = cs_m = cs_d = 0
        if start:
            today = datetime.now()
            cs_y = today.year - start.year
            cs_m = today.month - start.month
            cs_d = today.day - start.day
            if cs_d < 0:
                cs_m -= 1
                cs_d += 30
            if cs_m < 0:
                cs_y -= 1
                cs_m += 12

        total_y = emp.get('total_experience_years', 0) + cs_y
        total_m = emp.get('total_experience_months', 0) + cs_m
        total_d = emp.get('total_experience_days', 0) + cs_d
        total_m += total_d // 30
        total_d = total_d % 30
        total_y += total_m // 12
        total_m = total_m % 12

        sec_y = emp.get('security_experience_years', 0) + cs_y
        sec_m = emp.get('security_experience_months', 0) + cs_m
        sec_d = emp.get('security_experience_days', 0) + cs_d
        sec_m += sec_d // 30
        sec_d = sec_d % 30
        sec_y += sec_m // 12
        sec_m = sec_m % 12

        company_exp = f"{cs_y} god. {cs_m} mj."
        total_exp = f"{total_y} god. {total_m} mj. {total_d} d."
        security_exp = f"{sec_y} god. {sec_m} mj. {sec_d} d."

        # Ime (klikabilno)
        name_lbl = tk.Label(row, text=emp.get('name',''), width=24, anchor='w',
                           bg=COLORS['bg_card'], fg=COLORS['accent_green'],
                           font=('Segoe UI',10,'underline'), cursor='hand2')
        name_lbl.pack(side='left', padx=5, pady=8)
        name_lbl.bind('<Button-1>', lambda e, e2=emp: self.open_employee_details_window(e2))
        name_lbl.bind('<Enter>', lambda e: name_lbl.config(fg=COLORS['accent_cyan']))
        name_lbl.bind('<Leave>', lambda e: name_lbl.config(fg=COLORS['accent_green']))

        tk.Label(row, text=total_exp, width=16, anchor='center',
                bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                font=('Segoe UI',10)).pack(side='left', padx=2)
        tk.Label(row, text=security_exp, width=24, anchor='center',
                bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                font=('Segoe UI',10)).pack(side='left', padx=2)
        tk.Label(row, text=company_exp, width=17, anchor='center',
                bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                font=('Segoe UI',10)).pack(side='left', padx=2)

        # Certifikati (broj i expand)
        cert_frame = tk.Frame(row, bg=COLORS['bg_card'])
        cert_frame.pack(side='left', padx=20)

        cert_list = self._load_certificates_for_employee(emp.get('name',''))
        cert_expanded = tk.BooleanVar(value=False)
        proj_expanded = tk.BooleanVar(value=False)

        expanded_container = tk.Frame(parent, bg=COLORS['bg_dark'])
        cert_content = tk.Frame(expanded_container, bg=COLORS['bg_dark'])
        proj_content = tk.Frame(expanded_container, bg=COLORS['bg_dark'])

        def update_expanded():
            for w in (cert_content, proj_content):
                w.pack_forget()
            if cert_expanded.get() and proj_expanded.get():
                cert_content.pack(side='left', fill='both', expand=True, padx=(0,10))
                proj_content.pack(side='left', fill='both', expand=True)
            elif cert_expanded.get():
                cert_content.pack(side='left', fill='both', expand=True)
            elif proj_expanded.get():
                proj_content.pack(side='left', fill='both', expand=True)
            else:
                expanded_container.pack_forget()
                return
            expanded_container.pack(fill='x', padx=5, pady=2, after=row)

        def toggle_certs():
            cert_expanded.set(not cert_expanded.get())
            btn.config(text=f"{'▼' if cert_expanded.get() else '▶'} {len(cert_list)} cert.")
            update_expanded()

        if cert_list:
            btn = tk.Button(cert_frame, text=f"▶ {len(cert_list)} cert.",
                           bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                           font=('Segoe UI',9), relief='flat', cursor='hand2',
                           command=toggle_certs)
            btn.pack(side='left')
            # Popuni cert_content
            for i, c in enumerate(cert_list):
                cert_row = tk.Frame(cert_content, bg=COLORS['bg_dark'])
                cert_row.pack(fill='x', padx=(10,10), pady=2)
                if i == 0:
                    tk.Label(cert_row, text="━"*55, bg=COLORS['bg_dark'], fg=COLORS['border'],
                            font=('Segoe UI',8)).pack(anchor='w')
                tk.Label(cert_row, text="  •", bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                        font=('Segoe UI',9)).pack(side='left')
                izd = c.get('izdavatelj','')
                name = c.get('name','N/A')
                display = f"{izd} - {name}" if izd else name
                tk.Label(cert_row, text=display, bg=COLORS['bg_dark'],
                        fg=COLORS['text_primary'], font=('Segoe UI',9)).pack(side='left', padx=(5,0))
                if c.get('permanent'):
                    tk.Label(cert_row, text=" (trajno)", bg=COLORS['bg_dark'],
                            fg=COLORS['text_primary'], font=('Segoe UI',9,'italic')).pack(side='left')
                elif c.get('date'):
                    tk.Label(cert_row, text=" (istječe: ", bg=COLORS['bg_dark'],
                            fg=COLORS['text_primary'], font=('Segoe UI',9,'italic')).pack(side='left')
                    date_color = COLORS['accent_red'] if c.get('expired',False) else COLORS['text_primary']
                    tk.Label(cert_row, text=c['date'], bg=COLORS['bg_dark'],
                            fg=date_color, font=('Segoe UI',9,'italic')).pack(side='left')
                    tk.Label(cert_row, text=")", bg=COLORS['bg_dark'],
                            fg=COLORS['text_primary'], font=('Segoe UI',9,'italic')).pack(side='left')
        else:
            tk.Label(cert_frame, text="-", width=10,
                    bg=COLORS['bg_card'], fg=COLORS['text_muted'],
                    font=('Segoe UI',10)).pack(side='left')

        # Projekti (broj i expand)
        proj_frame = tk.Frame(row, bg=COLORS['bg_card'])
        proj_frame.pack(side='left', padx=25)

        projects = emp.get('projects', [])
        def toggle_projects():
            proj_expanded.set(not proj_expanded.get())
            proj_btn.config(text=f"{'▼' if proj_expanded.get() else '▶'} {len(projects)} proj.")
            update_expanded()

        if projects:
            proj_btn = tk.Button(proj_frame, text=f"▶ {len(projects)} proj.",
                                bg=COLORS['bg_light'], fg=COLORS['accent_green'],
                                font=('Segoe UI',9), relief='flat', cursor='hand2',
                                command=toggle_projects)
            proj_btn.pack(side='left')

            # Popuni proj_content – poboljšano poravnanje
            label_width = 10  # fiksna širina labele

            for p_idx, p in enumerate(projects):
                # separator prije svakog projekta osim prvog
                if p_idx > 0:
                    sep = tk.Frame(proj_content, bg=COLORS['bg_dark'], height=1, bd=0)
                    sep.pack(fill='x', padx=10, pady=5)
                    tk.Frame(sep, bg=COLORS['border'], height=1, bd=0).pack(fill='x')

                # Naziv projekta (poseban redak)
                title_frame = tk.Frame(proj_content, bg=COLORS['bg_dark'])
                title_frame.pack(fill='x', padx=10, pady=(5,2))
                tk.Label(title_frame, text=f"📌 {p.get('name','')}",
                        bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                        font=('Segoe UI',10,'bold')).pack(anchor='w')

                # Opis projekta
                self._add_project_field(proj_content, "Opis:", p.get('description',''), label_width, wrap=400)

                # Uloga
                self._add_project_field(proj_content, "Uloga:", p.get('role',''), label_width, value_color=COLORS['accent_purple'])

                # Opis poslova
                self._add_project_field(proj_content, "Opis poslova:", p.get('opis_poslova',''), label_width, wrap=400)

                # Datumi
                start_fmt = format_date(p.get('start_date',''))
                end_fmt = format_date(p.get('end_date',''))
                dur = calculate_duration_months(p.get('start_date'), p.get('end_date'))
                dates_str = f"{start_fmt} – {end_fmt}  ({dur} mjeseci)"
                self._add_project_field(proj_content, "Trajanje:", dates_str, label_width, value_color=COLORS['accent_cyan'])

                # Vrijednost
                val = p.get('value',0)
                self._add_project_field(proj_content, "Vrijednost:", f"{val:,.2f} €", label_width, value_color=COLORS['accent_yellow'])

                # Kontakt                            
                self._project_row_simple(proj_content, "Kontakt:", f"{p.get('contact_name','')} ({p.get('contact_email','')}) - {p.get('contact_phone','')}")

        else:
            tk.Label(proj_frame, text="-", width=10,
                    bg=COLORS['bg_card'], fg=COLORS['text_muted'],
                    font=('Segoe UI',10)).pack(side='left')

    def _project_row_simple(self, parent, label, value, color=None, wrap=None):
        row = tk.Frame(parent, bg=COLORS['bg_dark'])
        row.pack(fill='x', anchor='w')
        tk.Label(row, text=label, bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                font=('Segoe UI',9,'bold')).pack(side='left')
        tk.Label(row, text=value, bg=COLORS['bg_dark'], fg=color or COLORS['text_primary'],
                font=('Segoe UI',9), wraplength=wrap, justify='left').pack(side='left', padx=(5,0), anchor='n')

    def _load_certificates_for_employee(self, employee_name):
        """Učitaj certifikate iz Excel datoteke za zaposlenika."""
        sheet = get_sheet_name_for_employee(employee_name)
        folder = "certifikati"
        path = None
        for fn in ["TablicaCertifikata.xlsx", "Copy of TablicaCertifikata.xlsx"]:
            p = os.path.join(folder, fn)
            if os.path.exists(p):
                path = p
                break
        if not path or not PANDAS_AVAILABLE:
            return []
        try:
            df = pd.read_excel(path, sheet_name=sheet)
            certs = []
            # Detekcija stupaca
            izd_col = naz_col = dat_col = None
            for c in df.columns:
                low = str(c).lower()
                if 'izdava' in low or 'issuer' in low or 'provider' in low:
                    izd_col = c
                elif 'naziv' in low or 'name' in low or 'certifikat' in low:
                    naz_col = c
                elif 'istek' in low or 'expir' in low or 'valid' in low:
                    dat_col = c
            if izd_col is None and len(df.columns)>0:
                izd_col = df.columns[0]
            if naz_col is None and len(df.columns)>1:
                naz_col = df.columns[1]
            if dat_col is None and len(df.columns)>2:
                dat_col = df.columns[2]

            today = datetime.now().date()
            for _, row in df.iterrows():
                izd = str(row[izd_col]) if izd_col and pd.notna(row[izd_col]) else ""
                naz = str(row[naz_col]) if naz_col and pd.notna(row[naz_col]) else "N/A"
                date_str = ""
                is_permanent = False
                expired = False
                if dat_col and pd.notna(row[dat_col]):
                    val = row[dat_col]
                    s = str(val).strip().lower()
                    if s in ('trajno','nikad','permanent','-','n/a','none',''):
                        is_permanent = True
                    else:
                        date_obj = parse_excel_date(val)
                        if date_obj:
                            date_str = date_obj.strftime('%d.%m.%Y')
                            if date_obj < today:
                                expired = True
                        else:
                            date_str = s
                certs.append({
                    'izdavatelj': izd,
                    'name': naz,
                    'date': date_str,
                    'permanent': is_permanent,
                    'expired': expired
                })
            return certs
        except:
            return []

    def open_employee_details_window(self, employee):
        tab_name = f"👤 {employee['name']}"
        # Provjeri postoji li već
        for i in range(self.overview_notebook.index('end')):
            if self.overview_notebook.tab(i, 'text') == tab_name:
                self.overview_notebook.select(i)
                return
        emp_tab = tk.Frame(self.overview_notebook, bg=COLORS['bg_dark'])
        self.overview_notebook.add(emp_tab, text=tab_name)
        self.overview_notebook.select(emp_tab)

        # Prikaz detalja – readonly
        content = tk.Frame(emp_tab, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True)

        hdr = tk.Frame(content, bg=COLORS['bg_card'])
        hdr.pack(fill='x', padx=10, pady=10)
        avatar_colors = [COLORS['accent_cyan'], COLORS['accent_green'], COLORS['accent_purple'], COLORS['accent_orange']]
        ac = avatar_colors[employee['id'] % len(avatar_colors)]
        initials = ''.join([n[0].upper() for n in employee['name'].split()[:2]])
        tk.Label(hdr, text=initials, font=('Segoe UI',16,'bold'),
                bg=ac, fg=COLORS['bg_dark'], width=3, height=1).pack(side='left', padx=10)
        inf = tk.Frame(hdr, bg=COLORS['bg_card'])
        inf.pack(side='left', padx=10)
        tk.Label(inf, text=employee['name'], font=('Segoe UI',14,'bold'),
                bg=COLORS['bg_card'], fg=COLORS['text_primary']).pack(anchor='w')
        tk.Label(inf, text=f"{employee.get('position','')} • {employee.get('department','')}",
                font=('Segoe UI',10), bg=COLORS['bg_card'], fg=COLORS['text_secondary']).pack(anchor='w')

        def close_tab():
            self.overview_notebook.forget(emp_tab)
        tk.Button(hdr, text="✕ Zatvori tab", command=close_tab,
                 bg=COLORS['accent_red'], fg=COLORS['text_primary'],
                 font=('Segoe UI',9,'bold'), relief='flat', cursor='hand2').pack(side='right', padx=10)

        inner_nb = ttk.Notebook(content)
        inner_nb.pack(fill='both', expand=True, padx=10, pady=(0,10))

        # Read-only verzije tabova
        t1 = tk.Frame(inner_nb, bg=COLORS['bg_dark'])
        inner_nb.add(t1, text="📋 Osnovni podaci")
        self._create_basic_info_tab(t1, employee, editable=False)

        t2 = tk.Frame(inner_nb, bg=COLORS['bg_dark'])
        inner_nb.add(t2, text="📜 Certifikati")
        self._create_certificates_tab(t2, employee)

        t3 = tk.Frame(inner_nb, bg=COLORS['bg_dark'])
        inner_nb.add(t3, text="📊 Projekti")
        self._create_projects_tab(t3, employee, editable=False)

        t4 = tk.Frame(inner_nb, bg=COLORS['bg_dark'])
        inner_nb.add(t4, text="📄 Dokumenti")
        self._create_documents_tab(t4, employee, editable=False)

        t5 = tk.Frame(inner_nb, bg=COLORS['bg_dark'])
        inner_nb.add(t5, text="💻 Oprema")
        self._create_equipment_tab(t5, employee, editable=False)

        t6 = tk.Frame(inner_nb, bg=COLORS['bg_dark'])
        inner_nb.add(t6, text="📝 Bilješke")
        self._create_notes_tab(t6, employee, editable=False)

    # ---------- Pomoćni za scrollable ----------
    def _create_scrollable_frame(self, parent):
        canvas = tk.Canvas(parent, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])

        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0,0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        return canvas, scrollable

    # ---------- EVIDENCIJA GODIŠNJIH ODMORA ----------
    def show_vacation_list(self):
        self.clear_window()
        # Zaglavlje
        hdr = tk.Frame(self.root, bg=COLORS['bg_medium'], height=60)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Button(hdr, text="← Natrag", command=self.show_main_page,
                 bg=COLORS['bg_medium'], fg=COLORS['accent_cyan'],
                 font=('Segoe UI',11), relief='flat', cursor='hand2').pack(side='left', padx=20, pady=15)
        tk.Label(hdr, text="🏖️ Evidencija godišnjih odmora",
                font=('Segoe UI',16,'bold'), bg=COLORS['bg_medium'], fg=COLORS['text_primary']).pack(side='left', padx=20, pady=15)

        nb = ttk.Notebook(self.root)
        nb.pack(fill='both', expand=True, padx=20, pady=20)

        # Tab 1: Zahtjevi
        tab1 = tk.Frame(nb, bg=COLORS['bg_dark'])
        nb.add(tab1, text="📋 Zahtjevi za godišnji odmor")
        self._create_vacation_requests_tab(tab1)

        # Tab 2: Pregled odmora
        tab2 = tk.Frame(nb, bg=COLORS['bg_dark'])
        nb.add(tab2, text="📊 Pregled godišnjih odmora")
        self.vacation_overview_frame = tab2
        self._refresh_vacation_overview()

        # Tab 3: Blagdani
        tab3 = tk.Frame(nb, bg=COLORS['bg_dark'])
        nb.add(tab3, text="📅 Pregled blagdana")
        self._create_holidays_tab(tab3)

    def _create_vacation_requests_tab(self, parent):
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)

        btnf = tk.Frame(content, bg=COLORS['bg_dark'])
        btnf.pack(fill='x', pady=(0,10))
        self.create_button(btnf, "+ Novi zahtjev", self.add_vacation_request, "success").pack(side='left', padx=(0,10))

        cols = ('Broj zahtjeva','Zaposlenik','Od','Do','Iskorišteno dana','Status','Napomena')
        self.vacation_tree = ttk.Treeview(content, columns=cols, show='headings', height=15)
        for c,w,a in [('Broj zahtjeva',80,'center'), ('Zaposlenik',150,'center'),
                      ('Od',100,'center'), ('Do',100,'center'), ('Iskorišteno dana',120,'center'),
                      ('Status',100,'center'), ('Napomena',200,'center')]:
            self.vacation_tree.heading(c, text=c)
            self.vacation_tree.column(c, width=w, anchor=a)
        self.vacation_tree.pack(fill='both', expand=True)
        self.vacation_tree.bind('<MouseWheel>', lambda e: self.vacation_tree.yview_scroll(int(-1*(e.delta/120)), "units"))
        self._refresh_vacation_list()

        actf = tk.Frame(content, bg=COLORS['bg_dark'])
        actf.pack(fill='x', pady=10)
        self.create_button(actf, "✅ Odobri", lambda: self._update_vacation_status("Odobreno"), "success").pack(side='left', padx=5)
        self.create_button(actf, "❌ Odbij", lambda: self._update_vacation_status("Odbijeno"), "danger").pack(side='left', padx=5)
        self.create_button(actf, "✏️ Uredi", self.edit_vacation_request, "primary").pack(side='left', padx=5)
        self.create_button(actf, "🗑️ Obriši", self.delete_vacation_request, "danger").pack(side='left', padx=5)

    def _refresh_vacation_list(self):
        for i in self.vacation_tree.get_children():
            self.vacation_tree.delete(i)
        for v in self.data.get('vacations', []):
            days = calculate_working_days(v.get('start_date',''), v.get('end_date',''))
            status = v.get('status','Na čekanju')
            tag = 'approved' if status=='Odobreno' else 'rejected' if status=='Odbijeno' else 'pending'
            self.vacation_tree.insert('', 'end', values=(
                v.get('id',''),
                v.get('employee_name',''),
                format_date(v.get('start_date','')),
                format_date(v.get('end_date','')),
                days,
                status,
                v.get('note','')
            ), tags=(tag,))
        self.vacation_tree.tag_configure('approved', foreground=COLORS['accent_green'])
        self.vacation_tree.tag_configure('rejected', foreground=COLORS['accent_red'])
        self.vacation_tree.tag_configure('pending', foreground=COLORS['accent_orange'])

    def add_vacation_request(self):
        def build(scrollable, dialog):
            tk.Label(scrollable, text="🏖️ Novi zahtjev za odmor",
                    font=('Segoe UI',16,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
            form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            form.pack(fill='x', padx=30)

            tk.Label(form, text="Zaposlenik:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            emp_names = [e['name'] for e in self.data['employees']]
            emp_var = tk.StringVar()
            ttk.Combobox(form, textvariable=emp_var, values=emp_names, state='readonly').pack(fill='x', pady=(0,10))

            tk.Label(form, text="Datum od:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            sf, se = self.create_date_entry(form)
            sf.pack(anchor='w', pady=(0,10))

            tk.Label(form, text="Datum do:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            ef, ee = self.create_date_entry(form)
            ef.pack(anchor='w', pady=(0,10))

            tk.Label(form, text="Napomena:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            note_entry = self.create_entry(form, 40)
            note_entry.pack(fill='x', pady=(0,10))

            def save():
                if not emp_var.get():
                    messagebox.showwarning("Upozorenje", "Odaberite zaposlenika!")
                    return
                if 'vacations' not in self.data:
                    self.data['vacations'] = []
                # reset ID-eve
                for i, v in enumerate(self.data['vacations'],1):
                    v['id'] = i
                vid = len(self.data['vacations'])+1
                self.data['vacations'].append({
                    'id': vid,
                    'employee_name': emp_var.get(),
                    'start_date': se.get(),
                    'end_date': ee.get(),
                    'status': 'Na čekanju',
                    'note': note_entry.get()
                })
                save_data(self.data)
                dialog.destroy()
                self._refresh_vacation_list()
                self._refresh_vacation_overview()

            bf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            bf.pack(pady=20)
            self.create_button(bf, "Spremi", save, "success").pack(side='left', padx=5)
            self.create_button(bf, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)

        ScrollableDialog.create(self.root, "Novi zahtjev", "400x400", build)

    def edit_vacation_request(self):
        sel = self.vacation_tree.selection()
        if not sel:
            messagebox.showwarning("Upozorenje", "Odaberite zahtjev!")
            return
        item = self.vacation_tree.item(sel[0])
        vid = int(item['values'][0])
        vac = next((v for v in self.data.get('vacations',[]) if v['id']==vid), None)
        if not vac:
            return

        def build(scrollable, dialog):
            tk.Label(scrollable, text="✏️ Uredi zahtjev za odmor",
                    font=('Segoe UI',16,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
            form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            form.pack(fill='x', padx=30)

            tk.Label(form, text="Zaposlenik:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            emp_names = [e['name'] for e in self.data['employees']]
            emp_var = tk.StringVar(value=vac['employee_name'])
            ttk.Combobox(form, textvariable=emp_var, values=emp_names, state='readonly').pack(fill='x', pady=(0,10))

            tk.Label(form, text="Datum od:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            sf, se = self.create_date_entry(form)
            sf.pack(anchor='w', pady=(0,10))
            se.insert(0, vac.get('start_date',''))

            tk.Label(form, text="Datum do:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            ef, ee = self.create_date_entry(form)
            ef.pack(anchor='w', pady=(0,10))
            ee.insert(0, vac.get('end_date',''))

            tk.Label(form, text="Napomena:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(anchor='w')
            note_entry = self.create_entry(form, 40)
            note_entry.pack(fill='x', pady=(0,10))
            note_entry.insert(0, vac.get('note',''))

            def save():
                vac['employee_name'] = emp_var.get()
                vac['start_date'] = se.get()
                vac['end_date'] = ee.get()
                vac['note'] = note_entry.get()
                save_data(self.data)
                dialog.destroy()
                self._refresh_vacation_list()
                self._refresh_vacation_overview()

            bf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            bf.pack(pady=20)
            self.create_button(bf, "Spremi", save, "success").pack(side='left', padx=5)
            self.create_button(bf, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)

        ScrollableDialog.create(self.root, "Uredi zahtjev", "500x500", build)

    def _update_vacation_status(self, status):
        sel = self.vacation_tree.selection()
        if not sel:
            messagebox.showwarning("Upozorenje", "Odaberite zahtjev!")
            return
        item = self.vacation_tree.item(sel[0])
        vid = int(item['values'][0])
        for v in self.data.get('vacations',[]):
            if v['id'] == vid:
                v['status'] = status
                break
        save_data(self.data)
        self._refresh_vacation_list()
        self._refresh_vacation_overview()

    def delete_vacation_request(self):
        sel = self.vacation_tree.selection()
        if not sel:
            messagebox.showwarning("Upozorenje", "Odaberite zahtjev!")
            return
        if messagebox.askyesno("Potvrda", "Obrisati odabrani zahtjev?"):
            item = self.vacation_tree.item(sel[0])
            vid = int(item['values'][0])
            self.data['vacations'] = [v for v in self.data.get('vacations',[]) if v['id'] != vid]
            save_data(self.data)
            self._refresh_vacation_list()
            self._refresh_vacation_overview()

    def _refresh_vacation_overview(self):
        for w in self.vacation_overview_frame.winfo_children():
            w.destroy()
        content = tk.Frame(self.vacation_overview_frame, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)

        tk.Label(content, text="📊 Pregled godišnjih odmora po zaposlenicima",
                font=('Segoe UI',14,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(0,15))

        cols = ('Zaposlenik','Ukupno dana','Iskorišteno','Preostalo')
        tree = ttk.Treeview(content, columns=cols, show='headings', height=15)
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=150, anchor='center')
        for emp in self.data['employees']:
            total = emp.get('vacation_days',20)
            used = 0
            for v in self.data.get('vacations',[]):
                if v['employee_name'] == emp['name'] and v.get('status') == 'Odobreno':
                    used += calculate_working_days(v.get('start_date',''), v.get('end_date',''))
            rem = total - used
            tag = 'ok' if rem>5 else 'warning' if rem>0 else 'danger'
            tree.insert('', 'end', values=(emp['name'], total, used, rem), tags=(tag,))
        tree.tag_configure('ok', foreground=COLORS['accent_green'])
        tree.tag_configure('warning', foreground=COLORS['accent_orange'])
        tree.tag_configure('danger', foreground=COLORS['accent_red'])
        tree.pack(fill='both', expand=True)
        tree.bind('<MouseWheel>', lambda e: tree.yview_scroll(int(-1*(e.delta/120)), "units"))

        btnf = tk.Frame(content, bg=COLORS['bg_dark'])
        btnf.pack(fill='x', pady=(15,0))
        self.create_button(btnf, "✏️ Uredi dane odmora", self._edit_vacation_days, "primary").pack(anchor='center')

    def _edit_vacation_days(self):
        def build(scrollable, dialog):
            tk.Label(scrollable, text="✏️ Uredi dane godišnjeg odmora",
                    font=('Segoe UI',16,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
            hdr = tk.Frame(scrollable, bg=COLORS['bg_light'])
            hdr.pack(fill='x', pady=(0,10))
            tk.Label(hdr, text="Zaposlenik", width=25, anchor='w',
                    bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                    font=('Segoe UI',10,'bold')).pack(side='left', padx=10, pady=5)
            tk.Label(hdr, text="Ukupno dana", width=12, anchor='center',
                    bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                    font=('Segoe UI',10,'bold')).pack(side='left', padx=5, pady=5)

            entries = {}
            for emp in self.data['employees']:
                row = tk.Frame(scrollable, bg=COLORS['bg_dark'])
                row.pack(fill='x', pady=5)
                tk.Label(row, text=emp['name'], width=25, anchor='w',
                        bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                        font=('Segoe UI',11)).pack(side='left', padx=10)
                e = self.create_entry(row, 10)
                e.pack(side='left', padx=5)
                e.insert(0, str(emp.get('vacation_days',20)))
                entries[emp['id']] = e

            def save():
                for emp in self.data['employees']:
                    if emp['id'] in entries:
                        try:
                            emp['vacation_days'] = int(entries[emp['id']].get())
                        except:
                            emp['vacation_days'] = 20
                save_data(self.data)
                dialog.destroy()
                self._refresh_vacation_overview()
                messagebox.showinfo("Spremljeno", "Dani godišnjeg odmora ažurirani!")

            bf = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            bf.pack(pady=20)
            self.create_button(bf, "Spremi", save, "success").pack(anchor='center')

        ScrollableDialog.create(self.root, "Uredi dane odmora", "450x600", build)

    # ---------- Blagdani ----------
    def _create_holidays_tab(self, parent):
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)

        tk.Label(content, text="📅 Pregled blagdana po godinama",
                font=('Segoe UI',14,'bold'), bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(0,5))

        btnf = tk.Frame(content, bg=COLORS['bg_dark'])
        btnf.pack(fill='x', pady=(0,10))

        yf = tk.Frame(content, bg=COLORS['bg_dark'])
        yf.pack(fill='x', pady=(0,15))
        tk.Label(yf, text="Godina:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary'], font=('Segoe UI',11)).pack(side='left')
        cur_year = datetime.now().year
        years = [str(y) for y in range(cur_year-2, cur_year+6)]
        year_var = tk.StringVar(value=str(cur_year))
        year_menu = ttk.Combobox(yf, textvariable=year_var, values=years, state='readonly', width=10)
        year_menu.pack(side='left', padx=10)

        # Popis blagdana
        list_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        list_frame.pack(fill='both', expand=True)

        canvas, scrollable = self._create_scrollable_frame(list_frame)

        # Konstantni blagdani
        croatian_holidays = [
            "Nova godina", "Sveta tri kralja", "Uskrs", "Uskrsni ponedjeljak",
            "Praznik rada", "Dan državnosti", "Tijelovo", "Dan antifašističke borbe",
            "Dan pobjede i domovinske zahvalnosti i Dan hrvatskih branitelja",
            "Velika Gospa", "Svi sveti",
            "Dan sjećanja na žrtve Domovinskog rata i Dan sjećanja na žrtvu Vukovara i Škabrnje",
            "Božić", "Sveti Stjepan"
        ]
        fixed = {
            "Nova godina": (1,1), "Sveta tri kralja": (1,6), "Praznik rada": (5,1),
            "Dan državnosti": (5,30), "Dan antifašističke borbe": (6,22),
            "Dan pobjede i domovinske zahvalnosti i Dan hrvatskih branitelja": (8,5),
            "Velika Gospa": (8,15), "Svi sveti": (11,1),
            "Dan sjećanja na žrtve Domovinskog rata i Dan sjećanja na žrtvu Vukovara i Škabrnje": (11,18),
            "Božić": (12,25), "Sveti Stjepan": (12,26)
        }

        date_entries = {}

        def update_holidays():
            for w in scrollable.winfo_children():
                w.destroy()
            year = int(year_var.get())
            easter = calculate_easter(year)
            easter_mon = easter + timedelta(days=1)
            corpus = calculate_corpus_christi(year)
            saved = self.load_holidays_for_year(year)

            for i, name in enumerate(croatian_holidays,1):
                row = tk.Frame(scrollable, bg=COLORS['bg_dark'],
                              highlightbackground=COLORS['border'], highlightthickness=1)
                row.pack(fill='x', pady=1, padx=5)
                tk.Label(row, text=f"{i}.", width=3, anchor='e',
                        bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                        font=('Segoe UI',10)).pack(side='left', padx=5)
                # Ime blagdana (posebno za duge nazive)
                if i == 9:
                    disp = "Dan pobjede i domovinske zahvalnosti\ni Dan hrvatskih branitelja"
                elif i == 12:
                    disp = "Dan sjećanja na žrtve Domovinskog rata\ni Dan sjećanja na žrtvu Vukovara i Škabrnje"
                else:
                    disp = name
                tk.Label(row, text=disp, width=45, anchor='w', justify='left',
                        bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                        font=('Segoe UI',10)).pack(side='left', padx=(5,10))

                entry = self.create_entry(row, 12)
                entry.pack(side='left', padx=(0,0))
                # Default vrijednost
                if name in saved:
                    entry.insert(0, saved[name])
                elif name in fixed:
                    m,d = fixed[name]
                    entry.insert(0, f"{d:02d}.{m:02d}.{year}")
                elif name == "Uskrs":
                    entry.insert(0, easter.strftime('%d.%m.%Y'))
                elif name == "Uskrsni ponedjeljak":
                    entry.insert(0, easter_mon.strftime('%d.%m.%Y'))
                elif name == "Tijelovo":
                    entry.insert(0, corpus.strftime('%d.%m.%Y'))
                date_entries[name] = entry

                tk.Button(row, text="📅",
                         command=lambda e=entry: self.show_calendar_dialog(e),
                         bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                         font=('Segoe UI',10), relief='flat', cursor='hand2').pack(side='left', padx=5)

        year_menu.bind('<<ComboboxSelected>>', lambda e: update_holidays())
        update_holidays()

        def save_holidays():
            year = int(year_var.get())
            data = {name: e.get().strip() for name, e in date_entries.items() if e.get().strip()}
            self.save_holidays_for_year(year, data)
            messagebox.showinfo("Spremljeno", f"Blagdani za {year}. godinu spremljeni!")

        def reset_holidays():
            if messagebox.askyesno("Potvrda", "Resetirati na izračunate datume?"):
                year = int(year_var.get())
                self.save_holidays_for_year(year, {})
                update_holidays()

        # Gumbi
        bf = tk.Frame(content, bg=COLORS['bg_dark'])
        bf.pack(fill='x', pady=10)
        self.create_button(bf, "💾 Spremi blagdane", save_holidays, "success").pack(side='left', padx=5)
        self.create_button(bf, "🔄 Resetiraj na default", reset_holidays, "secondary").pack(side='left', padx=5)

    def load_holidays_for_year(self, year):
        f = os.path.join(OSTALO_FOLDER, f"blagdani_{year}.json")
        if os.path.exists(f):
            try:
                with open(f, 'r', encoding='utf-8') as fp:
                    return json.load(fp)
            except:
                return {}
        return {}

    def save_holidays_for_year(self, year, data):
        f = os.path.join(OSTALO_FOLDER, f"blagdani_{year}.json")
        with open(f, 'w', encoding='utf-8') as fp:
            json.dump(data, fp, ensure_ascii=False, indent=2)

# ---------- Podatkovne funkcije ----------
def load_data():
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                # Reset ID-eva zahtjeva
                if 'vacations' in data:
                    for i, v in enumerate(data['vacations'],1):
                        v['id'] = i
                return data
        except:
            return {"employees": [], "vacations": [], "next_id": 1}
    return {"employees": [], "vacations": [], "next_id": 1}

def save_data(data):
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
        
        
        
# FIX: Prevent "RuntimeError: lost sys.stdin" in no-console EXEs
if sys.stdin is None:
    sys.stdin = open(os.devnull, 'r')
if sys.stdout is None:
    sys.stdout = open(os.devnull, 'w')
if sys.stderr is None:
    sys.stderr = open(os.devnull, 'w')

# ============== POKRETANJE ==============
if __name__ == "__main__":
    excell()
    root = tk.Tk()
    try:
        if sys.platform == 'win32':
            root.iconbitmap('icon.ico')
    except:
        pass

    app = EmployeeManagementApp(root)
    root.state('zoomed')

    # Globalni scroll
    def on_mousewheel(event):
        w = event.widget
        while w:
            if isinstance(w, (tk.Canvas, tk.Listbox, tk.Text, ttk.Treeview)):
                w.yview_scroll(int(-1*(event.delta/120)), "units")
                return "break"
            try:
                w = w.master
            except:
                break
        return None
    root.bind_all('<MouseWheel>', on_mousewheel)
    root.bind_all('<Button-4>', lambda e: on_mousewheel(type('Event',(),{'widget':e.widget,'delta':120})()))
    root.bind_all('<Button-5>', lambda e: on_mousewheel(type('Event',(),{'widget':e.widget,'delta':-120})()))

    root.mainloop()
