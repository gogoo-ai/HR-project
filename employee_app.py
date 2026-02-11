#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Interna Kadrovska Evidencija
Sustav za upravljanje zaposlenicima s cybersecurity dizajnom
Verzija 2.1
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

# Try to import win32com for Excel automation
try:
    import win32com.client as win32
    import pythoncom
    WIN32COM_AVAILABLE = True
except ImportError:
    WIN32COM_AVAILABLE = False
# Try to import PIL for image handling
try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# Try to import tkcalendar
try:
    from tkcalendar import DateEntry
    CALENDAR_AVAILABLE = True
except ImportError:
    CALENDAR_AVAILABLE = False

# ============== KONFIGURACIJA BOJA - CYBERSECURITY TEMA ==============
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

# ============== PUTANJA ZA PODATKE ==============
# Sve datoteke se spremaju u mapu "app_data"
OSTALO_FOLDER = "app_data"

# Kreiraj mapu app_data ako ne postoji
if not os.path.exists(OSTALO_FOLDER):
    os.makedirs(OSTALO_FOLDER)

DATA_FILE = os.path.join(OSTALO_FOLDER, "zaposlenici.json")
DOCUMENTS_FOLDER = "dokumenti zaposlenika"

# Kreiraj mapu za dokumente ako ne postoji
if not os.path.exists(DOCUMENTS_FOLDER):
    os.makedirs(DOCUMENTS_FOLDER)

# ============== HRVATSKI PRAZNICI ==============
# Pokretni praznici - spremaju se u JSON u mapu app_data po godinama

def calculate_easter(year):
    """Izračunaj datum Uskrsa za godinu (algoritam Anonymous Gregorian)"""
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
    """Izračunaj datum Tijelova (60 dana nakon Uskrsa)"""
    easter = calculate_easter(year)
    return easter + timedelta(days=60)

def get_croatian_holidays(year):
    """Dohvati sve hrvatske praznike za godinu"""
    result = []
    
    # Prvo provjeri ima li spremljenih blagdana za godinu - u mapi ostalo
    filename = os.path.join(OSTALO_FOLDER, f"blagdani_{year}.json")
    if os.path.exists(filename):
        try:
            with open(filename, 'r', encoding='utf-8') as f:
                saved_holidays = json.load(f)
                for name, date_str in saved_holidays.items():
                    try:
                        date = datetime.strptime(date_str, '%d.%m.%Y').date()
                        result.append(date)
                    except:
                        pass
                if result:  # Ako ima spremljenih, koristi samo njih
                    return result
        except:
            pass
    
    # Ako nema spremljenih, koristi defaultne fiksne blagdane
    fixed_holidays = [
        (1, 1),   # Nova godina
        (1, 6),   # Sveta tri kralja
        (5, 1),   # Praznik rada
        (5, 30),  # Dan državnosti
        (6, 22),  # Dan antifašističke borbe
        (8, 5),   # Dan pobjede
        (8, 15),  # Velika Gospa
        (11, 1),  # Svi sveti
        (11, 18), # Dan sjećanja
        (12, 25), # Božić
        (12, 26), # Sveti Stjepan
    ]
    
    for month, day in fixed_holidays:
        try:
            result.append(datetime(year, month, day).date())
        except:
            pass
    
    # Izračunaj pokretne blagdane (Uskrs, Uskrsni ponedjeljak i Tijelovo)
    try:
        easter = calculate_easter(year)
        easter_monday = easter + timedelta(days=1)
        corpus_christi = calculate_corpus_christi(year)
        result.extend([easter, easter_monday, corpus_christi])
    except:
        pass
    
    return result

def calculate_working_days(start_date, end_date):
    """Izračunaj radne dane (bez vikenda i hrvatskih praznika)"""
    start = parse_date(start_date)
    end = parse_date(end_date)
    
    if not start or not end:
        return 0
    
    working_days = 0
    current = start
    
    # Dohvati praznike za sve relevantne godine
    holidays = set()
    for year in range(start.year, end.year + 1):
        for h in get_croatian_holidays(year):
            holidays.add(h)
    
    while current <= end:
        # Provjeri je li vikend (5=subota, 6=nedjelja)
        if current.weekday() < 5:  # Ponedjeljak do petak
            # Provjeri je li praznik
            if current.date() not in holidays:
                working_days += 1
        current += timedelta(days=1)
    
    return working_days

# ============== FUNKCIJA ZA UKLANJANJE HRVATSKIH ZNAKOVA ==============
def remove_croatian_chars(text):
    """Ukloni hrvatske dijakritičke znakove iz teksta"""
    replacements = {
        'č': 'c', 'ć': 'c', 'ž': 'z', 'š': 's', 'đ': 'd',
        'Č': 'C', 'Ć': 'C', 'Ž': 'Z', 'Š': 'S', 'Đ': 'D'
    }
    for cro, lat in replacements.items():
        text = text.replace(cro, lat)
    return text

def get_sheet_name_for_employee(employee_name):
    """Generiraj naziv sheeta za zaposlenika u formatu 'G. Grgic'"""
    parts = employee_name.strip().split()
    if len(parts) < 2:
        return remove_croatian_chars(employee_name)
    
    first_letter = parts[0][0].upper()
    surname = ' '.join(parts[1:])  # Uzmi sve nakon prvog imena kao prezime
    surname_clean = remove_croatian_chars(surname)
    
    return f"{first_letter}. {surname_clean}"

# ============== FUNKCIJE ZA UPRAVLJANJE PODACIMA ==============
def load_data():
    """Učitaj podatke"""
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                # Resetiraj ID-eve zahtjeva za godišnji odmor na 1, 2, 3...
                if 'vacations' in data:
                    for i, vac in enumerate(data['vacations'], 1):
                        vac['id'] = i
                return data
        except:
            return {"employees": [], "vacations": [], "next_id": 1}
    return {"employees": [], "vacations": [], "next_id": 1}

def save_data(data):
    """Spremi podatke"""
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def format_date(date_str):
    """Formatiraj datum u EU format"""
    if not date_str:
        return ""
    try:
        if isinstance(date_str, str):
            for fmt in ['%Y-%m-%d', '%d.%m.%Y', '%d/%m/%Y']:
                try:
                    date_obj = datetime.strptime(date_str, fmt)
                    return date_obj.strftime('%d.%m.%Y')
                except:
                    continue
        return date_str
    except:
        return date_str

def parse_date(date_str):
    """Parsiraj datum iz stringa"""
    if not date_str:
        return None
    for fmt in ['%d.%m.%Y', '%Y-%m-%d', '%d/%m/%Y']:
        try:
            return datetime.strptime(date_str, fmt)
        except:
            continue
    return None

def calculate_duration_months(start_date, end_date):
    """Izračunaj trajanje u mjesecima"""
    start = parse_date(start_date)
    end = parse_date(end_date)
    if start and end:
        months = (end.year - start.year) * 12 + (end.month - start.month)
        if end.day < start.day:
            months -= 1
        return max(0, months)
    return 0

def calculate_work_experience(start_date):
    """Izračunaj radno iskustvo u godinama, mjesecima i danima"""
    start = parse_date(start_date)
    if not start:
        return "N/A"
    
    today = datetime.now()
    
    years = today.year - start.year
    months = today.month - start.month
    days = today.day - start.day
    
    if days < 0:
        months -= 1
        # Get days in previous month
        prev_month = today.month - 1 if today.month > 1 else 12
        prev_year = today.year if today.month > 1 else today.year - 1
        if prev_month in [1, 3, 5, 7, 8, 10, 12]:
            days_in_prev = 31
        elif prev_month in [4, 6, 9, 11]:
            days_in_prev = 30
        else:
            days_in_prev = 29 if (prev_year % 4 == 0 and (prev_year % 100 != 0 or prev_year % 400 == 0)) else 28
        days += days_in_prev
    
    if months < 0:
        years -= 1
        months += 12
    
    if years < 0:
        return "N/A"
    
    return f"{years} god. {months} mj. {days} d."

# ============== FUNKCIJA ZA ZATVARANJE OTVORENIH EXCEL DATOTEKA ==============

def close_open_excel_files():
    """Check if TablicaCertifikata or Copy of TablicaCertifikata are open and close them."""
    try:
        import win32com.client as win32
        import pythoncom
        
        pythoncom.CoInitialize()
        
        files_to_close = [
            "TablicaCertifikata.xlsx",
            "Copy of TablicaCertifikata.xlsx"
        ]
        
        try:
            # Try to connect to running Excel instance
            excel = win32.GetObject(Class="Excel.Application")
            
            if excel is not None:
                print("[INFO] Pronađena pokrenuta Excel instanca. Provjeravam otvorene datoteke...")
                
                # Get list of open workbooks
                workbooks_to_close = []
                for wb in excel.Workbooks:
                    if wb.Name in files_to_close:
                        workbooks_to_close.append(wb)
                        print(f"[INFO] Pronađena otvorena datoteka: {wb.Name}")
                
                # Close the workbooks
                for wb in workbooks_to_close:
                    try:
                        print(f"[INFO] Zatvaram: {wb.Name}")
                        wb.Close(SaveChanges=True)
                        print(f"[USPJEH] Zatvoreno: {wb.Name}")
                    except Exception as e:
                        print(f"[UPOZORENJE] Nije moguće zatvoriti {wb.Name}: {e}")
                
                # If no more workbooks are open, quit Excel
                if excel.Workbooks.Count == 0:
                    print("[INFO] Nema više otvorenih radnih knjižica. Zatvaram Excel...")
                    excel.Quit()
                    
        except Exception as e:
            # No running Excel instance found - that's OK
            print("[INFO] Nema pokrenute Excel instance.")
            
        pythoncom.CoUninitialize()
        
    except ImportError:
        print("[UPOZORENJE] pywin32 nije instaliran - preskačem provjeru otvorenih Excel datoteka")
    except Exception as e:
        print(f"[UPOZORENJE] Greška pri provjeri otvorenih Excel datoteka: {e}")


# ============== FUNKCIJA ZA AŽURIRANJE EXCEL LINKOVA ==============

def find_excel_file(folder_path, primary_name, extension):
    """Search for the Excel file with primary name or 'Copy of' prefix."""
    candidates = [
        f"{primary_name}{extension}",
        f"Copy of {primary_name}{extension}",
    ]

    for filename in candidates:
        full_path = os.path.join(folder_path, filename)
        if os.path.isfile(full_path):
            print(f"[INFO] Pronađeno: {filename}")
            return full_path

    return None


def update_external_links(file_path, visible=False):
    """Open the Excel file, update external links, save, and close."""
    if not WIN32COM_AVAILABLE:
        print("[UPOZORENJE] win32com nije dostupan - preskačem ažuriranje Excel linkova")
        return False
    
    excel = None
    wb = None

    try:
        # Initialize COM
        pythoncom.CoInitialize()

        # Start Excel application
        print(f"[INFO] Otvaram Excel...")
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = visible
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False

        # Open the workbook - UpdateLinks=3 updates external links
        print(f"[INFO] Otvaram radnu knjižicu: {file_path}")
        wb = excel.Workbooks.Open(
            file_path,
            UpdateLinks=3,    # 3 = update external links
            ReadOnly=False,
        )

        # Give Excel a moment to process
        time.sleep(1)

        # Check for external links
        links = wb.LinkSources(1)  # 1 = xlExcelLinks

        if links is not None:
            link_count = len(links)
            print(f"[INFO] Pronađeno {link_count} vanjskih linkova. Ažuriram...")

            for i, link in enumerate(links, 1):
                print(f"[INFO] Ažuriram link {i}/{link_count}: {link}")
                try:
                    wb.UpdateLink(Name=link, Type=1)  # 1 = xlExcelLinks
                except Exception as e:
                    print(f"[UPOZORENJE] Nije moguće ažurirati link '{link}': {e}")

            # Wait for updates to finish
            time.sleep(0)
            print("[INFO] Svi linkovi su ažurirani.")
        else:
            print("[INFO] Nema vanjskih linkova u radnoj knjižici.")

        # Refresh all data connections as well
        try:
            wb.RefreshAll()
            time.sleep(0)
            print("[INFO] Osvježene sve podatkovne veze.")
        except Exception:
            pass

        # Save the workbook
        print("[INFO] Spremam radnu knjižicu...")
        wb.Save()

        # Close workbook
        print("[INFO] Zatvaram radnu knjižicu...")
        wb.Close(SaveChanges=False)
        wb = None

        # Quit Excel
        excel.Quit()
        excel = None

        print("[USPJEH] Vanjski linkovi su ažurirani i datoteka je spremljena.")
        return True

    except Exception as e:
        print(f"[GREŠKA] Dogodila se greška: {e}")
        return False

    finally:
        # Clean up COM objects
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass

        # Release COM
        try:
            pythoncom.CoUninitialize()
        except:
            pass


def update_excel_files_before_start():
    """Update Excel files in certifikati folder before starting the app."""
    # First, close any open Excel files
    print("[INFO] Provjeravam jesu li Excel datoteke otvorene...")
    close_open_excel_files()
    
    base_path = os.path.dirname(os.path.abspath(__file__))
    folder_name = "certifikati"
    primary_name = "TablicaCertifikata"
    extension = ".xlsx"

    folder_path = os.path.join(base_path, folder_name)

    # Verify folder exists
    if not os.path.isdir(folder_path):
        print(f"[INFO] Mapa '{folder_name}' nije pronađena - preskačem ažuriranje Excel datoteka.")
        return

    print(f"[INFO] Tražim Excel datoteke u mapi '{folder_name}'...")

    # Find the file
    file_path = find_excel_file(folder_path, primary_name, extension)

    if file_path is None:
        print(f"[INFO] Nije pronađena datoteka '{primary_name}{extension}' ili "
              f"'Copy of {primary_name}{extension}' - preskačem ažuriranje.")
        return

    # Update external links
    update_external_links(file_path)


# ============== GLAVNA APLIKACIJA ==============
class EmployeeManagementApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Interna Kadrovska Evidencija")
        self.root.geometry("1400x1000")
        self.root.configure(bg=COLORS['bg_dark'])
        
        # Učitaj podatke
        self.data = load_data()
        
        # Ne dodaj uzorak podataka - počni s praznom bazom
        
        # Postavi stil
        self.setup_styles()
        
        # Prikaži glavnu stranicu
        self.show_main_page()
    
    def setup_styles(self):
        """Postavi stilove za widgete"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # Treeview stil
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
        
        # Notebook stil
        style.configure("TNotebook",
                       background=COLORS['bg_dark'],
                       borderwidth=0)
        style.configure("TNotebook.Tab",
                       background=COLORS['bg_light'],
                       foreground=COLORS['text_secondary'],
                       padding=[15, 8],
                       font=('Segoe UI', 10))
        style.map("TNotebook.Tab",
                 background=[('selected', COLORS['bg_card'])],
                 foreground=[('selected', COLORS['accent_cyan'])])
    
    def clear_window(self):
        """Očisti sve widgete iz prozora"""
        for widget in self.root.winfo_children():
            widget.destroy()
    
    def create_button(self, parent, text, command, style="primary", width=None):
        """Kreiraj stiliziran gumb"""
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
        
        def on_enter(e):
            btn.configure(bg=COLORS['bg_light'])
        def on_leave(e):
            btn.configure(bg=bg)
        
        btn.bind('<Enter>', on_enter)
        btn.bind('<Leave>', on_leave)
        
        return btn
    
    def create_entry(self, parent, width=30):
        """Kreiraj stilizirano polje za unos"""
        entry = tk.Entry(parent,
                        bg=COLORS['bg_light'],
                        fg=COLORS['text_primary'],
                        insertbackground=COLORS['accent_cyan'],
                        font=('Segoe UI', 11),
                        relief='flat',
                        width=width)
        return entry
    
    def create_label(self, parent, text, size=11, bold=False, color=None):
        """Kreiraj stiliziranu oznaku"""
        font_weight = 'bold' if bold else 'normal'
        label = tk.Label(parent, text=text,
                        bg=COLORS['bg_dark'],
                        fg=color or COLORS['text_primary'],
                        font=('Segoe UI', size, font_weight))
        return label
    
    def create_date_entry(self, parent, width=15):
        """Kreiraj polje za unos datuma s kalendarom"""
        frame = tk.Frame(parent, bg=COLORS['bg_dark'])
        
        entry = self.create_entry(frame, width=width)
        entry.pack(side='left')
        
        def show_calendar():
            self.show_calendar_dialog(entry)
        
        cal_btn = tk.Button(frame, text="📅", command=show_calendar,
                           bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                           font=('Segoe UI', 10), relief='flat', cursor='hand2')
        cal_btn.pack(side='left', padx=(5, 0))
        
        return frame, entry
    
    def show_calendar_dialog(self, entry_widget):
        """Prikaži kalendar za odabir datuma"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Odaberi datum")
        dialog.geometry("340x400")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Dohvati trenutni datum iz polja ili koristi današnji
        current_date = datetime.now()
        if entry_widget.get():
            parsed = parse_date(entry_widget.get())
            if parsed:
                current_date = parsed
        
        selected_year = tk.IntVar(value=current_date.year)
        selected_month = tk.IntVar(value=current_date.month)
        selected_day = tk.IntVar(value=current_date.day)
        
        months = ['Siječanj', 'Veljača', 'Ožujak', 'Travanj', 'Svibanj', 'Lipanj',
                 'Srpanj', 'Kolovoz', 'Rujan', 'Listopad', 'Studeni', 'Prosinac']
        
        # Navigacija godine - IZNAD MJESECA, centrirano, bez labele
        year_frame = tk.Frame(dialog, bg=COLORS['bg_dark'])
        year_frame.pack(pady=(15, 5))
        
        tk.Button(year_frame, text="◀◀", command=lambda: change_year(-10),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                 font=('Segoe UI', 10), relief='flat').pack(side='left', padx=3)
        
        tk.Button(year_frame, text="◀", command=lambda: change_year(-1),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                 font=('Segoe UI', 10), relief='flat').pack(side='left', padx=3)
        
        year_label = tk.Label(year_frame, text=str(selected_year.get()),
                             bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                             font=('Segoe UI', 16, 'bold'), width=6)
        year_label.pack(side='left', padx=15)
        
        tk.Button(year_frame, text="▶", command=lambda: change_year(1),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                 font=('Segoe UI', 10), relief='flat').pack(side='left', padx=3)
        
        tk.Button(year_frame, text="▶▶", command=lambda: change_year(10),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                 font=('Segoe UI', 10), relief='flat').pack(side='left', padx=3)
        
        def change_year(delta):
            selected_year.set(selected_year.get() + delta)
            year_label.configure(text=str(selected_year.get()))
            month_label.configure(text=months[selected_month.get()-1])
            update_calendar()
        
        # Navigacija mjeseca - ISPOD GODINE, centrirano, bez labele
        month_nav_frame = tk.Frame(dialog, bg=COLORS['bg_dark'])
        month_nav_frame.pack(pady=5)
        
        tk.Button(month_nav_frame, text="◀", command=lambda: change_month(-1),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                 font=('Segoe UI', 12), relief='flat').pack(side='left', padx=5)
        
        month_label = tk.Label(month_nav_frame, text=months[selected_month.get()-1],
                              bg=COLORS['bg_dark'], fg=COLORS['accent_green'],
                              font=('Segoe UI', 14, 'bold'), width=12)
        month_label.pack(side='left', padx=15)
        
        tk.Button(month_nav_frame, text="▶", command=lambda: change_month(1),
                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                 font=('Segoe UI', 12), relief='flat').pack(side='left', padx=5)
        
        # Dani u tjednu - fiksna širina za simetrično poravnanje
        days_frame = tk.Frame(dialog, bg=COLORS['bg_dark'])
        days_frame.pack(pady=10)
        
        day_names = ['Pon', 'Uto', 'Sri', 'Čet', 'Pet', 'Sub', 'Ned']
        for day in day_names:
            lbl = tk.Label(days_frame, text=day, bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold'),
                    width=4, anchor='center')
            lbl.pack(side='left', padx=4)
        
        # Kalendar - simetrično centrirano
        cal_frame = tk.Frame(dialog, bg=COLORS['bg_dark'])
        cal_frame.pack(pady=5)
        
        def change_month(delta):
            new_month = selected_month.get() + delta
            if new_month < 1:
                new_month = 12
                selected_year.set(selected_year.get() - 1)
                year_label.configure(text=str(selected_year.get()))
            elif new_month > 12:
                new_month = 1
                selected_year.set(selected_year.get() + 1)
                year_label.configure(text=str(selected_year.get()))
            selected_month.set(new_month)
            month_label.configure(text=months[new_month-1])
            update_calendar()
        
        def select_day(day):
            selected_day.set(day)
            date_str = f"{day:02d}.{selected_month.get():02d}.{selected_year.get()}"
            entry_widget.delete(0, tk.END)
            entry_widget.insert(0, date_str)
            dialog.destroy()
        
        def update_calendar():
            for widget in cal_frame.winfo_children():
                widget.destroy()
            
            import calendar as cal_module
            cal = cal_module.monthcalendar(selected_year.get(), selected_month.get())
            
            # Dohvati praznike za odabranu godinu
            year = selected_year.get()
            holidays = set()
            for h in get_croatian_holidays(year):
                holidays.add((h.month, h.day))
            
            for week in cal:
                week_frame = tk.Frame(cal_frame, bg=COLORS['bg_dark'])
                week_frame.pack()
                
                for day_index, day in enumerate(week):
                    if day == 0:
                        lbl = tk.Label(week_frame, text="", bg=COLORS['bg_dark'],
                                width=4, height=2, font=('Segoe UI', 10))
                        lbl.pack(side='left', padx=4)
                    else:
                        is_today = (day == datetime.now().day and 
                                   selected_month.get() == datetime.now().month and
                                   selected_year.get() == datetime.now().year)
                        
                        # Provjeri je li vikend (5=subota, 6=nedjelja)
                        is_weekend = day_index >= 5
                        
                        # Provjeri je li praznik
                        is_holiday = (selected_month.get(), day) in holidays
                        
                        # Odaberi boju
                        if is_today:
                            bg_color = COLORS['accent_cyan']
                            fg_color = COLORS['bg_dark']
                        elif is_weekend or is_holiday:
                            bg_color = COLORS['accent_red']
                            fg_color = COLORS['text_primary']
                        else:
                            bg_color = COLORS['bg_light']
                            fg_color = COLORS['text_primary']
                        
                        btn = tk.Button(week_frame, text=str(day),
                                       command=lambda d=day: select_day(d),
                                       bg=bg_color, fg=fg_color,
                                       font=('Segoe UI', 10), relief='flat',
                                       width=4, height=1, cursor='hand2')
                        btn.pack(side='left', padx=4, pady=1)
        
        update_calendar()
        
        # Gumb Danas
        tk.Button(dialog, text="Danas", command=lambda: select_day(datetime.now().day),
                 bg=COLORS['accent_green'], fg=COLORS['bg_dark'],
                 font=('Segoe UI', 10, 'bold'), relief='flat',
                 cursor='hand2').pack(pady=10)
    
    # ============== GLAVNA STRANICA ==============
    def show_main_page(self):
        """Prikaži glavnu stranicu"""
        self.clear_window()
        
        # Glavni kontejner
        main_frame = tk.Frame(self.root, bg=COLORS['bg_dark'])
        main_frame.pack(fill='both', expand=True)
        
        # Centralni sadržaj
        center_frame = tk.Frame(main_frame, bg=COLORS['bg_dark'])
        center_frame.place(relx=0.5, rely=0.5, anchor='center')
        
        # Logo - 2x bigger (max 800px) - učitava iz mape "ostalo"
        logo_loaded = False
        if PIL_AVAILABLE:
            # Traži logo u mapi ostalo
            logo_files = [
                os.path.join(OSTALO_FOLDER, '__Cyber Security.jpg'),
                os.path.join(OSTALO_FOLDER, 'Cyber Security.jpg'),
                os.path.join(OSTALO_FOLDER, 'logo.jpg'),
                os.path.join(OSTALO_FOLDER, 'logo.png'),
                os.path.join(OSTALO_FOLDER, 'cyber_security.jpg'),
                # Fallback na root folder
                '__Cyber Security.jpg',
                'Cyber Security.jpg',
                'logo.jpg',
                'logo.png',
            ]
            for logo_file in logo_files:
                if os.path.exists(logo_file):
                    try:
                        img = Image.open(logo_file)
                        # Sačuvaj originalni omjer, max širina 800px (2x bigger)
                        max_width = 800
                        ratio = max_width / img.width
                        new_height = int(img.height * ratio)
                        img = img.resize((max_width, new_height), Image.Resampling.LANCZOS)
                        self.logo_image = ImageTk.PhotoImage(img)
                        logo_label = tk.Label(center_frame, image=self.logo_image, bg=COLORS['bg_dark'])
                        logo_label.pack(pady=(0, 30))
                        logo_loaded = True
                        break
                    except Exception as e:
                        print(f"Greška pri učitavanju loga: {e}")
        
        if not logo_loaded:
            # Fallback tekstualni logo
            logo_frame = tk.Frame(center_frame, bg=COLORS['bg_dark'])
            logo_frame.pack(pady=(0, 30))
            
            shield = tk.Label(logo_frame, text="🛡️", font=('Segoe UI', 72), 
                             bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'])
            shield.pack()
            
            tk.Label(logo_frame, text="CYBER SECURITY", 
                    font=('Segoe UI', 24, 'bold'),
                    bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack()
        
        # Naslov - same color as subtitle (accent_cyan)
        title = tk.Label(center_frame, text="INTERNA KADROVSKA EVIDENCIJA",
                        font=('Segoe UI', 28, 'bold'),
                        bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'])
        title.pack(pady=(0, 10))
        
        subtitle = tk.Label(center_frame, text="Sustav za upravljanje zaposlenicima",
                           font=('Segoe UI', 14),
                           bg=COLORS['bg_dark'], fg=COLORS['text_secondary'])
        subtitle.pack(pady=(0, 40))
        
        # Gumbi - svi iste boje (success - zelena), veličine i poravnanja
        buttons_frame = tk.Frame(center_frame, bg=COLORS['bg_dark'])
        buttons_frame.pack()
        
        # Fiksna širina za sve gumbe
        btn_width = 35
        
        btn1 = self.create_button(buttons_frame, "👥  Upravljanje zaposlenicima", 
                                 self.show_employee_management, "success", width=btn_width)
        btn1.pack(pady=10)
        
        btn2 = self.create_button(buttons_frame, "🏖  Evidencija godišnjih odmora", 
                                 self.show_vacation_list, "success", width=btn_width)
        btn2.pack(pady=10)
        
        btn3 = self.create_button(buttons_frame, "📊  Pregled svih zaposlenika", 
                                 self.show_employee_overview, "success", width=btn_width)
        btn3.pack(pady=10)
        
        # Exit button
        exit_btn = self.create_button(buttons_frame, "🚪  Izlaz", 
                                     self.exit_application, "danger", width=btn_width)
        exit_btn.pack(pady=(30, 10))
        
        # Footer - updated to 2026 Cyber Security d.o.o.
        footer = tk.Label(self.root, text="© 2026 Cyber Security d.o.o.",
                         font=('Segoe UI', 10),
                         bg=COLORS['bg_dark'], fg=COLORS['text_muted'])
        footer.pack(side='bottom', pady=20)
    
    def exit_application(self):
        """Zatvori aplikaciju"""
        if messagebox.askyesno("Izlaz", "Jeste li sigurni da želite izaći iz aplikacije?"):
            self.root.quit()
            self.root.destroy()
    
    # ============== UPRAVLJANJE ZAPOSLENICIMA ==============
    def show_employee_management(self):
        """Prikaži stranicu za upravljanje zaposlenicima"""
        self.clear_window()
        
        # Zaglavlje
        header = tk.Frame(self.root, bg=COLORS['bg_medium'], height=60)
        header.pack(fill='x')
        header.pack_propagate(False)
        
        back_btn = tk.Button(header, text="← Natrag", command=self.show_main_page,
                            bg=COLORS['bg_medium'], fg=COLORS['accent_cyan'],
                            font=('Segoe UI', 11), relief='flat', cursor='hand2')
        back_btn.pack(side='left', padx=20, pady=15)
        
        title = tk.Label(header, text="👥 Upravljanje zaposlenicima",
                        font=('Segoe UI', 16, 'bold'),
                        bg=COLORS['bg_medium'], fg=COLORS['text_primary'])
        title.pack(side='left', padx=20, pady=15)
        
        # Glavni sadržaj
        content = tk.Frame(self.root, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=20)
        
        # Lijeva strana - lista zaposlenika
        left_frame = tk.Frame(content, bg=COLORS['bg_card'], width=350)
        left_frame.pack(side='left', fill='y', padx=(0, 20))
        left_frame.pack_propagate(False)
        
        # Pretraživanje
        search_frame = tk.Frame(left_frame, bg=COLORS['bg_card'])
        search_frame.pack(fill='x', padx=15, pady=15)
        
        tk.Label(search_frame, text="🔍", bg=COLORS['bg_card'], 
                fg=COLORS['text_secondary'], font=('Segoe UI', 12)).pack(side='left')
        
        self.search_var = tk.StringVar()
        self.search_var.trace('w', self.filter_employees)
        search_entry = tk.Entry(search_frame, textvariable=self.search_var,
                               bg=COLORS['bg_light'], fg=COLORS['text_primary'],
                               font=('Segoe UI', 11), relief='flat', width=25,
                               insertbackground=COLORS['accent_cyan'])
        search_entry.pack(side='left', padx=10, ipady=5)
        
        # Lista zaposlenika - blue highlight, no underline
        self.employee_listbox = tk.Listbox(left_frame,
                                          bg=COLORS['bg_card'],
                                          fg=COLORS['text_primary'],
                                          font=('Segoe UI', 11),
                                          relief='flat',
                                          selectmode='single',
                                          selectbackground=COLORS['accent_cyan'],
                                          selectforeground=COLORS['bg_dark'],
                                          highlightthickness=0,
                                          activestyle='none')
        self.employee_listbox.pack(fill='both', expand=True, padx=15)
        self.employee_listbox.bind('<<ListboxSelect>>', self.on_employee_select)
        
        # Bind mouse scroll
        self.employee_listbox.bind('<MouseWheel>', lambda e: self.employee_listbox.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        # Gumbi
        btn_frame = tk.Frame(left_frame, bg=COLORS['bg_card'])
        btn_frame.pack(fill='x', padx=15, pady=15)
        
        add_btn = self.create_button(btn_frame, "+ Dodaj", self.add_employee, "success")
        add_btn.pack(side='left', padx=(0, 10))
        
        del_btn = self.create_button(btn_frame, "🗑️ Obriši", self.delete_employee, "danger")
        del_btn.pack(side='left')
        
        # Desna strana - detalji zaposlenika
        self.detail_frame = tk.Frame(content, bg=COLORS['bg_card'])
        self.detail_frame.pack(side='left', fill='both', expand=True)
        
        # Placeholder
        self.show_employee_placeholder()
        
        # Popuni listu
        self.refresh_employee_list()
    
    def show_employee_placeholder(self):
        """Prikaži placeholder kada nije odabran zaposlenik"""
        for widget in self.detail_frame.winfo_children():
            widget.destroy()
        
        placeholder = tk.Label(self.detail_frame, 
                              text="👈 Odaberite zaposlenika iz liste",
                              font=('Segoe UI', 14),
                              bg=COLORS['bg_card'], fg=COLORS['text_secondary'])
        placeholder.place(relx=0.5, rely=0.5, anchor='center')
    
    def refresh_employee_list(self):
        """Osvježi listu zaposlenika"""
        self.employee_listbox.delete(0, tk.END)
        search_term = self.search_var.get().lower() if hasattr(self, 'search_var') else ""
        
        for emp in self.data["employees"]:
            if search_term:
                if (search_term not in emp["name"].lower() and 
                    search_term not in emp.get("department", "").lower() and
                    search_term not in emp.get("email", "").lower()):
                    continue
            self.employee_listbox.insert(tk.END, f"  {emp['name']}")
    
    def filter_employees(self, *args):
        """Filtriraj zaposlenike prema pretrazi"""
        self.refresh_employee_list()
    
    def on_employee_select(self, event):
        """Kada je odabran zaposlenik"""
        selection = self.employee_listbox.curselection()
        if selection:
            index = selection[0]
            # Pronađi odgovarajućeg zaposlenika
            search_term = self.search_var.get().lower() if hasattr(self, 'search_var') else ""
            filtered_employees = []
            for emp in self.data["employees"]:
                if search_term:
                    if (search_term not in emp["name"].lower() and 
                        search_term not in emp.get("department", "").lower() and
                        search_term not in emp.get("email", "").lower()):
                        continue
                filtered_employees.append(emp)
            
            if index < len(filtered_employees):
                self.show_employee_details(filtered_employees[index])
    
    def show_employee_details(self, employee):
        """Prikaži detalje zaposlenika s tabovima"""
        for widget in self.detail_frame.winfo_children():
            widget.destroy()
        
        self.current_employee = employee
        
        # Zaglavlje
        header = tk.Frame(self.detail_frame, bg=COLORS['bg_card'])
        header.pack(fill='x', padx=20, pady=20)
        
        # Avatar
        avatar_colors = [COLORS['accent_cyan'], COLORS['accent_green'], 
                        COLORS['accent_purple'], COLORS['accent_orange']]
        avatar_color = avatar_colors[employee['id'] % len(avatar_colors)]
        initials = ''.join([n[0].upper() for n in employee['name'].split()[:2]])
        
        avatar = tk.Label(header, text=initials, font=('Segoe UI', 20, 'bold'),
                         bg=avatar_color, fg=COLORS['bg_dark'],
                         width=4, height=2)
        avatar.pack(side='left')
        
        info_frame = tk.Frame(header, bg=COLORS['bg_card'])
        info_frame.pack(side='left', padx=15)
        
        tk.Label(info_frame, text=employee['name'],
                font=('Segoe UI', 18, 'bold'),
                bg=COLORS['bg_card'], fg=COLORS['text_primary']).pack(anchor='w')
        
        tk.Label(info_frame, text=f"{employee.get('position', '')} • {employee.get('department', '')}",
                font=('Segoe UI', 11),
                bg=COLORS['bg_card'], fg=COLORS['text_secondary']).pack(anchor='w')
        
        # Tabovi
        notebook = ttk.Notebook(self.detail_frame)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Tab 1: Osnovni podaci
        tab1 = tk.Frame(notebook, bg=COLORS['bg_dark'])
        notebook.add(tab1, text="📋 Osnovni podaci")
        self.create_basic_info_tab(tab1, employee)
        
        # Tab 2: Certifikati (iz TablicaCertifikata.xlsx u mapi certifikati)
        tab2 = tk.Frame(notebook, bg=COLORS['bg_dark'])
        notebook.add(tab2, text="📜 Certifikati")
        self.create_certificates_tab(tab2, employee)
        
        # Tab 3: Projekti
        tab3 = tk.Frame(notebook, bg=COLORS['bg_dark'])
        notebook.add(tab3, text="📊 Projekti")
        self.create_projects_tab(tab3, employee)
        
        # Tab 4: Dokumenti
        tab4 = tk.Frame(notebook, bg=COLORS['bg_dark'])
        notebook.add(tab4, text="📄 Dokumenti")
        self.create_documents_tab(tab4, employee)
        
        # Tab 5: Oprema
        tab5 = tk.Frame(notebook, bg=COLORS['bg_dark'])
        notebook.add(tab5, text="💻 Oprema")
        self.create_equipment_tab(tab5, employee)
        
        # Tab 6: Bilješke
        tab6 = tk.Frame(notebook, bg=COLORS['bg_dark'])
        notebook.add(tab6, text="📝 Bilješke")
        self.create_notes_tab(tab6, employee)
    
    def create_basic_info_tab(self, parent, employee):
        """Kreiraj tab s osnovnim podacima"""
        canvas = tk.Canvas(parent, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Bind mouse scroll
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable_frame.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Gumb za uređivanje - EDIT BUTTON ALIGNED LEFT
        edit_btn_frame = tk.Frame(scrollable_frame, bg=COLORS['bg_dark'])
        edit_btn_frame.pack(fill='x', padx=20, pady=(10, 0))
        
        self.create_button(edit_btn_frame, "✏️ Uredi osnovne podatke", 
                          lambda e=employee: self.edit_basic_info(e), "primary").pack(side='left')
        
        # Osobni podaci - Mobitel umjesto Telefon i Telefon (poslovni)
        section1 = tk.LabelFrame(scrollable_frame, text=" 👤 Osobni podaci ",
                                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                                font=('Segoe UI', 12, 'bold'))
        section1.pack(fill='x', padx=20, pady=10)
        
        fields = [
            ("E-mail:", employee.get('email', '')),
            ("Mobitel:", employee.get('mobile', '')),
            ("Odjel:", employee.get('department', '')),
            ("Pozicija:", employee.get('position', '')),
            ("Datum početka rada:", format_date(employee.get('start_date', ''))),
        ]
        
        for label, value in fields:
            row = tk.Frame(section1, bg=COLORS['bg_dark'])
            row.pack(fill='x', padx=15, pady=5)
            tk.Label(row, text=label, width=20, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(row, text=value, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left')
        
        # Radno iskustvo
        section2 = tk.LabelFrame(scrollable_frame, text=" 📅 Radno iskustvo ",
                                bg=COLORS['bg_dark'], fg=COLORS['accent_green'],
                                font=('Segoe UI', 12, 'bold'))
        section2.pack(fill='x', padx=20, pady=10)
        
        # Radni staž u tvrtki - automatski izračunat
        company_exp = calculate_work_experience(employee.get('start_date', ''))
        
        # Parsiranje radnog staža (CS) za zbrajanje
        start = parse_date(employee.get('start_date', ''))
        cs_years, cs_months, cs_days = 0, 0, 0
        if start:
            today = datetime.now()
            cs_years = today.year - start.year
            cs_months = today.month - start.month
            cs_days = today.day - start.day
            if cs_days < 0:
                cs_months -= 1
                cs_days += 30
            if cs_months < 0:
                cs_years -= 1
                cs_months += 12
        
        # Izračunaj ukupni radni staž kao bez CS + CS
        total_years = employee.get('total_experience_years', 0) + cs_years
        total_months = employee.get('total_experience_months', 0) + cs_months
        total_days = employee.get('total_experience_days', 0) + cs_days
        # Normalizacija
        if total_days >= 30:
            total_months += total_days // 30
            total_days = total_days % 30
        if total_months >= 12:
            total_years += total_months // 12
            total_months = total_months % 12
        
        # Izračunaj radni staž (inf. sigurnost) kao bez CS + CS
        sec_years = employee.get('security_experience_years', 0) + cs_years
        sec_months = employee.get('security_experience_months', 0) + cs_months
        sec_days = employee.get('security_experience_days', 0) + cs_days
        # Normalizacija
        if sec_days >= 30:
            sec_months += sec_days // 30
            sec_days = sec_days % 30
        if sec_months >= 12:
            sec_years += sec_months // 12
            sec_months = sec_months % 12
        
        exp_fields = [
            ("Ukupni radni staž:", f"{total_years} god. {total_months} mj. {total_days} d."),
            ("Radni staž (CS):", company_exp),
            ("Radni staž (inf. sigurnost):", f"{sec_years} god. {sec_months} mj. {sec_days} d."),
        ]
        
        for label, value in exp_fields:
            row = tk.Frame(section2, bg=COLORS['bg_dark'])
            row.pack(fill='x', padx=15, pady=5)
            tk.Label(row, text=label, width=25, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(row, text=value, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left')
        
        # Kontakt za hitne slučajeve
        section3 = tk.LabelFrame(scrollable_frame, text=" 🚨 Kontakt za hitne slučajeve ",
                                bg=COLORS['bg_dark'], fg=COLORS['accent_red'],
                                font=('Segoe UI', 12, 'bold'))
        section3.pack(fill='x', padx=20, pady=10)
        
        emergency_fields = [
            ("Ime i prezime:", employee.get('emergency_contact', '')),
            ("Srodstvo:", employee.get('emergency_relation', '')),
            ("Telefon:", employee.get('emergency_phone', '')),
        ]
        
        for label, value in emergency_fields:
            row = tk.Frame(section3, bg=COLORS['bg_dark'])
            row.pack(fill='x', padx=15, pady=5)
            tk.Label(row, text=label, width=20, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(row, text=value, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left')
    
    def edit_basic_info(self, employee):
        """Uredi osnovne podatke zaposlenika"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Uredi osnovne podatke")
        dialog.geometry("450x880")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Canvas za scroll
        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        tk.Label(scrollable, text="✏️ Uredi osnovne podatke", 
                font=('Segoe UI', 16, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        
        form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        form.pack(fill='x', padx=30)
        
        entries = {}
        
        # Osobni podaci
        tk.Label(form, text="👤 Osobni podaci", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(10, 5))
        
        personal_fields = [
            ('name', 'Ime i prezime:', employee.get('name', '')),
            ('email', 'E-mail:', employee.get('email', '')),
            ('mobile', 'Mobitel:', employee.get('mobile', '')),
            ('department', 'Odjel:', employee.get('department', '')),
            ('position', 'Pozicija:', employee.get('position', '')),
        ]
        
        for key, label, value in personal_fields:
            tk.Label(form, text=label, bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(anchor='w')
            entries[key] = self.create_entry(form, width=45)
            entries[key].pack(fill='x', pady=(0, 5))
            entries[key].insert(0, value)
        
        # Datum početka
        tk.Label(form, text="Datum početka rada:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        start_frame, start_entry = self.create_date_entry(form)
        start_frame.pack(anchor='w', pady=(0, 10))
        start_entry.insert(0, employee.get('start_date', ''))
        entries['start_date'] = start_entry
        
        # Radno iskustvo
        tk.Label(form, text="📅 Radno iskustvo", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_green']).pack(anchor='w', pady=(15, 5))
        
        exp_fields = [
            ('total_experience', 'Ukupni radni staž (bez CS)', 
             employee.get('total_experience_years', 0),
             employee.get('total_experience_months', 0),
             employee.get('total_experience_days', 0)),
            ('security_experience', 'Radni staž (inf. sigurnost - bez CS)',
             employee.get('security_experience_years', 0),
             employee.get('security_experience_months', 0),
             employee.get('security_experience_days', 0)),
        ]
        
        for key, label, years, months, days in exp_fields:
            tk.Label(form, text=f"{label}:", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(anchor='w')
            exp_frame = tk.Frame(form, bg=COLORS['bg_dark'])
            exp_frame.pack(fill='x', pady=(0, 10))
            
            entries[f'{key}_years'] = self.create_entry(exp_frame, width=5)
            entries[f'{key}_years'].pack(side='left')
            entries[f'{key}_years'].insert(0, str(years))
            tk.Label(exp_frame, text="god.", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(side='left', padx=5)
            
            entries[f'{key}_months'] = self.create_entry(exp_frame, width=5)
            entries[f'{key}_months'].pack(side='left')
            entries[f'{key}_months'].insert(0, str(months))
            tk.Label(exp_frame, text="mj.", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(side='left', padx=5)
            
            entries[f'{key}_days'] = self.create_entry(exp_frame, width=5)
            entries[f'{key}_days'].pack(side='left')
            entries[f'{key}_days'].insert(0, str(days))
            tk.Label(exp_frame, text="d.", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(side='left', padx=5)
        
        # Kontakt za hitne slučajeve
        tk.Label(form, text="🚨 Kontakt za hitne slučajeve", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_red']).pack(anchor='w', pady=(15, 5))
        
        emergency_fields = [
            ('emergency_contact', 'Ime i prezime:', employee.get('emergency_contact', '')),
            ('emergency_relation', 'Srodstvo:', employee.get('emergency_relation', '')),
            ('emergency_phone', 'Telefon:', employee.get('emergency_phone', '')),
        ]
        
        for key, label, value in emergency_fields:
            tk.Label(form, text=label, bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(anchor='w')
            entries[key] = self.create_entry(form, width=45)
            entries[key].pack(fill='x', pady=(0, 5))
            entries[key].insert(0, value)
        
        def get_int(entry):
            try:
                return int(entry.get()) if entry.get() else 0
            except:
                return 0
        
        def save():
            employee['name'] = entries['name'].get()
            employee['email'] = entries['email'].get()
            employee['mobile'] = entries['mobile'].get()
            employee['department'] = entries['department'].get()
            employee['position'] = entries['position'].get()
            employee['start_date'] = entries['start_date'].get()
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
        
        btn_frame = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        btn_frame.pack(pady=20)
        
        self.create_button(btn_frame, "Spremi", save, "success").pack(side='left', padx=5)
        self.create_button(btn_frame, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)
    
    def create_certificates_tab(self, parent, employee):
        """Kreiraj tab s certifikatima - prikaži sheet iz TablicaCertifikata.xlsx ili Copy of TablicaCertifikata.xlsx"""
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=20)
        
        # Naslov
        tk.Label(content, text="📜 Popis certifikata",
                font=('Segoe UI', 14, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(0, 10))
        
        # Generiraj naziv sheeta za zaposlenika (npr. "G. Grgic")
        employee_name = employee.get('name', '')
        sheet_name = get_sheet_name_for_employee(employee_name)
        
        tk.Label(content, text=f"📋 Sheet: {sheet_name}",
                font=('Segoe UI', 11),
                bg=COLORS['bg_dark'], fg=COLORS['accent_green']).pack(anchor='w', pady=(0, 10))
        
        # Putanja do Excel datoteke TablicaCertifikata u mapi certifikati
        # Traži redom: TablicaCertifikata.xlsx, Copy of TablicaCertifikata.xlsx
        certificates_folder = "certifikati"
        excel_files = ["TablicaCertifikata.xlsx", "Copy of TablicaCertifikata.xlsx"]
        excel_path = None
        
        # Kreiraj mapu ako ne postoji
        if not os.path.exists(certificates_folder):
            os.makedirs(certificates_folder)
        
        # Pronađi prvu dostupnu datoteku
        for excel_file in excel_files:
            path = os.path.join(certificates_folder, excel_file)
            if os.path.exists(path):
                excel_path = path
                break
        
        if excel_path:
            tk.Label(content, text=f"📁 Datoteka: {excel_path}",
                    font=('Segoe UI', 10),
                    bg=COLORS['bg_dark'], fg=COLORS['accent_green']).pack(anchor='w', pady=(0, 10))
            
            try:
                import pandas as pd
                
                # Učitaj specifični sheet po imenu
                try:
                    df = pd.read_excel(excel_path, sheet_name=sheet_name)
                except ValueError as e:
                    # Sheet ne postoji
                    tk.Label(content, text=f"⚠️ Sheet '{sheet_name}' nije pronađen u datoteci.",
                            font=('Segoe UI', 11),
                            bg=COLORS['bg_dark'], fg=COLORS['accent_orange']).pack(pady=20)
                    
                    # Prikaži dostupne sheetove
                    xl = pd.ExcelFile(excel_path)
                    available_sheets = xl.sheet_names
                    tk.Label(content, text=f"Dostupni sheetovi: {', '.join(available_sheets)}",
                            font=('Segoe UI', 10),
                            bg=COLORS['bg_dark'], fg=COLORS['text_muted']).pack(pady=5)
                    return
                
                # Okvir za tablicu
                table_frame = tk.Frame(content, bg=COLORS['bg_dark'])
                table_frame.pack(fill='both', expand=True)
                
                # Kreiraj Treeview za prikaz Excel podataka
                columns = list(df.columns)
                tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=15)
                
                # Horizontalni scrollbar
                h_scroll = ttk.Scrollbar(table_frame, orient='horizontal', command=tree.xview)
                tree.configure(xscrollcommand=h_scroll.set)
                
                # Vertikalni scrollbar
                v_scroll = ttk.Scrollbar(table_frame, orient='vertical', command=tree.yview)
                tree.configure(yscrollcommand=v_scroll.set)
                
                # Postavi zaglavlja i širine stupaca
                for col in columns:
                    tree.heading(col, text=col)
                    max_width = max(len(str(col)) * 10, 100)
                    for _, row in df.iterrows():
                        cell_width = len(str(row[col])) * 8 if pd.notna(row[col]) else 0
                        max_width = max(max_width, cell_width)
                    tree.column(col, width=min(max_width, 250), anchor='w')
                
                # Find column with expiry date
                datum_col_idx = None
                for i, col in enumerate(df.columns):
                    col_lower = str(col).lower()
                    if 'istek' in col_lower or 'expir' in col_lower or 'valid' in col_lower:
                        datum_col_idx = i
                        break
                
                # If no specific column found, use second column as fallback
                if datum_col_idx is None and len(df.columns) > 1:
                    datum_col_idx = 1
                
                # Configure tag for expired certificates - TEXT COLOR instead of row
                tree.tag_configure('expired', foreground='#ff4757')
                tree.tag_configure('valid', foreground=COLORS['text_primary'])
                
                today = datetime.now().date()
                
                # Popuni tablicu podacima
                for idx, row in df.iterrows():
                    values = list(row)
                    
                    # Check if certificate is expired
                    row_tag = 'valid'
                    if datum_col_idx is not None:
                        try:
                            datum_val = row.iloc[datum_col_idx]
                            if pd.notna(datum_val):
                                cert_date = None
                                # Try to parse the date
                                if hasattr(datum_val, 'to_pydatetime'):
                                    cert_date = datum_val.to_pydatetime().date()
                                elif isinstance(datum_val, datetime):
                                    cert_date = datum_val.date()
                                elif hasattr(datum_val, 'date') and callable(datum_val.date):
                                    cert_date = datum_val.date()
                                else:
                                    # Try parsing string
                                    date_str = str(datum_val).strip()
                                    for fmt in ['%d.%m.%Y', '%Y-%m-%d', '%d/%m/%Y', '%d.%m.%Y.']:
                                        try:
                                            cert_date = datetime.strptime(date_str, fmt).date()
                                            break
                                        except:
                                            pass
                                
                                if cert_date and cert_date < today:
                                    row_tag = 'expired'
                        except Exception as e:
                            pass
                    
                    # Convert values to strings for display
                    display_values = [str(v) if pd.notna(v) else '' for v in values]
                    tree.insert('', 'end', values=display_values, tags=(row_tag,))
                
                tree.pack(side='left', fill='both', expand=True)
                v_scroll.pack(side='right', fill='y')
                h_scroll.pack(side='bottom', fill='x')
                
                # Bind mouse scroll
                tree.bind('<MouseWheel>', lambda e: tree.yview_scroll(int(-1*(e.delta/120)), "units"))
                
            except ImportError:
                tk.Label(content, text="⚠️ Potrebno instalirati pandas i openpyxl:\npip install pandas openpyxl",
                        font=('Segoe UI', 11),
                        bg=COLORS['bg_dark'], fg=COLORS['accent_orange'],
                        justify='center').pack(pady=20)
            except Exception as e:
                tk.Label(content, text=f"⚠️ Greška pri učitavanju Excel datoteke:\n{str(e)}",
                        font=('Segoe UI', 11),
                        bg=COLORS['bg_dark'], fg=COLORS['accent_red'],
                        justify='center').pack(pady=20)
        else:
            # Ako nema Excel datoteke
            placeholder = tk.Frame(content, bg=COLORS['bg_dark'])
            placeholder.pack(fill='both', expand=True)
            
            tk.Label(placeholder, text="📜",
                    font=('Segoe UI', 48),
                    bg=COLORS['bg_dark'], fg=COLORS['text_muted']).pack(pady=(50, 10))
            
            tk.Label(placeholder, text="TablicaCertifikata.xlsx nije pronađena",
                    font=('Segoe UI', 12),
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary']).pack(pady=5)
            
            tk.Label(placeholder, 
                    text=f"Stavite datoteku 'TablicaCertifikata.xlsx' u mapu 'certifikati'.\n\n" +
                         f"Sheet za ovog zaposlenika treba se zvati: '{sheet_name}'",
                    font=('Segoe UI', 10),
                    bg=COLORS['bg_dark'], fg=COLORS['text_muted'],
                    justify='center').pack(pady=10)
    
    # Certifikati se sada učitavaju iz TablicaCertifikata.xlsx u mapi certifikati
    
    def create_documents_tab(self, parent, employee):
        """Kreiraj tab s dokumentima - sklopive sekcije po vrsti"""
        canvas = tk.Canvas(parent, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Bind mouse scroll
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable_frame.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Gumbi za dodavanje
        btn_frame = tk.Frame(scrollable_frame, bg=COLORS['bg_dark'])
        btn_frame.pack(fill='x', padx=20, pady=10)
        
        self.create_button(btn_frame, "📁 Dodaj datoteku", 
                          lambda: self.add_document(employee, False), "success").pack(side='left', padx=5)
        self.create_button(btn_frame, "🔗 Dodaj SharePoint link", 
                          lambda: self.add_document(employee, True), "primary").pack(side='left', padx=5)
        
        # Vrste dokumenata
        doc_types = ['Životopis', 'Diploma', 'Certifikat', 'Ugovor', 'Izjava', 'Ostalo']
        
        self.doc_sections = {}
        
        for doc_type in doc_types:
            # Filtriraj dokumente ove vrste
            docs = [d for d in employee.get('documents', []) if d.get('type') == doc_type]
            
            # Kreiranje zaglavlja sekcije
            section_frame = tk.Frame(scrollable_frame, bg=COLORS['bg_dark'])
            section_frame.pack(fill='x', padx=20, pady=5)
            
            # Zaglavlje (klikabilno)
            header = tk.Frame(section_frame, bg=COLORS['bg_light'], cursor='hand2')
            header.pack(fill='x')
            
            expanded = tk.BooleanVar(value=False)  # Skupljeno po defaultu
            
            def toggle_section(content_frame, arrow_label, exp_var):
                if exp_var.get():
                    content_frame.pack_forget()
                    arrow_label.configure(text="▶")
                    exp_var.set(False)
                else:
                    content_frame.pack(fill='x', pady=5)
                    arrow_label.configure(text="▼")
                    exp_var.set(True)
            
            arrow = tk.Label(header, text="▶", bg=COLORS['bg_light'],
                           fg=COLORS['accent_cyan'], font=('Segoe UI', 12, 'bold'))
            arrow.pack(side='left', padx=10, pady=10)
            
            # Blue color for document categories
            type_label = tk.Label(header, text=f"{doc_type} ({len(docs)})",
                                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                                 font=('Segoe UI', 11, 'bold'))
            type_label.pack(side='left', pady=10)
            
            # Sadržaj sekcije
            content = tk.Frame(section_frame, bg=COLORS['bg_card'])
            
            # Bind click events
            for widget in [header, arrow, type_label]:
                widget.bind('<Button-1>', lambda e, c=content, a=arrow, ev=expanded: toggle_section(c, a, ev))
            
            # Dodaj dokumente
            if docs:
                for doc in docs:
                    doc_row = tk.Frame(content, bg=COLORS['bg_card'])
                    doc_row.pack(fill='x', padx=10, pady=5)
                    
                    icon = "🔗" if doc.get('is_sharepoint') else "📄"
                    tk.Label(doc_row, text=icon, bg=COLORS['bg_card'],
                            fg=COLORS['accent_cyan'], font=('Segoe UI', 12)).pack(side='left')
                    
                    tk.Label(doc_row, text=doc.get('name', 'Bez naziva'),
                            bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                            font=('Segoe UI', 10)).pack(side='left', padx=10)
                    
                    # Gumbi
                    tk.Button(doc_row, text="🗑️", 
                             command=lambda d=doc, e=employee: self.delete_document(d, e),
                             bg=COLORS['bg_light'], fg=COLORS['accent_red'],
                             font=('Segoe UI', 10), relief='flat', cursor='hand2').pack(side='right', padx=2)
                    
                    tk.Button(doc_row, text="⬇️", 
                             command=lambda d=doc: self.download_document(d),
                             bg=COLORS['bg_light'], fg=COLORS['accent_green'],
                             font=('Segoe UI', 10), relief='flat', cursor='hand2').pack(side='right', padx=2)
                    
                    tk.Button(doc_row, text="👁️", 
                             command=lambda d=doc: self.preview_document(d),
                             bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                             font=('Segoe UI', 10), relief='flat', cursor='hand2').pack(side='right', padx=2)
            else:
                tk.Label(content, text="Nema dokumenata", 
                        bg=COLORS['bg_card'], fg=COLORS['text_muted'],
                        font=('Segoe UI', 10, 'italic')).pack(pady=10)
    
    def add_document(self, employee, is_sharepoint=False):
        """Dodaj novi dokument - omogućava odabir više datoteka"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Dodaj SharePoint link" if is_sharepoint else "Dodaj datoteke")
        dialog.geometry("390x450")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Canvas za scroll
        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        tk.Label(scrollable, text="🔗 Dodaj SharePoint link" if is_sharepoint else "📁 Dodaj datoteke",
                font=('Segoe UI', 16, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        
        form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        form.pack(fill='x', padx=30)
        
        # Vrsta dokumenta
        tk.Label(form, text="Vrsta dokumenta:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        
        doc_types = ['Životopis', 'Diploma', 'Certifikat', 'Ugovor', 'Izjava', 'Ostalo']
        type_var = tk.StringVar(value=doc_types[0])
        type_menu = ttk.Combobox(form, textvariable=type_var, values=doc_types, state='readonly')
        type_menu.pack(fill='x', pady=(0, 15))
        
        # Store selected files
        selected_files = []
        
        if is_sharepoint:
            # SharePoint URL
            tk.Label(form, text="SharePoint URL:", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(anchor='w')
            url_entry = self.create_entry(form, width=50)
            url_entry.pack(fill='x', pady=(0, 15))
        else:
            # Pretraživanje datoteka - omogućava višestruki odabir
            tk.Label(form, text="Datoteke (možete odabrati više):", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(anchor='w')
            
            file_frame = tk.Frame(form, bg=COLORS['bg_dark'])
            file_frame.pack(fill='x', pady=(0, 10))
            
            # Listbox za prikaz odabranih datoteka
            files_listbox = tk.Listbox(file_frame, height=5, bg=COLORS['bg_light'],
                                       fg=COLORS['text_primary'], font=('Segoe UI', 10),
                                       selectmode='single', relief='flat')
            files_listbox.pack(fill='x', pady=(0, 5))
            
            btn_row = tk.Frame(file_frame, bg=COLORS['bg_dark'])
            btn_row.pack(fill='x')
            
            def browse_files():
                """Pregledaj i odaberi više datoteka"""
                file_paths = filedialog.askopenfilenames(
                    title="Odaberite datoteke",
                    filetypes=[
                        ("Sve datoteke", "*.*"),
                        ("PDF datoteke", "*.pdf"),
                        ("Word dokumenti", "*.docx;*.doc"),
                        ("Slike", "*.jpg;*.jpeg;*.png;*.gif"),
                        ("Excel", "*.xlsx;*.xls")
                    ]
                )
                if file_paths:
                    # Get existing document names for this employee to check for duplicates
                    existing_doc_names = [d.get('name', '') for d in employee.get('documents', [])]
                    
                    for file_path in file_paths:
                        file_name = os.path.basename(file_path)
                        # Check if file is already in selected list
                        if file_path in selected_files:
                            continue
                        # Check if file with same name already exists in employee's documents
                        if file_name in existing_doc_names:
                            messagebox.showwarning("Duplikat", f"Dokument '{file_name}' već postoji za ovog zaposlenika!")
                            continue
                        # Check if file with same name is already selected
                        selected_names = [os.path.basename(f) for f in selected_files]
                        if file_name in selected_names:
                            messagebox.showwarning("Duplikat", f"Dokument '{file_name}' već je odabran!")
                            continue
                        
                        selected_files.append(file_path)
                        files_listbox.insert(tk.END, file_name)
            
            def remove_selected():
                """Ukloni odabranu datoteku iz liste"""
                selection = files_listbox.curselection()
                if selection:
                    index = selection[0]
                    files_listbox.delete(index)
                    selected_files.pop(index)
            
            self.create_button(btn_row, "📁 Pregledaj", browse_files, "secondary").pack(side='left', padx=(0, 10))
            self.create_button(btn_row, "🗑️ Ukloni", remove_selected, "danger").pack(side='left')
            
            # Info label
            tk.Label(form, text="💡 Možete odabrati više datoteka odjednom (Ctrl+klik)",
                    bg=COLORS['bg_dark'], fg=COLORS['text_muted'],
                    font=('Segoe UI', 9, 'italic')).pack(anchor='w', pady=(5, 0))
        
        def save():
            if 'documents' not in employee:
                employee['documents'] = []
            
            if is_sharepoint:
                # SharePoint link
                path = url_entry.get()
                if not path:
                    messagebox.showwarning("Upozorenje", "Unesite SharePoint URL!")
                    return
                
                doc_id = max([d.get('id', 0) for d in employee['documents']], default=0) + 1
                doc_name = path.split('/')[-1] if '/' in path else path
                employee['documents'].append({
                    'id': doc_id,
                    'name': doc_name,
                    'type': type_var.get(),
                    'path': path,
                    'is_sharepoint': True
                })
            else:
                # Lokalne datoteke - kopiraj sve odabrane
                if not selected_files:
                    messagebox.showwarning("Upozorenje", "Odaberite barem jednu datoteku!")
                    return
                
                employee_folder_name = employee['name'].replace('/', '-').replace('\\', '-')
                dest_folder = os.path.join(DOCUMENTS_FOLDER, employee_folder_name)
                if not os.path.exists(dest_folder):
                    os.makedirs(dest_folder)
                
                added_count = 0
                skipped_count = 0
                errors = []
                
                # Get existing document names
                existing_doc_names = [d.get('name', '') for d in employee.get('documents', [])]
                
                for file_path in selected_files:
                    try:
                        file_name = os.path.basename(file_path)
                        dest_path = os.path.join(dest_folder, file_name)
                        
                        # Check for duplicate
                        if file_name in existing_doc_names:
                            skipped_count += 1
                            continue
                        
                        doc_id = max([d.get('id', 0) for d in employee['documents']], default=0) + 1
                        
                        shutil.copy2(file_path, dest_path)
                        employee['documents'].append({
                            'id': doc_id,
                            'name': file_name,
                            'type': type_var.get(),
                            'path': dest_path,
                            'is_sharepoint': False
                        })
                        # Add to existing names to prevent duplicate adds in same batch
                        existing_doc_names.append(file_name)
                        added_count += 1
                    except Exception as e:
                        errors.append(f"{os.path.basename(file_path)}: {e}")
                
                if errors:
                    messagebox.showwarning("Upozorenje", 
                                          f"Dodano {added_count} datoteka.\n\nGreške:\n" + "\n".join(errors))
                elif skipped_count > 0:
                    messagebox.showinfo("Uspjeh", f"Dodano {added_count} datoteka.\nPreskočeno {skipped_count} duplikata.")
                elif added_count > 1:
                    messagebox.showinfo("Uspjeh", f"Uspješno dodano {added_count} datoteka!")
            
            save_data(self.data)
            dialog.destroy()
            self.show_employee_details(employee)
        
        btn_frame = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        btn_frame.pack(pady=20)
        
        self.create_button(btn_frame, "Spremi", save, "success").pack(side='left', padx=5)
        self.create_button(btn_frame, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)
    
    def preview_document(self, doc):
        """Pregledaj dokument"""
        path = doc.get('path', '')
        if doc.get('is_sharepoint'):
            webbrowser.open(path)
        else:
            if os.path.exists(path):
                if sys.platform == 'win32':
                    os.startfile(path)
                elif sys.platform == 'darwin':
                    subprocess.call(['open', path])
                else:
                    subprocess.call(['xdg-open', path])
            else:
                messagebox.showerror("Greška", "Datoteka ne postoji!")
    
    def download_document(self, doc):
        """Preuzmi dokument"""
        if doc.get('is_sharepoint'):
            webbrowser.open(doc.get('path', ''))
        else:
            source = doc.get('path', '')
            if os.path.exists(source):
                dest = filedialog.asksaveasfilename(
                    defaultextension=os.path.splitext(source)[1],
                    initialfile=doc.get('name', 'dokument')
                )
                if dest:
                    try:
                        shutil.copy2(source, dest)
                        messagebox.showinfo("Uspjeh", "Datoteka je preuzeta!")
                    except Exception as e:
                        messagebox.showerror("Greška", f"Greška pri preuzimanju: {e}")
            else:
                messagebox.showerror("Greška", "Datoteka ne postoji!")
    
    def delete_document(self, doc, employee):
        """Obriši dokument"""
        if messagebox.askyesno("Potvrda", f"Jeste li sigurni da želite obrisati '{doc.get('name')}'?"):
            employee['documents'] = [d for d in employee['documents'] if d['id'] != doc['id']]
            
            # Obriši fizičku datoteku ako nije SharePoint
            if not doc.get('is_sharepoint') and os.path.exists(doc.get('path', '')):
                try:
                    os.remove(doc['path'])
                except:
                    pass
            
            save_data(self.data)
            self.show_employee_details(employee)
    
    def create_projects_tab(self, parent, employee):
        """Kreiraj tab s projektima"""
        canvas = tk.Canvas(parent, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Bind mouse scroll
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable_frame.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Gumb za dodavanje
        btn_frame = tk.Frame(scrollable_frame, bg=COLORS['bg_dark'])
        btn_frame.pack(fill='x', padx=20, pady=(10, 10))
        
        self.create_button(btn_frame, "+ Dodaj projekt", 
                          lambda: self.add_project(employee), "success").pack(side='left', padx=(0, 10))
        self.create_button(btn_frame, "📄 Ispis projekata u TXT", 
                          lambda: self.export_projects_to_txt(employee), "primary").pack(side='left')
        
        # Lista projekata
        for project in employee.get('projects', []):
            proj_frame = tk.LabelFrame(scrollable_frame, 
                                      text=f" 📊 {project.get('name', 'Projekt')} ",
                                      bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                                      font=('Segoe UI', 11, 'bold'))
            proj_frame.pack(fill='x', padx=20, pady=5)
            
            # Trajanje u mjesecima
            duration = calculate_duration_months(project.get('start_date'), project.get('end_date'))
            
            info = tk.Frame(proj_frame, bg=COLORS['bg_dark'])
            info.pack(fill='x', padx=15, pady=10)
            
            # Opis projekta - TOP LEFT ALIGNED
            desc_row = tk.Frame(info, bg=COLORS['bg_dark'])
            desc_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(desc_row, text="Opis projekta:", anchor='nw',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left', anchor='n')
            tk.Label(desc_row, text=project.get('description', ''), anchor='nw', justify='left',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10), wraplength=400).pack(side='left', padx=(5, 0), anchor='n')
            
            # Uloga na projektu
            role_row = tk.Frame(info, bg=COLORS['bg_dark'])
            role_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(role_row, text="Uloga na projektu:", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(role_row, text=project.get('role', ''), anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['accent_purple'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left', padx=(5, 0))
            
            # Opis poslova - TOP LEFT ALIGNED
            opis_poslova_row = tk.Frame(info, bg=COLORS['bg_dark'])
            opis_poslova_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(opis_poslova_row, text="Opis poslova:", anchor='nw',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left', anchor='n')
            tk.Label(opis_poslova_row, text=project.get('opis_poslova', ''), anchor='nw', justify='left',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10), wraplength=400).pack(side='left', padx=(5, 0), anchor='n')
            
            # Početak i Završetak in one line
            dates_row = tk.Frame(info, bg=COLORS['bg_dark'])
            dates_row.pack(fill='x', pady=2)
            
            tk.Label(dates_row, text="Početak:", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(dates_row, text=format_date(project.get('start_date', '')), anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10)).pack(side='left', padx=(5, 20))
            
            tk.Label(dates_row, text="Završetak:", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(dates_row, text=format_date(project.get('end_date', '')), anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10)).pack(side='left', padx=(5, 0))
            
            # Trajanje in new line
            duration_row = tk.Frame(info, bg=COLORS['bg_dark'])
            duration_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(duration_row, text="Trajanje:", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(duration_row, text=f"{duration} mjeseci", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left', padx=(5, 0))
            
            # Vrijednost in new line in yellow
            value_row = tk.Frame(info, bg=COLORS['bg_dark'])
            value_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(value_row, text="Vrijednost:", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(value_row, text=f"{project.get('value', 0):,.2f} €", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['accent_yellow'],
                    font=('Segoe UI', 12, 'bold')).pack(side='left', padx=(5, 0))
            
            # Ostalo in new line
            ostalo_row = tk.Frame(info, bg=COLORS['bg_dark'])
            ostalo_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(ostalo_row, text="Ostalo:", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(ostalo_row, text=project.get('ostalo', ''), anchor='w', justify='left',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10), wraplength=400).pack(side='left', padx=(5, 0))
            
            # Kontakt za verifikaciju
            contact_frame = tk.LabelFrame(proj_frame, text=" 📞 Kontakt za verifikaciju ",
                                         bg=COLORS['bg_dark'], fg=COLORS['accent_green'],
                                         font=('Segoe UI', 10))
            contact_frame.pack(fill='x', padx=15, pady=(5, 10))
            
            contact_info = tk.Frame(contact_frame, bg=COLORS['bg_dark'])
            contact_info.pack(fill='x', padx=10, pady=10)
            
            contact_fields = [
                ("Ime:", project.get('contact_name', '')),
                ("E-mail:", project.get('contact_email', '')),
                ("Telefon:", project.get('contact_phone', '')),
            ]
            
            for label, value in contact_fields:
                row = tk.Frame(contact_info, bg=COLORS['bg_dark'])
                row.pack(fill='x', pady=2)
                tk.Label(row, text=label, width=10, anchor='w',
                        bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                        font=('Segoe UI', 10)).pack(side='left')
                tk.Label(row, text=value, anchor='w',
                        bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                        font=('Segoe UI', 10)).pack(side='left')
            
            # Gumbi za uređivanje i brisanje
            btn_row = tk.Frame(proj_frame, bg=COLORS['bg_dark'])
            btn_row.pack(fill='x', padx=15, pady=(0, 10))
            
            tk.Button(btn_row, text="✏️ Uredi", 
                     command=lambda p=project: self.edit_project(p, employee),
                     bg=COLORS['accent_cyan'], fg=COLORS['bg_dark'],
                     font=('Segoe UI', 9, 'bold'), relief='flat', cursor='hand2').pack(side='left', padx=2)
            
            tk.Button(btn_row, text="🗑️ Obriši", 
                     command=lambda p=project: self.delete_project(p, employee),
                     bg=COLORS['accent_red'], fg=COLORS['text_primary'],
                     font=('Segoe UI', 9, 'bold'), relief='flat', cursor='hand2').pack(side='left', padx=2)
    
    def export_projects_to_txt(self, employee):
        """Izvezi sve projekte zaposlenika u TXT datoteku"""
        if not employee.get('projects'):
            messagebox.showinfo("Info", "Zaposlenik nema projekata za izvoz.")
            return
        
        # Odaberi mjesto za spremanje
        filename = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
            initialfile=f"Projekti - {employee['name']}.txt"
        )
        
        if not filename:
            return
        
        try:
            with open(filename, 'w', encoding='utf-8') as f:
                f.write("=" * 70 + "\n")
                f.write(f"POPIS PROJEKATA - {employee['name'].upper()}\n")
                f.write("=" * 70 + "\n\n")
                f.write(f"Datum izvoza: {datetime.now().strftime('%d.%m.%Y %H:%M')}\n")
                f.write(f"Ukupan broj projekata: {len(employee['projects'])}\n")
                f.write("\n" + "-" * 70 + "\n\n")
                
                for i, project in enumerate(employee['projects'], 1):
                    duration = calculate_duration_months(
                        project.get('start_date'), 
                        project.get('end_date')
                    )
                    
                    f.write(f"PROJEKT {i}: {project.get('name', 'N/A')}\n")
                    f.write("-" * 40 + "\n")
                    f.write(f"Opis:               {project.get('description', 'N/A')}\n")
                    f.write(f"Uloga na projektu:  {project.get('role', 'N/A')}\n")
                    f.write(f"Datum početka:      {format_date(project.get('start_date', ''))}\n")
                    f.write(f"Datum završetka:    {format_date(project.get('end_date', ''))}\n")
                    f.write(f"Trajanje:           {duration} mjeseci\n")
                    f.write(f"Vrijednost:         {project.get('value', 0):,.2f} €\n")
                    f.write("\n")
                    f.write("Kontakt za verifikaciju:\n")
                    f.write(f"  Ime:      {project.get('contact_name', 'N/A')}\n")
                    f.write(f"  E-mail:   {project.get('contact_email', 'N/A')}\n")
                    f.write(f"  Telefon:  {project.get('contact_phone', 'N/A')}\n")
                    f.write("\n" + "-" * 70 + "\n\n")
                
                f.write("=" * 70 + "\n")
                f.write("KRAJ DOKUMENTA\n")
                f.write("=" * 70 + "\n")
            
            messagebox.showinfo("Uspjeh", f"Projekti su uspješno izvezeni u:\n{filename}")
            
            # Ponudi otvaranje datoteke
            if messagebox.askyesno("Otvori datoteku?", "Želite li otvoriti izvezenu datoteku?"):
                if sys.platform == 'win32':
                    os.startfile(filename)
                elif sys.platform == 'darwin':
                    subprocess.call(['open', filename])
                else:
                    subprocess.call(['xdg-open', filename])
                    
        except Exception as e:
            messagebox.showerror("Greška", f"Greška pri izvozu: {e}")
    
    def add_project(self, employee):
        """Dodaj novi projekt"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Dodaj projekt")
        dialog.geometry("640x920")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Canvas for scrolling
        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        tk.Label(scrollable, text="📊 Dodaj projekt", font=('Segoe UI', 16, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        
        form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        form.pack(fill='x', padx=30)
        
        # Naziv
        tk.Label(form, text="Naziv projekta:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        name_entry = self.create_entry(form, width=40)
        name_entry.pack(fill='x', pady=(0, 10))
        
        # Opis projekta - bigger box
        tk.Label(form, text="Opis projekta:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        desc_text = tk.Text(form, height=5, bg=COLORS['bg_light'],
                           fg=COLORS['text_primary'], font=('Segoe UI', 10),
                           relief='flat')
        desc_text.pack(fill='x', pady=(0, 10))
        
        # Uloga na projektu
        tk.Label(form, text="Uloga na projektu:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        role_entry = self.create_entry(form, width=40)
        role_entry.pack(fill='x', pady=(0, 10))
        
        # Opis poslova
        tk.Label(form, text="Opis poslova:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        opis_poslova_text = tk.Text(form, height=3, bg=COLORS['bg_light'],
                           fg=COLORS['text_primary'], font=('Segoe UI', 10),
                           relief='flat')
        opis_poslova_text.pack(fill='x', pady=(0, 10))
        
        # Datumi
        dates_frame = tk.Frame(form, bg=COLORS['bg_dark'])
        dates_frame.pack(fill='x', pady=(0, 10))
        
        tk.Label(dates_frame, text="Datum početka:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        start_frame, start_entry = self.create_date_entry(dates_frame)
        start_frame.pack(anchor='w', pady=(0, 10))
        
        tk.Label(dates_frame, text="Datum završetka:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        end_frame, end_entry = self.create_date_entry(dates_frame)
        end_frame.pack(anchor='w', pady=(0, 10))
        
        # Vrijednost - after dates
        tk.Label(form, text="Vrijednost (€):", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        value_entry = self.create_entry(form, width=20)
        value_entry.pack(anchor='w', pady=(0, 10))
        
        # Ostalo
        tk.Label(form, text="Ostalo:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        ostalo_text = tk.Text(form, height=3, bg=COLORS['bg_light'],
                           fg=COLORS['text_primary'], font=('Segoe UI', 10),
                           relief='flat')
        ostalo_text.pack(fill='x', pady=(0, 10))
        
        # Kontakt za verifikaciju
        tk.Label(form, text="Kontakt za verifikaciju:", bg=COLORS['bg_dark'],
                fg=COLORS['accent_green'], font=('Segoe UI', 11, 'bold')).pack(anchor='w', pady=(10, 5))
        
        tk.Label(form, text="Ime i prezime:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        contact_name = self.create_entry(form, width=40)
        contact_name.pack(fill='x', pady=(0, 5))
        
        tk.Label(form, text="E-mail:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        contact_email = self.create_entry(form, width=40)
        contact_email.pack(fill='x', pady=(0, 5))
        
        tk.Label(form, text="Telefon:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        contact_phone = self.create_entry(form, width=40)
        contact_phone.pack(fill='x', pady=(0, 10))
        
        def save():
            if not name_entry.get():
                messagebox.showwarning("Upozorenje", "Unesite naziv projekta!")
                return
            
            if 'projects' not in employee:
                employee['projects'] = []
            
            proj_id = max([p.get('id', 0) for p in employee['projects']], default=0) + 1
            
            try:
                value = float(value_entry.get().replace(',', '.')) if value_entry.get() else 0
            except:
                value = 0
            
            employee['projects'].append({
                'id': proj_id,
                'name': name_entry.get(),
                'description': desc_text.get('1.0', 'end-1c'),
                'role': role_entry.get(),
                'opis_poslova': opis_poslova_text.get('1.0', 'end-1c'),
                'value': value,
                'ostalo': ostalo_text.get('1.0', 'end-1c'),
                'start_date': start_entry.get(),
                'end_date': end_entry.get(),
                'contact_name': contact_name.get(),
                'contact_email': contact_email.get(),
                'contact_phone': contact_phone.get()
            })
            
            save_data(self.data)
            dialog.destroy()
            self.show_employee_details(employee)
        
        # Buttons at bottom
        btn_frame = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        btn_frame.pack(pady=20)
        
        self.create_button(btn_frame, "Spremi", save, "success").pack(side='left', padx=5)
        self.create_button(btn_frame, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)
    
    def edit_project(self, project, employee):
        """Uredi projekt"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Uredi projekt")
        dialog.geometry("640x920")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Canvas for scrolling
        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        tk.Label(scrollable, text="✏️ Uredi projekt", font=('Segoe UI', 16, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        
        form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        form.pack(fill='x', padx=30)
        
        # Naziv
        tk.Label(form, text="Naziv projekta:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        name_entry = self.create_entry(form, width=40)
        name_entry.pack(fill='x', pady=(0, 10))
        name_entry.insert(0, project.get('name', ''))
        
        # Opis projekta - bigger box
        tk.Label(form, text="Opis projekta:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        desc_text = tk.Text(form, height=5, bg=COLORS['bg_light'],
                           fg=COLORS['text_primary'], font=('Segoe UI', 10),
                           relief='flat')
        desc_text.pack(fill='x', pady=(0, 10))
        desc_text.insert('1.0', project.get('description', ''))
        
        # Uloga na projektu
        tk.Label(form, text="Uloga na projektu:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        role_entry = self.create_entry(form, width=40)
        role_entry.pack(fill='x', pady=(0, 10))
        role_entry.insert(0, project.get('role', ''))
        
        # Opis poslova
        tk.Label(form, text="Opis poslova:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        opis_poslova_text = tk.Text(form, height=3, bg=COLORS['bg_light'],
                           fg=COLORS['text_primary'], font=('Segoe UI', 10),
                           relief='flat')
        opis_poslova_text.pack(fill='x', pady=(0, 10))
        opis_poslova_text.insert('1.0', project.get('opis_poslova', ''))
        
        # Datumi
        dates_frame = tk.Frame(form, bg=COLORS['bg_dark'])
        dates_frame.pack(fill='x', pady=(0, 10))
        
        tk.Label(dates_frame, text="Datum početka:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        start_frame, start_entry = self.create_date_entry(dates_frame)
        start_frame.pack(anchor='w', pady=(0, 10))
        start_entry.insert(0, project.get('start_date', ''))
        
        tk.Label(dates_frame, text="Datum završetka:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        end_frame, end_entry = self.create_date_entry(dates_frame)
        end_frame.pack(anchor='w', pady=(0, 10))
        end_entry.insert(0, project.get('end_date', ''))
        
        # Vrijednost - after dates
        tk.Label(form, text="Vrijednost (€):", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        value_entry = self.create_entry(form, width=20)
        value_entry.pack(anchor='w', pady=(0, 10))
        value_entry.insert(0, str(project.get('value', 0)))
        
        # Ostalo
        tk.Label(form, text="Ostalo:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        ostalo_text = tk.Text(form, height=3, bg=COLORS['bg_light'],
                           fg=COLORS['text_primary'], font=('Segoe UI', 10),
                           relief='flat')
        ostalo_text.pack(fill='x', pady=(0, 10))
        ostalo_text.insert('1.0', project.get('ostalo', ''))
        
        # Kontakt za verifikaciju
        tk.Label(form, text="Kontakt za verifikaciju:", bg=COLORS['bg_dark'],
                fg=COLORS['accent_green'], font=('Segoe UI', 11, 'bold')).pack(anchor='w', pady=(10, 5))
        
        tk.Label(form, text="Ime i prezime:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        contact_name = self.create_entry(form, width=40)
        contact_name.pack(fill='x', pady=(0, 5))
        contact_name.insert(0, project.get('contact_name', ''))
        
        tk.Label(form, text="E-mail:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        contact_email = self.create_entry(form, width=40)
        contact_email.pack(fill='x', pady=(0, 5))
        contact_email.insert(0, project.get('contact_email', ''))
        
        tk.Label(form, text="Telefon:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        contact_phone = self.create_entry(form, width=40)
        contact_phone.pack(fill='x', pady=(0, 10))
        contact_phone.insert(0, project.get('contact_phone', ''))
        
        def save():
            if not name_entry.get():
                messagebox.showwarning("Upozorenje", "Unesite naziv projekta!")
                return
            
            try:
                value = float(value_entry.get().replace(',', '.')) if value_entry.get() else 0
            except:
                value = 0
            
            project['name'] = name_entry.get()
            project['description'] = desc_text.get('1.0', 'end-1c')
            project['role'] = role_entry.get()
            project['opis_poslova'] = opis_poslova_text.get('1.0', 'end-1c')
            project['value'] = value
            project['ostalo'] = ostalo_text.get('1.0', 'end-1c')
            project['start_date'] = start_entry.get()
            project['end_date'] = end_entry.get()
            project['contact_name'] = contact_name.get()
            project['contact_email'] = contact_email.get()
            project['contact_phone'] = contact_phone.get()
            
            save_data(self.data)
            dialog.destroy()
            self.show_employee_details(employee)
        
        # Buttons at bottom
        btn_frame = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        btn_frame.pack(pady=20)
        
        self.create_button(btn_frame, "Spremi", save, "success").pack(side='left', padx=5)
        self.create_button(btn_frame, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)
    
    def delete_project(self, project, employee):
        """Obriši projekt"""
        if messagebox.askyesno("Potvrda", f"Obrisati projekt '{project.get('name')}'?"):
            employee['projects'] = [p for p in employee['projects'] if p['id'] != project['id']]
            save_data(self.data)
            self.show_employee_details(employee)
    
    def create_equipment_tab(self, parent, employee):
        """Kreiraj tab s opremom"""
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)
        
        # Gumb za dodavanje
        btn_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        btn_frame.pack(fill='x', pady=(0, 10))
        
        self.create_button(btn_frame, "+ Dodaj opremu", 
                          lambda: self.add_equipment(employee), "success").pack(side='left')
        
        # Tablica opreme
        columns = ('Naziv', 'Serijski broj', 'Datum dodjele', 'Status', 'Napomene')
        tree = ttk.Treeview(content, columns=columns, show='headings', height=10)
        
        tree.heading('Naziv', text='Naziv')
        tree.heading('Serijski broj', text='Serijski broj')
        tree.heading('Datum dodjele', text='Datum dodjele')
        tree.heading('Status', text='Status')
        tree.heading('Napomene', text='Napomene')
        
        tree.column('Naziv', width=180)
        tree.column('Serijski broj', width=130)
        tree.column('Datum dodjele', width=110)
        tree.column('Status', width=100)
        tree.column('Napomene', width=180)
        
        for eq in employee.get('equipment', []):
            status = eq.get('status', 'Zaduženo')
            tag = 'active' if status == 'Zaduženo' else 'returned'
            tree.insert('', 'end', values=(
                eq.get('name', ''),
                eq.get('serial', ''),
                format_date(eq.get('date', '')),
                status,
                eq.get('notes', '')
            ), tags=(tag,))
        
        tree.tag_configure('active', foreground=COLORS['accent_green'])
        tree.tag_configure('returned', foreground=COLORS['accent_orange'])
        
        tree.pack(fill='both', expand=True)
        
        # Bind mouse scroll
        tree.bind('<MouseWheel>', lambda e: tree.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        # Gumb za brisanje
        def delete_selected():
            selection = tree.selection()
            if selection:
                item = tree.item(selection[0])
                eq_name = item['values'][0]
                if messagebox.askyesno("Potvrda", f"Obrisati opremu '{eq_name}'?"):
                    eq_serial = item['values'][1]
                    employee['equipment'] = [e for e in employee['equipment'] 
                                            if not (e.get('name') == eq_name and e.get('serial') == eq_serial)]
                    save_data(self.data)
                    self.show_employee_details(employee)
        
        self.create_button(content, "🗑️ Obriši odabrano", delete_selected, "danger").pack(pady=10)
    
    def add_equipment(self, employee):
        """Dodaj novu opremu"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Dodaj opremu")
        dialog.geometry("400x450")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Canvas za scroll
        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        tk.Label(scrollable, text="💻 Dodaj opremu", font=('Segoe UI', 16, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        
        form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        form.pack(fill='x', padx=30)
        
        # Naziv
        tk.Label(form, text="Naziv opreme:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        name_entry = self.create_entry(form, width=40)
        name_entry.pack(fill='x', pady=(0, 10))
        
        # Serijski broj
        tk.Label(form, text="Serijski broj:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        serial_entry = self.create_entry(form, width=40)
        serial_entry.pack(fill='x', pady=(0, 10))
        
        # Datum dodjele
        tk.Label(form, text="Datum dodjele:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        date_frame, date_entry = self.create_date_entry(form)
        date_frame.pack(anchor='w', pady=(0, 10))
        
        # Status
        tk.Label(form, text="Status:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        status_var = tk.StringVar(value="Zaduženo")
        status_options = ["Zaduženo", "Vraćeno"]
        status_menu = ttk.Combobox(form, textvariable=status_var, values=status_options, state='readonly')
        status_menu.pack(fill='x', pady=(0, 10))
        
        # Napomene
        tk.Label(form, text="Napomene:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        notes_entry = self.create_entry(form, width=40)
        notes_entry.pack(fill='x', pady=(0, 10))
        
        def save():
            if not name_entry.get():
                messagebox.showwarning("Upozorenje", "Unesite naziv opreme!")
                return
            
            if 'equipment' not in employee:
                employee['equipment'] = []
            
            eq_id = max([e.get('id', 0) for e in employee['equipment']], default=0) + 1
            employee['equipment'].append({
                'id': eq_id,
                'name': name_entry.get(),
                'serial': serial_entry.get(),
                'date': date_entry.get(),
                'status': status_var.get(),
                'notes': notes_entry.get()
            })
            
            save_data(self.data)
            dialog.destroy()
            self.show_employee_details(employee)
        
        # Buttons at bottom
        btn_frame = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        btn_frame.pack(pady=20)
        
        self.create_button(btn_frame, "Spremi", save, "success").pack(side='left', padx=5)
        self.create_button(btn_frame, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)
    
    def create_notes_tab(self, parent, employee):
        """Kreiraj tab s bilješkama"""
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)
        
        tk.Label(content, text="📝 Bilješke o zaposleniku", 
                font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(0, 10))
        
        # Tekstualno polje
        notes_text = tk.Text(content, bg=COLORS['bg_light'],
                            fg=COLORS['text_primary'],
                            font=('Segoe UI', 11),
                            relief='flat', wrap='word',
                            insertbackground=COLORS['accent_cyan'])
        notes_text.pack(fill='both', expand=True)
        notes_text.insert('1.0', employee.get('notes', ''))
        
        # Bind mouse scroll
        notes_text.bind('<MouseWheel>', lambda e: notes_text.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        def save_notes():
            employee['notes'] = notes_text.get('1.0', 'end-1c')
            save_data(self.data)
            messagebox.showinfo("Spremljeno", "Bilješke su spremljene!")
        
        self.create_button(content, "💾 Spremi bilješke", save_notes, "success").pack(pady=10)
    
    def add_employee(self):
        """Dodaj novog zaposlenika"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Dodaj zaposlenika")
        dialog.geometry("450x880")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Canvas za scroll
        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Bind mouse scroll
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        tk.Label(scrollable, text="👤 Dodaj novog zaposlenika", 
                font=('Segoe UI', 16, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        
        form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        form.pack(fill='x', padx=30)
        
        entries = {}
        
        # Osobni podaci
        tk.Label(form, text="👤 Osobni podaci", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(10, 5))
        
        personal_fields = [
            ('name', 'Ime i prezime:'),
            ('email', 'E-mail:'),
            ('mobile', 'Mobitel:'),
            ('department', 'Odjel:'),
            ('position', 'Pozicija:'),
        ]
        
        for key, label in personal_fields:
            tk.Label(form, text=label, bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(anchor='w')
            entries[key] = self.create_entry(form, width=45)
            entries[key].pack(fill='x', pady=(0, 5))
        
        # Datum početka
        tk.Label(form, text="Datum početka rada:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        start_frame, start_entry = self.create_date_entry(form)
        start_frame.pack(anchor='w', pady=(0, 10))
        entries['start_date'] = start_entry
        
        # Radno iskustvo
        tk.Label(form, text="📅 Radno iskustvo", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_green']).pack(anchor='w', pady=(15, 5))
        
        exp_fields = [
            ('total_experience', 'Ukupni radni staž (bez CS)'),
            ('security_experience', 'Radni staž (inf. sigurnost - bez CS)'),
        ]
        
        for key, label in exp_fields:
            tk.Label(form, text=f"{label}:", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(anchor='w')
            exp_frame = tk.Frame(form, bg=COLORS['bg_dark'])
            exp_frame.pack(fill='x', pady=(0, 10))
            
            entries[f'{key}_years'] = self.create_entry(exp_frame, width=5)
            entries[f'{key}_years'].pack(side='left')
            tk.Label(exp_frame, text="god.", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(side='left', padx=5)
            
            entries[f'{key}_months'] = self.create_entry(exp_frame, width=5)
            entries[f'{key}_months'].pack(side='left')
            tk.Label(exp_frame, text="mj.", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(side='left', padx=5)
            
            entries[f'{key}_days'] = self.create_entry(exp_frame, width=5)
            entries[f'{key}_days'].pack(side='left')
            tk.Label(exp_frame, text="d.", bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(side='left', padx=5)
        
        # Kontakt za hitne slučajeve
        tk.Label(form, text="🚨 Kontakt za hitne slučajeve", font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_red']).pack(anchor='w', pady=(15, 5))
        
        emergency_fields = [
            ('emergency_contact', 'Ime i prezime:'),
            ('emergency_relation', 'Srodstvo:'),
            ('emergency_phone', 'Telefon:'),
        ]
        
        for key, label in emergency_fields:
            tk.Label(form, text=label, bg=COLORS['bg_dark'],
                    fg=COLORS['text_secondary']).pack(anchor='w')
            entries[key] = self.create_entry(form, width=45)
            entries[key].pack(fill='x', pady=(0, 5))
        
        def save():
            if not entries['name'].get():
                messagebox.showwarning("Upozorenje", "Unesite ime zaposlenika!")
                return
            
            new_id = self.data.get('next_id', 1)
            self.data['next_id'] = new_id + 1
            
            def get_int(entry):
                try:
                    return int(entry.get()) if entry.get() else 0
                except:
                    return 0
            
            employee = {
                'id': new_id,
                'name': entries['name'].get(),
                'email': entries['email'].get(),
                'mobile': entries['mobile'].get() if 'mobile' in entries else '',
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
                'vacation_days': 20,  # Default 20 dana
                'documents': [],
                'projects': [],
                'equipment': [],
                'certificates': [],
                'notes': '',
                'certificates_url': ''
            }
            
            self.data['employees'].append(employee)
            save_data(self.data)
            dialog.destroy()
            self.refresh_employee_list()
            messagebox.showinfo("Uspjeh", f"Zaposlenik '{employee['name']}' je dodan!")
        
        btn_frame = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        btn_frame.pack(pady=20)
        
        self.create_button(btn_frame, "Spremi", save, "success").pack(side='left', padx=5)
        self.create_button(btn_frame, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)
    
    def delete_employee(self):
        """Obriši zaposlenika"""
        selection = self.employee_listbox.curselection()
        if not selection:
            messagebox.showwarning("Upozorenje", "Odaberite zaposlenika!")
            return
        
        index = selection[0]
        employee_name = self.employee_listbox.get(index).strip()
        
        if messagebox.askyesno("Potvrda", f"Jeste li sigurni da želite obrisati '{employee_name}'?"):
            self.data['employees'] = [e for e in self.data['employees'] 
                                     if e['name'] != employee_name]
            save_data(self.data)
            self.refresh_employee_list()
            self.show_employee_placeholder()
    
    # ============== EVIDENCIJA GODIŠNJIH ODMORA ==============
    def show_vacation_list(self):
        """Prikaži stranicu s evidencijom godišnjih odmora"""
        self.clear_window()
        
        # Zaglavlje
        header = tk.Frame(self.root, bg=COLORS['bg_medium'], height=60)
        header.pack(fill='x')
        header.pack_propagate(False)
        
        back_btn = tk.Button(header, text="← Natrag", command=self.show_main_page,
                            bg=COLORS['bg_medium'], fg=COLORS['accent_cyan'],
                            font=('Segoe UI', 11), relief='flat', cursor='hand2')
        back_btn.pack(side='left', padx=20, pady=15)
        
        title = tk.Label(header, text="🏖️ Evidencija godišnjih odmora",
                        font=('Segoe UI', 16, 'bold'),
                        bg=COLORS['bg_medium'], fg=COLORS['text_primary'])
        title.pack(side='left', padx=20, pady=15)
        
        # Tabovi
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill='both', expand=True, padx=20, pady=20)
        
        # Tab 1: Zahtjevi za godišnji odmor
        tab1 = tk.Frame(notebook, bg=COLORS['bg_dark'])
        notebook.add(tab1, text="📋 Zahtjevi za godišnji odmor")
        self.create_vacation_requests_tab(tab1)
        
        # Tab 2: Pregled godišnjih odmora
        tab2 = tk.Frame(notebook, bg=COLORS['bg_dark'])
        notebook.add(tab2, text="📊 Pregled godišnjih odmora")
        self.create_vacation_overview_tab(tab2)
        
        # Tab 3: Pregled blagdana
        tab3 = tk.Frame(notebook, bg=COLORS['bg_dark'])
        notebook.add(tab3, text="📅 Pregled blagdana")
        self.create_holidays_tab(tab3)
    
    def create_vacation_requests_tab(self, parent):
        """Kreiraj tab sa zahtjevima za odmor"""
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)
        
        # Gumb za dodavanje
        btn_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        btn_frame.pack(fill='x', pady=(0, 10))
        
        self.create_button(btn_frame, "+ Novi zahtjev", self.add_vacation_request, "success").pack(side='left', padx=(0, 10))
        
        # Tablica - ID je prikazan kao "Broj zahtjeva", Dani preimenovano u Iskorišteno dana
        columns = ('Broj zahtjeva', 'Zaposlenik', 'Od', 'Do', 'Iskorišteno dana', 'Status', 'Napomena')
        self.vacation_tree = ttk.Treeview(content, columns=columns, show='headings', height=15)
        
        # All data centered
        column_config = [
            ('Broj zahtjeva', 80, 'center'),
            ('Zaposlenik', 150, 'center'),
            ('Od', 100, 'center'),
            ('Do', 100, 'center'),
            ('Iskorišteno dana', 120, 'center'),
            ('Status', 100, 'center'),
            ('Napomena', 200, 'center')
        ]
        for col, width, anchor in column_config:
            self.vacation_tree.heading(col, text=col)
            self.vacation_tree.column(col, width=width, anchor=anchor)
        
        self.vacation_tree.pack(fill='both', expand=True)
        
        # Bind mouse scroll
        self.vacation_tree.bind('<MouseWheel>', lambda e: self.vacation_tree.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        # Popuni tablicu
        self.refresh_vacation_list()
        
        # Gumbi za akcije
        action_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        action_frame.pack(fill='x', pady=10)
        
        self.create_button(action_frame, "✅ Odobri", 
                          lambda: self.update_vacation_status("Odobreno"), "success").pack(side='left', padx=5)
        self.create_button(action_frame, "❌ Odbij", 
                          lambda: self.update_vacation_status("Odbijeno"), "danger").pack(side='left', padx=5)
        self.create_button(action_frame, "✏️ Uredi", self.edit_vacation_request, "primary").pack(side='left', padx=5)
        self.create_button(action_frame, "🗑️ Obriši", self.delete_vacation_request, "danger").pack(side='left', padx=5)
    
    def refresh_vacation_list(self):
        """Osvježi listu zahtjeva za odmor"""
        for item in self.vacation_tree.get_children():
            self.vacation_tree.delete(item)
        
        for vac in self.data.get('vacations', []):
            # Izračunaj radne dane (bez vikenda i praznika)
            days = calculate_working_days(vac.get('start_date', ''), vac.get('end_date', ''))
            
            status = vac.get('status', 'Na čekanju')
            tag = 'approved' if status == 'Odobreno' else ('rejected' if status == 'Odbijeno' else 'pending')
            
            self.vacation_tree.insert('', 'end', values=(
                vac.get('id', ''),
                vac.get('employee_name', ''),
                format_date(vac.get('start_date', '')),
                format_date(vac.get('end_date', '')),
                days,
                status,
                vac.get('note', '')
            ), tags=(tag,))
        
        self.vacation_tree.tag_configure('approved', foreground=COLORS['accent_green'])
        self.vacation_tree.tag_configure('rejected', foreground=COLORS['accent_red'])
        self.vacation_tree.tag_configure('pending', foreground=COLORS['accent_orange'])
    
    def add_vacation_request(self):
        """Dodaj novi zahtjev za odmor"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Novi zahtjev za odmor")
        dialog.geometry("400x400")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Canvas za scroll
        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        tk.Label(scrollable, text="🏖️ Novi zahtjev za odmor", 
                font=('Segoe UI', 16, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        
        form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        form.pack(fill='x', padx=30)
        
        # Zaposlenik
        tk.Label(form, text="Zaposlenik:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        
        employee_names = [e['name'] for e in self.data['employees']]
        employee_var = tk.StringVar()
        employee_menu = ttk.Combobox(form, textvariable=employee_var, 
                                    values=employee_names, state='readonly')
        employee_menu.pack(fill='x', pady=(0, 10))
        
        # Datum od
        tk.Label(form, text="Datum od:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        start_frame, start_entry = self.create_date_entry(form)
        start_frame.pack(anchor='w', pady=(0, 10))
        
        # Datum do
        tk.Label(form, text="Datum do:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        end_frame, end_entry = self.create_date_entry(form)
        end_frame.pack(anchor='w', pady=(0, 10))
        
        # Napomena
        tk.Label(form, text="Napomena:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        note_entry = self.create_entry(form, width=40)
        note_entry.pack(fill='x', pady=(0, 10))
        
        def save():
            if not employee_var.get():
                messagebox.showwarning("Upozorenje", "Odaberite zaposlenika!")
                return
            
            if 'vacations' not in self.data:
                self.data['vacations'] = []
            
            # Resetiraj ID-eve i dodaj novi zahtjev s sljedećim ID-em
            for i, vac in enumerate(self.data['vacations'], 1):
                vac['id'] = i
            vac_id = len(self.data['vacations']) + 1
            
            self.data['vacations'].append({
                'id': vac_id,
                'employee_name': employee_var.get(),
                'start_date': start_entry.get(),
                'end_date': end_entry.get(),
                'status': 'Na čekanju',
                'note': note_entry.get()
            })
            
            save_data(self.data)
            dialog.destroy()
            self.refresh_vacation_list()
        
        btn_frame = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        btn_frame.pack(pady=20)
        
        self.create_button(btn_frame, "Spremi", save, "success").pack(side='left', padx=5)
        self.create_button(btn_frame, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)
    
    def edit_vacation_request(self):
        """Uredi zahtjev za odmor"""
        selection = self.vacation_tree.selection()
        if not selection:
            messagebox.showwarning("Upozorenje", "Odaberite zahtjev!")
            return
        
        item = self.vacation_tree.item(selection[0])
        vac_id = int(item['values'][0])
        
        vacation = next((v for v in self.data['vacations'] if v['id'] == vac_id), None)
        if not vacation:
            return
        
        dialog = tk.Toplevel(self.root)
        dialog.title("Uredi zahtjev za odmor")
        dialog.geometry("500x500")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Canvas za scroll
        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        tk.Label(scrollable, text="✏️ Uredi zahtjev za odmor", 
                font=('Segoe UI', 16, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        
        form = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        form.pack(fill='x', padx=30)
        
        # Zaposlenik
        tk.Label(form, text="Zaposlenik:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        
        employee_names = [e['name'] for e in self.data['employees']]
        employee_var = tk.StringVar(value=vacation['employee_name'])
        employee_menu = ttk.Combobox(form, textvariable=employee_var, 
                                    values=employee_names, state='readonly')
        employee_menu.pack(fill='x', pady=(0, 10))
        
        # Datum od
        tk.Label(form, text="Datum od:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        start_frame, start_entry = self.create_date_entry(form)
        start_frame.pack(anchor='w', pady=(0, 10))
        start_entry.insert(0, vacation.get('start_date', ''))
        
        # Datum do
        tk.Label(form, text="Datum do:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        end_frame, end_entry = self.create_date_entry(form)
        end_frame.pack(anchor='w', pady=(0, 10))
        end_entry.insert(0, vacation.get('end_date', ''))
        
        # Napomena
        tk.Label(form, text="Napomena:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary']).pack(anchor='w')
        note_entry = self.create_entry(form, width=40)
        note_entry.pack(fill='x', pady=(0, 10))
        note_entry.insert(0, vacation.get('note', ''))
        
        def save():
            vacation['employee_name'] = employee_var.get()
            vacation['start_date'] = start_entry.get()
            vacation['end_date'] = end_entry.get()
            vacation['note'] = note_entry.get()
            
            save_data(self.data)
            dialog.destroy()
            self.refresh_vacation_list()
        
        btn_frame = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        btn_frame.pack(pady=20)
        
        self.create_button(btn_frame, "Spremi", save, "success").pack(side='left', padx=5)
        self.create_button(btn_frame, "Odustani", dialog.destroy, "secondary").pack(side='left', padx=5)
    
    def update_vacation_status(self, status):
        """Ažuriraj status zahtjeva"""
        selection = self.vacation_tree.selection()
        if not selection:
            messagebox.showwarning("Upozorenje", "Odaberite zahtjev!")
            return
        
        item = self.vacation_tree.item(selection[0])
        vac_id = int(item['values'][0])
        
        for vac in self.data['vacations']:
            if vac['id'] == vac_id:
                vac['status'] = status
                break
        
        save_data(self.data)
        self.refresh_vacation_list()
        
        # Automatski ažuriraj pregled dana odmora ako je status odobren
        if status == "Odobreno" and hasattr(self, 'vacation_overview_frame'):
            self.refresh_vacation_overview()
    
    def delete_vacation_request(self):
        """Obriši zahtjev za odmor"""
        selection = self.vacation_tree.selection()
        if not selection:
            messagebox.showwarning("Upozorenje", "Odaberite zahtjev!")
            return
        
        if messagebox.askyesno("Potvrda", "Obrisati odabrani zahtjev?"):
            item = self.vacation_tree.item(selection[0])
            vac_id = int(item['values'][0])
            
            self.data['vacations'] = [v for v in self.data['vacations'] if v['id'] != vac_id]
            save_data(self.data)
            self.refresh_vacation_list()
    
    def create_vacation_overview_tab(self, parent):
        """Kreiraj tab s pregledom dana odmora"""
        # Spremi referencu na parent frame za refresh
        self.vacation_overview_frame = parent
        
        self.refresh_vacation_overview()
    
    def refresh_vacation_overview(self):
        """Osvježi pregled dana odmora"""
        # Očisti postojeći sadržaj
        for widget in self.vacation_overview_frame.winfo_children():
            widget.destroy()
        
        content = tk.Frame(self.vacation_overview_frame, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)
        
        # Header with title only
        header_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        header_frame.pack(fill='x', pady=(0, 15))
        
        tk.Label(header_frame, text="📊 Pregled godišnjih odmora po zaposlenicima",
                font=('Segoe UI', 14, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(side='left')
        
        # Tablica - sve centrirano
        columns = ('Zaposlenik', 'Ukupno dana', 'Iskorišteno', 'Preostalo')
        tree = ttk.Treeview(content, columns=columns, show='headings', height=15)
        
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=150, anchor='center')
        
        for emp in self.data['employees']:
            total_days = emp.get('vacation_days', 20)
            
            # Izračunaj iskorištene dane iz ODOBRENIH zahtjeva (bez vikenda i praznika)
            used_days = 0
            for vac in self.data.get('vacations', []):
                if vac['employee_name'] == emp['name'] and vac.get('status') == 'Odobreno':
                    used_days += calculate_working_days(vac.get('start_date', ''), vac.get('end_date', ''))
            
            remaining = total_days - used_days
            
            tag = 'ok' if remaining > 5 else ('warning' if remaining > 0 else 'danger')
            tree.insert('', 'end', values=(emp['name'], total_days, used_days, remaining), tags=(tag,))
        
        tree.tag_configure('ok', foreground=COLORS['accent_green'])
        tree.tag_configure('warning', foreground=COLORS['accent_orange'])
        tree.tag_configure('danger', foreground=COLORS['accent_red'])
        
        tree.pack(fill='both', expand=True)
        
        # Bind mouse scroll
        tree.bind('<MouseWheel>', lambda e: tree.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        # Button at the BOTTOM - centered
        btn_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        btn_frame.pack(fill='x', pady=(15, 0))
        
        self.create_button(btn_frame, "✏️ Uredi dane odmora", 
                          self.edit_vacation_days, "primary").pack(anchor='center')
    
    def edit_vacation_days(self):
        """Uredi dane godišnjeg odmora za zaposlenike"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Uredi dane godišnjeg odmora")
        dialog.geometry("450x600")
        dialog.configure(bg=COLORS['bg_dark'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        tk.Label(dialog, text="✏️ Uredi dane godišnjeg odmora", 
                font=('Segoe UI', 16, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(pady=20)
        
        # Canvas za scroll
        canvas = tk.Canvas(dialog, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        scrollable = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True, padx=20)
        scrollbar.pack(side="right", fill="y")
        
        # Zaglavlje tablice
        header_frame = tk.Frame(scrollable, bg=COLORS['bg_light'])
        header_frame.pack(fill='x', pady=(0, 10))
        
        tk.Label(header_frame, text="Zaposlenik", width=25, anchor='w',
                bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                font=('Segoe UI', 10, 'bold')).pack(side='left', padx=10, pady=5)
        tk.Label(header_frame, text="Ukupno dana", width=12, anchor='center',
                bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                font=('Segoe UI', 10, 'bold')).pack(side='left', padx=5, pady=5)
        
        # Lista zaposlenika s poljima za unos dana - BEZ ISKORIŠTENO POLJA
        entries = {}
        
        for emp in self.data['employees']:
            row = tk.Frame(scrollable, bg=COLORS['bg_dark'])
            row.pack(fill='x', pady=5)
            
            tk.Label(row, text=emp['name'], width=25, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 11)).pack(side='left', padx=10)
            
            # Ukupno dana - editable
            entry = self.create_entry(row, width=10)
            entry.pack(side='left', padx=5)
            entry.insert(0, str(emp.get('vacation_days', 20)))
            entries[emp['id']] = entry
        
        # Gumb Spremi ISPOD ZADNJEG ZAPOSLENIKA, CENTRIRAN
        btn_frame = tk.Frame(scrollable, bg=COLORS['bg_dark'])
        btn_frame.pack(fill='x', pady=20)
        
        def save():
            for emp in self.data['employees']:
                if emp['id'] in entries:
                    try:
                        emp['vacation_days'] = int(entries[emp['id']].get())
                    except:
                        emp['vacation_days'] = 20
            
            save_data(self.data)
            dialog.destroy()
            self.refresh_vacation_overview()
            messagebox.showinfo("Spremljeno", "Dani godišnjeg odmora su ažurirani!")
        
        self.create_button(btn_frame, "Spremi", save, "success").pack(anchor='center')
    
    def create_holidays_tab(self, parent):
        """Kreiraj tab za pregled i uređivanje blagdana po godinama"""
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)
        
        # Naslov
        tk.Label(content, text="📅 Pregled blagdana po godinama",
                font=('Segoe UI', 14, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(0, 5))
        
        # Gumbi za spremanje - ISPOD NASLOVA
        btn_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        btn_frame.pack(fill='x', pady=(0, 10))
        
        # Placeholder for buttons - will be configured after date_entries is defined
        save_btn = self.create_button(btn_frame, "💾 Spremi blagdane", lambda: None, "success")
        save_btn.pack(side='left', padx=5)
        
        reset_btn = self.create_button(btn_frame, "🔄 Resetiraj na default", lambda: None, "secondary")
        reset_btn.pack(side='left', padx=5)
        
        # Odabir godine
        year_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        year_frame.pack(fill='x', pady=(0, 15))
        
        tk.Label(year_frame, text="Godina:", bg=COLORS['bg_dark'],
                fg=COLORS['text_secondary'], font=('Segoe UI', 11)).pack(side='left')
        
        current_year = datetime.now().year
        years = [str(y) for y in range(current_year - 2, current_year + 6)]
        year_var = tk.StringVar(value=str(current_year))
        year_menu = ttk.Combobox(year_frame, textvariable=year_var, values=years, 
                                state='readonly', width=10)
        year_menu.pack(side='left', padx=10)
        
        # Lista blagdana
        list_frame = tk.Frame(content, bg=COLORS['bg_dark'])
        list_frame.pack(fill='both', expand=True)
        
        # Hrvatski državni blagdani
        CROATIAN_HOLIDAYS = [
            "Nova godina",
            "Sveta tri kralja",
            "Uskrs",
            "Uskrsni ponedjeljak",
            "Praznik rada",
            "Dan državnosti",
            "Tijelovo",
            "Dan antifašističke borbe",
            "Dan pobjede i domovinske zahvalnosti i Dan hrvatskih branitelja",
            "Velika Gospa",
            "Svi sveti",
            "Dan sjećanja na žrtve Domovinskog rata i Dan sjećanja na žrtvu Vukovara i Škabrnje",
            "Božić",
            "Sveti Stjepan"
        ]
        
        # Fiksni datumi (mjesec, dan)
        FIXED_HOLIDAYS = {
            "Nova godina": (1, 1),
            "Sveta tri kralja": (1, 6),
            "Praznik rada": (5, 1),
            "Dan državnosti": (5, 30),
            "Dan antifašističke borbe": (6, 22),
            "Dan pobjede i domovinske zahvalnosti i Dan hrvatskih branitelja": (8, 5),
            "Velika Gospa": (8, 15),
            "Svi sveti": (11, 1),
            "Dan sjećanja na žrtve Domovinskog rata i Dan sjećanja na žrtvu Vukovara i Škabrnje": (11, 18),
            "Božić": (12, 25),
            "Sveti Stjepan": (12, 26),
        }
        
        # Entries za datume
        date_entries = {}
        
        def update_holidays_list():
            """Ažuriraj listu blagdana za odabranu godinu"""
            for widget in holidays_list_frame.winfo_children():
                widget.destroy()
            
            year = int(year_var.get())
            
            # Izračunaj pokretne blagdane
            try:
                easter = calculate_easter(year)
                easter_monday = easter + timedelta(days=1)
                corpus_christi = calculate_corpus_christi(year)
            except:
                easter = None
                easter_monday = None
                corpus_christi = None
            
            # Učitaj spremljene blagdane za ovu godinu
            holidays_data = self.load_holidays_for_year(year)
            
            date_entries.clear()
            
            # Prikaži blagdane s okvirom tablice
            for i, name in enumerate(CROATIAN_HOLIDAYS, 1):
                row = tk.Frame(holidays_list_frame, bg=COLORS['bg_dark'], 
                              highlightbackground=COLORS['border'], highlightthickness=1)
                row.pack(fill='x', pady=1, padx=5)
                
                # Broj
                tk.Label(row, text=f"{i}.", width=3, anchor='e',
                        bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                        font=('Segoe UI', 10)).pack(side='left', padx=5)
                
                # Naziv blagdana - 9th and 12th holidays split into two lines
                if i == 9:
                    # Special handling for 9th holiday - split into two lines
                    display_name = "Dan pobjede i domovinske zahvalnosti\ni Dan hrvatskih branitelja"
                    name_label = tk.Label(row, text=display_name, width=45, anchor='w', justify='left',
                            bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                            font=('Segoe UI', 10))
                    name_label.pack(side='left', padx=(5, 10))
                elif i == 12:
                    # Special handling for 12th holiday - split into two lines
                    display_name = "Dan sjećanja na žrtve Domovinskog rata\ni Dan sjećanja na žrtvu Vukovara i Škabrnje"
                    name_label = tk.Label(row, text=display_name, width=45, anchor='w', justify='left',
                            bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                            font=('Segoe UI', 10))
                    name_label.pack(side='left', padx=(5, 10))
                else:
                    tk.Label(row, text=name, width=45, anchor='w',
                            bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                            font=('Segoe UI', 10)).pack(side='left', padx=(5, 10))
                
                # Polje za datum - pomaknuto ulijevo za 30 piksela
                date_entry = self.create_entry(row, width=12)
                date_entry.pack(side='left', padx=(0, 0))
                
                # Odredi default datum
                default_date = ""
                if name in holidays_data:
                    default_date = holidays_data[name]
                elif name in FIXED_HOLIDAYS:
                    month, day = FIXED_HOLIDAYS[name]
                    default_date = f"{day:02d}.{month:02d}.{year}"
                elif name == "Uskrs" and easter:
                    default_date = easter.strftime('%d.%m.%Y')
                elif name == "Uskrsni ponedjeljak" and easter_monday:
                    default_date = easter_monday.strftime('%d.%m.%Y')
                elif name == "Tijelovo" and corpus_christi:
                    default_date = corpus_christi.strftime('%d.%m.%Y')
                
                date_entry.insert(0, default_date)
                date_entries[name] = date_entry
                
                # Kalendar gumb
                def show_cal(entry=date_entry):
                    self.show_calendar_dialog(entry)
                
                cal_btn = tk.Button(row, text="📅", command=show_cal,
                                   bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                                   font=('Segoe UI', 10), relief='flat', cursor='hand2')
                cal_btn.pack(side='left', padx=5)
        
        # Canvas za scroll
        canvas = tk.Canvas(list_frame, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(list_frame, orient="vertical", command=canvas.yview)
        holidays_list_frame = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        holidays_list_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=holidays_list_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        holidays_list_frame.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Inicijalno popuni listu
        update_holidays_list()
        
        # Bind promjenu godine
        year_menu.bind('<<ComboboxSelected>>', lambda e: update_holidays_list())
        
        # Define save and reset functions with proper references
        def save_holidays():
            """Spremi blagdane za odabranu godinu"""
            year = int(year_var.get())
            holidays_data = {}
            for name, entry in date_entries.items():
                date_val = entry.get().strip()
                if date_val:
                    holidays_data[name] = date_val
            
            self.save_holidays_for_year(year, holidays_data)
            messagebox.showinfo("Spremljeno", f"Blagdani za {year}. godinu su spremljeni!")
        
        def reset_to_default():
            """Resetiraj na defaultne datume"""
            if messagebox.askyesno("Potvrda", "Resetirati sve blagdane na izračunate datume?"):
                year = int(year_var.get())
                # Obriši spremljene podatke za godinu
                self.save_holidays_for_year(year, {})
                update_holidays_list()
        
        # Update button commands now that functions are defined
        save_btn.configure(command=save_holidays)
        reset_btn.configure(command=reset_to_default)
    
    def load_holidays_for_year(self, year):
        """Učitaj spremljene blagdane za godinu"""
        filename = os.path.join(OSTALO_FOLDER, f"blagdani_{year}.json")
        if os.path.exists(filename):
            try:
                with open(filename, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return {}
        return {}
    
    def save_holidays_for_year(self, year, holidays_data):
        """Spremi blagdane za godinu"""
        filename = os.path.join(OSTALO_FOLDER, f"blagdani_{year}.json")
        with open(filename, 'w', encoding='utf-8') as f:
            json.dump(holidays_data, f, ensure_ascii=False, indent=2)
    
    # ============== PREGLED SVIH ZAPOSLENIKA ==============
    def show_employee_overview(self):
        """Prikaži pregled svih zaposlenika"""
        self.clear_window()
        
        # Zaglavlje
        header = tk.Frame(self.root, bg=COLORS['bg_medium'], height=60)
        header.pack(fill='x')
        header.pack_propagate(False)
        
        back_btn = tk.Button(header, text="← Natrag", command=self.show_main_page,
                            bg=COLORS['bg_medium'], fg=COLORS['accent_cyan'],
                            font=('Segoe UI', 11), relief='flat', cursor='hand2')
        back_btn.pack(side='left', padx=20, pady=15)
        
        title = tk.Label(header, text="📊 Pregled svih zaposlenika",
                        font=('Segoe UI', 16, 'bold'),
                        bg=COLORS['bg_medium'], fg=COLORS['text_primary'])
        title.pack(side='left', padx=20, pady=15)
        
        # Store notebook reference for employee details tabs
        self.overview_notebook = ttk.Notebook(self.root)
        self.overview_notebook.pack(fill='both', expand=True, padx=20, pady=20)
        
        # Tab 1: Pregled svih zaposlenika
        tab1 = tk.Frame(self.overview_notebook, bg=COLORS['bg_dark'])
        self.overview_notebook.add(tab1, text="📋 Pregled svih zaposlenika")
        self.create_employee_table_tab(tab1)
    
    def create_employee_table_tab(self, parent):
        """Kreiraj tablicu svih zaposlenika s proširivim certifikatima"""
        # Canvas za scroll
        canvas = tk.Canvas(parent, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        content = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        content.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=content, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        content.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True, padx=10, pady=10)
        scrollbar.pack(side="right", fill="y")
        
        # Zaglavlje tablice
        header_frame = tk.Frame(content, bg=COLORS['bg_light'])
        header_frame.pack(fill='x', padx=5, pady=5)
        
        # Headers with exact widths and alignment
        # First column left aligned, all others centered - aligned with data below
        # Padding: first column has 5px, second column reduced to align with data
        headers = [
            ('Ime i prezime', 20, 'w', 5),  # First column left aligned
            ('Ukupni radni staž', 16, 'center', 2),  # Reduced padding to move left
            ('Radni staž (inf. sig.)', 20, 'center', 2),
            ('Radni staž (CS)', 15, 'center', 2),
            ('Certifikati', 12, 'center', 2),
            ('Projekti', 12, 'center', 2)
        ]
        
        for header, width, anchor, padx in headers:
            tk.Label(header_frame, text=header, width=width, anchor=anchor,
                    bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left', padx=padx, pady=8)
        
        # Redovi zaposlenika
        for emp in self.data['employees']:
            self.create_employee_row_with_certs(content, emp, canvas)
    
    def create_employee_row_with_certs(self, parent, emp, canvas):
        """Kreiraj red zaposlenika s proširivim certifikatima i projektima"""
        row_frame = tk.Frame(parent, bg=COLORS['bg_card'])
        row_frame.pack(fill='x', padx=5, pady=2)
        
        # Bind scroll
        row_frame.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        # Izračunaj radni staž u tvrtki (CS) - samo godine i mjeseci
        start = parse_date(emp.get('start_date', ''))
        cs_years, cs_months = 0, 0
        if start:
            today = datetime.now()
            cs_years = today.year - start.year
            cs_months = today.month - start.month
            if today.day < start.day:
                cs_months -= 1
            if cs_months < 0:
                cs_years -= 1
                cs_months += 12
            company_exp = f"{cs_years} god. {cs_months} mj."
        else:
            company_exp = "N/A"
        
        # Izračunaj ukupni radni staž kao bez CS + CS (samo godine i mjeseci)
        total_years = emp.get('total_experience_years', 0) + cs_years
        total_months = emp.get('total_experience_months', 0) + cs_months
        if total_months >= 12:
            total_years += total_months // 12
            total_months = total_months % 12
        total_exp = f"{total_years} god. {total_months} mj."
        
        # Izračunaj radni staž (inf. sigurnost) kao bez CS + CS (samo godine i mjeseci)
        sec_years = emp.get('security_experience_years', 0) + cs_years
        sec_months = emp.get('security_experience_months', 0) + cs_months
        if sec_months >= 12:
            sec_years += sec_months // 12
            sec_months = sec_months % 12
        security_exp = f"{sec_years} god. {sec_months} mj."
        
        proj_count = len(emp.get('projects', []))
        
        # Učitaj certifikate iz TablicaCertifikata.xlsx ili Copy of TablicaCertifikata.xlsx (koristi sheet s imenom zaposlenika)
        employee_name = emp.get('name', '')
        certificates_folder = "certifikati"
        certificates_list = []
        
        # Generiraj naziv sheeta za zaposlenika (npr. "G. Grgic")
        sheet_name = get_sheet_name_for_employee(employee_name)
        
        # Putanja do Excel datoteke TablicaCertifikata - traži redom obje datoteke
        excel_files = ["TablicaCertifikata.xlsx", "Copy of TablicaCertifikata.xlsx"]
        excel_path = None
        for excel_file in excel_files:
            path = os.path.join(certificates_folder, excel_file)
            if os.path.exists(path):
                excel_path = path
                break
        
        if excel_path:
            try:
                import pandas as pd
                
                # Učitaj specifični sheet po imenu
                try:
                    df = pd.read_excel(excel_path, sheet_name=sheet_name)
                except ValueError:
                    # Sheet ne postoji
                    df = None
                
                if df is not None:
                    # Traži stupce za izdavatelj, naziv i datum isteka
                    izdavatelj_col = None
                    naziv_col = None
                    datum_col = None
                    for col in df.columns:
                        col_lower = str(col).lower()
                        if 'izdava' in col_lower or 'issuer' in col_lower or 'provider' in col_lower:
                            izdavatelj_col = col
                        if 'naziv' in col_lower or 'name' in col_lower or 'certifikat' in col_lower:
                            naziv_col = col
                        if 'istek' in col_lower or 'expir' in col_lower or 'valid' in col_lower:
                            datum_col = col
                    
                    # Ako nema specifičnih stupaca, koristi prva tri
                    if izdavatelj_col is None and len(df.columns) > 0:
                        izdavatelj_col = df.columns[0]
                    if naziv_col is None and len(df.columns) > 1:
                        naziv_col = df.columns[1]
                    if datum_col is None and len(df.columns) > 2:
                        datum_col = df.columns[2]
                    
                    for _, row in df.iterrows():
                        cert_izdavatelj = str(row[izdavatelj_col]) if izdavatelj_col and pd.notna(row[izdavatelj_col]) else ""
                        cert_name = str(row[naziv_col]) if naziv_col and pd.notna(row[naziv_col]) else "N/A"
                        cert_date = ""
                        is_permanent = False
                        
                        if datum_col and pd.notna(row[datum_col]):
                            cert_date_val = row[datum_col]
                            date_str = str(cert_date_val).strip().lower()
                            # Check for permanent/trajno/nikad
                            if date_str in ['trajno', 'nikad', 'permanent', '-', 'n/a', 'none', '']:
                                is_permanent = True
                                cert_date = ""
                            else:
                                # Parsiraj datum
                                try:
                                    if isinstance(cert_date_val, datetime):
                                        cert_date = cert_date_val.strftime('%d.%m.%Y')
                                    elif hasattr(cert_date_val, 'to_pydatetime'):
                                        cert_date = cert_date_val.to_pydatetime().strftime('%d.%m.%Y')
                                    elif hasattr(cert_date_val, 'strftime'):
                                        cert_date = cert_date_val.strftime('%d.%m.%Y')
                                    else:
                                        cert_date = str(cert_date_val).strip()
                                except:
                                    cert_date = str(cert_date_val)
                        else:
                            # No expiry date means permanent
                            is_permanent = True
                        
                        # Check if datum isteka is before today's date
                        is_expired = False
                        if cert_date and not is_permanent:
                            try:
                                parsed_date = None
                                for fmt in ['%d.%m.%Y', '%Y-%m-%d', '%d/%m/%Y', '%d.%m.%Y.']:
                                    try:
                                        parsed_date = datetime.strptime(cert_date, fmt).date()
                                        break
                                    except:
                                        pass
                                
                                # If parsed_date is before today, it's expired
                                if parsed_date and parsed_date < datetime.now().date():
                                    is_expired = True
                            except Exception as e:
                                print(f"Greška pri parsiranju datuma isteka '{cert_date}': {e}")
                        
                        certificates_list.append({
                            'izdavatelj': cert_izdavatelj,
                            'name': cert_name,
                            'date': cert_date,
                            'expired': is_expired,
                            'permanent': is_permanent
                        })
            except Exception as e:
                print(f"Greška pri učitavanju certifikata za {employee_name}: {e}")
        
        # Ime - left aligned (first column), wider for long names like "Dubravka Mendeš Poljak"
        # Make name clickable - opens employee details in new window
        name_label = tk.Label(row_frame, text=emp.get('name', ''), width=24, anchor='w',
                bg=COLORS['bg_card'], fg=COLORS['accent_cyan'],
                font=('Segoe UI', 10, 'underline'), cursor='hand2')
        name_label.pack(side='left', padx=5, pady=8)
        
        # Bind click event to open employee details
        def open_employee_details(event, employee=emp):
            self.open_employee_details_window(employee)
        
        name_label.bind('<Button-1>', open_employee_details)
        
        # Hover effects for clickable name
        def on_enter(e, label=name_label):
            label.configure(fg=COLORS['accent_green'])
        def on_leave(e, label=name_label):
            label.configure(fg=COLORS['accent_cyan'])
        
        name_label.bind('<Enter>', on_enter)
        name_label.bind('<Leave>', on_leave)
        
        # Ukupni radni staž - centered, aligned with header (reduced padding to move left)
        tk.Label(row_frame, text=total_exp, width=16, anchor='center',
                bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                font=('Segoe UI', 10)).pack(side='left', padx=2)
        
        # Radni staž (inf. sigurnost) - centered
        tk.Label(row_frame, text=security_exp, width=24, anchor='center',
                bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                font=('Segoe UI', 10)).pack(side='left', padx=2)
        
        # Radni staž (CS) - centered
        tk.Label(row_frame, text=company_exp, width=17, anchor='center',
                bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                font=('Segoe UI', 10)).pack(side='left', padx=2)
        
        # Container for expanded content (certifikati and projekti side by side)
        expanded_container = tk.Frame(parent, bg=COLORS['bg_dark'])
        cert_content = tk.Frame(expanded_container, bg=COLORS['bg_dark'])
        proj_content = tk.Frame(expanded_container, bg=COLORS['bg_dark'])
        
        # Certifikati - proširivi
        cert_frame = tk.Frame(row_frame, bg=COLORS['bg_card'])
        cert_frame.pack(side='left', padx=20)
        
        expanded = tk.BooleanVar(value=False)
        proj_expanded = tk.BooleanVar(value=False)
        
        def update_expanded_layout():
            """Update layout when certifikati or projekti are toggled"""
            cert_exp = expanded.get()
            proj_exp = proj_expanded.get()
            
            if cert_exp or proj_exp:
                expanded_container.pack(fill='x', padx=5, pady=2, after=row_frame)
                
                if cert_exp and proj_exp:
                    # Both expanded - side by side
                    cert_content.pack(side='left', fill='both', expand=True, padx=(0, 10))
                    proj_content.pack(side='left', fill='both', expand=True)
                elif cert_exp:
                    # Only certifikati expanded
                    cert_content.pack(side='left', fill='x', expand=True)
                    proj_content.pack_forget()
                elif proj_exp:
                    # Only projekti expanded
                    cert_content.pack_forget()
                    proj_content.pack(side='left', fill='x', expand=True)
            else:
                expanded_container.pack_forget()
        
        def toggle_certs():
            if expanded.get():
                expanded.set(False)
                cert_btn.configure(text=f"▶ {len(certificates_list)} cert.")
            else:
                expanded.set(True)
                cert_btn.configure(text=f"▼ {len(certificates_list)} cert.")
            update_expanded_layout()
        
        if certificates_list:
            cert_btn = tk.Button(cert_frame, text=f"▶ {len(certificates_list)} cert.",
                               bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                               font=('Segoe UI', 9), relief='flat', cursor='hand2',
                               command=toggle_certs)
            cert_btn.pack(side='left')
            
            # Sadržaj certifikata (skriven po defaultu)
            for cert in certificates_list:
                cert_row = tk.Frame(cert_content, bg=COLORS['bg_dark'])
                cert_row.pack(fill='x', padx=(200, 10), pady=1)
                
                # Determine colors based on expiry
                is_expired = cert.get('expired', False)
                is_permanent = cert.get('permanent', False)
                
                # Normal color for bullet and certificate name (never red)
                tk.Label(cert_row, text="  •", bg=COLORS['bg_dark'], 
                        fg=COLORS['text_primary'], font=('Segoe UI', 9)).pack(side='left')
                
                # Format: izdavatelj - naziv certifikata (istječe: datum) or (trajno)
                izdavatelj = cert.get('izdavatelj', '')
                cert_name = cert.get('name', 'N/A')
                
                if izdavatelj:
                    display_name = f"{izdavatelj} - {cert_name}"
                else:
                    display_name = cert_name
                
                # Certificate name - always normal color
                tk.Label(cert_row, text=display_name, bg=COLORS['bg_dark'],
                        fg=COLORS['text_primary'], font=('Segoe UI', 9)).pack(side='left', padx=(5, 0))
                
                # Date text - only date is red if expired (datum isteka before today)
                if is_permanent:
                    # Just "trajno" - not colored red, normal color
                    tk.Label(cert_row, text=" (trajno)", bg=COLORS['bg_dark'],
                            fg=COLORS['text_primary'], font=('Segoe UI', 9, 'italic')).pack(side='left')
                elif cert['date']:
                    # Show "(istječe: " in normal color, then DATE in red if expired, then ")"
                    tk.Label(cert_row, text=" (istječe: ", bg=COLORS['bg_dark'],
                            fg=COLORS['text_primary'], font=('Segoe UI', 9, 'italic')).pack(side='left')
                    # Only the DATE is red if datum isteka is before today
                    date_color = COLORS['accent_red'] if cert.get('expired', False) else COLORS['text_primary']
                    tk.Label(cert_row, text=cert['date'], bg=COLORS['bg_dark'],
                            fg=date_color, font=('Segoe UI', 9, 'italic')).pack(side='left')
                    tk.Label(cert_row, text=")", bg=COLORS['bg_dark'],
                            fg=COLORS['text_primary'], font=('Segoe UI', 9, 'italic')).pack(side='left')
        else:
            tk.Label(cert_frame, text="-", width=10,
                    bg=COLORS['bg_card'], fg=COLORS['text_muted'],
                    font=('Segoe UI', 10)).pack(side='left')
        
        # Projekti - proširivi
        proj_frame = tk.Frame(row_frame, bg=COLORS['bg_card'])
        proj_frame.pack(side='left', padx=25)
        
        projects = emp.get('projects', [])
        
        def toggle_projects():
            if proj_expanded.get():
                proj_expanded.set(False)
                proj_btn.configure(text=f"▶ {len(projects)} proj.")
            else:
                proj_expanded.set(True)
                proj_btn.configure(text=f"▼ {len(projects)} proj.")
            update_expanded_layout()
        
        if projects:
            proj_btn = tk.Button(proj_frame, text=f"▶ {len(projects)} proj.",
                               bg=COLORS['bg_light'], fg=COLORS['accent_green'],
                               font=('Segoe UI', 9), relief='flat', cursor='hand2',
                               command=toggle_projects)
            proj_btn.pack(side='left')
            
            # Sadržaj projekata (skriven po defaultu) - bold labels, no icons, proper alignment
            for proj in projects:
                proj_row = tk.Frame(proj_content, bg=COLORS['bg_dark'])
                proj_row.pack(fill='x', padx=10, pady=2)
                
                # Separator
                tk.Label(proj_row, text="━" * 40, bg=COLORS['bg_dark'], 
                        fg=COLORS['border'], font=('Segoe UI', 8)).pack(anchor='w')
                
                # Naziv projekta - no icon, bold label
                name_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                name_row.pack(fill='x', anchor='w')
                tk.Label(name_row, text="Naziv projekta:", bg=COLORS['bg_dark'],
                        fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left')
                tk.Label(name_row, text=proj.get('name', 'N/A'), bg=COLORS['bg_dark'],
                        fg=COLORS['accent_cyan'], font=('Segoe UI', 9)).pack(side='left', padx=(5, 0))
                
                # Opis projekta - bold label
                desc_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                desc_row.pack(fill='x', anchor='w')
                tk.Label(desc_row, text="Opis projekta:", bg=COLORS['bg_dark'],
                        fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left', anchor='n')
                tk.Label(desc_row, text=proj.get('description', 'N/A'), bg=COLORS['bg_dark'],
                        fg=COLORS['text_primary'], font=('Segoe UI', 9), wraplength=350, justify='left').pack(side='left', padx=(5, 0), anchor='n')
                
                # Uloga na projektu - bold label
                role_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                role_row.pack(fill='x', anchor='w')
                tk.Label(role_row, text="Uloga na projektu:", bg=COLORS['bg_dark'],
                        fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left')
                tk.Label(role_row, text=proj.get('role', 'N/A'), bg=COLORS['bg_dark'],
                        fg=COLORS['accent_purple'], font=('Segoe UI', 9)).pack(side='left', padx=(5, 0))
                
                # Opis poslova - bold label
                if proj.get('opis_poslova'):
                    opis_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                    opis_row.pack(fill='x', anchor='w')
                    tk.Label(opis_row, text="Opis poslova:", bg=COLORS['bg_dark'],
                            fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left', anchor='n')
                    tk.Label(opis_row, text=proj.get('opis_poslova', ''), bg=COLORS['bg_dark'],
                            fg=COLORS['text_primary'], font=('Segoe UI', 9), wraplength=350, justify='left').pack(side='left', padx=(5, 0), anchor='n')
                
                # Datumi - bold labels
                duration = calculate_duration_months(proj.get('start_date'), proj.get('end_date'))
                dates_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                dates_row.pack(fill='x', anchor='w')
                tk.Label(dates_row, text="Početak:", bg=COLORS['bg_dark'],
                        fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left')
                tk.Label(dates_row, text=format_date(proj.get('start_date', '')), bg=COLORS['bg_dark'],
                        fg=COLORS['text_primary'], font=('Segoe UI', 9)).pack(side='left', padx=(5, 15))
                tk.Label(dates_row, text="Završetak:", bg=COLORS['bg_dark'],
                        fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left')
                tk.Label(dates_row, text=format_date(proj.get('end_date', '')), bg=COLORS['bg_dark'],
                        fg=COLORS['text_primary'], font=('Segoe UI', 9)).pack(side='left', padx=(5, 0))
                
                # Trajanje - bold label
                dur_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                dur_row.pack(fill='x', anchor='w')
                tk.Label(dur_row, text="Trajanje:", bg=COLORS['bg_dark'],
                        fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left')
                tk.Label(dur_row, text=f"{duration} mjeseci", bg=COLORS['bg_dark'],
                        fg=COLORS['accent_cyan'], font=('Segoe UI', 9)).pack(side='left', padx=(5, 0))
                
                # Vrijednost - bold label
                value = proj.get('value', 0)
                val_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                val_row.pack(fill='x', anchor='w')
                tk.Label(val_row, text="Vrijednost:", bg=COLORS['bg_dark'],
                        fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left')
                tk.Label(val_row, text=f"{value:,.2f} €", bg=COLORS['bg_dark'],
                        fg=COLORS['accent_yellow'], font=('Segoe UI', 9, 'bold')).pack(side='left', padx=(5, 0))
                
                # Ostalo - bold label
                if proj.get('ostalo'):
                    ostalo_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                    ostalo_row.pack(fill='x', anchor='w')
                    tk.Label(ostalo_row, text="Ostalo:", bg=COLORS['bg_dark'],
                            fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left', anchor='n')
                    tk.Label(ostalo_row, text=proj.get('ostalo', ''), bg=COLORS['bg_dark'],
                            fg=COLORS['text_primary'], font=('Segoe UI', 9), wraplength=350, justify='left').pack(side='left', padx=(5, 0), anchor='n')
                
                # Kontakt za verifikaciju - bold label, no icon
                contact_name = proj.get('contact_name', '')
                contact_email = proj.get('contact_email', '')
                contact_phone = proj.get('contact_phone', '')
                if contact_name or contact_email or contact_phone:
                    tk.Label(proj_row, text="Kontakt za verifikaciju:", bg=COLORS['bg_dark'],
                            fg=COLORS['accent_green'], font=('Segoe UI', 9, 'bold')).pack(anchor='w')
                    if contact_name:
                        cn_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                        cn_row.pack(fill='x', anchor='w', padx=(15, 0))
                        tk.Label(cn_row, text="Ime:", bg=COLORS['bg_dark'],
                                fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left')
                        tk.Label(cn_row, text=contact_name, bg=COLORS['bg_dark'],
                                fg=COLORS['text_primary'], font=('Segoe UI', 9)).pack(side='left', padx=(5, 0))
                    if contact_email:
                        ce_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                        ce_row.pack(fill='x', anchor='w', padx=(15, 0))
                        tk.Label(ce_row, text="E-mail:", bg=COLORS['bg_dark'],
                                fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left')
                        tk.Label(ce_row, text=contact_email, bg=COLORS['bg_dark'],
                                fg=COLORS['text_primary'], font=('Segoe UI', 9)).pack(side='left', padx=(5, 0))
                    if contact_phone:
                        cp_row = tk.Frame(proj_row, bg=COLORS['bg_dark'])
                        cp_row.pack(fill='x', anchor='w', padx=(15, 0))
                        tk.Label(cp_row, text="Telefon:", bg=COLORS['bg_dark'],
                                fg=COLORS['text_secondary'], font=('Segoe UI', 9, 'bold')).pack(side='left')
                        tk.Label(cp_row, text=contact_phone, bg=COLORS['bg_dark'],
                                fg=COLORS['text_primary'], font=('Segoe UI', 9)).pack(side='left', padx=(5, 0))
        else:
            tk.Label(proj_frame, text="-", width=10,
                    bg=COLORS['bg_card'], fg=COLORS['text_muted'],
                    font=('Segoe UI', 10)).pack(side='left')
    
    # Uklonjeno: create_single_employee_tab - sada se koriste tabovi za prikaz detalja zaposlenika
    # Uklonjeno: on_overview_employee_select - sada se koristi open_employee_details_window
    
    def open_employee_details_window(self, employee):
        """Otvori detalje zaposlenika u novom tabu"""
        # Check if tab for this employee already exists
        tab_name = f"👤 {employee['name']}"
        
        # Check for existing tab with same name
        for i in range(self.overview_notebook.index('end')):
            if self.overview_notebook.tab(i, 'text') == tab_name:
                # Tab already exists, select it
                self.overview_notebook.select(i)
                return
        
        # Create new tab for employee details
        emp_tab = tk.Frame(self.overview_notebook, bg=COLORS['bg_dark'])
        self.overview_notebook.add(emp_tab, text=tab_name)
        
        # Select the new tab
        self.overview_notebook.select(emp_tab)
        
        # Main content frame
        content = tk.Frame(emp_tab, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True)
        
        # Zaglavlje
        header = tk.Frame(content, bg=COLORS['bg_card'])
        header.pack(fill='x', padx=10, pady=10)
        
        avatar_colors = [COLORS['accent_cyan'], COLORS['accent_green'], 
                        COLORS['accent_purple'], COLORS['accent_orange']]
        avatar_color = avatar_colors[employee['id'] % len(avatar_colors)]
        initials = ''.join([n[0].upper() for n in employee['name'].split()[:2]])
        
        avatar = tk.Label(header, text=initials, font=('Segoe UI', 16, 'bold'),
                         bg=avatar_color, fg=COLORS['bg_dark'],
                         width=3, height=1)
        avatar.pack(side='left', padx=10)
        
        info_frame = tk.Frame(header, bg=COLORS['bg_card'])
        info_frame.pack(side='left', padx=10)
        
        tk.Label(info_frame, text=employee['name'],
                font=('Segoe UI', 14, 'bold'),
                bg=COLORS['bg_card'], fg=COLORS['text_primary']).pack(anchor='w')
        
        tk.Label(info_frame, text=f"{employee.get('position', '')} • {employee.get('department', '')}",
                font=('Segoe UI', 10),
                bg=COLORS['bg_card'], fg=COLORS['text_secondary']).pack(anchor='w')
        
        # Gumb za zatvaranje taba
        def close_tab():
            self.overview_notebook.forget(emp_tab)
        
        close_btn = tk.Button(header, text="✕ Zatvori tab", command=close_tab,
                             bg=COLORS['accent_red'], fg=COLORS['text_primary'],
                             font=('Segoe UI', 9, 'bold'), relief='flat', cursor='hand2')
        close_btn.pack(side='right', padx=10)
        
        # Inner notebook za detalje zaposlenika
        inner_notebook = ttk.Notebook(content)
        inner_notebook.pack(fill='both', expand=True, padx=10, pady=(0, 10))
        
        tab1 = tk.Frame(inner_notebook, bg=COLORS['bg_dark'])
        inner_notebook.add(tab1, text="📋 Osnovni podaci")
        self.create_basic_info_tab_readonly(tab1, employee)
        
        tab2 = tk.Frame(inner_notebook, bg=COLORS['bg_dark'])
        inner_notebook.add(tab2, text="📜 Certifikati")
        self.create_certificates_tab_readonly(tab2, employee)
        
        tab3 = tk.Frame(inner_notebook, bg=COLORS['bg_dark'])
        inner_notebook.add(tab3, text="📊 Projekti")
        self.create_projects_tab_readonly(tab3, employee)
        
        tab4 = tk.Frame(inner_notebook, bg=COLORS['bg_dark'])
        inner_notebook.add(tab4, text="📄 Dokumenti")
        self.create_documents_tab_readonly(tab4, employee)
        
        tab5 = tk.Frame(inner_notebook, bg=COLORS['bg_dark'])
        inner_notebook.add(tab5, text="💻 Oprema")
        self.create_equipment_tab_readonly(tab5, employee)
        
        tab6 = tk.Frame(inner_notebook, bg=COLORS['bg_dark'])
        inner_notebook.add(tab6, text="📝 Bilješke")
        self.create_notes_tab_readonly(tab6, employee)
    
    # Uklonjeno: show_overview_employee_details - sada se koristi open_employee_details_window s tabovima

# ============== READONLY TABS ZA PREGLED POJEDINOG ZAPOSLENIKA ==============
    def create_basic_info_tab_readonly(self, parent, employee):
        """Kreiraj tab s osnovnim podacima - SAMO ZA PREGLED"""
        canvas = tk.Canvas(parent, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable_frame.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Osobni podaci - BEZ GUMBA ZA UREĐIVANJE
        section1 = tk.LabelFrame(scrollable_frame, text=" 👤 Osobni podaci ",
                                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                                font=('Segoe UI', 12, 'bold'))
        section1.pack(fill='x', padx=20, pady=10)
        
        fields = [
            ("E-mail:", employee.get('email', '')),
            ("Mobitel:", employee.get('mobile', '')),
            ("Odjel:", employee.get('department', '')),
            ("Pozicija:", employee.get('position', '')),
            ("Datum početka rada:", format_date(employee.get('start_date', ''))),
        ]
        
        for label, value in fields:
            row = tk.Frame(section1, bg=COLORS['bg_dark'])
            row.pack(fill='x', padx=15, pady=5)
            tk.Label(row, text=label, width=20, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(row, text=value, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left')
        
        # Radno iskustvo
        section2 = tk.LabelFrame(scrollable_frame, text=" 📅 Radno iskustvo ",
                                bg=COLORS['bg_dark'], fg=COLORS['accent_green'],
                                font=('Segoe UI', 12, 'bold'))
        section2.pack(fill='x', padx=20, pady=10)
        
        company_exp = calculate_work_experience(employee.get('start_date', ''))
        
        # Parsiranje radnog staža (CS) za zbrajanje
        start = parse_date(employee.get('start_date', ''))
        cs_years, cs_months, cs_days = 0, 0, 0
        if start:
            today = datetime.now()
            cs_years = today.year - start.year
            cs_months = today.month - start.month
            cs_days = today.day - start.day
            if cs_days < 0:
                cs_months -= 1
                cs_days += 30
            if cs_months < 0:
                cs_years -= 1
                cs_months += 12
        
        # Izračunaj ukupni radni staž kao bez CS + CS
        total_years = employee.get('total_experience_years', 0) + cs_years
        total_months = employee.get('total_experience_months', 0) + cs_months
        total_days = employee.get('total_experience_days', 0) + cs_days
        # Normalizacija
        if total_days >= 30:
            total_months += total_days // 30
            total_days = total_days % 30
        if total_months >= 12:
            total_years += total_months // 12
            total_months = total_months % 12
        
        # Izračunaj radni staž (inf. sigurnost) kao bez CS + CS
        sec_years = employee.get('security_experience_years', 0) + cs_years
        sec_months = employee.get('security_experience_months', 0) + cs_months
        sec_days = employee.get('security_experience_days', 0) + cs_days
        # Normalizacija
        if sec_days >= 30:
            sec_months += sec_days // 30
            sec_days = sec_days % 30
        if sec_months >= 12:
            sec_years += sec_months // 12
            sec_months = sec_months % 12
        
        exp_fields = [
            ("Ukupni radni staž:", f"{total_years} god. {total_months} mj. {total_days} d."),
            ("Radni staž (CS):", company_exp),
            ("Radni staž (inf. sigurnost):", f"{sec_years} god. {sec_months} mj. {sec_days} d."),
        ]
        
        for label, value in exp_fields:
            row = tk.Frame(section2, bg=COLORS['bg_dark'])
            row.pack(fill='x', padx=15, pady=5)
            tk.Label(row, text=label, width=25, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(row, text=value, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left')
        
        # Kontakt za hitne slučajeve
        section3 = tk.LabelFrame(scrollable_frame, text=" 🚨 Kontakt za hitne slučajeve ",
                                bg=COLORS['bg_dark'], fg=COLORS['accent_red'],
                                font=('Segoe UI', 12, 'bold'))
        section3.pack(fill='x', padx=20, pady=10)
        
        emergency_fields = [
            ("Ime i prezime:", employee.get('emergency_contact', '')),
            ("Srodstvo:", employee.get('emergency_relation', '')),
            ("Telefon:", employee.get('emergency_phone', '')),
        ]
        
        for label, value in emergency_fields:
            row = tk.Frame(section3, bg=COLORS['bg_dark'])
            row.pack(fill='x', padx=15, pady=5)
            tk.Label(row, text=label, width=20, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(row, text=value, anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left')
    
    def create_certificates_tab_readonly(self, parent, employee):
        """Kreiraj tab s certifikatima - SAMO ZA PREGLED (TablicaCertifikata.xlsx ili Copy of TablicaCertifikata.xlsx)"""
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=20)
        
        tk.Label(content, text="📜 Popis certifikata",
                font=('Segoe UI', 14, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(0, 10))
        
        # Generiraj naziv sheeta za zaposlenika (npr. "G. Grgic")
        employee_name = employee.get('name', '')
        sheet_name = get_sheet_name_for_employee(employee_name)
        
        tk.Label(content, text=f"📋 Sheet: {sheet_name}",
                font=('Segoe UI', 11),
                bg=COLORS['bg_dark'], fg=COLORS['accent_green']).pack(anchor='w', pady=(0, 10))
        
        # Putanja do Excel datoteke TablicaCertifikata u mapi certifikati
        # Traži redom: TablicaCertifikata.xlsx, Copy of TablicaCertifikata.xlsx
        certificates_folder = "certifikati"
        excel_files = ["TablicaCertifikata.xlsx", "Copy of TablicaCertifikata.xlsx"]
        excel_path = None
        
        # Pronađi prvu dostupnu datoteku
        for excel_file in excel_files:
            path = os.path.join(certificates_folder, excel_file)
            if os.path.exists(path):
                excel_path = path
                break
        
        if excel_path:
            tk.Label(content, text=f"📁 Datoteka: {excel_path}",
                    font=('Segoe UI', 10),
                    bg=COLORS['bg_dark'], fg=COLORS['accent_green']).pack(anchor='w', pady=(0, 10))
            
            try:
                import pandas as pd
                try:
                    df = pd.read_excel(excel_path, sheet_name=sheet_name)
                except ValueError:
                    tk.Label(content, text=f"⚠️ Sheet '{sheet_name}' nije pronađen.",
                            bg=COLORS['bg_dark'], fg=COLORS['accent_orange']).pack(pady=20)
                    return
                
                table_frame = tk.Frame(content, bg=COLORS['bg_dark'])
                table_frame.pack(fill='both', expand=True)
                
                columns = list(df.columns)
                tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=12)
                
                h_scroll = ttk.Scrollbar(table_frame, orient='horizontal', command=tree.xview)
                tree.configure(xscrollcommand=h_scroll.set)
                v_scroll = ttk.Scrollbar(table_frame, orient='vertical', command=tree.yview)
                tree.configure(yscrollcommand=v_scroll.set)
                
                for col in columns:
                    tree.heading(col, text=col)
                    max_width = max(len(str(col)) * 10, 100)
                    for _, row in df.iterrows():
                        cell_width = len(str(row[col])) * 8 if pd.notna(row[col]) else 0
                        max_width = max(max_width, cell_width)
                    tree.column(col, width=min(max_width, 250), anchor='w')
                
                # Find column with expiry date
                datum_col_idx = None
                for i, col in enumerate(df.columns):
                    col_lower = str(col).lower()
                    if 'istek' in col_lower or 'expir' in col_lower or 'valid' in col_lower:
                        datum_col_idx = i
                        break
                
                # If no specific column found, use second column as fallback
                if datum_col_idx is None and len(df.columns) > 1:
                    datum_col_idx = 1
                
                # Configure tag for expired certificates - TEXT COLOR instead of row
                tree.tag_configure('expired', foreground='#ff4757')
                tree.tag_configure('valid', foreground=COLORS['text_primary'])
                
                today = datetime.now().date()
                
                # Popuni tablicu podacima
                for idx, row in df.iterrows():
                    values = list(row)
                    
                    # Check if certificate is expired
                    row_tag = 'valid'
                    if datum_col_idx is not None:
                        try:
                            datum_val = row.iloc[datum_col_idx]
                            if pd.notna(datum_val):
                                cert_date = None
                                # Try to parse the date
                                if hasattr(datum_val, 'to_pydatetime'):
                                    cert_date = datum_val.to_pydatetime().date()
                                elif isinstance(datum_val, datetime):
                                    cert_date = datum_val.date()
                                elif hasattr(datum_val, 'date') and callable(datum_val.date):
                                    cert_date = datum_val.date()
                                else:
                                    # Try parsing string
                                    date_str = str(datum_val).strip()
                                    for fmt in ['%d.%m.%Y', '%Y-%m-%d', '%d/%m/%Y', '%d.%m.%Y.']:
                                        try:
                                            cert_date = datetime.strptime(date_str, fmt).date()
                                            break
                                        except:
                                            pass
                                
                                if cert_date and cert_date < today:
                                    row_tag = 'expired'
                        except Exception as e:
                            pass
                    
                    # Convert values to strings for display
                    display_values = [str(v) if pd.notna(v) else '' for v in values]
                    tree.insert('', 'end', values=display_values, tags=(row_tag,))
                
                tree.pack(side='left', fill='both', expand=True)
                v_scroll.pack(side='right', fill='y')
                h_scroll.pack(side='bottom', fill='x')
                
                tree.bind('<MouseWheel>', lambda e: tree.yview_scroll(int(-1*(e.delta/120)), "units"))
            except ImportError:
                tk.Label(content, text="⚠️ Potrebno instalirati pandas i openpyxl",
                        bg=COLORS['bg_dark'], fg=COLORS['accent_orange']).pack(pady=20)
            except Exception as e:
                tk.Label(content, text=f"⚠️ Greška pri učitavanju: {str(e)}",
                        bg=COLORS['bg_dark'], fg=COLORS['accent_red']).pack(pady=20)
        else:
            tk.Label(content, text="TablicaCertifikata.xlsx nije pronađena",
                    bg=COLORS['bg_dark'], fg=COLORS['text_muted']).pack(pady=20)
            tk.Label(content, 
                    text=f"Stavite datoteku 'TablicaCertifikata.xlsx' u mapu 'certifikati'.\nSheet: '{sheet_name}'",
                    font=('Segoe UI', 10),
                    bg=COLORS['bg_dark'], fg=COLORS['text_muted']).pack(pady=5)
    
    def create_projects_tab_readonly(self, parent, employee):
        """Kreiraj tab s projektima - SAMO ZA PREGLED"""
        canvas = tk.Canvas(parent, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable_frame.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        if not employee.get('projects'):
            tk.Label(scrollable_frame, text="Nema projekata",
                    bg=COLORS['bg_dark'], fg=COLORS['text_muted'],
                    font=('Segoe UI', 12)).pack(pady=20)
            return
        
        for project in employee.get('projects', []):
            proj_frame = tk.LabelFrame(scrollable_frame, 
                                      text=f" 📊 {project.get('name', 'Projekt')} ",
                                      bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                                      font=('Segoe UI', 11, 'bold'))
            proj_frame.pack(fill='x', padx=20, pady=5)
            
            duration = calculate_duration_months(project.get('start_date'), project.get('end_date'))
            
            info = tk.Frame(proj_frame, bg=COLORS['bg_dark'])
            info.pack(fill='x', padx=15, pady=10)
            
            # Opis projekta
            desc_row = tk.Frame(info, bg=COLORS['bg_dark'])
            desc_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(desc_row, text="Opis projekta:", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(desc_row, text=project.get('description', ''), anchor='w', justify='left',
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10), wraplength=400).pack(side='left', padx=(5, 0))
            
            # Uloga na projektu
            role_row = tk.Frame(info, bg=COLORS['bg_dark'])
            role_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(role_row, text="Uloga na projektu:", anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(role_row, text=project.get('role', ''), anchor='w',
                    bg=COLORS['bg_dark'], fg=COLORS['accent_purple'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left', padx=(5, 0))
            
            # Opis poslova
            if project.get('opis_poslova'):
                opis_poslova_row = tk.Frame(info, bg=COLORS['bg_dark'])
                opis_poslova_row.pack(fill='x', pady=2, anchor='w')
                tk.Label(opis_poslova_row, text="Opis poslova:", anchor='w',
                        bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                        font=('Segoe UI', 10)).pack(side='left')
                tk.Label(opis_poslova_row, text=project.get('opis_poslova', ''), anchor='w', justify='left',
                        bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                        font=('Segoe UI', 10), wraplength=400).pack(side='left', padx=(5, 0))
            
            # Datumi
            dates_row = tk.Frame(info, bg=COLORS['bg_dark'])
            dates_row.pack(fill='x', pady=2)
            tk.Label(dates_row, text="Početak:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(dates_row, text=format_date(project.get('start_date', '')),
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10)).pack(side='left', padx=(5, 20))
            tk.Label(dates_row, text="Završetak:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(dates_row, text=format_date(project.get('end_date', '')),
                    bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                    font=('Segoe UI', 10)).pack(side='left', padx=(5, 0))
            
            # Trajanje
            duration_row = tk.Frame(info, bg=COLORS['bg_dark'])
            duration_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(duration_row, text="Trajanje:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(duration_row, text=f"{duration} mjeseci",
                    bg=COLORS['bg_dark'], fg=COLORS['accent_cyan'],
                    font=('Segoe UI', 10, 'bold')).pack(side='left', padx=(5, 0))
            
            # Vrijednost
            value_row = tk.Frame(info, bg=COLORS['bg_dark'])
            value_row.pack(fill='x', pady=2, anchor='w')
            tk.Label(value_row, text="Vrijednost:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                    font=('Segoe UI', 10)).pack(side='left')
            tk.Label(value_row, text=f"{project.get('value', 0):,.2f} €",
                    bg=COLORS['bg_dark'], fg=COLORS['accent_yellow'],
                    font=('Segoe UI', 12, 'bold')).pack(side='left', padx=(5, 0))
            
            # Ostalo
            if project.get('ostalo'):
                ostalo_row = tk.Frame(info, bg=COLORS['bg_dark'])
                ostalo_row.pack(fill='x', pady=2, anchor='w')
                tk.Label(ostalo_row, text="Ostalo:", bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                        font=('Segoe UI', 10)).pack(side='left')
                tk.Label(ostalo_row, text=project.get('ostalo', ''),
                        bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                        font=('Segoe UI', 10), wraplength=400, justify='left').pack(side='left', padx=(5, 0))
            
            # Kontakt
            contact_frame = tk.LabelFrame(proj_frame, text=" 📞 Kontakt za verifikaciju ",
                                         bg=COLORS['bg_dark'], fg=COLORS['accent_green'],
                                         font=('Segoe UI', 10))
            contact_frame.pack(fill='x', padx=15, pady=(5, 10))
            
            contact_info = tk.Frame(contact_frame, bg=COLORS['bg_dark'])
            contact_info.pack(fill='x', padx=10, pady=10)
            
            for label, value in [("Ime:", project.get('contact_name', '')),
                                ("E-mail:", project.get('contact_email', '')),
                                ("Telefon:", project.get('contact_phone', ''))]:
                row = tk.Frame(contact_info, bg=COLORS['bg_dark'])
                row.pack(fill='x', pady=2)
                tk.Label(row, text=label, width=10, anchor='w',
                        bg=COLORS['bg_dark'], fg=COLORS['text_secondary'],
                        font=('Segoe UI', 10)).pack(side='left')
                tk.Label(row, text=value, bg=COLORS['bg_dark'], fg=COLORS['text_primary'],
                        font=('Segoe UI', 10)).pack(side='left')
    
    def create_documents_tab_readonly(self, parent, employee):
        """Kreiraj tab s dokumentima - SAMO ZA PREGLED s gumbima za preuzimanje i pregled"""
        canvas = tk.Canvas(parent, bg=COLORS['bg_dark'], highlightthickness=0)
        scrollbar = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=COLORS['bg_dark'])
        
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        scrollable_frame.bind('<MouseWheel>', lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        doc_types = ['Životopis', 'Diploma', 'Certifikat', 'Ugovor', 'Izjava', 'Ostalo']
        
        for doc_type in doc_types:
            docs = [d for d in employee.get('documents', []) if d.get('type') == doc_type]
            
            section_frame = tk.Frame(scrollable_frame, bg=COLORS['bg_dark'])
            section_frame.pack(fill='x', padx=20, pady=5)
            
            header = tk.Frame(section_frame, bg=COLORS['bg_light'], cursor='hand2')
            header.pack(fill='x')
            
            expanded = tk.BooleanVar(value=False)
            
            def toggle_section(content_frame, arrow_label, exp_var):
                if exp_var.get():
                    content_frame.pack_forget()
                    arrow_label.configure(text="▶")
                    exp_var.set(False)
                else:
                    content_frame.pack(fill='x', pady=5)
                    arrow_label.configure(text="▼")
                    exp_var.set(True)
            
            arrow = tk.Label(header, text="▶", bg=COLORS['bg_light'],
                           fg=COLORS['accent_cyan'], font=('Segoe UI', 12, 'bold'))
            arrow.pack(side='left', padx=10, pady=10)
            
            # Blue color for document categories
            type_label = tk.Label(header, text=f"{doc_type} ({len(docs)})",
                                 bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                                 font=('Segoe UI', 11, 'bold'))
            type_label.pack(side='left', pady=10)
            
            content = tk.Frame(section_frame, bg=COLORS['bg_card'])
            
            for widget in [header, arrow, type_label]:
                widget.bind('<Button-1>', lambda e, c=content, a=arrow, ev=expanded: toggle_section(c, a, ev))
            
            if docs:
                for doc in docs:
                    doc_row = tk.Frame(content, bg=COLORS['bg_card'])
                    doc_row.pack(fill='x', padx=10, pady=5)
                    
                    icon = "🔗" if doc.get('is_sharepoint') else "📄"
                    tk.Label(doc_row, text=icon, bg=COLORS['bg_card'],
                            fg=COLORS['accent_cyan'], font=('Segoe UI', 12)).pack(side='left')
                    tk.Label(doc_row, text=doc.get('name', 'Bez naziva'),
                            bg=COLORS['bg_card'], fg=COLORS['text_primary'],
                            font=('Segoe UI', 10)).pack(side='left', padx=10)
                    
                    # Gumb za preuzimanje
                    tk.Button(doc_row, text="⬇️ Preuzmi", 
                             command=lambda d=doc: self.download_document(d),
                             bg=COLORS['bg_light'], fg=COLORS['accent_green'],
                             font=('Segoe UI', 9), relief='flat', cursor='hand2').pack(side='right', padx=2)
                    
                    # Gumb za pregled
                    tk.Button(doc_row, text="👁️ Pregled", 
                             command=lambda d=doc: self.preview_document(d),
                             bg=COLORS['bg_light'], fg=COLORS['accent_cyan'],
                             font=('Segoe UI', 9), relief='flat', cursor='hand2').pack(side='right', padx=2)
            else:
                tk.Label(content, text="Nema dokumenata", 
                        bg=COLORS['bg_card'], fg=COLORS['text_muted'],
                        font=('Segoe UI', 10, 'italic')).pack(pady=10)
    
    def create_equipment_tab_readonly(self, parent, employee):
        """Kreiraj tab s opremom - SAMO ZA PREGLED"""
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)
        
        columns = ('Naziv', 'Serijski broj', 'Datum dodjele', 'Status', 'Napomene')
        tree = ttk.Treeview(content, columns=columns, show='headings', height=10)
        
        for col in columns:
            tree.heading(col, text=col)
        tree.column('Naziv', width=180)
        tree.column('Serijski broj', width=130)
        tree.column('Datum dodjele', width=110)
        tree.column('Status', width=100)
        tree.column('Napomene', width=180)
        
        for eq in employee.get('equipment', []):
            status = eq.get('status', 'Zaduženo')
            tag = 'active' if status == 'Zaduženo' else 'returned'
            tree.insert('', 'end', values=(
                eq.get('name', ''),
                eq.get('serial', ''),
                format_date(eq.get('date', '')),
                status,
                eq.get('notes', '')
            ), tags=(tag,))
        
        tree.tag_configure('active', foreground=COLORS['accent_green'])
        tree.tag_configure('returned', foreground=COLORS['accent_orange'])
        
        tree.pack(fill='both', expand=True)
        tree.bind('<MouseWheel>', lambda e: tree.yview_scroll(int(-1*(e.delta/120)), "units"))
    
    def create_notes_tab_readonly(self, parent, employee):
        """Kreiraj tab s bilješkama - SAMO ZA PREGLED"""
        content = tk.Frame(parent, bg=COLORS['bg_dark'])
        content.pack(fill='both', expand=True, padx=20, pady=10)
        
        tk.Label(content, text="📝 Bilješke o zaposleniku", 
                font=('Segoe UI', 12, 'bold'),
                bg=COLORS['bg_dark'], fg=COLORS['accent_cyan']).pack(anchor='w', pady=(0, 10))
        
        notes_text = tk.Text(content, bg=COLORS['bg_light'],
                            fg=COLORS['text_primary'],
                            font=('Segoe UI', 11),
                            relief='flat', wrap='word',
                            state='normal')
        notes_text.pack(fill='both', expand=True)
        notes_text.insert('1.0', employee.get('notes', ''))
        notes_text.configure(state='disabled')  # Onemogući uređivanje
        notes_text.bind('<MouseWheel>', lambda e: notes_text.yview_scroll(int(-1*(e.delta/120)), "units"))

# ============== POKRETANJE APLIKACIJE ==============
if __name__ == "__main__":
    print("Pokretanje aplikacije...")
    
    # Update Excel files before starting the app
    if WIN32COM_AVAILABLE:
        print("[INFO] Ažuriram Excel datoteke prije pokretanja...")
        update_excel_files_before_start()
    else:
        print("[INFO] win32com nije dostupan - preskačem ažuriranje Excel datoteka.")
        print("[INFO] Za omogućavanje ove funkcionalnosti, instalirajte: pip install pywin32")
    
    root = tk.Tk()
    
    # Postavi ikonu ako postoji
    try:
        if sys.platform == 'win32':
            root.iconbitmap('icon.ico')
    except:
        pass
    
    app = EmployeeManagementApp(root)
    
    # Start maximized
    root.state('zoomed')
    
    # Enable global mouse wheel scrolling
    def on_mousewheel(event):
        """Handle mouse wheel scrolling on all widgets"""
        widget = event.widget
        # Find the nearest scrollable parent
        while widget:
            if isinstance(widget, (tk.Canvas, tk.Listbox, tk.Text)):
                widget.yview_scroll(int(-1*(event.delta/120)), "units")
                return "break"
            elif isinstance(widget, ttk.Treeview):
                widget.yview_scroll(int(-1*(event.delta/120)), "units")
                return "break"
            try:
                widget = widget.master
            except:
                break
        return None
    
    # Bind mouse wheel to root window
    root.bind_all('<MouseWheel>', on_mousewheel)
    
    # For Linux systems
    root.bind_all('<Button-4>', lambda e: on_mousewheel(type('Event', (), {'widget': e.widget, 'delta': 120})()))
    root.bind_all('<Button-5>', lambda e: on_mousewheel(type('Event', (), {'widget': e.widget, 'delta': -120})()))
    
    root.mainloop()
