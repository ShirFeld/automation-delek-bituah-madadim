#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
מתחבר לאתר פז, 
שולף מחירי דלק (95, 98, נפט, סולר), 
יוצר קובץ KNE בגרסת Access 2000
"""

from bs4 import BeautifulSoup
import tkinter as tk
from tkinter import ttk, messagebox
import threading
from datetime import datetime
import os
import requests
import config


def _report_failure(reason):
    """פותח את חלון הלוג באפליקציה (אם רצים מתוכה)"""
    try:
        import app_logging
        app_logging.report_failure(reason)
    except Exception:
        print(f"ERROR: {reason}")
try:
    import win32com.client
    HAS_WIN32COM = True
except ImportError:
    HAS_WIN32COM = False

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
import time

PAZ_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "he-IL,he;q=0.9,en-US;q=0.8,en;q=0.7",
}


MIGDAL_API_HEADERS = {
    "User-Agent": PAZ_HEADERS["User-Agent"],
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "he,en-US;q=0.9,en;q=0.8",
    "Origin": "https://migdal-webpages.energy-apps.org",
    "Referer": "https://migdal-webpages.energy-apps.org/",
}

# ComponentTypeId ב-API של מגדל: 10 = בנזין 95 בשירות עצמי (11 = שירות מלא)
MIGDAL_SELF_SERVICE_COMPONENT_ID = 10


def _fetch_paz_html_http():
    """שליפת מחירון פז ב-HTTP. Selenium headless נחסם ב-Radware CAPTCHA."""
    print("Fetching Paz price list via HTTP...")
    response = requests.get(config.PAZ_URL, timeout=20, headers=PAZ_HEADERS)
    response.raise_for_status()
    return response.text


def _format_par_dlk_first_price(value):
    """
    הערך הראשון אחרי התאריך ב-par_dlk (עמודה 6 מימין):
    3 ספרות -> ' XXX' (רווח אחרי הסימון), 4 ספרות -> 'XXXX' (צמוד לסימון).
    """
    n = int(value)
    if n >= 1000:
        return f"{n:4d}"
    return f" {n:3d}"


def _effective_date_from_fuel_data(fuel_data):
    """
    מפרסר את תאריך «תקף מ» מנתוני פז (dd/mm/yyyy).
    אם הפרסור נכשל — מחזיר את התאריך של היום.
    """
    if fuel_data:
        date_text = (fuel_data[0].get('date') or '').strip()
        try:
            return datetime.strptime(date_text, '%d/%m/%Y')
        except (ValueError, TypeError):
            pass
    return datetime.now()


class ModernFuelScraper:
    def __init__(self):
        self.root = tk.Tk()
        self.setup_modern_ui()
        self.target_fuels = [
            "בנ\"ע 95",
            "בנ\"ע סופר 98", 
            "נפט",
            "סולר-תחבורה"
        ]
        self.driver = None
        
    def setup_modern_ui(self):
        """הגדרת ממשק משתמש מודרני בסגנון Windows 11"""
        self.root.title("שליפת מחירי דלק - אתר פז")
        self.root.geometry("700x500")  # הגדלת החלון
        self.root.configure(bg='#f0f0f0')
        
        # הגדרת חלון במרכז המסך
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
        
    
        self.colors = {
            'primary': '#FFB900',  # צהוב יפה
            'primary_hover': '#E6A500',  # צהוב כהה יותר
            'background': '#f0f0f0',
            'surface': '#ffffff',
            'text': '#323130',
            'text_secondary': '#605e5c'
        }
        
        # הגדרת פונט מודרני
        self.fonts = {
            'title': ('Segoe UI', 18, 'bold'),
            'subtitle': ('Segoe UI', 12),
            'button': ('Segoe UI', 10),
            'text': ('Segoe UI', 9)
        }
        
        self.create_header()
        self.create_main_content()
        self.create_footer()
        
    def create_header(self):
        """יצירת כותרת העליונה"""
        header_frame = tk.Frame(self.root, bg=self.colors['primary'], height=100)  # הגדלה ל-100
        header_frame.pack(fill='x', padx=0, pady=0)
        header_frame.pack_propagate(False)
        
        # תיאור ואייקון (מימין לשמאל)
        title_frame = tk.Frame(header_frame, bg=self.colors['primary'])
        title_frame.pack(side='right', fill='both', expand=True, pady=15)
        
        title_label = tk.Label(
            title_frame,
            text="שליפת מחירי דלק",
            font=self.fonts['title'],
            bg=self.colors['primary'],
            fg='black'  # שחור על רקע צהוב
        )
        title_label.pack(anchor='e')  # מיישר לימין
        
        subtitle_label = tk.Label(
            title_frame,
            text="מאתר פז",
            font=self.fonts['subtitle'],
            bg=self.colors['primary'],
            fg='#2d2d2d'  # אפור כהה על רקע צהוב
        )
        subtitle_label.pack(anchor='e')  # מיישר לימין
        
        # אייקון
        icon_label = tk.Label(
            header_frame, 
            text="⛽", 
            font=('Segoe UI Emoji', 32),
            bg=self.colors['primary'],
            fg='black'  # שחור על רקע צהוב
        )
        icon_label.pack(side='right', padx=20, pady=15)
        
    def create_main_content(self):
        """יצירת תוכן מרכזי"""
        main_frame = tk.Frame(self.root, bg=self.colors['background'])
        main_frame.pack(fill='both', expand=True, padx=(15, 0), pady=10)  # ללא רווח מימין כלל
        
        # כרטיס מידע (ללא שטח ריק)
        info_card = tk.Frame(main_frame, bg=self.colors['surface'], relief='flat', bd=0)
        info_card.pack(fill='x', pady=(0, 10))  # פחות רווח
        
        # הוספת צל עדין (סימולציה)
        shadow_frame = tk.Frame(main_frame, bg='#d0d0d0', height=2)
        shadow_frame.place(in_=info_card, x=2, y=2, relwidth=1, relheight=1)
        info_card.lift()
        
        # נקבל את התאריך הנוכחי לתצוגה
        current_date = datetime.now().strftime("%d/%m/%Y")
        
        info_label = tk.Label(
            info_card,
            text=f"התוכנה תחלץ מחירים לתאריך ה-{current_date} עבור המוצרים הבאים\n• בנ\"ע 95\n• בנ\"ע סופר 98\n• נפט\n• סולר-תחבורה",
            font=self.fonts['text'],
            bg=self.colors['surface'],
            fg=self.colors['text'],
            justify='right',
            padx=10,  # עוד פחות רווח
            pady=8    # עוד פחות רווח
        )
        info_label.pack(fill='x')
        
        # כפתור ראשי
        self.start_button = tk.Button(
            main_frame,
            text="התחל שליפת נתונים",
            font=self.fonts['button'],
            bg=self.colors['primary'],
            fg='black',  # שחור על רקע צהוב
            relief='flat',
            bd=0,
            padx=30,
            pady=10,
            cursor='hand2',
            command=self.start_scraping
        )
        self.start_button.pack(pady=3)  # עוד פחות רווח
        
        # הוספת אפקט hover
        self.start_button.bind('<Enter>', lambda e: self.start_button.config(bg=self.colors['primary_hover']))
        self.start_button.bind('<Leave>', lambda e: self.start_button.config(bg=self.colors['primary']))
        
        # אזור טקסט לתוצאות
        result_frame = tk.Frame(main_frame, bg=self.colors['surface'])
        result_frame.pack(fill='both', expand=True, pady=(3, 0))  # עוד פחות רווח
        
        # כותרת לתוצאות
        result_title = tk.Label(
            result_frame,
            text=":תוצאות",
            font=('Segoe UI', 11, 'bold'),
            bg=self.colors['surface'],
            fg=self.colors['text']
        )
        result_title.pack(anchor='e', padx=(10, 0), pady=(10, 5))  # מיישר לימין, ללא רווח מימין
        
        # טבלת תוצאות יפה
        table_frame = tk.Frame(result_frame)
        table_frame.pack(fill='both', expand=True, padx=(10, 0), pady=(0, 10))  # ללא רווח מימין
        
        # יצירת טבלה עם עמודות (סדר מימין לשמאל: מוצר, מחיר, תאריך)
        columns = ('תאריך', 'מחיר', 'מוצר')  # הפוך הסדר
        self.result_table = ttk.Treeview(table_frame, columns=columns, show='headings', height=8)
        
        # הגדרת style לטבלה (מרווח אחיד)
        style = ttk.Style()
        style.configure("Treeview", font=self.fonts['text'])
        style.configure("Treeview.Heading", font=('Segoe UI', 10, 'bold'))
        
        # הגדרת כותרות עמודות
        self.result_table.heading('מוצר', text='מוצר', anchor='e')
        self.result_table.heading('מחיר', text='(₪) מחיר', anchor='center')  # הסוגריים משמאל
        self.result_table.heading('תאריך', text='תאריך', anchor='center')
        
        # הגדרת רוחב עמודות (3 ס"מ בין עמודות = 114 פיקסל)
        self.result_table.column('מוצר', width=170, anchor='e')
        self.result_table.column('מחיר', width=170, anchor='center')  
        self.result_table.column('תאריך', width=170, anchor='center')
        
        # סקרולבר לטבלה
        table_scrollbar = ttk.Scrollbar(table_frame, orient='vertical', command=self.result_table.yview)
        self.result_table.config(yscrollcommand=table_scrollbar.set)
        
        self.result_table.pack(side='right', fill='both', expand=True)
        table_scrollbar.pack(side='right', fill='y')
        
    def create_footer(self):
        """יצירת כותרת תחתונה"""
        footer_frame = tk.Frame(self.root, bg=self.colors['background'], height=30)
        footer_frame.pack(fill='x', side='bottom')
        footer_frame.pack_propagate(False)
        
        self.status_label = tk.Label(
            footer_frame,
            text="מוכן לעבודה",
            font=self.fonts['text'],
            bg=self.colors['background'],
            fg=self.colors['text_secondary']
        )
        self.status_label.pack(side='right', padx=20, pady=5)  # מיישר לימין
        
    def update_status(self, message):
        """עדכון הודעת סטטוס"""
        try:
            if hasattr(self, 'status_label') and self.status_label.winfo_exists():
                self.status_label.config(text=message)
            if hasattr(self, 'root') and self.root.winfo_exists():
                self.root.update()
        except:
            pass  # האלמנטים כבר לא קיימים
    
    def setup_driver(self):
        """הגדרת דפדפן Selenium"""
        try:
            chrome_options = Options()
            chrome_options.add_argument('--headless=new')
            chrome_options.add_argument('--disable-gpu')
            chrome_options.add_argument('--no-sandbox')
            chrome_options.add_argument('--disable-dev-shm-usage')
            chrome_options.add_argument('--window-size=1920,1080')
            chrome_options.add_argument('--disable-blink-features=AutomationControlled')
            chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
            chrome_options.add_experimental_option('useAutomationExtension', False)
            chrome_options.add_argument(
                'user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
                'AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36'
            )
            
            service = Service(ChromeDriverManager().install())
            self.driver = webdriver.Chrome(service=service, options=chrome_options)
            
            # הסרת זיהוי webdriver
            self.driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
            
            return True
        except Exception as e:
            print(f"ERROR: browser setup failed: {str(e)}")
            return False
    
    def close_driver(self):
        """סגירת הדפדפן"""
        if self.driver:
            try:
                self.driver.quit()
            except:
                pass
            self.driver = None
    
    def scrape_self_service_price(self, month, year):
        """שליפת מחיר שירות עצמי מאתר delekulator"""
        try:
            # הגדרת דפדפן אם עדיין לא הוגדר
            driver_was_none = self.driver is None
            if driver_was_none:
                if not self.setup_driver():
                    print("ERROR: browser setup failed (self-service price)")
                    return None
            
            print(f"Fetching self-service price for {month}/{year}...")
            
            # גלישה לאתר delekulator - משתמש בURL מקובץ הקונפיג
            url = config.DELEKULATOR_URL
            self.driver.get(url)
            
            # המתנה לטעינת העמוד
            time.sleep(3)
            
            # קבלת תוכן העמוד
            page_source = self.driver.page_source
            soup = BeautifulSoup(page_source, 'html.parser')
            
            # חיפוש השורה "שירות עצמי: YYYY/MM - X.XX ₪"
            # נחפש את הפורמט הספציפי
            search_pattern = f"שירות עצמי: {year}/{month:02d}"
            print(f"Searching for pattern: '{search_pattern}'")
            
            # חיפוש בכל הטקסט
            text_content = soup.get_text()
            
            # חיפוש השורה המתאימה
            for line in text_content.split('\n'):
                line = line.strip()
                if search_pattern in line:
                    print(f"Found line: {line}")
                    # פרסור: "שירות עצמי: 2025/10 – 7.29 ₪"
                    # נחפש את המספר אחרי המקף
                    import re
                    # חיפוש מספר עשרוני אחרי המקף (כולל סוגים שונים של מקפים)
                    match = re.search(r'[-–—]\s*(\d+\.\d+)', line)
                    if match:
                        price = float(match.group(1))
                        print(f"OK: self-service price found: {price}")
                        return price
            
            print(f"WARNING: no self-service price found for {month}/{year}")
            return None
            
        except Exception as e:
            print(f"ERROR: failed to fetch self-service price: {str(e)}")
            return None
        finally:
            # אם יצרנו דפדפן חדש, נסגור אותו
            if driver_was_none and self.driver:
                self.close_driver()

    def fetch_migdal_api_self_service_price(self, effective_date):
        """
        שליפת מחיר שירות עצמי מה-API של מגדל — רק למחיר שה-PriceDate שלו תואם בדיוק לתאריך המבוקש.
        מחזיר None אם אין מחיר לתאריך; זורק חריגה אם ה-API לא זמין.
        """
        print(f"Fetching self-service price from Migdal API for {effective_date.strftime('%d/%m/%Y')}...")
        response = requests.get(config.MIGDAL_FUEL_API_URL, timeout=20, headers=MIGDAL_API_HEADERS)
        response.raise_for_status()
        target = effective_date.strftime('%Y-%m-%d')
        for item in response.json():
            if item.get('ComponentTypeId') == MIGDAL_SELF_SERVICE_COMPONENT_ID \
                    and str(item.get('PriceDate', ''))[:10] == target:
                price = float(item['PriceValue'])
                print(f"Migdal API: {price} for {target}")
                return price
        print(f"WARNING: Migdal API has no self-service price for {target}")
        return None

    def get_migdal_self_service_price(self, effective_date):
        """מחיר שירות עצמי ממגדל: קודם API, ואם ה-API נכשל — קריאת העמוד ב-Selenium"""
        try:
            return self.fetch_migdal_api_self_service_price(effective_date)
        except Exception as e:
            print(f"WARNING: Migdal API failed ({e}) - falling back to reading the page...")
            return self.scrape_migdal_self_service_price(effective_date)

    def scrape_migdal_self_service_price(self, effective_date):
        """שליפת מחיר שירות עצמי מעמוד מגדל (גיבוי ל-API) — רק אם «החל מ» תואם בדיוק לתאריך המבוקש"""
        import re
        try:
            driver_was_none = self.driver is None
            if driver_was_none:
                if not self.setup_driver():
                    print("ERROR: browser setup failed (Migdal self-service price)")
                    return None

            print(f"Fetching self-service price from Migdal website for {effective_date.strftime('%d/%m/%Y')}...")
            self.driver.get(config.MIGDAL_FUEL_URL)

            # "מחיר בשירות עצמי 7.35 ₪ החל מ - 1.11.26"
            pattern = re.compile(
                r'מחיר בשירות עצמי\s*(\d+\.\d+)\s*₪\s*החל מ\s*[-–—]\s*(\d{1,2})\.(\d{1,2})\.(\d{2,4})'
            )
            match = None
            for _ in range(20):  # העמוד נטען ב-JS — ממתינים עד שהמחיר מופיע
                text = BeautifulSoup(self.driver.page_source, 'html.parser').get_text(' ')
                match = pattern.search(' '.join(text.split()))
                if match:
                    break
                time.sleep(1)

            if not match:
                print("WARNING: no self-service price found on Migdal website")
                return None

            price = float(match.group(1))
            day, month, year = int(match.group(2)), int(match.group(3)), int(match.group(4))
            if year < 100:
                year += 2000
            print(f"Migdal: {price} effective from {day}/{month}/{year}")

            if (day, month, year) != (effective_date.day, effective_date.month, effective_date.year):
                print("WARNING: Migdal date does not match the requested date - price not used")
                return None

            return price

        except Exception as e:
            print(f"ERROR: failed to fetch self-service price from Migdal: {str(e)}")
            return None
        finally:
            if driver_was_none and self.driver:
                self.close_driver()

    def start_scraping(self):
        """התחלת תהליך השליפה בחוט נפרד"""
        self.start_button.config(state='disabled', text="מעבד...")
        threading.Thread(target=self.scrape_fuel_prices, daemon=True).start()
        
    def scrape_fuel_prices(self):
        """שליפת מחירי דלק מאתר פז (HTTP, ואם נכשל — Selenium)"""
        try:
            fuel_data = []
            self.update_status("מתחבר לאתר פז...")

            try:
                soup = BeautifulSoup(_fetch_paz_html_http(), 'html.parser')
                self.update_status("מנתח נתונים...")
                fuel_data = self.extract_fuel_data(soup)
            except Exception as e:
                print(f"WARNING: HTTP fetch failed: {e}")

            if not fuel_data:
                print("WARNING: HTTP returned no fuel table - falling back to Selenium...")
                self.update_status("מכין דפדפן...")
                if not self.setup_driver():
                    raise Exception("לא הצלחתי להגדיר דפדפן")

                self.update_status("מתחבר לאתר פז...")
                self.driver.get(config.PAZ_URL)
                print("Waiting for page to load...")
                try:
                    WebDriverWait(self.driver, 25).until(
                        EC.presence_of_element_located(
                            (By.XPATH, "//*[contains(text(), 'דלקים בתחנות')]")
                        )
                    )
                except Exception:
                    page_source = self.driver.page_source
                    if "Radware" in page_source or "captcha" in page_source.lower():
                        print("WARNING: CAPTCHA detected - waiting for the table to load...")
                        try:
                            WebDriverWait(self.driver, 20).until(
                                EC.presence_of_element_located(
                                    (By.XPATH, "//*[contains(text(), 'דלקים בתחנות')]")
                                )
                            )
                        except Exception:
                            print("ERROR: CAPTCHA did not clear - no fuel table")
                    else:
                        time.sleep(5)

                self.update_status("מנתח נתונים...")
                fuel_data = self.extract_fuel_data(BeautifulSoup(self.driver.page_source, 'html.parser'))

            print(f"Rows extracted: {len(fuel_data) if fuel_data else 0}")
            if fuel_data and len(fuel_data) > 0:
                print("OK: real data found on the website - using it")
                
                # שליפת מחיר שירות עצמי
                # delekulator מחזיק מחיר אחד לכל חודש (המחיר מה-1 לחודש).
                # בעדכון באמצע החודש הוא היה מחזיר את המחיר הישן — לכן במקרה כזה
                # משתמשים רק במגדל, שמתאים לתאריך «תקף מ» המדויק.
                effective = _effective_date_from_fuel_data(fuel_data)
                self_service_price = None

                if effective.day == 1:
                    print("\nFetching self-service price from delekulator...")
                    self_service_price = self.scrape_self_service_price(effective.month, effective.year)
                    self.self_service_source = "delekulator.co.il"
                    if not self_service_price:
                        print("\nNot found on delekulator - fetching self-service price from Migdal...")
                else:
                    print(f"\nMid-month update ({effective.strftime('%d/%m/%Y')}) - "
                          f"skipping delekulator and fetching from Migdal for the exact date...")

                if not self_service_price:
                    self.self_service_source = "migdal-webpages.energy-apps.org"
                    self_service_price = self.get_migdal_self_service_price(effective)
                if self_service_price:
                    print(f"OK: self-service price found: {self_service_price}")
                else:
                    print("WARNING: no self-service price found")
                
                self.save_to_text_file(fuel_data, self_service_price)  # שמירה לקובץ טקסט
                self.save_to_database(fuel_data, self_service_price)   # שמירה לבסיס נתונים
                self.update_par_dlk_file(fuel_data, self_service_price)  # עדכון קובץ par_dlk.dat
                self.display_results(fuel_data)
                self.update_status("התהליך הושלם בהצלחה")
                try:
                    messagebox.showinfo("הצלחה", f"נתונים אמיתיים נשמרו בהצלחה!\nנמצאו {len(fuel_data)} מוצרים\nנשמרו קבצים: טקסט, בסיס נתונים ו-par_dlk.dat")
                except:
                    print("OK: real data saved successfully")
            else:
                print("WARNING: no real data found")
                self.update_status("לא נמצאו נתונים אמיתיים")
                try:
                    messagebox.showwarning("אזהרה", "לא נמצאו נתונים באתר פז.\nלא נשמרו קבצים.")
                except:
                    print("WARNING: no data found on the website")
                
        except Exception as e:
            self.update_status("אירעה שגיאה")
            print(f"ERROR: {str(e)}")
            try:
                messagebox.showerror("שגיאה", f"אירעה שגיאה:\n{str(e)}")
            except:
                print(f"ERROR: {str(e)}")
            
        finally:
            self.close_driver()
            # בדיקה אם הכפתור עדיין קיים (לא נהרס)
            try:
                if self.start_button.winfo_exists():
                    self.start_button.config(state='normal', text="התחל שליפת נתונים")
            except:
                pass  # הכפתור כבר לא קיים
            
    def extract_fuel_data(self, soup):
        """חילוץ נתוני דלק מה-HTML"""
        fuel_data = []
        
        try:
            # חיפוש הכותרת "דלקים בתחנות"
            headers = soup.find_all(string=lambda text: text and "דלקים בתחנות" in text)
            
            if not headers:
                print("WARNING: heading 'דלקים בתחנות' not found")
                return fuel_data
                
            print("Found heading 'דלקים בתחנות'")
            
            # חיפוש טבלה אחרי הכותרת
            for header in headers:
                parent = header.parent
                while parent and parent.name != 'body':
                    # חיפוש טבלה
                    table = parent.find_next('table')
                    if table:
                        print("Found table")
                        fuel_data = self.parse_table(table)
                        if fuel_data:
                            break
                    parent = parent.parent
                    
                if fuel_data:
                    break
                    
        except Exception as e:
            print(f"ERROR: data extraction failed: {str(e)}")
            
        return fuel_data
        
    def parse_table(self, table):
        """ניתוח טבלת מחירים"""
        fuel_data = []
        
        try:
            rows = table.find_all('tr')
            
            # חיפוש כותרות לזיהוי עמודות
            header_row = None
            date_col_index = -1
            price_col_index = -1
            fuel_col_index = -1
            
            for i, row in enumerate(rows):
                cells = row.find_all(['td', 'th'])
                if len(cells) >= 3:
                    # הדפסת כותרות לדיבוג
                    print(f"Row {i}: {[self.clean_text(cell.get_text()) for cell in cells]}")
                    
                    # בדיקה אם זה שורת כותרות
                    for j, cell in enumerate(cells):
                        text = self.clean_text(cell.get_text()).lower()
                        if 'תקף מ' in text or 'תאריך' in text:
                            date_col_index = j
                            header_row = i
                        elif 'כולל מע' in text or 'כולל מעמ' in text:
                            # רק אם זה באמת עמודה "כולל" ולא "לא כולל"
                            if 'לא כולל' not in text and 'לא' not in text:
                                price_col_index = j
                                print(f"Found VAT-inclusive price column at index {j}, text: '{text}'")
                        elif 'מוצר' in text or j == 0:
                            fuel_col_index = j
                    
                    if header_row is not None:
                        break
            
            # אם לא מצאנו כותרות, נשתמש בהנחות ברירת מחדל
            if price_col_index == -1:  # לא מצאנו עמודת מחיר
                fuel_col_index = 0      # עמודה 1: מוצר
                price_col_index = 1     # עמודה 2: מחיר כולל מע"מ  
                date_col_index = 3      # עמודה 4: תאריך
                header_row = 0
                print("Using default column layout - price column: 1 (incl. VAT)")
            
            print(f"Columns found: product={fuel_col_index}, price={price_col_index}, date={date_col_index}")
            
            # עיבוד שורות הנתונים
            for i, row in enumerate(rows[header_row + 1:], start=header_row + 1):
                cells = row.find_all(['td', 'th'])
                
                if len(cells) > max(fuel_col_index, price_col_index, date_col_index):
                    fuel_type = self.clean_text(cells[fuel_col_index].get_text())
                    price_text = self.clean_text(cells[price_col_index].get_text())
                    date_text = self.clean_text(cells[date_col_index].get_text()) if date_col_index < len(cells) else ""
                    
                    print(f"Row {i}: product='{fuel_type}', price='{price_text}', date='{date_text}'")
                    
                    # בדיקה אם זה מוצר רצוי
                    if self.is_target_fuel(fuel_type):
                        try:
                            # ניקוי מחיר מסמלים
                            price_clean = price_text.replace('₪', '').replace(',', '').strip()
                            price = float(price_clean)
                            
                            # אם יש תאריך תקף, נשתמש בו, אחרת התאריך הנוכחי
                            if date_text and self.is_valid_date(date_text):
                                valid_date = date_text
                            else:
                                valid_date = datetime.now().strftime("%d/%m/%Y")
                            
                            fuel_data.append({
                                'fuel_type': fuel_type,
                                'price': price,
                                'date': valid_date
                            })
                            
                            print(f"Added: {fuel_type} - {price} - {valid_date}")
                            
                        except ValueError as e:
                            print(f"ERROR: failed to parse price '{price_text}': {e}")
                            pass
                            
        except Exception as e:
            print(f"ERROR: table parsing failed: {e}")
            
        return fuel_data
        
    def clean_text(self, text):
        """ניקוי טקסט מתווים מיותרים"""
        if not text:
            return ""
        # הסרת כל סוגי הגרשיים והגרשיים הכפולים
        cleaned = text.strip()
        cleaned = cleaned.replace('"', '').replace("'", "")
        cleaned = cleaned.replace('\u05F4', '').replace('\u05F3', '')  # גרשיים עבריים
        cleaned = cleaned.replace('\u201C', '').replace('\u201D', '')  # גרשיים כפולים
        cleaned = cleaned.replace('\u2018', '').replace('\u2019', '')  # גרשיים בודדים
        cleaned = cleaned.replace('״', '').replace('׳', '')  # עוד גרשיים עבריים
        return cleaned
        
    def is_target_fuel(self, fuel_type):
        """בדיקה אם זה סוג דלק רצוי"""
        if not fuel_type:
            return False
            
        fuel_normalized = self.clean_text(fuel_type).replace(" ", "").replace("-", "").lower()
        
        # בדיקות ספציפיות לכל סוג דלק
        # נבדוק אם המילים המרכזיות מופיעות בטקסט
        
        # בנזין 95
        if ('95' in fuel_normalized and 
            ('בנ' in fuel_normalized or 'בנזין' in fuel_normalized) and
            'סופר' not in fuel_normalized):
            print(f"Fuel matched: '{fuel_type}' -> Benzin 95")
            return True
        
        # בנזין סופר 98
        if ('98' in fuel_normalized or 'סופר' in fuel_normalized) and \
        ('בנ' in fuel_normalized or 'בנזין' in fuel_normalized or 'סופר' in fuel_normalized):
            print(f"Fuel matched: '{fuel_type}' -> Benzin Super 98")
            return True
        
        # נפט
        if 'נפט' in fuel_normalized:
            print(f"Fuel matched: '{fuel_type}' -> Kerosene")
            return True
        
        # סולר תחבורה
        if 'סולר' in fuel_normalized and ('תחבורה' in fuel_normalized or fuel_normalized == 'סולר'):
            print(f"Fuel matched: '{fuel_type}' -> Diesel (transport)")
            return True
        
        print(f"Not matched: '{fuel_type}' (normalized: '{fuel_normalized}')")
        return False
        
    def is_valid_date(self, date_text):
        """בדיקה אם התאריך תקין"""
        if not date_text or len(date_text) != 10:
            return False
        return '/' in date_text and date_text.count('/') == 2
    
    def save_to_text_file(self, fuel_data, self_service_price=None):
        """שמירת נתונים לקובץ טקסט"""
        try:
            if not fuel_data:
                return
                
            effective = _effective_date_from_fuel_data(fuel_data)
            date_from_data = effective.strftime('%d/%m/%Y')
            date_for_filename = effective.strftime('%d-%m-%y')
            
            # יצירת הנתיב המלא מקובץ הקונפיג
            base_path = config.DELEK_OUTPUT_PATH
            
            # יצירת התיקייה אם היא לא קיימת
            if not os.path.exists(base_path):
                os.makedirs(base_path)
            
            # שם הקובץ עם התאריך
            filename = f"{date_for_filename}.txt"
            full_path = os.path.join(base_path, filename)
            
            # מחיקת קובץ קיים אם יש
            if os.path.exists(full_path):
                os.remove(full_path)
                print(f"Deleted existing text file: {full_path}")
            
            # כתיבת הנתונים לקובץ
            with open(full_path, 'w', encoding='utf-8') as f:
                f.write(f"מחירי דלק לתאריך: {date_from_data}\n")
                f.write("=" * 40 + "\n\n")
                
                for item in fuel_data:
                    f.write(f"מוצר: {item['fuel_type']}\n")
                    f.write(f"מחיר: {item['price']:.2f} ₪\n")
                    f.write(f"תאריך: {item['date']}\n")
                    f.write("-" * 30 + "\n")
                
                # הוספת מחיר שירות עצמי אם זמין
                if self_service_price:
                    f.write(f"\nמוצר: בנזין 95 - שירות עצמי\n")
                    f.write(f"מחיר: {self_service_price:.2f} ₪\n")
                    f.write(f"תאריך: {date_from_data}\n")
                    f.write(f"מקור: {getattr(self, 'self_service_source', 'delekulator.co.il')}\n")
                    f.write("-" * 30 + "\n")
                
                f.write(f"\nקובץ נוצר: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n")
            
            print(f"OK: text file saved: {full_path}")
            
        except Exception as e:
            print(f"ERROR: failed to save text file: {str(e)}")
    
    def save_to_database(self, fuel_data, self_service_price=None):
        """יצירת בסיס נתונים SQLite ושמירת נתונים"""
        try:
            if not fuel_data:
                return
                
            # נתיב ושם קובץ בסיס הנתונים מקובץ הקונפיג
            base_path = config.DELEK_OUTPUT_PATH
            
            effective = _effective_date_from_fuel_data(fuel_data)
            date_for_db = effective.strftime('%d/%m/%Y')
            db_filename = f"kne{effective.strftime('%d%m%y')}.mdb"
            db_file = os.path.join(base_path, db_filename)
            
            # מחיקת קובץ MDB קיים אם יש
            if os.path.exists(db_file):
                os.remove(db_file)
                print(f"Deleted existing MDB file: {db_file}")
            
            # יצירת התיקייה אם היא לא קיימת
            if not os.path.exists(base_path):
                os.makedirs(base_path)
            
            # יצירת מיפוי הנתונים לפי הסוגים שלנו
            data_mapping = {
                'EffectiveDate': date_for_db,
                'Benzin91': 0,
                'Benzin96': 0,
                'Benzin98': 0,  # יעודכן אם נמצא
                'Benzin95': 0,  # יעודכן אם נמצא
                'Soler': 0,     # יעודכן אם נמצא
                'Neft': 0,      # יעודכן אם נמצא
                'SAtzmi95': self_service_price if self_service_price else 0,  # מחיר שירות עצמי
                'SAtzmi96': 0
            }
            
            # מילוי הנתונים מהמידע שחילצנו
            for item in fuel_data:
                fuel_type = item['fuel_type']
                price = float(item['price'])
                
                print(f"Mapping fuel: '{fuel_type}' -> price: {price}")
                
                # מיפוי מדויק לפי שמות הדלקים מהאתר
                fuel_type_clean = fuel_type.strip()
                
                print(f"Checking mapping for: '{fuel_type_clean}'")
                
                if 'בנע סופר 98' in fuel_type_clean or 'בנ"ע סופר 98' in fuel_type_clean:
                    data_mapping['Benzin98'] = price
                    print(f"Set Benzin98: {price}")
                elif 'בנע 95' in fuel_type_clean or 'בנ"ע 95' in fuel_type_clean:
                    data_mapping['Benzin95'] = price
                    print(f"Set Benzin95: {price}")
                elif 'סולר-תחבורה' in fuel_type_clean or 'סולר תחבורה' in fuel_type_clean:
                    data_mapping['Soler'] = price
                    print(f"Set Soler: {price}")
                elif 'נפט' in fuel_type_clean:
                    data_mapping['Neft'] = price
                    print(f"Set Neft: {price}")
                else:
                    print(f"WARNING: no mapping for: '{fuel_type_clean}'")
            
            # הדפסת סיכום המיפוי
            print("\n=== Data to save ===")
            print(f"Date: {data_mapping['EffectiveDate']}")
            print(f"Benzin91: {data_mapping['Benzin91']}")
            print(f"Benzin95: {data_mapping['Benzin95']}")
            print(f"Benzin96: {data_mapping['Benzin96']}")
            print(f"Benzin98: {data_mapping['Benzin98']}")
            print(f"Soler: {data_mapping['Soler']}")
            print(f"Neft: {data_mapping['Neft']}")
            print(f"SAtzmi95: {data_mapping['SAtzmi95']}")
            print(f"SAtzmi96: {data_mapping['SAtzmi96']}")
            print("=" * 40)
            
            # יצירת קובץ MDB מ-template או מאפס
            if HAS_WIN32COM:
                try:
                    # נתיב ה-template
                    template_path = os.path.join(base_path, "kne.mdb")
                    print(f"Looking for template: {template_path}")
                    
                    if os.path.exists(template_path):
                        print("Trying to create MDB from template...")
                        self.create_mdb_from_template(data_mapping, db_file, template_path)
                        print(f"OK: MDB file created from template: {db_file}")
                    else:
                        print(f"WARNING: template not found: {template_path}")
                        print("Creating MDB the legacy way (no template)...")
                        self.create_real_access_db(data_mapping, db_file)
                        print(f"OK: Access 2000 file created: {db_file}")
                except Exception as e:
                    print(f"ERROR: failed to create MDB: {str(e)}")
                    import traceback
                    traceback.print_exc()
                    _report_failure(f"Fuel: MDB file was not created ({e})")
                    return
            else:
                print("WARNING: win32com not available - cannot create Access 2000 file")
                return
            
            print(f"OK: data saved to Access 2000 database: {db_file}")
            
        except Exception as e:
            print(f"ERROR: failed to save database: {str(e)}")
    

    
    def create_mdb_from_template(self, data_mapping, db_file, template_path):
        """יצירת קובץ MDB מ-template ע"י העתקה והכנסת נתונים"""
        try:
            import pythoncom
            import shutil
            
            # בדיקה שה-template קיים
            if not os.path.exists(template_path):
                print(f"ERROR: template file not found: {template_path}")
                return None
            
            print(f"Using template: {template_path}")
            
            # מחיקת קובץ יעד קיים
            if os.path.exists(db_file):
                os.remove(db_file)
                print("Deleted existing MDB file")
            
            # העתקת ה-template
            shutil.copy2(template_path, db_file)
            print(f"OK: copied template to {db_file}")
            
            # אתחול COM
            pythoncom.CoInitialize()
            dao = db = recordset = None

            try:
                # פתיחת הקובץ ישירות דרך מנוע DAO — בלי להפעיל את אפליקציית Access.
                # הפעלת Access.Application מתוך thread נתקעה (Access לא נסגר אחרי Quit,
                # ולפעמים פתח את הקובץ לקריאה בלבד).
                # אם אין מנוע DAO של 64 ביט (Office של 32 ביט) — DAO דרך Access עצמו
                from dao_engine import DaoEngine
                dao = DaoEngine()
                db = dao.engine.OpenDatabase(db_file)
                print("OK: opened copied MDB file (DAO)")

                # הכנסת נתונים באמצעות Recordset (יותר בטוח מ-RunSQL)
                print("\nInserting data into table...")
                recordset = db.OpenRecordset("tblMehirDelek_edit")
                
                recordset.AddNew()
                recordset.Fields("EffectiveDate").Value = data_mapping['EffectiveDate']
                recordset.Fields("Benzin91").Value = data_mapping['Benzin91']
                recordset.Fields("Benzin96").Value = data_mapping['Benzin96']
                recordset.Fields("Benzin98").Value = data_mapping['Benzin98']
                recordset.Fields("Benzin95").Value = data_mapping['Benzin95']
                recordset.Fields("Soler").Value = data_mapping['Soler']
                recordset.Fields("Neft").Value = data_mapping['Neft']
                recordset.Fields("SAtzmi95").Value = data_mapping['SAtzmi95']
                recordset.Fields("SAtzmi96").Value = data_mapping['SAtzmi96']
                recordset.Update()
                
                print(f"OK: data inserted:")
                print(f"   Date: {data_mapping['EffectiveDate']}")
                print(f"   Benzin 95: {data_mapping['Benzin95']}")
                print(f"   Benzin 98: {data_mapping['Benzin98']}")
                print(f"   Diesel: {data_mapping['Soler']}")
                print(f"   Kerosene: {data_mapping['Neft']}")
                print(f"   Self-service 95: {data_mapping['SAtzmi95']}")
                
                # בדיקה כמה שורות יש
                recordset.MoveLast()
                count = recordset.RecordCount
                recordset.Close()
                recordset = None
                print(f"Rows in table: {count}")

                # סגירת הקובץ (שומר אוטומטית)
                db.Close()
                db = None
                print("OK: closed database")

                print(f"OK: MDB file created: {db_file}")

            finally:
                # שחרור כל אובייקטי ה-COM לפני CoUninitialize — אחרת עלול להיתקע
                for obj in (recordset, db):
                    if obj is not None:
                        try:
                            obj.Close()
                        except Exception:
                            pass
                recordset = db = None
                if dao is not None:
                    dao.close()
                    dao = None
                pythoncom.CoUninitialize()
                
        except Exception as e:
            print(f"ERROR: failed to create MDB from template: {e}")
            import traceback
            traceback.print_exc()
            raise
    
    def create_real_access_db(self, data_mapping, db_file):
        """יצירת קובץ Access 2000 באמצעות COM"""
        try:
            import pythoncom
            
            # מחיקת קובץ קיים
            if os.path.exists(db_file):
                os.remove(db_file)
            
            # אתחול COM
            pythoncom.CoInitialize()
            
            try:
                # יצירת Access application
                access_app = win32com.client.Dispatch("Access.Application")
                access_app.NewCurrentDatabase(db_file, 9)  # 9 = Access 2000
                
                # יצירת הטבלה
                create_table_sql = """
                CREATE TABLE tblMehirDelek_edit (
                    EffectiveDate TEXT(10),
                    Benzin91 DOUBLE,
                    Benzin96 DOUBLE,
                    Benzin98 DOUBLE,
                    Benzin95 DOUBLE,
                    Soler DOUBLE,
                    Neft DOUBLE,
                    SAtzmi95 DOUBLE,
                    SAtzmi96 DOUBLE
                )
                """
                
                access_app.DoCmd.RunSQL(create_table_sql)
                
                # הכנסת הנתונים
                insert_sql = f"""
                INSERT INTO tblMehirDelek_edit 
                (EffectiveDate, Benzin91, Benzin96, Benzin98, Benzin95, Soler, Neft, SAtzmi95, SAtzmi96)
                VALUES ('{data_mapping['EffectiveDate']}', {data_mapping['Benzin91']}, {data_mapping['Benzin96']}, 
                        {data_mapping['Benzin98']}, {data_mapping['Benzin95']}, {data_mapping['Soler']}, 
                        {data_mapping['Neft']}, {data_mapping['SAtzmi95']}, {data_mapping['SAtzmi96']})
                """
                
                access_app.DoCmd.RunSQL(insert_sql)
                
                # שמירה וסגירה
                access_app.DoCmd.Save()
                access_app.CloseCurrentDatabase()
                access_app.Quit()
                
            finally:
                # ניקוי COM
                pythoncom.CoUninitialize()
            
        except Exception as e:
            raise Exception(f"שגיאה ביצירת Access: {str(e)}")
            
    def display_results(self, fuel_data):
        """הצגת תוצאות בטבלה יפה"""
        try:
            # בדיקה אם הטבלה עדיין קיימת
            if hasattr(self, 'result_table') and self.result_table.winfo_exists():
                # נקה את הטבלה
                for item in self.result_table.get_children():
                    self.result_table.delete(item)
                
                # הוסף את התוצאות לטבלה (בסדר הנכון: תאריך, מחיר, מוצר)
                for item in fuel_data:
                    self.result_table.insert('', 'end', values=(
                        item['date'],
                        f"{item['price']:.2f}",
                        item['fuel_type']
                    ))
        except:
            pass  # הטבלה כבר לא קיימת
            
    def update_par_dlk_file(self, fuel_data, self_service_price=None):
        """עדכון קובץ par_dlk.dat עם נתוני דלק חדשים"""
        print("\n" + "="*60)
        print("Starting par_dlk.dat update")
        print("="*60)
        try:
            # נתיב קריאה - מהשרת
            par_dlk_source_path = config.DELEK_PARAM_SOURCE_FILE
            print(f"Source path (read): {par_dlk_source_path}")
            
            # נתיב כתיבה - לתיקייה המקומית
            par_dlk_output_path = os.path.join(config.DELEK_OUTPUT_PATH, "par_dlk.dat")
            print(f"Output path (write): {par_dlk_output_path}")
            
            if not os.path.exists(par_dlk_source_path):
                print(f"ERROR: par_dlk.dat not found at {par_dlk_source_path}")
                print(f"Make sure the file exists on the server")
                return
            
            print("OK: par_dlk.dat found at source")
            
            # קריאת הקובץ מהמקור
            print("Reading file from server...")
            with open(par_dlk_source_path, 'r', encoding='cp862') as f:
                lines = f.readlines()
            
            if not lines:
                print("ERROR: par_dlk.dat is empty")
                return
            
            print(f"OK: {len(lines)} lines in file")
            
            # השורה האחרונה
            last_line = lines[-1].rstrip('\n\r')
            print(f"Last line in file: {last_line[:50]}...")
            
            effective = _effective_date_from_fuel_data(fuel_data)
            new_date = effective.strftime('%y/%m/%d')  # yy/mm/dd לפי «תקף מ»
            
            # המרת מחירים לפורמט הקובץ (הסרת נקודה עשרונית, כפל ב-100)
            benzin98 = None
            benzin95 = None
            soler = None
            neft = None
            atzmai = self_service_price
            
            for item in fuel_data:
                fuel_type = item['fuel_type']
                price_agora = round(item['price'] * 100)  # המרה לאגורות עם עיגול נכון
                
                if 'בנע סופר 98' in fuel_type or 'בנ"ע סופר 98' in fuel_type:
                    benzin98 = price_agora
                elif 'בנע 95' in fuel_type or 'בנ"ע 95' in fuel_type:
                    benzin95 = price_agora
                elif 'סולר-תחבורה' in fuel_type or 'סולר תחבורה' in fuel_type:
                    soler = price_agora
                elif 'נפט' in fuel_type:
                    neft = price_agora
            
            if atzmai:
                atzmai = round(atzmai * 100)  # המרה לאגורות עם עיגול נכון
            
            print(f"\nPrices to update:")
            print(f"    Date: {new_date}")
            print(f"    Benzin 98: {benzin98}")
            print(f"    Benzin 95: {benzin95}")
            print(f"    Diesel: {soler}")
            print(f"    Kerosene: {neft}")
            print(f"    Self-service: {atzmai}")
            
            # נשכפל את השורה האחרונה ונשנה רק את הספרות
            new_line = last_line
            
            # החלפת התאריך (8 תווים ראשונים)
            new_line = new_date + new_line[8:]
            
            # עכשיו נחליף את הספרות בעמודות הספציפיות
            # נמצא את המיקומים של כל ערך על ידי חיפוש הספרות בשורה
            # פורמט: YY/MM/DD│    │    │ XXX│ XXX│XXXX│XXXX│ XXX│ 000│
            
            # נחלק את השורה לחלקים לפי התווים המפרידים
            parts = new_line.split(new_line[8])  # מפריד לפי התו בעמדה 8
            
            # parts[0] = תאריך
            # parts[1] = רווחים
            # parts[2] = רווחים / שדה ריק
            # parts[3] = בנזין 98 (ערך ראשון אחרי התאריך – עמודה 6 מימין)
            # parts[4] = בנזין 95
            # parts[5] = סולר
            # parts[6] = נפט
            # parts[7] = עצמאי
            # parts[8] = 000
            
            if len(parts) >= 9:
                # בנזין 98 – 3 ספרות עם רווח, 4 ספרות צמוד לסימון
                if benzin98:
                    parts[3] = _format_par_dlk_first_price(benzin98)
                
                # בנזין 95 - 3 ספרות עם רווח לפני
                if benzin95:
                    parts[4] = f" {benzin95:3d}"
                
                # סולר - 4 ספרות
                if soler:
                    parts[5] = f"{soler:4d}"
                
                # נפט - 4 ספרות
                if neft:
                    parts[6] = f"{neft:4d}"
                
                # עצמאי - 3 ספרות עם רווח לפני; אם אין ערך לתאריך — שדה ריק (לא מעתיקים מהשורה הקודמת)
                if atzmai:
                    parts[7] = f" {atzmai:3d}"
                else:
                    parts[7] = " " * len(parts[7])
                
                # בניית השורה מחדש
                sep = last_line[8]
                new_line = sep.join(parts)
            
            existing_index = None
            for i, line in enumerate(lines):
                if line.rstrip('\n\r')[:8] == new_date:
                    existing_index = i
                    break

            if existing_index is not None:
                print(f"\nUpdating existing line for date {new_date}:")
                print(f"   {new_line}")
                ending = '\n' if lines[existing_index].endswith('\n') else ''
                lines[existing_index] = new_line + ending
            else:
                print(f"\nNew line to append:")
                print(f"   {new_line}")
                if lines and not lines[-1].endswith('\n'):
                    lines[-1] = lines[-1] + '\n'
                lines.append(new_line + '\n')
            
            # כתיבת הקובץ המעודכן לתיקייה היעד
            print("\nWriting updated file to local folder...")
            print(f"   Total lines in new file: {len(lines)}")
            with open(par_dlk_output_path, 'w', encoding='cp862') as f:
                f.writelines(lines)
            
            print(f"\nOK: par_dlk.dat updated successfully")
            print(f"Read from: {par_dlk_source_path}")
            print(f"Saved to: {par_dlk_output_path}")
            print("="*60 + "\n")
            
        except Exception as e:
            print(f"\nERROR: failed to update par_dlk.dat: {str(e)}")
            import traceback
            traceback.print_exc()
            print("="*60 + "\n")
    
    def run(self):
        """הפעלת האפליקציה"""
        self.root.mainloop()

def main():
    """פונקציה ראשית"""
    app = ModernFuelScraper()
    app.run()

if __name__ == "__main__":
    main()
