#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import ttk
import sys
import os
import threading
import traceback
import subprocess
import queue
from datetime import datetime, timedelta

# לכידת הלוג (קובץ יומי + חלון לוג) — לפני כל ייבוא שמדפיס
import app_logging
app_logging.setup()

import config

APP = config.ENTRY_APP_NAME
RELEASE = config.RELEASE_NAME


def _hide_chromedriver_console():
    """בלי חלון CMD לתוכנה, chromedriver היה מקפיץ חלון שחור משלו — מסתירים אותו"""
    if os.name != 'nt':
        return
    try:
        from selenium.webdriver.common.service import Service as _SeleniumService
    except ImportError:
        return
    original_init = _SeleniumService.__init__

    def init(self, *args, **kwargs):
        original_init(self, *args, **kwargs)
        self.creation_flags |= subprocess.CREATE_NO_WINDOW

    _SeleniumService.__init__ = init


_hide_chromedriver_console()

import customtkinter as ctk

# ייבוא תוכנת הדלק
from UpdateDelek.fuel_scraper import ModernFuelScraper

# ייבוא תוכנת המדדים
from Madadim.madadim_scraper import MadadimScraper

# כל כמה זמן לבדוק שוב אם הלמ"ס העלתה את כל המדדים
MADADIM_RECHECK_SECONDS = 120
# כל כמה זמן לבדוק שוב את BLS (כל בדיקה פותחת Chrome)
MADADIM_BLS_RECHECK_SECONDS = 120

# צבעי העיצוב
COLORS = {
    'primary': '#2563EB',
    'primary_hover': '#1D4ED8',
    'primary_soft': '#E8F0FE',
    'background': '#F4F6FB',
    'surface': '#FFFFFF',
    'border': '#E3E8F0',
    'sidebar': '#0F172A',
    'sidebar_hover': '#1E293B',
    'sidebar_text': '#CBD5E1',
    'sidebar_muted': '#64748B',
    'text': '#0F172A',
    'text_secondary': '#64748B',
    'success': '#16A34A',
    'error': '#DC2626',
    'neutral': '#E2E8F0',
    'neutral_hover': '#CBD5E1',
    'warning': '#D97706',
}

FONT_FAMILY = 'Segoe UI'

RLE, PDF = '\u202b', '\u202c'


def rtl(text):
    """עוטף כל שורה בסימון כיוון מימין לשמאל, כדי שמספרים וסימני פיסוק יוצגו במקום הנכון"""
    if not isinstance(text, str):
        return text
    return "\n".join(RLE + line.replace(RLE, '').replace(PDF, '') + PDF if line.strip() else line
                     for line in text.split("\n"))


class RLabel(ctk.CTkLabel):
    """תווית עם טקסט מימין לשמאל"""
    def __init__(self, *args, text="", **kwargs):
        super().__init__(*args, text=rtl(text), **kwargs)

    def configure(self, require_redraw=False, **kwargs):
        if 'text' in kwargs:
            kwargs['text'] = rtl(kwargs['text'])
        super().configure(require_redraw=require_redraw, **kwargs)


def icon_image(char, color, box=22):
    """אייקון (אימוג'י) כתמונה בגודל קבוע, כדי שיישב בדיוק בצד ימין של הכפתור.
    כטקסט, Windows שם חלק מהאייקונים (כמו ⛽) בצד הלא נכון של הכיתוב."""
    try:
        from PIL import Image, ImageDraw, ImageFont
        scale = 4
        size = box * scale
        font = ImageFont.truetype("seguiemj.ttf", int(size * 0.8))
        img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        ImageDraw.Draw(img).text((size / 2, size / 2), char, font=font, fill=color, anchor="mm")
        return ctk.CTkImage(light_image=img, dark_image=img, size=(box, box))
    except Exception as e:
        print(f"WARNING: could not render icon {char!r}: {e}")
        return None


class RButton(ctk.CTkButton):
    """כפתור עם טקסט מימין לשמאל"""
    def __init__(self, *args, text="", **kwargs):
        super().__init__(*args, text=rtl(text), **kwargs)

    def configure(self, require_redraw=False, **kwargs):
        if 'text' in kwargs:
            kwargs['text'] = rtl(kwargs['text'])
        super().configure(require_redraw=require_redraw, **kwargs)


class MainApplication:
    def __init__(self):
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        self.root = ctk.CTk(fg_color=COLORS['background'])
        self.colors = COLORS
        self.fonts = {
            'app_title': ctk.CTkFont(FONT_FAMILY, 18, 'bold'),
            'app_subtitle': ctk.CTkFont(FONT_FAMILY, 11),
            'nav': ctk.CTkFont(FONT_FAMILY, 14),
            'page_title': ctk.CTkFont(FONT_FAMILY, 24, 'bold'),
            'page_subtitle': ctk.CTkFont(FONT_FAMILY, 13),
            'card_title': ctk.CTkFont(FONT_FAMILY, 14, 'bold'),
            'stat': ctk.CTkFont(FONT_FAMILY, 26, 'bold'),
            'button': ctk.CTkFont(FONT_FAMILY, 14, 'bold'),
            'text': ctk.CTkFont(FONT_FAMILY, 13),
            'small': ctk.CTkFont(FONT_FAMILY, 12),
        }
        self.log_window = None
        self.setup_main_window()
        self.create_layout()

        # כשל → פתיחת חלון הלוג אוטומטית
        app_logging.on_failure(lambda reason: self.root.after(0, lambda: self.show_log_window(reason)))
        self.root.report_callback_exception = self._on_tk_exception

    def _on_tk_exception(self, exc_type, exc_value, exc_tb):
        print("ERROR: unhandled exception in UI callback:", file=sys.stderr)
        traceback.print_exception(exc_type, exc_value, exc_tb)
        app_logging.report_failure(f"Unhandled error: {exc_value}")

    # ------------------------------------------------------------ מבנה כללי

    def setup_main_window(self):
        """הגדרת החלון הראשי"""
        self.root.title("עדכון דלק, ביטוח חובה ומדדים")
        width, height = 1040, 700
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
        self.root.minsize(900, 620)

        style = ttk.Style()
        style.theme_use('clam')
        style.configure(
            "Modern.Treeview",
            font=(FONT_FAMILY, 11),
            rowheight=34,
            background=COLORS['surface'],
            fieldbackground=COLORS['surface'],
            foreground=COLORS['text'],
            borderwidth=0,
        )
        style.configure(
            "Modern.Treeview.Heading",
            font=(FONT_FAMILY, 11, 'bold'),
            background=COLORS['background'],
            foreground=COLORS['text_secondary'],
            relief='flat',
            borderwidth=0,
            padding=8,
        )
        style.map("Modern.Treeview",
                  background=[('selected', COLORS['primary_soft'])],
                  foreground=[('selected', COLORS['text'])])
        style.map("Modern.Treeview.Heading", background=[('active', COLORS['background'])])
        style.layout("Modern.Treeview", [('Treeview.treearea', {'sticky': 'nswe'})])

    def create_layout(self):
        """תפריט צד בימין ואזור תוכן משמאל"""
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(0, weight=1)

        self.content = ctk.CTkFrame(self.root, fg_color=COLORS['background'], corner_radius=0)
        self.content.grid(row=0, column=0, sticky='nsew')
        self.content.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(0, weight=1)

        self.create_sidebar()

        self.pages = {}
        self.pages['fuel'] = self.create_fuel_page()
        self.pages['insurance'] = self.create_insurance_page()
        self.pages['madadim'] = self.create_madadim_page()
        self.show_page('fuel')

    def create_sidebar(self):
        sidebar = ctk.CTkFrame(self.root, width=240, fg_color=COLORS['sidebar'], corner_radius=0)
        sidebar.grid(row=0, column=1, sticky='nsew')
        sidebar.grid_propagate(False)
        sidebar.pack_propagate(False)

        brand = ctk.CTkFrame(sidebar, fg_color='transparent')
        brand.pack(fill='x', padx=20, pady=(28, 30))
        RLabel(
            brand, text="עדכון נתונים", font=self.fonts['app_title'],
            text_color='white', anchor='e'
        ).pack(fill='x')
        RLabel(
            brand, text="דלק · ביטוח חובה · מדדים", font=self.fonts['app_subtitle'],
            text_color=COLORS['sidebar_muted'], anchor='e'
        ).pack(fill='x')

        self.nav_buttons = {}
        self.nav_icons = {}
        for key, label, icon in (
            ('fuel', "מחירי דלק", "⛽"),
            ('insurance', "ביטוח חובה לרכב", "🚗"),
            ('madadim', "מדדים", "📈"),
        ):
            self.nav_icons[key] = (icon_image(icon, COLORS['sidebar_text']), icon_image(icon, 'white'))
            button = RButton(
                sidebar,
                text=label + "  ",
                image=self.nav_icons[key][0],
                compound='right',
                font=self.fonts['nav'],
                anchor='e',
                height=44,
                corner_radius=10,
                fg_color='transparent',
                hover_color=COLORS['sidebar_hover'],
                text_color=COLORS['sidebar_text'],
                command=lambda k=key: self.show_page(k),
            )
            button.pack(fill='x', padx=14, pady=3)
            self.nav_buttons[key] = button

        RButton(
            sidebar,
            text="לוג  ",
            image=icon_image("📄", COLORS['sidebar_text']),
            compound='right',
            font=self.fonts['nav'],
            anchor='e',
            height=40,
            corner_radius=10,
            fg_color='transparent',
            border_width=1,
            border_color=COLORS['sidebar_hover'],
            hover_color=COLORS['sidebar_hover'],
            text_color=COLORS['sidebar_text'],
            command=self.show_log_window,
        ).pack(side='bottom', fill='x', padx=14, pady=(0, 4))

        RLabel(
            sidebar, text=datetime.now().strftime("%d/%m/%Y"), font=self.fonts['small'],
            text_color=COLORS['sidebar_muted'], anchor='e'
        ).pack(side='bottom', fill='x', padx=20, pady=(4, 18))

    def show_page(self, key):
        for name, page in self.pages.items():
            if name == key:
                page.grid(row=0, column=0, sticky='nsew')
            else:
                page.grid_forget()
        for name, button in self.nav_buttons.items():
            selected = name == key
            normal_icon, selected_icon = self.nav_icons[name]
            button.configure(
                image=(selected_icon if selected else normal_icon),
                fg_color=COLORS['primary'] if selected else 'transparent',
                hover_color=COLORS['primary_hover'] if selected else COLORS['sidebar_hover'],
                text_color='white' if selected else COLORS['sidebar_text'],
            )

    # ------------------------------------------------------------ רכיבים משותפים

    def make_page(self, title, subtitle):
        page = ctk.CTkFrame(self.content, fg_color=COLORS['background'], corner_radius=0)
        header = ctk.CTkFrame(page, fg_color='transparent')
        header.pack(fill='x', padx=36, pady=(30, 18))
        RLabel(header, text=title, font=self.fonts['page_title'],
                     text_color=COLORS['text'], anchor='e').pack(fill='x')
        RLabel(header, text=subtitle, font=self.fonts['page_subtitle'],
                     text_color=COLORS['text_secondary'], anchor='e').pack(fill='x', pady=(2, 0))
        return page

    def make_card(self, parent, title=None, **pack):
        card = ctk.CTkFrame(parent, fg_color=COLORS['surface'], corner_radius=14,
                            border_width=1, border_color=COLORS['border'])
        card.pack(fill=pack.pop('fill', 'x'), padx=36, **pack)
        if title:
            RLabel(card, text=title, font=self.fonts['card_title'],
                         text_color=COLORS['text'], anchor='e').pack(fill='x', padx=20, pady=(16, 4))
        return card

    def make_primary_button(self, parent, text, command=None, width=220):
        return RButton(
            parent, text=text, font=self.fonts['button'], height=44, width=width,
            corner_radius=10, fg_color=COLORS['primary'], hover_color=COLORS['primary_hover'],
            text_color='white', text_color_disabled='#DBEAFE', command=command,
        )

    def make_status_bar(self, page):
        bar = ctk.CTkFrame(page, fg_color='transparent', height=30)
        bar.pack(fill='x', side='bottom', padx=36, pady=(6, 14))
        label = RLabel(bar, text="מוכן לעבודה  ●", font=self.fonts['small'],
                             text_color=COLORS['text_secondary'], anchor='e')
        label.pack(fill='x')
        return label

    def make_text_label(self, parent, text, color=None, **kw):
        return RLabel(
            parent, text=text, font=kw.pop('font', self.fonts['text']),
            text_color=color or COLORS['text'], justify='right', anchor='e',
            wraplength=kw.pop('wraplength', 640), **kw,
        )

    # ------------------------------------------------------------ דלק

    def create_fuel_page(self):
        current_date = datetime.now().strftime("%d/%m/%Y")
        page = self.make_page("מחירי דלק", f"שליפת מחירים מאתר פז לתאריך {current_date}")
        status_label = self.make_status_bar(page)

        info_card = self.make_card(page, "מוצרים שיישלפו", pady=(0, 14))
        chips = ctk.CTkFrame(info_card, fg_color='transparent')
        chips.pack(fill='x', padx=20, pady=(6, 16))
        for product in ('בנ"ע 95', 'בנ"ע סופר 98', 'נפט', 'סולר-תחבורה'):
            RLabel(
                chips, text=product, font=self.fonts['small'], corner_radius=14,
                fg_color=COLORS['primary_soft'], text_color=COLORS['primary_hover'],
                padx=14, height=30,
            ).pack(side='right', padx=(0, 8))

        actions = ctk.CTkFrame(page, fg_color='transparent')
        actions.pack(fill='x', padx=36, pady=(0, 14))
        start_button = self.make_primary_button(actions, "התחל שליפת נתונים")
        start_button.pack(side='right')

        result_card = self.make_card(page, "תוצאות", fill='both', expand=True)
        table_frame = ctk.CTkFrame(result_card, fg_color='transparent')
        table_frame.pack(fill='both', expand=True, padx=20, pady=(6, 18))

        columns = ('תאריך', 'מחיר', 'מוצר')
        result_table = ttk.Treeview(table_frame, columns=columns, show='headings',
                                    height=6, style="Modern.Treeview")
        result_table.heading('מוצר', text='מוצר', anchor='e')
        result_table.heading('מחיר', text=rtl('מחיר (₪)'), anchor='center')
        result_table.heading('תאריך', text='תאריך', anchor='center')
        result_table.column('מוצר', width=200, anchor='e')
        result_table.column('מחיר', width=140, anchor='center')
        result_table.column('תאריך', width=140, anchor='center')

        table_scrollbar = ctk.CTkScrollbar(table_frame, command=result_table.yview,
                                           button_color=COLORS['border'],
                                           button_hover_color=COLORS['neutral_hover'])
        result_table.configure(yscrollcommand=table_scrollbar.set)
        result_table.pack(side='right', fill='both', expand=True)
        table_scrollbar.pack(side='left', fill='y')

        # עדכון הממשק תמיד דרך ה-main thread
        def update_status(message):
            self.root.after(0, lambda m=message: status_label.configure(text=f"{m}  ●"))

        fuel_state = {'got_results': False}

        def display_results(fuel_data):
            if fuel_data:
                fuel_state['got_results'] = True

            def _fill():
                for item in result_table.get_children():
                    result_table.delete(item)
                for item in fuel_data:
                    result_table.insert('', 'end', values=(
                        item['date'],
                        f"{item['price']:.2f}",
                        rtl(item['fuel_type'])
                    ))
            self.root.after(0, _fill)

        def start_scraping():
            start_button.configure(state='disabled', text="מעבד...")
            fuel_state['got_results'] = False

            def scrape_task():
                try:
                    print("--- Fuel: starting fetch ---")
                    # יצירת instance חדש של המחלץ
                    temp_scraper = ModernFuelScraper()
                    temp_scraper.root.destroy()

                    # הגדרת פונקציות עדכון סטטוס והצגה לממשק שלנו
                    temp_scraper.update_status = update_status
                    temp_scraper.display_results = display_results

                    # מריץ את כל הלוגיקה מ-fuel_scraper.py
                    temp_scraper.scrape_fuel_prices()
                    if not fuel_state['got_results']:
                        app_logging.report_failure("Fuel: no prices were retrieved")

                except Exception as e:
                    update_status(f"שגיאה: {str(e)}")
                    traceback.print_exc()
                    app_logging.report_failure(f"Fuel: {e}")
                    from tkinter import messagebox
                    messagebox.showerror("שגיאה", f"אירעה שגיאה:\n{str(e)}")

                finally:
                    self.root.after(0, lambda: start_button.configure(
                        state='normal', text="התחל שליפת נתונים"))

            threading.Thread(target=scrape_task, daemon=True).start()

        start_button.configure(command=start_scraping)
        return page

    # ------------------------------------------------------------ ביטוח חובה

    def create_insurance_page(self):
        sys.path.append(os.path.join(os.path.dirname(__file__), 'BituahRechev'))

        page = self.make_page("ביטוח חובה לרכב",
                              "שליפת מחירים מאתר משרד התחבורה · מקור הנתונים: הראל ביטוח")
        status_label = self.make_status_bar(page)

        stats = ctk.CTkFrame(page, fg_color='transparent')
        stats.pack(fill='x', padx=36, pady=(0, 14))
        for i in range(4):
            stats.grid_columnconfigure(i, weight=1, uniform='stats')
        stat_items = (
            ("24", "רכב פרטי", "6 קבוצות גיל × 4 נפחי מנוע"),
            ("10", "רכב מסחרי", "5 קבוצות גיל × 2 משקלים"),
            ("3", "רכב מיוחד", "תרחישים נוספים"),
            ("37", "סך הכול", "דפדפן נפתח פעם אחת"),
        )
        # מימין לשמאל: הפריט הראשון בעמודה הימנית
        for col, (number, title, detail) in zip(range(3, -1, -1), stat_items):
            highlight = title == "סך הכול"
            card = ctk.CTkFrame(
                stats, corner_radius=14, border_width=1,
                fg_color=COLORS['primary'] if highlight else COLORS['surface'],
                border_color=COLORS['primary'] if highlight else COLORS['border'],
            )
            card.grid(row=0, column=col, sticky='nsew', padx=(8 if col else 0, 0))
            fg = 'white' if highlight else COLORS['text']
            muted = '#DBEAFE' if highlight else COLORS['text_secondary']
            RLabel(card, text=number, font=self.fonts['stat'], text_color=fg,
                         anchor='e').pack(fill='x', padx=18, pady=(14, 0))
            RLabel(card, text=title, font=self.fonts['card_title'], text_color=fg,
                         anchor='e').pack(fill='x', padx=18)
            RLabel(card, text=detail, font=self.fonts['small'], text_color=muted,
                         anchor='e', justify='right', wraplength=150).pack(fill='x', padx=18, pady=(2, 14))

        actions = ctk.CTkFrame(page, fg_color='transparent')
        actions.pack(fill='x', padx=36, pady=(0, 14))
        button_text = "שליפה מלאה – כל 37 התרחישים"
        combined_button = self.make_primary_button(actions, button_text, width=280)
        combined_button.pack(side='right')

        result_card = self.make_card(page, "יומן שליפה", fill='both', expand=True)
        result_text = ctk.CTkTextbox(
            result_card, font=self.fonts['small'], wrap='word', corner_radius=10,
            fg_color=COLORS['background'], border_width=0, text_color=COLORS['text'],
        )
        result_text.pack(fill='both', expand=True, padx=20, pady=(6, 18))
        result_text.tag_config('rtl', justify='right')

        # עדכון סטטוס (thread-safe – חייב main thread ב-Tkinter)
        def update_status(message):
            self.root.after(0, lambda m=message: status_label.configure(text=f"{m}  ●"))

        # הצגת תוצאות (thread-safe)
        def display_results(message):
            def _append(m=message):
                result_text.insert('end', rtl(m) + "\n", 'rtl')
                result_text.see('end')
            self.root.after(0, _append)

        # שליפה משולבת עם יצירת MDB
        def start_combined_scraping():
            combined_button.configure(state='disabled', text="מעבד כל התרחישים...")

            def scrape_task():
                scraper = None
                results = {}
                try:
                    from BituahRechev.insurance_scraper import InsuranceScraper
                    print("--- Insurance: starting full fetch ---")

                    scraper = InsuranceScraper()
                    results = scraper.scrape_all_insurance_data(
                        update_callback=update_status,
                        display_callback=display_results
                    )
                except Exception as e:
                    display_results(f"❌ שגיאה: {str(e)}")
                    traceback.print_exc()
                    results = {'error': str(e), 'total_success': 0}
                finally:
                    if scraper:
                        scraper.cleanup()

                    def finish_ui():
                        from tkinter import messagebox
                        combined_button.configure(state='normal', text=button_text)
                        failure = None
                        if results.get('error'):
                            failure = f"Insurance: {results['error']}"
                        elif results.get('insufficient_data'):
                            failure = f"Insurance: no data retrieved ({results.get('scraped_count', 0)}/37)"
                        elif results.get('total_success', 0) <= 0:
                            failure = "Insurance: could not reach the site or no data found"
                        elif results.get('partial_data'):
                            failure = f"Insurance: partial data ({results.get('total_success', 0)}/37)"
                        elif not results.get('mdb_path'):
                            failure = "Insurance: KNE/MDB file was not created"
                        elif not results.get('par_rech_updated'):
                            failure = "Insurance: par_rech.dat was not updated"
                        if failure:
                            app_logging.report_failure(failure)
                        if results.get('error'):
                            messagebox.showerror("שגיאה", f"שגיאה: {results['error']}")
                        elif results.get('insufficient_data'):
                            msg = (
                                f"לא נשלפו נתונים ({results.get('scraped_count', 0)}/37).\n"
                                f"לא נוצר KNE ולא עודכן par_rech.\n\n"
                                f"בדקי חיבור לאינטרנט ונסי שוב."
                            )
                            messagebox.showwarning("אין נתונים", msg)
                        elif results.get('total_success', 0) > 0:
                            msg = f"שליפה הושלמה!\n"
                            msg += f"רכב פרטי: {results.get('private_success', 0)}/24\n"
                            msg += f"רכב מסחרי: {results.get('commercial_success', 0)}/10\n"
                            msg += f"רכב מיוחד: {results.get('special_success', 0)}/3\n"
                            msg += f"סך הכל: {results.get('total_success', 0)}/37 תרחישים"
                            if results.get('partial_data'):
                                msg += f"\n\nשים לב: נתונים חלקיים - הקבצים נוצרו עם מה שנשלף."
                            if results.get('image_path'):
                                msg += f"\n\n📷 טבלאות: {results['image_path']}"
                            if results.get('mdb_path'):
                                msg += f"\n📊 MDB: {results['mdb_path']}"
                            elif not results.get('partial_data'):
                                msg += f"\n\n⚠️ KNE לא נוצר - בדקי את הלוג"
                            if results.get('par_rech_updated'):
                                msg += f"\n📋 par_rech.dat עודכן"
                            elif results.get('mdb_path'):
                                msg += f"\n\n⚠️ par_rech.dat לא עודכן - בדקי את הלוג"
                            messagebox.showinfo("הושלם", msg)
                        else:
                            messagebox.showerror("שגיאה", "לא ניתן להתחבר לאתר הביטוח או לא נמצאו נתונים")

                    self.root.after(0, finish_ui)

            threading.Thread(target=scrape_task, daemon=True).start()

        combined_button.configure(command=start_combined_scraping)
        return page

    # ------------------------------------------------------------ מדדים

    def create_madadim_page(self):
        page = self.make_page(
            "מדדים",
            "12 מדדים: 11 מהלשכה המרכזית לסטטיסטיקה, ומדד המחירים לצרכן של ארה\"ב (BLS)"
        )

        actions = ctk.CTkFrame(page, fg_color='transparent')
        actions.pack(fill='x', padx=36, pady=(0, 14))

        self.madadim_fetch_button = self.make_primary_button(
            actions, "שלוף את כל המדדים", command=self.fetch_all_madadim)
        self.madadim_fetch_button.pack(side='right')

        # המשך מקובץ קיים — למשל אחרי שהתהליך נעצר באמצע
        self.madadim_continue_button = RButton(
            actions, text=f"המשך מהקובץ הקיים ל-{APP}", font=self.fonts['button'], height=44, width=240,
            corner_radius=10, fg_color=COLORS['neutral'], hover_color=COLORS['neutral_hover'],
            text_color=COLORS['text'], command=self.continue_madadim_entry,
        )
        self.madadim_continue_button.pack(side='right', padx=(0, 10))

        RButton(
            actions, text=f"סיסמת {APP}", font=self.fonts['button'], height=44, width=130,
            corner_radius=10, fg_color=COLORS['neutral'], hover_color=COLORS['neutral_hover'],
            text_color=COLORS['text'], command=self.save_entry_login,
        ).pack(side='right', padx=(0, 10))

        # כפתור ביטול ההמתנה — מוצג רק כשמחכים שהלמ"ס תעלה את כל המדדים
        self.madadim_cancel_button = RButton(
            actions, text="הפסק המתנה", font=self.fonts['button'], height=44, width=150,
            corner_radius=10, fg_color=COLORS['neutral'], hover_color=COLORS['neutral_hover'],
            text_color=COLORS['text'], command=self.cancel_madadim_wait,
        )

        result_card = self.make_card(page, "תוצאות", fill='both', expand=True, pady=(0, 24))
        self.results_frame = ctk.CTkScrollableFrame(
            result_card, fg_color='transparent',
            scrollbar_button_color=COLORS['border'],
            scrollbar_button_hover_color=COLORS['neutral_hover'])
        self.results_frame.pack(fill='both', expand=True, padx=12, pady=(4, 14))
        self.make_text_label(
            self.results_frame,
            "לחצי על \"שלוף את כל המדדים\". אם הלמ\"ס עוד לא העלתה את כל המדדים, "
            "התוכנה תחכה ותבדוק שוב אוטומטית.\n"
            f"כשכל הערכים קיימים ממשיכים להזנה ל-{APP} ול-{RELEASE} — ושום דבר לא נשמר או עולה בלי אישור שלך.",
            COLORS['text_secondary'],
        ).pack(fill='x', padx=8, pady=8)
        return page

    def _madadim_result(self, text, color=None, font=None):
        self.make_text_label(self.results_frame, text, color,
                             font=font or self.fonts['text']).pack(fill='x', padx=8, pady=6)

    def _start_madadim(self, message):
        """מנקה את התוצאות ונועל את הכפתורים. False אם כבר רץ תהליך."""
        if getattr(self, '_madadim_running', False):
            return False
        for widget in self.results_frame.winfo_children():
            widget.destroy()
        self._madadim_status_label = self.make_text_label(self.results_frame, message)
        self._madadim_status_label.pack(fill='x', padx=8, pady=8)
        self._madadim_running = True
        self._madadim_cancel = threading.Event()
        self.madadim_fetch_button.configure(state='disabled')
        self.madadim_continue_button.configure(state='disabled')
        return True

    def _finish_madadim(self):
        self._madadim_running = False
        self.madadim_cancel_button.pack_forget()
        self.madadim_fetch_button.configure(state='normal', text="שלוף את כל המדדים")
        self.madadim_continue_button.configure(state='normal')

    def _madadim_wait(self, seconds):
        """המתנה עם כפתור "הפסק המתנה". True אם המשתמשת הפסיקה."""
        self.root.after(0, lambda: (
            self.madadim_fetch_button.configure(text="ממתין למדדים..."),
            self.madadim_cancel_button.pack(side='right', padx=(0, 10)),
        ))
        stopped = self._madadim_cancel.wait(seconds)
        self.root.after(0, lambda: (
            self.madadim_cancel_button.pack_forget(),
            self.madadim_fetch_button.configure(text="שולף מדדים..."),
        ))
        return stopped

    @staticmethod
    def _message_box(title, text, flags):
        """הודעה מעל כל החלונות (גם מעל תוכנת ההזנה), מימין לשמאל. אפשר לקרוא מכל thread."""
        import win32api
        import win32con
        return win32api.MessageBox(
            0, text, title,
            flags | win32con.MB_TOPMOST | win32con.MB_SETFOREGROUND | win32con.MB_RIGHT | win32con.MB_RTLREADING)

    def _madadim_confirm(self, title, text, ok_cancel=False):
        import win32con
        if ok_cancel:
            return self._message_box(title, text, win32con.MB_OKCANCEL | win32con.MB_ICONINFORMATION) == win32con.IDOK
        # ברירת המחדל היא "לא", כדי ש-Enter בטעות לא ישמור לפרודקשן
        return self._message_box(title, text, win32con.MB_YESNO | win32con.MB_ICONQUESTION
                                 | win32con.MB_DEFBUTTON2) == win32con.IDYES

    def save_entry_login(self):
        """שמירה חד-פעמית של הכניסה ל-תוכנת ההזנה ב-Windows Credential Manager (לא בקובץ ולא בלוג)"""
        from tkinter import messagebox, simpledialog
        from Madadim import entry_window
        user = simpledialog.askstring(f"כניסה ל-{APP}", "שם משתמש:", parent=self.root)
        if not user:
            return
        password = simpledialog.askstring(f"כניסה ל-{APP}", "סיסמה:", show="*", parent=self.root)
        if not password:
            return
        entry_window.save_login(user.strip(), password)
        messagebox.showinfo(f"כניסה ל-{APP}", f"נשמר. מעכשיו הכניסה ל-{APP} תהיה אוטומטית.", parent=self.root)

    def continue_madadim_entry(self):
        """הזנה ל-תוכנת ההזנה ו-קובץ העדכון מקובץ ה-TXT שכבר קיים"""
        if not self._start_madadim("קורא את קובץ המדדים..."):
            return

        def task():
            try:
                self._run_madadim_flow(MadadimScraper().get_file_path())
            finally:
                self.root.after(0, self._finish_madadim)

        threading.Thread(target=task, daemon=True).start()

    def _run_madadim_flow(self, txt_path):
        """TXT → תוכנת ההזנה → קובץ העדכון. רץ ב-thread של הרקע, ובסוף מציג הודעה ושולח מייל."""
        import win32con
        from Madadim import madadim_flow

        stage = {'text': ""}

        def status(msg):
            stage['text'] = msg
            print(f"Indices flow: {msg}")
            self.root.after(0, lambda: self._madadim_result(msg))

        try:
            uploaded, indices = madadim_flow.run(txt_path, self._madadim_confirm, status)
            if uploaded:
                title = f"המדדים של {indices.period} הוזנו ועלו ללקוחות"
            else:
                title = f"המדדים של {indices.period} הוזנו, אבל {RELEASE} לא הועלה (לא אישרת)"
            lines, color, icon = indices.lines(), COLORS['success' if uploaded else 'warning'], win32con.MB_ICONINFORMATION
        except Exception as e:
            if not isinstance(e, madadim_flow.EntryStopped):
                traceback.print_exc()
            title = "התהליך נעצר"
            lines = [str(e), f"השלב האחרון: {stage['text']}"]
            color, icon = COLORS['error'], win32con.MB_ICONERROR
            print(f"ERROR: Indices flow stopped: {e}")

        self.root.after(0, lambda: self._madadim_result(title, color, self.fonts['card_title']))
        if color == COLORS['error']:
            self.root.after(0, lambda: self._madadim_result("\n".join(lines), color))
        try:
            self._send_madadim_email(title, lines)
        except Exception as e:
            print(f"WARNING: could not send the indices email: {e}")
            lines = lines + ["", "המייל לא נשלח (בדקי ש-Outlook פתוח)."]
        self._message_box("מדדים", title + "\n\n" + "\n".join(lines), win32con.MB_OK | icon)

    @staticmethod
    def _send_madadim_email(title, lines):
        import html
        cwd = os.getcwd()
        import auto_check  # מחליף את התיקייה הנוכחית בזמן הייבוא
        os.chdir(cwd)
        body = "<br>".join(html.escape(line).replace("\n", "<br>") for line in lines)
        auto_check.send_email(
            f"מדדים: {title}",
            f'<div dir="rtl" style="font-family:Segoe UI,Arial;font-size:14px"><h3>{html.escape(title)}</h3>{body}</div>')

    def fetch_all_madadim(self):
        """שליפת כל המדדים (ברקע כדי שלא יקפיא את הממשק), ואז המשך ל-תוכנת ההזנה ול-קובץ העדכון"""
        if not self._start_madadim("מתחיל שליפת כל המדדים..."):
            return
        self.madadim_fetch_button.configure(text="שולף מדדים...")

        def scrape_task():
            try:
                print("--- Indices: starting fetch ---")
                scraper = MadadimScraper()

                def update_status(msg):
                    self.root.after(0, lambda: self._madadim_status_label.configure(text=msg))

                # בדיקה ב-API בלבד: מחכים עד שהלמ"ס תעלה את כל המדדים, בלי לסגור את התוכנה
                total = len(scraper.cbs_indicators)
                while True:
                    update_status("בודק אם כל מדדי הלמ\"ס כבר באתר...")
                    available = {name: scraper.scrape_cbs_indicator(name, code)
                                 for name, code in scraper.cbs_indicators.items()}
                    missing_now = [name for name, value in available.items() if not value]
                    if not missing_now:
                        update_status("כל מדדי הלמ\"ס באתר! שולף אותם, ואחר כך את מדד BLS (Chrome)...")
                        cbs_results, bls_value = scraper.scrape_all_cbs_indicators()
                        # בלי BLS לא יוצרים קובץ ולא מזינים — מחכים שיופיע באחד משני האתרים
                        if bls_value or scraper.missing_cbs_indicators(cbs_results):
                            break
                        next_check = (datetime.now() + timedelta(seconds=MADADIM_BLS_RECHECK_SECONDS)).strftime('%H:%M')
                        update_status(
                            "כל מדדי הלמ\"ס קיימים, אבל מדד ארה\"ב (BLS) עוד לא פורסם, גם לא באתר הגיבוי.\n"
                            f"בודק שוב ב-{next_check}. לא ייווצר קובץ בלי כל הערכים. אל תסגרי את התוכנה."
                        )
                        if self._madadim_wait(MADADIM_BLS_RECHECK_SECONDS):
                            update_status("ההמתנה הופסקה. אפשר ללחוץ שוב על הכפתור מתי שתרצי.")
                            return
                        continue
                    next_check = (datetime.now() + timedelta(seconds=MADADIM_RECHECK_SECONDS)).strftime('%H:%M')
                    missing_lines = "\n".join(f"• {name}" for name in missing_now)
                    update_status(
                        f"הלמ\"ס עדיין לא העלתה את כל המדדים — חסרים {len(missing_now)} מתוך {total}:\n"
                        f"{missing_lines}\n\n"
                        f"ממתין ובודק שוב כל {MADADIM_RECHECK_SECONDS // 60} דקות (בדיקה הבאה ב-{next_check}).\n"
                        "כשכל המדדים יעלו — השליפה תתחיל אוטומטית. אל תסגרי את התוכנה."
                    )
                    if self._madadim_wait(MADADIM_RECHECK_SECONDS):
                        update_status("ההמתנה הופסקה. אפשר ללחוץ שוב על הכפתור מתי שתרצי.")
                        return

                saved, missing = scraper.save_complete_cbs_file(cbs_results, bls_value)

                def show_results():
                    for widget in self.results_frame.winfo_children():
                        widget.destroy()
                    if saved:
                        self._madadim_result(f"הושלמה שליפת {len(cbs_results)} מדדים מהלמ\"ס!",
                                             COLORS['success'], self.fonts['card_title'])
                        results_text = "מדדים ששלפנו:\n"
                        for name, value in cbs_results.items():
                            results_text += f"• {name}: {value}\n"
                        results_text += f"• Consumer Price Index (BLS): {bls_value}\n"
                        self._madadim_result(results_text)
                    elif missing:
                        missing_lines = "\n".join(f"• {name}" for name in missing)
                        self._madadim_result(
                            f"עדיין אין את כל המדדים.\n"
                            f"חסרים {len(missing)} מתוך {len(scraper.cbs_indicators) + 1}:\n"
                            f"{missing_lines}\n\n"
                            "לא נוצר קובץ. אפשר לנסות שוב מאוחר יותר.",
                            COLORS['error'],
                        )
                    else:
                        self._madadim_result(
                            "לא הצלחנו לשלוף מדדים. בדקי חיבור לאינטרנט (ול-Chrome עבור מדד BLS) ונסי שוב.",
                            COLORS['error'],
                        )
                        app_logging.report_failure("Indices: could not fetch the indices")

                self.root.after(0, show_results)
                if saved:
                    self._run_madadim_flow(scraper.get_file_path())

            except Exception as e:
                traceback.print_exc()
                app_logging.report_failure(f"Indices: {e}")

                def show_error(err=e):
                    for widget in self.results_frame.winfo_children():
                        widget.destroy()
                    self._madadim_result(f"שגיאה: {str(err)}", COLORS['error'])
                self.root.after(0, show_error)
            finally:
                self.root.after(0, self._finish_madadim)

        threading.Thread(target=scrape_task, daemon=True).start()

    def cancel_madadim_wait(self):
        """הפסקת ההמתנה למדדי הלמ\"ס"""
        cancel = getattr(self, '_madadim_cancel', None)
        if cancel:
            cancel.set()
        self.madadim_cancel_button.pack_forget()

    # ------------------------------------------------------------ חלון לוג

    def show_log_window(self, failure_reason=None):
        """פתיחת חלון הלוג (או הבאתו לקדמה). failure_reason — מציג פס אדום עם סיבת הכשל"""
        if self.log_window is None or not self.log_window.winfo_exists():
            self.log_window = LogWindow(self.root)
        self.log_window.show(failure_reason)

    def run(self):
        """הפעלת האפליקציה הראשית"""
        self.root.mainloop()


class LogWindow(ctk.CTkToplevel):
    """חלון לוג חי: מציג את כל ההדפסות של התוכנה (באנגלית), עם הדגשת שגיאות"""

    LEVEL_COLORS = {'error': '#F87171', 'warning': '#FBBF24', 'ok': '#4ADE80', 'info': '#E2E8F0'}

    def __init__(self, master):
        super().__init__(master, fg_color=COLORS['background'])
        self.title("Log")
        self.geometry("980x560")
        self.minsize(640, 320)
        self._queue = queue.Queue()

        self.banner = ctk.CTkFrame(self, fg_color='#FEE2E2', corner_radius=10)
        self.banner_label = RLabel(self.banner, text="", font=ctk.CTkFont(FONT_FAMILY, 13, 'bold'),
                                   text_color=COLORS['error'], anchor='e', justify='right')
        self.banner_label.pack(fill='x', padx=14, pady=10)

        toolbar = ctk.CTkFrame(self, fg_color='transparent')
        toolbar.pack(fill='x', padx=16, pady=(14, 8))
        self.toolbar = toolbar
        for text, command in (("Open logs folder", self.open_folder),
                              ("Copy all", self.copy_all),
                              ("Clear view", self.clear_view)):
            ctk.CTkButton(
                toolbar, text=text, command=command, height=32, width=130, corner_radius=8,
                font=ctk.CTkFont(FONT_FAMILY, 12), fg_color=COLORS['surface'],
                hover_color=COLORS['neutral'], text_color=COLORS['text'],
                border_width=1, border_color=COLORS['border'],
            ).pack(side='left', padx=(0, 8))
        ctk.CTkLabel(toolbar, text=app_logging.get_log_dir(), font=ctk.CTkFont(FONT_FAMILY, 11),
                     text_color=COLORS['text_secondary'], anchor='e').pack(side='right', fill='x', expand=True)

        self.text = ctk.CTkTextbox(
            self, font=ctk.CTkFont('Consolas', 12), wrap='none', corner_radius=10,
            fg_color='#0F172A', text_color='#E2E8F0', border_width=0,
            scrollbar_button_color='#334155', scrollbar_button_hover_color='#475569',
        )
        self.text.pack(fill='both', expand=True, padx=16, pady=(0, 16))
        for level, color in self.LEVEL_COLORS.items():
            self.text.tag_config(level, foreground=color)

        for line, level in app_logging.get_lines():
            self._append(line, level)
        self.text.see('end')
        self.text.configure(state='disabled')

        app_logging.add_listener(self._on_line)
        self.protocol("WM_DELETE_WINDOW", self.close)
        self._poll()

    def show(self, failure_reason=None):
        if failure_reason:
            self.banner_label.configure(text=f"משהו נכשל: {failure_reason}\nהפרטים בלוג למטה (שורות אדומות).")
            self.banner.pack(fill='x', padx=16, pady=(14, 0), before=self.toolbar)
        self.deiconify()
        self.text.see('end')
        # ב-Windows חלון CTkToplevel חדש נדחף לפעמים מאחורי החלון הראשי — מביאים לקדמה אחרי רגע
        self.after(200, self._bring_to_front)

    def _bring_to_front(self):
        self.lift()
        self.attributes('-topmost', True)
        self.after(100, lambda: self.attributes('-topmost', False))
        self.focus_force()

    def _on_line(self, line, level):
        self._queue.put((line, level))  # נקרא מכל thread

    def _poll(self):
        if not self.winfo_exists():
            return
        lines = []
        try:
            while True:
                lines.append(self._queue.get_nowait())
        except queue.Empty:
            pass
        if lines:
            at_bottom = self.text.yview()[1] >= 0.999
            self.text.configure(state='normal')
            for line, level in lines:
                self._append(line, level)
            self.text.configure(state='disabled')
            if at_bottom:
                self.text.see('end')
        self.after(250, self._poll)

    def _append(self, line, level):
        self.text.insert('end', line + "\n", level)

    def open_folder(self):
        folder = app_logging.get_log_dir()
        os.makedirs(folder, exist_ok=True)
        os.startfile(folder)

    def copy_all(self):
        self.clipboard_clear()
        self.clipboard_append(self.text.get('1.0', 'end'))

    def clear_view(self):
        self.text.configure(state='normal')
        self.text.delete('1.0', 'end')
        self.text.configure(state='disabled')
        self.banner.pack_forget()

    def close(self):
        app_logging.remove_listener(self._on_line)
        self.destroy()


def main():
    """פונקציה ראשית"""
    app = MainApplication()
    app.run()


if __name__ == "__main__":
    main()
