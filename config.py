#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
קובץ הגדרות מרכזי לתוכנה
מכיל את כל הנתיבים והגדרות של המערכת
"""

import os

# הגדרות פרטיות לסביבה (נתיבי שרת, מייל) נמצאות ב-config_local.py, שלא נכנס ל-git.
# להתקנה חדשה: להעתיק את config_local.example.py ל-config_local.py ולמלא.
try:
    import config_local as _local
except ImportError:
    _local = None


def _setting(name, default):
    return getattr(_local, name, default)


# תיקיית הבסיס לכל הפרמטרים
BASE_PARAMETERS_PATH = _setting(
    "BASE_PARAMETERS_PATH", os.path.join(os.path.expanduser("~"), "Desktop", "parametrsUpdate"))

# תיקיית יעד לקבצי מדדים
MADADIM_OUTPUT_PATH = os.path.join(BASE_PARAMETERS_PATH, "Madadim")

# פורמט שם קובץ מדדים: madadimMMYY.txt
# דוגמה: madadim0924.txt (ספטמבר 2024)
MADADIM_FILENAME_FORMAT = "madadim{month:02d}{year:02d}.txt"

# נתיבי ביטוח רכב (BituahRechev)

# תיקיית יעד לקבצי ביטוח רכב
BITUAH_RECHEV_OUTPUT_PATH = os.path.join(BASE_PARAMETERS_PATH, "BituahRechev")

# נתיב מקור לקובץ par_rech.dat (לקריאה)
BITUAH_RECHEV_PARAM_SOURCE_PATH = _setting("BITUAH_RECHEV_PARAM_SOURCE_PATH", r"P:\path\to\params")
BITUAH_RECHEV_PARAM_SOURCE_FILE = os.path.join(BITUAH_RECHEV_PARAM_SOURCE_PATH, "par_rech.dat")

# פורמט שם קובץ תמונת טבלאות: insurance_tables_YYYYMMDD_HHMMSS.png
BITUAH_RECHEV_IMAGE_FILENAME_FORMAT = "insurance_tables_{timestamp}.png"

# פורמט שם קובץ MDB: insurance_data_YYYYMMDD_HHMMSS.mdb
BITUAH_RECHEV_MDB_FILENAME_FORMAT = "insurance_data_{timestamp}.mdb"


# תיקיית יעד לקבצי דלק
DELEK_OUTPUT_PATH = os.path.join(BASE_PARAMETERS_PATH, "DELEK")

# נתיב מקור לקובץ par_dlk.dat (לקריאה)
DELEK_PARAM_SOURCE_PATH = _setting("DELEK_PARAM_SOURCE_PATH", r"P:\path\to\params")
DELEK_PARAM_SOURCE_FILE = os.path.join(DELEK_PARAM_SOURCE_PATH, "par_dlk.dat")

# פורמט שם קובץ טקסט: DDMMYY.txt
# דוגמה: 200924.txt (20 ספטמבר 2024)
DELEK_TEXT_FILENAME_FORMAT = "{day:02d}{month:02d}{year:02d}.txt"

# פורמט שם קובץ MDB: DDMMYY.mdb
# דוגמה: 200924.mdb (20 ספטמבר 2024)
DELEK_MDB_FILENAME_FORMAT = "{day:02d}{month:02d}{year:02d}.mdb"

# הגדרות כלליות

# יצירת תיקיות באופן אוטומטי אם לא קיימות
AUTO_CREATE_DIRECTORIES = True

# קידוד קבצים
DEFAULT_ENCODING = 'utf-8'

# הגדרות זמן
# יום וזמן גבול לחישוב חודש קודם (למדדים)
# אם היום <= 15 והשעה לפני 18:30, נחזור עוד חודש אחורה
MADADIM_DAY_THRESHOLD = 15
MADADIM_TIME_THRESHOLD = (18, 30)  # (שעה, דקות)

# Timeout לשליפת מדד BLS (ארה"ב). האתר איטי ובודק בוטים — מחכים לנתון.
BLS_FETCH_TIMEOUT_SECONDS = 90


# הגדרות אתרים חיצוניים

# API מדדי מחירים של הלמ"ס
CBS_API_URL = "https://api.cbs.gov.il/index/data/price"

# אתר הלמ"ס (מחולל מדדים)
CBS_URL = "https://www.cbs.gov.il/he/Statistics/Pages/%D7%9E%D7%97%D7%95%D7%9C%D7%9C%D7%99%D7%9D/%D7%9E%D7%97%D7%95%D7%9C%D7%9C-%D7%9E%D7%97%D7%99%D7%A8%D7%99%D7%9D.aspx"

# אתר BLS (מדד אמריקאי)
BLS_URL = "https://data.bls.gov/dataViewer/view/timeseries/CUUR0000SA0"

# גיבוי CPI אם BLS לא נטען / לא עודכן לחודש היעד
US_INFLATION_CPI_URL = (
    "https://www.usinflationcalculator.com/inflation/"
    "consumer-price-index-and-annual-percent-changes-from-1913-to-2008/"
)

# אתר משרד התחבורה / רשות שוק ההון (ביטוח רכב)
CMA_CAR_BASE_URL = "https://car.cma.gov.il"
MINISTRY_OF_TRANSPORT_URL = f"{CMA_CAR_BASE_URL}/Parameters/Get?next_page=2&curr_page=1&playAnimation=true&fontSize=12"
CMA_CALCULATE_URL = f"{CMA_CAR_BASE_URL}/Parameters/Calculate"
CMA_SHEET_PARAMS_URL = f"{CMA_CAR_BASE_URL}/Parameters/GetParametersPerSheet"

# אתר פז (דלק)
PAZ_URL = "https://www.paz.co.il/price-lists"

# אתר delekulator (מחיר שירות עצמי)
DELEKULATOR_URL = "https://delekulator.co.il/היסטוריית-מחירי-הדלק/"

# אתר מגדל (מחיר שירות עצמי - גיבוי כש-delekulator לא מכיל את התאריך)
MIGDAL_FUEL_URL = "https://migdal-webpages.energy-apps.org/fuelCalculator"
MIGDAL_FUEL_API_URL = "https://migdal-api.energy-apps.org/api/FuelPrice/GetLatestPrice"


# בדיקה יומית אוטומטית (auto_check.py)

# כתובת לקבלת עדכונים מהבדיקה היומית (נשלח דרך Outlook)
AUTO_CHECK_NOTIFY_EMAIL = _setting("AUTO_CHECK_NOTIFY_EMAIL", "")

# True = כשנמצא עדכון באתר — מריצים אוטומטית ושולחים מייל אחרי.
# False = רק שולחים מייל שצריך להריץ.
AUTO_RUN_UPDATES = True

# תיקייה ללוגים, קובץ מצב וגיבויים של הבדיקה היומית
AUTO_CHECK_PATH = os.path.join(BASE_PARAMETERS_PATH, "auto_check")

# כמה ימים אחרי תאריך «תקף מ» של הדלק ממשיכים לנסות להשלים מחיר שירות עצמי חסר
DELEK_SELF_SERVICE_RETRY_DAYS = 3

# מה הבדיקה היומית מריצה (מדדים — ידני בינתיים, לא בבדיקה היומית)
AUTO_CHECK_SOURCES = ("fuel", "insurance")

# ימים בחודש שבהם הבדיקה היומית לא עושה כלום (הכנת העלאה לפרודקשן)
AUTO_CHECK_SKIP_DAYS = (12, 13, 14, 15)

# תיקיית העדכון החודשי: קבצי PARAM + קובץ KNE מאוחד (דלק + ביטוח חובה)
UPDATE_MONTH_FILES_PATH = _setting("UPDATE_MONTH_FILES_PATH", r"P:\path\to\monthly_update")
# תיקיית הקבצים שיצאו ללקוחות — רק קריאה והעתקה, אף פעם לא עורכים / מוחקים / מעבירים
FILES_RELEASED_PATH = _setting("FILES_RELEASED_PATH", r"P:\path\to\released")
# שם קובץ ה-KNE: עד היום הזה בחודש (כולל) — החודש הנוכחי, אחריו — החודש הבא
KNE_MONTH_SWITCH_DAY = 15

# קובץ ה-SRV: אחרי שה-KNE וה-PARAM הועברו ל-Files, מורידים אותו (הקישור הראשון בדף Download Srv.html)
# ומעדכנים בו את התאריך והשעה של השורה הראשונה, של ה-KNE ושל קובצי ה-PARAM שהתעדכנו
SRV_DOWNLOAD_URL = _setting("SRV_DOWNLOAD_URL", "")
SRV_FILENAME = "srvfiles.xml"
SRV_TIME = "12:00:00"

# הזנת המדדים לתוכנת ההזנה, בנייה והעלאה של קובץ העדכון (Madadim/madadim_flow.py) — עובד מול הפרודקשן
ENTRY_APP_NAME = _setting("ENTRY_APP_NAME", "תוכנת ההזנה")
ENTRY_APP_EXE = _setting("ENTRY_APP_EXE", "")
RELEASE_NAME = _setting("RELEASE_NAME", "קובץ העדכון")
# הכלי שבונה ומעלה את קובץ העדכון, קובץ ההגדרות שלו, תיקיית הפלט ושם קובץ הנתונים שהוא כותב
RELEASE_TOOL_EXE = _setting("RELEASE_TOOL_EXE", "")
RELEASE_TOOL_CONFIG = _setting("RELEASE_TOOL_CONFIG", "")
RELEASE_OUTPUT_PATH = _setting("RELEASE_OUTPUT_PATH", "")
RELEASE_DATA_FILE = _setting("RELEASE_DATA_FILE", "")


# פונקציות עזר

def ensure_directories_exist():
    """יוצר את כל התיקיות הנדרשות אם הן לא קיימות"""
    if AUTO_CREATE_DIRECTORIES:
        directories = [
            MADADIM_OUTPUT_PATH,
            BITUAH_RECHEV_OUTPUT_PATH,
            DELEK_OUTPUT_PATH
        ]
        
        for directory in directories:
            os.makedirs(directory, exist_ok=True)
            print(f"Folder ready: {directory}")

def get_madadim_file_path(month, year):
    """מחזיר נתיב מלא לקובץ מדדים"""
    filename = MADADIM_FILENAME_FORMAT.format(month=month, year=year % 100)
    return os.path.join(MADADIM_OUTPUT_PATH, filename)

def get_bituah_rechev_image_path(timestamp):
    """מחזיר נתיב מלא לקובץ תמונת טבלאות ביטוח"""
    filename = BITUAH_RECHEV_IMAGE_FILENAME_FORMAT.format(timestamp=timestamp)
    return os.path.join(BITUAH_RECHEV_OUTPUT_PATH, filename)

def get_bituah_rechev_mdb_path(timestamp):
    """מחזיר נתיב מלא לקובץ MDB ביטוח"""
    filename = BITUAH_RECHEV_MDB_FILENAME_FORMAT.format(timestamp=timestamp)
    return os.path.join(BITUAH_RECHEV_OUTPUT_PATH, filename)

def get_delek_text_path(day, month, year):
    """מחזיר נתיב מלא לקובץ טקסט דלק"""
    filename = DELEK_TEXT_FILENAME_FORMAT.format(day=day, month=month, year=year % 100)
    return os.path.join(DELEK_OUTPUT_PATH, filename)

def get_delek_mdb_path(day, month, year):
    """מחזיר נתיב מלא לקובץ MDB דלק"""
    filename = DELEK_MDB_FILENAME_FORMAT.format(day=day, month=month, year=year % 100)
    return os.path.join(DELEK_OUTPUT_PATH, filename)


"""
אם תרצה להעביר את התוכנה למקום אחר, העתק את כל תיקיית UpdateDelek (לא רק את ה-EXE)
התיקייה _internal חייבת להישאר לצד ה-EXE
"""


# ===================================
# הרצת בדיקות בעת טעינת הקובץ
# ===================================

if __name__ == "__main__":
    ensure_directories_exist()
    print("\nAll folders ready!")

