# -*- coding: utf-8 -*-
"""
הגדרות פרטיות לסביבה. להעתיק לקובץ config_local.py (שלא נכנס ל-git) ולמלא.
כל הגדרה שלא מופיעה כאן מקבלת את ברירת המחדל מ-config.py.
"""

# תיקיית הבסיס לקבצים שנוצרים (ברירת מחדל: Desktop\parametrsUpdate של המשתמש)
# BASE_PARAMETERS_PATH = r"C:\Users\<user>\Desktop\parametrsUpdate"

# התיקייה בשרת עם par_dlk.dat ו-par_rech.dat הנוכחיים
DELEK_PARAM_SOURCE_PATH = r"P:\path\to\params"
BITUAH_RECHEV_PARAM_SOURCE_PATH = r"P:\path\to\params"

# תיקיית העדכון החודשי, ותיקיית הקבצים שיצאו ללקוחות (רק קריאה והעתקה)
UPDATE_MONTH_FILES_PATH = r"P:\path\to\monthly_update"
FILES_RELEASED_PATH = r"P:\path\to\released"

# הקישור הראשון בדף Download Srv.html ("Click to Download Real Srv file")
SRV_DOWNLOAD_URL = "http://server/path/to/srvfiles.xml"

# כתובת לקבלת המיילים של הבדיקה היומית
AUTO_CHECK_NOTIFY_EMAIL = "name@example.com"
