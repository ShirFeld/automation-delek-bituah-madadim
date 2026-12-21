#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
בדיקה יומית אוטומטית — דלק וביטוח חובה (מדדים — רק עם --only madadim).

לכל מקור: בודקים באתר אם יש נתון חדש ומשווים לקבצים בשרת (P:) ובתיקייה המקומית.
  • הכל תואם           → לא עושים כלום.
  • יש נתון חדש באתר   → מריצים את הלוגיקה הקיימת (כמו הכפתור בתוכנה), מעבירים לתיקיית העדכון החודשי
                         (קובץ KNE מאוחד + PARAM, ראו kne_publisher.py), מורידים ומעדכנים את
                         srvfiles.xml (ראו srv_updater.py) ושולחים מייל.
  • שגיאה              → שולחים מייל שגיאה (פעם ביום לכל מקור).
בימים AUTO_CHECK_SKIP_DAYS (12–15) לא עושים כלום.

הרצה:
  python auto_check.py                  בדיקה + הרצה + מייל (כמו במשימה המתוזמנת)
  python auto_check.py --check-only     רק בדיקה, בלי להריץ עדכונים
  python auto_check.py --no-email       מדפיס את המייל במקום לשלוח
  python auto_check.py --only fuel      רק מקור אחד (fuel / insurance / madadim)
"""

import argparse
import json
import os
import shutil
import sys
import time
import traceback
from datetime import datetime, timedelta

ROOT = os.path.dirname(os.path.abspath(__file__))
os.chdir(ROOT)
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import config  # noqa: E402

CHECK_DIR = getattr(config, "AUTO_CHECK_PATH", os.path.join(config.BASE_PARAMETERS_PATH, "auto_check"))
STATE_FILE = os.path.join(CHECK_DIR, "state.json")
LOCK_FILE = os.path.join(CHECK_DIR, "auto_check.lock")
LOG_DIR = os.path.join(CHECK_DIR, "logs")
BACKUP_DIR = os.path.join(CHECK_DIR, "backup")
LOCK_STALE_SECONDS = 2 * 60 * 60

SOURCES = ("fuel", "insurance", "madadim")
SOURCE_NAMES = {"fuel": "דלק", "insurance": "ביטוח חובה", "madadim": "מדדים", "srv": "קובץ SRV"}

# סטטוסים
OK = "ok"                    # הכל מעודכן
UPDATED = "updated"          # הורדו נתונים חדשים עכשיו
PENDING = "pending_manual"   # הורד מקומית — מחכה לצעדים הידניים (העלאה לשרת)
NEEDS_RUN = "needs_run"      # יש נתון חדש, אבל ההרצה האוטומטית כבויה
WAITING = "waiting"          # הנתונים באתר עוד לא מלאים — מנסים שוב בבדיקה הבאה
ERROR = "error"


class Result:
    def __init__(self, source, status, title, lines=None, key="", publish=None):
        self.source = source
        self.status = status
        self.title = title
        self.lines = lines or []
        self.key = key  # מזהה המצב — מונע שליחת אותו מייל שוב באותו יום
        # {"kne": ..., "param": ..., "key": ...} — מה להעביר לתיקיית העדכון החודשי
        self.publish = publish
        self.published_now = False

    def notify_key(self):
        return f"{self.status}|{self.key}"


def log(msg):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


# ---------------------------------------------------------------- עזרים כלליים

def read_lines(path, encoding="cp862"):
    """קורא קובץ; מחזיר None אם לא קיים / לא נגיש (למשל P: לא מחובר)."""
    try:
        with open(path, "r", encoding=encoding) as f:
            return [line.rstrip("\r\n") for line in f]
    except OSError:
        return None


def backup_files(paths):
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target = os.path.join(BACKUP_DIR, stamp)
    for path in paths:
        if os.path.exists(path):
            os.makedirs(target, exist_ok=True)
            shutil.copy2(path, target)
            log(f"Backup: {path} -> {target}")


def load_state():
    try:
        with open(STATE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_state(state):
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def acquire_lock():
    if os.path.exists(LOCK_FILE):
        age = time.time() - os.path.getmtime(LOCK_FILE)
        if age < LOCK_STALE_SECONDS:
            return False
        log("Found a stale lock - removing it")
        os.remove(LOCK_FILE)
    with open(LOCK_FILE, "w") as f:
        f.write(f"{os.getpid()} {datetime.now().isoformat()}")
    return True


def release_lock():
    try:
        os.remove(LOCK_FILE)
    except OSError:
        pass


# ---------------------------------------------------------------- דלק

FUEL_COLUMNS = (("98", 3), ("95", 4), ("soler", 5), ("neft", 6))
FUEL_LABELS = {"98": "בנזין 98", "95": "בנזין 95", "soler": "סולר", "neft": "נפט", "atzmai": "שירות עצמי"}


def _fuel_prices_agorot(fuel_data):
    """אותו מיפוי כמו update_par_dlk_file — מחירים באגורות."""
    prices = {}
    for item in fuel_data:
        fuel_type = item["fuel_type"]
        agora = round(item["price"] * 100)
        if "סופר 98" in fuel_type:
            prices["98"] = agora
        elif "בנע 95" in fuel_type or 'בנ"ע 95' in fuel_type:
            prices["95"] = agora
        elif "סולר" in fuel_type:
            prices["soler"] = agora
        elif "נפט" in fuel_type:
            prices["neft"] = agora
    return prices


def _parse_par_dlk_line(line):
    """מחזיר dict של המחירים בשורה (באגורות) + atzmai (None אם ריק)."""
    if len(line) < 9:
        return None
    parts = line.split(line[8])
    if len(parts) < 9:
        return None
    values = {}
    for name, idx in FUEL_COLUMNS:
        text = parts[idx].strip()
        values[name] = int(text) if text.isdigit() else None
    atzmai = parts[7].strip()
    values["atzmai"] = int(atzmai) if atzmai.isdigit() else None
    return values


def _find_par_dlk_line(lines, date_key):
    if not lines:
        return None
    for line in lines:
        if line[:8] == date_key:
            return _parse_par_dlk_line(line)
    return None


def _make_fuel_scraper():
    """ModernFuelScraper בלי חלונות והודעות קופצות."""
    from UpdateDelek import fuel_scraper as fs
    for name in ("showinfo", "showwarning", "showerror"):
        setattr(fs.messagebox, name, lambda *a, **k: None)
    scraper = fs.ModernFuelScraper()
    scraper.root.withdraw()
    scraper.update_status = lambda m: log(f"Fuel: {m}")
    scraper.display_results = lambda data: None
    return fs, scraper


def check_fuel(auto_run):
    from bs4 import BeautifulSoup
    fs, scraper = _make_fuel_scraper()
    try:
        try:
            soup = BeautifulSoup(fs._fetch_paz_html_http(), "html.parser")
            fuel_data = scraper.extract_fuel_data(soup)
        except Exception as e:
            log(f"ERROR: Fuel: Paz HTTP fetch failed: {e}")
            fuel_data = []
        if not fuel_data:
            return Result("fuel", ERROR, "לא הצלחתי לקרוא את מחירון פז",
                          ["האתר לא החזיר טבלת מחירים. ייתכן שהאתר חסום או שמבנה הדף השתנה."],
                          key="paz")

        effective = fs._effective_date_from_fuel_data(fuel_data)
        date_key = effective.strftime("%y/%m/%d")
        site = _fuel_prices_agorot(fuel_data)
        log(f"Fuel: Paz prices effective from {effective:%d/%m/%Y}: {site}")

        allow_empty_atzmai = datetime.now().date() > (
            effective.date() + timedelta(days=getattr(config, "DELEK_SELF_SERVICE_RETRY_DAYS", 3)))

        def complete(row):
            if not row or any(row.get(name) != site.get(name) for name, _ in FUEL_COLUMNS):
                return False
            return row.get("atzmai") is not None or allow_empty_atzmai

        local_path = os.path.join(config.DELEK_OUTPUT_PATH, "par_dlk.dat")
        kne_path = os.path.join(config.DELEK_OUTPUT_PATH, f"kne{effective:%d%m%y}.mdb")
        publish = {"kne": kne_path, "param": local_path, "key": date_key}
        server_lines = read_lines(config.DELEK_PARAM_SOURCE_FILE)
        server_row = _find_par_dlk_line(server_lines, date_key)
        local_row = _find_par_dlk_line(read_lines(local_path), date_key)

        if complete(server_row):
            return Result("fuel", OK, f"מעודכן ({effective:%d/%m/%Y})", key=date_key)

        if complete(local_row):
            lines = [f"נתוני הדלק ל-{effective:%d/%m/%Y} כבר הורדו ל-{local_path},",
                     f"אבל עוד לא מופיעים ב-{config.DELEK_PARAM_SOURCE_FILE}."]
            if server_lines is None:
                lines.append("שימי לב: לא הצלחתי לגשת לשרת (P:).")
            return Result("fuel", PENDING, "הורד, מחכה להעלאה לשרת", lines, key=date_key, publish=publish)

        price_lines = [f"{FUEL_LABELS[n]}: {site.get(n, 0) / 100:.2f} ₪" for n, _ in FUEL_COLUMNS]
        if not auto_run:
            return Result("fuel", NEEDS_RUN, f"יש מחירון חדש מ-{effective:%d/%m/%Y} — צריך להריץ",
                          price_lines, key=date_key)

        log("Fuel: new price list found - running update")
        backup_files([local_path])
        scraper.scrape_fuel_prices()

        local_row = _find_par_dlk_line(read_lines(local_path), date_key)
        if not local_row or any(local_row.get(n) != site.get(n) for n, _ in FUEL_COLUMNS):
            return Result("fuel", ERROR, "ההרצה האוטומטית לא עדכנה את par_dlk.dat",
                          ["פרטים בלוג של הבדיקה."], key=f"run-{date_key}")

        atzmai = local_row.get("atzmai")
        price_lines.append(f"{FUEL_LABELS['atzmai']}: " +
                           (f"{atzmai / 100:.2f} ₪ (מקור: {getattr(scraper, 'self_service_source', '')})"
                            if atzmai else "לא נמצא — השדה נשאר ריק, אנסה שוב בבדיקות הבאות"))
        price_lines.append(f"נשמר ב: {config.DELEK_OUTPUT_PATH}")
        if not atzmai and not allow_empty_atzmai:
            # מעבירים ל-Files רק שורה שלמה — אחרת השורה תיכנס ל-KNE בלי שירות עצמי ולא תתעדכן
            price_lines.append("ההעתקה ל-Files תתבצע כשיימצא מחיר שירות עצמי "
                               f"(או אחרי {getattr(config, 'DELEK_SELF_SERVICE_RETRY_DAYS', 3)} ימים, עם שדה ריק).")
            publish = None
        return Result("fuel", UPDATED, f"הורד מחירון חדש מ-{effective:%d/%m/%Y}", price_lines,
                      key=f"{date_key}|{bool(atzmai)}", publish=publish)
    finally:
        scraper.close_driver()
        try:
            scraper.root.destroy()
        except Exception:
            pass


# ---------------------------------------------------------------- ביטוח חובה

def _par_rech_months(lines):
    if not lines:
        return set()
    return {line.split(":")[1].strip() for line in lines if line.startswith("00012:")}


def check_insurance(auto_run):
    from BituahRechev import simple_mdb_creator as mdb
    next_month, _, _ = mdb.get_bituah_effective_dates()
    target = next_month.strftime("%y/%m")
    target_label = next_month.strftime("%m/%Y")

    local_path = os.path.join(config.BITUAH_RECHEV_OUTPUT_PATH, "par_rech.dat")
    kne_path = os.path.join(config.BITUAH_RECHEV_OUTPUT_PATH, f"kne{next_month:%m%y}.mdb")
    publish = {"kne": kne_path, "param": local_path, "key": target}
    server_lines = read_lines(config.BITUAH_RECHEV_PARAM_SOURCE_FILE)
    server_months = _par_rech_months(server_lines)
    local_months = _par_rech_months(read_lines(local_path))

    if target in server_months:
        return Result("insurance", OK, f"מעודכן (שורה ל-{target_label})", key=target)
    if target in local_months:
        lines = [f"ביטוח חובה ל-{target_label} כבר הורד ל-{local_path},",
                 f"אבל עוד לא מופיע ב-{config.BITUAH_RECHEV_PARAM_SOURCE_FILE}."]
        if server_lines is None:
            lines.append("שימי לב: לא הצלחתי לגשת לשרת (P:).")
        return Result("insurance", PENDING, "הורד, מחכה להעלאה לשרת", lines, key=target, publish=publish)
    if not auto_run:
        return Result("insurance", NEEDS_RUN, f"אין עדיין נתונים ל-{target_label} — צריך להריץ", key=target)

    log(f"Insurance: no line for {target} - running full scrape")
    backup_files([local_path])
    from BituahRechev.insurance_scraper import InsuranceScraper
    scraper = InsuranceScraper()
    try:
        results = scraper.scrape_all_insurance_data(
            update_callback=lambda m: log(f"Insurance: {m}"),
            display_callback=lambda m: log(f"Insurance: {m}"),
            require_complete=True,
        )
    finally:
        scraper.cleanup()

    if results.get("error"):
        return Result("insurance", ERROR, "השליפה נכשלה", [results["error"]], key=f"run-{target}")
    if results.get("incomplete") or results.get("insufficient_data"):
        count = results.get("scraped_count", 0)
        return Result("insurance", WAITING, f"נשלפו רק {count}/37 תרחישים — לא נוצרו קבצים",
                      ["אנסה שוב בבדיקה הבאה. לא ממציאים ערכים."], key=f"{target}|{count}")
    if not results.get("par_rech_updated"):
        return Result("insurance", ERROR, "par_rech.dat לא עודכן", ["פרטים בלוג של הבדיקה."],
                      key=f"run-{target}")

    lines = [f"רכב פרטי: {results.get('private_success', 0)}/24, "
             f"מסחרי: {results.get('commercial_success', 0)}/10, "
             f"מיוחד: {results.get('special_success', 0)}/3"]
    for label, path in (("טבלאות", results.get("image_path")), ("MDB", results.get("mdb_path"))):
        if path:
            lines.append(f"{label}: {path}")
    lines.append(f"par_rech.dat: {local_path}")
    if results.get("mdb_path"):
        publish["kne"] = results["mdb_path"]
    return Result("insurance", UPDATED, f"הורד ביטוח חובה ל-{target_label}", lines, key=target,
                  publish=publish)


# ---------------------------------------------------------------- מדדים

BLS_PREFIX = "Consumer Price Index (CUUR0000SA0): "


def _read_madadim_file(scraper, path):
    """מחזיר (ערכי למ"ס שנמצאו בקובץ, ערך BLS) או (None, None) אם אין קובץ."""
    lines = read_lines(path, encoding="utf-8")
    if lines is None:
        return None, None
    cbs = {}
    for name, code in scraper.cbs_indicators.items():
        prefix = f"{name} ({code}): "
        for line in lines:
            if line.startswith(prefix) and line[len(prefix):].strip():
                cbs[name] = line[len(prefix):].strip()
    bls = next((line[len(BLS_PREFIX):].strip() for line in lines
                if line.startswith(BLS_PREFIX) and line[len(BLS_PREFIX):].strip()), None)
    return cbs, bls


def check_madadim(auto_run):
    from Madadim.madadim_scraper import MadadimScraper
    scraper = MadadimScraper()
    year, month = scraper.get_previous_period()
    period = f"{month:02d}/{year}"
    path = scraper.get_file_path()
    file_cbs, file_bls = _read_madadim_file(scraper, path)
    total = len(scraper.cbs_indicators)

    if file_cbs is not None and len(file_cbs) == total and file_bls:
        return Result("madadim", OK, f"מעודכן ({period})", key=period)

    file_complete = file_cbs is not None and len(file_cbs) == total
    if not file_complete:
        # בדיקה זולה ב-API: האם הלמ"ס כבר פרסמה את כל המדדים?
        available = {name: scraper.scrape_cbs_indicator(name, code)
                     for name, code in scraper.cbs_indicators.items()}
        missing = [name for name, value in available.items() if not value]
        if missing:
            log(f"Indices: {period} - {len(missing)}/{total} still missing at CBS, waiting")
            return Result("madadim", WAITING, f"הלמ\"ס עוד לא פרסמה את כל המדדים ל-{period}",
                          key=f"{period}|{len(missing)}")

    if not auto_run:
        what = "חסר מדד BLS בקובץ" if file_complete else "כל מדדי הלמ\"ס פורסמו"
        return Result("madadim", NEEDS_RUN, f"{what} ל-{period} — צריך להריץ", key=period)

    log(f"Indices: running fetch for {period}")
    backup_files([path])
    cbs_values, bls_value = scraper.scrape_all_cbs_indicators()
    saved, missing = scraper.save_complete_cbs_file(cbs_values, bls_value)
    if not saved:
        return Result("madadim", WAITING, f"חסרים {len(missing)} מדדי למ\"ס ל-{period} — לא נוצר קובץ",
                      [", ".join(missing)], key=f"{period}|{len(missing)}")

    lines = [f"{name}: {value}" for name, value in cbs_values.items()]
    lines.append(f"Consumer Price Index (BLS): {bls_value}" if bls_value
                 else "BLS: עדיין אין ערך — השדה נשאר ריק, אנסה שוב בבדיקות הבאות")
    lines.append(f"קובץ: {path}")
    return Result("madadim", UPDATED, f"הורדו מדדים ל-{period}", lines, key=f"{period}|{bool(bls_value)}")


CHECKS = {"fuel": check_fuel, "insurance": check_insurance, "madadim": check_madadim}


# ---------------------------------------------------------------- מייל

STATUS_LABELS = {
    UPDATED: "✅ עודכן",
    PENDING: "📋 מחכה לצעדים הידניים",
    NEEDS_RUN: "🔔 צריך להריץ",
    WAITING: "⏳ ממתין",
    ERROR: "❌ שגיאה",
}


def build_email(results):
    statuses = {r.status for r in results}
    if ERROR in statuses:
        head = "שגיאה בבדיקה היומית"
    elif UPDATED in statuses:
        head = "יש עדכון — נתונים ירדו, המערכת מוכנה להמשך עבודה"
    elif NEEDS_RUN in statuses:
        head = "יש עדכון באתר — צריך להריץ"
    else:
        head = "תזכורת מהבדיקה היומית"
    names = ", ".join(SOURCE_NAMES[r.source] for r in results)
    subject = f"עדכון פרמטרים: {head} ({names})"

    parts = [f'<div dir="rtl" style="font-family:Segoe UI,Arial;font-size:14px">',
             f"<h3>{head}</h3>"]
    for r in results:
        parts.append(f"<p><b>{SOURCE_NAMES[r.source]} — {STATUS_LABELS.get(r.status, r.status)}:</b> {r.title}")
        if r.lines:
            parts.append("<br>" + "<br>".join(r.lines))
        parts.append("</p>")
    parts.append(f'<p style="color:#888">בדיקה אוטומטית, {datetime.now():%d/%m/%Y %H:%M}. '
                 f"לוג: {LOG_DIR}</p></div>")
    return subject, "\n".join(parts)


def send_email(subject, html):
    if not config.AUTO_CHECK_NOTIFY_EMAIL:
        raise RuntimeError("AUTO_CHECK_NOTIFY_EMAIL ריק — להגדיר ב-config_local.py")
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.To = config.AUTO_CHECK_NOTIFY_EMAIL
        mail.Subject = subject
        mail.HTMLBody = html
        mail.Send()
    finally:
        pythoncom.CoUninitialize()


# ---------------------------------------------------------------- העברה לתיקיית העדכון החודשי

def publish_to_files(result, state):
    """מעביר את מה שהורד לתיקיית העדכון החודשי (קובץ KNE מאוחד + PARAM). פעם אחת לכל עדכון."""
    import kne_publisher
    published = state.setdefault("published", {})
    info = result.publish
    source = result.source
    name = SOURCE_NAMES[source]

    if published.get(source) == info["key"]:
        if result.status == PENDING:
            # כבר הועבר ל-Files — מחכים להעלאה, אין צורך בתזכורת
            log(f"{name}: already moved to Files - waiting for upload")
            return Result(source, OK, "הועבר ל-Files, מחכה להעלאה", key=result.key)
        return result

    log(f"{name}: moving to {config.UPDATE_MONTH_FILES_PATH}")
    pub = kne_publisher.publish(source, info["kne"], info["param"])
    lines = list(result.lines) if result.status == UPDATED else []
    lines.append(f"<b>העברה ל-{config.UPDATE_MONTH_FILES_PATH}:</b>")
    lines.extend(pub.lines())

    if pub.ok:
        published[source] = info["key"]
        title = result.title if result.status == UPDATED else "הנתונים הועברו ל-Files"
        if pub.kne_path:
            title += f" — הערכים החדשים ב-{os.path.basename(pub.kne_path)} ב-Files"
        done = Result(source, UPDATED, title, lines, key=f"{result.key}|files")
        done.published_now = True  # הועבר ל-Files בהרצה הזאת — אחריו מעדכנים את ה-SRV
        return done

    head = "הנתונים הורדו, אבל ההעברה ל-Files נעצרה" if result.status == UPDATED \
        else "ההעברה ל-Files נעצרה"
    return Result(source, ERROR, head, lines + ["אנסה שוב בבדיקה הבאה."], key=f"files|{info['key']}")


# ---------------------------------------------------------------- קובץ SRV

def update_srv_file(sources):
    """אחרי שה-KNE וה-PARAM הועברו ל-Files בהרצה הזאת: מורידים srvfiles.xml ומעדכנים בו את התאריכים."""
    import srv_updater
    names = ", ".join(SOURCE_NAMES[s] for s in sources)
    log(f"===== {SOURCE_NAMES['srv']} ({names}) =====")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    srv = srv_updater.update_srv(sources, work_dir=os.path.join(CHECK_DIR, "work", f"{stamp}_srv"))
    if srv.ok:
        status, title = UPDATED, f"{os.path.basename(srv.path)} נשמר ב-Files ({names})"
    elif srv.skipped:
        status, title = ERROR, "לא נוצר קובץ SRV — כבר יש אחד ב-Files"
    else:
        status, title = ERROR, "קובץ ה-SRV לא נוצר"
    log(f"{SOURCE_NAMES['srv']}: {status} — {title}")
    return Result("srv", status, title, srv.lines(), key=stamp)


# ---------------------------------------------------------------- ראשי

def run(sources, auto_run, email):
    state = load_state()
    notified = state.setdefault("notified", {})
    today = datetime.now().strftime("%Y-%m-%d")
    to_notify = []
    published_now = []

    for source in sources:
        log(f"===== {SOURCE_NAMES[source]} =====")
        try:
            result = CHECKS[source](auto_run)
        except Exception as e:
            traceback.print_exc()
            result = Result(source, ERROR, "הבדיקה נכשלה", [f"{type(e).__name__}: {e}"], key=type(e).__name__)
        log(f"{SOURCE_NAMES[source]}: {result.status} — {result.title}")

        if result.publish and auto_run:
            result = publish_to_files(result, state)
            if result.published_now:
                published_now.append(source)

        # OK, ומדדים שעוד לא פורסמו (מצב רגיל רוב החודש) — בלי מייל
        if result.status == OK or (result.status == WAITING and source == "madadim"):
            notified.pop(source, None)
            continue

        previous = notified.get(source) or {}
        same_state = previous.get("key") == result.notify_key()
        if result.status == UPDATED:
            # מייל על כל עדכון חדש; הרצה חוזרת עם אותה תוצאה (למשל שירות עצמי שעוד חסר) — בלי מייל נוסף
            send = not same_state
        else:
            # תזכורות ושגיאות — פעם ביום לכל מצב
            send = not (same_state and previous.get("date") == today)
        if send:
            to_notify.append(result)
            notified[source] = {"date": today, "key": result.notify_key()}

    # SRV — רק כשבהרצה הזאת הועבר עדכון ל-Files. תמיד נכנס למייל (גם הצלחה וגם עצירה).
    if published_now:
        try:
            to_notify.append(update_srv_file(published_now))
        except Exception as e:
            traceback.print_exc()
            to_notify.append(Result("srv", ERROR, "קובץ ה-SRV לא נוצר", [f"{type(e).__name__}: {e}"]))

    state["last_run"] = datetime.now().isoformat(timespec="seconds")
    save_state(state)

    if not to_notify:
        log("Nothing to report")
        return
    subject, html = build_email(to_notify)
    if email:
        try:
            send_email(subject, html)
            log(f"Email sent: {subject}")
        except Exception as e:
            traceback.print_exc()
            log(f"ERROR: Sending email failed: {e}")
    else:
        log(f"[--no-email] {subject}\n{html}")


def main():
    parser = argparse.ArgumentParser(description="בדיקה יומית — דלק, ביטוח חובה ומדדים")
    parser.add_argument("--check-only", action="store_true", help="רק בדיקה, בלי להריץ עדכונים")
    parser.add_argument("--no-email", action="store_true", help="מדפיס את המייל במקום לשלוח")
    parser.add_argument("--only", choices=SOURCES, action="append", help="מקור מסוים (אפשר כמה פעמים)")
    parser.add_argument("--ignore-skip-days", action="store_true",
                        help="להריץ גם בימים שבהם הבדיקה מושבתת (AUTO_CHECK_SKIP_DAYS)")
    args = parser.parse_args()

    os.makedirs(LOG_DIR, exist_ok=True)
    log_path = os.path.join(LOG_DIR, f"auto_check_{datetime.now():%Y-%m}.log")
    log_file = open(log_path, "a", encoding="utf-8", buffering=1)
    if sys.stdout is None or not sys.stdout.isatty():
        # במשימה המתוזמנת (pythonw) אין קונסול — הכל הולך ללוג
        sys.stdout = sys.stderr = log_file
    else:
        class Tee:
            def __init__(self, *streams):
                self.streams = streams

            def write(self, data):
                for s in self.streams:
                    try:
                        s.write(data)
                    except UnicodeEncodeError:
                        s.write(data.encode("ascii", "replace").decode("ascii"))

            def flush(self):
                for s in self.streams:
                    s.flush()

        sys.stdout = Tee(sys.__stdout__, log_file)
        sys.stderr = Tee(sys.__stderr__, log_file)

    log(f"########## Daily check started ({' '.join(sys.argv[1:]) or 'regular'}) ##########")
    skip_days = getattr(config, "AUTO_CHECK_SKIP_DAYS", ())
    if datetime.now().day in skip_days and not args.ignore_skip_days:
        log(f"Day {datetime.now().day} of the month - the check is disabled on days {', '.join(map(str, skip_days))}. Exiting.")
        return
    if not acquire_lock():
        log("Another check is already running - exiting")
        return
    try:
        auto_run = getattr(config, "AUTO_RUN_UPDATES", True) and not args.check_only
        sources = args.only or list(getattr(config, "AUTO_CHECK_SOURCES", SOURCES))
        run(sources, auto_run=auto_run, email=not args.no_email)
    finally:
        release_lock()
        log("########## Daily check finished ##########")


if __name__ == "__main__":
    main()
