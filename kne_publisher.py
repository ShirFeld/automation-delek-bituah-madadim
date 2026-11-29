#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
העברת נתוני דלק / ביטוח חובה לתיקיית העדכון החודשי (config.UPDATE_MONTH_FILES_PATH).

1. קובץ ה-KNE של החודש (kneMMYY.mdb — עד ה-15 בחודש החודש הנוכחי, אחריו החודש הבא):
   • כבר יש ב-Files קובץ בשם הנכון      → מוסיפים אליו.
   • אחרת, יש קובץ Access בתיקיית הקבצים שיצאו ללקוחות (FILES_RELEASED_PATH) → מעתיקים אותו (רק קריאה והעתקה) ומוסיפים.
   • אחרת                                 → מתחילים מקובץ ה-KNE של הדלק (או מה-template).
   • יש ב-Files קובץ Access בשם אחר        → לא נוגעים, עוצרים ומדווחים.
2. מוסיפים את השורות מטבלאות הדלק / ביטוח חובה. שורות של תאריך שכבר קיים בטבלה לא נוספות;
   אם הערכים שם שונים — מדווחים ולא משנים.
3. מעתיקים את par_dlk.dat / par_rech.dat ל-Files (קובץ קיים שונה — מגובה קודם).

כל העבודה נעשית על עותק מקומי, והקובץ ב-Files מוחלף רק בסוף, אחרי שהכל הצליח.
בתיקיית הקבצים שיצאו ללקוחות לא כותבים, לא מוחקים ולא מעבירים שום דבר.
"""

import filecmp
import os
import shutil
from datetime import date, datetime

import config

FUEL_TABLES = ("tblMehirDelek_edit",)
INSURANCE_TABLES = ("tblBituachHova_edit", "tblBituachHovaMishari_edit", "tblBituachHovaPrati_edit")
TABLES = {"fuel": FUEL_TABLES, "insurance": INSURANCE_TABLES}
DATE_FIELD = "EffectiveDate"
ACCESS_EXTENSIONS = (".mdb", ".accdb")
LOCK_EXTENSIONS = {".mdb": ".ldb", ".accdb": ".laccdb"}

# סוגי שדות DAO -> DDL
_DDL_TYPES = {1: "YESNO", 2: "BYTE", 3: "SHORT", 4: "LONG", 5: "CURRENCY", 6: "SINGLE",
              7: "DOUBLE", 8: "DATETIME", 12: "MEMO"}


class PublishError(Exception):
    """עצירה — ההודעה נכנסת למייל כמו שהיא."""


class PublishResult:
    def __init__(self):
        self.ok = False
        self.steps = []          # מה בוצע, לפי הסדר — נכנס למייל
        self.warnings = []       # שורות שלא נוספו כי התאריך קיים עם ערכים אחרים
        self.kne_path = None
        self.added_rows = 0

    def step(self, text):
        self.steps.append(text)
        print(f"  [publish] {text}", flush=True)

    def lines(self):
        out = list(self.steps)
        out.extend(f"⚠️ {w}" for w in self.warnings)
        return out


def kne_name(today=None):
    today = today or date.today()
    year, month = today.year, today.month
    if today.day > config.KNE_MONTH_SWITCH_DAY:
        month += 1
        if month == 13:
            month, year = 1, year + 1
    return f"kne{month:02d}{year % 100:02d}.mdb"


def _access_files(folder):
    return sorted(f for f in os.listdir(folder)
                  if os.path.splitext(f)[1].lower() in ACCESS_EXTENSIONS
                  and os.path.isfile(os.path.join(folder, f)))


def _is_open(path):
    base, ext = os.path.splitext(path)
    return os.path.exists(base + LOCK_EXTENSIONS.get(ext.lower(), ".ldb"))


def _norm(value):
    """ערך להשוואה: תאריך בלי שעה/אזור זמן, מספרים מעוגלים, טקסט בלי רווחים."""
    if value is None:
        return None
    if hasattr(value, "year") and hasattr(value, "day"):
        return (value.year, value.month, value.day)
    if isinstance(value, float):
        return round(value, 4)
    if isinstance(value, str):
        text = value.strip()
        try:  # '01/12/2026' == תאריך 2026-12-01
            d = datetime.strptime(text, "%d/%m/%Y")
            return (d.year, d.month, d.day)
        except ValueError:
            return text
    return value


def _label(date_key):
    if isinstance(date_key, tuple):
        return f"{date_key[2]:02d}/{date_key[1]:02d}/{date_key[0]}"
    return str(date_key)


def _engine():
    import win32com.client
    return win32com.client.Dispatch("DAO.DBEngine.120")


def _table_names(db):
    return {db.TableDefs(i).Name for i in range(db.TableDefs.Count)}


def _read_rows(db, table):
    rs = db.OpenRecordset(f"SELECT * FROM [{table}]")
    try:
        names = [rs.Fields(i).Name for i in range(rs.Fields.Count)]
        rows = []
        while not rs.EOF:
            rows.append({n: rs.Fields(n).Value for n in names})
            rs.MoveNext()
        return names, rows
    finally:
        rs.Close()


def _create_table_like(target_db, source_db, table):
    td = source_db.TableDefs(table)
    cols = []
    for i in range(td.Fields.Count):
        f = td.Fields(i)
        ddl = f"TEXT({f.Size})" if f.Type == 10 else _DDL_TYPES.get(f.Type)
        if not ddl:
            raise PublishError(f"לא יודע ליצור שדה {f.Name} מסוג {f.Type} בטבלה {table}")
        cols.append(f"[{f.Name}] {ddl}")
    target_db.Execute(f"CREATE TABLE [{table}] ({', '.join(cols)})")
    for i in range(td.Indexes.Count):
        ix = td.Indexes(i)
        fields = ", ".join(f"[{ix.Fields(j).Name}]" for j in range(ix.Fields.Count))
        suffix = " WITH PRIMARY" if ix.Primary else ""
        unique = "UNIQUE " if ix.Unique and not ix.Primary else ""
        target_db.Execute(f"CREATE {unique}INDEX [{ix.Name}] ON [{table}] ({fields}){suffix}")


def _merge(work_path, source_path, tables, result):
    """מוסיף לקובץ העבודה את השורות מ-source לפי תאריך. מחזיר כמה שורות נוספו."""
    import pythoncom
    pythoncom.CoInitialize()  # הסקרייפרים קוראים ל-CoUninitialize בסוף
    try:
        return _merge_inner(work_path, source_path, tables, result)
    finally:
        pythoncom.CoUninitialize()


def _merge_inner(work_path, source_path, tables, result):
    engine = _engine()
    src = engine.OpenDatabase(source_path, False, True)
    dst = engine.OpenDatabase(work_path)
    added = 0
    try:
        src_tables, dst_tables = _table_names(src), _table_names(dst)
        for table in tables:
            if table not in src_tables:
                raise PublishError(f"בקובץ המקור {source_path} אין טבלה {table}")
            src_names, src_rows = _read_rows(src, table)
            if not src_rows:
                raise PublishError(f"הטבלה {table} בקובץ המקור ריקה")
            if table not in dst_tables:
                _create_table_like(dst, src, table)
                result.step(f"נוצרה טבלה {table} (לא הייתה בקובץ)")
            dst_names, dst_rows = _read_rows(dst, table)
            missing = [n for n in src_names if n not in dst_names]
            if missing:
                raise PublishError(f"בטבלה {table} בקובץ היעד חסרים שדות: {', '.join(missing)}")

            def by_date(rows):
                groups = {}
                for row in rows:
                    groups.setdefault(_norm(row.get(DATE_FIELD)), []).append(
                        tuple(_norm(row.get(n)) for n in src_names))
                return groups

            existing = by_date(dst_rows)
            new = by_date(src_rows)
            to_add = []
            for date_key, rows in new.items():
                if date_key in existing:
                    if sorted(existing[date_key], key=repr) == sorted(rows, key=repr):
                        result.step(f"{table}: השורות ל-{_label(date_key)} כבר קיימות — לא נוספו")
                    else:
                        result.warnings.append(
                            f"{table}: יש כבר שורות ל-{_label(date_key)} עם ערכים אחרים — "
                            f"לא הוספתי ולא שיניתי. כדאי לבדוק ידנית.")
                    continue
                to_add.extend(r for r in src_rows if _norm(r.get(DATE_FIELD)) == date_key)
                result.step(f"{table}: נוספו {len(rows)} שורות ל-{_label(date_key)}")

            if to_add:
                rs = dst.OpenRecordset(table, 2)  # dbOpenDynaset
                try:
                    for row in to_add:
                        rs.AddNew()
                        for name in src_names:
                            # הערך כמו שנקרא מ-DAO (תאריך עם אזור זמן). datetime בלי אזור זמן
                            # מומר לפי השעון המקומי ומזיז את התאריך ביום אחורה.
                            rs.Fields(name).Value = row[name]
                        rs.Update()
                finally:
                    rs.Close()
                added += len(to_add)
                # אימות: השורות שנוספו נקראות בחזרה עם אותם ערכים
                _, after = _read_rows(dst, table)
                after_set = {tuple(_norm(r.get(n)) for n in src_names) for r in after}
                lost = [r for r in to_add if tuple(_norm(r.get(n)) for n in src_names) not in after_set]
                if lost:
                    raise PublishError(f"אחרי ההוספה ל-{table} הערכים לא נקראים בחזרה כמו שנכתבו — "
                                       f"לא שמרתי ל-Files")
    finally:
        dst.Close()
        src.Close()
    return added


def _backup(path, backup_dir):
    os.makedirs(backup_dir, exist_ok=True)
    dst = os.path.join(backup_dir, os.path.basename(path))
    shutil.copy2(path, dst)
    return dst


def publish(source, kne_source, param_source, today=None):
    """source: 'fuel' / 'insurance'. kne_source: קובץ ה-KNE המקומי שנוצר בהרצה.
    param_source: par_dlk.dat / par_rech.dat המקומי."""
    result = PublishResult()
    files_dir = config.UPDATE_MONTH_FILES_PATH
    released_dir = config.FILES_RELEASED_PATH
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    work_dir = os.path.join(config.AUTO_CHECK_PATH, "work", f"{stamp}_{source}")
    backup_dir = os.path.join(config.AUTO_CHECK_PATH, "backup", stamp, "update_month")
    name = kne_name(today)
    target = os.path.join(files_dir, name)
    stage = "בדיקות מקדימות"
    param_done = False
    try:
        for path, what in ((kne_source, "קובץ ה-KNE המקומי"), (param_source, "קובץ ה-PARAM המקומי")):
            if not path or not os.path.isfile(path):
                raise PublishError(f"{what} לא נמצא: {path}")
        if not os.path.isdir(files_dir):
            raise PublishError(f"אין גישה לתיקייה {files_dir}")

        # --- 1. בסיס לקובץ ה-KNE
        stage = "בחירת קובץ ה-KNE"
        others = [f for f in _access_files(files_dir) if f.lower() != name.lower()]
        if others:
            raise PublishError(f"ב-{files_dir} יש קובץ Access בשם אחר ({', '.join(others)}), "
                               f"והחודש הנוכחי צריך {name}. לא נגעתי בו.")
        os.makedirs(work_dir, exist_ok=True)
        work = os.path.join(work_dir, name)
        target_mtime = None
        if os.path.exists(target):
            if _is_open(target):
                raise PublishError(f"{target} פתוח כרגע אצל מישהו (יש קובץ נעילה). לא נגעתי בו.")
            shutil.copy2(target, work)
            target_mtime = os.path.getmtime(target)
            result.step(f"בסיס: הקובץ שכבר קיים ב-Files ({name})")
        else:
            if not os.path.isdir(released_dir):
                raise PublishError(f"אין גישה לתיקייה {released_dir}")
            released = _access_files(released_dir)
            if len(released) > 1:
                raise PublishError(f"ב-{released_dir} יש יותר מקובץ Access אחד ({', '.join(released)}). "
                                   f"לא ברור מאיזה להתחיל.")
            if released:
                if released[0].lower() != name.lower():
                    raise PublishError(f"ב-{released_dir} יש {released[0]}, אבל החודש הנוכחי צריך {name}. "
                                       f"לא העתקתי.")
                shutil.copy2(os.path.join(released_dir, released[0]), work)
                result.step(f"בסיס: עותק של {os.path.join(released_dir, released[0])} (המקור לא שונה)")
            elif source == "fuel":
                shutil.copy2(kne_source, work)
                result.step(f"בסיס: קובץ ה-KNE של הדלק ({os.path.basename(kne_source)})")
            else:
                template = os.path.join(config.DELEK_OUTPUT_PATH, "kne.mdb")
                if not os.path.isfile(template):
                    raise PublishError(f"אין קובץ KNE בתיקיית העדכון החודשי או בתיקיית הקבצים שיצאו ללקוחות, וה-template לא נמצא: {template}")
                shutil.copy2(template, work)
                result.step(f"בסיס: אין עדיין KNE לחודש ואין KNE של דלק — התחלתי מה-template ({template})")

        # --- 2. הוספת השורות (על העותק המקומי)
        stage = "הוספת השורות לקובץ ה-KNE"
        local_source = os.path.join(work_dir, "source_" + os.path.basename(kne_source))
        shutil.copy2(kne_source, local_source)
        added = _merge(work, local_source, TABLES[source], result)
        result.added_rows = added

        # --- 3. החלפת הקובץ ב-Files
        stage = f"העתקת {name} ל-Files"
        if added == 0 and target_mtime is not None:
            result.step(f"{target} לא שונה (אין שורות חדשות)")
        else:
            if target_mtime is not None:
                if _is_open(target) or os.path.getmtime(target) != target_mtime:
                    raise PublishError(f"{target} נפתח / השתנה בזמן העבודה. לא החלפתי אותו; "
                                       f"הקובץ המוכן נמצא ב-{work}")
                saved = _backup(target, backup_dir)
                result.step(f"גיבוי של {name} הקודם מ-Files: {saved}")
            shutil.copy2(work, target)
            result.step(f"נשמר: {target}")
        result.kne_path = target

        # --- 4. קובץ ה-PARAM
        stage = f"העתקת {os.path.basename(param_source)} ל-Files"
        param_target = os.path.join(files_dir, os.path.basename(param_source))
        if os.path.exists(param_target) and filecmp.cmp(param_source, param_target, shallow=False):
            result.step(f"{os.path.basename(param_source)} ב-Files כבר זהה — לא הועתק שוב")
        else:
            if os.path.exists(param_target):
                saved = _backup(param_target, backup_dir)
                result.step(f"דרסתי את {param_target} — הגרסה הקודמת גובתה ב: {saved}")
            shutil.copy2(param_source, param_target)
            result.step(f"הועתק: {param_target}")
        param_done = True

        result.ok = True
    except Exception as e:
        detail = str(e) if isinstance(e, PublishError) else f"{type(e).__name__}: {e}"
        result.step(f"❌ נעצר בשלב «{stage}»: {detail}")
        if not param_done:
            result.step(f"{os.path.basename(param_source or 'par')} לא הועתק ל-Files.")
    return result
