#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
קובץ ה-SRV (srvfiles.xml) — השלב שאחרי ה-KNE וקובצי ה-PARAM בתיקיית העדכון החודשי.

רץ רק בבדיקה היומית שבה היה עדכון שהועבר ל-Files (לא בימים 12–15 — הבדיקה כולה לא רצה אז).
1. אם כבר יש srvfiles.xml ב-Files → לא מורידים, לא מגבים ולא משנים. מדווחים במייל.
2. מורידים את הקובץ מהשרת (config.SRV_DOWNLOAD_URL) — כמו "Save link as" בדף Download Srv.html.
   בודקים שהוא ירד, שהוא XML תקין ושיש בו שורות קבצים.
3. מעדכנים רק את הערכים האלה (בלי להוסיף, להעתיק או למחוק שורות):
   • השורה הראשונה (<files ...>): data_update = תאריך העדכון (dd/mm/yyyy), time_update = SRV_TIME.
     app_update לא משתנה.
   • שורת ה-KNE של החודש: date = תאריך העדכון (yyyy-mm-dd), time = SRV_TIME.
   • par_dlk.dat — רק אם דלק התעדכן. par_rech.dat — רק אם ביטוח חובה התעדכן.
   שורה שחסרה או שמופיעה יותר מפעם אחת → עוצרים ולא שומרים.
4. אימות: חוץ מהערכים האלה הקובץ זהה בדיוק (בייט-בייט) למה שירד מהשרת. אחרת — לא שומרים.
5. שומרים ב-Files בשם srvfiles.xml, ומחזירים טבלה של מה היה ומה נכתב (ללוג ולמייל).

העריכה נעשית על הבייטים של הקובץ, לא בטעינה ושמירה מחדש של XML — כדי לא לשנות רווחים,
סדר מאפיינים או קידוד בשום מקום אחר בקובץ.
"""

import html
import os
import re
import urllib.request
import xml.etree.ElementTree as ET
from datetime import date, datetime

import config

PARAM_FILES = {"fuel": "par_dlk.dat", "insurance": "par_rech.dat"}

_HEADER_RE = re.compile(rb"<files\b[^>]*>")


class SrvError(Exception):
    """עצירה — ההודעה נכנסת למייל כמו שהיא."""


class SrvResult:
    def __init__(self):
        self.ok = False
        self.skipped = False     # כבר היה srvfiles.xml ב-Files — לא נגענו
        self.path = None
        self.steps = []          # מה בוצע, לפי הסדר
        self.changes = []        # [(שורה, מספר שורה, מאפיין, היה, עכשיו)]

    def step(self, text):
        self.steps.append(text)
        print(f"  [srv] {text}", flush=True)

    def table_text(self):
        """טבלה בטקסט — ללוג."""
        if not self.changes:
            return ""
        rows = [("שורה", "מס' שורה", "שדה", "היה", "עכשיו")]
        rows += [(w, str(n), a, o, v) for w, n, a, o, v in self.changes]
        widths = [max(len(r[i]) for r in rows) for i in range(5)]
        return "\n".join(" | ".join(c.ljust(widths[i]) for i, c in enumerate(r)) for r in rows)

    def table_html(self):
        """טבלה ב-HTML — למייל."""
        if not self.changes:
            return ""
        cell = 'style="border:1px solid #bbb;padding:3px 8px"'
        head = "".join(f"<th {cell}>{h}</th>" for h in ("שורה", "מס' שורה", "שדה", "היה", "עכשיו"))
        body = []
        for what, line_no, attr, old, new in self.changes:
            mark = "" if old == new else ' style="background:#fff3c4"'
            body.append(f"<tr{mark}><td {cell}>{html.escape(what)}</td><td {cell}>{line_no}</td>"
                        f"<td {cell}>{html.escape(attr)}</td><td {cell}>{html.escape(old)}</td>"
                        f"<td {cell}><b>{html.escape(new)}</b></td></tr>")
        return (f'<table style="border-collapse:collapse;margin:4px 0">'
                f"<tr>{head}</tr>{''.join(body)}</table>")

    def lines(self):
        out = list(self.steps)
        if self.changes:
            out.append(self.table_html())
        return out


# ---------------------------------------------------------------- הורדה ובדיקה

def download(url, timeout=60):
    if not url:
        raise SrvError("SRV_DOWNLOAD_URL לא מוגדר ב-config_local.py")
    req = urllib.request.Request(url, headers={"User-Agent": "UpdateDelek-auto-check"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        if resp.status != 200:
            raise SrvError(f"השרת החזיר {resp.status} עבור {url}")
        return resp.read()


def validate(data):
    """הקובץ ירד ויש בו ערכים: XML תקין, שורש files, ויש שורות file. מחזיר את מספר השורות."""
    if not data or not data.strip():
        raise SrvError("קובץ ה-SRV שירד ריק")
    try:
        root = ET.fromstring(data)
    except ET.ParseError as e:
        raise SrvError(f"קובץ ה-SRV שירד הוא לא XML תקין: {e}")
    if root.tag.rsplit("}", 1)[-1] != "files":
        raise SrvError(f"שורש קובץ ה-SRV הוא {root.tag} ולא files")
    count = sum(1 for el in root.iter() if el.tag.rsplit("}", 1)[-1] == "file")
    if count == 0:
        raise SrvError("אין שורות קבצים בקובץ ה-SRV שירד")
    return count


# ---------------------------------------------------------------- עדכון הערכים

def _attr_span(tag_bytes, attr):
    """(start, end) של הערך של attr בתוך התגית. attr חייב להופיע בדיוק פעם אחת."""
    matches = list(re.finditer(rb'(?<![\w:-])' + re.escape(attr.encode()) + rb'\s*=\s*"([^"]*)"', tag_bytes))
    if len(matches) != 1:
        return None
    return matches[0].span(1)


def _line_no(data, offset):
    return data.count(b"\n", 0, offset) + 1


def plan_changes(data, kne_file, sources, update_day, srv_time):
    """מחזיר רשימת שינויים [(start, end, new_bytes, what, line_no, attr, old)] על הבייטים המקוריים."""
    changes = []

    def add(tag_start, tag_bytes, attr, new_value, what):
        span = _attr_span(tag_bytes, attr)
        if span is None:
            raise SrvError(f"בשורה של {what} אין מאפיין {attr} אחד בדיוק. לא שמרתי.")
        start, end = tag_start + span[0], tag_start + span[1]
        changes.append((start, end, new_value.encode("ascii"), what, _line_no(data, start), attr,
                        data[start:end].decode("utf-8", "replace")))

    headers = list(_HEADER_RE.finditer(data))
    if len(headers) != 1:
        raise SrvError(f"בקובץ ה-SRV נמצאו {len(headers)} שורות <files> במקום אחת. לא שמרתי.")
    h = headers[0]
    add(h.start(), h.group(0), "data_update", update_day.strftime("%d/%m/%Y"), "שורה ראשונה")
    add(h.start(), h.group(0), "time_update", srv_time, "שורה ראשונה")

    names = [kne_file] + [PARAM_FILES[s] for s in ("fuel", "insurance") if s in sources]
    for name in names:
        tag_re = re.compile(rb'<file\b[^>]*?\sname\s*=\s*"' + re.escape(name.encode()) + rb'"[^>]*>',
                            re.IGNORECASE)
        found = list(tag_re.finditer(data))
        if not found:
            raise SrvError(f"אין בקובץ ה-SRV שורה ל-{name}. לא הוספתי שורה ולא שמרתי.")
        if len(found) > 1:
            lines = ", ".join(str(_line_no(data, m.start())) for m in found)
            raise SrvError(f"השורה של {name} מופיעה {len(found)} פעמים בקובץ ה-SRV (שורות {lines}). "
                           f"לא ניחשתי איזו לעדכן ולא שמרתי.")
        m = found[0]
        add(m.start(), m.group(0), "date", update_day.strftime("%Y-%m-%d"), name)
        add(m.start(), m.group(0), "time", srv_time, name)
    return changes


def apply_changes(data, changes):
    out, pos = [], 0
    for start, end, new, *_ in sorted(changes, key=lambda c: c[0]):
        out.append(data[pos:start])
        out.append(new)
        pos = end
    out.append(data[pos:])
    return b"".join(out)


def verify(original, updated, changes):
    """חוץ מהערכים שתוכננו — הקובץ זהה בייט-בייט, ומספר השורות לא השתנה."""
    if original.count(b"\n") != updated.count(b"\n"):
        raise SrvError("מספר השורות בקובץ ה-SRV השתנה אחרי העדכון. לא שמרתי.")
    restored = apply_changes(updated, _shift(changes))
    if restored != original:
        raise SrvError("אחרי העדכון יש בקובץ ה-SRV הבדל נוסף מעבר לשורות שתוכננו. לא שמרתי.")
    validate(updated)


def _shift(changes):
    """השינויים ההפוכים, במיקומים של הקובץ המעודכן (מחזירים כל ערך לערך המקורי)."""
    reverse, delta = [], 0
    for start, end, new, what, line_no, attr, old in sorted(changes, key=lambda c: c[0]):
        new_start = start + delta
        reverse.append((new_start, new_start + len(new), old.encode("utf-8"), what, line_no, attr, ""))
        delta += len(new) - (end - start)
    return reverse


# ---------------------------------------------------------------- ראשי

def update_srv(sources, today=None, kne_file=None, files_dir=None, url=None, work_dir=None):
    """sources: המקורות שהתעדכנו ב-Files בהרצה הזאת ('fuel' / 'insurance')."""
    import kne_publisher
    result = SrvResult()
    today = today or date.today()
    files_dir = files_dir or config.UPDATE_MONTH_FILES_PATH
    url = url if url is not None else getattr(config, "SRV_DOWNLOAD_URL", "")
    srv_name = getattr(config, "SRV_FILENAME", "srvfiles.xml")
    srv_time = getattr(config, "SRV_TIME", "12:00:00")
    kne_file = kne_file or kne_publisher.kne_name(today)
    target = os.path.join(files_dir, srv_name)
    stage = "בדיקות מקדימות"
    try:
        if not os.path.isdir(files_dir):
            raise SrvError(f"אין גישה לתיקייה {files_dir}")
        if os.path.exists(target):
            result.skipped = True
            result.step(f"כבר יש {srv_name} ב-{files_dir} — לא הורדתי, לא גיביתי ולא שיניתי. "
                        f"לא נוצר קובץ SRV חדש.")
            return result
        needed = [kne_file] + [PARAM_FILES[s] for s in ("fuel", "insurance") if s in sources]
        missing = [n for n in needed if not os.path.isfile(os.path.join(files_dir, n))]
        if missing:
            raise SrvError(f"חסרים ב-Files: {', '.join(missing)}. לא הורדתי SRV.")

        stage = "הורדת קובץ ה-SRV"
        data = download(url)
        count = validate(data)
        result.step(f"ירד {srv_name} מהשרת ({len(data):,} בייטים, {count} שורות קבצים)")

        stage = "עדכון קובץ ה-SRV"
        changes = plan_changes(data, kne_file, sources, today, srv_time)
        updated = apply_changes(data, changes)
        verify(data, updated, changes)
        result.changes = [(what, line_no, attr, old, new.decode("ascii"))
                          for _, _, new, what, line_no, attr, old in changes]
        changed = sum(1 for c in result.changes if c[3] != c[4])
        rows = len({c[1] for c in result.changes})
        if changed:
            result.step(f"עודכנו {changed} ערכים ב-{rows} שורות (חוץ מהן הקובץ זהה למה שירד מהשרת):")
        else:
            result.step("הערכים כבר היו נכונים — לא היה צריך לשנות. נשמר כמו שירד:")
        print(result.table_text(), flush=True)

        stage = f"שמירת {srv_name} ב-Files"
        if work_dir:
            os.makedirs(work_dir, exist_ok=True)
            with open(os.path.join(work_dir, srv_name), "wb") as f:
                f.write(updated)
        try:
            with open(target, "xb") as f:  # x — לא דורסים קובץ שנוצר בינתיים
                f.write(updated)
        except FileExistsError:
            raise SrvError(f"{target} נוצר בזמן העבודה — לא דרסתי אותו")
        result.path = target
        result.step(f"נשמר: {target}")
        result.ok = True
    except Exception as e:
        detail = str(e) if isinstance(e, SrvError) else f"{type(e).__name__}: {e}"
        result.step(f"❌ נעצר בשלב «{stage}»: {detail}")
        result.step(f"{srv_name} לא נשמר ב-Files — צריך להוריד ולעדכן ידנית.")
    return result
