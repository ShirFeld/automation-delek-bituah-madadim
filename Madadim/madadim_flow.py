#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
מה שקורה אחרי שקובץ המדדים (TXT) מוכן: הזנה ל-תוכנת ההזנה → בניית קובץ העדכון → העלאה ללקוחות.

המסד של תוכנת ההזנה לא נפתח כאן אף פעם. את המצב שלו קוראים דרך כלי העדכון, שמעתיק את המסד
ובונה קובץ העדכון מהעותק. כך יודעים מה כבר הוזן, ומוודאים אחרי ההזנה שהכול נקלט.
אפשר להריץ שוב אחרי עצירה: מסך שכבר הוזן נכון לא מוזן פעם שנייה.
"""

import os
import re
import subprocess
import time

import config
from Madadim.entry_window import EntryStopped, EntrySession, Screen

APP = config.ENTRY_APP_NAME
RELEASE = config.RELEASE_NAME

# (שם, תבנית השורה ב-TXT, שינוי חודשי חריג באחוזים)
MADAD = [
    ("מחירים לצרכן", r"\(120010\)", 2),
    ("תשומה בבנייה", r"\(200010\)", 3),
    ("תשומה בסלילה", r"\(240010\)", 5),
    ("תשומה בחקלאות", r"\(260010\)", 5),
    ("מחירים סיטוניים", r"\(170010\)", 6),
    ("מחירים ארה\"ב (BLS)", r"\(CUUR0000SA0\)", 2),
    ("תשומה בבנייה למסחר", r"\(800010\)", 3),
]
RECHEV = [
    ("מחירי רכב", r"^מחיר רכב ", 0),
    ("רכב פרטי ואחזקתו", r"\(121360\)", 5),
    ("ביטוח רכב", r"\(140720\)", 15),
    ("דלק ושמנים", r"\(140690\)", 20),
    ("תיקונים ואביזרים", r"\(140725\)", 5),
    ("תשומה באוטובוסים", r"\(440010\)", 10),
]
# מיקום הערכים בשורות של קובץ העדכון. בשורת המדדים המקום השביעי הוא "מדד פרטי", שתמיד ריק
MADAD_COLUMNS = (0, 1, 2, 3, 4, 5, 7)
RECHEV_COLUMNS = (0, 1, 2, 3, 4, 5)


class Indices:
    """הערכים של חודש אחד, כמחרוזות לפי סדר השדות."""
    def __init__(self, year, month, madad, rechev):
        self.year, self.month = year, month
        self.madad, self.rechev = madad, rechev

    @property
    def period(self):
        return f"{self.month:02d}/{self.year}"

    def lines(self):
        names = [n for n, _, _ in MADAD + RECHEV]
        return [f"{name}: {value}" for name, value in zip(names, self.madad + self.rechev)]


def load_txt(path):
    """קורא את קובץ ה-TXT. חסר ערך אחד → עוצרים, לא מזינים חלקית."""
    try:
        with open(path, "r", encoding="utf-8") as f:
            lines = f.read().splitlines()
    except OSError as e:
        raise EntryStopped(f"אין קובץ מדדים לחודש הזה: {path}") from e
    head = re.search(r"(\d{2})/(\d{2})\s*$", lines[0]) if lines else None
    if not head:
        raise EntryStopped(f"לא הצלחתי לקרוא את החודש מהקובץ {path}")

    def pick(fields):
        values = []
        for name, pattern, _ in fields:
            line = next((l for l in lines if re.search(pattern, l)), "")
            value = line.rpartition(":")[2].strip()
            if not re.fullmatch(r"\d+(\.\d+)?", value) or float(value) == 0:
                raise EntryStopped(f"חסר ערך תקין בקובץ עבור \"{name}\". לא מזינים בלי כל הערכים.")
            # 116.7000 → 116.7
            values.append(value.rstrip("0").rstrip(".") if "." in value else value)
        return values

    return Indices(2000 + int(head.group(2)), int(head.group(1)), pick(MADAD), pick(RECHEV))


def parse_release(path):
    """{"3": {(שנה, חודש): [ערכים]}, "4": {...}} — שורות המדדים ומדדי הרכב."""
    rows = {"3": {}, "4": {}}
    with open(path, "r", encoding="ascii") as f:
        for line in f:
            parts = [p.strip() for p in line.strip().split(":")]
            if parts[0] in rows:
                _, month, year = parts[1].split("/")
                rows[parts[0]][(2000 + int(year), int(month))] = [float(p) for p in parts[2:] if p]
    return rows


def _row_state(rows, columns, key, expected):
    """missing / same / different"""
    row = rows.get(key)
    if row is None:
        return "missing"
    same = all(abs(row[c] - float(v)) < 0.00005 for c, v in zip(columns, expected))
    return "same" if same else "different"


def _previous(year, month):
    return (year - 1, 12) if month == 1 else (year, month - 1)


def unusual_changes(indices, rows):
    """שינויים חריגים מהחודש הקודם — מוצגים באישור הראשון."""
    prev = _previous(indices.year, indices.month)
    found = []
    for fields, code, columns, values in ((MADAD, "3", MADAD_COLUMNS, indices.madad),
                                          (RECHEV, "4", RECHEV_COLUMNS, indices.rechev)):
        old_row = rows[code].get(prev)
        if old_row is None:
            raise EntryStopped(f"במסד חסר החודש הקודם ({prev[1]:02d}/{prev[0]}). לא מזינים עד שזה מתברר.")
        for (name, _, limit), column, value in zip(fields, columns, values):
            old, new = old_row[column], float(value)
            if old and abs(new / old - 1) * 100 > limit + 0.001:
                found.append(f"{name}: {old:g} ← {new:g} ({(new / old - 1) * 100:+.1f}%)")
    return found


# ---------------------------------------------------------------- כלי העדכון

def _run_tool(*args, attempts=1):
    """מריץ את כלי העדכון. קוד 0 = תקין, 1 = אזהרות, 2 = נכשל. מחזיר את שורות האזהרה."""
    command = [config.RELEASE_TOOL_EXE, *args, "--config", config.RELEASE_TOOL_CONFIG]
    for attempt in range(attempts):
        if attempt:
            time.sleep(15)
        done = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                              cwd=os.path.dirname(config.RELEASE_TOOL_EXE), timeout=600,
                              creationflags=subprocess.CREATE_NO_WINDOW)
        output = done.stdout.decode("utf-8", "replace").splitlines()
        for line in output:
            print(f"Release tool: {line}")
        if done.returncode in (0, 1):
            return [l for l in output if re.search(r"\bWARN", l)]
    tail = "\n".join(output[-4:])
    raise EntryStopped(f"הפקודה {args[0]} של {RELEASE} נכשלה:\n{tail}")


def _release_path(folder):
    return os.path.join(config.RELEASE_OUTPUT_PATH, folder, f"{config.RELEASE_DATA_FILE}")


def _last_rate_date(path):
    last = "?"
    with open(path, "r", encoding="ascii") as f:
        for line in f:
            parts = line.split(":")
            if parts[0].strip() == "1" and parts[2].strip() != "0.0000":
                last = parts[1].strip()
    return last


# ---------------------------------------------------------------- התהליך

def run(txt_path, confirm, status):
    """
    confirm(title, text, ok_cancel=False) → bool, status(text).
    מחזיר (הועלה ללקוחות, Indices). כל עצירה היא EntryStopped עם הסבר.
    """
    indices = load_txt(txt_path)
    key = (indices.year, indices.month)

    status("בודק על עותק של המסד מה כבר הוזן...")
    _run_tool("refresh-copy", attempts=3)
    _run_tool("build")
    rows = parse_release(_release_path("preview"))
    if max(rows["3"]) > key or max(rows["4"]) > key:
        raise EntryStopped(f"במסד כבר יש חודש מאוחר יותר מ-{indices.period}. לא הוזן כלום.")
    states = {
        "3": _row_state(rows["3"], MADAD_COLUMNS, key, indices.madad),
        "4": _row_state(rows["4"], RECHEV_COLUMNS, key, indices.rechev),
    }
    if "different" in states.values():
        raise EntryStopped(f"החודש {indices.period} כבר קיים במסד עם ערכים אחרים מהקובץ. "
                           "לא שיניתי כלום — צריך לבדוק ידנית.")

    if "missing" in states.values():
        _enter_missing(indices, states, unusual_changes(indices, rows), confirm, status)
    else:
        status(f"המדדים של {indices.period} כבר הוזנו נכון ל-{APP}. ממשיך ל-{RELEASE}.")

    status(f"בונה את {RELEASE}...")
    _run_tool("refresh-copy", attempts=3)
    warnings = _run_tool("daily")
    current = _release_path("current")
    rows = parse_release(current)
    if (_row_state(rows["3"], MADAD_COLUMNS, key, indices.madad) != "same"
            or _row_state(rows["4"], RECHEV_COLUMNS, key, indices.rechev) != "same"):
        raise EntryStopped(f"ב-{RELEASE} שנבנה המדדים לא זהים לקובץ ה-TXT. לא העליתי כלום ללקוחות.")

    text = (f"{RELEASE} נבנה, והמדדים של {indices.period} בו זהים לקובץ ה-TXT.\n"
            f"שער המט\"ח האחרון בקובץ: {_last_rate_date(current)}\n")
    if warnings:
        text += "\nאזהרות:\n" + "\n".join(warnings) + "\n"
    status(f"{RELEASE} מוכן ומחכה לאישור שלך להעלאה.")
    if not confirm("העלאה ללקוחות", text + "\nלהעלות עכשיו לפרודקשן, לכל הלקוחות?"):
        return False, indices
    status("מעלה ללקוחות...")
    _run_tool("publish", "--upload")
    return True, indices


def _enter_missing(indices, states, unusual, confirm, status):
    text = f"אלה המדדים של {indices.period} שיוזנו ל-{APP}:\n\n" + "\n".join(indices.lines())
    done = [name for code, name in (("3", "מדד"), ("4", "מדדי רכב")) if states[code] == "same"]
    if done:
        text += f"\n\nהמסך \"{done[0]}\" כבר הוזן, ולכן ימולא רק המסך השני."
    if unusual:
        text += "\n\n⚠ שינוי חריג מהחודש הקודם:\n" + "\n".join(unusual)
    if not confirm(f"הזנה ל-{APP}", text + f"\n\nלפתוח את {APP} ולמלא? על \"הוספה/עידכון\" לוחצת רק את."):
        raise EntryStopped("לא אישרת את ההזנה. לא הוזן כלום.")

    names = [n for n, _, _ in MADAD]
    m = list(zip(names, indices.madad))
    screens = {
        "3": Screen("מדד", "עדכון מדדים", 1, m[:5] + [("חברות הביטוח", None), m[5],
                                                      ("בנייה בעיקור שעות הקיץ", None), m[6]]),
        "4": Screen("מדדי רכב", "עדכון מדדי רכב", 4, list(zip([n for n, _, _ in RECHEV], indices.rechev))),
    }

    def remind_to_save(screen, notes):
        lines = [f"{label}: {value}" for label, value in screen.fields if value is not None]
        extra = "\n\n⚠ " + "\n⚠ ".join(notes) if notes else ""
        return confirm(f"שמירת {screen.name}",
                       f"המסך \"{screen.name}\" מלא וזהה לקובץ ({indices.period}):\n\n"
                       + "\n".join(lines) + extra
                       + f"\n\nסגרי את ההודעה הזאת ב-OK, ואז לחצי בעצמך ב-{APP} על \"הוספה/עידכון\".\n"
                         "אני לא לוחץ על הכפתור, וממשיך רק אחרי הודעת ההצלחה.\nCancel = לעצור כאן.",
                       ok_cancel=True)

    session = EntrySession(config.ENTRY_APP_EXE, status)
    session.open()
    for code in ("3", "4"):
        if states[code] == "missing":
            session.enter(screens[code], indices.year, indices.month, remind_to_save)
    session.close()
