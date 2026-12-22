#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
הזנת מדדים למסכי תוכנת ההזנה ("עדכון מדדים", "עדכון מדדי רכב") — הקלדה בחלון, כמו משתמש.

זו תוכנת פרודקשן, ולכן בכל מצב לא צפוי עוצרים (EntryStopped) ומשאירים את החלון כמו שהוא:
  • הסיסמה נשמרת רק ב-Windows Credential Manager. מנסים להיכנס פעם אחת בלבד, כדי לא לנעול את המשתמש.
  • לפני כל לחיצה בודקים שבנקודה הזאת באמת נמצא הפקד הנכון של תוכנת ההזנה.
  • הקוד לא לוחץ על "הוספה/עידכון". המשתמשת לוחצת בעצמה, והקוד מחכה להודעת ההצלחה.
  • הודעה לא מוכרת של תוכנת ההזנה לא נסגרת אוטומטית.
"""

import ctypes
import os
import re
import threading
import time
from contextlib import contextmanager
from ctypes import wintypes

import win32api
import win32con
import win32cred
import win32gui
import win32process

import pywintypes

import config

APP = config.ENTRY_APP_NAME
RELEASE = config.RELEASE_NAME

MAIN_TITLE = "עדכון פרמטרים"
LOGIN_TITLE = "כניסה"
EXIT_BUTTON = "יציאה"
CANCEL_BUTTON = "ביטול"
OK_BUTTON = "אישור"
SAVED_TEXT = "בהצלחה"
QUIT_TEXT = "לצאת מהתוכנית"

CREDENTIAL_NAME = f"UpdateDelek-{APP}"
EM_GETPASSWORDCHAR = 0xD2

LOGIN_TIMEOUT = 300
SCREEN_TIMEOUT = 8
MANUAL_OPEN_TIMEOUT = 180
SAVE_TIMEOUT = 1800

# סרגל הכלים משמאל לימין: יציאה, עזרה, קובץ העדכון, ליבור, מדדי רכב, בורסה, מט"ח, מדד
TOOLBAR_BUTTONS = 8

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

user32.SendMessageTimeoutW.argtypes = [
    wintypes.HWND, wintypes.UINT, ctypes.c_size_t, ctypes.c_void_p,
    wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t)]
user32.SendMessageTimeoutW.restype = ctypes.c_ssize_t
user32.GetWindowDpiAwarenessContext.argtypes = [wintypes.HWND]
user32.GetWindowDpiAwarenessContext.restype = ctypes.c_void_p
user32.SetThreadDpiAwarenessContext.argtypes = [ctypes.c_void_p]
user32.SetThreadDpiAwarenessContext.restype = ctypes.c_void_p
kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
kernel32.VirtualAllocEx.restype = ctypes.c_void_p
kernel32.VirtualAllocEx.argtypes = [
    wintypes.HANDLE, ctypes.c_void_p, ctypes.c_size_t, wintypes.DWORD, wintypes.DWORD]
kernel32.VirtualFreeEx.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_size_t, wintypes.DWORD]
kernel32.ReadProcessMemory.argtypes = [
    wintypes.HANDLE, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_void_p]
kernel32.QueryFullProcessImageNameW.argtypes = [
    wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]


class EntryStopped(Exception):
    """עצירה יזומה — ההודעה מוצגת למשתמשת כמו שהיא."""


# ---------------------------------------------------------------- שם משתמש וסיסמה

def save_login(user, password):
    win32cred.CredWrite({
        "Type": win32cred.CRED_TYPE_GENERIC, "TargetName": CREDENTIAL_NAME, "UserName": user,
        "CredentialBlob": password, "Persist": win32cred.CRED_PERSIST_LOCAL_MACHINE}, 0)


def load_login():
    """(שם משתמש, סיסמה) או None אם עוד לא נשמרו."""
    try:
        cred = win32cred.CredRead(CREDENTIAL_NAME, win32cred.CRED_TYPE_GENERIC)
    except pywintypes.error:
        return None
    return cred["UserName"], cred["CredentialBlob"].decode("utf-16-le")


# ---------------------------------------------------------------- עזרי Windows

@contextmanager
def _same_dpi(hwnd):
    """תוכנת ההזנה לא מודעת ל-DPI. עובדים במערכת הקואורדינטות שלה, אחרת הלחיצות זזות בתצוגה של 150%."""
    old = user32.SetThreadDpiAwarenessContext(user32.GetWindowDpiAwarenessContext(hwnd))
    try:
        yield
    finally:
        if old:
            user32.SetThreadDpiAwarenessContext(old)


def _send(hwnd, msg, wparam=0, lparam=0, timeout_ms=3000):
    result = ctypes.c_size_t()
    ok = user32.SendMessageTimeoutW(hwnd, msg, wparam, lparam, 2, timeout_ms, ctypes.byref(result))
    return result.value if ok else None


def _text(hwnd):
    buf = ctypes.create_unicode_buffer(512)
    if _send(hwnd, win32con.WM_GETTEXT, 512, ctypes.addressof(buf)) is None:
        return ""
    return buf.value.strip()


def _pid(hwnd):
    return win32process.GetWindowThreadProcessId(hwnd)[1]


def _process_name(pid):
    handle = kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(1024)
        size = wintypes.DWORD(1024)
        if not kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)):
            return ""
        return os.path.basename(buf.value).lower()
    finally:
        kernel32.CloseHandle(handle)


def _top_windows(pid=None):
    found = []

    def visit(hwnd, _):
        if win32gui.IsWindowVisible(hwnd) and (pid is None or _pid(hwnd) == pid):
            found.append(hwnd)
        return True

    win32gui.EnumWindows(visit, None)
    return found


def _descendants(hwnd):
    found = []
    try:
        win32gui.EnumChildWindows(hwnd, lambda h, _: found.append(h) or True, None)
    except win32gui.error:
        pass  # אין ילדים, או שהחלון נסגר בינתיים
    return [h for h in found if win32gui.IsWindowVisible(h)]


def _button(parent, text):
    for hwnd in _descendants(parent):
        if "button" in win32gui.GetClassName(hwnd).lower() and text in _text(hwnd).replace("&", ""):
            return hwnd
    return None


def _number(text):
    try:
        return float(text.replace(",", ""))
    except ValueError:
        return None


class _GuiThreadInfo(ctypes.Structure):
    _fields_ = [("size", wintypes.DWORD), ("flags", wintypes.DWORD), ("active", wintypes.HWND),
                ("focus", wintypes.HWND), ("capture", wintypes.HWND), ("menu", wintypes.HWND),
                ("move", wintypes.HWND), ("caret", wintypes.HWND), ("caret_rect", wintypes.RECT)]


def _focused_control():
    """הפקד שיקבל עכשיו את ההקלדה, בחלון הפעיל של המחשב."""
    info = _GuiThreadInfo(size=ctypes.sizeof(_GuiThreadInfo))
    return info.focus if user32.GetGUIThreadInfo(0, ctypes.byref(info)) else None


def _press(vk, shift=False):
    if shift:
        win32api.keybd_event(win32con.VK_SHIFT, 0, 0, 0)
    # End / Home / Delete הם מקשים "מורחבים" — בלי הדגל, Shift+End לא מסמן טקסט
    ext = win32con.KEYEVENTF_EXTENDEDKEY if vk in (win32con.VK_HOME, win32con.VK_END, win32con.VK_DELETE) else 0
    win32api.keybd_event(vk, 0, ext, 0)
    win32api.keybd_event(vk, 0, ext | win32con.KEYEVENTF_KEYUP, 0)
    if shift:
        win32api.keybd_event(win32con.VK_SHIFT, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.03)


class Screen:
    """מסך הזנה: כותרת, מיקום הכפתור בסרגל (מימין), והשדות מלמעלה למטה — (שם, ערך או None לדילוג)."""
    def __init__(self, name, title, from_right, fields):
        self.name = name
        self.title = title
        self.from_right = from_right
        self.fields = fields


class EntrySession:
    def __init__(self, exe_path, status):
        self.exe_path = exe_path
        self.exe_name = os.path.basename(exe_path).lower()
        self.status = status
        self.pid = None
        self.main = None

    # ------------------------------------------------------------ פתיחה וסגירה

    def _running_pids(self):
        pids = {_pid(h) for h in _top_windows()}
        return [p for p in pids if _process_name(p) == self.exe_name]

    def open(self):
        if self._running_pids():
            raise EntryStopped(f"{APP} כבר פתוחה במחשב. סגרי אותה ונסי שוב.")
        login = load_login()
        self.status(f"פותח את {APP}. אם Windows מציג אזהרת אבטחה, לחצי Run. "
                    + ("הכניסה תהיה אוטומטית." if login else
                       f"היכנסי עם שם המשתמש והסיסמה שלך (כדי שזה יהיה אוטומטי: הכפתור \"סיסמת {APP}\")."))
        os.startfile(self.exe_path, cwd=os.path.dirname(self.exe_path))

        deadline = time.monotonic() + LOGIN_TIMEOUT
        ready_since = None
        login_sent = False
        while time.monotonic() < deadline:
            time.sleep(0.3)
            if self._main_ready():
                ready_since = ready_since or time.monotonic()
                # חלונית קובץ העדכון קופצת רגע אחרי הכניסה — מחכים שהמצב יהיה יציב
                if time.monotonic() - ready_since > 3:
                    return
            else:
                ready_since = None
                window = self._login_window()
                if window and login_sent:
                    self._stop_on_dialog()  # למשל סיסמה שגויה — לא מנסים שוב
                elif window and login:
                    login_sent = True
                    time.sleep(0.7)
                    if not self._log_in(window, *login):
                        self.status(f"לא זיהיתי את שדות הכניסה של {APP}. היכנסי ידנית, ואני אמשיך משם.")
        raise EntryStopped(f"לא זוהתה כניסה ל-{APP} תוך 5 דקות. לא הוזן כלום.")

    def _login_window(self):
        pids = self._running_pids()
        if len(pids) != 1:
            return None
        self.pid = pids[0]
        return next((h for h in _top_windows(self.pid) if _text(h) == LOGIN_TITLE), None)

    def _log_in(self, window, user, password):
        """ממלא את חלון הכניסה פעם אחת. False אם משהו לא כמצופה, ואז לא לוחצים "אישור"."""
        boxes = [h for h in _descendants(window)
                 if "button" not in win32gui.GetClassName(h).lower() and win32gui.IsWindowEnabled(h)]
        secret = [h for h in boxes if _send(h, EM_GETPASSWORDCHAR)]
        plain = [h for h in boxes if h not in secret]
        ok = _button(window, OK_BUTTON)
        if len(secret) != 1 or len(plain) != 1 or not ok:
            return False
        self.main = window
        for hwnd, value in ((plain[0], user), (secret[0], password)):
            self._click(hwnd)
            focus = _focused_control()
            if focus != hwnd and not (focus and win32gui.IsChild(hwnd, focus)):
                return False
            _press(win32con.VK_HOME)
            _press(win32con.VK_END, shift=True)
            _press(win32con.VK_DELETE)
            for char in value:  # WM_CHAR ולא מקשים: לא תלוי בשפת המקלדת
                _send(focus, win32con.WM_CHAR, ord(char))
        if _text(plain[0]) != user:
            return False
        self._click(ok)
        return True

    def _main_ready(self):
        pids = self._running_pids()
        if len(pids) != 1:
            return False
        self.pid = pids[0]
        windows = _top_windows(self.pid)
        mains = [h for h in windows if _text(h).startswith(MAIN_TITLE)]
        if not mains or any(_text(h) == LOGIN_TITLE for h in windows):
            return False
        self.main = mains[0]
        for hwnd in windows + _descendants(self.main):
            title = re.sub(r"[^A-Z]", "", _text(hwnd).upper())  # בכותרת יש סימן ניקוד נסתר
            if RELEASE.replace(" ", "") in title:
                cancel = _button(hwnd, CANCEL_BUTTON)
                if cancel:
                    win32gui.PostMessage(cancel, win32con.BM_CLICK, 0, 0)
                    return False
        return bool(win32gui.IsWindowEnabled(self.main))

    def close(self):
        """סוגר רק את החלון הראשי. חייבים שהתוכנה תיסגר, אחרת המסד נשאר פתוח."""
        self.status(f"סוגר את {APP}...")
        win32gui.PostMessage(self.main, win32con.WM_CLOSE, 0, 0)
        deadline = time.monotonic() + 20
        while time.monotonic() < deadline:
            time.sleep(0.3)
            if not self._alive():
                return
            dialog = self._dialog()
            if dialog and QUIT_TEXT in self._dialog_text(dialog):
                self._answer(dialog, (win32con.IDYES, win32con.IDOK))
        self.status(f"סגרי את {APP} ידנית — ממשיכים אוטומטית כשהיא תיסגר.")
        deadline = time.monotonic() + LOGIN_TIMEOUT
        while time.monotonic() < deadline:
            time.sleep(0.5)
            if not self._alive():
                return
        raise EntryStopped(f"הערכים נשמרו, אבל {APP} עדיין פתוחה. סגרי אותה והריצי שוב — ההזנה לא תחזור על עצמה.")

    def _alive(self):
        return _process_name(self.pid) == self.exe_name

    # ------------------------------------------------------------ הודעות של תוכנת ההזנה

    def _dialog(self):
        return next((h for h in _top_windows(self.pid) if win32gui.GetClassName(h) == "#32770"), None)

    @staticmethod
    def _dialog_text(dialog):
        parts = [_text(h) for h in _descendants(dialog) if win32gui.GetClassName(h) == "Static"]
        return " ".join(p for p in parts if p)

    @staticmethod
    def _answer(dialog, button_ids):
        for button_id in button_ids:
            try:
                button = win32gui.GetDlgItem(dialog, button_id)
            except win32gui.error:
                continue
            if button:
                win32gui.PostMessage(button, win32con.BM_CLICK, 0, 0)
                return

    def _stop_on_dialog(self):
        dialog = self._dialog()
        if dialog:
            raise EntryStopped(f"{APP} הציגה הודעה: \"{self._dialog_text(dialog)}\". עצרתי, וההודעה נשארה פתוחה.")

    # ------------------------------------------------------------ עכבר ומקלדת

    def _activate(self):
        if win32gui.GetForegroundWindow() == self.main:
            return
        if win32gui.IsIconic(self.main):
            win32gui.ShowWindow(self.main, win32con.SW_RESTORE)
        # Windows מרשה להעביר חלון לקדמה רק למי שמחובר לקלט של החלון הפעיל.
        # (לא דרך הקשה על Alt — היא מכניסה את תוכנת ההזנה למצב תפריט, ואז ההקלדה הולכת לאיבוד)
        mine = win32api.GetCurrentThreadId()
        front = win32gui.GetForegroundWindow()
        other = win32process.GetWindowThreadProcessId(front)[0] if front else 0
        attached = other and other != mine and user32.AttachThreadInput(mine, other, True)
        try:
            win32gui.SetForegroundWindow(self.main)
        except win32gui.error:
            pass  # הלחיצה עצמה תפעיל את החלון; אם הוא מכוסה — _click עוצר
        finally:
            if attached:
                user32.AttachThreadInput(mine, other, False)
        time.sleep(0.3)

    def _click(self, hwnd, point=None):
        """לחיצה בתוך הפקד. עוצר אם חלון אחר מכסה אותו."""
        self._stop_on_dialog()
        self._activate()
        with _same_dpi(hwnd):
            if point is None:
                left, top, right, bottom = win32gui.GetWindowRect(hwnd)
                point = ((left + right) // 2, (top + bottom) // 2)
            win32api.SetCursorPos(point)
            time.sleep(0.05)
            under = win32gui.WindowFromPoint(point)
            if under != hwnd and not win32gui.IsChild(hwnd, under):
                raise EntryStopped(f"חלון אחר מכסה את {APP}, או שהעכבר זז. עצרתי לפני הלחיצה.")
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)
        time.sleep(0.15)

    def _type_value(self, field, value):
        self._click(field)
        focus = _focused_control()
        if focus != field and not (focus and win32gui.IsChild(field, focus)):
            raise EntryStopped(f"{APP} איבדה את המיקוד בזמן ההקלדה. עצרתי, ולא נשמר כלום במסך הזה.")
        _press(win32con.VK_HOME)
        _press(win32con.VK_END, shift=True)
        _press(win32con.VK_DELETE)
        for char in value:
            # VK_DECIMAL ולא מקש הנקודה: בפריסה עברית מקש הנקודה מקליד "ץ"
            _press(win32con.VK_DECIMAL if char == "." else ord(char))
        _press(win32con.VK_TAB)
        time.sleep(0.1)

    # ------------------------------------------------------------ מסכי ההזנה

    def _find_form(self, title):
        return next((h for h in _descendants(self.main) + _top_windows(self.pid) if _text(h) == title), None)

    def _toolbar_point(self, from_right):
        """(סרגל, נקודה על הכפתור) או None אם הסרגל לא נראה כמצופה."""
        for bar in _descendants(self.main):
            if "toolbar" not in win32gui.GetClassName(bar).lower():
                continue
            count = _send(bar, win32con.WM_USER + 24)  # TB_BUTTONCOUNT
            if not count or count > 60:
                continue
            handle = kernel32.OpenProcess(0x0008 | 0x0010 | 0x0020, False, self.pid)  # VM_OPERATION/READ/WRITE
            if not handle:
                return None
            remote = kernel32.VirtualAllocEx(handle, None, 16, 0x3000, 4)
            try:
                rects = []
                with _same_dpi(bar):
                    for i in range(count):
                        rect = wintypes.RECT()
                        if not remote or not _send(bar, win32con.WM_USER + 29, i, remote):  # TB_GETITEMRECT
                            continue
                        if not kernel32.ReadProcessMemory(handle, remote, ctypes.byref(rect), 16, None):
                            continue
                        x1, y1 = win32gui.ClientToScreen(bar, (rect.left, rect.top))
                        x2, y2 = win32gui.ClientToScreen(bar, (rect.right, rect.bottom))
                        if abs(x2 - x1) > 30:  # לא מפריד
                            rects.append((min(x1, x2), max(x1, x2), (y1 + y2) // 2))
            finally:
                if remote:
                    kernel32.VirtualFreeEx(handle, remote, 0, 0x8000)
                kernel32.CloseHandle(handle)
            if len(rects) != TOOLBAR_BUTTONS:
                return None
            left, right, y = sorted(rects)[-from_right]
            # בצד ימין של הכפתור יש חץ שפותח תפריט — לוחצים בשליש השמאלי
            return bar, (left + (right - left) // 3, y)
        return None

    def _open_screen(self, screen):
        self.status(f"פותח את המסך \"{screen.name}\"...")
        target = self._toolbar_point(screen.from_right)
        if target:
            self._click(*target)
            form = self._wait_form(screen.title, SCREEN_TIMEOUT)
            if form:
                return form
        self.status(f"לא הצלחתי לפתוח את המסך לבד. לחצי ב-{APP} על \"{screen.name}\" — ואני אמשיך משם.")
        form = self._wait_form(screen.title, MANUAL_OPEN_TIMEOUT)
        if not form:
            raise EntryStopped(f"המסך \"{screen.name}\" לא נפתח.")
        return form

    def _wait_form(self, title, timeout):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            self._stop_on_dialog()
            form = self._find_form(title)
            if form:
                time.sleep(0.7)
                return form
            time.sleep(0.2)
        return None

    @staticmethod
    def _value_fields(form, expected):
        """שדות הערכים הם הקבוצה היחידה של פקדים באותו טור ובאותו רוחב, מלמעלה למטה."""
        groups = {}
        for hwnd in _descendants(form):
            if win32gui.GetParent(hwnd) != form or "button" in win32gui.GetClassName(hwnd).lower():
                continue
            left, top, right, _ = win32gui.GetWindowRect(hwnd)
            groups.setdefault((left, right - left), []).append((top, hwnd))
        matching = [g for g in groups.values() if len(g) == expected]
        if len(matching) != 1:
            sizes = sorted(len(g) for g in groups.values())
            raise EntryStopped(f"מבנה המסך שונה מהמצופה (ציפיתי ל-{expected} שדות, מצאתי {sizes}). לא הוזן כלום.")
        return [hwnd for _, hwnd in sorted(matching[0])]

    @staticmethod
    def _screen_month(form, fields):
        for hwnd in _descendants(form):
            match = hwnd not in fields and re.fullmatch(r"(?:\d{1,2}/)?(\d{1,2})/(\d{4})", _text(hwnd))
            if match:
                return int(match.group(2)), int(match.group(1))
        return None

    def _mismatches(self, screen, fields):
        """(שדות שערכם שונה מהצפוי, שדות שלא ניתן לקרוא). שדה מדולג חייב להיות 0 או ריק."""
        wrong, unreadable = [], []
        for (label, value), hwnd in zip(screen.fields, fields):
            text = _text(hwnd)
            number = 0.0 if text == "" and value is None else _number(text)
            if number is None:
                unreadable.append(label)
            elif abs(number - float(value or 0)) > 0.00005:
                wrong.append(f"{label}: במסך {text}, בקובץ {value or 'ריק'}")
        return wrong, unreadable

    def enter(self, screen, year, month, remind):
        """ממלא ובודק מסך אחד, ומחכה שהמשתמשת תשמור. remind(screen, notes) → False עוצר."""
        form = self._open_screen(screen)
        fields = self._value_fields(form, len(screen.fields))

        shown = self._screen_month(form, fields)
        if shown and shown != (year, month):
            raise EntryStopped(f"המסך \"{screen.name}\" נפתח על {shown[1]:02d}/{shown[0]}, "
                               f"אבל הקובץ הוא של {month:02d}/{year}. לא הוזן כלום.")
        for (label, _), hwnd in zip(screen.fields, fields):
            if _number(_text(hwnd)):
                raise EntryStopped(f"בשדה \"{label}\" כבר יש ערך ({_text(hwnd)}). לא הוזן כלום במסך הזה.")

        self.status(f"ממלא את \"{screen.name}\" — לא לגעת בעכבר ובמקלדת.")
        for (label, value), hwnd in zip(screen.fields, fields):
            if value is None:
                continue
            if not win32gui.IsWindowEnabled(hwnd):
                raise EntryStopped(f"השדה \"{label}\" נעול. לא נשמר כלום במסך הזה.")
            self._type_value(hwnd, value)

        wrong, unreadable = self._mismatches(screen, fields)
        if wrong:
            raise EntryStopped("מה שהוקלד לא תואם לקובץ, ולכן לא שמרתי:\n" + "\n".join(wrong))
        if unreadable:
            raise EntryStopped("לא הצלחתי לוודא שכל הערכים במסך, ולכן לא שמרתי. לא נקראו: " + ", ".join(unreadable))
        notes = []
        if not shown:
            notes.append(f"לא הצלחתי לקרוא את התאריך. ודאי שכתוב {month:02d}/{year}.")

        self.status(f"המסך \"{screen.name}\" מלא. בדקי אותו, ולחצי בעצמך ב-{APP} על \"הוספה/עידכון\".")
        self._wait_saved(screen, form, lambda: remind(screen, notes))

        exit_button = win32gui.IsWindow(form) and _button(form, EXIT_BUTTON)
        if exit_button:
            self._click(exit_button)
            time.sleep(0.5)

    def _wait_saved(self, screen, form, remind):
        """מחכה שהמשתמשת תלחץ על "הוספה/עידכון" ושתופיע הודעת ההצלחה. הקוד לא לוחץ על הכפתור הזה."""
        answers = []
        # התזכורת ברקע, כדי לא לפספס את הודעת ההצלחה אם לחצו ב-תוכנת ההזנה לפני שסגרו את התזכורת
        threading.Thread(target=lambda: answers.append(remind()), daemon=True).start()
        deadline = time.monotonic() + SAVE_TIMEOUT
        gone_since = None
        while time.monotonic() < deadline:
            dialog = self._dialog()
            if dialog:
                text = self._dialog_text(dialog)
                if SAVED_TEXT not in text:
                    raise EntryStopped(f"בשמירת \"{screen.name}\" הופיעה ההודעה: \"{text}\". עצרתי, וההודעה נשארה פתוחה.")
                print(f"OK: {APP} saved screen: {screen.name}")
                self._answer(dialog, (win32con.IDOK, win32con.IDCANCEL))
                time.sleep(0.7)
                return
            if answers and not answers[0]:
                raise EntryStopped(f"ביקשת לעצור לפני השמירה של \"{screen.name}\". הערכים נשארו על המסך.")
            if win32gui.IsWindow(form) and win32gui.IsWindowVisible(form):
                gone_since = None
            else:
                gone_since = gone_since or time.monotonic()
                if time.monotonic() - gone_since > 3:
                    break
            time.sleep(0.1)
        raise EntryStopped(f"לא ראיתי הודעת הצלחה על השמירה של \"{screen.name}\". "
                           f"בדקי ב-{APP} אם הערכים נשמרו, סגרי אותה והריצי שוב.")
