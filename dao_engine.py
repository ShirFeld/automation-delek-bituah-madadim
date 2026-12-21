"""
גישה למנוע DAO לכתיבה וקריאה של קובצי MDB.

1. קודם מנוע DAO ישיר (ACE ואז Jet). מהיר ולא מפעיל את Access, אבל עובד רק כשה-Office
   באותה גרסה כמו התוכנה (64 ביט).
2. אם הוא לא רשום (Office של 32 ביט, "Class not registered"): DAO דרך אפליקציית Access
   עצמה (Access.Application.DBEngine). Access רץ כתהליך נפרד, ולכן זה עובד בכל גרסת Office.
   בסגירה מוודאים שתהליך ה-Access נסגר, כדי שלא יישאר תלוי ברקע.

השימוש (אחרי pythoncom.CoInitialize):
    dao = DaoEngine()
    try:
        db = dao.engine.OpenDatabase(path)
        ...
        db.Close(); db = None
    finally:
        dao.close()          # לפני pythoncom.CoUninitialize
"""

import win32com.client

DIRECT_PROG_IDS = ("DAO.DBEngine.120", "DAO.DBEngine.36")
ACCESS_QUIT_TIMEOUT_SEC = 3


class DaoEngine:
    def __init__(self):
        self.engine = None
        self._access = None
        self._access_pid = None
        self.mode = None

        direct_error = None
        for prog_id in DIRECT_PROG_IDS:
            try:
                self.engine = win32com.client.Dispatch(prog_id)
                self.mode = prog_id
                return
            except Exception as e:
                direct_error = e

        print(f"WARNING: direct DAO engine not available ({direct_error}); "
              f"Office is probably 32-bit - using DAO through Microsoft Access instead")
        try:
            self._access = win32com.client.DispatchEx("Access.Application")
            self._access_pid = self._pid_of(self._access)
            self._access.Visible = False
            self.engine = self._access.DBEngine
            self.mode = "Access.Application.DBEngine"
            print(f"OK: using DAO through Microsoft Access (PID {self._access_pid})")
        except Exception as e:
            self.close()
            raise RuntimeError(
                f"DAO engine not available (direct: {direct_error}; through Access: {e}). "
                f"Is Microsoft Access installed?"
            ) from e

    @staticmethod
    def _pid_of(access_app):
        try:
            import win32process
            _, pid = win32process.GetWindowThreadProcessId(access_app.hWndAccessApp())
            return pid
        except Exception:
            return None

    def close(self):
        """משחרר את המנוע. אם נפתח Access — סוגר אותו ומוודא שהתהליך נגמר.
        את ההפניה האחרונה ל-Access משחררים רק אחרי שהתהליך נגמר: שחרור שלה בזמן ש-Access
        באמצע סגירה נתקע לתמיד. בשלב הזה הקובץ כבר סגור ונשמר."""
        self.engine = None
        if self._access is None:
            return
        try:
            self._access.Quit(2)  # acQuitSaveNone
        except Exception:
            pass

        pid, self._access_pid = self._access_pid, None
        if pid:
            self._wait_or_terminate(pid)
        self._access = None

    @staticmethod
    def _wait_or_terminate(pid):
        try:
            import win32api
            import win32con
            import win32event
            handle = win32api.OpenProcess(
                win32con.SYNCHRONIZE | win32con.PROCESS_TERMINATE, False, pid)
        except Exception:
            return  # התהליך כבר נסגר
        try:
            if win32event.WaitForSingleObject(handle, ACCESS_QUIT_TIMEOUT_SEC * 1000) != win32event.WAIT_OBJECT_0:
                print(f"Microsoft Access (PID {pid}) is still open after Quit - closing it")
                win32api.TerminateProcess(handle, 1)
                win32event.WaitForSingleObject(handle, 5000)
        finally:
            win32api.CloseHandle(handle)
