# -*- coding: utf-8 -*-
"""
Log capture for the desktop app.

Everything written to stdout/stderr (print() calls in all scrapers, tracebacks)
is timestamped and sent to:
  * the console, if there is one (running from source / console build)
  * a daily log file: logs/YYYY-MM-DD.log next to the EXE (or the project folder)
  * an in-memory buffer + listeners, so the app can show a live log window
"""

import os
import sys
import threading
import traceback
from collections import deque
from datetime import datetime, timedelta

KEEP_DAYS = 30
BUFFER_LINES = 5000

_lock = threading.RLock()
_buffer = deque(maxlen=BUFFER_LINES)
_listeners = []
_failure_listeners = []
_log_file = None
_log_dir = None


def get_log_dir():
    """logs folder next to the EXE when frozen, otherwise next to this file."""
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, 'logs')


def _cleanup_old_logs(log_dir):
    cutoff = datetime.now() - timedelta(days=KEEP_DAYS)
    try:
        for name in os.listdir(log_dir):
            if not name.endswith('.log'):
                continue
            try:
                day = datetime.strptime(name[:-4], '%Y-%m-%d')
            except ValueError:
                continue
            if day < cutoff:
                os.remove(os.path.join(log_dir, name))
    except OSError:
        pass


def _emit(line, level):
    """Store a finished line and pass it to file/listeners."""
    with _lock:
        _buffer.append((line, level))
        if _log_file:
            try:
                _log_file.write(line + '\n')
                _log_file.flush()
            except (OSError, ValueError):
                pass
        listeners = list(_listeners)
    for callback in listeners:
        try:
            callback(line, level)
        except Exception:
            pass


def level_of(text, from_stderr=False):
    upper = text.lstrip().upper()
    if from_stderr or upper.startswith('ERROR') or upper.startswith('TRACEBACK'):
        return 'error'
    if upper.startswith('WARNING'):
        return 'warning'
    if upper.startswith('OK'):
        return 'ok'
    return 'info'


class _TeeStream:
    """Replaces sys.stdout / sys.stderr: timestamps each line and fans it out."""

    def __init__(self, original, is_stderr=False):
        self._original = original
        self._is_stderr = is_stderr
        self._pending = ''
        self.encoding = 'utf-8'
        self.errors = 'replace'

    def write(self, text):
        if not isinstance(text, str):
            text = str(text)
        if self._original is not None:
            try:
                self._original.write(text)
            except Exception:
                pass
        with _lock:
            self._pending += text
            *lines, self._pending = self._pending.split('\n')
        for raw in lines:
            raw = raw.rstrip('\r')
            if not raw.strip():
                continue
            stamp = datetime.now().strftime('%H:%M:%S')
            _emit(f"[{stamp}] {raw}", level_of(raw, self._is_stderr))
        return len(text)

    def flush(self):
        if self._original is not None:
            try:
                self._original.flush()
            except Exception:
                pass

    def isatty(self):
        return False

    def fileno(self):
        if self._original is not None:
            return self._original.fileno()
        raise OSError("no underlying stream")


def setup():
    """Start capturing. Safe to call more than once."""
    global _log_file, _log_dir
    if _log_file is not None:
        return _log_dir
    _log_dir = get_log_dir()
    try:
        os.makedirs(_log_dir, exist_ok=True)
        _cleanup_old_logs(_log_dir)
        path = os.path.join(_log_dir, datetime.now().strftime('%Y-%m-%d') + '.log')
        _log_file = open(path, 'a', encoding='utf-8')
    except OSError:
        _log_file = None

    if not isinstance(sys.stdout, _TeeStream):
        sys.stdout = _TeeStream(sys.stdout)
    if not isinstance(sys.stderr, _TeeStream):
        sys.stderr = _TeeStream(sys.stderr, is_stderr=True)

    def thread_hook(args):
        if args.exc_type is SystemExit:
            return
        print("ERROR: unhandled exception in background thread:", file=sys.stderr)
        traceback.print_exception(args.exc_type, args.exc_value, args.exc_traceback)
        report_failure("Unhandled error in background task")

    threading.excepthook = thread_hook
    print(f"===== App started {datetime.now():%Y-%m-%d %H:%M:%S} =====")
    return _log_dir


def get_lines():
    with _lock:
        return list(_buffer)


def add_listener(callback):
    with _lock:
        _listeners.append(callback)


def remove_listener(callback):
    with _lock:
        if callback in _listeners:
            _listeners.remove(callback)


def on_failure(callback):
    """callback(reason) is called (from any thread) when report_failure() runs."""
    with _lock:
        _failure_listeners.append(callback)


def report_failure(reason):
    """Mark that an operation failed: logs it and notifies the UI (opens the log window)."""
    print(f"ERROR: {reason}")
    with _lock:
        listeners = list(_failure_listeners)
    for callback in listeners:
        try:
            callback(reason)
        except Exception:
            pass
