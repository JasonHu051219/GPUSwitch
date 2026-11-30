import threading
import time

import psutil
from PySide6.QtCore import QObject, Signal

from .config import (
    DEFAULT_COOLDOWN_SECONDS,
    MAX_COOLDOWN_SECONDS,
    MIN_COOLDOWN_SECONDS,
    MONITOR_POLL_INTERVAL,
)


class ProcessMonitor(QObject):
    """Lightweight process-creation watcher.

    A single background thread polls psutil instead of holding an open WMI
    event subscription.  When the watch list is empty the poll loop sleeps
    without touching the process table, so an idle tray instance stays cheap.
    """

    request_ask = Signal(str, int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._watch_list = set()
        self._lock = threading.Lock()
        self._stop_event = threading.Event()
        self._thread = None
        self._cooldown_seconds = DEFAULT_COOLDOWN_SECONDS
        self._poll_interval = MONITOR_POLL_INTERVAL
        self._cooldowns = {}
        self._known = set()
        self._baseline_pending = True

    def start(self):
        if self._thread is not None and self._thread.is_alive():
            return
        self._stop_event.clear()
        self._thread = threading.Thread(target=self._run, name='GPUSwitchMonitor', daemon=True)
        self._thread.start()

    def stop(self):
        self._stop_event.set()
        thread = self._thread
        if thread is not None and thread.is_alive() and thread is not threading.current_thread():
            thread.join(timeout=1.5)
        self._thread = None

    def set_watch_list(self, paths):
        with self._lock:
            self._watch_list = {path.lower() for path in paths}
            self._baseline_pending = True

    def set_cooldown_seconds(self, seconds):
        with self._lock:
            self._cooldown_seconds = max(
                MIN_COOLDOWN_SECONDS,
                min(MAX_COOLDOWN_SECONDS, int(seconds)),
            )

    def set_poll_interval(self, seconds):
        with self._lock:
            self._poll_interval = max(1.0, min(5.0, float(seconds)))

    def suppress(self, path):
        with self._lock:
            self._cooldowns[path.lower()] = time.time()

    def _run(self):
        while not self._stop_event.is_set():
            with self._lock:
                watch_list = set(self._watch_list)
                baseline = self._baseline_pending
                if baseline:
                    self._baseline_pending = False

            if not watch_list:
                self._known.clear()
                self._stop_event.wait(2.0)
                continue

            current = {}
            try:
                for proc in psutil.process_iter(['pid', 'exe']):
                    try:
                        info = proc.info
                        exe = info.get('exe')
                        if not exe:
                            continue
                        exe_lower = exe.lower()
                        if exe_lower not in watch_list:
                            continue
                        current[info.get('pid')] = exe
                    except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
                        continue
            except Exception:
                pass

            current_keys = set(current)
            if baseline:
                self._known = current_keys
            else:
                self._emit_new_processes(current, current_keys)
            self._known = current_keys
            with self._lock:
                interval = self._poll_interval
            self._stop_event.wait(interval)

    def _emit_new_processes(self, current, current_keys):
        new_keys = current_keys - self._known
        if not new_keys:
            return

        now = time.time()
        with self._lock:
            cooldown_seconds = self._cooldown_seconds
            for key in new_keys:
                exe = current[key]
                exe_lower = exe.lower()
                if now - self._cooldowns.get(exe_lower, 0) <= cooldown_seconds:
                    continue
                self._cooldowns[exe_lower] = now
                self.request_ask.emit(exe, int(key))
