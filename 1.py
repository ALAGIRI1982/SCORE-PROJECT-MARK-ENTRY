"""Process-local duplicate-submission guard for the Student Submission portal.

This guard prevents duplicate register-number submissions across concurrent
sessions handled by one Streamlit process. For multi-replica deployment, use
a database-level unique constraint or a shared lock service as well.
"""
from __future__ import annotations
import threading
import time

class SubmissionGuard:
    def __init__(self, refresh_seconds: int = 30, min_write_interval: float = 1.25):
        self.refresh_seconds = max(0, int(refresh_seconds))
        self.min_write_interval = max(0.0, float(min_write_interval))
        self._lock = threading.RLock()
        self._known: set[str] = set()
        self._loaded_at = 0.0
        self._last_write_at = 0.0

    @staticmethod
    def _norm(value: object) -> str:
        return str(value or "").strip().upper()

    def _refresh_if_needed(self, loader, force: bool = False) -> None:
        now = time.monotonic()
        if force or now - self._loaded_at >= self.refresh_seconds:
            values = loader() or set()
            self._known = {self._norm(v) for v in values if self._norm(v)}
            self._loaded_at = now

    def contains(self, reg_no: str, loader) -> bool:
        key = self._norm(reg_no)
        with self._lock:
            self._refresh_if_needed(loader)
            return key in self._known

    def append_once(self, reg_no: str, writer, loader) -> bool:
        key = self._norm(reg_no)
        if not key:
            return False
        with self._lock:
            self._refresh_if_needed(loader, force=True)
            if key in self._known:
                return False
            wait = self.min_write_interval - (time.monotonic() - self._last_write_at)
            if wait > 0:
                time.sleep(wait)
            # Recheck immediately before writing while holding the process lock.
            self._refresh_if_needed(loader, force=True)
            if key in self._known:
                return False
            writer()
            self._known.add(key)
            self._loaded_at = time.monotonic()
            self._last_write_at = self._loaded_at
            return True
