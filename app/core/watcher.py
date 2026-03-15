"""
Folder watcher: monitors a payer's inbox folder for new files and
puts them on a processing queue.
Uses watchdog for efficient OS-level file system events.
"""

import os
import time
import threading
import queue
from typing import Callable, Dict, Optional

try:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler, FileCreatedEvent, FileMovedEvent
    WATCHDOG_AVAILABLE = True
except ImportError:
    WATCHDOG_AVAILABLE = False

# Supported file extensions for auto-processing
SUPPORTED_EXTS = {".xlsx", ".xls", ".csv", ".xlsm"}
# Minimum file age (seconds) before processing — avoids partially-written files
MIN_FILE_AGE_SEC = 2.0


class InboxEvent:
    """Represents a new file ready for processing."""
    def __init__(self, payer_name: str, file_path: str):
        self.payer_name = payer_name
        self.file_path = file_path


class _InboxHandler(FileSystemEventHandler if WATCHDOG_AVAILABLE else object):
    """Watchdog event handler for a single payer inbox folder."""

    def __init__(self, payer_name: str, event_queue: queue.Queue):
        if WATCHDOG_AVAILABLE:
            super().__init__()
        self.payer_name = payer_name
        self.event_queue = event_queue

    def on_created(self, event):
        if not event.is_directory:
            self._maybe_enqueue(event.src_path)

    def on_moved(self, event):
        # File moved/copied INTO the folder
        if not event.is_directory:
            self._maybe_enqueue(event.dest_path)

    def _maybe_enqueue(self, path: str):
        ext = os.path.splitext(path)[1].lower()
        if ext not in SUPPORTED_EXTS:
            return
        # Skip output/errors/macros subfolders
        parts = path.replace("\\", "/").split("/")
        skip_dirs = {"output", "errors", "macros"}
        if any(p.lower() in skip_dirs for p in parts[:-1]):
            return
        # Wait briefly for the file to finish writing
        threading.Thread(target=self._wait_and_enqueue, args=(path,), daemon=True).start()

    def _wait_and_enqueue(self, path: str):
        start = time.time()
        while time.time() - start < 10:
            try:
                age = time.time() - os.path.getmtime(path)
                size1 = os.path.getsize(path)
                time.sleep(MIN_FILE_AGE_SEC)
                size2 = os.path.getsize(path)
                if age >= MIN_FILE_AGE_SEC and size1 == size2 and size1 > 0:
                    self.event_queue.put(InboxEvent(self.payer_name, path))
                    return
            except OSError:
                time.sleep(1)


class WatcherManager:
    """
    Manages one watchdog Observer per payer.
    Thread-safe: can be called from the GUI thread.
    """

    def __init__(self, event_queue: queue.Queue):
        self._event_queue = event_queue
        self._observers: Dict[str, "Observer"] = {}
        self._lock = threading.Lock()

    def start_watching(self, payer_name: str, folder: str) -> bool:
        """Start watching a folder for the given payer. Returns True on success."""
        if not WATCHDOG_AVAILABLE:
            return False
        if not os.path.isdir(folder):
            try:
                os.makedirs(folder, exist_ok=True)
            except OSError:
                return False

        self.stop_watching(payer_name)

        handler = _InboxHandler(payer_name, self._event_queue)
        observer = Observer()
        observer.schedule(handler, folder, recursive=False)
        observer.start()

        with self._lock:
            self._observers[payer_name] = observer
        return True

    def stop_watching(self, payer_name: str):
        """Stop watching the folder for a payer."""
        with self._lock:
            obs = self._observers.pop(payer_name, None)
        if obs:
            try:
                obs.stop()
                obs.join(timeout=2)
            except Exception:
                pass

    def stop_all(self):
        with self._lock:
            names = list(self._observers.keys())
        for name in names:
            self.stop_watching(name)

    def is_watching(self, payer_name: str) -> bool:
        with self._lock:
            obs = self._observers.get(payer_name)
        return obs is not None and obs.is_alive()


class PollingWatcher:
    """
    Fallback watcher using polling (no watchdog).
    Checks the inbox folder every N seconds for new files.
    """

    def __init__(self, payer_name: str, folder: str, event_queue: queue.Queue, interval: float = 5.0):
        self.payer_name = payer_name
        self.folder = folder
        self.event_queue = event_queue
        self.interval = interval
        self._seen: set = set()
        self._thread: Optional[threading.Thread] = None
        self._stop_event = threading.Event()

    def start(self):
        if self._thread and self._thread.is_alive():
            return
        # Seed seen set with existing files so we don't re-process old ones
        self._seen = self._current_files()
        self._stop_event.clear()
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()

    def stop(self):
        self._stop_event.set()

    def is_alive(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def _run(self):
        while not self._stop_event.is_set():
            try:
                current = self._current_files()
                new_files = current - self._seen
                for path in new_files:
                    ext = os.path.splitext(path)[1].lower()
                    if ext in SUPPORTED_EXTS:
                        self.event_queue.put(InboxEvent(self.payer_name, path))
                self._seen = current
            except Exception:
                pass
            self._stop_event.wait(self.interval)

    def _current_files(self) -> set:
        result = set()
        try:
            for name in os.listdir(self.folder):
                full = os.path.join(self.folder, name)
                if os.path.isfile(full):
                    result.add(full)
        except OSError:
            pass
        return result
