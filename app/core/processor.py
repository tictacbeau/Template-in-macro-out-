"""
Processing pipeline: orchestrates reading, transforming, and writing files.
Runs in a background thread. Communicates with the GUI via a log queue.
"""

import os
import shutil
import queue
import threading
from datetime import datetime
from typing import Dict, List, Optional, Callable

from app.models import PayerConfig, LogEntry, ProcessResult
from app.core.file_reader import read_file
from app.core.transformer import transform_and_write
from app.core.vba_generator import generate_vba_macro
from app.core.watcher import InboxEvent


class ProcessingPipeline:
    """
    Central processing engine.
    - Consumes InboxEvent objects from an event queue.
    - Per-payer queues allow pausing/resuming individual payers.
    - Emits LogEntry objects to the log queue for the GUI to display.
    """

    def __init__(
        self,
        log_queue: queue.Queue,
        payer_configs: Callable[[], List[PayerConfig]],
    ):
        self._log_queue = log_queue
        self._get_payers = payer_configs  # callable so we always get latest config
        self._inbox_queue: queue.Queue = queue.Queue()
        self._per_payer_pending: Dict[str, List[InboxEvent]] = {}
        self._worker_thread: Optional[threading.Thread] = None
        self._stop_event = threading.Event()
        self._lock = threading.Lock()

    # ------------------------------------------------------------------ #
    # Lifecycle
    # ------------------------------------------------------------------ #

    def start(self):
        if self._worker_thread and self._worker_thread.is_alive():
            return
        self._stop_event.clear()
        self._worker_thread = threading.Thread(target=self._run, daemon=True)
        self._worker_thread.start()

    def stop(self):
        self._stop_event.set()

    # ------------------------------------------------------------------ #
    # Inbox event intake
    # ------------------------------------------------------------------ #

    def enqueue_file(self, event: InboxEvent):
        """Called by the watcher when a new file appears in an inbox."""
        with self._lock:
            payers = self._get_payers()
            payer = next((p for p in payers if p.name == event.payer_name), None)
            if payer and payer.queue_paused:
                # Buffer the event until the queue is resumed
                self._per_payer_pending.setdefault(event.payer_name, []).append(event)
                self._log(event.payer_name, f"Queued (payer paused): {os.path.basename(event.file_path)}", "warning")
                return
        self._inbox_queue.put(event)

    def resume_payer(self, payer_name: str):
        """Resume processing for a paused payer, replaying buffered events."""
        with self._lock:
            pending = self._per_payer_pending.pop(payer_name, [])
        for event in pending:
            self._inbox_queue.put(event)

    # ------------------------------------------------------------------ #
    # Main worker loop
    # ------------------------------------------------------------------ #

    def _run(self):
        while not self._stop_event.is_set():
            try:
                event: InboxEvent = self._inbox_queue.get(timeout=1.0)
            except queue.Empty:
                continue

            payers = self._get_payers()
            payer = next((p for p in payers if p.name == event.payer_name), None)

            if payer is None:
                self._log(event.payer_name, f"Unknown payer — skipping {os.path.basename(event.file_path)}", "warning")
                continue

            if payer.queue_paused:
                # Re-buffer
                with self._lock:
                    self._per_payer_pending.setdefault(payer.name, []).append(event)
                continue

            if not payer.is_configured():
                self._log(payer.name, f"Payer not fully configured — skipping {os.path.basename(event.file_path)}", "warning")
                continue

            self._process_file(event.file_path, payer)

    # ------------------------------------------------------------------ #
    # File processing
    # ------------------------------------------------------------------ #

    def _process_file(self, source_path: str, payer: PayerConfig):
        filename = os.path.basename(source_path)
        self._log(payer.name, f"Processing: {filename}", "info", source_file=source_path)

        try:
            # Ensure output directories exist
            os.makedirs(payer.output_folder(), exist_ok=True)
            os.makedirs(payer.macros_folder(), exist_ok=True)
            os.makedirs(payer.errors_folder(), exist_ok=True)

            # Read source file
            headers, rows = read_file(source_path)

            if not rows:
                raise ValueError("Source file is empty or has no data rows.")

            # Build output filename
            stem = os.path.splitext(filename)[0]
            out_filename = f"{stem}_processed.xlsx"
            out_path = os.path.join(payer.output_folder(), out_filename)

            # Resolve filename collisions
            out_path = _unique_path(out_path)

            # Transform and write
            rows_written = transform_and_write(rows, payer, out_path)

            # Generate / update VBA macro (once per config, overwrite each time)
            macro_name = f"{payer.name.replace(' ', '_')}_macro.bas"
            macro_path = os.path.join(payer.macros_folder(), macro_name)
            vba_code = generate_vba_macro(payer, payer.template_config)
            with open(macro_path, "w", encoding="utf-8") as f:
                f.write(vba_code)

            self._log(
                payer.name,
                f"Done: {filename} → {out_filename} ({rows_written} rows)",
                "success",
                source_file=source_path,
                output_file=out_path,
            )

        except Exception as exc:
            # Move problematic file to errors folder
            try:
                err_dest = os.path.join(payer.errors_folder(), filename)
                err_dest = _unique_path(err_dest)
                shutil.move(source_path, err_dest)
            except Exception:
                err_dest = source_path

            self._log(
                payer.name,
                f"ERROR processing {filename}: {exc}",
                "error",
                source_file=err_dest,
                needs_review=True,
            )

            # Signal that this payer needs a pause (GUI will set queue_paused=True)
            self._log_queue.put(("pause_payer", payer.name))

    # ------------------------------------------------------------------ #
    # Logging
    # ------------------------------------------------------------------ #

    def _log(
        self,
        payer_name: str,
        message: str,
        level: str = "info",
        source_file: str = "",
        output_file: str = "",
        needs_review: bool = False,
    ):
        entry = LogEntry(
            timestamp=datetime.now(),
            payer_name=payer_name,
            message=message,
            level=level,
            source_file=source_file,
            output_file=output_file,
            needs_review=needs_review,
        )
        self._log_queue.put(entry)


# ---------------------------------------------------------------------------
# Utility
# ---------------------------------------------------------------------------

def _unique_path(path: str) -> str:
    """If path exists, append _1, _2, etc. until unique."""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 1
    while True:
        candidate = f"{base}_{i}{ext}"
        if not os.path.exists(candidate):
            return candidate
        i += 1
