#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""Launch run_gui.py with a separate local-only CPU/memory monitor window.

This file is intentionally standalone and is not referenced by the PyInstaller
spec. Use it only while testing from source:

    python run_gui_monitor.py
"""

import ctypes
from ctypes import wintypes
import csv
from datetime import datetime
import os
from pathlib import Path
import subprocess
import sys
import time
import tkinter as tk
from tkinter import messagebox


APP_DIR = Path(__file__).resolve().parent
RUN_GUI = APP_DIR / "run_gui.py"
LOG_DIR = APP_DIR / "resource_monitor_logs"
UPDATE_MS = 1000

PROCESS_QUERY_INFORMATION = 0x0400
PROCESS_VM_READ = 0x0010
PROCESS_TERMINATE = 0x0001


class FILETIME(ctypes.Structure):
    _fields_ = [
        ("dwLowDateTime", wintypes.DWORD),
        ("dwHighDateTime", wintypes.DWORD),
    ]


class PROCESS_MEMORY_COUNTERS_EX(ctypes.Structure):
    _fields_ = [
        ("cb", wintypes.DWORD),
        ("PageFaultCount", wintypes.DWORD),
        ("PeakWorkingSetSize", ctypes.c_size_t),
        ("WorkingSetSize", ctypes.c_size_t),
        ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
        ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
        ("PagefileUsage", ctypes.c_size_t),
        ("PeakPagefileUsage", ctypes.c_size_t),
        ("PrivateUsage", ctypes.c_size_t),
    ]


kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
psapi = ctypes.WinDLL("psapi", use_last_error=True)

kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
kernel32.CloseHandle.restype = wintypes.BOOL
kernel32.GetProcessTimes.argtypes = [
    wintypes.HANDLE,
    ctypes.POINTER(FILETIME),
    ctypes.POINTER(FILETIME),
    ctypes.POINTER(FILETIME),
    ctypes.POINTER(FILETIME),
]
kernel32.GetProcessTimes.restype = wintypes.BOOL
psapi.GetProcessMemoryInfo.argtypes = [
    wintypes.HANDLE,
    ctypes.POINTER(PROCESS_MEMORY_COUNTERS_EX),
    wintypes.DWORD,
]
psapi.GetProcessMemoryInfo.restype = wintypes.BOOL


def filetime_to_seconds(value):
    raw = (value.dwHighDateTime << 32) + value.dwLowDateTime
    return raw / 10_000_000


def bytes_to_mb(value):
    return value / (1024 * 1024)


def open_process(pid):
    access = PROCESS_QUERY_INFORMATION | PROCESS_VM_READ
    handle = kernel32.OpenProcess(access, False, pid)
    if not handle:
        raise ctypes.WinError(ctypes.get_last_error())
    return handle


def read_process_times(handle):
    created = FILETIME()
    exited = FILETIME()
    kernel = FILETIME()
    user = FILETIME()

    if not kernel32.GetProcessTimes(
        handle,
        ctypes.byref(created),
        ctypes.byref(exited),
        ctypes.byref(kernel),
        ctypes.byref(user),
    ):
        raise ctypes.WinError(ctypes.get_last_error())

    return filetime_to_seconds(kernel) + filetime_to_seconds(user)


def read_process_memory(handle):
    counters = PROCESS_MEMORY_COUNTERS_EX()
    counters.cb = ctypes.sizeof(PROCESS_MEMORY_COUNTERS_EX)

    if not psapi.GetProcessMemoryInfo(
        handle,
        ctypes.byref(counters),
        counters.cb,
    ):
        raise ctypes.WinError(ctypes.get_last_error())

    return counters.WorkingSetSize, counters.PrivateUsage


class AppMonitor(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("Translator App Resource Monitor")
        self.geometry("500x325")
        self.resizable(False, False)

        self.process = None
        self.process_handle = None
        self.log_file = self._make_log_path()
        self.log_handle = None
        self.log_writer = None
        self.log_error_reported = False
        self.started_at = None
        self.last_wall = None
        self.last_cpu_time = None
        self.cpu_count = max(os.cpu_count() or 1, 1)

        self.status_var = tk.StringVar(value="Starting app...")
        self.pid_var = tk.StringVar(value="-")
        self.cpu_var = tk.StringVar(value="-")
        self.memory_var = tk.StringVar(value="-")
        self.private_memory_var = tk.StringVar(value="-")
        self.elapsed_var = tk.StringVar(value="-")
        self.log_var = tk.StringVar(value=str(self.log_file.relative_to(APP_DIR)))

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(100, self.start_app)

    def _build_ui(self):
        container = tk.Frame(self, padx=18, pady=16)
        container.pack(fill="both", expand=True)

        title = tk.Label(
            container,
            text="Translator App Resource Monitor",
            font=("Segoe UI", 13, "bold"),
        )
        title.grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 14))

        self._add_row(container, 1, "Status", self.status_var)
        self._add_row(container, 2, "PID", self.pid_var)
        self._add_row(container, 3, "CPU", self.cpu_var)
        self._add_row(container, 4, "Memory", self.memory_var)
        self._add_row(container, 5, "Private memory", self.private_memory_var)
        self._add_row(container, 6, "Elapsed", self.elapsed_var)
        self._add_row(container, 7, "Log file", self.log_var)

        button_row = tk.Frame(container)
        button_row.grid(row=8, column=0, columnspan=2, sticky="e", pady=(18, 0))

        self.stop_button = tk.Button(
            button_row,
            text="Stop App",
            width=11,
            command=self.stop_app,
            state="disabled",
        )
        self.stop_button.pack(side="left", padx=(0, 8))

        close_button = tk.Button(button_row, text="Close", width=11, command=self.on_close)
        close_button.pack(side="left")

        container.columnconfigure(1, weight=1)

    def _make_log_path(self):
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return LOG_DIR / f"resource_usage_{timestamp}.csv"

    def _add_row(self, parent, row, label, variable):
        tk.Label(parent, text=f"{label}:", font=("Segoe UI", 10)).grid(
            row=row,
            column=0,
            sticky="w",
            pady=4,
        )
        tk.Label(parent, textvariable=variable, font=("Segoe UI", 10, "bold")).grid(
            row=row,
            column=1,
            sticky="w",
            pady=4,
        )

    def start_app(self):
        if not RUN_GUI.exists():
            self.status_var.set("run_gui.py not found")
            messagebox.showerror("Monitor", f"Could not find:\n{RUN_GUI}")
            return

        try:
            self._open_log()
            self.process = subprocess.Popen(
                [sys.executable, str(RUN_GUI)],
                cwd=str(APP_DIR),
                creationflags=subprocess.CREATE_NEW_PROCESS_GROUP,
            )
            self.process_handle = open_process(self.process.pid)
            self.started_at = time.monotonic()
            self.last_wall = self.started_at
            self.last_cpu_time = read_process_times(self.process_handle)

            self.status_var.set("Running")
            self.pid_var.set(str(self.process.pid))
            self.stop_button.config(state="normal")
            self._write_log_row("started", 0, 0.0, 0, 0)
            self.after(UPDATE_MS, self.update_usage)
        except Exception as exc:
            self.status_var.set("Failed to start")
            self._write_log_row("failed_to_start", 0, 0.0, 0, 0)
            messagebox.showerror("Monitor", f"Could not start run_gui.py:\n{exc}")

    def update_usage(self):
        if not self.process:
            return

        if self.process.poll() is not None:
            self.status_var.set(f"Exited with code {self.process.returncode}")
            self.stop_button.config(state="disabled")
            elapsed = int(time.monotonic() - self.started_at) if self.started_at else 0
            self._write_log_row(f"exited_{self.process.returncode}", elapsed, 0.0, 0, 0)
            self._close_process_handle()
            self._close_log()
            return

        try:
            now = time.monotonic()
            cpu_time = read_process_times(self.process_handle)
            working_set, private_usage = read_process_memory(self.process_handle)

            wall_delta = max(now - self.last_wall, 0.001)
            cpu_delta = max(cpu_time - self.last_cpu_time, 0)
            cpu_percent = (cpu_delta / wall_delta) * 100 / self.cpu_count
            elapsed = int(now - self.started_at)

            self.cpu_var.set(f"{cpu_percent:.1f}%")
            self.memory_var.set(f"{bytes_to_mb(working_set):.1f} MB")
            self.private_memory_var.set(f"{bytes_to_mb(private_usage):.1f} MB")
            self.elapsed_var.set(f"{elapsed // 60:02d}:{elapsed % 60:02d}")
            self._write_log_row(
                "running",
                elapsed,
                cpu_percent,
                working_set,
                private_usage,
                cpu_time,
            )

            self.last_wall = now
            self.last_cpu_time = cpu_time
        except Exception as exc:
            self.status_var.set(f"Monitor error: {exc}")

        self.after(UPDATE_MS, self.update_usage)

    def stop_app(self):
        if not self.process or self.process.poll() is not None:
            return

        elapsed = int(time.monotonic() - self.started_at) if self.started_at else 0
        self._write_log_row("stop_requested", elapsed, 0.0, 0, 0)
        self.process.terminate()
        self.status_var.set("Stopping...")
        self.stop_button.config(state="disabled")

    def on_close(self):
        if self.process and self.process.poll() is None:
            should_stop = messagebox.askyesno(
                "Close monitor",
                "The Translator app is still running.\n\nStop it before closing?",
            )
            if should_stop:
                self.stop_app()
            else:
                elapsed = int(time.monotonic() - self.started_at) if self.started_at else 0
                self._write_log_row("monitor_closed_app_left_running", elapsed, 0.0, 0, 0)

        self._close_process_handle()
        self._close_log()
        self.destroy()

    def _close_process_handle(self):
        if self.process_handle:
            kernel32.CloseHandle(self.process_handle)
            self.process_handle = None

    def _open_log(self):
        LOG_DIR.mkdir(exist_ok=True)
        self.log_handle = self.log_file.open("w", newline="", encoding="utf-8")
        self.log_writer = csv.writer(self.log_handle)
        self.log_writer.writerow(
            [
                "timestamp",
                "elapsed_seconds",
                "pid",
                "status",
                "cpu_percent",
                "working_set_mb",
                "private_memory_mb",
                "process_cpu_seconds",
            ]
        )
        self.log_handle.flush()

    def _write_log_row(
        self,
        status,
        elapsed_seconds,
        cpu_percent,
        working_set_bytes,
        private_usage_bytes,
        process_cpu_seconds="",
    ):
        if not self.log_writer:
            return

        try:
            pid = self.process.pid if self.process else ""
            self.log_writer.writerow(
                [
                    datetime.now().isoformat(timespec="seconds"),
                    elapsed_seconds,
                    pid,
                    status,
                    f"{cpu_percent:.2f}",
                    f"{bytes_to_mb(working_set_bytes):.2f}",
                    f"{bytes_to_mb(private_usage_bytes):.2f}",
                    process_cpu_seconds,
                ]
            )
            self.log_handle.flush()
        except Exception as exc:
            if not self.log_error_reported:
                self.status_var.set(f"Log error: {exc}")
                self.log_error_reported = True

    def _close_log(self):
        if self.log_handle:
            self.log_handle.close()
            self.log_handle = None
            self.log_writer = None


def main():
    monitor = AppMonitor()
    monitor.mainloop()


if __name__ == "__main__":
    main()
