#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import logging
import os
import shutil
import sys
import tempfile
from pathlib import Path
from multiprocessing import freeze_support


def configure_tcl_tk_paths():
    """Prefer the Tcl/Tk runtime bundled with the active Python install."""
    python_root = Path(sys.base_prefix)
    dll_dir = python_root / "DLLs"
    tcl_dir = python_root / "tcl" / "tcl8.6"
    tk_dir = python_root / "tcl" / "tk8.6"
    cache_root = Path(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir())
    cache_candidates = [
        Path(__file__).resolve().parent / ".runtime_tcl",
        cache_root / "DocumentTranslator" / "runtime_tcl",
        Path(tempfile.gettempdir()) / "DocumentTranslator" / "runtime_tcl",
    ]
    bootstrap_root = None
    for candidate in cache_candidates:
        try:
            candidate.mkdir(parents=True, exist_ok=True)
            bootstrap_root = candidate
            break
        except OSError:
            continue
    if bootstrap_root is None:
        return
    bootstrap_dir = bootstrap_root / f"py{sys.version_info.major}{sys.version_info.minor}"

    if dll_dir.exists():
        os.environ["PATH"] = f"{dll_dir}{os.pathsep}{os.environ.get('PATH', '')}"
        if hasattr(os, "add_dll_directory"):
            os.add_dll_directory(str(dll_dir))
    if tcl_dir.exists():
        local_tcl_dir = bootstrap_dir / "tcl8.6"
        if not (local_tcl_dir / "init.tcl").exists():
            shutil.copytree(tcl_dir, local_tcl_dir, dirs_exist_ok=True)
        os.environ["TCL_LIBRARY"] = str(local_tcl_dir)
    if tk_dir.exists():
        local_tk_dir = bootstrap_dir / "tk8.6"
        if not (local_tk_dir / "tk.tcl").exists():
            shutil.copytree(tk_dir, local_tk_dir, dirs_exist_ok=True)
        os.environ["TK_LIBRARY"] = str(local_tk_dir)


configure_tcl_tk_paths()

import tkinter as tk
import win32com.client

from translation_release.ui_launcher import TranslatorUI


def clean_win32com_cache():
    """Clear the win32com gen_py cache if it exists."""
    try:
        genpy_dir = win32com.client.gencache.GetGeneratePath()
        if os.path.exists(genpy_dir):
            shutil.rmtree(genpy_dir, ignore_errors=True)
            logging.info("win32com gen_py cache cleared.")
        else:
            logging.info("No win32com gen_py cache found.")
    except Exception as e:
        logging.exception("Error while cleaning win32com gen_py cache")


def rebuild_win32com_cache():
    """Force regeneration of the win32com COM support cache."""
    try:
        import win32com.client.gencache
        win32com.client.gencache.Rebuild()
        logging.info("win32com COM cache rebuilt successfully.")
    except Exception as e:
        logging.exception("Error while rebuilding win32com cache")


def launch_gui():
    """Start the Translator UI (Tkinter)."""
    root = tk.Tk()
    app = TranslatorUI(root)
    root.mainloop()


def main():
    logging.basicConfig(level=logging.INFO)
    freeze_support()

    # Clean + rebuild COM cache safely
    clean_win32com_cache()
    rebuild_win32com_cache()

    try:
        logging.info("Launching Translator UI")
        launch_gui()
    except Exception as e:
        logging.exception("Fatal error occurred during execution")


if __name__ == '__main__':
    main()
