import csv
import gc
import os
import subprocess
import sys
import threading
import time
try:
    from .error_handler import open_word_document_with_retry
except ImportError:
    from error_handler import open_word_document_with_retry


_owned_word_apps = {}
_owned_lock = threading.RLock()


def _creationflags():
    if sys.platform.startswith("win") and hasattr(subprocess, "CREATE_NO_WINDOW"):
        return subprocess.CREATE_NO_WINDOW
    return 0


def _word_pid(word):
    try:
        hwnd = int(word.Hwnd)
    except Exception:
        return None

    if not hwnd:
        return None

    try:
        import win32process

        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        return int(pid) if pid else None
    except Exception:
        return None


def _is_pid_running(pid):
    if not pid or not sys.platform.startswith("win"):
        return False

    try:
        result = subprocess.run(
            ["tasklist", "/FI", f"PID eq {int(pid)}", "/FO", "CSV", "/NH"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            creationflags=_creationflags(),
            check=False,
        )
    except Exception:
        return False

    if result.returncode != 0:
        return False

    for row in csv.reader(result.stdout.splitlines()):
        if len(row) < 2 or row[0].startswith("INFO:"):
            continue
        try:
            if int(row[1]) == int(pid):
                return True
        except ValueError:
            continue
    return False


def _terminate_pid(pid, verbose=False):
    if not pid or not sys.platform.startswith("win"):
        return False

    try:
        result = subprocess.run(
            ["taskkill", "/PID", str(int(pid)), "/T", "/F"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            creationflags=_creationflags(),
            check=False,
        )
        if verbose and result.returncode == 0:
            print(f"Killed translator-owned Word process ({pid})")
        return result.returncode == 0
    except Exception as exc:
        if verbose:
            print(f"Could not kill translator-owned Word process ({pid}): {exc}")
        return False


def _wait_for_pid_exit(pid, timeout=3.0):
    if not pid:
        return True

    deadline = time.time() + timeout
    while time.time() < deadline:
        if not _is_pid_running(pid):
            return True
        time.sleep(0.1)
    return not _is_pid_running(pid)


def register_word_application(word):
    pid = _word_pid(word)
    with _owned_lock:
        _owned_word_apps[id(word)] = {"app": word, "pid": pid, "documents": set()}
    return pid


def unregister_word_application(word=None, pid=None):
    with _owned_lock:
        if word is not None:
            _owned_word_apps.pop(id(word), None)
            return

        if pid is not None:
            for app_id, entry in list(_owned_word_apps.items()):
                if entry.get("pid") == pid:
                    _owned_word_apps.pop(app_id, None)


def _registered_pid(word):
    with _owned_lock:
        entry = _owned_word_apps.get(id(word))
        if entry:
            return entry.get("pid")
    return None


def _normalize_document_path(file_path):
    if not file_path:
        return None
    try:
        return os.path.abspath(str(file_path)).lower()
    except Exception:
        return str(file_path).lower()


def register_word_document(word, file_path=None, doc=None):
    doc_path = file_path
    if doc_path is None and doc is not None:
        try:
            doc_path = doc.FullName
        except Exception:
            doc_path = None

    normalized = _normalize_document_path(doc_path)
    if not normalized:
        return

    with _owned_lock:
        entry = _owned_word_apps.get(id(word))
        if entry is not None:
            entry.setdefault("documents", set()).add(normalized)


def open_word_document(word, file_path, *args, **kwargs):
    doc, opened_path = open_word_document_with_retry(word.Documents.Open, file_path, *args, **kwargs)
    register_word_document(word, file_path=file_path, doc=doc)
    if opened_path != file_path:
        register_word_document(word, file_path=opened_path, doc=doc)
        register_word_document(word, doc=doc)
    return doc


def _document_path(doc):
    try:
        return _normalize_document_path(doc.FullName)
    except Exception:
        return None


def _split_documents_by_ownership(word):
    with _owned_lock:
        entry = _owned_word_apps.get(id(word))
        owned_paths = set((entry or {}).get("documents", set()))

    owned_docs = []
    unowned_docs = []

    try:
        documents = list(word.Documents)
    except Exception:
        return owned_docs, unowned_docs

    for doc in documents:
        path = _document_path(doc)
        if path and path in owned_paths:
            owned_docs.append(doc)
        else:
            unowned_docs.append(doc)

    return owned_docs, unowned_docs


def _promote_to_user_control(word):
    try:
        word.Visible = True
    except Exception:
        pass
    try:
        word.UserControl = True
    except Exception:
        pass


def create_word_application(visible=False, display_alerts=None):
    import win32com.client

    word = win32com.client.DispatchEx("Word.Application")
    register_word_application(word)

    try:
        word.Visible = visible
    except Exception:
        pass

    if display_alerts is not None:
        try:
            word.DisplayAlerts = display_alerts
        except Exception:
            pass

    return word


def quit_word_application(word, force_after_seconds=3.0, verbose=False):
    if not word:
        return

    pid = _registered_pid(word) or _word_pid(word)
    quit_succeeded = False
    quit_error = None

    _, unowned_docs = _split_documents_by_ownership(word)
    if unowned_docs:
        _promote_to_user_control(word)
        unregister_word_application(word)
        if verbose:
            print("Leaving Word open because it contains documents not opened by the translator")
        gc.collect()
        return

    try:
        word.Quit()
        quit_succeeded = True
    except Exception as exc:
        quit_error = exc
    finally:
        terminated = False
        if pid and (not quit_succeeded or not _wait_for_pid_exit(pid, force_after_seconds)):
            terminated = _terminate_pid(pid, verbose=verbose)
        elif quit_error and verbose:
            print(f"Word quit reported an error after process exit: {quit_error}")
        if not pid or terminated or not _is_pid_running(pid):
            unregister_word_application(word)
        elif verbose:
            print(f"Keeping translator-owned Word process registered for cleanup retry ({pid})")
        gc.collect()


def close_owned_document_if_open(file_path):
    abs_file = os.path.abspath(file_path).lower()
    closed = False

    with _owned_lock:
        entries = list(_owned_word_apps.items())

    for _, entry in entries:
        word = entry.get("app")
        owned_paths = set(entry.get("documents", set()))
        if not word:
            continue

        try:
            documents = list(word.Documents)
        except Exception:
            continue

        for doc in documents:
            try:
                doc_path = os.path.abspath(doc.FullName).lower()
                if doc_path == abs_file and doc_path in owned_paths:
                    doc.Close(False)
                    closed = True
                    break
            except Exception:
                continue

    if closed:
        time.sleep(1)
    return closed


def kill_owned_word_processes(verbose=False):
    with _owned_lock:
        entries = list(_owned_word_apps.items())

    killed = []
    for app_id, entry in entries:
        word = entry.get("app")
        pid = entry.get("pid") or _word_pid(word)

        if word:
            try:
                owned_docs, _ = _split_documents_by_ownership(word)
                for doc in owned_docs:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
            except Exception:
                pass

            _, unowned_docs = _split_documents_by_ownership(word)
            if unowned_docs:
                _promote_to_user_control(word)
                with _owned_lock:
                    _owned_word_apps.pop(app_id, None)
                if verbose:
                    print("Leaving Word open because it contains documents not opened by the translator")
                continue

            try:
                word.Quit()
            except Exception:
                pass

        if pid and not _wait_for_pid_exit(pid, timeout=1.5):
            if _terminate_pid(pid, verbose=verbose):
                killed.append(f"WINWORD.EXE:{pid}")

        with _owned_lock:
            _owned_word_apps.pop(app_id, None)

    gc.collect()
    return {
        "action": "killed_owned_word_processes",
        "count": len(killed),
        "items": killed,
    }
