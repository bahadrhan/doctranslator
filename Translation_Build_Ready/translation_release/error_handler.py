"""Translation error logging and a single retry for repairable file paths."""

import errno
from contextvars import ContextVar
from functools import wraps
import inspect
import ntpath
import os
from pathlib import Path
import re
import tempfile
import traceback
from datetime import datetime


_output_folder = ContextVar("translation_error_output_folder", default=None)


def normalize_path(path, extended=False):
    """Remove redundant separators without removing a Windows UNC prefix."""
    value = os.fspath(path)
    if os.name != "nt":
        return os.path.normpath(value)
    value = value.replace("/", "\\")
    if value.startswith("\\\\?\\") or value.startswith("\\\\.\\"):
        return value
    prefix = "\\\\" if value.startswith("\\\\") else ""
    tail = value.lstrip("\\") if prefix else value
    value = prefix + re.sub(r"\\+", r"\\", tail)
    value = ntpath.normpath(value)
    if extended and ntpath.isabs(value):
        if value.startswith("\\\\"):
            return "\\\\?\\UNC\\" + value[2:]
        if ntpath.splitdrive(value)[0]:
            return "\\\\?\\" + value
    return value


def log_error(error, output_folder, context="Translation failed"):
    """Keep errors outside process folders; fall back locally if output is unavailable."""
    entry = (
        f"{datetime.now().isoformat(timespec='seconds')} {context}\n"
        f"Type: {type(error).__name__}; errno: {getattr(error, 'errno', None)}; "
        f"winerror: {getattr(error, 'winerror', None)}\n"
        + "".join(traceback.format_exception(type(error), error, error.__traceback__))
        + "\n"
    )
    candidates = []
    if output_folder:
        candidates.append(Path(normalize_path(output_folder, extended=True)) / "logs" / "error.log")
    candidates.append(Path(tempfile.gettempdir()) / "DocTranslatorApp" / "logs" / "error.log")
    for path in candidates:
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            with path.open("a", encoding="utf-8") as stream:
                stream.write(entry)
            return str(path)
        except (OSError, ValueError):
            continue
    return None


def handle_translation_errors(function):
    """Propagate every terminal failure to the UI, including setup/cleanup errors."""
    signature = inspect.signature(function)

    @wraps(function)
    def wrapped(*args, **kwargs):
        arguments = signature.bind(*args, **kwargs).arguments
        token = _output_folder.set(arguments.get("output_folder"))
        try:
            return function(*args, **kwargs)
        except Exception as error:
            log_path = log_error(error, arguments.get("output_folder"))
            message = f"Process failed. Translation was interrupted.\n\n{error}"
            message += f"\n\nError log: {log_path}" if log_path else "\n\nThe error log could not be written."
            raise RuntimeError(message) from error
        finally:
            _output_folder.reset(token)

    return wrapped


def _ordinary_windows_path(path):
    value = os.fspath(path).replace("/", "\\")
    if value.lower().startswith("\\\\?\\unc\\"):
        return "\\\\" + value[8:]
    if value.startswith("\\\\?\\"):
        return value[4:]
    return value


def _word_path_length(path):
    return len(path.encode("utf-16-le")) // 2


def _short_word_path(file_path):
    """Find an existing alias to the same file; do not move files or map drives."""
    original = _ordinary_windows_path(file_path)
    candidates = [original]
    try:
        import win32api
        import win32wnet
    except ImportError:
        return None

    if original.startswith("\\\\"):
        for drive in win32api.GetLogicalDriveStrings().split("\0"):
            if not drive:
                continue
            try:
                share = win32wnet.WNetGetConnection(drive.rstrip("\\")).rstrip("\\")
            except Exception:
                continue  # Local disks and disconnected network drives have no usable mapping.
            if original.lower().startswith(share.lower() + "\\"):
                candidates.append(drive.rstrip("\\") + original[len(share):])

    def usable(candidate):
        if candidate == os.fspath(file_path) or _word_path_length(candidate) >= 260:
            return False
        try:
            return os.path.samefile(normalize_path(original, extended=True), candidate)
        except (OSError, ValueError):
            return False

    for candidate in sorted(candidates, key=_word_path_length):
        if usable(candidate):
            return candidate

    # Short (8.3) names are optional on Windows/network volumes.
    for candidate in candidates:
        try:
            shortened = _ordinary_windows_path(
                win32api.GetShortPathName(normalize_path(candidate, extended=True))
            )
        except Exception:
            continue
        if usable(shortened):
            return shortened
    return None


def open_word_document_with_retry(open_document, file_path, *args, **kwargs):
    """Recover a Word open failure with one shorter-path retry, without replaying translation."""
    def open_checked(path):
        document = open_document(path, *args, **kwargs)
        if document is None:
            raise RuntimeError(
                f"Microsoft Word could not open the document:\n{path}\n\n"
                "Word returned no document, so its text could not be read. "
                "Word did not report the reason."
            )
        return document

    try:
        return open_checked(file_path), file_path
    except Exception as error:
        ordinary = _ordinary_windows_path(file_path)
        if os.name != "nt" or (
            _word_path_length(ordinary) < 260 and not os.fspath(file_path).startswith("\\\\?\\")
        ):
            raise
        repaired = _short_word_path(file_path)
        details = f"Original path ({_word_path_length(ordinary)} characters): {file_path}"
        if repaired is None:
            log_error(error, _output_folder.get(), "Word path repair unavailable\n" + details)
            raise RuntimeError(
                f"Microsoft Word could not open the document.\n{details}\n\n"
                "No shorter accessible path to the same file was found."
            ) from error

        details += f"\nCorrected path ({_word_path_length(repaired)} characters): {repaired}"
        log_error(error, _output_folder.get(), "Word path repair; retrying once\n" + details)
        print("Word path shortened. Retrying document opening once.")
        try:
            document = open_checked(repaired)
        except Exception as retry_error:
            log_error(retry_error, _output_folder.get(), "Word path retry failed\n" + details)
            raise RuntimeError(f"Word still could not open the document after path repair.\n{details}\n\n{retry_error}") from retry_error
        log_error(error, _output_folder.get(), "Word path retry succeeded\n" + details)
        return document, repaired


def run_pipeline_with_retry(pipeline):
    """Retry once after repairing path attributes; never retry unrelated errors."""
    try:
        result = pipeline.run()
    except OSError as error:
        path_errors = {errno.ENOENT, errno.ENOTDIR, errno.EINVAL, errno.ENAMETOOLONG}
        if error.errno not in path_errors and getattr(error, "winerror", None) not in {3, 123, 206}:
            raise

        failed_path = str(getattr(error, "filename", "") or "")
        use_extended = os.name == "nt" and (
            len(failed_path) >= 260 or getattr(error, "winerror", None) == 206
        )
        repairs = {}
        for name, value in vars(pipeline).items():
            if isinstance(value, Path):
                repaired = Path(normalize_path(value, extended=use_extended))
                if str(repaired) != str(value):
                    repairs[name] = (value, repaired)
        if not repairs:
            raise

        details = "\n".join(f"{name}: {old} -> {new}" for name, (old, new) in repairs.items())
        log_error(error, pipeline.output_dir, "Path repair; retrying once\n" + details)
        if pipeline._should_stop():
            return {}
        for name, (_, repaired) in repairs.items():
            setattr(pipeline, name, repaired)
        print("Path repaired. Retrying translation once.")
        result = pipeline.run()

    if not result and not pipeline._should_stop():
        raise RuntimeError("The translation pipeline stopped without completing.")
    return result
