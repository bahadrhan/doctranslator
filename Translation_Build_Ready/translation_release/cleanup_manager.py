from pathlib import Path
import csv
import shutil
import subprocess
import sys
import tempfile
import time
import json
import os


class CleanupManager:
    """Centralizes artifact handling after a pipeline run.

    - If `enabled` is True: delete all artifacts AND the logs folder.
    - If `enabled` is False: move artifacts into archive/ and move logs/ into archive/logs/.
    """

    def __init__(self, enabled: bool, base_dir: Path, verbose: bool = False):
        self.enabled = bool(enabled)
        self.base_dir = Path(base_dir)
        self.verbose = verbose
        self.logs_dir = self.base_dir / "logs"
        self.archive_dir = self.base_dir / "archive"

    BACKGROUND_PROCESS_NAMES = ("WINWORD.EXE",)
    TRANSLATION_LOG_NAME = "translation_debug.log"
    PERSISTENT_LOG_NAMES = frozenset({TRANSLATION_LOG_NAME, "error.log"})
    ERROR_CLEANUP_PATTERNS = (
        "*_icon_extracted*.json",
        "*_icon_translated*.json",
        "*_icon_replaced*.docx",
        "*_icons_replaced*.docx",
        "*_all_extracted*.json",
        "*_all_translated*.json",
        "*_filtered*.json",
        "*_reduction_log*.json",
        "*_removed_log*.json",
        "*_captions_replaced*.docx",
        "*_match_log*.json",
        "*_untranslated_log*.json",
        "reduced_log.json",
        "replacements_log.json",
        "removed_emails.log",
        "glossary_cache.json",
        "removal_log_*.json",
        "temp_working_*.docm",
        "temp_working_*_log.json",
        "*_temp*.docx",
        "*.tmpzip",
        "*.hfrestore",
        "*.sidefix.tmpzip",
        "translation_input.json",
        "output.json",
    )
    TEMP_ERROR_CLEANUP_PATTERNS = (
        "temp_extraction_*.docx",
        "trans_temp.docx",
        "trans_temp.docx.tmpzip",
        "trans_processed_*.docx",
        "trans_processed_*.docx.tmpzip",
        "trans_processed_*.docx.hfrestore",
    )
 

    @staticmethod
    def _move_with_overwrite(src: Path, dst: Path, retries=3, delay=0.5):
        if not src.exists():
            return
        dst.parent.mkdir(parents=True, exist_ok=True)
        for i in range(retries):
            try:
                if dst.exists():
                    if dst.is_dir():
                        shutil.rmtree(dst, ignore_errors=True)
                    else:
                        try:
                            dst.unlink()
                        except FileNotFoundError:
                            pass
                shutil.move(str(src), str(dst))
                return
            except PermissionError as e:
                if i < retries - 1:
                    time.sleep(delay)
                else:
                    raise e

    def _timestamp(self):
        return time.strftime("%Y-%m-%d %H:%M:%S")

    @staticmethod
    def _creationflags():
        if sys.platform.startswith("win") and hasattr(subprocess, "CREATE_NO_WINDOW"):
            return subprocess.CREATE_NO_WINDOW
        return 0

    @staticmethod
    def _running_process_ids(image_name: str):
        if not sys.platform.startswith("win"):
            return set()

        try:
            result = subprocess.run(
                ["tasklist", "/FI", f"IMAGENAME eq {image_name}", "/FO", "CSV", "/NH"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="ignore",
                creationflags=CleanupManager._creationflags(),
                check=False,
            )
        except Exception:
            return None

        if result.returncode != 0:
            return None

        pids = set()
        for row in csv.reader(result.stdout.splitlines()):
            if len(row) < 2 or row[0].startswith("INFO:"):
                continue
            try:
                pids.add(int(row[1]))
            except ValueError:
                continue
        return pids

    @staticmethod
    def snapshot_background_processes(process_names=None):
        process_names = process_names or CleanupManager.BACKGROUND_PROCESS_NAMES
        return {
            name.upper(): CleanupManager._running_process_ids(name)
            for name in process_names
        }

    @staticmethod
    def kill_background_processes(before_snapshot=None, process_names=None, verbose: bool = False):
        process_names = process_names or CleanupManager.BACKGROUND_PROCESS_NAMES
        process_keys = {name.upper() for name in process_names}

        owned_word_result = None
        if "WINWORD.EXE" in process_keys:
            try:
                from .word_automation import kill_owned_word_processes
            except ImportError:
                from word_automation import kill_owned_word_processes

            owned_word_result = kill_owned_word_processes(verbose=verbose)
            if verbose and owned_word_result["count"] == 0:
                print("No translator-owned Word processes needed cleanup")

            process_names = [
                name for name in process_names
                if name.upper() != "WINWORD.EXE"
            ]
            if not process_names:
                return owned_word_result

        before_snapshot = before_snapshot or {}
        killed = list((owned_word_result or {}).get("items", []))

        for name in process_names:
            process_key = name.upper()
            before_ids = before_snapshot.get(process_key)
            if before_ids is None:
                if verbose:
                    print(f"Skipping {process_key} cleanup because no process baseline is available")
                continue
            before = set(before_ids)
            current = CleanupManager._running_process_ids(name)
            if current is None:
                if verbose:
                    print(f"Skipping {process_key} cleanup because current process list is unavailable")
                continue
            for pid in sorted(current - before):
                try:
                    subprocess.run(
                        ["taskkill", "/PID", str(pid), "/T", "/F"],
                        capture_output=True,
                        text=True,
                        encoding="utf-8",
                        errors="ignore",
                        creationflags=CleanupManager._creationflags(),
                        check=False,
                    )
                    killed.append(f"{process_key}:{pid}")
                    if verbose:
                        print(f"Killed background process {process_key} ({pid})")
                except Exception as e:
                    if verbose:
                        print(f"Could not kill background process {process_key} ({pid}): {e}")

        return {"action": "killed_background_processes", "count": len(killed), "items": killed}

    @staticmethod
    def _delete_artifact(path: Path, deleted, verbose: bool = False):
        try:
            if path.is_dir():
                shutil.rmtree(path, ignore_errors=True)
            elif path.exists():
                path.unlink()
            else:
                return
            deleted.append(str(path))
            if verbose:
                print(f"  Deleted artifact: {path}")
        except Exception as e:
            if verbose:
                print(f"  Could not delete artifact {path}: {e}")

    @staticmethod
    def _cleanup_logs_except_translation_log(logs_dir: Path, deleted, verbose: bool = False):
        if not logs_dir.exists():
            return

        for item in logs_dir.iterdir():
            if item.is_file() and item.name in CleanupManager.PERSISTENT_LOG_NAMES:
                continue
            CleanupManager._delete_artifact(item, deleted, verbose)

    @staticmethod
    def cleanup_after_error(output_dir: Path, input_paths=None, verbose: bool = False):
        """
        Delete intermediate artifacts while keeping translation_debug.log and error.log.
        """
        roots = []
        protected_paths = set()
        output_dir = Path(output_dir) if output_dir else None
        if output_dir:
            roots.append(output_dir)

        for input_path in input_paths or []:
            try:
                resolved_input = Path(input_path).resolve()
                protected_paths.add(resolved_input)
                roots.append(resolved_input.parent)
            except Exception:
                continue

        # De-duplicate while preserving order.
        unique_roots = []
        seen = set()
        for root in roots:
            try:
                resolved = root.resolve()
            except Exception:
                resolved = root
            if resolved in seen:
                continue
            seen.add(resolved)
            unique_roots.append(root)

        deleted = []
        for root in unique_roots:
            if not root.exists():
                continue
            for pattern in CleanupManager.ERROR_CLEANUP_PATTERNS:
                for path in root.glob(pattern):
                    if path.name in CleanupManager.PERSISTENT_LOG_NAMES:
                        continue
                    try:
                        if path.resolve() in protected_paths:
                            continue
                    except Exception:
                        pass
                    CleanupManager._delete_artifact(path, deleted, verbose)
            CleanupManager._cleanup_logs_except_translation_log(root / "logs", deleted, verbose)

        if output_dir:
            CleanupManager._delete_artifact(output_dir / "process", deleted, verbose)

        temp_root = Path(tempfile.gettempdir())
        for pattern in CleanupManager.TEMP_ERROR_CLEANUP_PATTERNS:
            for path in temp_root.glob(pattern):
                try:
                    if path.resolve() in protected_paths:
                        continue
                except Exception:
                    pass
                CleanupManager._delete_artifact(path, deleted, verbose)

        return {"action": "cleanup_after_error", "count": len(deleted), "deleted": deleted}

    @staticmethod
    def finalize_process_folder(process_dir: Path, archive_dir: Path, cleanup_enabled: bool, verbose: bool = False):
        """
        Finish an output-local process folder after a pipeline run.
        Auto-clean deletes it; otherwise it is moved to the matching archive folder.
        """
        process_dir = Path(process_dir)
        archive_dir = Path(archive_dir)

        if not process_dir.exists():
            return {"action": "missing_process_folder", "count": 0, "items": []}

        if cleanup_enabled:
            try:
                shutil.rmtree(process_dir, ignore_errors=True)
                if verbose:
                    print(f"Deleted process folder: {process_dir}")
                CleanupManager._remove_empty_parent(process_dir.parent)
                return {"action": "deleted_process_folder", "count": 1, "items": [str(process_dir)]}
            except Exception as e:
                if verbose:
                    print(f"Could not delete process folder {process_dir}: {e}")
                return {"action": "delete_process_folder_failed", "count": 0, "items": []}

        if not any(process_dir.iterdir()):
            CleanupManager._remove_empty_parent(process_dir)
            CleanupManager._remove_empty_parent(process_dir.parent)
            if archive_dir.exists():
                return {"action": "kept_existing_archive", "count": 1, "items": [str(archive_dir)]}
            return {"action": "removed_empty_process_folder", "count": 0, "items": []}

        try:
            if archive_dir.exists():
                archive_dir.mkdir(parents=True, exist_ok=True)
                for child in list(process_dir.iterdir()):
                    CleanupManager._move_with_overwrite(child, archive_dir / child.name)
                CleanupManager._remove_empty_parent(process_dir)
            else:
                CleanupManager._move_with_overwrite(process_dir, archive_dir)
            if verbose:
                print(f"Archived process folder: {archive_dir}")
            CleanupManager._remove_empty_parent(process_dir.parent)
            return {"action": "archived_process_folder", "count": 1, "items": [str(archive_dir)]}
        except Exception as e:
            if verbose:
                print(f"Could not archive process folder {process_dir}: {e}")
            return {"action": "archive_process_folder_failed", "count": 0, "items": []}

    @staticmethod
    def finalize_stale_process_folders(output_dir: Path, cleanup_enabled: bool, verbose: bool = False):
        output_dir = Path(output_dir)
        process_root = output_dir / "process"
        archive_root = output_dir / "archive"

        if not process_root.exists():
            return {"action": "no_process_folders", "count": 0, "items": []}

        results = []
        for child in list(process_root.iterdir()):
            if not child.exists():
                continue
            if child.is_dir():
                result = CleanupManager.finalize_process_folder(
                    child,
                    archive_root / child.name,
                    cleanup_enabled=cleanup_enabled,
                    verbose=verbose,
                )
                results.extend(result.get("items", []))
            elif cleanup_enabled:
                deleted = []
                CleanupManager._delete_artifact(child, deleted, verbose)
                results.extend(deleted)
            else:
                archive_root.mkdir(parents=True, exist_ok=True)
                CleanupManager._move_with_overwrite(child, archive_root / child.name)
                results.append(str(archive_root / child.name))

        CleanupManager._remove_empty_parent(process_root)
        return {"action": "finalized_process_folders", "count": len(results), "items": results}

    @staticmethod
    def _remove_empty_parent(path: Path):
        try:
            path = Path(path)
            if path.exists() and path.is_dir() and not any(path.iterdir()):
                path.rmdir()
        except Exception:
            pass

    def handle_artifacts(self, artifacts, extra_logs=None):
        """Process `artifacts` (iterable of Path-like).

        - When enabled (True): delete all artifacts AND logs folder.
        - When disabled (False): move artifacts into archive/ and move logs/ into archive/logs/.
        """
        artifacts = [Path(p) for p in artifacts if p]
        existing = [p for p in artifacts if p.exists()]

        if self.enabled:
          
            deleted = []
            for p in existing:
                try:
                    if p.is_dir():
                        shutil.rmtree(p, ignore_errors=True)
                    else:
                        p.unlink()
                    deleted.append(str(p))
                    if self.verbose:
                        print(f"Deleted artifact: {p}")
                except Exception as e:
                    if self.verbose:
                        print(f"Could not delete {p}: {e}")

  
            if self.logs_dir.exists():
                try:
                    shutil.rmtree(self.logs_dir, ignore_errors=True)
                    deleted.append(str(self.logs_dir))
                    if self.verbose:
                        print(f"Deleted logs folder: {self.logs_dir}")
                except Exception as e:
                    if self.verbose:
                        print(f"Could not delete logs folder: {e}")

            return {"action": "deleted", "count": len(deleted), "items": deleted}

        else:
            
            self.archive_dir.mkdir(parents=True, exist_ok=True)
            archived = []

            for p in existing:
                try:
                    dst = self.archive_dir / p.name
                   
                    if os.path.commonpath([str(p.resolve()), str(self.archive_dir.resolve())]) == str(self.archive_dir.resolve()):
                        archived.append(str(p))
                        continue
                    self._move_with_overwrite(p, dst)
                    archived.append(str(dst))
                    if self.verbose:
                        print(f"Archived artifact: {dst}")
                except Exception as e:
                    if self.verbose:
                        print(f"Could not archive {p}: {e}")

        
            if self.logs_dir.exists():
                try:
                    archive_logs = self.archive_dir / "logs"
                    self._move_with_overwrite(self.logs_dir, archive_logs)
                    archived.append(str(archive_logs))
                    if self.verbose:
                        print(f"Archived logs folder: {archive_logs}")
                except Exception as e:
                    if self.verbose:
                        print(f"Could not archive logs folder: {e}")

            return {"action": "archived", "count": len(archived), "items": archived}

    @staticmethod
    def cleanup_on_stop(output_dir: Path, input_paths=None, verbose: bool = False):
        """
        Emergency cleanup when translation is stopped by user.
        Deletes intermediate artifacts while keeping translation_debug.log and error.log.
        """
        result = CleanupManager.cleanup_after_error(
            output_dir=output_dir,
            input_paths=input_paths,
            verbose=verbose,
        )
        result["action"] = "cleanup_on_stop"
        return result
