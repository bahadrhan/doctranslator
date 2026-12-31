"""Offline regression tests for failure reporting and path recovery."""

import ast
import queue
from pathlib import Path
import sys
import tempfile
import threading
from types import MethodType, SimpleNamespace
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

from translation_release import error_handler as handler
from translation_release.cleanup_manager import CleanupManager
from translation_release import word_automation


class ErrorHandlingTests(unittest.TestCase):
    def test_windows_separators_preserve_unc_and_extended_paths(self):
        windows = SimpleNamespace(name="nt", fspath=handler.os.fspath)
        with patch.object(handler, "os", windows):
            self.assertEqual(handler.normalize_path("////server//share///folder/file.json"),
                             r"\\server\share\folder\file.json")
            self.assertEqual(handler.normalize_path("C://output///file.json"), r"C:\output\file.json")
            self.assertEqual(handler.normalize_path(r"\\server\share\file.json", extended=True),
                             r"\\?\UNC\server\share\file.json")
            self.assertEqual(handler.normalize_path(r"C:\output\file.json", extended=True),
                             r"\\?\C:\output\file.json")
            self.assertEqual(handler.normalize_path(r"\\?\UNC\server\share\file.json", extended=True),
                             r"\\?\UNC\server\share\file.json")

    def test_terminal_error_is_logged_and_raised(self):
        with tempfile.TemporaryDirectory() as folder:
            @handler.handle_translation_errors
            def fail(output_folder):
                raise ValueError("broken document")

            with self.assertRaisesRegex(RuntimeError, "Process failed"):
                fail(folder)
            log = (Path(folder) / "logs/error.log").read_text(encoding="utf-8")
            self.assertIn("ValueError", log)
            self.assertIn("broken document", log)
            self.assertIn("Traceback", log)

    def test_log_falls_back_when_output_is_unavailable(self):
        with tempfile.TemporaryDirectory() as folder:
            blocker = Path(folder) / "not_a_directory"
            blocker.write_text("existing file", encoding="utf-8")
            with patch.object(handler.tempfile, "gettempdir", return_value=folder):
                log = handler.log_error(FileNotFoundError("missing"), blocker)
            self.assertEqual(Path(log), Path(folder) / "DocTranslatorApp/logs/error.log")
            self.assertIn("FileNotFoundError", Path(log).read_text(encoding="utf-8"))

    @unittest.skipUnless(sys.platform == "win32", "Windows extended paths")
    def test_long_path_is_repaired_then_retried_once(self):
        with tempfile.TemporaryDirectory() as folder:
            artifact = Path(folder) / ("a" * 100) / ("b" * 100) / ("c" * 80 + ".json")
            pipeline = SimpleNamespace(output_dir=Path(folder), artifact=artifact,
                                       _should_stop=lambda: False)
            attempts = []

            def run():
                attempts.append(str(pipeline.artifact))
                if len(attempts) == 1:
                    raise FileNotFoundError(2, "No such file", str(artifact))
                pipeline.artifact.parent.mkdir(parents=True, exist_ok=True)
                pipeline.artifact.write_text("{}", encoding="utf-8")
                return {"final_json": str(pipeline.artifact)}

            pipeline.run = run
            result = handler.run_pipeline_with_retry(pipeline)
            self.assertEqual(len(attempts), 2)
            self.assertTrue(attempts[1].startswith("\\\\?\\"))
            self.assertEqual(Path(result["final_json"]).read_text(), "{}")
            self.assertIn("retrying once", (Path(folder) / "logs/error.log").read_text())

    @unittest.skipUnless(sys.platform == "win32", "Windows extended paths")
    def test_failed_retry_propagates_without_looping(self):
        with tempfile.TemporaryDirectory() as folder:
            missing = str(Path(folder) / ("a" * 120) / ("b" * 120) / "missing.json")
            failure = FileNotFoundError(2, "Missing", missing)
            pipeline = SimpleNamespace(output_dir=Path(folder), run=Mock(side_effect=failure),
                                       _should_stop=lambda: False)
            with self.assertRaises(FileNotFoundError):
                handler.run_pipeline_with_retry(pipeline)
            self.assertEqual(pipeline.run.call_count, 2)

    def test_missing_file_and_non_path_errors_are_not_retried(self):
        for failure in (FileNotFoundError(2, "Missing", "missing.json"),
                        PermissionError(13, "Denied"), ValueError("Invalid document")):
            with self.subTest(failure=failure):
                pipeline = SimpleNamespace(run=Mock(side_effect=failure), _should_stop=lambda: False)
                with self.assertRaises(type(failure)):
                    handler.run_pipeline_with_retry(pipeline)
                self.assertEqual(pipeline.run.call_count, 1)

    def test_empty_result_is_not_success_unless_cancelled(self):
        pipeline = SimpleNamespace(run=lambda: {}, _should_stop=lambda: False)
        with self.assertRaisesRegex(RuntimeError, "without completing"):
            handler.run_pipeline_with_retry(pipeline)
        pipeline._should_stop = lambda: True
        self.assertEqual(handler.run_pipeline_with_retry(pipeline), {})


class LogRetentionAndWordErrorTests(unittest.TestCase):
    def test_error_log_survives_cleanup_after_popup(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            logs = root / "logs"
            logs.mkdir()
            debug_log = logs / "translation_debug.log"
            debug_log.write_text("debug output", encoding="utf-8")
            (logs / "intermediate.json").write_text("{}", encoding="utf-8")
            error = RuntimeError("Word returned no document")
            error_log = Path(handler.log_error(error, root))
            # Both the coordinator and UI can clean up after the same failure.
            with patch("translation_release.cleanup_manager.tempfile.gettempdir", return_value=folder):
                CleanupManager.cleanup_after_error(root)
                CleanupManager.cleanup_after_error(root)
            self.assertIn("Word returned no document", error_log.read_text(encoding="utf-8"))
            self.assertEqual(debug_log.read_text(encoding="utf-8"), "debug output")
            self.assertFalse((logs / "intermediate.json").exists())
            self.assertTrue(error_log.parent.samefile(debug_log.parent))

    def test_word_null_result_reports_document_path(self):
        word = Mock()
        word.Documents.Open.return_value = None
        with patch.object(word_automation, "register_word_document") as register:
            with self.assertRaisesRegex(RuntimeError, "Microsoft Word could not open") as raised:
                word_automation.open_word_document(word, "source.docx", ReadOnly=True)
            self.assertIn("source.docx", str(raised.exception))
            register.assert_not_called()

    def test_word_success_is_unchanged(self):
        word = Mock()
        document = word.Documents.Open.return_value
        with patch.object(word_automation, "register_word_document") as register:
            self.assertIs(word_automation.open_word_document(word, "source.docx", ReadOnly=True), document)
            word.Documents.Open.assert_called_once_with("source.docx", ReadOnly=True)
            register.assert_called_once_with(word, file_path="source.docx", doc=document)

    def test_word_open_exception_preserves_original_reason(self):
        word = Mock()
        error = OSError("Document unavailable")
        word.Documents.Open.side_effect = error
        with self.assertRaises(OSError) as raised:
            word_automation.open_word_document(word, "source.docx")
        self.assertIs(raised.exception, error)


@unittest.skipUnless(sys.platform == "win32", "Windows Word path recovery")
class WordPathRecoveryTests(unittest.TestCase):
    LONG_PATH = (
        r"\\files.example.test\DOC-TEAM\B_PE\B_TR\01_Bedienungsanleitungen"
        r"\EXAMPLE_COLLECTION_1\Manual_10263_GMT_3A_DE\process"
        r"\Manual_XXXXX_GMT_MM_3A_00_DE_in_Bearbeitung_Arial_DRR_Kopie_Bilder_TR"
        r"\Manual_XXXXX_GMT_MM_3A_00_DE_in_Bearbeitung_Arial_DRR_Kopie_Bilder_icon_replaced_TR.docx"
    )
    SHORT_PATH = "B:" + LONG_PATH[len(r"\\files.example.test\DOC-TEAM"):]

    def test_reported_unc_path_uses_existing_mapping_to_same_file(self):
        api = SimpleNamespace(GetLogicalDriveStrings=lambda: "B:\\\0C:\\\0",
                              GetShortPathName=Mock(side_effect=AssertionError("Not needed")))
        network = SimpleNamespace(WNetGetConnection=lambda drive: r"\\files.example.test\DOC-TEAM")
        with patch.dict(sys.modules, win32api=api, win32wnet=network), \
                patch.object(handler.os.path, "samefile", return_value=True) as samefile:
            self.assertEqual(handler._short_word_path(self.LONG_PATH), self.SHORT_PATH)
            self.assertEqual(len(self.LONG_PATH), 275)
            self.assertLess(len(self.SHORT_PATH), 260)
            samefile.assert_called_with(handler.normalize_path(self.LONG_PATH, extended=True), self.SHORT_PATH)

    def test_mapping_does_not_match_different_share_prefix(self):
        api = SimpleNamespace(GetLogicalDriveStrings=lambda: "B:\\\0",
                              GetShortPathName=Mock(side_effect=OSError("No short names")))
        network = SimpleNamespace(WNetGetConnection=lambda drive: r"\\files.example.test\DOC")
        with patch.dict(sys.modules, win32api=api, win32wnet=network), \
                patch.object(handler.os.path, "samefile") as samefile:
            self.assertIsNone(handler._short_word_path(self.LONG_PATH))
            samefile.assert_not_called()

    def test_short_filename_fallback_verifies_file_identity(self):
        alias = r"C:\SHORT~1\DOCUME~1.DOCX"
        api = SimpleNamespace(GetLogicalDriveStrings=lambda: "",
                              GetShortPathName=lambda path: alias)
        with patch.dict(sys.modules, win32api=api, win32wnet=SimpleNamespace()), \
                patch.object(handler.os.path, "samefile", return_value=True):
            self.assertEqual(handler._short_word_path(self.LONG_PATH), alias)
        with patch.dict(sys.modules, win32api=api, win32wnet=SimpleNamespace()), \
                patch.object(handler.os.path, "samefile", return_value=False):
            self.assertIsNone(handler._short_word_path(self.LONG_PATH))

    def test_null_open_retries_same_operation_and_logs_success(self):
        with tempfile.TemporaryDirectory() as folder:
            document = object()
            open_document = Mock(side_effect=[None, document])

            @handler.handle_translation_errors
            def run(output_folder):
                return handler.open_word_document_with_retry(open_document, self.LONG_PATH, ReadOnly=True)

            with patch.object(handler, "_short_word_path", return_value=self.SHORT_PATH):
                self.assertEqual(run(folder), (document, self.SHORT_PATH))
            self.assertEqual(open_document.call_count, 2)
            open_document.assert_called_with(self.SHORT_PATH, ReadOnly=True)
            log = (Path(folder) / "logs/error.log").read_text(encoding="utf-8")
            self.assertIn(self.LONG_PATH, log)
            self.assertIn(self.SHORT_PATH, log)
            self.assertIn("Word path retry succeeded", log)
            self.assertIsNone(handler._output_folder.get())

    def test_open_exception_also_retries(self):
        document = object()
        open_document = Mock(side_effect=[OSError("Word path failure"), document])
        with patch.object(handler, "_short_word_path", return_value=self.SHORT_PATH), \
                patch.object(handler, "log_error"):
            self.assertEqual(handler.open_word_document_with_retry(open_document, self.LONG_PATH),
                             (document, self.SHORT_PATH))
        self.assertEqual(open_document.call_count, 2)

    def test_failed_retry_stops_and_logs_both_errors(self):
        with tempfile.TemporaryDirectory() as folder:
            open_document = Mock(side_effect=[None, OSError("Retry failed")])

            @handler.handle_translation_errors
            def run(output_folder):
                return handler.open_word_document_with_retry(open_document, self.LONG_PATH)

            with patch.object(handler, "_short_word_path", return_value=self.SHORT_PATH):
                with self.assertRaisesRegex(RuntimeError, "Process failed"):
                    run(folder)
            self.assertEqual(open_document.call_count, 2)
            log = (Path(folder) / "logs/error.log").read_text(encoding="utf-8")
            self.assertIn("Word returned no document", log)
            self.assertIn("Retry failed", log)
            self.assertIn("Word path retry failed", log)
            self.assertIsNone(handler._output_folder.get())

    def test_no_usable_alias_does_not_retry_same_path(self):
        open_document = Mock(return_value=None)
        with patch.object(handler, "_short_word_path", return_value=None), \
                patch.object(handler, "log_error"):
            with self.assertRaisesRegex(RuntimeError, "No shorter accessible path"):
                handler.open_word_document_with_retry(open_document, self.LONG_PATH)
        open_document.assert_called_once()

    def test_recovered_document_is_registered_for_word_cleanup(self):
        word = Mock()
        document = Mock(FullName=self.SHORT_PATH)
        word.Documents.Open.side_effect = [None, document]
        entry = {"app": word, "pid": None, "documents": set()}
        with patch.dict(word_automation._owned_word_apps, {id(word): entry}, clear=True), \
                patch.object(handler, "_short_word_path", return_value=self.SHORT_PATH), \
                patch.object(handler, "log_error"):
            self.assertIs(word_automation.open_word_document(word, self.LONG_PATH), document)
            self.assertIn(word_automation._normalize_document_path(self.SHORT_PATH), entry["documents"])
            self.assertIn(word_automation._normalize_document_path(self.LONG_PATH), entry["documents"])


class ProcessReportingTests(unittest.TestCase):
    def setUp(self):
        # Load the real coordinator body with offline collaborators: no DeepL/Word calls.
        source = (ROOT / "translation_release/translation_ui_full.py").read_text(encoding="utf-8")
        tree = ast.parse(source)
        tree.body = [node for node in tree.body if isinstance(node, ast.FunctionDef)]
        self.cleanup = Mock()
        self.pipeline = SimpleNamespace(run=Mock(return_value={"final_docx": "translated.docx"}),
                                        _should_stop=lambda: False)
        self.factory = Mock(return_value=self.pipeline)
        self.factory.stages = range(7)
        self.scope = dict(Path=Path, os=handler.os, CleanupManager=self.cleanup,
                          GlossaryManager=lambda: SimpleNamespace(normalize_target_code=lambda x: x,
                                                                 normalize_source_code=lambda x: x),
                          WordWorkflow=self.factory, DocxProcessPipeline=self.factory, DocmProcessPipeline=self.factory,
                          JsonProcessPipeline=self.factory,
                          handle_translation_errors=handler.handle_translation_errors,
                          normalize_path=handler.normalize_path,
                          run_pipeline_with_retry=handler.run_pipeline_with_retry)
        exec(compile(tree, "translation_ui_full.py", "exec"), self.scope)

    def run_process(self, folder, files, **kwargs):
        return self.scope["run_translation_process"](
            "offline", "EN-GB", files, folder, "None", **kwargs)

    def test_failure_stops_batch_and_never_calls_success(self):
        for suffix in (".docx", ".docm", ".json"):
            with self.subTest(suffix=suffix), tempfile.TemporaryDirectory() as folder:
                self.factory.reset_mock()
                input_file = Path(folder) / ("source" + suffix)
                input_file.touch()
                self.pipeline.run.side_effect = ValueError("broken process")
                finish = Mock()
                with self.assertRaisesRegex(RuntimeError, "Process failed.*"):
                    self.run_process(folder, [input_file, input_file], finish_callback=finish)
                finish.assert_not_called()
                self.factory.assert_called_once()
                self.assertIn("broken process", (Path(folder) / "logs/error.log").read_text())

    def test_missing_input_is_failure(self):
        with tempfile.TemporaryDirectory() as folder:
            finish = Mock()
            with self.assertRaisesRegex(RuntimeError, "Input file not found"):
                self.run_process(folder, [Path(folder) / "missing.docx"], finish_callback=finish)
            finish.assert_not_called()
            self.factory.assert_not_called()

    def test_success_callback_only_after_completed_pipeline(self):
        with tempfile.TemporaryDirectory() as folder:
            input_file = Path(folder) / "source.docx"
            input_file.touch()
            finish = Mock()
            self.run_process(folder, [input_file], finish_callback=finish)
            finish.assert_called_once_with()

    def test_cancelled_pipeline_does_not_call_success(self):
        with tempfile.TemporaryDirectory() as folder:
            input_file = Path(folder) / "source.docx"
            input_file.touch()
            stop = threading.Event()

            def cancel():
                stop.set()
                return {}

            self.pipeline.run = cancel
            self.pipeline._should_stop = stop.is_set
            finish = Mock()
            self.run_process(folder, [input_file], stop_flag=stop, finish_callback=finish)
            finish.assert_not_called()


class PopupReportingTests(unittest.TestCase):
    def run_ui(self, error=None, cleanup_error=None):
        source = (ROOT / "translation_release/ui_launcher.py").read_text(encoding="utf-8")
        ui_class = next(node for node in ast.parse(source).body
                        if isinstance(node, ast.ClassDef) and node.name == "TranslatorUI")
        method = next(node for node in ui_class.body
                      if isinstance(node, ast.FunctionDef) and node.name == "run_translation")
        messages = Mock()
        process = Mock(side_effect=error)
        cleanup = Mock()
        cleanup.finalize_stale_process_folders.side_effect = cleanup_error

        class InlineThread:
            def __init__(self, target, daemon):
                self.target = target

            def start(self):
                try:
                    self.target()
                except Exception:
                    # Real worker exceptions end the thread; the queued error must survive.
                    pass

        scope = dict(Path=Path, queue=queue, messagebox=messages,
                     threading=SimpleNamespace(Thread=InlineThread, current_thread=lambda: object()),
                     CleanupManager=cleanup, TranslationLogger=Mock(), run_translation_process=process)
        exec(compile(ast.Module(body=[method], type_ignores=[]), "ui_launcher.py", "exec"), scope)
        app = Mock()
        app.get_selected_languages.return_value = ["EN-GB", "FR"]
        app.get_source_language_code.return_value = "DE"
        app.input_files = ["source.docx"]
        app.output_folder = "output"
        app.glossary_mode.get.return_value = "None"
        app.cleanup_var.get.return_value = False
        app.stop_event = threading.Event()
        app.progress = {}
        MethodType(scope["run_translation"], app)()
        return app, messages, process

    def test_error_popup_replaces_success_and_stops_remaining_languages(self):
        app, messages, process = self.run_ui(RuntimeError("Process failed: broken document"))
        messages.showerror.assert_called_once_with("Translation Error", "Process failed: broken document")
        app.show_done_message.assert_not_called()
        app.update_status.assert_called_with("Process failed - translation interrupted")
        process.assert_called_once()

    def test_cleanup_failure_does_not_hide_error_popup(self):
        app, messages, process = self.run_ui(RuntimeError("Original error"), OSError("Cleanup error"))
        messages.showerror.assert_called_once_with("Translation Error", "Original error")
        app.show_done_message.assert_not_called()

    def test_success_popup_is_preserved(self):
        app, messages, process = self.run_ui()
        messages.showerror.assert_not_called()
        app.show_done_message.assert_called_once_with()
        self.assertEqual(process.call_count, 2)


if __name__ == "__main__":
    unittest.main()
