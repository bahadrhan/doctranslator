#!/usr/bin/env python3
"""
Isolated test runner for Translation_Build_Ready/translation_release.

Run from the repository root:
    python Translation_Build_Ready\\test_suite\\scripts\\run_release_tests.py

The runner intentionally keeps all generated artifacts in test_suite/results
and never writes into translation_release.
"""

from __future__ import annotations

import ast
import contextlib
import importlib
import importlib.util
import inspect
import io
import json
import os
import re
import shutil
import sys
import tempfile
import time
import traceback
import types
import unittest
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Set, Tuple

try:
    import tokenize
except Exception:  # pragma: no cover - tokenize is stdlib.
    tokenize = None


SCRIPT_PATH = Path(__file__).resolve()
TEST_ROOT = SCRIPT_PATH.parents[1]
RESULTS_DIR = TEST_ROOT / "results"
BUILD_ROOT = SCRIPT_PATH.parents[2]
REPO_ROOT = BUILD_ROOT.parent
RELEASE_DIR = BUILD_ROOT / "translation_release"
REQUIREMENTS_PATH = BUILD_ROOT / "Requirements.txt"

for path in (str(BUILD_ROOT), str(RELEASE_DIR)):
    if path not in sys.path:
        sys.path.insert(0, path)

LOCAL_MODULE_NAMES = {p.stem for p in RELEASE_DIR.glob("*.py")}
LOCAL_MODULE_NAMES.add("translation_release")

REQUIREMENT_IMPORTS = {
    "python-docx": ["docx"],
    "pywin32": ["win32com"],
}

IMPORT_TO_REQUIREMENT = {
    "docx": "python-docx",
    "win32com": "pywin32",
    "win32api": "pywin32",
    "win32wnet": "pywin32",
    "win32process": "pywin32",
    "pythoncom": "pywin32",
}


def canonical_name(name: str) -> str:
    return re.sub(r"[-_.]+", "-", name).lower()


def read_source(path: Path) -> str:
    if tokenize is not None:
        with tokenize.open(str(path)) as handle:
            return handle.read()
    return path.read_text(encoding="utf-8")


def iter_python_files() -> List[Path]:
    return sorted(RELEASE_DIR.glob("*.py"), key=lambda p: p.name.lower())


def module_name_for(path: Path) -> str:
    if path.name == "__init__.py":
        return "translation_release"
    return f"translation_release.{path.stem}"


def parse_requirements() -> Dict[str, str]:
    requirements: Dict[str, str] = {}
    if not REQUIREMENTS_PATH.exists():
        return requirements
    for raw_line in REQUIREMENTS_PATH.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        match = re.match(r"([A-Za-z0-9_.-]+)", line)
        if match:
            package = match.group(1)
            requirements[canonical_name(package)] = raw_line.strip()
    return requirements


def import_names_for_requirement(req_name: str) -> List[str]:
    canonical = canonical_name(req_name)
    if canonical in REQUIREMENT_IMPORTS:
        return REQUIREMENT_IMPORTS[canonical]
    return [canonical.replace("-", "_")]


def import_root_to_requirement(root: str) -> str:
    return canonical_name(IMPORT_TO_REQUIREMENT.get(root, root))


def stdlib_module_names() -> Set[str]:
    names = set(sys.builtin_module_names)
    names.update(getattr(sys, "stdlib_module_names", set()))
    # Windows-specific stdlib modules may be absent from stdlib_module_names.
    names.update({"msvcrt", "winreg"})
    return names


def collect_static_import_roots() -> Dict[str, List[str]]:
    imports: Dict[str, List[str]] = {}
    for path in iter_python_files():
        tree = ast.parse(read_source(path), filename=str(path))
        for node in ast.walk(tree):
            root: Optional[str] = None
            if isinstance(node, ast.Import):
                for alias in node.names:
                    root = alias.name.split(".", 1)[0]
                    imports.setdefault(root, []).append(f"{path.name}:{node.lineno}")
            elif isinstance(node, ast.ImportFrom):
                if node.level:
                    continue
                if node.module:
                    root = node.module.split(".", 1)[0]
                    imports.setdefault(root, []).append(f"{path.name}:{node.lineno}")
    return imports


def collect_third_party_imports() -> Dict[str, List[str]]:
    stdlib = stdlib_module_names()
    third_party: Dict[str, List[str]] = {}
    for root, locations in collect_static_import_roots().items():
        if root in stdlib or root in LOCAL_MODULE_NAMES or root == "__future__":
            continue
        third_party[root] = locations
    return third_party


def ast_arg_names(args: ast.arguments) -> List[str]:
    names: List[str] = []
    names.extend(arg.arg for arg in args.posonlyargs)
    names.extend(arg.arg for arg in args.args)
    if args.vararg:
        names.append("*" + args.vararg.arg)
    names.extend(arg.arg for arg in args.kwonlyargs)
    if args.kwarg:
        names.append("**" + args.kwarg.arg)
    return names


def collect_api_surface() -> Dict[str, Any]:
    modules: List[Dict[str, Any]] = []
    totals = {"files": 0, "classes": 0, "functions": 0, "methods": 0}
    for path in iter_python_files():
        source = read_source(path)
        tree = ast.parse(source, filename=str(path))
        module_info: Dict[str, Any] = {
            "module": module_name_for(path),
            "file": str(path.relative_to(BUILD_ROOT)),
            "functions": [],
            "classes": [],
        }
        for node in tree.body:
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                module_info["functions"].append(
                    {
                        "name": node.name,
                        "line": node.lineno,
                        "args": ast_arg_names(node.args),
                        "async": isinstance(node, ast.AsyncFunctionDef),
                    }
                )
            elif isinstance(node, ast.ClassDef):
                methods = []
                for child in node.body:
                    if isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef)):
                        methods.append(
                            {
                                "name": child.name,
                                "line": child.lineno,
                                "args": ast_arg_names(child.args),
                                "async": isinstance(child, ast.AsyncFunctionDef),
                            }
                        )
                module_info["classes"].append(
                    {"name": node.name, "line": node.lineno, "methods": methods}
                )
        totals["files"] += 1
        totals["functions"] += len(module_info["functions"])
        totals["classes"] += len(module_info["classes"])
        totals["methods"] += sum(len(cls["methods"]) for cls in module_info["classes"])
        modules.append(module_info)
    return {"totals": totals, "modules": modules}


def require_module(module_name: str):
    try:
        return importlib.import_module(module_name)
    except Exception as exc:
        raise unittest.SkipTest(f"{module_name} could not be imported: {exc!r}") from exc


def short_list(items: Sequence[str], limit: int = 25) -> str:
    visible = list(items[:limit])
    suffix = "" if len(items) <= limit else f"\n... and {len(items) - limit} more"
    return "\n".join(visible) + suffix


class StaticReleaseTests(unittest.TestCase):
    def test_release_folder_and_requirements_exist(self):
        self.assertTrue(RELEASE_DIR.is_dir(), f"Missing release folder: {RELEASE_DIR}")
        self.assertTrue(REQUIREMENTS_PATH.is_file(), f"Missing requirements: {REQUIREMENTS_PATH}")
        self.assertGreater(len(iter_python_files()), 0, "No Python files found in release folder.")

    def test_all_python_files_parse(self):
        errors = []
        for path in iter_python_files():
            try:
                ast.parse(read_source(path), filename=str(path))
            except SyntaxError as exc:
                errors.append(f"{path.name}:{exc.lineno}: {exc.msg}")
        self.assertFalse(errors, "Python syntax errors found:\n" + short_list(errors))

    def test_requirements_are_importable(self):
        missing = []
        for req_name in sorted(parse_requirements()):
            import_names = import_names_for_requirement(req_name)
            if not any(importlib.util.find_spec(name) for name in import_names):
                missing.append(f"{req_name} ({', '.join(import_names)})")
        self.assertFalse(
            missing,
            "Installed Python environment is missing required packages:\n" + short_list(missing),
        )

    def test_third_party_imports_are_declared_in_requirements(self):
        requirements = set(parse_requirements())
        missing = []
        for root, locations in sorted(collect_third_party_imports().items()):
            required_name = import_root_to_requirement(root)
            if required_name not in requirements:
                missing.append(f"{root} -> {required_name} used at {', '.join(locations[:5])}")
        self.assertFalse(
            missing,
            "Third-party imports not declared in Requirements.txt:\n" + short_list(missing),
        )

    def test_all_release_modules_import(self):
        errors = []
        for path in iter_python_files():
            module_name = module_name_for(path)
            try:
                importlib.import_module(module_name)
            except Exception:
                errors.append(f"{module_name}\n{traceback.format_exc(limit=4)}")
        self.assertFalse(errors, "Module import failures:\n" + "\n".join(errors[:12]))

    def test_all_functions_methods_and_classes_are_visible(self):
        errors = []
        for module_info in collect_api_surface()["modules"]:
            module_name = module_info["module"]
            try:
                module = importlib.import_module(module_name)
            except Exception as exc:
                errors.append(f"{module_name}: import failed: {exc!r}")
                continue

            for fn in module_info["functions"]:
                obj = getattr(module, fn["name"], None)
                if not callable(obj):
                    errors.append(f"{module_name}.{fn['name']} is not callable")
                    continue
                try:
                    inspect.signature(obj)
                except (TypeError, ValueError) as exc:
                    errors.append(f"{module_name}.{fn['name']} has no inspectable signature: {exc}")

            for cls_info in module_info["classes"]:
                cls = getattr(module, cls_info["name"], None)
                if not isinstance(cls, type):
                    errors.append(f"{module_name}.{cls_info['name']} is not a class")
                    continue
                try:
                    inspect.signature(cls)
                except (TypeError, ValueError):
                    pass
                for method in cls_info["methods"]:
                    obj = getattr(cls, method["name"], None)
                    if not callable(obj):
                        errors.append(f"{module_name}.{cls_info['name']}.{method['name']} is not callable")
                        continue
                    try:
                        inspect.signature(obj)
                    except (TypeError, ValueError) as exc:
                        errors.append(
                            f"{module_name}.{cls_info['name']}.{method['name']} has no inspectable signature: {exc}"
                        )

        self.assertFalse(errors, "API surface problems:\n" + short_list(errors, limit=40))

    def test_api_surface_inventory_is_complete(self):
        surface = collect_api_surface()
        totals = surface["totals"]
        self.assertEqual(totals["files"], len(iter_python_files()))
        self.assertGreater(totals["functions"] + totals["methods"], 0)


class JsonBehaviorTests(unittest.TestCase):
    def test_json_extract_and_replace_round_trip(self):
        json_extract = require_module("translation_release.json_extract")
        json_replace = require_module("translation_release.json_replace")

        with tempfile.TemporaryDirectory(prefix="release_json_test_") as tmp:
            tmp_path = Path(tmp)
            source = tmp_path / "source.json"
            extracted = tmp_path / "extracted.json"
            translated = tmp_path / "translated.json"
            output = tmp_path / "output.json"

            source.write_text(
                json.dumps(
                    {
                        "title": " Hello  {{name}} ",
                        "entries": [{"label": "Line\nBreak"}, {"label": ""}],
                        "count": 3,
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            result = json_extract.extract_strings_from_json(source, extracted)
            self.assertEqual(result["count"], 2)
            paths = {item["path"] for item in result["items"]}
            self.assertEqual(paths, {"title", "entries[0].label"})
            self.assertEqual(result["items"][0]["text"], "Hello {{ name }}")

            translated.write_text(
                json.dumps(
                    {
                        "items": [
                            {"path": "title", "translation": "Hallo {{ name }}"},
                            {"path": "entries[0].label", "translation": "Zeilenumbruch"},
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            applier = json_replace.JSONTranslationApplier(source, translated, output)
            applied = applier.run()
            self.assertEqual(applied["stats"]["strings_total"], 3)
            self.assertEqual(applied["stats"]["replaced"], 2)
            self.assertEqual(applied["data"]["title"], "Hallo {{ name }}")
            self.assertEqual(applied["data"]["entries"][0]["label"], "Zeilenumbruch")
            self.assertTrue(output.exists())

    def test_json_translation_applier_accepts_simplified_paths(self):
        json_replace = require_module("translation_release.json_replace")
        applier = json_replace.JSONTranslationApplier("input.json", "trans.json")
        data = {"items": [{"label": "Keep"}]}
        out, replaced, total = applier.apply_translations(data, {"items.label": "Replace"})
        self.assertEqual(total, 1)
        self.assertEqual(replaced, 1)
        self.assertEqual(out["items"][0]["label"], "Replace")


class SafeFunctionBehaviorTests(unittest.TestCase):
    def test_character_counter_counts_json_and_docx_zip_text(self):
        module = require_module("translation_release.character_counter")

        with tempfile.TemporaryDirectory(prefix="release_counter_test_") as tmp:
            tmp_path = Path(tmp)
            json_path = tmp_path / "sample.json"
            docx_path = tmp_path / "sample.docx"

            json_path.write_text(json.dumps({"a": "abc", "b": ["de", 5, {"c": ""}]}), encoding="utf-8")
            document_xml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                "<w:body><w:p><w:r><w:t>Hello</w:t><w:t>World</w:t></w:r></w:p></w:body>"
                "</w:document>"
            )
            with zipfile.ZipFile(docx_path, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("word/document.xml", document_xml)

            counter = module.CharacterCounter([str(json_path), str(docx_path)])
            self.assertEqual(counter.count_characters_json(str(json_path)), 5)
            self.assertEqual(counter.count_characters_docx(str(docx_path)), 10)
            results, total = counter.count_all()
            self.assertEqual(total, 15)
            self.assertEqual([name for name, _ in results], ["sample.json", "sample.docx"])

    def test_translator_token_helpers_and_item_io(self):
        module = require_module("translation_release.translator")

        self.assertTrue(module.is_meaningful_text(" text "))
        self.assertFalse(module.is_meaningful_text("   "))
        self.assertTrue(module.is_bad_translation(""))
        self.assertTrue(module.is_bad_translation("broken __TOKEN_1"))
        self.assertTrue(module.is_bad_translation("translation without icon", src_had_icon=True))
        self.assertTrue(module.is_bad_translation("KENNZEICHNUNG!", original="KENNZEICHNUNG!"))
        self.assertFalse(module.should_translate(""))
        self.assertFalse(module.should_translate("12345"))
        self.assertFalse(module.should_translate("_ICON1_"))
        self.assertTrue(module.should_translate("Start _ICON1_ stop"))
        self.assertEqual(list(module.chunk_iterable([1, 2, 3, 4, 5], 2)), [[1, 2], [3, 4], [5]])

        protected = module.protect_tokens("Keep _ICON12_ here")
        self.assertIn("<keep>_ICON12_</keep>", protected)
        self.assertIn("<keep>1NAC</keep> 200-240 V", module.protect_tokens("1NAC 200-240 V"))
        self.assertIn("<keep>3AC</keep> 208-240 V", module.protect_tokens("3AC 208-240 V"))
        self.assertEqual(module.restore_tokens("A &amp; B <keep>_ICON2_</keep>"), "A & B _ICON2_")
        electrical_cases = [
            ("1NAC 200-240 V", "NAC 200-240 V", "1NAC 200-240 V"),
            ("3NAC 380-415 V", "NAC 380-415 V", "3NAC 380-415 V"),
            ("3AC 200-240 V", "AC 200-240 V", "3AC 200-240 V"),
            ("1PH 208-240 V", "PH 208-240 V", "1PH 208-240 V"),
            ("bei 230 V", "at 230 V", "at 230 V"),
        ]
        for original, translated, expected in electrical_cases:
            self.assertEqual(module.restore_electrical_supply_prefixes(original, translated), expected)

        with tempfile.TemporaryDirectory(prefix="release_translator_test_") as tmp:
            list_path = Path(tmp) / "items.json"
            wrapped_path = Path(tmp) / "wrapped.json"
            dumped_path = Path(tmp) / "dumped.json"
            list_path.write_text(json.dumps([{"text": "A"}]), encoding="utf-8")
            wrapped_path.write_text(json.dumps({"source": "x", "items": [{"text": "B"}]}), encoding="utf-8")
            items, wrapper = module.DeepLTranslator._load_items(str(list_path))
            self.assertEqual(items, [{"text": "A"}])
            self.assertIsNone(wrapper)
            items, wrapper = module.DeepLTranslator._load_items(str(wrapped_path))
            self.assertEqual(wrapper, {"source": "x"})
            module.DeepLTranslator._dump_items(str(dumped_path), items, wrapper)
            dumped = json.loads(dumped_path.read_text(encoding="utf-8"))
            self.assertEqual(dumped["count"], 1)
            self.assertEqual(dumped["items"], [{"text": "B"}])

        repair_items = [
            {"original": "KENNZEICHNUNG!", "translation": "KENNZEICHNUNG!"},
            {
                "original": 'KENNZEICHNUNG!"Anschluss Potentialausgleich!"',
                "translation": 'OZNAKOWANIE!"Polaczenie wyrownawcze!"',
            },
        ]
        self.assertEqual(module.DeepLTranslator._repair_segment_translations(repair_items), 1)
        self.assertEqual(repair_items[0]["translation"], "OZNAKOWANIE!")

    def test_docx_and_docm_extraction_helpers(self):
        for module_name in ("translation_release.docx_extract_all_3", "translation_release.docm_extract_all_3"):
            module = require_module(module_name)
            with self.subTest(module=module_name):
                self.assertEqual(module.clean_control_chars("a\0b\nc"), "abc")
                self.assertEqual(module.remove_leading_numbers("123Pump"), "Pump")
                self.assertEqual(module.remove_leading_numbers("1NAC 200-240 V"), "1NAC 200-240 V")
                self.assertEqual(module.remove_leading_numbers("3NAC 380-415 V"), "3NAC 380-415 V")
                self.assertEqual(module.remove_leading_numbers("3AC 208-240 V"), "3AC 208-240 V")
                self.assertEqual(module.remove_leading_numbers("1PH 208-240 V"), "1PH 208-240 V")
                self.assertEqual(module.remove_word_trailing_digits("Pump12"), "Pump")
                self.assertTrue(module.is_meaningful("Pump"))
                self.assertFalse(module.is_meaningful("/"))
                self.assertEqual(module.extract_sizes_from_text("sizes 4-6 and 12"), ["4-6", "12"])
                self.assertEqual(module.normalize_for_match(" A : B , C - D . E "), "a:b,c-d.e")
                self.assertEqual(module.strip_icon_tokens("Hello _ICON12_"), "hello")
                self.assertFalse(module.has_meaningful_text("_ICON12_ /"))

    def test_email_url_duplicate_removal_and_logging(self):
        for module_name in ("translation_release.docx_emailurlcheck_6", "translation_release.docm_emailurlcheck_6"):
            module = require_module(module_name)
            with self.subTest(module=module_name):
                text = "Contact a@example.com a@example.com or www.example.com www.example.com"
                cleaned, removed = module.remove_duplicated_patterns(text)
                self.assertEqual(cleaned.count("a@example.com"), 1)
                self.assertEqual(cleaned.count("www.example.com"), 1)
                self.assertGreaterEqual(len(removed), 2)

                with tempfile.TemporaryDirectory(prefix="release_log_test_") as tmp:
                    log_path = Path(tmp) / "removed.log"
                    module.log_removed(str(log_path), "ctx", text, cleaned, removed)
                    log_text = log_path.read_text(encoding="utf-8")
                    self.assertIn("ctx:", log_text)
                    self.assertIn("Removed duplicated:", log_text)

    def test_word_com_modules_include_cleanup_calls(self):
        word_dispatch_signatures = [
            'create_word_application(',
            'DispatchEx("Word.Application")',
            "DispatchEx('Word.Application')",
            'Dispatch("Word.Application")',
            "Dispatch('Word.Application')",
            'win32com.client.Dispatch("Word.Application")',
            "win32com.client.Dispatch('Word.Application')",
            "win32.Dispatch('Word.Application')",
            "client.Dispatch('Word.Application')",
        ]
        word_files = []
        for path in iter_python_files():
            source = read_source(path)
            if any(signature in source for signature in word_dispatch_signatures):
                word_files.append(path.name)
                self.assertIn(
                    "quit_word_application(" if path.name != "word_automation.py" else "Quit()",
                    source,
                    f"Word automation file {path.name} should include Quit() to terminate the Word process.",
                )
                self.assertTrue(
                    "Close(" in source or "close_owned_document_if_open(" in source,
                    f"Word automation file {path.name} should include Close() to release opened documents.",
                )
        self.assertTrue(word_files, "No Word automation modules were detected in translation_release.")

    def test_no_unsafe_dynamic_code_or_shell_injection_patterns(self):
        forbidden_builtin_calls = {"eval", "exec", "compile"}
        forbidden_module_calls = {
            ("pickle", "load"),
            ("pickle", "loads"),
            ("yaml", "load"),
            ("os", "system"),
            ("subprocess", "Popen"),
        }
        violations = []
        for path in iter_python_files():
            source = read_source(path)
            tree = ast.parse(source, filename=str(path))
            for node in ast.walk(tree):
                if not isinstance(node, ast.Call):
                    continue

                func = node.func
                if isinstance(func, ast.Name) and func.id in forbidden_builtin_calls:
                    violations.append(f"{path.name}: {func.id}()")
                elif isinstance(func, ast.Attribute) and isinstance(func.value, ast.Name):
                    call_key = (func.value.id, func.attr)
                    if call_key in forbidden_module_calls:
                        violations.append(f"{path.name}: {func.value.id}.{func.attr}()")

                for keyword in node.keywords:
                    if (
                        keyword.arg == "shell"
                        and isinstance(keyword.value, ast.Constant)
                        and keyword.value.value is True
                    ):
                        violations.append(f"{path.name}: shell=True")
        self.assertFalse(
            violations,
            "Unsafe dynamic code execution or shell patterns found in release code:\n" + "\n".join(violations),
        )

    def test_filter_modules_remove_replaced_and_residual_entries(self):
        cases = [
            ("translation_release.filter_all", "FilterAllExtracted", True),
            ("translation_release.docx_filter", "DocxFilterAllExtracted", False),
        ]
        for module_name, class_name, needs_replacements_file in cases:
            module = require_module(module_name)
            cls = getattr(module, class_name)
            with self.subTest(module=module_name), tempfile.TemporaryDirectory(prefix="release_filter_test_") as tmp:
                tmp_path = Path(tmp)
                replacements = tmp_path / "replacements.json"
                all_extracted = tmp_path / "all.json"
                filtered = tmp_path / "filtered.json"
                removed = tmp_path / "removed.json"

                if needs_replacements_file or module_name.endswith("docx_filter"):
                    replacements.write_text(
                        json.dumps([{"translation": "Already translated text"}]),
                        encoding="utf-8",
                    )
                all_extracted.write_text(
                    json.dumps(
                        [
                            {"original": "Already translated text"},
                            {"original": "Keep this"},
                            {"original": "(/)"},
                        ]
                    ),
                    encoding="utf-8",
                )

                runner = cls(
                    str(replacements),
                    str(all_extracted),
                    str(filtered),
                    str(removed),
                    similarity_threshold=0.95,
                )
                with contextlib.redirect_stdout(io.StringIO()):
                    runner.run()

                filtered_items = json.loads(filtered.read_text(encoding="utf-8"))
                removed_items = json.loads(removed.read_text(encoding="utf-8"))
                self.assertEqual(filtered_items, [{"original": "Keep this"}])
                self.assertEqual(len(removed_items), 2)
                self.assertEqual(cls.normalize("Pump_ICON1_ 123!"), "pump num")

    def test_cleanup_manager_archives_and_deletes_artifacts(self):
        module = require_module("translation_release.cleanup_manager")

        with tempfile.TemporaryDirectory(prefix="release_cleanup_archive_") as tmp:
            base = Path(tmp)
            artifact = base / "artifact.json"
            logs = base / "logs"
            artifact.write_text("{}", encoding="utf-8")
            logs.mkdir()
            (logs / "run.log").write_text("log", encoding="utf-8")

            result = module.CleanupManager(enabled=False, base_dir=base).handle_artifacts([artifact])
            self.assertEqual(result["action"], "archived")
            self.assertTrue((base / "archive" / "artifact.json").exists())
            self.assertTrue((base / "archive" / "logs" / "run.log").exists())

        with tempfile.TemporaryDirectory(prefix="release_cleanup_delete_") as tmp:
            base = Path(tmp)
            artifact = base / "artifact.json"
            logs = base / "logs"
            artifact.write_text("{}", encoding="utf-8")
            logs.mkdir()
            (logs / "run.log").write_text("log", encoding="utf-8")

            result = module.CleanupManager(enabled=True, base_dir=base).handle_artifacts([artifact])
            self.assertEqual(result["action"], "deleted")
            self.assertFalse(artifact.exists())
            self.assertFalse(logs.exists())

    def test_file_path_relinker_patches_supported_language_markers(self):
        module = require_module("translation_release.file_path_update")
        relinker = module.DocmRelinker("dummy.docm", "FR")
        original = r"C:\\assets\\_DE\\file [DE] %5bEN%5d \\EN\\manual"
        patched, count, samples = relinker._patch_rels_text(original)
        self.assertGreaterEqual(count, 4)
        self.assertIn(r"_FR\\", patched)
        self.assertIn("[FR]", patched)
        self.assertIn("%5bFR%5d", patched)
        self.assertIn(r"\\FR\\", patched)
        self.assertGreaterEqual(len(samples), 4)

    def test_api_key_provider_reads_configured_file_and_handles_missing_file(self):
        module = require_module("translation_release.api_key_provider")
        provider = module.APIKeyProvider
        from unittest.mock import patch
        import os
        with tempfile.TemporaryDirectory(prefix="release_key_test_") as tmp, patch.dict(os.environ):
            os.environ.pop("DEEPL_API_KEY", None)
            os.environ.pop("DEEPL_API_KEY_FILE", None)
            key_path = Path(tmp) / "api_key_deepl.txt"
            config = Path(tmp) / "config.txt"
            with patch.object(provider, "_local_path", str(key_path)), patch.object(
                provider, "_default_key_file", config
            ):
                self.assertIsNone(provider.get_key())
                key_path.write_text("secret-key\n", encoding="utf-8")
                self.assertEqual(provider.get_key(), "secret-key")
                config.write_text("config-key", encoding="utf-8")
                self.assertEqual(provider.get_key(), "config-key")
                os.environ["DEEPL_API_KEY_FILE"] = str(key_path)
                self.assertEqual(provider.get_key(), "secret-key")
                os.environ["DEEPL_API_KEY"] = "env-key"
                self.assertEqual(provider.get_key(), "env-key")

    def test_logger_writer_forwards_non_empty_lines_only(self):
        module = require_module("translation_release.TranslationLogger")
        messages: List[str] = []
        writer = module.LoggerWriter(messages.append)
        writer.write("  hello  ")
        writer.write("   ")
        writer.flush()
        self.assertEqual(messages, ["hello"])

    def test_version_metadata_exists(self):
        module = require_module("translation_release._version")
        self.assertTrue(getattr(module, "__version__", ""))
        self.assertTrue(hasattr(module, "__build_msg__"))


class PipelineAndGlossaryHelperTests(unittest.TestCase):
    def test_language_normalizers_match_pipeline_rules(self):
        json_process = require_module("translation_release.json_process")
        docx_process = require_module("translation_release.docx_process")
        docm_process = require_module("translation_release.docm_process")

        self.assertEqual(json_process.JsonProcessPipeline._normalize_source_lang("EN-US"), "EN")
        self.assertEqual(json_process.JsonProcessPipeline._normalize_target_lang("EN"), "EN-GB")
        self.assertEqual(docx_process.DocxProcessPipeline._normalize_source_lang("EN-GB"), "EN")
        self.assertEqual(docx_process.DocxProcessPipeline._normalize_target_lang("EN"), "EN")
        self.assertEqual(docm_process.DocmProcessPipeline._normalize_source_lang("PT-BR"), "PT")
        self.assertEqual(docm_process.DocmProcessPipeline._normalize_target_lang("EN"), "EN-GB")

    def test_pipeline_move_and_first_existing_helpers(self):
        json_process = require_module("translation_release.json_process")
        docx_process = require_module("translation_release.docx_process")

        with tempfile.TemporaryDirectory(prefix="release_pipeline_helpers_") as tmp:
            tmp_path = Path(tmp)
            src = tmp_path / "src.txt"
            dst = tmp_path / "nested" / "dst.txt"
            src.write_text("data", encoding="utf-8")
            json_process.JsonProcessPipeline._move_with_overwrite(src, dst)
            self.assertFalse(src.exists())
            self.assertEqual(dst.read_text(encoding="utf-8"), "data")
            self.assertEqual(docx_process.DocxProcessPipeline._first_existing(src, dst), dst)

    def test_glossary_language_helpers_and_fixed_id(self):
        module = require_module("translation_release.glossary_manager")
        gm = module.GlossaryManager()
        self.assertEqual(gm.normalize_base("English"), "EN-GB")
        self.assertEqual(gm.normalize_source_code("English (US)"), "EN")
        self.assertEqual(gm.normalize_target_code("EN"), "EN-GB")
        self.assertEqual(
            gm.resolve_glossary_id(
                glossary_excel=None,
                source_lang="DE",
                target_lang="EN",
                output_dir=".",
                fixed_glossary_id="fixed-id",
            ),
            "fixed-id",
        )

    def test_docm_standalone_language_helpers(self):
        module = require_module("translation_release.test_docm")
        lang_map = module.get_lang_map()
        self.assertEqual(module.normalize_source_code("English (US)", lang_map), "EN")
        self.assertEqual(module.normalize_target_code("EN", lang_map), "EN-GB")
        self.assertEqual(module.normalize_base("PT", lang_map), "PT-PT")


class DocxXmlHelperTests(unittest.TestCase):
    def test_docx_icon_extractor_normalize_and_xml_helpers(self):
        module = require_module("translation_release.docx_extract_icon_1")
        etree = require_module("lxml.etree")

        extractor = module.DocxIconExtractor("sample.docx", "out.json")
        self.assertEqual(extractor.normalize(" Hello, _ICON1_ & Text! "), "hello _icon1_ & text")

        image_run = etree.fromstring(
            b'<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            b'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            b"<w:drawing><a:blip/></w:drawing></w:r>"
        )
        textbox_run = etree.fromstring(
            b'<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            b"<w:drawing><w:txbxContent/></w:drawing></w:r>"
        )
        self.assertTrue(module._run_has_real_image(image_run))
        self.assertFalse(module._run_has_real_image(textbox_run))
        self.assertTrue(module._run_is_textbox_anchor(textbox_run))

    def test_header_footer_contexts_are_paragraph_specific(self):
        extractor_module = require_module("translation_release.docx_extract_all_3")
        replacer_module = require_module("translation_release.docx_replace_all_5")

        class FakeParagraph:
            def __init__(self, text: str):
                self.text = text

        class FakeCell:
            def __init__(self, paragraphs, tables=None):
                self.paragraphs = paragraphs
                self.tables = tables or []

        class FakeRow:
            def __init__(self, cells):
                self.cells = cells

        class FakeTable:
            def __init__(self, rows):
                self.rows = rows

        class FakePart:
            def __init__(self, paragraphs=None, tables=None):
                self.paragraphs = paragraphs or []
                self.tables = tables or []

        part = FakePart(
            paragraphs=[FakeParagraph("Chapter One"), FakeParagraph("Book Title")],
            tables=[FakeTable([FakeRow([FakeCell([FakeParagraph("Cell Header")])])])],
        )

        extractor = extractor_module.DocxExtractorClean("sample.docx", "out.json")
        extractor._extract_from_header_footer_part(part, "header0.even_page")
        extracted_contexts = [entry["context"] for entry in extractor.extracted]
        self.assertEqual(
            extracted_contexts,
            [
                "header0.even_page.paragraph1",
                "header0.even_page.paragraph2",
                "header0.even_page.table0_row0_cell0.paragraph1",
            ],
        )

        replacer = replacer_module.DocxTranslator("input.docx", "translations.json", "out.docx")
        replacement_contexts = [
            context for context, _ in replacer._iter_header_footer_paragraphs(part, "header0.even_page")
        ]
        self.assertEqual(replacement_contexts, extracted_contexts)
        self.assertEqual(
            list(replacer._iter_context_candidates("header0.even_page.paragraph2")),
            ["header0.even_page.paragraph2", "header0.even_page"],
        )

    def test_replacer_and_caption_pure_helpers(self):
        with tempfile.TemporaryDirectory(prefix="release_replacer_helpers_") as tmp:
            tmp_path = Path(tmp)
            translation_json = tmp_path / "translations.json"
            translation_json.write_text(
                json.dumps([{"normalized": "hello _icon_", "translation": "Hallo _ICON_"}]),
                encoding="utf-8",
            )

            docx_icon = require_module("translation_release.docx_replace_icon_2")
            icon_replacer = docx_icon.DocxIconReplacer("input.docx", str(translation_json), "out.docx")
            self.assertEqual(icon_replacer._normalize(" Hello, _ICON_! "), "hello _icon_")

            docx_replace = require_module("translation_release.docx_replace_all_5")
            all_replacer = docx_replace.DocxTranslator("input.docx", str(translation_json), "out.docx")
            self.assertEqual(all_replacer._make_key("1. Pump12"), "pump12")
            self.assertEqual(all_replacer._apply_bullet_number_prefix("2. Pump", "Pumpe"), "2. Pumpe")

            segment_json = tmp_path / "segment_translations.json"
            segment_json.write_text(
                json.dumps([
                    {
                        "original": "KENNZEICHNUNG!",
                        "translation": "KENNZEICHNUNG!",
                    },
                    {
                        "original": 'KENNZEICHNUNG! "Potential equalization connection!"',
                        "translation": 'MARKING! "Potential bonding!"',
                    },
                    {
                        "original": "HABEN SIE FRAGEN? WIR VON EXAMPLE HELFEN IHNEN BEI ALLEN FRAGEN RUND UM UNSERE PRODUKTE GERNE WEITER",
                        "translation": "ANY QUESTIONS? WE AT EXAMPLE WILL GLADLY HELP YOU WITH ALL QUESTIONS ABOUT OUR PRODUCTS",
                    },
                ]),
                encoding="utf-8",
            )
            segment_replacer = docx_replace.DocxTranslator("input.docx", str(segment_json), "out.docx")
            segment_replacer._load_translation_map()
            self.assertEqual(segment_replacer._translate_text("KENNZEICHNUNG!"), "MARKING!")
            self.assertEqual(
                segment_replacer._translate_text(
                    "WIR VON EXAMPLE HELFEN IHNEN BEI ALLEN FRAGEN RUND UM UNSERE PRODUKTE GERNE WEITER"
                ),
                "WE AT EXAMPLE WILL GLADLY HELP YOU WITH ALL QUESTIONS ABOUT OUR PRODUCTS",
            )

            etree = require_module("lxml.etree")
            p_node = etree.fromstring(
                b'<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                b"<w:r><w:t>KENN</w:t></w:r><w:r><w:t>ZEICHNUNG!</w:t></w:r>"
                b"</w:p>"
            )
            self.assertTrue(
                segment_replacer._replace_in_paragraph_like_node(
                    p_node,
                    "word/document.xml",
                    "xml",
                    1,
                    1,
                )
            )
            self.assertEqual("".join(segment_replacer._texts_localname(p_node, "t")), "MARKING!")

            docm_replace = require_module("translation_release.docm_replace_all_5")
            docm_replacer = docm_replace.DocmTranslator("input.docm", str(segment_json), "out.docm")
            docm_replacer._load_translation_map()
            self.assertEqual(docm_replacer._translate_text_direct_only("KENNZEICHNUNG!"), "MARKING!")

            caption_json = tmp_path / "captions.json"
            caption_json.write_text(
                json.dumps([{"normalized": "abb.1:test", "translation": "Fig. 1: Test"}]),
                encoding="utf-8",
            )
            caption_module = require_module("translation_release.docx_caption_4")
            caption = caption_module.DocxCleanCaptionReplacer("input.docx", str(caption_json))
            self.assertEqual(caption._normalize_text(" Abb. 1:  Test "), "abb.1:test")
            self.assertEqual(caption._postprocess_spacing(" Fig.   1:  Test "), "Fig. 1: Test")


class RecordingTextResult(unittest.TextTestResult):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.records: List[Dict[str, Any]] = []
        self._started_at: Dict[str, float] = {}

    def startTest(self, test):
        self._started_at[test.id()] = time.perf_counter()
        super().startTest(test)

    def _elapsed(self, test) -> float:
        started = self._started_at.pop(test.id(), None)
        if started is None:
            return 0.0
        return round(time.perf_counter() - started, 6)

    def _record(self, test, status: str, details: str = ""):
        self.records.append(
            {
                "id": test.id(),
                "status": status,
                "elapsed_seconds": self._elapsed(test),
                "details": details,
            }
        )

    def addSuccess(self, test):
        super().addSuccess(test)
        self._record(test, "passed")

    def addFailure(self, test, err):
        super().addFailure(test, err)
        self._record(test, "failed", self._exc_info_to_string(err, test))

    def addError(self, test, err):
        super().addError(test, err)
        self._record(test, "error", self._exc_info_to_string(err, test))

    def addSkip(self, test, reason):
        super().addSkip(test, reason)
        self._record(test, "skipped", reason)


class RecordingTextRunner(unittest.TextTestRunner):
    resultclass = RecordingTextResult


def write_results(result: RecordingTextResult, text_output: str) -> Tuple[Path, Path, Path]:
    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    api_surface = collect_api_surface()
    third_party_imports = collect_third_party_imports()
    status_counts: Dict[str, int] = {}
    for record in result.records:
        status_counts[record["status"]] = status_counts.get(record["status"], 0) + 1

    payload = {
        "created_at": datetime.now(timezone.utc).isoformat(),
        "python": sys.version,
        "repo_root": str(REPO_ROOT),
        "build_root": str(BUILD_ROOT),
        "release_dir": str(RELEASE_DIR),
        "requirements": parse_requirements(),
        "third_party_imports": third_party_imports,
        "api_surface": api_surface,
        "summary": {
            "tests_run": result.testsRun,
            "successful": result.wasSuccessful(),
            "failures": len(result.failures),
            "errors": len(result.errors),
            "skipped": len(result.skipped),
            "status_counts": status_counts,
        },
        "tests": result.records,
    }

    json_path = RESULTS_DIR / "latest_results.json"
    txt_path = RESULTS_DIR / "latest_results.txt"
    api_path = RESULTS_DIR / "api_surface.json"
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    txt_path.write_text(text_output, encoding="utf-8")
    api_path.write_text(json.dumps(api_surface, ensure_ascii=False, indent=2), encoding="utf-8")
    return json_path, txt_path, api_path


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    stream = io.StringIO()
    suite = unittest.defaultTestLoader.loadTestsFromModule(sys.modules[__name__])
    runner = RecordingTextRunner(stream=stream, verbosity=2)
    result = runner.run(suite)
    text_output = stream.getvalue()
    json_path, txt_path, api_path = write_results(result, text_output)

    print(text_output)
    print(f"JSON results: {json_path}")
    print(f"Text results: {txt_path}")
    print(f"API surface:  {api_path}")
    return 0 if result.wasSuccessful() else 1


if __name__ == "__main__":
    raise SystemExit(main())
