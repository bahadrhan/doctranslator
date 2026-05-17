#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
docx_process.py

Encapsulated DOCX translation pipeline as a class:
- Handles icon-extraction, DeepL translation, icon and text replacement,
  captioning, filtering, deduplication, and archiving.
- All paths, helpers, and pipeline logic are methods or attributes.
"""

from pathlib import Path
from typing import Optional, Dict
import shutil
import time
try:
    from .docx_extract_icon_1 import DocxIconExtractor
    from .docx_replace_icon_2 import DocxIconReplacer
    from .docx_extract_all_3 import DocxExtractorClean
    from .docx_filter import DocxFilterAllExtracted
    from .docx_caption_4 import DocxCleanCaptionReplacer
    from .docx_replace_all_5 import DocxTranslator
    from .docx_emailurlcheck_6 import process_docx_inplace

    from .translator import DeepLTranslator
    from .api_key_provider import APIKeyProvider
    from .cleanup_manager import CleanupManager
    from .file_path_update import DocmRelinker
except ImportError:
    from docx_extract_icon_1 import DocxIconExtractor
    from docx_replace_icon_2 import DocxIconReplacer
    from docx_extract_all_3 import DocxExtractorClean
    from docx_filter import DocxFilterAllExtracted
    from docx_caption_4 import DocxCleanCaptionReplacer
    from docx_replace_all_5 import DocxTranslator
    from docx_emailurlcheck_6 import process_docx_inplace

    from translator import DeepLTranslator
    from api_key_provider import APIKeyProvider
    from cleanup_manager import CleanupManager
    from file_path_update import DocmRelinker
from typing import Optional, Dict, Callable

class DocxProcessPipeline:
    def __init__(
        self,
        input_docx: str,
        source_lang: str,
        target_lang: str,
        glossary_id: Optional[str] = None,
        skip_existing: bool = True,
        verbose: bool = True,
        output_dir: Optional[str] = None,
        progress_hook: Optional[Callable[[str], None]] = None,
        cleanup_enabled: bool = False,
        stop_flag=None,
    ):
        self.input_docx = Path(input_docx).resolve()
        if self.input_docx.suffix.lower() != ".docx":
            raise ValueError("This process is DOCX-only.")
        self.source_lang = source_lang
        self.target_lang = target_lang
        self.glossary_id = glossary_id
        self.skip_existing = skip_existing
        self.verbose = verbose

        self.base = self.input_docx.with_suffix("")
        self.source_dir = self.base.parent
        self.output_dir = Path(output_dir).resolve() if output_dir else self.source_dir
        self.process_name = f"{self.base.name}_{self.target_lang}"
        self.process_dir = self.output_dir / "process" / self.process_name
        self.parent_dir = self.process_dir
        self.archive_dir = self.output_dir / "archive" / self.process_name
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.parent_dir.mkdir(parents=True, exist_ok=True)

        self._init_paths()

        # Cleanup toggle: if True, intermediate artifacts will be deleted after run.
        self.cleanup_enabled = bool(cleanup_enabled)

        # Stop flag for graceful pipeline interruption
        self.stop_flag = stop_flag

        self.api_key = APIKeyProvider.get_key()
        if not self.api_key:
            raise RuntimeError("No DeepL API key found via APIKeyProvider.")

        # Normalize languages for glossary compatibility
        # replace these two lines in __init__
        norm_source = self._normalize_source_lang(self.source_lang)
        norm_target = self._normalize_target_lang(self.target_lang)


        self.translator = DeepLTranslator(
            self.api_key, norm_source, norm_target, self.glossary_id
        )
        self._progress_hook = progress_hook or (lambda _label: None)

    def _notify(self, label: str): 
        try:
            self._progress_hook(label)
        except Exception:

            pass

    def _should_stop(self) -> bool:
        """Check if stop flag has been set."""
        if self.stop_flag:
            if hasattr(self.stop_flag, 'is_set'):
                return self.stop_flag.is_set()
            else:
                return bool(self.stop_flag)
        return False

    def _init_paths(self):
        base, parent, archive, t = self.base, self.parent_dir, self.archive_dir, self.target_lang
        output_stem = self._translated_output_stem(base.name, self.source_lang, t)
        self.icon_extracted_json    = parent / f"{base.name}_icon_extracted.json"
        self.icon_translated_json   = parent / f"{base.name}_icon_translated_{t}.json"
        self.docx_icons_replaced    = parent / f"{base.name}_icon_replaced_{t}.docx"
        self.replacements_log_json  = parent / "replacements_log.json"
        self.all_extracted_json     = parent / f"{base.name}_all_extracted.json"
        self.reduction_log          = parent / f"{base.name}_reduction_log.json"
        self.filtered_json          = parent / f"{base.name}_all_extracted_filtered.json"
        self.removed_log            = parent / f"{base.name}_all_extracted_removed_log.json"
        self.all_translated_json    = parent / f"{base.name}_all_translated_{t}.json"
        self.docx_captions_replaced = parent / f"{base.name}_captions_replaced_{t}.docx"
        self.final_docx             = self.output_dir / f"{output_stem}.docx"
        self.logs_dir               = parent / "logs"
        self.email_logfile          = self.logs_dir / "removed_emails.log"

        # Archive equivalents
        def _a(p): return archive / p.name
        self.icon_extracted_json_a    = _a(self.icon_extracted_json)
        self.icon_translated_json_a   = _a(self.icon_translated_json)
        self.docx_icons_replaced_a    = _a(self.docx_icons_replaced)
        self.replacements_log_json_a  = _a(self.replacements_log_json)
        self.all_extracted_json_a     = _a(self.all_extracted_json)
        self.reduction_log_a          = _a(self.reduction_log)
        self.filtered_json_a          = _a(self.filtered_json)
        self.removed_log_a            = _a(self.removed_log)
        self.all_translated_json_a    = _a(self.all_translated_json)
        self.docx_captions_replaced_a = _a(self.docx_captions_replaced)
        self.logs_dir_a               = archive / "logs"
        self.email_logfile_a          = self.logs_dir_a / "removed_emails.log"

    @staticmethod
    def _normalize_source_lang(code: str) -> str:
        if not code:
            return code
        u = code.upper()
        # Collapse any English variant to EN for SOURCE language
        if u in ("EN", "EN-GB", "EN-US"):
            return "EN"
        mapping = {
            "PT-PT": "PT",
            "PT-BR": "PT",
            "ES-419": "ES",
            "ZH-HANS": "ZH",
            "ZH-HANT": "ZH",
        }
        return mapping.get(u, u)

    @staticmethod
    def _normalize_target_lang(code: str) -> str:
        if not code:
            return code
        u = code.upper()
        # Preserve explicit English variants for TARGET language
        if u in ("EN-GB", "EN-US"):
            return u
        # Do NOT auto-convert EN → EN-GB; keep exactly what was selected
        return u

    @classmethod
    def _translated_output_stem(cls, base_name: str, source_lang: str, target_lang: str) -> str:
        target = str(target_lang or "").strip()
        if not target:
            return base_name

        candidates = set()
        for code in (source_lang, cls._normalize_source_lang(source_lang)):
            if code:
                candidates.add(str(code).strip().upper().replace("_", "-"))

        base_upper = base_name.upper()
        for source in sorted(candidates, key=len, reverse=True):
            suffix = f"_{source}"
            if base_upper.endswith(suffix):
                return f"{base_name[:-len(suffix)]}_{target}"

        return f"{base_name}_{target}"

    @staticmethod
    def _move_with_overwrite(src: Path, dst: Path, retries=3, delay=0.5):
        """Move src → dst safely, retrying if Windows file locks are in place."""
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

    @staticmethod
    def _first_existing(*candidates: Path) -> Optional[Path]:
        for p in candidates:
            if p and p.exists():
                return p
        return None

    def run(self) -> Dict[str, str]:
        # --- Step 1: Icon extraction ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before icon extraction")
            return {}
        
        self._notify("Extracting icons")
        existing_icon_extract = self._first_existing(self.icon_extracted_json, self.icon_extracted_json_a)
        if existing_icon_extract and self.skip_existing:
            if self.verbose: print(f"✓ Skipping icon extraction (found at {existing_icon_extract})")
        else:
            if self.verbose: print("… Extracting icons")
            DocxIconExtractor(str(self.input_docx), str(self.icon_extracted_json)).run()
            existing_icon_extract = self.icon_extracted_json
            if self.verbose: print(f"✓ Icon extraction done → {existing_icon_extract}")

        # --- Step 2: Translate icons ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before icon translation")
            return {}
        
        self._notify("Translating icons")
        existing_icon_trans = self._first_existing(self.icon_translated_json, self.icon_translated_json_a)
        if existing_icon_trans and self.skip_existing:
            if self.verbose: print(f"✓ Skipping icon translation (found at {existing_icon_trans})")
        else:
            if self.verbose: print(f"… Translating icons ({self.source_lang} → {self.target_lang})")
            self.translator.translate_json(str(existing_icon_extract), str(self.icon_translated_json), skip_existing=True)
            existing_icon_trans = self.icon_translated_json
            if self.verbose: print(f"✓ Icon translation done → {existing_icon_trans}")

        # --- Step 3: Replace icons in DOCX ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before icon replacement")
            return {}
        
        self._notify("Replacing icons")
        existing_icons_docx = self._first_existing(self.docx_icons_replaced, self.docx_icons_replaced_a)
        if existing_icons_docx and self.skip_existing:
            if self.verbose: print(f"✓ Skipping icon replacement (found at {existing_icons_docx})")
        else:
            if self.verbose: print("… Replacing icons in DOCX")
            replacer = DocxIconReplacer(
                docx_path=str(self.input_docx),
                translated_json=str(existing_icon_trans),
                output_docx=str(self.docx_icons_replaced),
                min_score=85
            )
            replacer.run()
            existing_icons_docx = self.docx_icons_replaced
            if self.verbose: print(f"✓ Icon replacement done → {existing_icons_docx}")

        # Replacements log (may be in archive)
        existing_repl_log = self._first_existing(self.replacements_log_json, self.replacements_log_json_a)

        # --- Step 4: Extract all remaining text ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before text extraction")
            return {}
        
        self._notify("Extracting text")
        existing_all_extract = self._first_existing(self.all_extracted_json, self.all_extracted_json_a)
        if existing_all_extract and self.skip_existing:
            if self.verbose: print(f"✓ Skipping full extraction (found at {existing_all_extract})")
        else:
            if self.verbose: print("… Extracting all remaining text")
            extractor = DocxExtractorClean(str(existing_icons_docx), str(self.all_extracted_json))
            extractor.extract()
            extractor.save_json()
            existing_all_extract = self.all_extracted_json

            if self.verbose: print("… Reducing extraction by icon tokens")
            extractor.reduce_by_icon_tokenized(str(existing_icon_extract))
            extractor.save_json()
            extractor.save_removal_log(str(self.reduction_log))
            if self.verbose:
                print(f"✓ Full extraction written → {existing_all_extract}")
                print(f"✓ Reduction log written → {self.reduction_log}")

        # --- Step 5: Filter text before translation ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before text filtering")
            return {}
        
        self._notify("Filtering text")
        existing_filtered = self._first_existing(self.filtered_json, self.filtered_json_a)
        if existing_filtered and self.skip_existing:
            if self.verbose: print(f"✓ Skipping filtering (found at {existing_filtered})")
        else:
            if self.verbose: print("… Filtering extracted text")
            ref_for_filter = existing_repl_log if existing_repl_log else existing_icon_trans
            filter_all = DocxFilterAllExtracted(
                replacements_log_path=str(ref_for_filter),
                all_extracted_path=str(existing_all_extract),
                output_json_path=str(self.filtered_json),
                removed_log_path=str(self.removed_log),
                similarity_threshold=0.75,
            )
            filter_all.run()
            existing_filtered = self.filtered_json

        # --- Step 6: Translate filtered text ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before text translation")
            return {}
        
        self._notify("Translating text")
        existing_all_trans = self._first_existing(self.all_translated_json, self.all_translated_json_a)
        if existing_all_trans and self.skip_existing:
            if self.verbose: print(f"✓ Skipping text translation (found at {existing_all_trans})")
        else:
            if self.verbose: print(f"… Translating filtered text ({self.source_lang} → {self.target_lang})")
            self.translator.translate_json(str(existing_filtered), str(self.all_translated_json), skip_existing=True)
            existing_all_trans = self.all_translated_json
            if self.verbose: print(f"✓ Text translation done → {existing_all_trans}")

        # --- Step 7: Replace captions in DOCX ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before caption replacement")
            return {}
        
        self._notify("Replacing captions") 
        existing_caps_docx = self._first_existing(self.docx_captions_replaced, self.docx_captions_replaced_a)
        if existing_caps_docx and self.skip_existing:
            if self.verbose: print(f"✓ Skipping caption replacement (found at {existing_caps_docx})")
        else:
            if self.verbose: print("… Replacing captions")
            cap = DocxCleanCaptionReplacer(
                docx_path=str(existing_icons_docx),
                json_map_path=str(existing_all_trans),
                output_path=str(self.docx_captions_replaced),
            )
            cap.replace_captions()
            existing_caps_docx = self.docx_captions_replaced
            if self.verbose: print(f"✓ Captions replaced → {existing_caps_docx}")

        # --- Step 8: Replace all remaining text in DOCX ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before final text replacement")
            return {}
        
        self._notify("Replacing final text")
        if self.final_docx.exists() and self.skip_existing:
            if self.verbose: print("✓ Skipping final text replacement (final DOCX already exists).")
        else:
            if self.verbose: print("… Replacing all remaining text")
            self.output_dir.mkdir(parents=True, exist_ok=True)
            all_replacer = DocxTranslator(
                input_docx_path=str(existing_caps_docx),
                translation_json_path=str(existing_all_trans),
                output_docx_path=str(self.final_docx),
                target_lang=self.target_lang,
                log_dir=str(self.parent_dir),
            )
            all_replacer.run()
            if self.verbose: print(f"✓ Final DOCX written → {self.final_docx}")

        # Keep the side document ID correct even when Step 8 was skipped.
        # This is narrow and only changes the trailing language code before the date field.
        if self.final_docx.exists():
            try:
                side_changed = DocxTranslator.patch_side_doc_ids_inplace(
                    str(self.final_docx),
                    self.target_lang,
                    temp_dir=str(self.parent_dir),
                )
                if self.verbose and side_changed:
                    print(f"✓ Side document ID language updated → {self.target_lang.upper()}")
            except AttributeError:
                if self.verbose:
                    print("⚠️ Side document ID helper is not available in DocxTranslator.")

        # --- Step 9: Cleanup duplicated emails/URLs ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before email/URL cleanup")
            return {}
        
        self._notify("Cleaning emails/URLs")
        if self.final_docx.exists():
            if self.verbose: print("… Cleaning duplicated emails/URLs in final DOCX")
            self.logs_dir.mkdir(parents=True, exist_ok=True)
            process_docx_inplace(str(self.final_docx), str(self.email_logfile))
            if self.verbose: print(f"✓ Cleanup complete → log at {self.email_logfile}")
        else:
            if self.verbose: print("⚠️ Final DOCX not found; skipping email/URL cleanup.")

        # --- Step 10: Relink images ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before image relinking")
            return {}

        self._notify("Relinking images")
    
        if self.target_lang.upper() in ("DE",):
            image_folder_name = "[DE]"
            target_seg = "DE"
        else:
            image_folder_name = "[EN]"
            target_seg = "EN"
        
        image_folder = self.source_dir / image_folder_name
        if image_folder.exists():
            if self.verbose: print(f"… Relinking images to {image_folder_name}")
            DocmRelinker(self.final_docx, target_seg).relink_only_document_rels()
        else:
            if self.verbose: print(f"⚠️ Skipping image relinking (no {image_folder_name} folder)")

        # Run once more after later in-place document tools. Harmless if already correct.
        if self.final_docx.exists():
            try:
                DocxTranslator.patch_side_doc_ids_inplace(
                    str(self.final_docx),
                    self.target_lang,
                    temp_dir=str(self.parent_dir),
                )
            except AttributeError:
                pass

        # --- Step 11: Archive artifacts & cleanup ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before archiving")
            return {}
        
        self._notify("Archiving & logs")
        
        artifacts_to_archive = [
            self.icon_extracted_json,
            self.icon_translated_json,
            self.docx_icons_replaced,
            self.replacements_log_json,
            self.all_extracted_json,
            self.reduction_log,
            self.filtered_json,
            self.removed_log,
            self.all_translated_json,
            self.docx_captions_replaced,
            self.email_logfile,
        ]

        # Also include replacement logs (match/untranslated) and glossary cache
        for p in self.parent_dir.glob(f"{self.base.name}_*log.json"):
            if p.exists():
                artifacts_to_archive.append(p)
        
        # Add glossary cache if it exists
        glossary_cache = self.parent_dir / "glossary_cache.json"
        if glossary_cache.exists():
            artifacts_to_archive.append(glossary_cache)

        CleanupManager.finalize_process_folder(
            self.parent_dir,
            self.archive_dir,
            cleanup_enabled=self.cleanup_enabled,
            verbose=self.verbose,
        )

        def _ret(path_parent: Path, path_arch: Path) -> str:
            return str(path_arch) if path_arch.exists() else str(path_parent)

        return {
            "icon_extracted_json":     _ret(self.icon_extracted_json, self.icon_extracted_json_a),
            "icon_translated_json":    _ret(self.icon_translated_json, self.icon_translated_json_a),
            "icon_replaced_docx":      _ret(self.docx_icons_replaced, self.docx_icons_replaced_a),
            "all_extracted_json":      _ret(self.all_extracted_json, self.all_extracted_json_a),
            "reduction_log":           _ret(self.reduction_log, self.reduction_log_a),
            "filtered_json":           _ret(self.filtered_json, self.filtered_json_a),
            "removed_log":             _ret(self.removed_log, self.removed_log_a),
            "all_translated_json":     _ret(self.all_translated_json, self.all_translated_json_a),
            "captions_replaced_docx":  _ret(self.docx_captions_replaced, self.docx_captions_replaced_a),
            "final_docx":              str(self.final_docx),
            "email_logfile":           _ret(self.email_logfile, self.email_logfile_a),
            "archive_dir":             str(self.archive_dir),
            "logs_dir":                str(self.logs_dir_a),
        }
