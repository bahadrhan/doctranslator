from pathlib import Path
from typing import Optional, Dict
import shutil
import time

try:
    from .docm_extract_icon_1 import DocmIconExtractor
    from .docm_replace_icon_2 import DocmIconReplacer
    from .docm_extract_all_3 import DocmExtractorClean
    from .docm_caption_4 import CleanCaptionReplacer
    from .docm_replace_all_5 import DocmTranslator as DocmAllTranslator
    from .docm_emailurlcheck_6 import process_docm_inplace
    from .translator import DeepLTranslator
    from .filter_all import FilterAllExtracted
    from .file_path_update import DocmRelinker
    from .api_key_provider import APIKeyProvider
    from .cleanup_manager import CleanupManager
except ImportError:
    from docm_extract_icon_1 import DocmIconExtractor
    from docm_replace_icon_2 import DocmIconReplacer
    from docm_extract_all_3 import DocmExtractorClean
    from docm_caption_4 import CleanCaptionReplacer
    from docm_replace_all_5 import DocmTranslator as DocmAllTranslator
    from docm_emailurlcheck_6 import process_docm_inplace
    from translator import DeepLTranslator
    from filter_all import FilterAllExtracted
    from file_path_update import DocmRelinker
    from api_key_provider import APIKeyProvider
    from cleanup_manager import CleanupManager
from typing import Optional, Dict, Callable

class DocmProcessPipeline:
    def __init__(
        self,
        input_docm: str,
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
        self.input_docm = Path(input_docm).resolve()
        if self.input_docm.suffix.lower() != ".docm":
            raise ValueError("This process is DOCM-only.")

        self.source_lang = source_lang
        self.target_lang = target_lang
        self.glossary_id = glossary_id
        self.skip_existing = skip_existing
        self.verbose = verbose
        self._progress_hook = progress_hook or (lambda _label: None)
        self.base = self.input_docm.with_suffix("")
        self.source_dir = self.base.parent
        self.output_dir = Path(output_dir).resolve() if output_dir else self.source_dir
        self.process_name = f"{self.base.name}_{self.target_lang}"
        self.process_dir = self.output_dir / "process" / self.process_name
        self.parent_dir = self.process_dir
        self.archive_dir = self.output_dir / "archive" / self.process_name
        self.logs_dir = self.parent_dir / "logs"
        output_stem = self._translated_output_stem(self.base.name, self.source_lang, self.target_lang)
        self.final_docm = self.output_dir / f"{output_stem}.docm"
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.parent_dir.mkdir(parents=True, exist_ok=True)

        self._init_paths()

        # Cleanup toggle (delete intermediates if True)
        self.cleanup_enabled = bool(cleanup_enabled)

        # Stop flag for graceful pipeline interruption
        self.stop_flag = stop_flag

        self.api_key = APIKeyProvider.get_key()
        if not self.api_key:
            raise RuntimeError("No DeepL API key found via APIKeyProvider.")

        # Role-specific normalization (DeepL requirements):
        # - Source English must be EN (generic).
        # - Target English must be EN-GB or EN-US (never plain EN).
        norm_source = self._normalize_source_lang(self.source_lang)
        norm_target = self._normalize_target_lang(self.target_lang)

        self.translator = DeepLTranslator(
            self.api_key, norm_source, norm_target, self.glossary_id
        )

    def _notify(self, label: str):  
        try:
            self._progress_hook(label)
        except Exception:
            # never let UI updates crash the pipeline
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
        t = self.target_lang
        self.temp_docm_icon = self.parent_dir / "temp_working_icon.docm"
        self.temp_docm_caption = self.parent_dir / "temp_working_caption.docm"
        self.temp_docm_all = self.parent_dir / "temp_working_all.docm"

        self.icon_extracted_json = self.parent_dir / f"{self.base.name}_icon_extracted.json"
        self.icon_translated_json = self.parent_dir / f"{self.base.name}_icon_translated_{t}.json"
        self.all_extracted_json = self.parent_dir / f"{self.base.name}_all_extracted.json"
        self.filtered_all_extracted_json = self.parent_dir / f"{self.base.name}_all_extracted_filtered.json"
        self.all_translated_json = self.parent_dir / f"{self.base.name}_all_translated_{t}.json"

        # Logs always written in logs dir, consistent naming
        self.reduction_log = self.parent_dir / "reduced_log.json"
        self.removed_log_json = self.parent_dir / f"{self.base.name}_all_extracted_removed_log.json"
        self.replacements_log_json = self.parent_dir / "replacements_log.json"
        self.email_logfile = self.parent_dir / "removed_emails.log"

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



    @staticmethod
    def _normalize_source_lang(code: str) -> str:
        """DeepL: if source is English, collapse to EN. Also keep legacy collapses that are safe for source."""
        if not code:
            return code
        u = code.upper()
        if u in ("EN", "EN-GB", "EN-US"):
            return "EN"
        # legacy/source-safe collapses (DeepL accepts these on source)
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
        #DeepL: target English must be EN-GB or EN-US (never EN). Keep user-selected variant.
        if not code:
            return code
        u = code.upper()
        if u == "EN":
            return "EN-GB"  # fallback only if someone passed plain EN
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


    def run(self) -> Dict[str, str]:
        if self.verbose: print(f"=== Starting DOCM pipeline for {self.input_docm} ===")

        # --- Step 1: Extract icons ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before icon extraction")
            return {}

        self._notify("Extracting icons")
        if self.verbose: print("… Extracting icons")
        DocmIconExtractor(str(self.input_docm), str(self.icon_extracted_json)).run()

        # --- Step 2: Translate icons ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before icon translation")
            return {}

        self._notify("Translating icons")
        if not self.icon_translated_json.exists() or not self.skip_existing:
            if self.verbose: print("… Translating icons")
            self.translator.translate_json(str(self.icon_extracted_json), str(self.icon_translated_json))
        else:
            if self.verbose: print("✓ Skipping icon translation (already exists)")

        # --- Step 3: Replace icons ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before icon replacement")
            return {}

        self._notify("Replacing icons")
        if self.verbose: print("… Replacing icons in DOCM")
        DocmIconReplacer(str(self.input_docm), str(self.icon_translated_json), str(self.temp_docm_icon)).run()

        # --- Step 4: Extract all text ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before text extraction")
            return {}

        self._notify("Extracting text")
        if self.verbose: print("… Extracting all text")
        extractor = DocmExtractorClean(str(self.temp_docm_icon), str(self.all_extracted_json))
        extractor.convert_docm_to_docx()
        extractor.extract()
        extractor.reduce_by_icon_tokenized(str(self.icon_extracted_json))
        extractor.save_json()
        extractor.save_removal_log(str(self.reduction_log))
        extractor.cleanup_temp_docx()

        # --- Step 5: Filter text ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before text filtering")
            return {}

        self._notify("Filtering text")
        if self.verbose: print("… Filtering text")
        filter_all = FilterAllExtracted(
            str(self.replacements_log_json),
            str(self.all_extracted_json),
            str(self.filtered_all_extracted_json),
            str(self.removed_log_json),
            0.75
        )
        filter_all.run()

        # --- Step 6: Translate filtered text ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before text translation")
            return {}

        self._notify("Translating text")
        if not self.all_translated_json.exists() or not self.skip_existing:
            if self.verbose: print("… Translating filtered text")
            self.translator.translate_json(str(self.filtered_all_extracted_json), str(self.all_translated_json))
        else:
            if self.verbose: print("✓ Skipping text translation (already exists)")

        # --- Step 7: Replace captions ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before caption replacement")
            return {}

        self._notify("Replacing captions")
        if self.verbose: print("… Replacing captions")
        CleanCaptionReplacer(str(self.temp_docm_icon), str(self.all_translated_json), str(self.temp_docm_caption)).replace_captions()

        # --- Step 8: Replace all remaining text ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before final text replacement")
            return {}

        self._notify("Replacing final text")
        if self.verbose: print("… Replacing all text")
        DocmAllTranslator(str(self.temp_docm_caption), str(self.all_translated_json), str(self.temp_docm_all)).run()

        # --- Step 9: Clean emails/URLs ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before email/URL cleanup")
            return {}

        self._notify("Cleaning emails/URLs")
        if self.verbose: print("… Cleaning emails/URLs")
        process_docm_inplace(str(self.temp_docm_all), str(self.email_logfile))
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.temp_docm_all.replace(self.final_docm)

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
            DocmRelinker(self.final_docm, target_seg).relink_only_document_rels()
        else:
            if self.verbose: print(f"⚠️ Skipping image relinking (no {image_folder_name} folder)")

        # --- Step 11: Archive artifacts and logs ---
        if self._should_stop():
            print("🛑 Pipeline stopped by user before archiving")
            return {}

        self._notify("Archiving & logs")

        # Include temp docm files and any temp logs in artifacts handled by CleanupManager
        artifacts = [
            self.icon_extracted_json,
            self.icon_translated_json,
            self.all_extracted_json,
            self.filtered_all_extracted_json,
            self.all_translated_json,
            self.temp_docm_icon,
            self.temp_docm_caption,
            self.temp_docm_all,
        ]

        # also include any temp_working_*_log.json files
        for p in self.parent_dir.glob("temp_working_*_log.json"):
            if p.exists():
                artifacts.append(p)

        # Also include any intermediate temp DOCX files created during DOCM handling
        # (e.g. Word COM conversions produce files like `<basename>_temp.docx` and
        # `<basename>_temp_saved.docx`). These were previously left behind.
        for p in self.parent_dir.glob("*_temp*.docx"):
            if p.exists():
                artifacts.append(p)

        # Include any temporary ZIP artifacts we might have created
        for p in self.parent_dir.glob("*.tmpzip"):
            if p.exists():
                artifacts.append(p)

        # Also include glossary cache if it exists
        glossary_cache = self.parent_dir / "glossary_cache.json"
        if glossary_cache.exists():
            artifacts.append(glossary_cache)

        # Ensure per-run logs are consolidated into `logs/` before cleanup/archive handling.
        # This guarantees the central CleanupManager can delete or archive them consistently.
        self.logs_dir.mkdir(parents=True, exist_ok=True)
        logs = [
            self.reduction_log,
            self.removed_log_json,
            self.email_logfile,
            self.replacements_log_json,
        ]
        for p in logs:
            if p.exists():
                dst = self.logs_dir / p.name
                self._move_with_overwrite(p, dst)
                if self.verbose: print(f"→ Moved log into logs/: {dst}")

        CleanupManager.finalize_process_folder(
            self.parent_dir,
            self.archive_dir,
            cleanup_enabled=self.cleanup_enabled,
            verbose=self.verbose,
        )

        return {
            "final_docm": str(self.final_docm),
            "archive_dir": str(self.archive_dir),
            "logs_dir": str(self.logs_dir),
        }
