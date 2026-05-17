from pathlib import Path
from typing import Optional, Dict, Any, Callable
import shutil
import time

try:
    from .json_extract import extract_strings_from_json
    from .translator import DeepLTranslator
    from .json_replace import JSONTranslationApplier
    from .api_key_provider import APIKeyProvider
    from .cleanup_manager import CleanupManager
except ImportError:
    from json_extract import extract_strings_from_json
    from translator import DeepLTranslator
    from json_replace import JSONTranslationApplier
    from api_key_provider import APIKeyProvider
    from cleanup_manager import CleanupManager


class JsonProcessPipeline:
    def __init__(
        self,
        input_json: str,
        source_lang: str,
        target_lang: str,
        glossary_id: Optional[str] = None,
        skip_existing: bool = True,
        verbose: bool = True,
        output_dir: Optional[str] = None,
        work_dir: Optional[str] = None,
        progress_hook: Optional[Callable[[str], None]] = None,
        batch_size: int = 100,
        max_workers: int = 4,
        print_perf: bool = True,
        cleanup_enabled: bool = False,
        stop_flag=None,
    ):
        self.input_json = Path(input_json).resolve()
        if self.input_json.suffix.lower() != ".json":
            raise ValueError("This process is JSON-only.")

        self.source_lang = source_lang
        self.target_lang = target_lang
        self.glossary_id = glossary_id
        self.skip_existing = skip_existing
        self.verbose = verbose
        self._progress_hook = progress_hook or (lambda _label: None)
        self.parent_dir = self.input_json.parent

        self.output_dir = Path(output_dir).resolve() if output_dir else self.parent_dir
        work_root = Path(work_dir).resolve() if work_dir else self.output_dir
        self.process_name = f"{self.input_json.stem}_{self.target_lang}"
        if work_root.name == self.process_name and work_root.parent.name == "process":
            self.work_dir = work_root
        else:
            self.work_dir = work_root / "process" / self.process_name
        self.archive_dir = self.output_dir / "archive" / self.process_name
        self.logs_dir = self.work_dir / "logs"

        self.extract_out = self.work_dir / "translation_input.json" 
        self.translated_list = self.work_dir / "output.json"        
        self.final_json = self.output_dir / f"{self.input_json.stem}_{self.target_lang}.json"

        self.batch_size = batch_size
        self.max_workers = max_workers
        self.print_perf = print_perf
        self.progress_hook = progress_hook
        self.work_dir.mkdir(parents=True, exist_ok=True)
        self.output_dir.mkdir(parents=True, exist_ok=True)

        # Cleanup toggle
        self.cleanup_enabled = bool(cleanup_enabled)

        # Stop flag for graceful pipeline interruption
        self.stop_flag = stop_flag

        key = APIKeyProvider().get_key()
        if not key:
            raise RuntimeError("No DeepL API key found via APIKeyProvider.get().")

        norm_source = self._normalize_source_lang(self.source_lang)
        norm_target = self._normalize_target_lang(self.target_lang)

        self.translator = DeepLTranslator(
            api_key=key,
            source_lang=norm_source,
            target_lang=norm_target,
            glossary_id=self.glossary_id,
            batch_size=self.batch_size,
            max_workers=self.max_workers,
        )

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

    @staticmethod
    def _normalize_source_lang(code: str) -> str:
        if not code:
            return code
        u = code.upper()
        if u in ("EN", "EN-GB", "EN-US"):
            return "EN"
        mapping = {"PT-PT": "PT", "PT-BR": "PT", "ES-419": "ES", "ZH-HANS": "ZH", "ZH-HANT": "ZH"}
        return mapping.get(u, u)

    @staticmethod
    def _normalize_target_lang(code: str) -> str:
        if not code:
            return code
        u = code.upper()
        if u == "EN":
            return "EN-GB"
        return u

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

    def extract(self) -> Dict[str, Any]:
        self._notify("Extracting strings")
        if self.verbose:
            print("… Extracting strings from nested JSON")
        return extract_strings_from_json(self.input_json, self.extract_out)

    def translate(self) -> Path:
        self._notify("Translating")
        if self.translated_list.exists() and self.skip_existing:
            if self.verbose:
                print("✓ Skipping translation (already exists)")
            return self.translated_list
        if self.verbose:
            print("… Translating extracted strings with DeepL")
        self.translator.translate_json(
            input_json_path=str(self.extract_out),
            output_json_path=str(self.translated_list),
            skip_existing=self.skip_existing,
            print_perf=self.print_perf,
        )
        return self.translated_list

    def replace(self) -> Dict[str, Any]:
        self._notify("Applying replacements")
        if self.verbose:
            print("… Applying translations back into original JSON")
        applier = JSONTranslationApplier(
            input_path=self.input_json,
            trans_path=self.translated_list,
            output_path=self.final_json,
        )
        return applier.run()

    def archive(self):
        self._notify("Archiving")
        if self.verbose:
            print("… Archiving artifacts and logs")

        artifacts = [self.extract_out, self.translated_list]
        
        # Also include glossary cache if it exists
        glossary_cache = self.output_dir / "glossary_cache.json"
        if glossary_cache.exists():
            artifacts.append(glossary_cache)
        
        CleanupManager.finalize_process_folder(
            self.work_dir,
            self.archive_dir,
            cleanup_enabled=self.cleanup_enabled,
            verbose=self.verbose,
        )

    def run(self) -> Dict[str, Any]:
        
        if self.verbose:
            print(f"=== Starting JSON pipeline for {self.input_json} ===")
        
        if self._should_stop():
            print("🛑 Pipeline stopped by user before extraction")
            return {}
        
        if self.progress_hook: self.progress_hook("Extracting JSON strings")
        self.extract()
        
        if self._should_stop():
            print("🛑 Pipeline stopped by user before translation")
            return {}
        
        if self.progress_hook: self.progress_hook("Translating JSON")
        self.translate()
        
        if self._should_stop():
            print("🛑 Pipeline stopped by user before replacement")
            return {}
        
        if self.progress_hook: self.progress_hook("Applying translations")
        result = self.replace()
        
        if self._should_stop():
            print("🛑 Pipeline stopped by user before archiving")
            return {}
        
        if self.progress_hook: self.progress_hook("Archiving JSON files")
        self.archive()
        if self.verbose:
            print(f"✅ Done: {self.final_json}")
        return {
            "final_json": str(self.final_json),
            "archive_dir": str(self.archive_dir),
            "logs_dir": str(self.logs_dir),
            "stats": result.get("stats", {}),
        }


if __name__ == "__main__":
    BASE = Path(__file__).resolve().parents[1] / "samples" / "json_project"
    pipe = JsonProcessPipeline(
        input_json=str(BASE / "assets" / "t5-en.json"),
        source_lang="EN",
        target_lang="DE",
        glossary_id=None,
        skip_existing=True,
        verbose=True,
        output_dir=str(BASE / "Output"),
        work_dir=str(BASE / "Output"),
        batch_size=100,
        max_workers=4,
        print_perf=True,
    )
    res = pipe.run()
    print(res["stats"])
