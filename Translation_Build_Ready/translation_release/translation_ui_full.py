import os
from pathlib import Path
try: 
    from .word_workflow import WordWorkflow
    from .docx_process import DocxProcessPipeline
    from .docm_process import DocmProcessPipeline
    from .glossary_manager import GlossaryManager
    from .json_process import JsonProcessPipeline
    from .cleanup_manager import CleanupManager
    from .error_handler import handle_translation_errors, normalize_path, run_pipeline_with_retry
except ImportError:
    from word_workflow import WordWorkflow
    from docx_process import DocxProcessPipeline
    from docm_process import DocmProcessPipeline
    from glossary_manager import GlossaryManager
    from json_process import JsonProcessPipeline
    from cleanup_manager import CleanupManager
    from error_handler import handle_translation_errors, normalize_path, run_pipeline_with_retry


@handle_translation_errors
def run_translation_process(api_key, target_lang, input_files, output_folder,
                            glossary_mode: str, file_type="auto",
                            progress_callback=None, finish_callback=None,
                            status_callback=None, source_lang=None,
                            glossary_custom_path=None, cleanup_enabled: bool = False,
                            stop_flag=None, legacy_word=False):
    """
    stop_flag: can be a threading.Event() or object with .is_set() method.
               If provided, will check periodically if process should stop.
    """
    if glossary_mode not in ["None", "Custom", "Technical"]:
        raise ValueError(f"Invalid glossary_mode '{glossary_mode}'.")

    input_files = [normalize_path(path) for path in input_files]
    output_folder = normalize_path(output_folder)
    gm = GlossaryManager()
    output_root = Path(output_folder).resolve()
    output_root.mkdir(parents=True, exist_ok=True)
    glossary_process_dir = output_root / "process" / "_glossary"

    # Normalize once (DeepL rules)
    normalized_target_for_deepl = gm.normalize_target_code(target_lang)            # keep EN-GB/EN-US
    normalized_source_for_deepl = gm.normalize_source_code(source_lang) if source_lang else None  # EN if English

    # Resolve glossary_id via GlossaryManager
    glossary_id = None

    if glossary_mode == "Technical":
        default_dir = Path(__file__).resolve().parents[1] / "glossaries"
        glossary_custom_path = Path(os.environ.get("TRANSLATOR_GLOSSARY_DIR", default_dir)) / "glossary.xlsx"
    if glossary_mode in ("Custom", "Technical"):
        if not glossary_custom_path:
            raise ValueError("Select a custom glossary file")
        glossary_process_dir.mkdir(parents=True, exist_ok=True)
        glossary_id = gm.resolve_glossary_id(
            glossary_excel=glossary_custom_path, source_lang=source_lang,
            target_lang=target_lang, output_dir=str(glossary_process_dir),
            name_prefix="DocTranslator", create_if_needed=True)
        if not glossary_id:
            raise ValueError("Could not resolve the requested glossary")

    if not input_files:
        raise ValueError("Select at least one file")
    total_steps = sum(4 if Path(p).suffix.lower() == ".json" else
                      11 if legacy_word else len(WordWorkflow.stages) for p in input_files)
    current_step = 0

    def progress(label):
        nonlocal current_step
        current_step += 1
        if progress_callback:
            progress_callback(current_step, total_steps, f"{filename}: {label}")
        if status_callback:
            status_callback(f"{filename}: {label}")

    for input_path in input_files:
        if stop_flag and (stop_flag.is_set() if hasattr(stop_flag, "is_set") else bool(stop_flag)):
            return
        input_path = Path(input_path).resolve()
        ext = input_path.suffix.lower()
        filename = input_path.name
        if not input_path.exists():
            raise FileNotFoundError(2, "Input file not found", str(input_path))
        options = dict(source_lang=normalized_source_for_deepl,
                       target_lang=normalized_target_for_deepl, output_dir=str(output_root),
                       glossary_id=glossary_id, progress_hook=progress, stop_flag=stop_flag)
        if ext in (".docx", ".docm") and not legacy_word:
            pipeline = WordWorkflow(input_path, api_key=api_key, **options)
            if not run_pipeline_with_retry(pipeline):
                return
            continue

        process_baseline = CleanupManager.snapshot_background_processes()
        try:
            options.update(skip_existing=True, verbose=True, cleanup_enabled=cleanup_enabled)
            if ext == ".json":
                pipeline = JsonProcessPipeline(input_json=str(input_path), work_dir=str(output_root),
                                               batch_size=100, max_workers=4, print_perf=True, **options)
            elif ext == ".docx":
                pipeline = DocxProcessPipeline(input_docx=str(input_path), **options)
            elif ext == ".docm":
                pipeline = DocmProcessPipeline(input_docm=str(input_path), **options)
            else:
                raise ValueError(f"Unsupported file type: {filename}")
            if not run_pipeline_with_retry(pipeline):
                return

        except Exception as e:
            CleanupManager.kill_background_processes(process_baseline, verbose=True)
            if status_callback:
                status_callback(f"❌ Error processing {filename}: {e}")
            print(f"❌ Error processing {filename}: {e}")
            if cleanup_enabled:
                try:
                    cleanup_result = CleanupManager.cleanup_after_error(
                        output_dir=Path(output_folder),
                        input_paths=[input_path],
                        verbose=True,
                    )
                    if status_callback and cleanup_result["count"] > 0:
                        status_callback(
                            f"Auto-clean removed {cleanup_result['count']} artifacts after error"
                        )
                except Exception as cleanup_error:
                    if status_callback:
                        status_callback(f"Auto-clean failed after error: {cleanup_error}")
                    print(f"Auto-clean failed after error: {cleanup_error}")
            raise RuntimeError(f"Error processing {filename}: {e}") from e
        finally:
            CleanupManager.kill_background_processes(process_baseline, verbose=True)

    CleanupManager.finalize_stale_process_folders(
        output_root,
        cleanup_enabled=cleanup_enabled,
        verbose=True,
    )

    stopped = stop_flag and (stop_flag.is_set() if hasattr(stop_flag, 'is_set') else bool(stop_flag))
    if finish_callback and not stopped:
        finish_callback()
