import os
import pandas as pd
import deepl
from pathlib import Path
try: 
    from .docx_process import DocxProcessPipeline
    from .docm_process import DocmProcessPipeline
    from .glossary_manager import GlossaryManager
    from .json_process import JsonProcessPipeline
    from .cleanup_manager import CleanupManager
except ImportError:
    from docx_process import DocxProcessPipeline
    from docm_process import DocmProcessPipeline
    from glossary_manager import GlossaryManager
    from json_process import JsonProcessPipeline
    from cleanup_manager import CleanupManager


def run_translation_process(api_key, target_lang, input_files, output_folder,
                            glossary_mode: str, file_type="auto",
                            progress_callback=None, finish_callback=None,
                            status_callback=None, source_lang=None,
                            glossary_custom_path=None, cleanup_enabled: bool = False,
                            stop_flag=None):
    """
    stop_flag: can be a threading.Event() or object with .is_set() method.
               If provided, will check periodically if process should stop.
    """
    if glossary_mode not in ["Technical", "None", "Custom"]:
        raise ValueError(f"Invalid glossary_mode '{glossary_mode}'.")

    gm = GlossaryManager()
    output_root = Path(output_folder).resolve()
    output_root.mkdir(parents=True, exist_ok=True)
    glossary_process_dir = output_root / "process" / "_glossary"

    # Normalize once (DeepL rules)
    normalized_target_for_deepl = gm.normalize_target_code(target_lang)            # keep EN-GB/EN-US
    normalized_source_for_deepl = gm.normalize_source_code(source_lang) if source_lang else None  # EN if English

    # Resolve glossary_id via GlossaryManager
    glossary_id = None
    if glossary_mode == "None":
        print("[glossary] Mode 'None' — proceeding without glossary.")

    elif glossary_mode == "Custom":
        # Use the user-selected file path
        if not glossary_custom_path:
            print("[glossary] Mode 'Custom' but no file selected — proceeding without glossary.")
        else:
            glossary_process_dir.mkdir(parents=True, exist_ok=True)
            glossary_id = gm.resolve_glossary_id(
                glossary_excel=glossary_custom_path,
                source_lang=source_lang,
                target_lang=target_lang,
                output_dir=str(glossary_process_dir),
                name_prefix="DOCM-Auto",
                fixed_glossary_id=None,
                create_if_needed=True,
            )

    else:
        # "Technical" or "Marketing"
        release_root = Path(__file__).resolve().parents[1]
        glossary_base_dir = Path(os.environ.get("TRANSLATOR_GLOSSARY_DIR", release_root / "glossaries"))
        glossary_filename = {
            "Technical": "glossary.xlsx",
            #"Marketing": "glossary_marketing.xlsx", not used anymore
        }
        glossary_excel = str(glossary_base_dir / glossary_filename[glossary_mode])

        glossary_process_dir.mkdir(parents=True, exist_ok=True)
        glossary_id = gm.resolve_glossary_id(
            glossary_excel=glossary_excel,
            source_lang=source_lang,
            target_lang=target_lang,
            output_dir=str(glossary_process_dir),
            name_prefix="DOCM-Auto",
            fixed_glossary_id=None,        # set here if you want to force a specific glossary id
            create_if_needed=True,         # set False to skip creation and run without glossary
        )

    # Steps count for progress bar
    file_steps = []
    for input_path in input_files:
        ext = Path(input_path).suffix.lower()
        filename = Path(input_path).name
        if ext == ".docx":
            steps = [f"{filename}: Extracting", f"{filename}: Translating", f"{filename}: Replacing", f"{filename}: Archiving"]
        elif ext == ".docm":
            steps = [f"{filename}: Extracting icons", f"{filename}: Translating icons", f"{filename}: Replacing icons",
                     f"{filename}: Extracting text", f"{filename}: Filtering text", f"{filename}: Translating text",
                     f"{filename}: Replacing captions", f"{filename}: Replacing final text", f"{filename}: Cleaning emails/URLs"]
        else:
            steps = [f"{filename}: Processing"]
        file_steps.append(steps)
    total_steps = sum(len(s) for s in file_steps)
    current_step = 0

    # Process loop
    for input_path in input_files:
        # CHECK: Should we stop?
        if stop_flag and hasattr(stop_flag, 'is_set'):
            if stop_flag.is_set():
                if status_callback:
                    status_callback("🛑 Translation stopped by user")
                print("🛑 Translation stopped by user")
                break
        elif stop_flag:  # Simple boolean flag
            if stop_flag:
                if status_callback:
                    status_callback("🛑 Translation stopped by user")
                print("🛑 Translation stopped by user")
                break
                
        input_path = Path(input_path).resolve()
        ext = input_path.suffix.lower()
        filename = input_path.name

        if not input_path.exists():
            print(f"❌ File not found: {input_path}")
            continue

        process_baseline = CleanupManager.snapshot_background_processes()
        try:
            if ext == ".json":
                steps = [
                    f"{filename}: Extracting strings",
                    f"{filename}: Translating",
                    f"{filename}: Replacing translations",
                    f"{filename}: Archiving",
                ]

                def make_hook(fname):
                    def _hook(phase_label):
                        nonlocal current_step
                        current_step += 1
                        if progress_callback:
                            progress_callback(current_step, total_steps, f"{fname}: {phase_label}")
                        if status_callback:
                            status_callback(f"{fname}: {phase_label}")
                    return _hook

                if progress_callback:
                    progress_callback(current_step, total_steps, f"{filename}: Running JSON pipeline")
                if status_callback:
                    status_callback(f"Running JSON pipeline: {filename}")

                pipeline = JsonProcessPipeline(
                    input_json=str(input_path),
                    source_lang=normalized_source_for_deepl if source_lang else None,
                    target_lang=normalized_target_for_deepl,
                    glossary_id=glossary_id,
                    skip_existing=True,
                    verbose=True,
                    output_dir=str(Path(output_folder)),
                    work_dir=str(Path(output_folder)),
                    batch_size=100,
                    max_workers=4,
                    print_perf=True,
                    progress_hook=make_hook(filename),
                    cleanup_enabled=cleanup_enabled,
                    stop_flag=stop_flag,
                )
                pipeline.run()

                if progress_callback:
                    progress_callback(current_step, total_steps, f"{filename}: Completed JSON pipeline")
                if status_callback:
                    status_callback(f"Completed JSON pipeline: {filename}")

            elif ext == ".docx":
                steps = [
                    f"{filename}: Extracting icons",
                    f"{filename}: Translating icons",
                    f"{filename}: Replacing icons",
                    f"{filename}: Extracting text",
                    f"{filename}: Filtering text",
                    f"{filename}: Translating text",
                    f"{filename}: Replacing captions",
                    f"{filename}: Replacing final text",
                    f"{filename}: Cleaning emails/URLs",
                    f"{filename}: Archiving & logs",
                ]
                def make_hook(fname):
                    def _hook(phase_label):
                        nonlocal current_step
                        current_step += 1
                        if progress_callback:
                            progress_callback(current_step, total_steps, f"{fname}: {phase_label}")
                        if status_callback:
                            status_callback(f"{fname}: {phase_label}")
                    return _hook
                
                if progress_callback:
                    progress_callback(current_step, total_steps, f"{filename}: Running DOCX pipeline")
                if status_callback:
                    status_callback(f"Running DOCX pipeline: {filename}")

                pipeline = DocxProcessPipeline(
                    input_docx=str(input_path),
                    source_lang=normalized_source_for_deepl if source_lang else None,
                    target_lang=normalized_target_for_deepl,  # EN-GB / EN-US as selected
                    glossary_id=glossary_id,
                    skip_existing=True,
                    verbose=True,
                    output_dir=str(Path(output_folder)),
                    cleanup_enabled=cleanup_enabled,
                    progress_hook=make_hook(filename),
                    stop_flag=stop_flag,
                )
                pipeline.run()
                

                if progress_callback:
                    progress_callback(current_step, total_steps, f"{filename}: Completed DOCX pipeline")
                if status_callback:
                    status_callback(f"Completed DOCX pipeline: {filename}")

            elif ext == ".docm":
                steps = [
                     f"{filename}: Extracting icons",
                    f"{filename}: Translating icons",
                    f"{filename}: Replacing icons",
                    f"{filename}: Extracting text",
                    f"{filename}: Filtering text",
                    f"{filename}: Translating text",
                    f"{filename}: Replacing captions",
                    f"{filename}: Replacing final text",
                    f"{filename}: Cleaning emails/URLs",
                    f"{filename}: Relinking images",
                    f"{filename}: Archiving & logs",
                ]
                def make_hook(fname):
                    def _hook(phase_label):
                        nonlocal current_step
                        current_step += 1
                        if progress_callback:
                            progress_callback(current_step, total_steps, f"{fname}: {phase_label}")
                        if status_callback:
                            status_callback(f"{fname}: {phase_label}")
                    return _hook
                if progress_callback:
                    progress_callback(current_step, total_steps, f"{filename}: Running DOCM pipeline")
                if status_callback:
                    status_callback(f"Running DOCM pipeline: {filename}")

                pipeline = DocmProcessPipeline(
                    input_docm=str(input_path),
                    source_lang=normalized_source_for_deepl if source_lang else None,
                    target_lang=normalized_target_for_deepl,  # EN-GB / EN-US as selected
                    glossary_id=glossary_id,
                    skip_existing=True,
                    verbose=True,
                    output_dir=str(Path(output_folder)),
                    cleanup_enabled=cleanup_enabled,
                    progress_hook=make_hook(filename),
                    stop_flag=stop_flag,
                )
                pipeline.run()
                

                if progress_callback:
                    progress_callback(current_step, total_steps, f"{filename}: Completed DOCM pipeline")
                if status_callback:
                    status_callback(f"Completed DOCM pipeline: {filename}")

            else:
                current_step += 1
                if progress_callback:
                    progress_callback(current_step, total_steps, f"{filename}: Processing (unsupported type)")
                if status_callback:
                    status_callback(f"Unsupported file type: {filename}")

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
        finally:
            CleanupManager.kill_background_processes(process_baseline, verbose=True)

    CleanupManager.finalize_stale_process_folders(
        output_root,
        cleanup_enabled=cleanup_enabled,
        verbose=True,
    )

    if finish_callback:
        finish_callback()
