# Translation Release Architecture, Flow, and Dependencies

This reference covers the default Word workflow and the older Word automation components.

This document describes `Translation_Build_Ready/translation_release` and the
test suite around it. It is documentation only; it does not describe any code
change to apply.

## 1. System Overview

The application is a Windows-oriented document translation tool. It provides a
Tkinter GUI for selecting source files, target languages, glossary mode, output
location, and cleanup behavior. The GUI delegates work to a translation
orchestrator, which dispatches each input file to a type-specific pipeline:

- JSON files use `JsonProcessPipeline`.
- Default DOCX and DOCM processing uses WordWorkflow.
- Legacy DOCX files use `DocxProcessPipeline`.
- Legacy DOCM files use `DocmProcessPipeline`.

### Default Word processing

The GUI and translate_word.py use WordWorkflow in word_workflow.py. The headless entry point supports offline planning, bounded samples, multiple targets and JSON results. See README.md for commands.

The workers in word_agents.py inventory the Word XML, plan unique requests and protect embedded objects. DeepL returns translated text. The coordinator checks coverage and records items for language review. A verifier reopens the temporary candidate, compares permitted XML edits and checks unchanged package parts before publication. This path does not use Word COM or intermediate translation archives.

### Legacy processing


The legacy Word pipelines extract text into intermediate JSON files, translate those
JSON entries through DeepL, and apply translated text back into Word documents
while preserving icons, drawings, fields, captions, headers, footers, text
boxes, and document relinking markers.

The major architectural layers are:

1. GUI and user workflow
   - `run_gui.py`
   - `translation_release/ui_launcher.py`

2. Translation orchestration
   - `translation_release/translation_ui_full.py`

3. File-type pipelines
   - `translation_release/json_process.py`
   - `translation_release/docx_process.py`
   - `translation_release/docm_process.py`

4. Extraction, filtering, translation, replacement, cleanup
   - `json_extract.py`, `json_replace.py`
   - `docx_extract_*`, `docx_filter.py`, `docx_replace_*`
   - `docm_extract_*`, `filter_all.py`, `docm_replace_*`
   - `translator.py`
   - `cleanup_manager.py`

5. Shared services
   - `api_key_provider.py`
   - `glossary_manager.py`
   - `word_automation.py`
   - `file_path_update.py`
   - `TranslationLogger.py`
   - `character_counter.py`

6. Release validation
   - `test_suite/scripts/run_release_tests.py`

## 2. Repository Layout

```text
Release_Translator_App/
  README.md
  Translation_Build_Ready/
    Requirements.txt
    run_gui.py
    build_translation_full.bat
    DocTranslatorApp.spec
    translation_release/
      api_key_provider.py
      character_counter.py
      cleanup_manager.py
      glossary_manager.py
      translation_ui_full.py
      ui_launcher.py
      translator.py
      word_automation.py
      json_extract.py
      json_replace.py
      json_process.py
      docx_process.py
      docx_extract_icon_1.py
      docx_replace_icon_2.py
      docx_extract_all_3.py
      docx_filter.py
      docx_caption_4.py
      docx_replace_all_5.py
      docx_emailurlcheck_6.py
      docm_process.py
      docm_extract_icon_1.py
      docm_replace_icon_2.py
      docm_extract_all_3.py
      filter_all.py
      docm_caption_4.py
      docm_replace_all_5.py
      docm_emailurlcheck_6.py
      file_path_update.py
      TranslationLogger.py
      legacy/helper modules
    test_suite/
      README.md
      scripts/run_release_tests.py
      results/
```

## 3. Runtime Entry Points

### `Translation_Build_Ready/run_gui.py`

Primary GUI launcher.

Function flow:

```text
main()
  -> logging.basicConfig(...)
  -> freeze_support()
  -> clean_win32com_cache()
  -> rebuild_win32com_cache()
  -> launch_gui()
       -> tk.Tk()
       -> TranslatorUI(root)
       -> root.mainloop()
```

Responsibilities:

- Clears and rebuilds the `win32com` generated COM cache.
- Creates the Tk root window.
- Instantiates `translation_release.ui_launcher.TranslatorUI`.

### `translation_release/ui_launcher.py`

Owns the graphical interface and worker-thread handoff.

Key classes and methods:

- `DarkSoftTheme`
  - Configures Tk/ttk styles.
- `TranslatorUI`
  - Builds file, language, utility, progress, and footer UI sections.
  - Manages input file selection, output folder selection, glossary mode, and
    target-language selection.
  - Starts translation in a background thread through `run_translation`.
  - Uses a `queue.Queue` to marshal worker-thread updates back to the Tk thread.
  - Uses `threading.Event` as `stop_event`.

Main function dependencies:

```text
TranslatorUI.run_translation()
  -> get_selected_languages()
  -> get_source_language_code()
  -> APIKeyProvider.get_key()
  -> TranslationLogger(output_folder)
  -> translation_worker thread
       -> run_translation_process(...)
  -> poll_queue()
       -> update progress bar
       -> update status label
       -> show completion, stop, or error dialog
```

### `translation_release/translation_ui_full.py`

Provides the orchestration function used by the UI:

```text
run_translation_process(
    api_key,
    target_lang,
    input_files,
    output_folder,
    glossary_mode,
    file_type="auto",
    progress_callback=None,
    finish_callback=None,
    status_callback=None,
    source_lang=None,
    glossary_custom_path=None,
    cleanup_enabled=False,
    stop_flag=None,
)
```

Responsibilities:

- Validates glossary mode.
- Normalizes source/target language codes through `GlossaryManager`.
- Resolves a DeepL glossary id when glossary mode is enabled.
- Computes coarse progress steps per file.
- Loops over input files and dispatches by extension.
- Creates a per-file progress hook for pipelines.
- Snapshots Word/background processes before each file.
- Cleans up background processes after each file.
- Handles errors with `CleanupManager.cleanup_after_error`.
- Finalizes stale process folders at the end.

Dispatch map:

```text
.json -> JsonProcessPipeline.run()
.docx -> DocxProcessPipeline.run()
.docm -> DocmProcessPipeline.run()
other -> unsupported status
```

## 4. High-Level Runtime Flow

```text
User
  -> run_gui.py
  -> TranslatorUI
     -> selects input files, output folder, source language, target languages
     -> chooses glossary mode and cleanup behavior
     -> presses Start Translation
  -> TranslatorUI.run_translation()
     -> starts background worker thread
     -> loops each selected target language
     -> calls run_translation_process(...)
  -> run_translation_process(...)
     -> resolves glossary
     -> loops each selected input file
     -> dispatches to JSON, DOCX, or DOCM pipeline
  -> selected pipeline
     -> extracts text/icons to JSON
     -> translates JSON entries through DeepLTranslator
     -> replaces translated content into final output
     -> archives or deletes process artifacts
  -> UI queue
     -> progress bar and status label update
     -> completion, error, or stopped dialog
```

## 5. Language and Glossary Flow

### Source and target normalization

Language normalization exists in both `GlossaryManager` and pipeline classes.
The orchestrator normalizes once before creating pipelines:

```text
GlossaryManager.normalize_source_code(source_lang)
GlossaryManager.normalize_target_code(target_lang)
```

Important rules:

- English source variants collapse to `EN` for DeepL source language.
- English target variants preserve `EN-GB` and `EN-US`.
- Plain target `EN` falls back to `EN-GB`.
- Some regional codes are normalized for DeepL compatibility, such as
  `PT-PT`, `PT-BR`, `ES-419`, `ZH-HANS`, and `ZH-HANT`.

### Glossary modes

Handled in `translation_ui_full.run_translation_process`:

- `None`
  - No glossary id is resolved.
- `Custom`
  - Uses `glossary_custom_path` if supplied.
  - Creates or reuses a DeepL glossary through `GlossaryManager`.

### GlossaryManager dependency flow

```text
GlossaryManager.resolve_glossary_id(...)
  -> APIKeyProvider.get_key()
  -> _create_or_reuse_glossary_from_excel(...)
       -> _build_entries_from_excel(...)
            -> pandas.read_excel(...)
            -> _normalize_df(...)
            -> _detect_column(...)
       -> _file_hash(...)
       -> deepl.Translator(api_key)
       -> translator.create_glossary(...)
       -> writes glossary_cache.json
```

Cache key:

```text
absolute_glossary_path | file_sha256 | source_code | target_code
```

Cache location:

```text
<output_folder>/process/_glossary/glossary_cache.json
```

## 6. Progress, Status, Stop, and Error Flow

### Progress callbacks

The current progress callback contract is:

```text
progress_callback(current_step, total_steps, description)
```

`translation_ui_full.run_translation_process` computes `total_steps` from a
coarse list of pipeline phases. Each pipeline receives a `progress_hook`.
When a pipeline reports a phase label, the orchestrator increments
`current_step` and calls the UI callback.

Current behavior:

- Progress is phase-based, not item-count-based.
- Translation of a large JSON batch counts as one phase.
- The status label receives descriptive strings such as
  `filename: Translating text`.

### Status callbacks

The status callback contract is:

```text
status_callback(message)
```

In the GUI, messages are prefixed with the target language:

```text
[DE] Running DOCX pipeline: file.docx
```

### Stop flow

```text
Stop button
  -> TranslatorUI.stop_translation()
       -> self.stop_requested = True
       -> self.stop_event.set()
       -> status = "Stopping translation..."
  -> worker and pipelines observe stop_flag
       -> stop at phase boundaries
       -> return {}
  -> UI receives done/stopped event
  -> TranslatorUI._cleanup_on_stop()
       -> CleanupManager.cleanup_on_stop(...)
```

Notes:

- Stop checks happen between pipeline phases.
- A running DeepL API request or Word COM operation is not forcibly interrupted
  by the stop flag itself.
- Cleanup after stop deletes intermediate artifacts while preserving
  `translation_debug.log`.

### Error flow

```text
pipeline error
  -> run_translation_process except block
       -> CleanupManager.kill_background_processes(...)
       -> status_callback("Error processing ...")
       -> CleanupManager.cleanup_after_error(...) when cleanup is enabled
  -> background worker catches uncaught exceptions
       -> CleanupManager.cleanup_after_error(...)
       -> UI error dialog
```

## 7. Artifact Layout

For a file named `<base>` and target `<target>`, pipeline outputs are organized
under the user-selected output folder.

Common layout:

```text
<output_folder>/
  <final output file>
  process/
    <base>_<target>/
      intermediate JSON files
      temporary Word files
      logs/
  archive/
    <base>_<target>/
      archived process artifacts when cleanup is disabled
      logs/
```

Cleanup behavior:

- `cleanup_enabled=True`
  - Deletes the process folder after successful processing.
  - Deletes intermediate artifacts after stop/error cleanup.
- `cleanup_enabled=False`
  - Moves process artifacts into the matching archive folder.

Final file naming:

- JSON: `<input_stem>_<target>.json`
- DOCX: source suffix may be replaced with target suffix, otherwise
  `<base>_<target>.docx`
- DOCM: source suffix may be replaced with target suffix, otherwise
  `<base>_<target>.docm`

## 8. JSON Pipeline

Module:

```text
translation_release/json_process.py
```

Class:

```text
JsonProcessPipeline
```

Direct dependencies:

- `json_extract.extract_strings_from_json`
- `translator.DeepLTranslator`
- `json_replace.JSONTranslationApplier`
- `api_key_provider.APIKeyProvider`
- `cleanup_manager.CleanupManager`

Pipeline flow:

```text
JsonProcessPipeline.run()
  -> extract()
       -> extract_strings_from_json(input_json, translation_input.json)
  -> translate()
       -> DeepLTranslator.translate_json(translation_input.json, output.json)
  -> replace()
       -> JSONTranslationApplier(original_json, output.json, final_json).run()
  -> archive()
       -> CleanupManager.finalize_process_folder(...)
```

Intermediate files:

```text
process/<input_stem>_<target>/translation_input.json
process/<input_stem>_<target>/output.json
```

Final output:

```text
<output_folder>/<input_stem>_<target>.json
```

### JSON extraction data contract

`json_extract.extract_strings_from_json` writes:

```json
{
  "source": "path/to/input.json",
  "count": 2,
  "items": [
    {
      "path": "title",
      "text": "Original title",
      "original": "Original title"
    }
  ]
}
```

### JSON replacement data contract

`json_replace.JSONTranslationApplier` loads translations from either:

- a wrapper with `items`, or
- a direct list of entries, or
- a simple dict mapping keys to strings.

It builds a map:

```text
path -> translation
```

Then it walks the original nested JSON and replaces string nodes by exact path
or simplified path.

## 9. DOCX Pipeline

Module:

```text
translation_release/docx_process.py
```

Class:

```text
DocxProcessPipeline
```

Direct dependencies:

- `docx_extract_icon_1.DocxIconExtractor`
- `docx_replace_icon_2.DocxIconReplacer`
- `docx_extract_all_3.DocxExtractorClean`
- `docx_filter.DocxFilterAllExtracted`
- `docx_caption_4.DocxCleanCaptionReplacer`
- `docx_replace_all_5.DocxTranslator`
- `docx_emailurlcheck_6.process_docx_inplace`
- `translator.DeepLTranslator`
- `api_key_provider.APIKeyProvider`
- `cleanup_manager.CleanupManager`
- `file_path_update.DocmRelinker`

Pipeline flow:

```text
DocxProcessPipeline.run()
  1. Extract icons
       -> DocxIconExtractor(input_docx, icon_extracted_json).run()

  2. Translate icon-containing text
       -> DeepLTranslator.translate_json(icon_extracted_json, icon_translated_json)

  3. Replace icons/text around icons
       -> DocxIconReplacer(input_docx, icon_translated_json, icon_replaced_docx).run()
       -> writes replacements_log.json

  4. Extract remaining text
       -> DocxExtractorClean(icon_replaced_docx, all_extracted_json)
       -> extract()
       -> save_json()
       -> reduce_by_icon_tokenized(icon_extracted_json)
       -> save_removal_log(reduction_log)

  5. Filter text before translation
       -> DocxFilterAllExtracted(...).run()

  6. Translate filtered text
       -> DeepLTranslator.translate_json(filtered_json, all_translated_json)

  7. Replace captions
       -> DocxCleanCaptionReplacer(icon_replaced_docx, all_translated_json, captions_replaced_docx)
       -> replace_captions()

  8. Replace final text
       -> DocxTranslator(captions_replaced_docx, all_translated_json, final_docx).run()
       -> DocxTranslator.patch_side_doc_ids_inplace(...)

  9. Clean duplicated emails/URLs
       -> process_docx_inplace(final_docx, email_logfile)

  10. Relink images
       -> DocmRelinker(final_docx, target_seg).relink_only_document_rels()

  11. Archive or cleanup artifacts
       -> CleanupManager.finalize_process_folder(process_dir, archive_dir, cleanup_enabled)
```

Important DOCX artifact paths:

```text
<base>_icon_extracted.json
<base>_icon_translated_<target>.json
<base>_icon_replaced_<target>.docx
replacements_log.json
<base>_all_extracted.json
<base>_reduction_log.json
<base>_all_extracted_filtered.json
<base>_all_extracted_removed_log.json
<base>_all_translated_<target>.json
<base>_captions_replaced_<target>.docx
logs/removed_emails.log
```

DOCX extraction entries generally use:

```json
{
  "context": "body.paragraph",
  "original": "Original text",
  "normalized": "normalized text"
}
```

DOCX translated entries add:

```json
{
  "translation": "Translated text"
}
```

Replacement matching uses normalized keys, context keys, and fuzzy matching
where appropriate. Icon replacement also preserves the `_ICONn_` token
positions so drawing XML can be restored around translated text.

## 10. DOCM Pipeline

Module:

```text
translation_release/docm_process.py
```

Class:

```text
DocmProcessPipeline
```

Direct dependencies:

- `docm_extract_icon_1.DocmIconExtractor`
- `docm_replace_icon_2.DocmIconReplacer`
- `docm_extract_all_3.DocmExtractorClean`
- `filter_all.FilterAllExtracted`
- `docm_caption_4.CleanCaptionReplacer`
- `docm_replace_all_5.DocmTranslator` as `DocmAllTranslator`
- `docm_emailurlcheck_6.process_docm_inplace`
- `translator.DeepLTranslator`
- `file_path_update.DocmRelinker`
- `api_key_provider.APIKeyProvider`
- `cleanup_manager.CleanupManager`

Pipeline flow:

```text
DocmProcessPipeline.run()
  1. Extract icons
       -> DocmIconExtractor(input_docm, icon_extracted_json).run()

  2. Translate icon-containing text
       -> DeepLTranslator.translate_json(icon_extracted_json, icon_translated_json)

  3. Replace icons
       -> DocmIconReplacer(input_docm, icon_translated_json, temp_working_icon.docm).run()

  4. Extract all text
       -> DocmExtractorClean(temp_working_icon.docm, all_extracted_json)
       -> convert_docm_to_docx()
       -> extract()
       -> reduce_by_icon_tokenized(icon_extracted_json)
       -> save_json()
       -> save_removal_log(reduced_log.json)
       -> cleanup_temp_docx()

  5. Filter text
       -> FilterAllExtracted(replacements_log, all_extracted_json, filtered_json, removed_log, 0.75)
       -> run()

  6. Translate filtered text
       -> DeepLTranslator.translate_json(filtered_json, all_translated_json)

  7. Replace captions
       -> CleanCaptionReplacer(temp_working_icon.docm, all_translated_json, temp_working_caption.docm)
       -> replace_captions()

  8. Replace final text
       -> DocmAllTranslator(temp_working_caption.docm, all_translated_json, temp_working_all.docm).run()

  9. Clean duplicated emails/URLs
       -> process_docm_inplace(temp_working_all.docm, removed_emails.log)
       -> temp_working_all.docm replaces final_docm

  10. Relink images
       -> DocmRelinker(final_docm, target_seg).relink_only_document_rels()

  11. Archive or cleanup artifacts
       -> move logs into logs/
       -> CleanupManager.finalize_process_folder(process_dir, archive_dir, cleanup_enabled)
```

Important DOCM artifact paths:

```text
temp_working_icon.docm
temp_working_caption.docm
temp_working_all.docm
<base>_icon_extracted.json
<base>_icon_translated_<target>.json
<base>_all_extracted.json
<base>_all_extracted_filtered.json
<base>_all_translated_<target>.json
reduced_log.json
<base>_all_extracted_removed_log.json
replacements_log.json
removed_emails.log
logs/
```

The DOCM pipeline uses Word COM conversion when it needs DOCX-compatible
processing. Macro-bearing output is restored to `.docm` at the end of the
replacement chain.

## 11. Shared Translation Engine

Module:

```text
translation_release/translator.py
```

Class:

```text
DeepLTranslator
```

Core dependency:

```text
deepl.Translator
```

Function dependency flow:

```text
DeepLTranslator.translate_json(input_json_path, output_json_path, skip_existing, print_perf)
  -> _load_items(input_json_path)
  -> optionally _load_items(output_json_path) for reuse map
  -> should_translate(original)
       -> is_meaningful_text(...)
       -> TOKEN_RE checks
  -> is_bad_translation(existing_translation, ...)
       -> is_effectively_untranslated(...)
       -> _looks_like_repairable_label(...)
       -> _compare_key(...)
  -> chunk_iterable(work_items, batch_size)
  -> ThreadPoolExecutor(max_workers)
       -> _safe_translate_batch(texts)
            -> protect_tokens(text)
            -> deepl.Translator.translate_text(...)
            -> restore_tokens(result.text)
  -> _repair_segment_translations(translated_items)
       -> _split_repair_segments(...)
       -> _segment_can_repair(...)
  -> _dump_items(output_json_path, translated_items, wrapper)
  -> print performance summary
```

Token preservation:

- Icon tokens matching `_ICONn_` are wrapped as XML tags before sending text to
  DeepL.
- DeepL is called with `tag_handling="xml"` and `ignore_tags=["keep"]`.
- Translated text is restored by removing the wrapper tags.

Batching:

- Default batch size is `100`.
- Default worker count is `4`.
- Failed batches fall back to original source text for that batch.

Reuse behavior:

- Existing translated output can be reused if `skip_existing=True`.
- Reuse is rejected when translations appear empty, broken, missing required
  icon tokens, or effectively untranslated for known repairable labels.

## 12. Extraction, Filtering, and Replacement Modules

### JSON modules

| Module | Main API | Role |
| --- | --- | --- |
| `json_extract.py` | `extract_strings_from_json`, `TranslationExtractor` | Walks nested JSON and creates translation items. |
| `json_replace.py` | `JSONTranslationApplier` | Applies translated strings back to original JSON by path. |
| `json_process.py` | `JsonProcessPipeline` | Orchestrates JSON extraction, translation, replacement, and archiving. |

### DOCX modules

| Module | Main API | Role |
| --- | --- | --- |
| `docx_extract_icon_1.py` | `DocxIconExtractor` | Extracts paragraphs containing drawings/images into icon-tokenized JSON. |
| `docx_replace_icon_2.py` | `DocxIconReplacer` | Replaces icon-tokenized text while preserving drawing XML. |
| `docx_extract_all_3.py` | `DocxExtractorClean` | Extracts remaining body/table/header/footer/shape text. |
| `docx_filter.py` | `DocxFilterAllExtracted` | Removes entries already handled by icon replacement. |
| `docx_caption_4.py` | `DocxCleanCaptionReplacer` | Replaces captions by normalized/fuzzy lookup. |
| `docx_replace_all_5.py` | `DocxTranslator` | Applies final translations to paragraphs, fields, headers, footers, tables, and text boxes. |
| `docx_emailurlcheck_6.py` | `process_docx_inplace` | Removes duplicated email and URL patterns from final output. |
| `docx_process.py` | `DocxProcessPipeline` | Orchestrates the full DOCX workflow. |

### DOCM modules

| Module | Main API | Role |
| --- | --- | --- |
| `docm_extract_icon_1.py` | `DocmIconExtractor` | Converts DOCM to temporary DOCX and extracts icon-tokenized content. |
| `docm_replace_icon_2.py` | `DocmIconReplacer` | Replaces icon-tokenized content and converts back to DOCM. |
| `docm_extract_all_3.py` | `DocmExtractorClean` | Converts DOCM to DOCX and extracts remaining text. |
| `filter_all.py` | `FilterAllExtracted` | Filters DOCM text entries already replaced through icon workflow. |
| `docm_caption_4.py` | `CleanCaptionReplacer` | Replaces DOCM captions. |
| `docm_replace_all_5.py` | `DocmTranslator` | Applies final translations and converts processed DOCX back to DOCM. |
| `docm_emailurlcheck_6.py` | `process_docm_inplace` | Removes duplicated email and URL patterns from final DOCM. |
| `docm_process.py` | `DocmProcessPipeline` | Orchestrates the full DOCM workflow. |

### Shared utility modules

| Module | Main API | Role |
| --- | --- | --- |
| `api_key_provider.py` | `APIKeyProvider.get_key` | Reads the DeepL API key from a configured local path. |
| `character_counter.py` | `CharacterCounter` | Counts translatable characters in JSON/DOCX/DOCM inputs for UI utility output. |
| `cleanup_manager.py` | `CleanupManager` | Deletes or archives artifacts and cleans owned Word/background processes. |
| `file_path_update.py` | `DocmRelinker` | Patches document relationship paths for language-specific image folders. |
| `glossary_manager.py` | `GlossaryManager` | Normalizes language codes and creates/reuses DeepL glossaries. |
| `TranslationLogger.py` | `TranslationLogger`, `LoggerWriter` | Redirects stdout/stderr to `translation_debug.log`. |
| `word_automation.py` | `create_word_application`, `open_word_document`, `quit_word_application` | Centralizes Word COM lifecycle management. |

### Legacy or standalone helper modules

| Module | Status / Role |
| --- | --- |
| `extraction.py` | Older extraction and DeepL JSON translator helper. Not the primary GUI pipeline. |
| `replace.py` | Older Word fuzzy replacer using COM and RapidFuzz. Not the primary DOCX pipeline. |
| `translator_old.py` | Previous DeepL translator implementation. Superseded by `translator.py`. |
| `test_docm.py` | Standalone DOCM pipeline test/helper with glossary utilities. Separate from `test_suite`. |

## 13. Local Module Dependency Map

The following list focuses on internal dependencies inside `translation_release`.
Most files also depend on standard library modules.

```text
ui_launcher.py
  -> translation_ui_full.run_translation_process
  -> CharacterCounter
  -> APIKeyProvider
  -> TranslationLogger
  -> CleanupManager

translation_ui_full.py
  -> DocxProcessPipeline
  -> DocmProcessPipeline
  -> JsonProcessPipeline
  -> GlossaryManager
  -> CleanupManager

json_process.py
  -> extract_strings_from_json
  -> DeepLTranslator
  -> JSONTranslationApplier
  -> APIKeyProvider
  -> CleanupManager

docx_process.py
  -> DocxIconExtractor
  -> DocxIconReplacer
  -> DocxExtractorClean
  -> DocxFilterAllExtracted
  -> DocxCleanCaptionReplacer
  -> DocxTranslator
  -> process_docx_inplace
  -> DeepLTranslator
  -> APIKeyProvider
  -> CleanupManager
  -> DocmRelinker

docm_process.py
  -> DocmIconExtractor
  -> DocmIconReplacer
  -> DocmExtractorClean
  -> FilterAllExtracted
  -> CleanCaptionReplacer
  -> DocmTranslator
  -> process_docm_inplace
  -> DeepLTranslator
  -> DocmRelinker
  -> APIKeyProvider
  -> CleanupManager

glossary_manager.py
  -> APIKeyProvider
  -> deepl
  -> pandas

cleanup_manager.py
  -> word_automation.kill_owned_word_processes

docx_extract_all_3.py
  -> word_automation.create_word_application
  -> word_automation.open_word_document
  -> word_automation.quit_word_application

docm_extract_all_3.py
  -> word_automation.create_word_application
  -> word_automation.open_word_document
  -> word_automation.quit_word_application

docx_emailurlcheck_6.py
  -> word_automation.create_word_application
  -> word_automation.open_word_document
  -> word_automation.quit_word_application

docm_emailurlcheck_6.py
  -> word_automation.create_word_application
  -> word_automation.open_word_document
  -> word_automation.quit_word_application

docx_caption_4.py
  -> word_automation.close_owned_document_if_open

docm_caption_4.py
  -> word_automation.close_owned_document_if_open

docm_replace_all_5.py
  -> word_automation.create_word_application
  -> word_automation.open_word_document
  -> word_automation.quit_word_application
  -> docx_replace_all_5.DocxTranslator
```

## 14. Function-Level Dependency Trees

### GUI translation command

```text
TranslatorUI.run_translation()
  -> get_selected_languages()
  -> get_source_language_code()
  -> APIKeyProvider.get_key()
  -> TranslationLogger(output_folder)
  -> threading.Thread(target=translation_worker)

translation_worker()
  -> for each selected target language
       -> callback_wrapper(current, total, desc)
       -> run_translation_process(...)
       -> queue status/progress/done/error events

poll_queue()
  -> Progressbar.maximum = total
  -> Progressbar.value = current
  -> update_status(desc)
  -> messagebox.showinfo/showerror as needed
```

### Orchestrator

```text
run_translation_process(...)
  -> GlossaryManager()
  -> normalize_target_code(target_lang)
  -> normalize_source_code(source_lang)
  -> resolve_glossary_id(...) when glossary is enabled
  -> build progress step list
  -> for each input file
       -> CleanupManager.snapshot_background_processes()
       -> extension dispatch:
            .json -> JsonProcessPipeline(...).run()
            .docx -> DocxProcessPipeline(...).run()
            .docm -> DocmProcessPipeline(...).run()
       -> CleanupManager.kill_background_processes(...)
  -> CleanupManager.finalize_stale_process_folders(...)
  -> finish_callback()
```

### JSON pipeline

```text
JsonProcessPipeline.run()
  -> _should_stop()
  -> progress_hook("Extracting JSON strings")
  -> extract()
       -> extract_strings_from_json()
  -> progress_hook("Translating JSON")
  -> translate()
       -> DeepLTranslator.translate_json()
  -> progress_hook("Applying translations")
  -> replace()
       -> JSONTranslationApplier.run()
  -> progress_hook("Archiving JSON files")
  -> archive()
       -> CleanupManager.finalize_process_folder()
```

### DOCX pipeline

```text
DocxProcessPipeline.run()
  -> _should_stop() before each phase
  -> _notify("Extracting icons")
       -> DocxIconExtractor.run()
  -> _notify("Translating icons")
       -> DeepLTranslator.translate_json()
  -> _notify("Replacing icons")
       -> DocxIconReplacer.run()
  -> _notify("Extracting text")
       -> DocxExtractorClean.extract()
       -> DocxExtractorClean.save_json()
       -> DocxExtractorClean.reduce_by_icon_tokenized()
       -> DocxExtractorClean.save_removal_log()
  -> _notify("Filtering text")
       -> DocxFilterAllExtracted.run()
  -> _notify("Translating text")
       -> DeepLTranslator.translate_json()
  -> _notify("Replacing captions")
       -> DocxCleanCaptionReplacer.replace_captions()
  -> _notify("Replacing final text")
       -> DocxTranslator.run()
       -> DocxTranslator.patch_side_doc_ids_inplace()
  -> _notify("Cleaning emails/URLs")
       -> process_docx_inplace()
  -> _notify("Relinking images")
       -> DocmRelinker.relink_only_document_rels()
  -> _notify("Archiving & logs")
       -> CleanupManager.finalize_process_folder()
```

### DOCM pipeline

```text
DocmProcessPipeline.run()
  -> _should_stop() before each phase
  -> _notify("Extracting icons")
       -> DocmIconExtractor.run()
  -> _notify("Translating icons")
       -> DeepLTranslator.translate_json()
  -> _notify("Replacing icons")
       -> DocmIconReplacer.run()
  -> _notify("Extracting text")
       -> DocmExtractorClean.convert_docm_to_docx()
       -> DocmExtractorClean.extract()
       -> DocmExtractorClean.reduce_by_icon_tokenized()
       -> DocmExtractorClean.save_json()
       -> DocmExtractorClean.save_removal_log()
       -> DocmExtractorClean.cleanup_temp_docx()
  -> _notify("Filtering text")
       -> FilterAllExtracted.run()
  -> _notify("Translating text")
       -> DeepLTranslator.translate_json()
  -> _notify("Replacing captions")
       -> CleanCaptionReplacer.replace_captions()
  -> _notify("Replacing final text")
       -> DocmTranslator.run()
  -> _notify("Cleaning emails/URLs")
       -> process_docm_inplace()
       -> replace temp output with final docm
  -> _notify("Relinking images")
       -> DocmRelinker.relink_only_document_rels()
  -> _notify("Archiving & logs")
       -> move logs into logs/
       -> CleanupManager.finalize_process_folder()
```

### Cleanup

```text
CleanupManager.finalize_process_folder(process_dir, archive_dir, cleanup_enabled)
  -> if cleanup_enabled:
       -> delete process_dir
       -> remove empty parent
  -> else if process_dir has content:
       -> move process_dir or its children into archive_dir
       -> remove empty process parent

CleanupManager.cleanup_after_error(output_dir, input_paths)
  -> collect roots from output folder and input parents
  -> delete known intermediate patterns
  -> preserve source input files
  -> preserve translation_debug.log
  -> delete output/process
  -> delete known temp files from system temp

CleanupManager.kill_background_processes(...)
  -> word_automation.kill_owned_word_processes()
  -> tasklist/taskkill for remaining configured process names when needed
```

## 15. External Dependencies

Declared in `Translation_Build_Ready/Requirements.txt`:

| Package | Used for |
| --- | --- |
| `deepl==1.17.0` | Text translation and glossary creation. |
| `pandas==2.2.2` | Reading and normalizing glossary spreadsheets. |
| `openpyxl==3.1.2` | Excel backend used by pandas. |
| `tqdm==4.66.2` | Console progress over extraction/replacement loops. |
| `pywin32>=307` | Microsoft Word COM automation. |
| `rapidfuzz==3.6.1` | Fuzzy matching in legacy and replacement helpers. |
| `fuzzywuzzy==0.18.0` | Declared legacy fuzzy matching dependency. |
| `requests==2.32.3` | Declared runtime dependency; not central in current pipeline flow. |
| `lxml==5.2.2` | XML parsing and editing inside DOCX/DOCM zip packages. |
| `python-docx==1.1.0` | Reading and writing Word document structures. |

Platform/runtime dependencies:

- Windows is assumed for full Word automation.
- Microsoft Word is required for COM-based DOCX/DOCM operations.
- DeepL API key is read from `C:\Program Files\DeeplApi\api_key_deepl.txt`
  by `APIKeyProvider`.

## 16. Test Suite Architecture

Module:

```text
Translation_Build_Ready/test_suite/scripts/run_release_tests.py
```

The test suite is intentionally outside `translation_release`. It imports the
release modules as a consumer would and writes its results under
`test_suite/results`.

Covered areas include:

- Python parse checks for all release files.
- Requirements importability.
- Third-party import declarations.
- Release module import checks.
- API surface inventory.
- Safe behavior tests for JSON extract/replace.
- Language normalizer checks.
- Cleanup manager checks.
- Token helper and translation repair helper checks.
- Word COM module static-safety checks.
- DOCX/DOCM XML helper checks.

The suite does not:

- open Microsoft Word,
- call DeepL,
- modify files inside `translation_release`.

## 17. Current Design Observations

These are architecture notes, not requested changes:

- The GUI and orchestrator use coarse progress phases. The translator itself
  prints performance summaries but does not report per-item progress to the UI.
- Stop handling is cooperative and phase-boundary based.
- DOCX and DOCM pipelines are similar, but separate modules duplicate some
  extraction/replacement concepts because DOCM needs macro-preserving
  conversion steps.
- Many modules support both package imports and direct-script fallback imports.
- Cleanup is centralized, but some modules still create local temporary files
  that the cleanup patterns must know about.
- Word automation ownership tracking is important because the app should avoid
  closing user-owned Word documents where possible.

## 18. Quick Reference: Main Call Chains

```text
GUI start:
run_gui.main
  -> launch_gui
  -> TranslatorUI

Translate button:
TranslatorUI.run_translation
  -> run_translation_process
  -> one of JsonProcessPipeline / DocxProcessPipeline / DocmProcessPipeline
  -> DeepLTranslator.translate_json
  -> CleanupManager.finalize_process_folder

JSON:
JsonProcessPipeline
  -> json_extract
  -> translator
  -> json_replace
  -> cleanup

DOCX:
DocxProcessPipeline
  -> docx_extract_icon_1
  -> translator
  -> docx_replace_icon_2
  -> docx_extract_all_3
  -> docx_filter
  -> translator
  -> docx_caption_4
  -> docx_replace_all_5
  -> docx_emailurlcheck_6
  -> file_path_update
  -> cleanup

DOCM:
DocmProcessPipeline
  -> docm_extract_icon_1
  -> translator
  -> docm_replace_icon_2
  -> docm_extract_all_3
  -> filter_all
  -> translator
  -> docm_caption_4
  -> docm_replace_all_5
  -> docm_emailurlcheck_6
  -> file_path_update
  -> cleanup
```

