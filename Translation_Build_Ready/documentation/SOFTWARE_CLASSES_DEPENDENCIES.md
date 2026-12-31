# DocTranslator Software Classes, Libraries, and Dependencies

Package version marker: `translation_release/_version.py` reports `v5:init.1.1`

## System Overview

The software is a Windows-oriented translation application. The runtime starts at `run_gui.py`, creates a Tkinter GUI, and delegates translation work to `translation_release.translation_ui_full.run_translation_process`.

The main processing model is:

```text
run_gui.py
  -> translation_release.ui_launcher.TranslatorUI
  -> translation_release.translation_ui_full.run_translation_process
  -> WordWorkflow for DOCX and DOCM by default
  -> JSON or legacy Word process pipeline
  -> DeepLTranslator
  -> replacement and cleanup modules
```

Supported file families:

- JSON files use `JsonProcessPipeline`.
- Default DOCX and DOCM processing uses WordWorkflow.
- Legacy DOCX files use `DocxProcessPipeline`.
- Legacy DOCM files use `DocmProcessPipeline`.

### Default Word processing

The GUI and translate_word.py use WordWorkflow in word_workflow.py. The headless entry point supports offline planning, bounded samples, multiple targets and JSON results. See README.md for commands.

The workers in word_agents.py inventory the Word XML, plan unique requests and protect embedded objects. DeepL returns translated text. The coordinator checks coverage and records items for language review. A verifier reopens the temporary candidate, compares permitted XML edits and checks unchanged package parts before publication. This path does not use Word COM or intermediate translation archives.

### Legacy processing


## Runtime Entry Points

### `run_gui.py`

Main functions:

- `clean_win32com_cache()`: removes generated `win32com` cache files.
- `rebuild_win32com_cache()`: rebuilds the COM support cache.
- `launch_gui()`: creates the Tk root window and instantiates `TranslatorUI`.
- `main()`: configures logging, enables multiprocessing freeze support, refreshes COM cache, and starts the GUI.

Important dependency:

- `win32com.client` from `pywin32` is required for COM cache management and Word automation.

### `translation_release/ui_launcher.py`

Main classes:

- `DarkSoftTheme`: configures Tk and ttk styles.
- `TranslatorUI`: builds and operates the GUI.

`TranslatorUI` responsibilities:

- File selection.
- Output folder selection.
- Source language and target language selection.
- Glossary mode selection.
- Custom glossary file selection.
- Character counting.
- Background translation thread management.
- Queue-based GUI updates.
- Progress and status display.
- Stop handling and cleanup after stop.

Important methods:

- `select_input_files()`
- `select_output_folder()`
- `select_custom_glossary()`
- `count_characters()`
- `get_selected_languages()`
- `get_source_language_code()`
- `run_translation()`
- `stop_translation()`
- `_cleanup_on_stop()`

Threading model:

```text
GUI thread
  -> Start Translation
  -> background translation_worker thread
  -> queue events back to GUI
  -> poll_queue updates widgets and dialogs
```

## Translation Orchestrator

### `translation_release/translation_ui_full.py`

Main function:

```python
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

- Validate glossary mode.
- Normalize source and target language codes through `GlossaryManager`.
- Resolve DeepL glossary id when glossary mode is enabled.
- Build progress phases.
- Dispatch files by extension.
- Snapshot background processes before file processing.
- Call cleanup after success, stop, or error.
- Finalize stale process folders.

Dispatch map:

```text
.json -> JsonProcessPipeline
.docx -> DocxProcessPipeline
.docm -> DocmProcessPipeline
other -> unsupported status message
```

## JSON Pipeline

### `translation_release/json_process.py`

Main class:

- `JsonProcessPipeline`

Direct internal dependencies:

- `json_extract.extract_strings_from_json`
- `translator.DeepLTranslator`
- `json_replace.JSONTranslationApplier`
- `api_key_provider.APIKeyProvider`
- `cleanup_manager.CleanupManager`

Pipeline flow:

```text
JsonProcessPipeline.run()
  -> extract()
  -> translate()
  -> replace()
  -> archive()
```

### `translation_release/json_extract.py`

Main APIs:

- `normalize_text(...)`
- `TranslationExtractor`
- `extract_strings_from_json(...)`

Role:

- Walks nested JSON data.
- Extracts meaningful strings.
- Emits translation items containing path and text metadata.

### `translation_release/json_replace.py`

Main class:

- `JSONTranslationApplier`

Role:

- Loads translated entries.
- Builds a path-to-translation map.
- Replaces original JSON string values by exact or simplified path.

## DOCX Pipeline

### `translation_release/docx_process.py`

Main class:

- `DocxProcessPipeline`

Direct internal dependencies:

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
  -> extract icon text
  -> translate icon text
  -> replace icon text while preserving drawings
  -> extract remaining text
  -> filter entries already handled by icon workflow
  -> translate remaining text
  -> replace captions
  -> replace final document text
  -> clean duplicated emails and URLs
  -> relink language-specific document relationships
  -> archive or delete process artifacts
```

DOCX module roles:

| Module | Main API | Role |
| --- | --- | --- |
| `docx_extract_icon_1.py` | `DocxIconExtractor` | Extracts text around drawings/images into icon-tokenized JSON. |
| `docx_replace_icon_2.py` | `DocxIconReplacer` | Replaces icon-tokenized text and restores drawing XML. |
| `docx_extract_all_3.py` | `DocxExtractorClean` | Extracts body, table, header, footer, and shape text. |
| `docx_filter.py` | `DocxFilterAllExtracted` | Removes entries already handled by icon replacement. |
| `docx_caption_4.py` | `DocxCleanCaptionReplacer` | Replaces captions using normalized and fuzzy matching. |
| `docx_replace_all_5.py` | `DocxTranslator` | Applies translated text to paragraphs, fields, tables, headers, footers, and text boxes. |
| `docx_emailurlcheck_6.py` | `process_docx_inplace` | Removes duplicated email and URL fragments. |

## DOCM Pipeline

### `translation_release/docm_process.py`

Main class:

- `DocmProcessPipeline`

Direct internal dependencies:

- `docm_extract_icon_1.DocmIconExtractor`
- `docm_replace_icon_2.DocmIconReplacer`
- `docm_extract_all_3.DocmExtractorClean`
- `filter_all.FilterAllExtracted`
- `docm_caption_4.CleanCaptionReplacer`
- `docm_replace_all_5.DocmTranslator`
- `docm_emailurlcheck_6.process_docm_inplace`
- `translator.DeepLTranslator`
- `file_path_update.DocmRelinker`
- `api_key_provider.APIKeyProvider`
- `cleanup_manager.CleanupManager`

Pipeline flow:

```text
DocmProcessPipeline.run()
  -> extract icon text
  -> translate icon text
  -> replace icon text
  -> convert DOCM/DOCX as needed for processing
  -> extract remaining text
  -> filter entries already handled by icon workflow
  -> translate remaining text
  -> replace captions
  -> replace final document text
  -> clean duplicated emails and URLs
  -> relink language-specific document relationships
  -> archive or delete process artifacts
```

DOCM module roles:

| Module | Main API | Role |
| --- | --- | --- |
| `docm_extract_icon_1.py` | `DocmIconExtractor` | Converts DOCM to temporary DOCX and extracts icon-tokenized content. |
| `docm_replace_icon_2.py` | `DocmIconReplacer` | Replaces icon-tokenized content and converts back to DOCM. |
| `docm_extract_all_3.py` | `DocmExtractorClean` | Converts DOCM to DOCX and extracts remaining text. |
| `filter_all.py` | `FilterAllExtracted` | Filters DOCM entries already covered by icon replacement. |
| `docm_caption_4.py` | `CleanCaptionReplacer` | Replaces DOCM captions. |
| `docm_replace_all_5.py` | `DocmTranslator` | Applies final text replacement and preserves macro document output. |
| `docm_emailurlcheck_6.py` | `process_docm_inplace` | Removes duplicated email and URL fragments. |

## Translation Engine

### `translation_release/translator.py`

Main class:

- `DeepLTranslator`

Important helpers:

- `is_meaningful_text(...)`
- `is_effectively_untranslated(...)`
- `is_bad_translation(...)`
- `should_translate(...)`
- `protect_tokens(...)`
- `restore_tokens(...)`
- `restore_electrical_supply_prefixes(...)`

Main method:

- `translate_json(...)`

Responsibilities:

- Load translation JSON items.
- Skip items that should not be translated.
- Reuse valid existing translations when requested.
- Preserve icon tokens such as `_ICON1_` by wrapping them before DeepL calls.
- Translate in batches through `deepl.Translator`.
- Repair known segment-level translation issues.
- Write translated JSON output.

Batching defaults:

- Batch size: 100.
- Worker count: 4.
- Failed batches fall back to original text for that batch.

## Glossary and API Key Services

### `translation_release/api_key_provider.py`

Main class:

- `APIKeyProvider`

Role:

- Reads the DeepL API key from `C:\Program Files\DeeplApi\api_key_deepl.txt`.
- Exits with a clear error if the key file is missing.
- API key is installed from Baramundi, if not exist, contact IT.

### `translation_release/glossary_manager.py`

Main class:

- `GlossaryManager`

Responsibilities:

- Normalize language codes for DeepL.
- Map language names and language columns.
- Build glossary entries from Excel files.
- Create or reuse DeepL glossaries.
- Cache glossary ids by file hash, source code, and target code.
- Delete managed glossaries when required by DeepL glossary limits.

External dependencies:

- `pandas`
- `openpyxl`
- `deepl`

## Cleanup, Logging, and Word Automation

### `translation_release/cleanup_manager.py`

Main class:

- `CleanupManager`

Responsibilities:

- Snapshot background processes.
- Kill owned Word/background processes where appropriate.
- Delete or archive process artifacts.
- Clean after error.
- Clean after user stop.
- Finalize stale process folders.

### `translation_release/TranslationLogger.py`

Main classes:

- `LoggerWriter`
- `TranslationLogger`

Role:

- Configures `translation_debug.log` in the selected output folder.
- Redirects stdout and stderr into logging.

### `translation_release/word_automation.py`

Main functions:

- `create_word_application(...)`
- `open_word_document(...)`
- `quit_word_application(...)`
- `close_owned_document_if_open(...)`
- `kill_owned_word_processes(...)`
- Word application and document ownership tracking helpers.

Role:

- Centralizes Microsoft Word COM lifecycle handling.
- Tries to avoid closing user-owned Word documents.
- Provides cleanup hooks used by extraction, replacement, and email/URL cleanup modules.
- The reason of it is to clean up back process, avoid freeze and making it available to open file during tranlation process.

## Character Counting

### `translation_release/character_counter.py`

Main class:

- `CharacterCounter`

Role:

- Counts translatable characters in `.json`, `.docx`, and `.docm` files.
- For Word files, reads `word/document.xml` inside the zipped document package.

## Relationship Relinking

### `translation_release/file_path_update.py`

Main class:

- `DocmRelinker`

Role:

- Updates document relationship targets so language-specific paths point at the correct translated segment.
- Used by both DOCX and DOCM pipelines.

## Legacy and Helper Modules

These modules exist in the release folder but are not the primary GUI pipeline:

| Module | Role |
| --- | --- |
| `extraction.py` | Older extraction and DeepL JSON helper. |
| `replace.py` | Older Word fuzzy replacement helper. |
| `translator_old.py` | Previous translator implementation. |
| `test_docm.py` | Standalone DOCM test/helper script. |
| `inspect_docx_runs.py` | Diagnostic helper for paragraph runs. |
| `deepl_glossary_deleter.py` | Utility for listing and deleting DeepL glossaries. |

## Declared Third-Party Dependencies

Declared in `Requirements.txt`:

| Package | Version | Used for |
| --- | --- | --- |
| `deepl` | `1.17.0` | Text translation and DeepL glossary creation. |
| `pandas` | `2.2.2` | Reading and normalizing glossary spreadsheets. |
| `openpyxl` | `3.1.2` | Excel backend for pandas `.xlsx` support. |
| `tqdm` | `4.66.2` | Console progress for extraction and replacement loops. |
| `pywin32` | `>=307` | Microsoft Word COM automation and win32com cache support. |
| `rapidfuzz` | `3.6.1` | Fuzzy matching in legacy and replacement helpers. |
| `fuzzywuzzy` | `0.18.0` | Fuzzy matching in icon replacement modules. |
| `requests` | `2.32.3` | Declared dependency; not central in the current primary pipeline. |
| `lxml` | `5.2.2` | XML parsing and editing inside DOCX/DOCM packages. |
| `python-docx` | `1.1.0` | Reading and writing Word document structures. |

Additional standard library usage includes `json`, `os`, `pathlib`, `zipfile`, `tempfile`, `shutil`, `subprocess`, `threading`, `queue`, `logging`, `re`, `time`, `hashlib`, `csv`, `uuid`, `gc`, `html`, `difflib`, `unicodedata`, `collections`, `itertools`, `concurrent.futures`, and `xml.etree.ElementTree`.

## Platform Dependencies

The full application depends on:

- Windows.
- Microsoft Word installed and available through COM automation.
- DeepL API availability and a valid API key.
- Access to glossary files when glossary mode is Custom.
- Writable output folder.

## Build and Packaging Files

| File | Role |
| --- | --- |
| `build_translation_full.bat` | Batch script for version bumping and PyInstaller build. |
| `DocTranslatorApp.spec` | PyInstaller spec file. |
| `version.txt` | Build version file, currently `2.1.2`. |
| `version_history.txt` | Build history notes. |
| `version_info.txt` | Windows executable version metadata for PyInstaller. |

## Test Suite

The repository contains `test_suite/scripts/run_release_tests.py` and related test documentation.

The suite checks:

- Python parse/import behavior.
- Requirements importability.
- Release module imports.
- API surface inventory.
- JSON extraction and replacement behavior.
- Language normalization.
- Cleanup manager behavior.
- Token helper and translation repair helpers.
- Static safety around Word COM modules.
- DOCX/DOCM XML helper behavior.

The suite does not call DeepL, open Microsoft Word, or modify release modules.

## Main Dependency Chains

GUI translation command:

```text
TranslatorUI.run_translation()
  -> APIKeyProvider.get_key()
  -> TranslationLogger(output_folder)
  -> background translation_worker
  -> run_translation_process(...)
```

Orchestrator:

```text
run_translation_process(...)
  -> GlossaryManager
  -> CleanupManager.snapshot_background_processes()
  -> JsonProcessPipeline or DocxProcessPipeline or DocmProcessPipeline
  -> CleanupManager.kill_background_processes()
  -> CleanupManager.finalize_stale_process_folders()
```

JSON:

```text
JsonProcessPipeline
  -> json_extract
  -> DeepLTranslator
  -> json_replace
  -> CleanupManager
```

DOCX:

```text
DocxProcessPipeline
  -> docx_extract_icon_1
  -> DeepLTranslator
  -> docx_replace_icon_2
  -> docx_extract_all_3
  -> docx_filter
  -> DeepLTranslator
  -> docx_caption_4
  -> docx_replace_all_5
  -> docx_emailurlcheck_6
  -> file_path_update
  -> CleanupManager
```

DOCM:

```text
DocmProcessPipeline
  -> docm_extract_icon_1
  -> DeepLTranslator
  -> docm_replace_icon_2
  -> docm_extract_all_3
  -> filter_all
  -> DeepLTranslator
  -> docm_caption_4
  -> docm_replace_all_5
  -> docm_emailurlcheck_6
  -> file_path_update
  -> CleanupManager
```
