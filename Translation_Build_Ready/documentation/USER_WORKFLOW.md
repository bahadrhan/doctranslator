# DocTranslator User Workflow

Primary launcher: `run_gui.py`

## Purpose

DocTranslator is a Windows desktop tool for translating document content with DeepL while preserving the structure of supported files. It is intended for `.docx`, `.docm`, and `.json` files.

The application provides a Tkinter GUI where a user selects source files, chooses one output folder, selects source and target languages, chooses glossary behavior, and starts the translation workflow. The program writes translated files to the output folder and manages temporary process artifacts according to the cleanup setting.

## GUI Overview

Run python documentation/create_pdfs.py with Pillow installed to generate the illustrated PDF guides.

The GUI contains these main areas:

- Input Files: choose one or more supported files.
- Output Folder: choose where translated files and logs should be written.
- Auto-clean artifacts: deletes intermediate process files when enabled.
- Source: choose the source language.
- Targets: select one or more target languages.
- Glossary Mode: choose None, Technical or Custom.
- Count Characters: estimate translatable character count for selected files.
- Progress and Status: follow the current translation step.
- Start Translation and Stop: start or request a cooperative stop.

## Before You Start

Make sure these requirements are ready:

- Windows operating system.
- Microsoft Word is required for legacy automation only.
- DeepL API key available at `C:\Program Files\DeeplApi\api_key_deepl.txt`.
- Network access to DeepL API.
- Input documents are closed in Microsoft Word before starting.

## Supported File Types

The file picker accepts:

- `.docx`
- `.docm`
- `.json`

Mixed file selections are allowed. The application automatically dispatches each file to the correct pipeline.

## Basic Workflow

1. Start the application.

   Run `run_gui.py` or launch the packaged executable if one was built from this project.

2. Choose input files.

   Click `Choose...` next to Input Files and select one or more `.docx`, `.docm`, or `.json` files.

3. Choose output folder.

   Click `Choose...` next to Output Folder and select a writable folder. Final translated files, logs, process data, and archives are created under this location.

4. Decide cleanup behavior.

   Keep `Auto-clean artifacts` enabled for normal production use. Disable it when a developer needs intermediate JSON, Word, or log files for debugging.

5. Select source language.

   The default source language is German. Choose the language that matches the original document text.

6. Select target languages.

   Select one or more target languages from the multi-select list. The app processes each selected target language in sequence.

7. Choose glossary mode.

   - None: translate without a DeepL glossary.
   - Technical uses glossary.xlsx from TRANSLATOR_GLOSSARY_DIR or the glossaries folder.
   - Custom lets you choose an Excel workbook.

8. Optional: count characters.

   Click `Count Characters` to estimate the amount of text that will be sent for translation. This can give idea about the translation cost for that file.

9. Start translation.

   Click `Start Translation`. The progress bar and status text show the current file, language, and phase.

10. Review output.

   When the completion dialog appears, open the output folder and review the generated translated files.

## Output Structure

For each input file and target language, final output is written in the selected output folder.

Typical final names:

- JSON: `<input_name>_<target>.json`
- DOCX: `<input_name>_<target>.docx`, or a source-language suffix is replaced when the naming pattern supports it.
- DOCM: `<input_name>_<target>.docm`, or a source-language suffix is replaced when the naming pattern supports it.

Default Word processing writes a .report.json file beside the translated document. Check the completed stages and review any unchanged text or changed numbers. The program validates the structure before publishing. Open the document in Word to check wording, page flow and field results.

Select the legacy Word automation checkbox for image relinking. JSON and legacy processing use the following folders.

```text
<output_folder>/
  process/
  archive/
  translation_debug.log
```

If auto-clean is enabled, process folders are deleted after successful processing. If auto-clean is disabled, process artifacts are moved to the archive folder.

## Stop Behavior

The Stop button requests a cooperative stop. The application checks the stop request between pipeline phases. A running DeepL request or Microsoft Word COM operation may finish its current operation before the stop takes effect.

After a stop, the application runs cleanup for intermediate artifacts while preserving useful logs.

## Troubleshooting

Use these checks first:

- Missing API key: confirm that `C:\Program Files\DeeplApi\api_key_deepl.txt` exists and contains a valid DeepL API key.
- Word errors: close all Word windows for the input files and try again.
- Glossary errors: try glossary mode None to confirm whether the issue is glossary-specific.
- Output errors: confirm the output folder is writable and not synchronized or locked by another process.
- Format errors: test a simple document with the same file type to separate document-specific formatting problems from general runtime problems.
- Disable auto-clean artifacts to check the translations word by word and how they are replaced in the file.
## What To Send To The Developer

When contacting the developer, include:

- Input file type: DOCX, DOCM, or JSON.
- Source and target languages.
- Glossary mode.
- Whether auto-clean was enabled.
- The `translation_debug.log` file from the output folder.
- A short description of the visible problem in the translated result.
- If possible, a sample file or a reduced copy that reproduces the problem.

<!-- pagebreak -->

# Limitation Page

This tool works with complex Microsoft Word and JSON structures, external APIs, Windows COM automation, and glossary files. Because of that, the translated output may contain mistakes in some cases.

Known limitation areas:

- Different documents can have unusual Word formatting, hidden XML structures, linked images, captions, fields, headers, footers, or macro behavior. Although most of the cases were covered, it may still have issues on edge cases.
- Windows updates can change Microsoft Word COM behavior, file locking, security prompts, or process handling.
- Format mismatch can occur when documents use unexpected language suffixes, unusual templates, broken relationships, embedded objects, or nonstandard JSON structures.
- DeepL API updates can change translation output, glossary behavior, supported languages, rate limits, or error responses.
- Glossary files must contain expected language columns and valid term pairs. They should be in certain format and structure.
- Stop is cooperative and may wait for the current DeepL or Word operation to finish.
- Automatic cleanup can remove intermediate files that would otherwise help debugging.
- Very large files can take a long time and may be affected by API quotas or network interruptions.

Please contact the developer if output is incorrect, if the workflow fails for a specific document, or if behavior changes after Windows, Microsoft Office, or DeepL API updates.
