# DocTranslator

Translate DOCX and DOCM with DeepL from a Windows desktop or from a script. The desktop also supports JSON. Use Python 3.11 and run the commands below from the repository root.

```powershell
cd Translation_Build_Ready
python -m pip install -r Requirements.txt
python run_gui.py
```

Key lookup checks DEEPL_API_KEY, then DEEPL_API_KEY_FILE. With neither set, it checks config/api_key_deepl.txt and then `C:\Program Files\DeeplApi\api_key_deepl.txt`. Keep this file private and outside the project. The Word CLI only needs deepl and lxml. Word automation requires Microsoft Word and is optional.

## Automation

```powershell
python translate_word.py guide_DE.docm --source DE --target EN-GB FR --output out --sample-chars 215 --dry-run
python translate_word.py guide_DE.docm --source DE --target EN-GB FR --output out --sample-chars 215
```

A dry run inventories text without calling DeepL. The sample option chooses up to 12 groups with varied Word structures. Its limit counts unique source characters per target, including internal icon markers. XML escaping and transport markup are separate. Sample files end in .sample.docm or .sample.docx and contain mostly untranslated content. Omit both flags to translate all eligible spans. Use --glossary-id for an existing DeepL glossary. The GUI defaults to no glossary and accepts a custom Excel spreadsheet. Technical mode reads glossary.xlsx from TRANSLATOR_GLOSSARY_DIR or the glossaries directory under Translation_Build_Ready.

Each target produces one JSON result on stdout, or an error on stderr. A failed target makes the exit code nonzero. A live run writes a .report.json next to the intended output. Read the status and completed stages before using the document. Failed or cancelled jobs can leave an older output in place. Successful runs replace the same output name. Use separate output folders for files with the same base name.

## Word workflow

The coordinator in translation_release/word_workflow.py controls deterministic workers in word_agents.py. No extra model service or agent framework is required.

1. Inventory the Word package, including headers, footers, footnotes, endnotes, comments, tables and nested text boxes. Reject duplicate parts and package signatures.
2. Select text spans, preserving surrounding spaces, recognized URLs, emails, identifiers and placeholders. Deduplicate identical requests.
3. Translate batches through DeepL. Preserve a placeholder when a parenthesized inline icon separates two text groups.
4. Reject missing or empty responses and broken icon markers. Flag unchanged text and changed numbers for review. Node numbers in reports are zero-based w:t positions within a part.
5. Write a temporary candidate. Adjacent runs of identical formatting can share translated text in the first run.
6. Reopen the ZIP, check integrity, compare touched XML with the expected edits and require every untouched part, including macros and media, to match byte for byte.
7. Publish the checked candidate. A review status means the file passed structural verification but needs a text check.

Verification covers structure and selected text. It cannot certify meaning, pagination or field refresh behavior. Review split phrases, technical terminology, and layout in Word before distribution. Field instructions stay intact and Word may regenerate displayed results. Only WordprocessingML text nodes in supported stories are translated. Embedded files, charts, image text and isolated single letters are outside scope. Use the legacy GUI checkbox for the earlier image relinking and archive workflow. JSON and legacy processing have separate checks.

## Tests and build

```powershell
python -m unittest discover -s test_suite/scripts
python test_suite/scripts/run_release_tests.py
python -m PyInstaller --noconfirm DocTranslatorApp.spec
```

Tests run offline. The optional local DOCM fixture remains outside version control. The executable is written to dist. Keep source documents, output samples, secrets and build products out of commits.

Developed by Bahadirhan Cicek.
