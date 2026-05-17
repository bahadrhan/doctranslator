# DocTranslatorApp

## Overview

DocTranslatorApp is a Python-based translation tool developed mainly for translating macro-enabled Word documents (`.docm`) while preserving formatting, icons, images, and macro-related document structure as much as possible.

The tool also supports `.docx` document translation and JSON-based intermediate translation workflows. It is designed for cases where document layout, technical wording, glossary consistency, and file structure matter.

It provides:

* **Macro-enabled Word document translation support (`.docm`)**
* **Standard Word and linked docx document translation support (`.docx`)**
* **JSON-based intermediate translation workflow**
* **Format, icon, and image preservation**
* **Local glossary management**
* **Technical and marketing glossary modes**
* **Detailed progress tracking and logs**
* **DeepL API integration**

## Features

* Translate `.docm` macro-enabled Word files while keeping macros and document structure as safe as possible.
* Translate `.docx` Word documents while preserving formatting, icons, images, and layout.
* Extract document text into JSON for controlled intermediate processing.
* Use JSON archive files for intermediate translation steps and traceability.
* Manage glossaries locally for consistent technical or marketing terminology.
* Translate using the DeepL API with optional glossary support.
* Apply robust filtering and fuzzy-matching to reduce unwanted translation changes.
* Track translation progress through callbacks.
* Launch the application through a GUI using `ui_launcher.py` or `run_gui.py`.

## Requirements

The following libraries are required and are listed in `Requirements.txt`:

```text
pandas
requests
tqdm
lxml
python-docx
pywin32
deepl
fuzzywuzzy
rapidfuzz
```

## Support

For questions, setup issues, or path-related problems, contact:

```text
bahadrhancicek@gmail.com
```
