# Translation Release Test Suite

This folder contains tests for `Translation_Build_Ready/translation_release`.
The tests are intentionally isolated from the release logic folder.

Run:

```powershell
python Translation_Build_Ready\test_suite\scripts\run_release_tests.py
```

Results are written to:

- `Translation_Build_Ready/test_suite/results/latest_results.txt`
- `Translation_Build_Ready/test_suite/results/latest_results.json`
- `Translation_Build_Ready/test_suite/results/api_surface.json`

The suite checks:

- every Python file parses
- declared dependencies can be imported
- third-party imports are declared in `Requirements.txt`
- every release module imports
- every top-level function, class, and class method is visible and has an inspectable signature
- safe behavior for JSON extraction/replacement, filters, counters, token helpers, cleanup, language normalizers, and XML helpers

It does not open Microsoft Word, call DeepL, or modify files inside `translation_release`.
