import json
import re
import unicodedata
from pathlib import Path
from typing import Any, List, Tuple, Dict, Optional

PRESERVE_LINE_BREAKS = False
TRIM = True
UNICODE_FORM = "NFC"
SPACE_AROUND_PLACEHOLDERS = True

RE_HANDLEBARS = re.compile(r"\{\{\s*[^{}]+\s*\}\}")
RE_ICU        = re.compile(r"\{\s*[A-Za-z0-9_]+\s*,")
RE_DBLBRACE   = re.compile(r"\{\{|\}\}")

def normalize_text(
    s: str,
    preserve_line_breaks: bool = PRESERVE_LINE_BREAKS,
    trim: bool = TRIM,
    unicode_form: Optional[str] = UNICODE_FORM,
    space_around_placeholders: bool = SPACE_AROUND_PLACEHOLDERS,
) -> str:
    if unicode_form:
        s = unicodedata.normalize(unicode_form, s)

    if space_around_placeholders:
        def _pad(m):
            inner = re.sub(r"\s+", " ", m.group(0)[2:-2].strip())
            return "{{ " + inner + " }}"
        s = RE_HANDLEBARS.sub(_pad, s)
        s = re.sub(r"(\}\})", r" \1 ", s)
        s = re.sub(r"(\{\{)", r" \1 ", s)

    if preserve_line_breaks:
        s = s.replace("\r\n", "\n").replace("\r", "\n")
        s = re.sub(r"[ \t\f\v]+", " ", s)
        s = re.sub(r"\n{3,}", "\n\n", s)
        s = re.sub(r"[ \t]+\n", "\n", s)
        s = re.sub(r"\n[ \t]+", "\n", s)
        if trim:
            s = s.strip()
    else:
        s = re.sub(r"\s+", " ", s)
        if trim:
            s = s.strip()
    return s

class TranslationExtractor:
    def __init__(self, data: Any):
        self.data = data
        self.items: List[Tuple[str, str]] = []

    def run(self) -> List[Tuple[str, str]]:
        self._walk(self.data, "")
        return self.items

    def _walk(self, obj: Any, path: str):
        if isinstance(obj, dict):
            for k, v in obj.items():
                new_path = f"{path}.{k}" if path else k
                self._walk(v, new_path)
        elif isinstance(obj, list):
            for i, v in enumerate(obj):
                new_path = f"{path}[{i}]" if path else f"[{i}]"
                self._walk(v, new_path)
        elif isinstance(obj, str):
            norm = normalize_text(obj)
            if norm:
                self.items.append((path, norm))

def extract_strings_from_json(input_path: Path, output_path: Optional[Path] = None) -> Dict[str, Any]:
    with open(input_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    extractor = TranslationExtractor(data)
    pairs = extractor.run()

    result_items = [{"path": p, "text": t, "original": t} for (p, t) in pairs]

    result = {
        "source": str(input_path),
        "count": len(result_items),
        "items": result_items,
    }

    if output_path:
        with open(output_path, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
        print(f"✅ Wrote {len(result_items)} normalized entries to: {output_path}")

    return result


