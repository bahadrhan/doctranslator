#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Standalone test class for the DOCM translation pipeline — with optimized glossary handling.
- Uses APIKeyProvider.get_key() to obtain the DeepL API key.
- Creates a DeepL glossary from a multilingual Excel file only when a key is available.
- Caches glossary_id by (file content hash + source_code + target_code) to avoid re-creation.
- If no key is available, runs without a glossary (translator will still work).

Flow:
extract icons → translate icons → replace → extract all → filter → translate → captions → replace all → cleanup/relink.
"""

from __future__ import annotations
import sys
import os
import json
import time
import hashlib
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple

import pandas as pd  # for Excel glossary

# --- allow both "package mode" and "flat folder" imports ---
HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

try:
    from .docm_process import DocmProcessPipeline  # package mode
except Exception:
    from docm_process import DocmProcessPipeline   # flat-folder mode

# Key provider (required)
try:
    from api_key_provider import APIKeyProvider
except Exception as e:
    raise RuntimeError("api_key_provider.py with class APIKeyProvider is required next to this script.") from e

# DeepL only required when actually creating a glossary
try:
    import deepl
except Exception:
    deepl = None


# =========================
# Language normalization (same as before)
# =========================
def get_lang_map():
    return {
        "Arabic": "AR", "Arabisch": "AR", "العربية": "AR",
        "Bulgarian": "BG", "Bulgarisch": "BG", "български": "BG",
        "Czech": "CS", "Tschechisch": "CS", "čeština": "CS",
        "Danish": "DA", "Dänisch": "DA", "dansk": "DA",
        "German": "DE", "Deutsch": "DE", "Deutsch (Deutschland)": "DE",
        "Greek": "EL", "Griechisch": "EL", "Ελληνικά": "EL",
        "English": "EN-GB", "Englisch": "EN-GB", "Britisches Englisch": "EN-GB",
        "English (US)": "EN-US", "English (American)": "EN-US", "Amerikanisches Englisch": "EN-US",
        "Spanish": "ES", "Spanisch": "ES", "Español": "ES", "Espanol": "ES",
        "Spanish (Latin American)": "ES-419", "Lateinamerikanisches Spanisch": "ES-419", "Español latinoamericano": "ES-419",
        "Estonian": "ET", "Estnisch": "ET", "eesti": "ET",
        "Finnish": "FI", "Finnisch": "FI", "suomi": "FI",
        "French": "FR", "Französisch": "FR", "Français": "FR",
        "Hebrew": "HE", "Hebräisch": "HE", "עברית": "HE",
        "Hungarian": "HU", "Ungarisch": "HU", "magyar": "HU",
        "Indonesian": "ID", "Indonesisch": "ID", "Bahasa Indonesia": "ID",
        "Italian": "IT", "Italienisch": "IT", "Italiano": "IT",
        "Japanese": "JA", "Japanisch": "JA", "日本語": "JA",
        "Korean": "KO", "Koreanisch": "KO", "한국어": "KO",
        "Lithuanian": "LT", "Litauisch": "LT", "lietuvių": "LT",
        "Latvian": "LV", "Lettisch": "LV", "latviešu": "LV",
        "Norwegian": "NB", "Norwegian Bokmål": "NB", "Norwegisch": "NB", "Bokmål": "NB",
        "Dutch": "NL", "Niederländisch": "NL", "Nederlands": "NL",
        "Polish": "PL", "Polnisch": "PL", "polski": "PL",
        "Portuguese": "PT", "Portugiesisch": "PT", "Português": "PT",
        "Portuguese (Brazil)": "PT-BR", "Brasilianisches Portugiesisch": "PT-BR", "Português (Brasil)": "PT-BR",
        "Portuguese (Portugal)": "PT-PT", "Portugiesisch (Portugal)": "PT-PT", "Português (Portugal)": "PT-PT",
        "Romanian": "RO", "Rumänisch": "RO", "română": "RO",
        "Russian": "RU", "Russisch": "RU", "русский": "RU",
        "Slovak": "SK", "Slowakisch": "SK", "slovenčina": "SK",
        "Slovenian": "SL", "Slowenisch": "SL", "slovenščina": "SL",
        "Swedish": "SV", "Schwedisch": "SV", "svenska": "SV",
        "Thai": "TH", "Thailändisch": "TH", "ไทย": "TH",
        "Turkish": "TR", "Türkisch": "TR", "Türkçe": "TR",
        "Ukrainian": "UK", "Ukrainisch": "UK", "українська": "UK",
        "Vietnamese": "VI", "Vietnamesisch": "VI", "Tiếng Việt": "VI",
        "Chinese": "ZH", "Chinesisch": "ZH", "中文": "ZH",
        "Chinese (Simplified)": "ZH-HANS", "Vereinfachtes Chinesisch": "ZH-HANS", "简体中文": "ZH-HANS",
        "Chinese (Traditional)": "ZH-HANT", "Traditionelles Chinesisch": "ZH-HANT", "繁體中文": "ZH-HANT",
    }

def get_code_to_column_name():
    return {
        "EN-GB": "English",
        "EN-US": "English (US)",
        "DE": "Deutsch",
        "FR": "Français",
        "IT": "Italiano",
        "ES": "Español",
        "ES-419": "Español Latinoamericano",
        "NL": "Nederlands",
        "PL": "Polski",
        "PT-PT": "Português (Portugal)",
        "PT-BR": "Português (Brasil)",
        "RU": "Русский",
        "KO": "한국어",
        "JA": "日本語",
        "ZH": "中文",
        "ZH-HANS": "简体中文",
        "ZH-HANT": "繁體中文",
    }

def normalize_base(x: str, lang_map: dict) -> str:
    if not isinstance(x, str):
        return ""
    s = x.strip()
    code = lang_map.get(s, s)
    u = str(code).upper()
    alias = {"PT": "PT-PT", "ZH-CN": "ZH-HANS", "ZH-TW": "ZH-HANT"}
    return alias.get(u, u)

def normalize_source_code(x: str, lang_map: dict) -> str:
    base = normalize_base(x, lang_map)
    if base in ("EN", "EN-GB", "EN-US"):
        return "EN"
    return base

def normalize_target_code(x: str, lang_map: dict) -> str:
    base = normalize_base(x, lang_map)
    if base == "EN":
        return "EN-GB"
    if base in ("EN-GB", "EN-US"):
        return base
    return base


# =========================
# Glossary creation from Excel (optimized + cached)
# =========================
def _sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()

def _file_hash(p: Path) -> str:
    try:
        return _sha256_bytes(p.read_bytes())
    except Exception:
        return "nohash"

def _normalize_df(df: pd.DataFrame) -> pd.DataFrame:
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")]
    df = df.dropna(axis=1, how="all")
    df = df.map(lambda x: "" if pd.isna(x) else str(x).strip())
    df = df.replace("", pd.NA).dropna(how="all").fillna("")
    return df

def _detect_column(columns: List[str], want_code: str, lang_map: dict) -> Optional[str]:
    code_to_col = get_code_to_column_name()
    if want_code in code_to_col:
        name = code_to_col[want_code]
        if name in columns:
            return name
    def col_code(col_name: str) -> str:
        return normalize_base(col_name, lang_map)
    for col in columns:
        if col_code(col) == want_code:
            return col
    return None

def build_entries_from_excel(
    xlsx_path: Path,
    source_lang: str,
    target_lang: str
) -> Tuple[Dict[str, str], str, str]:
    lang_map = get_lang_map()
    source_code = normalize_source_code(source_lang, lang_map)
    target_code = normalize_target_code(target_lang, lang_map)

    df = pd.read_excel(str(xlsx_path), header=0)
    df = _normalize_df(df)
    columns = [str(c) for c in df.columns.tolist()]

    source_col = _detect_column(columns, source_code, lang_map)
    if source_col is None and source_code == "EN":
        for guess in ("EN-GB", "EN-US"):
            c = _detect_column(columns, guess, lang_map)
            if c:
                source_col = c
                break
    if not source_col:
        raise RuntimeError(f"No glossary column for source language '{source_lang}' ({source_code}).")

    target_col = _detect_column(columns, target_code, lang_map)
    if not target_col:
        raise RuntimeError(f"No glossary column for target language '{target_lang}' ({target_code}).")

    src_terms = df[source_col].astype(str).tolist()
    tgt_terms = df[target_col].astype(str).tolist()

    entries: Dict[str, str] = {}
    for s, t in zip(src_terms, tgt_terms):
        s2, t2 = s.strip(), t.strip()
        if not s2 or not t2:
            continue
        entries[s2] = t2

    if not entries:
        raise RuntimeError(f"Glossary for '{target_lang}' is empty in '{xlsx_path}'.")
    return entries, source_code, target_code

def create_or_reuse_glossary_from_excel(
    output_dir: Path,
    glossary_xlsx: Path,
    source_lang: str,
    target_lang: str,
    deepl_api_key: Optional[str],
    glossary_name_prefix: str = "DOCM-Auto",
) -> Optional[str]:
    if deepl is None:
        print("[glossary] deepl SDK not available; running without glossary.")
        return None
    if not glossary_xlsx.exists():
        print(f"[glossary] Excel not found: {glossary_xlsx} — running without glossary.")
        return None
    if not deepl_api_key:
        print("[glossary] No API key available; running without glossary.")
        return None

    cache_path = output_dir / "glossary_cache.json"
    try:
        cache: Dict[str, str] = json.loads(cache_path.read_text(encoding="utf-8")) if cache_path.exists() else {}
    except Exception:
        cache = {}

    file_hash = _file_hash(glossary_xlsx)

    # Build entries (also yields normalized codes)
    try:
        entries, source_code, target_code = build_entries_from_excel(glossary_xlsx, source_lang, target_lang)
    except Exception as e:
        print(f"[glossary] {e} — running without glossary.")
        return None

    # Stable cache key
    key = f"{glossary_xlsx.resolve()}|{file_hash}|{source_code}|{target_code}"

    # Reuse cached id if present
    cached_id = cache.get(key)
    if cached_id:
        print(f"[glossary] Using cached glossary_id: {cached_id}  ({source_code}→{target_code})")
        return cached_id

    # Create glossary
    try:
        translator = deepl.Translator(deepl_api_key)
        name = f"{glossary_name_prefix}-{source_code}-{target_code}-{int(time.time())}"
        glossary = translator.create_glossary(
            name=name,
            source_lang=source_code,
            target_lang=target_code,
            entries=entries,
        )
        glossary_id = glossary.glossary_id
        print(f"[glossary] Created: {name} → {glossary_id}  ({source_code}→{target_code})")

        cache[key] = glossary_id
        cache_path.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
        return glossary_id
    except Exception as e:
        print(f"[glossary] Failed to create glossary: {e} — running without glossary.")
        return None


# =========================
# Test Harness
# =========================
class DocmPipelineTest:
    """
    Minimal harness around DocmProcessPipeline for quick, repeatable tests.
    """

    # ---------- EDIT THESE DEFAULTS ----------
    SAMPLE_ROOT = Path(__file__).resolve().parents[1] / "samples" / "docm"
    CONFIG = {
        "source_lang": "DE",
        "target_lang": "EN-GB",
        "output_folder": str(SAMPLE_ROOT / "output"),
        "input_files": [
            str(SAMPLE_ROOT / "input.docm")
        ],

        # Pipeline toggles
        "skip_existing": True,
        "verbose": True,

        # Glossary handling
        "glossary_id": None,   # set this to a fixed DeepL glossary id to skip Excel creation
        "glossary_excel": str(SAMPLE_ROOT / "glossary_technical.xlsx"),
        "create_glossary_from_excel": True,

        # Name prefix for new glossaries
        "glossary_name_prefix": "DOCM-Auto",
    }
    # ----------------------------------------

    def __init__(
        self,
        source_lang: str,
        target_lang: str,
        output_folder: str,
        input_files: List[str],
        skip_existing: bool = True,
        verbose: bool = True,
        glossary_id: Optional[str] = None,
        glossary_excel: Optional[str] = None,
        create_glossary_from_excel: bool = False,
        glossary_name_prefix: str = "DOCM-Auto",
    ) -> None:
        self.source_lang = source_lang
        self.target_lang = target_lang
        self.output_dir = Path(output_folder).resolve()
        self.input_files = [str(Path(p).resolve()) for p in input_files]
        self.skip_existing = skip_existing
        self.verbose = verbose

        self.glossary_id = glossary_id
        self.glossary_excel = Path(glossary_excel).resolve() if glossary_excel else None
        self.create_glossary_from_excel = create_glossary_from_excel
        self.glossary_name_prefix = glossary_name_prefix

    # ---------- convenience constructor from CONFIG ----------
    @classmethod
    def from_config(cls, cfg: Dict[str, Any] | None = None) -> "DocmPipelineTest":
        data = dict(cls.CONFIG if cfg is None else cfg)
        return cls(
            source_lang=data["source_lang"],
            target_lang=data["target_lang"],
            output_folder=data["output_folder"],
            input_files=data["input_files"],
            skip_existing=data.get("skip_existing", True),
            verbose=data.get("verbose", True),
            glossary_id=data.get("glossary_id"),
            glossary_excel=data.get("glossary_excel"),
            create_glossary_from_excel=data.get("create_glossary_from_excel", False),
            glossary_name_prefix=data.get("glossary_name_prefix", "DOCM-Auto"),
        )

    # ---------- main entry ----------
    def run(self) -> Dict[str, Dict[str, str]]:
        """
        Runs the pipeline for each input DOCM file.
        Returns: { input_file: { 'final_docm': ..., 'archive_dir': ..., 'logs_dir': ... } }
        """
        self._print_header()

        self.output_dir.mkdir(parents=True, exist_ok=True)
        if not self.input_files:
            raise RuntimeError("No input files configured.")

        # Resolve glossary ID (fixed → or create/reuse from Excel → or None)
        glossary_id = self._resolve_glossary_id()

        results: Dict[str, Dict[str, str]] = {}
        for idx, f in enumerate(self.input_files, 1):
            print(f"\n--- ({idx}/{len(self.input_files)}) Processing: {f}")
            pipeline = DocmProcessPipeline(
                input_docm=f,
                source_lang=self.source_lang,
                target_lang=self.target_lang,
                glossary_id=glossary_id,           # pass resolved ID (may be None)
                skip_existing=self.skip_existing,
                verbose=self.verbose,
                output_dir=str(self.output_dir),
            )
            paths = pipeline.run()
            if isinstance(paths, dict):
                results[f] = paths
                print("→ Results:")
                for k, v in paths.items():
                    print(f"   {k}: {v}")

        print("\n✅ Done. All DOCM files processed.")
        return results

    # ---------- helpers ----------
    def _print_header(self) -> None:
        print("\n=== DOCM Translation Standalone Test ===")
        print(f"Source Lang : {self.source_lang}")
        print(f"Target Lang : {self.target_lang}")
        print(f"Output Dir  : {self.output_dir}")
        print(f"Skip Existing: {self.skip_existing}")
        print("Files:")
        for f in self.input_files:
            print(f"  - {f}")
        if self.glossary_id:
            print(f"Glossary ID : {self.glossary_id} (will be used)")
        elif self.glossary_excel and self.create_glossary_from_excel:
            print(f"Glossary XLSX: {self.glossary_excel} (will create/reuse via cache)")
        elif self.glossary_excel:
            print(f"Glossary XLSX: {self.glossary_excel} (set create_glossary_from_excel=True to use)")
        else:
            print("Glossary    : None")

    def _resolve_glossary_id(self) -> Optional[str]:
        # A) Fixed ID provided → use it directly
        if self.glossary_id:
            print(f"[glossary] Using provided glossary_id: {self.glossary_id}")
            return self.glossary_id

        # B) Excel → glossary creation only if configured
        if self.create_glossary_from_excel and self.glossary_excel:
            deepl_api_key = self._get_deepl_key_via_provider()
            return create_or_reuse_glossary_from_excel(
                output_dir=self.output_dir,
                glossary_xlsx=self.glossary_excel,
                source_lang=self.source_lang,
                target_lang=self.target_lang,
                deepl_api_key=deepl_api_key,
                glossary_name_prefix=self.glossary_name_prefix,
            )

        # C) No glossary
        print("[glossary] No glossary configured; proceeding without one.")
        return None

    # Resolve DeepL key using your APIKeyProvider ONLY (no other sources)
    def _get_deepl_key_via_provider(self) -> Optional[str]:
        try:
            key = APIKeyProvider.get_key()
            if key:
                print("[glossary] DeepL key provided by APIKeyProvider.get_key().")
                return key
            else:
                print("[glossary] APIKeyProvider.get_key() returned no key; running without glossary.")
                return None
        except Exception as e:
            print(f"[glossary] APIKeyProvider.get_key() failed: {e!r}; running without glossary.")
            return None


# ---------- run directly ----------
if __name__ == "__main__":
    tester = DocmPipelineTest.from_config()
    tester.run()
