# -*- coding: utf-8 -*-

from __future__ import annotations
import os
import json
import time
import hashlib
from pathlib import Path
from typing import Dict, Optional, Tuple, List

import pandas as pd  # for Excel glossary

try:
    import deepl
except Exception:
    deepl = None

try:
    from .api_key_provider import APIKeyProvider
except Exception as e:
    from api_key_provider import APIKeyProvider


class GlossaryManager:
    """
    Create/replace a DeepL glossary from a multilingual Excel file.
    - Uses APIKeyProvider.get_key() for the DeepL key.
    - Deletes old app-created glossaries before uploading the current Excel content.
    - Writes the latest glossary_id to output_dir/glossary_cache.json for logs/archive only.
    - DeepL rules: English source must be 'EN'; keep EN-GB/EN-US on targets.
    """

    MAX_GLOSSARIES_BEFORE_CLEANUP = 900
    LEGACY_MANAGED_PREFIXES = ("DOCM-Auto-", "Glossary_")

    # ---------------------------
    # Language helpers (DeepL-compliant)
    # ---------------------------
    @staticmethod
    def _lang_map() -> Dict[str, str]:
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
            "Irish": "GA", "Irisch": "GA", "Gaeilge": "GA",
            "Croatian": "HR", "Kroatisch": "HR", "Hrvatski": "HR",
            "Maltese": "MT", "Maltesisch": "MT", "Malti": "MT",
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

    @staticmethod
    def _code_to_column_name() -> Dict[str, str]:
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

    @staticmethod
    def normalize_base(x: str) -> str:
        if not isinstance(x, str):
            return ""
        lang_map = GlossaryManager._lang_map()
        s = x.strip()
        code = lang_map.get(s, s)
        u = str(code).upper()
        alias = {"PT": "PT-PT", "ZH-CN": "ZH-HANS", "ZH-TW": "ZH-HANT"}
        return alias.get(u, u)

    @staticmethod
    def normalize_source_code(x: Optional[str]) -> Optional[str]:
        if not x:
            return None
        base = GlossaryManager.normalize_base(x)
        if base in ("EN", "EN-GB", "EN-US"):
            return "EN"
        return base

    @staticmethod
    def normalize_target_code(x: str) -> str:
        base = GlossaryManager.normalize_base(x)
        if base == "EN":
            return "EN-GB"
        if base in ("EN-GB", "EN-US"):
            return base
        return base

    # ---------------------------
    # Public: resolve glossary id from Excel or return fixed id
    # ---------------------------
    def resolve_glossary_id(
        self,
        glossary_excel: Optional[str | Path],
        source_lang: Optional[str],
        target_lang: str,
        output_dir: str | Path,
        name_prefix: str = "DOCM-Auto",
        fixed_glossary_id: Optional[str] = None,
        create_if_needed: bool = True,
    ) -> Optional[str]:
        """
        Returns a glossary_id or None.
        - If fixed_glossary_id is provided → returns it.
        - Else if create_if_needed and glossary_excel present -> replace/create in DeepL.
        - Else returns None.
        """
        if fixed_glossary_id:
            print(f"[glossary] Using provided glossary_id: {fixed_glossary_id}")
            return fixed_glossary_id

        if not create_if_needed or not glossary_excel:
            print("[glossary] No glossary creation requested; proceeding without glossary.")
            return None

        # Acquire key via provider
        try:
            api_key = APIKeyProvider.get_key()
        except Exception as e:
            print(f"[glossary] APIKeyProvider.get_key() failed: {e!r}; proceeding without glossary.")
            api_key = None

        return self._create_or_reuse_glossary_from_excel(
            output_dir=Path(output_dir),
            glossary_xlsx=Path(glossary_excel),
            source_lang=source_lang,
            target_lang=target_lang,
            deepl_api_key=api_key,
            glossary_name_prefix=name_prefix,
        )

    # ---------------------------
    # Internal helpers
    # ---------------------------
    def _create_or_reuse_glossary_from_excel(
        self,
        output_dir: Path,
        glossary_xlsx: Path,
        source_lang: Optional[str],
        target_lang: str,
        deepl_api_key: Optional[str],
        glossary_name_prefix: str,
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

        output_dir.mkdir(parents=True, exist_ok=True)
        cache_path = output_dir / "glossary_cache.json"
        try:
            cache: Dict[str, str] = json.loads(cache_path.read_text(encoding="utf-8")) if cache_path.exists() else {}
        except Exception:
            cache = {}

        # Build entries (also yields normalized codes)
        try:
            entries, source_code, target_code = self._build_entries_from_excel(glossary_xlsx, source_lang, target_lang)
        except Exception as e:
            print(f"[glossary] {e} — running without glossary.")
            return None

        key = f"{glossary_xlsx.resolve()}|{self._file_hash(glossary_xlsx)}|{source_code}|{target_code}"

        self._remove_cache_entries(cache, glossary_xlsx, source_code, target_code)

        # Replace/create on DeepL
        try:
            translator = deepl.Translator(deepl_api_key)
            deleted = self._delete_existing_glossaries_before_upload(
                translator=translator,
                glossary_name_prefix=glossary_name_prefix,
                source_code=source_code,
                target_code=target_code,
            )
            if deleted:
                print(f"[glossary] Deleted {deleted} old DeepL glossaries before upload.")

            return self._create_and_cache_glossary(
                translator=translator,
                entries=entries,
                source_code=source_code,
                target_code=target_code,
                glossary_name_prefix=glossary_name_prefix,
                cache=cache,
                cache_key=key,
                cache_path=cache_path,
            )
        except Exception as e:
            if self._looks_like_too_many_glossaries_error(e):
                try:
                    translator = deepl.Translator(deepl_api_key)
                    deleted = self._delete_managed_glossaries(translator, glossary_name_prefix)
                    if deleted:
                        print(f"[glossary] DeepL glossary limit reached; deleted {deleted} managed glossaries and retrying.")
                        self._remove_cache_entries(cache, glossary_xlsx, source_code, target_code)
                        return self._create_and_cache_glossary(
                            translator=translator,
                            entries=entries,
                            source_code=source_code,
                            target_code=target_code,
                            glossary_name_prefix=glossary_name_prefix,
                            cache=cache,
                            cache_key=key,
                            cache_path=cache_path,
                        )
                except Exception as retry_error:
                    print(f"[glossary] Retry after cleanup failed: {retry_error} — running without glossary.")
                    return None
            print(f"[glossary] Failed to create glossary: {e} — running without glossary.")
            return None

    def _create_and_cache_glossary(
        self,
        translator,
        entries: Dict[str, str],
        source_code: str,
        target_code: str,
        glossary_name_prefix: str,
        cache: Dict[str, str],
        cache_key: str,
        cache_path: Path,
    ) -> Optional[str]:
        name = f"{glossary_name_prefix}-{source_code}-{target_code}-{int(time.time())}"
        glossary = translator.create_glossary(
            name=name,
            source_lang=source_code,
            target_lang=target_code,
            entries=entries,
        )
        glossary_id = glossary.glossary_id
        print(f"[glossary] Uploaded current glossary: {name} → {glossary_id}  ({source_code}→{target_code})")
        cache[cache_key] = glossary_id
        cache_path.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
        return glossary_id

    def _delete_existing_glossaries_before_upload(
        self,
        translator,
        glossary_name_prefix: str,
        source_code: str,
        target_code: str,
    ) -> int:
        try:
            glossaries = list(translator.list_glossaries())
        except Exception as e:
            print(f"[glossary] Could not list existing DeepL glossaries before upload: {e}")
            return 0

        if len(glossaries) >= self.MAX_GLOSSARIES_BEFORE_CLEANUP:
            print(f"[glossary] DeepL has {len(glossaries)} glossaries; cleaning old managed glossaries first.")
            return self._delete_from_list(
                translator,
                [g for g in glossaries if self._is_managed_glossary(g, glossary_name_prefix)],
            )

        old_current_pair = [
            glossary
            for glossary in glossaries
            if self._is_current_pair_glossary(glossary, glossary_name_prefix, source_code, target_code)
        ]
        return self._delete_from_list(translator, old_current_pair)

    def _delete_managed_glossaries(self, translator, glossary_name_prefix: str) -> int:
        try:
            glossaries = list(translator.list_glossaries())
        except Exception as e:
            print(f"[glossary] Could not list managed DeepL glossaries: {e}")
            return 0
        return self._delete_from_list(
            translator,
            [g for g in glossaries if self._is_managed_glossary(g, glossary_name_prefix)],
        )

    def _delete_from_list(self, translator, glossaries: List[object]) -> int:
        deleted = 0
        for glossary in glossaries:
            glossary_id = self._glossary_id(glossary)
            if not glossary_id:
                continue
            try:
                translator.delete_glossary(glossary_id)
                deleted += 1
            except Exception as e:
                name = self._glossary_name(glossary) or glossary_id
                print(f"[glossary] Could not delete old DeepL glossary '{name}': {e}")
        return deleted

    def _is_managed_glossary(self, glossary: object, glossary_name_prefix: str) -> bool:
        name = self._glossary_name(glossary)
        prefixes = tuple({f"{glossary_name_prefix}-", *self.LEGACY_MANAGED_PREFIXES})
        return name.startswith(prefixes)

    def _is_current_pair_glossary(
        self,
        glossary: object,
        glossary_name_prefix: str,
        source_code: str,
        target_code: str,
    ) -> bool:
        name = self._glossary_name(glossary)
        if name.startswith(f"{glossary_name_prefix}-{source_code}-{target_code}-"):
            return True
        if name.startswith(f"Glossary_{source_code}_to_{target_code}"):
            return True

        source = self._glossary_attr(glossary, "source_lang", "source_language")
        target = self._glossary_attr(glossary, "target_lang", "target_language")
        target_base = target_code.split("-", 1)[0]
        return (
            self._is_managed_glossary(glossary, glossary_name_prefix)
            and source == source_code
            and target in {target_code, target_base}
        )

    @staticmethod
    def _glossary_attr(glossary: object, *names: str):
        for name in names:
            if hasattr(glossary, name):
                return getattr(glossary, name)
        return None

    def _glossary_id(self, glossary: object) -> Optional[str]:
        value = self._glossary_attr(glossary, "glossary_id", "id")
        return str(value) if value else None

    def _glossary_name(self, glossary: object) -> str:
        value = self._glossary_attr(glossary, "name")
        return str(value) if value else ""

    @staticmethod
    def _remove_cache_entries(
        cache: Dict[str, str],
        glossary_xlsx: Path,
        source_code: str,
        target_code: str,
    ) -> None:
        glossary_path = str(glossary_xlsx.resolve())
        old_keys = [
            key
            for key in cache
            if key.startswith(f"{glossary_path}|") and key.endswith(f"|{source_code}|{target_code}")
        ]
        for key in old_keys:
            cache.pop(key, None)

    @staticmethod
    def _looks_like_too_many_glossaries_error(error: Exception) -> bool:
        message = str(error).lower()
        return "too many" in message or "maximum" in message or "limit" in message

    @staticmethod
    def _file_hash(p: Path) -> str:
        try:
            return hashlib.sha256(p.read_bytes()).hexdigest()
        except Exception:
            return "nohash"

    @staticmethod
    def _normalize_df(df: pd.DataFrame) -> pd.DataFrame:
        df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")]
        df = df.dropna(axis=1, how="all")
        df = df.map(lambda x: "" if pd.isna(x) else str(x).strip())
        df = df.replace("", pd.NA).dropna(how="all").fillna("")
        return df

    def _detect_column(self, columns: List[str], want_code: str) -> Optional[str]:
        code_to_col = self._code_to_column_name()
        if want_code in code_to_col:
            name = code_to_col[want_code]
            if name in columns:
                return name
        for col in columns:
            if self.normalize_base(col) == want_code:
                return col
        return None

    def _build_entries_from_excel(
        self,
        xlsx_path: Path,
        source_lang: Optional[str],
        target_lang: str
    ) -> Tuple[Dict[str, str], str, str]:
        source_code = self.normalize_source_code(source_lang) if source_lang else None
        target_code = self.normalize_target_code(target_lang)

        df = pd.read_excel(str(xlsx_path), header=0)
        df = self._normalize_df(df)
        columns = [str(c) for c in df.columns.tolist()]

        # Source column
        source_col = None
        if source_code:
            source_col = self._detect_column(columns, source_code)
            if source_col is None and source_code == "EN":
                for guess in ("EN-GB", "EN-US"):
                    c = self._detect_column(columns, guess)
                    if c:
                        source_col = c
                        break
        else:
            # If source_lang not provided, assume first column is source
            source_col = columns[0]

        if not source_col:
            raise RuntimeError(f"No glossary column for source language '{source_lang}' ({source_code}).")

        # Target column
        target_col = self._detect_column(columns, target_code)
        if not target_col:
            raise RuntimeError(f"No glossary column for target language '{target_lang}' ({target_code}).")

        # Entries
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
        return entries, (source_code or self.normalize_base(source_col)), target_code
