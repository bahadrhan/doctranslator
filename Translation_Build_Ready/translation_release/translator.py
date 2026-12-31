import os
import re
import json
import time
import shutil
import unicodedata
from collections import Counter, defaultdict
from typing import Dict, Any, List, Tuple, Optional
from itertools import islice
from concurrent.futures import ThreadPoolExecutor, as_completed
import html
import deepl


def is_meaningful_text(text: str) -> bool:
    return isinstance(text, str) and len(text.strip()) > 0


def _compare_key(text: str) -> str:
    if not text:
        return ""
    text = unicodedata.normalize("NFKC", str(text))
    text = re.sub(r"_icon\d+_", "", text, flags=re.IGNORECASE)
    text = re.sub(r"[^0-9A-Za-z]+", "", text)
    return text.casefold()


def _looks_like_repairable_label(text: str) -> bool:
    if not text:
        return False

    stripped = str(text).strip()

    if not re.search(r"[A-Za-z]", stripped):
        return False

    compact = _compare_key(stripped)
    known_labels = {
        "achtung",
        "gefahr",
        "hinweis",
        "kennzeichnung",
        "warnung",
    }

    if compact in known_labels:
        return True

    words = re.findall(r"[A-Za-z]+", stripped)
    return bool(
        words
        and len(words) <= 4
        and stripped.upper() == stripped
        and re.search(r"[!?:;]", stripped)
    )


def is_effectively_untranslated(original: str, translated: str) -> bool:
    if not original or not translated:
        return False
    return _looks_like_repairable_label(original) and _compare_key(original) == _compare_key(translated)


def is_bad_translation(s: str, src_had_icon: bool = False, original: str = "") -> bool:
    """Heuristics to reject stale/broken translations from earlier runs."""
    if not s:
        return True
    if "토큰_" in s or "__TOKEN_" in s:
        return True
    if src_had_icon and "_ICON" not in s:
        return True
    if original and is_effectively_untranslated(original, s):
        return True
    return False


def chunk_iterable(it, size: int):
    it = iter(it)
    while True:
        batch = list(islice(it, size))
        if not batch:
            return
        yield batch


def should_translate(s: str) -> bool:
    """Skip empties, pure digits, and pure icon-only lines."""
    if not is_meaningful_text(s):
        return False
    if s.strip().isdigit():
        return False
    if TOKEN_RE.sub("", s).strip() == "":
        return False
    return True


TOKEN_TAG = "keep"
TOKEN_RE = re.compile(r"(_ICON\d+_)")  # matches ICON1_, ICON12_, ...
VOLTAGE_BODY_RE = "[0-9\\s.,/\\\\\\-\\u2010-\\u2015]*"
ELECTRICAL_SUPPLY_RE = re.compile(
    "(?<![0-9A-Za-z])(?P<prefix>[1-3](?:NAC|AC|PH))"
    "(?=\\s+\\d" + VOLTAGE_BODY_RE + "V(?:AC)?\\b)",
    re.IGNORECASE,
)


def protect_tokens(text: str) -> str:
    text = TOKEN_RE.sub(lambda m: f"<{TOKEN_TAG}>{m.group(1)}</{TOKEN_TAG}>", text)
    return ELECTRICAL_SUPPLY_RE.sub(
        lambda m: f"<{TOKEN_TAG}>{m.group('prefix')}</{TOKEN_TAG}>",
        text,
    )

def restore_tokens(text: str) -> str:
    
    text = text.replace(f"<{TOKEN_TAG}>", "").replace(f"</{TOKEN_TAG}>", "")
    return html.unescape(text)


def _electrical_supply_code_re(code: str) -> re.Pattern:
    return re.compile(
        "(?<![0-9A-Za-z])" + re.escape(code) +
        "(?=\\s+\\d" + VOLTAGE_BODY_RE + "V(?:AC)?\\b)",
        re.IGNORECASE,
    )


def restore_electrical_supply_prefixes(original: str, translated: str) -> str:
    if not original or not translated:
        return translated

    fixed = str(translated)
    for match in ELECTRICAL_SUPPLY_RE.finditer(str(original)):
        prefix = match.group("prefix")
        suffix = re.sub(r"^\d+", "", prefix)

        if _electrical_supply_code_re(prefix).search(fixed):
            continue

        fixed = _electrical_supply_code_re(suffix).sub(lambda _m: prefix, fixed, count=1)

    return fixed

class DeepLTranslator:
    def __init__(
        self,
        api_key: str,
        source_lang: str,
        target_lang: str,
        glossary_id: Optional[str] = None,
        batch_size: int = 100,
        max_workers: int = 4,
        max_retries: int = 3,
    ):
        if not api_key:
            raise ValueError("DeepL API key must be provided.")
        self.translator = deepl.Translator(api_key)
        self.source_lang = source_lang
        self.target_lang = target_lang
        self.glossary_id = glossary_id
        self.batch_size = batch_size
        self.max_workers = max_workers
        self.max_retries = max_retries

    @staticmethod
    def _contains_arabic(text: str) -> bool:
        return bool(re.search(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]", text or ""))

    def _is_wrong_script_for_target(self, original: str, translated: str) -> bool:
        target = str(self.target_lang or "").upper()
        if target.startswith("AR"):
            return False
        return self._contains_arabic(translated) and not self._contains_arabic(original)

    def _can_reuse_translation(self, original: str, translated: str, src_has_icon: bool = False) -> bool:
        if is_bad_translation(translated, src_had_icon=src_has_icon, original=original):
            return False
        if self._is_wrong_script_for_target(original, translated):
            return False
        return True


    def safe_translate(self, text: str, context: str = "") -> str:
        """Translate one string with XML token protection and retry logic."""
        protected_text = protect_tokens(text)
        tries = 0
        while tries < self.max_retries:
            try:
                kwargs = dict(
                    text=protected_text,
                    source_lang=self.source_lang,
                    target_lang=self.target_lang,
                    tag_handling="xml",
                    ignore_tags=[TOKEN_TAG],
                    preserve_formatting=True,
                    split_sentences="nonewlines",
                )
                if self.glossary_id:
                    kwargs["glossary"] = self.glossary_id
                result = self.translator.translate_text(**kwargs)
                translated = restore_tokens(result.text)
                return restore_electrical_supply_prefixes(text, translated)
            except Exception as e:
                print(f"[warn] DeepL error ({context}): {e}  (retry {tries+1}/{self.max_retries})")
                time.sleep(2)
                tries += 1
        return text  

  
    def _safe_translate_batch(self, texts: List[str]) -> List[str]:
        """Translate many strings in one API call; preserves XML token logic."""
        if not texts:
            return []
        protected = [protect_tokens(t) for t in texts]
        tries = 0
        while tries < self.max_retries:
            try:
                kwargs = dict(
                    text=protected,                  
                    source_lang=self.source_lang,
                    target_lang=self.target_lang,
                    tag_handling="xml",
                    ignore_tags=[TOKEN_TAG],
                    preserve_formatting=True,
                    split_sentences="nonewlines",
                )
                if self.glossary_id:
                    kwargs["glossary"] = self.glossary_id
                results = self.translator.translate_text(**kwargs)  
                return [
                    restore_electrical_supply_prefixes(src, restore_tokens(res.text))
                    for src, res in zip(texts, results)
                ]
            except Exception as e:
                print(f"[warn] DeepL batch error: {e} (retry {tries+1}/{self.max_retries})")
                time.sleep(2)
                tries += 1
        return texts 
    @staticmethod
    def _load_items(path: str) -> Tuple[List[Dict[str, Any]], Optional[Dict[str, Any]]]:
        with open(path, "r", encoding="utf-8") as f:
            blob = json.load(f)
        if isinstance(blob, dict) and isinstance(blob.get("items"), list):
            items = blob["items"]
            wrapper = {k: v for k, v in blob.items() if k != "items"}
            return items, wrapper
        if isinstance(blob, list):
            return blob, None
        raise ValueError("JSON must be a list of items or an object with an 'items' list.")

    @staticmethod
    def _dump_items(path: str, items: List[Dict[str, Any]], wrapper: Optional[Dict[str, Any]]) -> None:
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        if wrapper is not None:
            out = dict(wrapper)
            out["items"] = items
            out["count"] = len(items)
            with open(path, "w", encoding="utf-8") as f:
                json.dump(out, f, ensure_ascii=False, indent=2)
        else:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(items, f, ensure_ascii=False, indent=2)

    @staticmethod
    def _clean_segment_text(text: str) -> str:
        if not text:
            return ""
        text = unicodedata.normalize("NFKC", str(text))
        text = text.replace("\u00A0", " ").replace("\u200b", "")
        text = re.sub(r"\s+", " ", text)
        return text.strip()

    @classmethod
    def _split_repair_segments(cls, text: str) -> List[str]:
        text = cls._clean_segment_text(text)
        if not text:
            return []

        line_parts = [p.strip() for p in re.split(r"[\r\n]+", text) if p.strip()]
        if len(line_parts) > 1:
            return line_parts

        parts: List[str] = []
        quote_re = re.compile(r'(["\'\u201c\u201d\u201e][^"\'\u201c\u201d\u201e]+["\'\u201c\u201d])')
        pos = 0

        def add_plain(chunk: str) -> None:
            chunk = chunk.strip()
            if not chunk:
                return
            pieces = re.split(r"(?<=[.!?:;])\s*(?=\S)", chunk)
            parts.extend(piece.strip() for piece in pieces if piece.strip())

        for match in quote_re.finditer(text):
            add_plain(text[pos:match.start()])
            parts.append(match.group(0).strip())
            pos = match.end()

        add_plain(text[pos:])
        return parts or [text]

    @staticmethod
    def _segment_can_repair(original: str, translated: str) -> bool:
        if not original or not translated:
            return False
        if not _looks_like_repairable_label(original):
            return False
        return _compare_key(original) != _compare_key(translated)

    @classmethod
    def _repair_segment_translations(cls, items: List[Dict[str, Any]]) -> int:
        candidates: Dict[str, List[str]] = defaultdict(list)

        for item in items:
            if not isinstance(item, dict):
                continue

            original = str(item.get("original") or item.get("text") or "")
            translated = str(item.get("translation") or item.get("translated") or "")
            original_parts = cls._split_repair_segments(original)
            translated_parts = cls._split_repair_segments(translated)

            if len(original_parts) < 2 or len(original_parts) != len(translated_parts):
                continue

            for original_part, translated_part in zip(original_parts, translated_parts):
                if cls._segment_can_repair(original_part, translated_part):
                    candidates[_compare_key(original_part)].append(translated_part)

        best = {
            key: Counter(values).most_common(1)[0][0]
            for key, values in candidates.items()
            if values
        }

        repaired = 0

        for item in items:
            if not isinstance(item, dict):
                continue

            original = str(item.get("original") or item.get("text") or "")
            translated = str(item.get("translation") or item.get("translated") or "")
            key = _compare_key(original)

            if key in best and is_effectively_untranslated(original, translated):
                item["translation"] = best[key]
                repaired += 1

        return repaired

    def translate_json(
            self,
            input_json_path: str,
            output_json_path: str,
            skip_existing: bool = True,
            print_perf: bool = True,
        ) -> str:
        t0_total = time.perf_counter()

        # Load input (supports wrapper or list)
        t0 = time.perf_counter()
        data, input_wrapper = self._load_items(input_json_path)
        t_load = time.perf_counter() - t0

        # Build reuse map from prior output (supports wrapper or list)
        t0 = time.perf_counter()
        existing_map: Dict[str, str] = {}
        if skip_existing and os.path.exists(output_json_path):
            prev_items, _ = self._load_items(output_json_path)
            for item in prev_items:
                if not isinstance(item, dict):
                    continue
                orig = item.get("original") or item.get("text")
                if orig:
                    existing_map[orig] = item.get("translation") or item.get("translated")
        t_reuse = time.perf_counter() - t0

        # Plan
        t0 = time.perf_counter()
        work_items: List[Tuple[int, Dict[str, Any], str]] = []
        passthrough_items: List[Tuple[int, Dict[str, Any]]] = []

        for idx, entry in enumerate(data):
            if not isinstance(entry, dict):
                # defensive: unknown shapes pass through unchanged
                passthrough_items.append((idx, entry))
                continue

            original = str(entry.get("original") or entry.get("text") or "")
            if not should_translate(original):
                e = entry.copy()
                e["translation"] = original
                passthrough_items.append((idx, e))
                continue

            src_has_icon = bool(TOKEN_RE.search(original))
            reuse_ok = (
                skip_existing
                and original in existing_map
                and existing_map[original]
                and self._can_reuse_translation(
                    original,
                    existing_map[original],
                    src_has_icon=src_has_icon,
                )
            )
            if reuse_ok:
                e = entry.copy()
                e["translation"] = restore_electrical_supply_prefixes(original, existing_map[original])
                passthrough_items.append((idx, e))
            else:
                work_items.append((idx, entry, original))

        batches: List[Tuple[List[int], List[Dict[str, Any]], List[str]]] = []
        for batch in chunk_iterable(work_items, self.batch_size):
            bi = [i for i, _, _ in batch]
            be = [e for _, e, _ in batch]
            bt = [t for _, _, t in batch]
            batches.append((bi, be, bt))
        t_plan = time.perf_counter() - t0

        # Translate
        t0 = time.perf_counter()
        translated_pairs: List[Tuple[int, Dict[str, Any]]] = []
        if batches:
            with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
                fut_to_batch = {ex.submit(self._safe_translate_batch, bt): (bi, be, bt) for (bi, be, bt) in batches}
                for fut in as_completed(fut_to_batch):
                    bi, be, bt = fut_to_batch[fut]
                    try:
                        out_texts = fut.result()
                    except Exception as e:
                        print(f"[error] Batch failed: {e}. Using originals for this batch.")
                        out_texts = bt
                    for idx, entry, tr in zip(bi, be, out_texts):
                        new_e = entry.copy()
                        new_e["translation"] = tr
                        translated_pairs.append((idx, new_e))
        t_translate = time.perf_counter() - t0

        # Reassemble (preserve original order)
        t0 = time.perf_counter()
        by_index = dict(passthrough_items + translated_pairs)
        translated: List[Dict[str, Any]] = [
            by_index[i] if i in by_index
            else {**data[i], "translation": data[i].get("original") or data[i].get("text") or ""}
            for i in range(len(data))
        ]
        repaired_items = self._repair_segment_translations(translated)
        t_assemble = time.perf_counter() - t0

        # Write output (preserve input shape)
        t0 = time.perf_counter()
        self._dump_items(output_json_path, translated, input_wrapper)
        t_write = time.perf_counter() - t0

        # Perf summary
        t_total = time.perf_counter() - t0_total
        if print_perf:
            total_items = len(data)
            translated_items = len(translated_pairs)
            reused_or_skipped = len(passthrough_items)
            num_batches = len(batches) if batches else 0
            throughput = (translated_items / t_translate) if (t_translate > 0 and translated_items > 0) else None
            avg_item = (t_translate / translated_items) if (t_translate > 0 and translated_items > 0) else None
            avg_batch = (t_translate / num_batches) if (t_translate > 0 and num_batches > 0) else None

            print("\n===== Performance Summary =====")
            print(f"Total items:                 {total_items:,}")
            print(f"Translated (API):            {translated_items:,}")
            print(f"Reused/Skipped:              {reused_or_skipped:,}")
            print(f"Repaired labels:             {repaired_items:,}")
            print(f"Batches executed:            {num_batches:,}")
            if throughput is not None:
                print(f"Throughput (items/s):        {throughput:,.2f}")
                print(f"Avg time per item (s):       {avg_item:,.4f}")
                print(f"Avg time per batch (s):      {avg_batch:,.3f}")
            print("--- Stage timings (s) ---")
            print(f"Load input JSON:             {t_load:,.3f}")
            print(f"Load reuse map:              {t_reuse:,.3f}")
            print(f"Plan (filter & batch):       {t_plan:,.3f}")
            print(f"Translate (API):             {t_translate:,.3f}")
            print(f"Assemble:                    {t_assemble:,.3f}")
            print(f"Write output:                {t_write:,.3f}")
            print(f"TOTAL:                       {t_total:,.3f}")
            print("================================\n")

        print(f"✅ Translations written to: {output_json_path}")
        return output_json_path



    @staticmethod
    def archive_json_files(original_json_path: str, translated_json_path: str, archive_dir: str) -> None:
        os.makedirs(archive_dir, exist_ok=True)
        orig_name = os.path.basename(original_json_path)
        trans_name = os.path.basename(translated_json_path)
        archived_orig = os.path.join(archive_dir, f"original_{orig_name}")
        archived_trans = os.path.join(archive_dir, f"translated_{trans_name}")
        shutil.move(original_json_path, archived_orig)
        shutil.move(translated_json_path, archived_trans)
        print(f"📦 Archived files to {archive_dir}")
