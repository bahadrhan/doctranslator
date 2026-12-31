import os
import json
import re
import unicodedata
import sys
import gc
import time
import difflib
from copy import deepcopy
from docx import Document
from tqdm import tqdm
from zipfile import ZipFile
from lxml import etree
try:
    from .replacement_case import apply_replacement_case
except ImportError:
    from replacement_case import apply_replacement_case
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application

class DocxTranslator:
 
    _FAST_MARKERS = (b"txbxContent", b"txBody", b"textbox", b"AlternateContent", b"sdtContent")
    _SUPERSCRIPT_MAP = str.maketrans({
        "0": "\u2070", "1": "\u00b9", "2": "\u00b2", "3": "\u00b3", "4": "\u2074",
        "5": "\u2075", "6": "\u2076", "7": "\u2077", "8": "\u2078", "9": "\u2079",
        "+": "\u207a", "-": "\u207b", "=": "\u207c", "(": "\u207d", ")": "\u207e",
        "n": "\u207f","⁻": "\u207b",
    })
    _SUBSCRIPT_MAP = str.maketrans({
        "0": "\u2080", "1": "\u2081", "2": "\u2082", "3": "\u2083", "4": "\u2084",
        "5": "\u2085", "6": "\u2086", "7": "\u2087", "8": "\u2088", "9": "\u2089",
        "+": "\u208a", "-": "\u208b", "=": "\u208c", "(": "\u208d", ")": "\u208e",
        "a": "\u2090", "e": "\u2091", "h": "\u2095", "i": "\u1d62", "j": "\u2c7c",
        "k": "\u2096", "l": "\u2097", "m": "\u2098", "n": "\u2099", "o": "\u2092",
        "p": "\u209a", "r": "\u1d63", "s": "\u209b", "t": "\u209c", "u": "\u1d64",
        "v": "\u1d65", "x": "\u2093",
    })
    _VERT_ALIGN_ARTIFACT_CHARS = (
        "\u061c\u061f\u200e\u200f\u202a\u202b\u202c\u202d\u202e"
        "\u207a\u207b\u208a\u208b"
    )
    _MATH_SYMBOLS = "\u2264\u2265"
    _SYMBOL_SLOT_CHARS = "\u2264\u2265\uf0a3\uf0b3\u25a1\u2610\u2612\ufffd"
    _SYMBOL_SLOT_FONTS = ("cambria math", "symbol")
    _FOLLOW_NEIGHBOR_FORMAT_PUNCTUATION = {":", ";"}

    def __init__(self, input_docx_path, translation_json_path, output_docx_path, target_lang=None, log_dir=None):
        self.input_docx = input_docx_path
        self.translation_json = translation_json_path
        self.output_docx = output_docx_path
        self.target_lang = self._normalize_lang_code(target_lang) or self._infer_target_lang()
        self.log_dir = log_dir
        self.work_dir = log_dir or os.path.dirname(os.path.abspath(output_docx_path))
        self.translations_by_key = None
        self.processed_count = 0
        self.total_count = 0
        self.untranslated = []
        self.match_log = []
        self.icon_slash_pattern = re.compile(r'/\s*\)')
        self.icon_token_re = re.compile(r'_ICON\d+_', re.IGNORECASE)
        self.side_doc_id_re = re.compile(
            r"^(?P<doc_id>[A-Z]{2}_[A-Z0-9]+(?:_[A-Z0-9]+)*?)_"
            r"(?P<src_lang>[A-Z]{2}(?:-[A-Z]{2})?)"
            r"(?P<sep>\s*\|\s*)"
            r"(?P<date>\d{1,2}/\d{4})$",
            re.IGNORECASE,
        )


 


    @staticmethod
    def _normalize_lang_code(code):
        if not code:
            return None
        return str(code).strip().upper().replace("_", "-")

    def _infer_target_lang(self):
        """Best-effort fallback for old callers that do not pass target_lang."""
        candidates = [self.translation_json, self.output_docx]
        for value in candidates:
            if not value:
                continue
            base = os.path.splitext(os.path.basename(str(value)))[0]
            for part in reversed(re.split(r"[_\s]+", base)):
                code = self._normalize_lang_code(part)
                if re.fullmatch(r"[A-Z]{2}(?:-[A-Z]{2})?", code or ""):
                    return code
        return None

    def _translate_side_doc_id(self, text):
        """
        Change only the trailing language code in side document IDs.
        The date part is kept unchanged so Word DATE fields can still update.
        """
        if not text or not self.target_lang:
            return None
        cleaned = self._clean_segment_text(text)
        m = self.side_doc_id_re.match(cleaned)
        if not m:
            return None
        return f"{m.group('doc_id')}_{self.target_lang}{m.group('sep')}{m.group('date')}"

    def run(self):
        try:
            self._load_translation_map()
            self._process_document()
            self._process_shapes_via_zip()
            self._patch_side_doc_ids_inplace(self.output_docx, self.target_lang)
            self._update_fields_and_toc()
            print(f"\nTranslation complete: {self.output_docx}")
        except Exception as e:
            print(f"\nError during processing: {str(e)}", file=sys.stderr)
            import traceback
            traceback.print_exc()
        finally:
            self._save_untranslated_log()
            self._save_match_log()


    def _save_untranslated_log(self, path=None):
        if not path:
            path = self._default_log_path("_untranslated_log.json")
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(self.untranslated, f, ensure_ascii=False, indent=2)
        print(f"\nUntranslated log saved: {path}")

    def _save_match_log(self):
        path = self._default_log_path("_match_log.json")
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(self.match_log, f, ensure_ascii=False, indent=2)
        print(f"\nMatch log saved: {path}")

    def _default_log_path(self, suffix):
        if self.log_dir:
            os.makedirs(self.log_dir, exist_ok=True)
            base = os.path.splitext(os.path.basename(self.output_docx))[0]
            return os.path.join(self.log_dir, base + suffix)
        return os.path.splitext(self.output_docx)[0] + suffix

    def _temp_artifact_path(self, docx_path, suffix):
        temp_dir = self.work_dir or os.path.dirname(os.path.abspath(docx_path))
        os.makedirs(temp_dir, exist_ok=True)
        return os.path.join(temp_dir, os.path.basename(str(docx_path)) + suffix)


    def _load_translation_map(self):
        print("Loading translation map...")
        with open(self.translation_json, 'r', encoding='utf-8') as f:
            data = json.load(f)
        self.translations_by_key = {}
        self.translations_by_context = {}
        derived_candidates = []
        for entry in tqdm(data, desc="Processing translation entries"):
            if not entry.get("original") or not entry.get("translation"):
                continue
            clean_original = self.icon_slash_pattern.sub('', entry["original"])
            key = self._make_key(clean_original)
            self.translations_by_key[key] = entry["translation"]
            if entry.get("context"):
                self.translations_by_context[entry.get("context")] = entry.get("translation")
            derived_candidates.append((clean_original, entry["translation"]))
        for original, translation in derived_candidates:
            self._register_segment_translations(original, translation)
        gc.collect()

    def _clean_segment_text(self, text):
        if not text:
            return ""
        text = unicodedata.normalize("NFKC", str(text))
        text = text.replace("\u00A0", " ").replace("\u200b", "")
        text = re.sub(r"\s+", " ", text)
        return text.strip()

    def _split_sentence_segments(self, text):
        text = self._clean_segment_text(text)
        if not text:
            return []

        line_parts = [p.strip() for p in re.split(r"[\r\n]+", text) if p.strip()]
        if len(line_parts) > 1:
            return line_parts

        parts = []
        quote_re = re.compile(r'(["\'\u201c\u201d\u201e][^"\'\u201c\u201d\u201e]+["\'\u201c\u201d])')
        pos = 0

        def add_plain(chunk):
            chunk = chunk.strip()
            if not chunk:
                return
            pieces = re.split(r"(?<=[.!?:;])\s+(?=\S)", chunk)
            parts.extend(piece.strip() for piece in pieces if piece.strip())

        for match in quote_re.finditer(text):
            add_plain(text[pos:match.start()])
            parts.append(match.group(0).strip())
            pos = match.end()

        add_plain(text[pos:])
        return parts or [text]

    def _segment_is_translatable(self, text):
        if not text:
            return False
        cleaned = self._clean_segment_text(text)
        if len(cleaned) < 3:
            return False
        return bool(re.search(r"[A-Za-zÀ-ÖØ-öø-ÿ]", cleaned))

    def _register_segment_translations(self, original, translation):
        original_parts = self._split_sentence_segments(original)
        translation_parts = self._split_sentence_segments(translation)

        if len(original_parts) < 2 or len(original_parts) != len(translation_parts):
            return

        for original_part, translation_part in zip(original_parts, translation_parts):
            if not self._segment_is_translatable(original_part):
                continue
            if self._translation_is_effectively_original(original_part, translation_part):
                continue

            key = self._make_key(original_part)
            existing = self.translations_by_key.get(key)

            if key and (
                not existing
                or self._translation_is_effectively_original(original_part, existing)
            ):
                self.translations_by_key[key] = translation_part

    def _translation_is_effectively_original(self, original, translation):
        if not original or not translation:
            return False
        return self._make_key(original) == self._make_key(translation)

    @staticmethod
    def _repair_symbol_encoding(text):
        if not text:
            return text

        replacements = {
            "\u00e2\u2030\u00a4": "\u2264",
            "\u00e2\u2030\u00a5": "\u2265",
            "\u00c2\u00b1": "\u00b1",
            "\u00c2\u00b0": "\u00b0",
            "\u00c2\u00b5": "\u00b5",
            "\u00ce\u00a9": "\u03a9",
            "\u00c3\u00b7": "\u00f7",
            "\u00c3\u2014": "\u00d7",
            "\uf0a3": "\u2264",
            "\uf0b3": "\u2265",
            "\u00e2\u20ac\u00a2": "\u2022",
            "\u00e2\u20ac\u201c": "\u2013",
            "\u00e2\u20ac\u201d": "\u2014",
            "\u00ef\u00bc\u0161": "\uff1a",
        }

        repaired = str(text)
        for bad, good in replacements.items():
            repaired = repaired.replace(bad, good)
        return repaired

    def _restore_unicode_special_symbols(self, original, translated):
        if not original or not translated:
            return translated

        original_fixed = self._repair_symbol_encoding(original)
        result = self._repair_symbol_encoding(translated)

        symbol_replacements = []
        if "\u2264" in original_fixed or "<=" in original_fixed:
            symbol_replacements.append((r"<=|[\u25a1\u2610\u2612\ufffd\uf0a3](?=\s*\d)", "\u2264"))
        if "\u2265" in original_fixed or ">=" in original_fixed:
            symbol_replacements.append((r">=|[\u25a1\u2610\u2612\ufffd\uf0b3](?=\s*\d)", "\u2265"))
        if "\u00b1" in original_fixed:
            symbol_replacements.append((r"\+/-|\+-", "\u00b1"))
        if "\u00b0" in original_fixed:
            symbol_replacements.append((r"(?<=\d)\s*deg\b", "\u00b0"))
        if "\u00b5" in original_fixed:
            symbol_replacements.append((r"(?<=\d)\s*u\b", "\u00b5"))

        for pattern, replacement in symbol_replacements:
            result = re.sub(pattern, replacement, result, flags=re.IGNORECASE)

        special_chars = set("\u2264\u2265\u00b1\u00b0\u00b5\u03a9\u00f7\u00d7\u2022\u2013\u2014")
        merged = list(result)
        for idx, ch in enumerate(result):
            if idx < len(original_fixed) and original_fixed[idx] in special_chars and ch in special_chars:
                merged[idx] = original_fixed[idx]
        return "".join(merged)

    def _normalize_label_prefix(self, text):
        text = re.sub(r'^(Tab\.?|Abb\.?)\s*[:：]?', lambda m: m.group(1) + '.:', text, flags=re.IGNORECASE)
        return text

    def _normalize_text(self, text):
        if not text:
            return ""
        text = unicodedata.normalize("NFKC", text)
        text = text.replace("\u00A0", " ")
        text = self._normalize_label_prefix(text)
        text = re.sub(r'^\d+[\.\)]\s*', '', text)
        text = re.sub(r'^[a-zA-Z][\.\)]\s*', '', text)
        text = re.sub(r'([a-zA-Z])(\d)', r'\1 \2', text)
        text = re.sub(r'(\d)([a-zA-Z])', r'\1 \2', text)
        text = re.sub(r'([a-zA-Z])([%°])', r'\1 \2', text)
        bullet_chars = r"\-•\u2010-\u2015\u2022\u25A0\u25CF\u2219\u2023\u2043"
        text = re.sub(fr"^[\s{bullet_chars}]+", "", text)
        text = re.sub(r"\s+", " ", text)
        return text.strip()

    def _make_key(self, text):
        normalized = self._normalize_text(text)
        if re.match(r'^[\-•‣]\s', normalized):
            normalized = normalized[0] + normalized[2:]
        return normalized.replace(" ", "").lower()

    @staticmethod
    def _contains_arabic(text):
        return bool(re.search(r'[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]', text))

    def _translation_allowed(self, original, translation):
        if not original or not translation:
            return True
        if self.target_lang and self.target_lang.startswith("AR"):
            return True
        if self._contains_arabic(translation) and not self._contains_arabic(original):
            return False
        return True

    def _fuzzy_key_search(self, key):
        possible_keys = list(self.translations_by_key.keys())
        matches = difflib.get_close_matches(key, possible_keys, n=1, cutoff=0.95)
        return matches[0] if matches else None

    def _ensure_proper_spacing(self, text):
        protected = {}

        def repl(m):
            key = f"@@@{len(protected)}@@@"
            protected[key] = m.group(0)
            return key
        
        text = re.sub(r'\b[A-Za-z0-9]+(?:_[A-Za-z0-9]+){2,}\b', repl, text)
        text = re.sub(r'\b\d+[A-Z]{2,}\b', repl, text)
        text = re.sub(r'\b[A-Z]{2,}\d+\b', repl, text)


        text = re.sub(r'([a-zA-Z])(\d)', r'\1 \2', text)
        text = re.sub(r'(\d)([a-zA-Z])', r'\1 \2', text)
        text = re.sub(r'([a-zA-Z])([%°])', r'\1 \2', text)
        
        for k,v in protected.items():
            text = text.replace(k, v)   
        
        if re.match(r'^[\-•‣][^\s]', text):
            text = text[0] + ' ' + text[1:]
        return text

    def _apply_bullet_number_prefix(self, original_text, translated_text):
        lt = original_text.lstrip()
        if lt.startswith(('-', '•', '‣')):
            if not translated_text.startswith(('-', '•', '‣')):
                translated_text = '- ' + translated_text
        elif re.match(r'^\d+[\.\)]\s*', lt):
            m = re.match(r'^(\d+[\.\)]\s*)', lt)
            bullet = m.group(1) if m else ""
            translated_text = re.sub(r'^\d+[\.\)]\s*', '', translated_text)
            translated_text = bullet + translated_text
        elif re.match(r'^[a-zA-Z][\.\)]\s*', lt):
            m = re.match(r'^([a-zA-Z][\.\)]\s*)', lt)
            bullet = m.group(1) if m else ""
            translated_text = re.sub(r'^[a-zA-Z][\.\)]\s*', '', translated_text)
            translated_text = bullet + translated_text
        return translated_text


    def _lookup_translation(self, text, context=None):
        if not text:
            return None, None

        clean_text = self.icon_slash_pattern.sub('', text)
        key = self._make_key(clean_text)

        side_doc_id_translation = self._translate_side_doc_id(clean_text)
        if side_doc_id_translation and self._make_key(side_doc_id_translation) != key:
            return self._ensure_proper_spacing(side_doc_id_translation), 'side_doc_id'

        if context and getattr(self, 'translations_by_context', None):
            for candidate in self._iter_context_candidates(context):
                if candidate in self.translations_by_context:
                    return self._ensure_proper_spacing(self.translations_by_context[candidate]), 'context'

        translated = self.translations_by_key.get(key)
        if translated:
            return self._ensure_proper_spacing(translated), 'direct'

        fuzzy_key = self._fuzzy_key_search(key)
        if fuzzy_key:
            return self._ensure_proper_spacing(self.translations_by_key[fuzzy_key]), 'fuzzy'

        return None, None

    def _strip_trailing_match_chars(self, text):
        if not text:
            return text
        return re.sub(r"[\s\|:\;\-\–\—]+$", "", text)

    def _translate_text(self, text, context=None, log_untranslated=True):
        if not text:
            return text

        translated, match_type = self._lookup_translation(text, context=context)
        if translated is None:
            cleaned = self._strip_trailing_match_chars(text.strip())
            if cleaned and cleaned != text.strip():
                translated, match_type = self._lookup_translation(cleaned, context=context)

        clean_text = self.icon_slash_pattern.sub('', text)
        key = self._make_key(clean_text)
        if translated is None:
            if log_untranslated and text.strip() and not text.strip().isspace():
                self.untranslated.append({"original": text, "key": key})
            return text

        restored_translation = self._restore_unicode_special_symbols(text, translated)
        if not self._translation_allowed(text, restored_translation):
            if log_untranslated and text.strip() and not text.strip().isspace():
                self.untranslated.append({"original": text, "key": key, "skipped_translation": restored_translation})
            return text

        self.match_log.append({
            "original": text,
            "normalized_key": key,
            "match_type": match_type or "direct",
            "translation": restored_translation
        })
        return restored_translation



    def _para_has_drawing(self, paragraph) -> bool:

        for run in paragraph.runs:
            if run._element.xpath('.//*[local-name()="drawing"]'):
                return True
        return False

    def _para_has_vert_align(self, paragraph) -> bool:
        for run in paragraph.runs:
            if self._run_has_vert_align(run):
                return True
        return False

    def _paragraph_like_node_has_field(self, node):
        try:
            return bool(
                node.xpath(".//*[local-name()='fldChar']")
                or node.xpath(".//*[local-name()='instrText']")
                or node.xpath(".//*[local-name()='fldSimple']")
            )
        except Exception:
            return False

    def _has_nested_paragraph(self, node):
        try:
            return bool(node.xpath(".//*[local-name()='p']"))
        except Exception:
            return False

    @staticmethod
    def _local_name(node):
        return etree.QName(node).localname

    def _runs_in_this_paragraph(self, p_node):
        runs = []

        for run in p_node.xpath(".//*[local-name()='r']"):
            parent = run.getparent()
            nearest_p = None

            while parent is not None:
                if self._local_name(parent) == "p":
                    nearest_p = parent
                    break

                parent = parent.getparent()

            if nearest_p is p_node:
                runs.append(run)

        return runs

    def _field_aware_text_nodes(self, p_node):
        static_nodes = []
        field_result_nodes = []
        in_field = False
        in_result = False

        for run in self._runs_in_this_paragraph(p_node):
            for child in run:
                name = self._local_name(child)

                if name == "fldChar":
                    fld_type = (
                        child.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldCharType")
                        or child.get("fldCharType")
                    )

                    if fld_type == "begin":
                        in_field = True
                        in_result = False
                    elif fld_type == "separate":
                        in_result = True
                    elif fld_type == "end":
                        in_field = False
                        in_result = False

                    continue

                if name == "instrText":
                    continue

                if name != "t":
                    continue

                if in_field:
                    if in_result:
                        field_result_nodes.append(child)
                else:
                    static_nodes.append(child)

        return static_nodes, field_result_nodes

    @staticmethod
    def _strip_field_result_from_translation(translated, field_result):
        if not translated:
            return translated

        if field_result and translated.endswith(field_result):
            return translated[: -len(field_result)]

        if field_result and re.fullmatch(r"\d{1,2}/\d{4}", field_result.strip()):
            return re.sub(r"\d{1,2}/\d{4}\s*$", "", translated)

        return translated

    def _set_text_nodes(self, nodes, new_text):
        if not nodes:
            return False

        nodes[0].text = new_text

        for node in nodes[1:]:
            node.text = ""

        return True

    def _marker_text_candidates(self, marker_text, align_value=None):
        if not marker_text:
            return []

        candidates = []

        def add(value):
            if value and value not in candidates:
                candidates.append(value)

        marker_text = str(marker_text)
        normalized = unicodedata.normalize("NFKC", marker_text)
        align_value = (align_value or "").lower()

        add(marker_text)
        add(normalized)

        if align_value == "superscript":
            add(normalized.translate(self._SUPERSCRIPT_MAP))
        elif align_value == "subscript":
            add(normalized.translate(self._SUBSCRIPT_MAP))
        else:
            add(normalized.translate(self._SUPERSCRIPT_MAP))
            add(normalized.translate(self._SUBSCRIPT_MAP))

        return candidates

    def _find_marker_in_translation(self, translated_text, marker_text, align_value, start):
        best = None
        for candidate in self._marker_text_candidates(marker_text, align_value):
            idx = translated_text.find(candidate, start)
            if idx < 0:
                continue
            if best is None or idx < best[0] or (idx == best[0] and len(candidate) > len(best[1])):
                best = (idx, candidate)
        return best

    @staticmethod
    def _marker_allows_sign(marker_text):
        return bool(re.search(r"[\+\-\u2212\u207a\u207b\u208a\u208b]", marker_text or ""))

    def _strip_unwanted_marker_artifacts(self, text, marker_text, side):
        if not text or self._marker_allows_sign(marker_text):
            return text
        chars = re.escape(self._VERT_ALIGN_ARTIFACT_CHARS)
        if side == "before":
            return re.sub(fr"[{chars}]+$", "", text)
        return re.sub(fr"^[{chars}]+", "", text)

    def _first_math_symbol(self, text):
        for idx, ch in enumerate(text or ""):
            if ch in self._MATH_SYMBOLS:
                return idx, ch
        return None

    def _run_font_names(self, run):
        names = []
        try:
            if run.font.name:
                names.append(run.font.name)
        except Exception:
            pass

        try:
            rpr = run._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
            if rpr is not None:
                rfonts = rpr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts')
                if rfonts is not None:
                    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                        value = (
                            rfonts.get(f'{{http://schemas.openxmlformats.org/wordprocessingml/2006/main}}{attr}')
                            or rfonts.get(attr)
                        )
                        if value:
                            names.append(value)
        except Exception:
            pass

        return [name.lower() for name in names if name]

    def _run_looks_like_symbol_slot(self, run):
        raw_text = run.text or ""
        repaired_text = self._repair_symbol_encoding(raw_text)
        if self._run_has_symbol_glyph(run):
            return True

        stripped = raw_text.strip()
        if stripped in self._FOLLOW_NEIGHBOR_FORMAT_PUNCTUATION:
            return False
        if self._text_has_normal_content(raw_text):
            return False

        return any(
            any(slot_font in font_name for slot_font in self._SYMBOL_SLOT_FONTS)
            for font_name in self._run_font_names(run)
        )

    def _run_has_symbol_glyph(self, run):
        raw_text = run.text or ""
        repaired_text = self._repair_symbol_encoding(raw_text)
        return (
            any(ch in repaired_text for ch in self._MATH_SYMBOLS)
            or any(ch in raw_text for ch in self._SYMBOL_SLOT_CHARS)
            or (("<=" in raw_text or ">=" in raw_text) and not self._text_has_normal_content(raw_text))
        )

    def _run_is_symbol_spacing_slot(self, run):
        raw_text = run.text or ""
        if raw_text.strip():
            return False
        return any(
            any(slot_font in font_name for slot_font in self._SYMBOL_SLOT_FONTS)
            for font_name in self._run_font_names(run)
        )

    def _best_symbol_slot_run_index(self, runs):
        candidates = [idx for idx, run in enumerate(runs) if self._run_looks_like_symbol_slot(run)]
        if not candidates:
            return None

        glyph_candidates = [idx for idx in candidates if self._run_has_symbol_glyph(runs[idx])]
        if glyph_candidates:
            candidates = glyph_candidates

        original = "".join(self._repair_symbol_encoding(run.text or "") for run in runs)
        original_symbol = self._first_math_symbol(original)
        if not original_symbol:
            return candidates[0]

        symbol_pos, _ = original_symbol
        cursor = 0
        best_idx = candidates[0]
        best_distance = None
        for idx, run in enumerate(runs):
            run_len = len(self._repair_symbol_encoding(run.text or ""))
            if idx in candidates:
                midpoint = cursor + max(run_len, 1) / 2
                distance = abs(midpoint - symbol_pos)
                if best_distance is None or distance < best_distance:
                    best_idx = idx
                    best_distance = distance
            cursor += run_len

        return best_idx

    def _set_exact_text_into_runs_plain(self, runs, text, refresh=True):
        if not runs:
            return False

        text = text or ""
        if len(runs) == 1:
            runs[0].text = text
            if refresh:
                self._refresh_replaced_run_properties(runs)
            return True

        original_lengths = [len(run.text or "") for run in runs]
        idx = 0
        for run_idx, run in enumerate(runs):
            if run_idx == len(runs) - 1:
                chunk = text[idx:]
            else:
                chunk = text[idx:idx + original_lengths[run_idx]]
            run.text = chunk
            idx += len(chunk)

        if refresh:
            self._refresh_replaced_run_properties(runs)
        return True

    def _set_text_using_existing_symbol_slot(self, runs, text):
        symbol_match = self._first_math_symbol(text)
        if not symbol_match:
            return False

        slot_idx = self._best_symbol_slot_run_index(runs)
        if slot_idx is None:
            return False

        symbol_pos, symbol = symbol_match
        before_text = text[:symbol_pos]
        after_text = text[symbol_pos + len(symbol):]
        before_runs = runs[:slot_idx]
        symbol_run = runs[slot_idx]
        after_runs = runs[slot_idx + 1:]
        before_spacing_runs = []
        after_spacing_runs = []

        while before_runs and self._run_is_symbol_spacing_slot(before_runs[-1]):
            before_spacing_runs.append(before_runs.pop())
        if before_text and not before_runs and before_spacing_runs:
            before_runs.extend(reversed(before_spacing_runs))
            before_spacing_runs = []

        while after_runs and self._run_is_symbol_spacing_slot(after_runs[0]):
            after_spacing_runs.append(after_runs.pop(0))
        if after_text and not after_runs and after_spacing_runs:
            after_runs.extend(after_spacing_runs)
            after_spacing_runs = []

        if before_text and not before_runs:
            return False
        if after_text and not after_runs:
            return False

        if before_runs:
            self._set_exact_text_into_runs_plain(before_runs, before_text, refresh=False)
        for run in before_spacing_runs:
            run.text = ""
        symbol_run.text = symbol
        for run in after_spacing_runs:
            run.text = ""
        if after_runs:
            self._set_exact_text_into_runs_plain(after_runs, after_text, refresh=False)

        self._refresh_replaced_run_properties(runs)
        return True

    def _set_exact_text_into_runs(self, runs, text):
        if self._set_text_using_existing_symbol_slot(runs, text or ""):
            return True
        return self._set_exact_text_into_runs_plain(runs, text, refresh=True)

    def _set_text_preserving_vert_align_markers(
        self,
        runs,
        translated_text,
        has_vert_align,
        get_text,
        get_align_value,
        set_text,
        set_normal_runs_exact,
    ):
        markers = []
        for idx, run in enumerate(runs):
            if not has_vert_align(run):
                continue
            marker_text = get_text(run)
            if marker_text:
                markers.append((idx, run, marker_text, get_align_value(run)))

        if not markers:
            return False

        assignments = []
        cursor = 0
        segment_start = 0
        previous_marker_idx = None

        def previous_visible_char(before_idx):
            for run in reversed(runs[:before_idx]):
                text = get_text(run)
                if text:
                    return text[-1]
            return ""

        def next_visible_char(after_idx):
            for run in runs[after_idx + 1:]:
                text = get_text(run)
                if text:
                    return text[0]
            return ""

        def trim_marker_boundary_spaces(chunk, left_marker_idx=None, right_marker_idx=None):
            if left_marker_idx is not None:
                next_char = next_visible_char(left_marker_idx)
                if next_char and not next_char.isspace():
                    chunk = re.sub(r"^\s+", "", chunk)
            if right_marker_idx is not None:
                prev_char = previous_visible_char(right_marker_idx)
                if prev_char and not prev_char.isspace():
                    chunk = re.sub(r"\s+$", "", chunk)
            return chunk

        for run_idx, marker_run, marker_text, align_value in markers:
            found = self._find_marker_in_translation(
                translated_text,
                marker_text,
                align_value,
                cursor,
            )
            if not found:
                return False

            marker_pos, matched_text = found
            chunk = translated_text[cursor:marker_pos]
            chunk = self._strip_unwanted_marker_artifacts(chunk, marker_text, "before")
            chunk = trim_marker_boundary_spaces(
                chunk,
                left_marker_idx=previous_marker_idx,
                right_marker_idx=run_idx,
            )
            normal_runs = [run for run in runs[segment_start:run_idx] if not has_vert_align(run)]

            if normal_runs or chunk.strip():
                if not normal_runs:
                    return False
                assignments.append(("normal", normal_runs, chunk))

            assignments.append(("marker", [marker_run], marker_text))
            cursor = marker_pos + len(matched_text)
            if not self._marker_allows_sign(marker_text):
                while (
                    cursor < len(translated_text)
                    and translated_text[cursor] in self._VERT_ALIGN_ARTIFACT_CHARS
                ):
                    cursor += 1
            segment_start = run_idx + 1
            previous_marker_idx = run_idx

        tail = translated_text[cursor:]
        if markers:
            tail = self._strip_unwanted_marker_artifacts(tail, markers[-1][2], "after")
        tail = trim_marker_boundary_spaces(tail, left_marker_idx=previous_marker_idx)
        normal_runs = [run for run in runs[segment_start:] if not has_vert_align(run)]
        if normal_runs or tail.strip():
            if not normal_runs:
                return False
            assignments.append(("normal", normal_runs, tail))

        for kind, assigned_runs, value in assignments:
            if kind == "normal":
                set_normal_runs_exact(assigned_runs, value)
            else:
                set_text(assigned_runs[0], value)

        return True

    def _set_translated_text_into_runs(self, runs, translated_text, original_text):
        if not runs:
            return False

        if self._run_group_has_vert_align(runs):
            return self._set_text_preserving_vert_align_markers(
                runs,
                translated_text,
                self._run_has_vert_align,
                lambda run: run.text or "",
                self._run_vert_align_value,
                lambda run, value: setattr(run, "text", value),
                self._set_exact_text_into_runs,
            )

        leading = re.match(r"^\s*", original_text).group(0)
        trailing = re.search(r"\s*$", original_text).group(0)
        translated_core = translated_text
        if leading or trailing:
            translated_core = translated_text

        if len(runs) == 1:
            runs[0].text = leading + translated_core + trailing
            self._refresh_replaced_run_properties(runs)
            return True

        if self._first_math_symbol(translated_core):
            if self._set_text_using_existing_symbol_slot(runs, leading + translated_core + trailing):
                return True

        original_run_texts = [run.text or "" for run in runs]
        original_run_texts[0] = original_run_texts[0][len(leading):]
        if trailing:
            original_run_texts[-1] = original_run_texts[-1][:-len(trailing)]

        total_chars = sum(len(t) for t in original_run_texts)
        if total_chars == len(translated_core):
            idx = 0
            for i, run in enumerate(runs):
                chunk_len = len(original_run_texts[i])
                chunk = translated_core[idx:idx + chunk_len]
                if i == 0:
                    run.text = leading + chunk
                elif i == len(runs) - 1:
                    run.text = chunk + trailing
                else:
                    run.text = chunk
                idx += chunk_len
            self._refresh_replaced_run_properties(runs)
            return True

        if total_chars == 0:
            runs[0].text = leading + translated_core + trailing
            for run in runs[1:]:
                run.text = ""
            self._refresh_replaced_run_properties(runs)
            return True

        # Preserve the existing run structure and formatting
        # by redistributing the translated text across the original runs.
        idx = 0
        for i, run in enumerate(runs):
            chunk_len = len(original_run_texts[i])
            if i == 0:
                chunk = translated_core[idx:idx + chunk_len]
                run.text = leading + chunk
                idx += len(chunk)
            elif i == len(runs) - 1:
                chunk = translated_core[idx:]
                run.text = chunk + trailing
                idx = len(translated_core)
            else:
                chunk = translated_core[idx:idx + chunk_len]
                run.text = chunk
                idx += len(chunk)

        for run in runs[i + 1:]:
            run.text = ""

        self._refresh_replaced_run_properties(runs)
        return True

    @classmethod
    def _text_should_follow_neighbor_format(cls, text):
        stripped = (text or "").strip()
        if not stripped:
            return False
        return stripped in cls._FOLLOW_NEIGHBOR_FORMAT_PUNCTUATION

    @staticmethod
    def _text_has_normal_content(text):
        return any(ch.isalnum() for ch in text or "")

    def _copy_run_properties(self, source_run, target_run):
        if source_run is target_run or self._run_has_vert_align(target_run):
            return
        try:
            target_rpr = target_run._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
            if target_rpr is not None:
                target_run._element.remove(target_rpr)

            source_rpr = source_run._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
            if source_rpr is not None:
                target_run._element.insert(0, deepcopy(source_rpr))
        except Exception:
            pass

    def _nearest_normal_format_run(self, runs, index):
        for distance in range(1, len(runs)):
            for candidate_index in (index - distance, index + distance):
                if candidate_index < 0 or candidate_index >= len(runs):
                    continue
                candidate = runs[candidate_index]
                if self._run_has_vert_align(candidate) or self._run_has_drawing_or_field(candidate):
                    continue
                if self._text_has_normal_content(candidate.text or ""):
                    return candidate
        return None

    def _align_symbol_punctuation_run_formatting(self, runs):
        for index, run in enumerate(runs):
            if self._run_has_vert_align(run) or self._run_has_drawing_or_field(run):
                continue
            if not self._text_should_follow_neighbor_format(run.text or ""):
                continue
            source = self._nearest_normal_format_run(runs, index)
            if source is not None:
                self._copy_run_properties(source, run)

    def _refresh_replaced_run_properties(self, runs):
        self._align_symbol_punctuation_run_formatting(runs)
        for run in runs:
            # Skip vert-aligned runs - they must be preserved exactly as-is
            if self._run_has_vert_align(run):
                continue
            try:
                rpr = run._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
                if rpr is not None:
                    run._element.remove(rpr)
                    run._element.insert(0, deepcopy(rpr))
            except Exception:
                pass

    def _run_vert_align_value(self, run):
        try:
            rpr = run._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
            if rpr is None:
                return None
            vert_align = rpr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}vertAlign')
            if vert_align is None:
                return None
            return (
                vert_align.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')
                or vert_align.get('val')
            )
        except Exception:
            return None

    def _run_has_vert_align(self, run):
        return self._run_vert_align_value(run) is not None

    def _run_group_has_vert_align(self, runs):
        return any(self._run_has_vert_align(run) for run in runs)

    def _replace_field_aware_paragraph(self, p_node, filename, ctx_prefix, body_idx, p_idx):
        static_nodes, field_result_nodes = self._field_aware_text_nodes(p_node)

        if not static_nodes or not field_result_nodes:
            return False

        static_text = "".join(node.text or "" for node in static_nodes)
        field_result = "".join(node.text or "" for node in field_result_nodes)
        original = f"{static_text}{field_result}".strip()

        if not original:
            return False

        ctx = f"{filename.replace('/', '_')}.{ctx_prefix}{body_idx}.p{p_idx}"
        translated, _ = self._lookup_translation(original, context=ctx)

        if translated is None:
            translated, _ = self._lookup_translation(static_text.strip(), context=ctx)

        if translated is None:
            cleaned_static = self._strip_trailing_match_chars(static_text.strip())
            if cleaned_static and cleaned_static != static_text.strip():
                translated, _ = self._lookup_translation(cleaned_static, context=ctx)

        if not translated or translated in (original, static_text.strip()):
            return False

        translated_static = self._strip_field_result_from_translation(translated, field_result)

        if translated_static == static_text:
            return False

        changed = self._set_text_nodes(static_nodes, translated_static)

        if changed:
            self.match_log.append({
                "original": original,
                "normalized_key": self._make_key(self.icon_slash_pattern.sub('', original)),
                "match_type": "field_preserving",
                "translation": translated_static + field_result,
                "context": ctx,
            })

        return changed



    @staticmethod
    def _part_is_linked_to_previous(part):
        try:
            return bool(part.is_linked_to_previous)
        except Exception:
            return False

    def _iter_header_footer_parts(self, section, section_idx):
        candidates = (
            ("header", "primary", section.header),
            ("footer", "primary", section.footer),
            ("header", "first_page", section.first_page_header),
            ("footer", "first_page", section.first_page_footer),
            ("header", "even_page", section.even_page_header),
            ("footer", "even_page", section.even_page_footer),
        )
        for kind, label, part in candidates:
            if self._part_is_linked_to_previous(part):
                continue
            yield f"{kind}{section_idx}.{label}", part

    @staticmethod
    def _iter_context_candidates(context):
        yield context
        legacy_context = re.sub(r'\.paragraph\d+$', '', context)
        if legacy_context != context:
            yield legacy_context

    def _iter_header_footer_table_paragraphs(self, table, context_prefix):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                cell_prefix = f"{context_prefix}_row{r_idx}_cell{c_idx}"
                for p_idx, paragraph in enumerate(cell.paragraphs, start=1):
                    yield f"{cell_prefix}.paragraph{p_idx}", paragraph
                for n_idx, nested_table in enumerate(cell.tables):
                    yield from self._iter_header_footer_table_paragraphs(
                        nested_table, f"{cell_prefix}.nested{n_idx}"
                    )

    def _iter_header_footer_paragraphs(self, part, context_prefix):
        for p_idx, paragraph in enumerate(part.paragraphs, start=1):
            yield f"{context_prefix}.paragraph{p_idx}", paragraph
        for t_idx, table in enumerate(part.tables):
            yield from self._iter_header_footer_table_paragraphs(
                table, f"{context_prefix}.table{t_idx}"
            )


    def _run_has_drawing_or_field(self, run):
        try:
            return bool(
                run._element.xpath('.//*[local-name()="drawing"]')
                or run._element.xpath('.//*[local-name()="pict"]')
                or run._element.xpath('.//*[local-name()="object"]')
                or run._element.xpath('.//*[local-name()="fldChar"]')
                or run._element.xpath('.//*[local-name()="instrText"]')
            )
        except Exception:
            return False

    def _replace_text_in_run_group(self, runs, context=None, paragraph=None, at_start=False):
        """Translate one consecutive group of plain runs; keep drawings/text boxes untouched."""
        if not runs:
            return False

        original_text = "".join(run.text or "" for run in runs)
        stripped = original_text.strip()
        if not stripped or self.icon_token_re.search(stripped):
            return False

        translated_text = self._translate_text(stripped, context=context)
        translated_text = apply_replacement_case(
            stripped, translated_text, paragraph, self.target_lang, at_start=at_start,
        )
        if not translated_text or translated_text == stripped:
            return False

        translated_text = self._apply_bullet_number_prefix(stripped, translated_text)

        return self._set_translated_text_into_runs(runs, translated_text, original_text)

    def _replace_text_in_paragraph_preserving_drawings(self, paragraph, context=None):
        """
        For paragraphs that contain a drawing/text box or vert-aligned text, do not
        replace the special runs themselves. Instead, translate only consecutive plain
        text runs outside drawings/fields/vertAlign runs.
        """
        changed = False
        group = []
        at_start = True

        for run in paragraph.runs:
            if self._run_has_drawing_or_field(run) or self._run_has_vert_align(run):
                if self._replace_text_in_run_group(group, context=context, paragraph=paragraph, at_start=at_start):
                    changed = True
                # Later fragments may begin inside a sentence.
                at_start = False
                group = []
                continue

            if run.text:
                group.append(run)
            else:
                if self._replace_text_in_run_group(group, context=context, paragraph=paragraph, at_start=at_start):
                    changed = True
                if group:
                    at_start = False
                group = []

        if self._replace_text_in_run_group(group, context=context, paragraph=paragraph, at_start=at_start):
            changed = True

        return changed

    def _replace_text_in_paragraph(self, paragraph, context=None):

        if self.icon_token_re.search(paragraph.text or ""):
            return

        # Critical: a paragraph may contain a drawing/text box plus normal text.
        # Replacing the whole paragraph deletes the text box and can leave the
        # normal text untranslated when we simply skip the paragraph. Instead,
        # translate only consecutive plain text runs outside drawings/fields.
        if self._para_has_drawing(paragraph):
            self._replace_text_in_paragraph_preserving_drawings(paragraph, context=context)
            return

        original_text = (paragraph.text or "").strip()
        if not original_text:
            return

        translated_text = self._translate_text(original_text, context=context)
        translated_text = apply_replacement_case(
            original_text, translated_text, paragraph, self.target_lang,
        )
        if translated_text and translated_text != original_text:
            translated_text = self._apply_bullet_number_prefix(original_text, translated_text)
            if paragraph.runs:
                self._set_translated_text_into_runs(paragraph.runs, translated_text, original_text)


    def _process_document(self):
        doc = Document(self.input_docx)
        self.total_count = self._count_elements(doc)
        print(f"Processing {self.total_count} elements...")

        with tqdm(total=self.total_count, desc="Processing document", unit="element") as pbar:
            for para in doc.paragraphs:
                self._replace_text_in_paragraph(para)
                self.processed_count += 1
                pbar.update(1)

            for table in doc.tables:
                self._process_table_with_progress(table, pbar)

            for s_idx, section in enumerate(doc.sections):
                for context, part in self._iter_header_footer_parts(section, s_idx):
                    for para_context, para in self._iter_header_footer_paragraphs(part, context):
                        self._replace_text_in_paragraph(para, context=para_context)
                        self.processed_count += 1
                        pbar.update(1)

        doc.save(self.output_docx)

    def _count_elements(self, doc):
        count = len(doc.paragraphs)
        for table in doc.tables:
            count += self._count_table_elements(table)

        for s_idx, section in enumerate(doc.sections):
            for _, part in self._iter_header_footer_parts(section, s_idx):
                count += sum(1 for _ in self._iter_header_footer_paragraphs(part, "count"))
        return count

    def _count_table_elements(self, table):
        count = 0
        for row in table.rows:
            for cell in row.cells:
                count += len(cell.paragraphs)
                for nested_table in cell.tables:
                    count += self._count_table_elements(nested_table)
        return count

    def _process_table_with_progress(self, table, pbar):
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    self._replace_text_in_paragraph(para)
                    self.processed_count += 1
                    pbar.update(1)
                for nested_table in cell.tables:
                    self._process_table_with_progress(nested_table, pbar)

    

    @staticmethod
    def _bytes_might_have_shapes(blob: bytes) -> bool:
        return any(marker in blob for marker in DocxTranslator._FAST_MARKERS)

    def _texts_localname(self, node, tag_local):
        return [t.text for t in node.xpath(f".//*[local-name()='{tag_local}']") if t is not None and t.text]

    def _set_texts_localname(self, node, tag_local, new_text):
        nodes = node.xpath(f".//*[local-name()='{tag_local}']")
        if not nodes:
            return False
        nodes[0].text = new_text
        for n in nodes[1:]:
            n.text = ""
        return True

    def _xml_run_text(self, run_node):
        return "".join(
            node.text or ""
            for node in run_node.xpath(".//*[local-name()='t']")
        )

    def _set_xml_run_text(self, run_node, text):
        nodes = run_node.xpath(".//*[local-name()='t']")
        if not nodes:
            return False
        nodes[0].text = text or ""
        for node in nodes[1:]:
            node.text = ""
        return True

    def _direct_child_by_local_name(self, node, local_name):
        for child in node:
            if self._local_name(child) == local_name:
                return child
        return None

    def _copy_xml_run_properties(self, source_run, target_run):
        if source_run is target_run or self._xml_run_has_vert_align(target_run):
            return
        try:
            if etree.QName(source_run).namespace != etree.QName(target_run).namespace:
                return

            target_rpr = self._direct_child_by_local_name(target_run, "rPr")
            if target_rpr is not None:
                target_run.remove(target_rpr)

            source_rpr = self._direct_child_by_local_name(source_run, "rPr")
            if source_rpr is not None:
                target_run.insert(0, deepcopy(source_rpr))
        except Exception:
            pass

    def _nearest_normal_format_xml_run(self, runs, index):
        for distance in range(1, len(runs)):
            for candidate_index in (index - distance, index + distance):
                if candidate_index < 0 or candidate_index >= len(runs):
                    continue
                candidate = runs[candidate_index]
                if self._xml_run_has_vert_align(candidate):
                    continue
                if self._text_has_normal_content(self._xml_run_text(candidate)):
                    return candidate
        return None

    def _align_xml_symbol_punctuation_run_formatting(self, runs):
        for index, run in enumerate(runs):
            if self._xml_run_has_vert_align(run):
                continue
            if not self._text_should_follow_neighbor_format(self._xml_run_text(run)):
                continue
            source = self._nearest_normal_format_xml_run(runs, index)
            if source is not None:
                self._copy_xml_run_properties(source, run)

    def _xml_run_font_names(self, run_node):
        names = []
        try:
            rpr = self._direct_child_by_local_name(run_node, "rPr")
            if rpr is not None:
                for node in rpr.iter():
                    name = self._local_name(node)
                    if name == "rFonts":
                        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                            value = (
                                node.get(f'{{http://schemas.openxmlformats.org/wordprocessingml/2006/main}}{attr}')
                                or node.get(attr)
                            )
                            if value:
                                names.append(value)
                    elif name in ("latin", "ea", "cs"):
                        value = node.get("typeface")
                        if value:
                            names.append(value)
        except Exception:
            pass
        return [name.lower() for name in names if name]

    def _xml_run_looks_like_symbol_slot(self, run_node):
        raw_text = self._xml_run_text(run_node)
        repaired_text = self._repair_symbol_encoding(raw_text)
        if self._xml_run_has_symbol_glyph(run_node):
            return True

        stripped = raw_text.strip()
        if stripped in self._FOLLOW_NEIGHBOR_FORMAT_PUNCTUATION:
            return False
        if self._text_has_normal_content(raw_text):
            return False

        return any(
            any(slot_font in font_name for slot_font in self._SYMBOL_SLOT_FONTS)
            for font_name in self._xml_run_font_names(run_node)
        )

    def _xml_run_has_symbol_glyph(self, run_node):
        raw_text = self._xml_run_text(run_node)
        repaired_text = self._repair_symbol_encoding(raw_text)
        return (
            any(ch in repaired_text for ch in self._MATH_SYMBOLS)
            or any(ch in raw_text for ch in self._SYMBOL_SLOT_CHARS)
            or (("<=" in raw_text or ">=" in raw_text) and not self._text_has_normal_content(raw_text))
        )

    def _xml_run_is_symbol_spacing_slot(self, run_node):
        raw_text = self._xml_run_text(run_node)
        if raw_text.strip():
            return False
        return any(
            any(slot_font in font_name for slot_font in self._SYMBOL_SLOT_FONTS)
            for font_name in self._xml_run_font_names(run_node)
        )

    def _best_xml_symbol_slot_run_index(self, runs):
        candidates = [idx for idx, run in enumerate(runs) if self._xml_run_looks_like_symbol_slot(run)]
        if not candidates:
            return None

        glyph_candidates = [idx for idx in candidates if self._xml_run_has_symbol_glyph(runs[idx])]
        if glyph_candidates:
            candidates = glyph_candidates

        original = "".join(self._repair_symbol_encoding(self._xml_run_text(run)) for run in runs)
        original_symbol = self._first_math_symbol(original)
        if not original_symbol:
            return candidates[0]

        symbol_pos, _ = original_symbol
        cursor = 0
        best_idx = candidates[0]
        best_distance = None
        for idx, run in enumerate(runs):
            run_len = len(self._repair_symbol_encoding(self._xml_run_text(run)))
            if idx in candidates:
                midpoint = cursor + max(run_len, 1) / 2
                distance = abs(midpoint - symbol_pos)
                if best_distance is None or distance < best_distance:
                    best_idx = idx
                    best_distance = distance
            cursor += run_len
        return best_idx

    def _set_exact_text_into_xml_runs_plain(self, runs, text, align_formatting=True):
        if not runs:
            return False

        text = text or ""
        if len(runs) == 1:
            return self._set_xml_run_text(runs[0], text)

        original_lengths = [len(self._xml_run_text(run)) for run in runs]
        idx = 0
        changed = False
        for run_idx, run in enumerate(runs):
            if run_idx == len(runs) - 1:
                chunk = text[idx:]
            else:
                chunk = text[idx:idx + original_lengths[run_idx]]
            changed = self._set_xml_run_text(run, chunk) or changed
            idx += len(chunk)

        if align_formatting:
            self._align_xml_symbol_punctuation_run_formatting(runs)
        return changed

    def _set_xml_text_using_existing_symbol_slot(self, runs, text):
        symbol_match = self._first_math_symbol(text)
        if not symbol_match:
            return False

        slot_idx = self._best_xml_symbol_slot_run_index(runs)
        if slot_idx is None:
            return False

        symbol_pos, symbol = symbol_match
        before_text = text[:symbol_pos]
        after_text = text[symbol_pos + len(symbol):]
        before_runs = runs[:slot_idx]
        symbol_run = runs[slot_idx]
        after_runs = runs[slot_idx + 1:]
        before_spacing_runs = []
        after_spacing_runs = []

        while before_runs and self._xml_run_is_symbol_spacing_slot(before_runs[-1]):
            before_spacing_runs.append(before_runs.pop())
        if before_text and not before_runs and before_spacing_runs:
            before_runs.extend(reversed(before_spacing_runs))
            before_spacing_runs = []

        while after_runs and self._xml_run_is_symbol_spacing_slot(after_runs[0]):
            after_spacing_runs.append(after_runs.pop(0))
        if after_text and not after_runs and after_spacing_runs:
            after_runs.extend(after_spacing_runs)
            after_spacing_runs = []

        if before_text and not before_runs:
            return False
        if after_text and not after_runs:
            return False

        if before_runs:
            self._set_exact_text_into_xml_runs_plain(before_runs, before_text, align_formatting=False)
        for run in before_spacing_runs:
            self._set_xml_run_text(run, "")
        self._set_xml_run_text(symbol_run, symbol)
        for run in after_spacing_runs:
            self._set_xml_run_text(run, "")
        if after_runs:
            self._set_exact_text_into_xml_runs_plain(after_runs, after_text, align_formatting=False)

        self._align_xml_symbol_punctuation_run_formatting(runs)
        return True

    def _set_exact_text_into_xml_runs(self, runs, text):
        if self._set_xml_text_using_existing_symbol_slot(runs, text or ""):
            return True
        return self._set_exact_text_into_xml_runs_plain(runs, text, align_formatting=True)

    def _xml_run_vert_align_value(self, run_node):
        try:
            for rpr in run_node.xpath("./*[local-name()='rPr']"):
                vert_align = rpr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}vertAlign')
                if vert_align is not None:
                    return (
                        vert_align.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')
                        or vert_align.get('val')
                    )

                baseline = rpr.get("baseline")
                if baseline is not None:
                    baseline_value = int(baseline)
                    if baseline_value > 0:
                        return "superscript"
                    if baseline_value < 0:
                        return "subscript"
        except Exception:
            return None

        return None

    def _xml_run_has_vert_align(self, run_node):
        return self._xml_run_vert_align_value(run_node) is not None

    def _set_translated_text_into_xml_runs(self, runs, translated_text):
        if not runs:
            return False

        if any(self._xml_run_has_vert_align(run) for run in runs):
            return self._set_text_preserving_vert_align_markers(
                runs,
                translated_text,
                self._xml_run_has_vert_align,
                self._xml_run_text,
                self._xml_run_vert_align_value,
                self._set_xml_run_text,
                self._set_exact_text_into_xml_runs,
            )

        return self._set_exact_text_into_xml_runs(runs, translated_text)

    def _replace_in_paragraph_like_node(self, p_node, filename, ctx_prefix, body_idx, p_idx):
        if self._has_nested_paragraph(p_node):
            return False

        if self._paragraph_like_node_has_field(p_node):
            return self._replace_field_aware_paragraph(
                p_node,
                filename,
                ctx_prefix,
                body_idx,
                p_idx,
            )

        runs = [
            run
            for run in self._runs_in_this_paragraph(p_node)
            if self._xml_run_text(run)
        ]

        if runs:
            texts = [self._xml_run_text(run) for run in runs]
        else:
            texts = self._texts_localname(p_node, "t")

        if not texts:
            return False
        original = "".join(texts).strip()
        if not original:
            return False
        if self.icon_token_re.search(original):
            return False

        ctx = f"{filename.replace('/', '_')}.{ctx_prefix}{body_idx}.p{p_idx}"
        translated = self._translate_text(original, context=ctx, log_untranslated=False)
        translated = apply_replacement_case(original, translated, p_node, self.target_lang)
        if not translated or translated == original:
            return False

        translated = self._apply_bullet_number_prefix(original, translated)
        if runs:
            changed = self._set_translated_text_into_xml_runs(runs, translated)
        else:
            changed = self._set_texts_localname(p_node, "t", translated)
        if changed:
            ctx = f"{filename.replace('/', '_')}.{ctx_prefix}{body_idx}.p{p_idx}"
            self.match_log.append({
                "original": original,
                "normalized_key": self._make_key(self.icon_slash_pattern.sub('', original)),
                "match_type": "direct_or_fuzzy",
                "translation": translated,
                "context": ctx
            })
        return changed


    def _replace_side_doc_id_in_p_node(self, p_node):
        """Patch side document-ID paragraphs inside text boxes without relying on JSON/context."""
        if not self.target_lang:
            return False

        if self._has_nested_paragraph(p_node):
            return False

        if self._paragraph_like_node_has_field(p_node):
            static_nodes, field_result_nodes = self._field_aware_text_nodes(p_node)
            if not static_nodes or not field_result_nodes:
                return False

            static_text = "".join(node.text or "" for node in static_nodes)
            field_result = "".join(node.text or "" for node in field_result_nodes)
            full_text = f"{static_text}{field_result}".strip()
            translated = self._translate_side_doc_id(full_text)
            if not translated:
                return False

            translated_static = self._strip_field_result_from_translation(translated, field_result)
            if translated_static == static_text:
                return False
            return self._set_text_nodes(static_nodes, translated_static)

        text_nodes = p_node.xpath(".//*[local-name()='t']")
        if not text_nodes:
            return False

        full_text = "".join(node.text or "" for node in text_nodes).strip()
        translated = self._translate_side_doc_id(full_text)
        if not translated or translated == full_text:
            return False
        return self._set_text_nodes(text_nodes, translated)

    def _patch_side_doc_ids_in_xml_root(self, root):
        changed = False
        for p in root.xpath(".//*[local-name()='p']"):
            if self._replace_side_doc_id_in_p_node(p):
                changed = True
        return changed

    @classmethod
    def patch_side_doc_ids_inplace(cls, docx_path, target_lang, temp_dir=None):
        helper = cls(docx_path, None, docx_path, target_lang=target_lang, log_dir=temp_dir)
        return helper._patch_side_doc_ids_inplace(docx_path, helper.target_lang)

    def _patch_side_doc_ids_inplace(self, docx_path, target_lang=None):
        if target_lang:
            self.target_lang = self._normalize_lang_code(target_lang)

        if not self.target_lang or not docx_path or not os.path.exists(docx_path):
            return False

        temp_zip = self._temp_artifact_path(docx_path, ".sidefix.tmpzip")
        any_changed = False

        with ZipFile(docx_path, 'r') as zin, ZipFile(temp_zip, 'w') as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                    try:
                        root = etree.fromstring(data)
                    except Exception:
                        zout.writestr(item, data)
                        continue
                    if self._patch_side_doc_ids_in_xml_root(root):
                        any_changed = True
                        data = etree.tostring(root, encoding='utf-8', xml_declaration=True)
                zout.writestr(item, data)

        if any_changed:
            os.replace(temp_zip, docx_path)
        else:
            try:
                os.remove(temp_zip)
            except OSError:
                pass
        return any_changed

    def _process_shapes_via_zip(self):
        temp_zip = self._temp_artifact_path(self.output_docx, ".tmpzip")

        with ZipFile(self.output_docx, 'r') as zin, ZipFile(temp_zip, 'w') as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                item_changed = False

                if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                    try:
                        root = etree.fromstring(data)
                    except Exception:
                        zout.writestr(item, data)
                        continue

                    for p_idx, p in enumerate(root.xpath(".//*[local-name()='p']"), start=1):
                        if self._replace_in_paragraph_like_node(
                            p,
                            item.filename,
                            "xml",
                            1,
                            p_idx,
                        ):
                            item_changed = True

                    if self._patch_side_doc_ids_in_xml_root(root):
                        item_changed = True

                    try:
                        if item_changed:
                            new_data = etree.tostring(root, encoding='utf-8', xml_declaration=True)
                            zout.writestr(item, new_data)
                        else:
                            zout.writestr(item, data)
                    except Exception:
                        zout.writestr(item, data)
                else:
                    zout.writestr(item, data)

        if os.path.exists(temp_zip):
            try:
                os.replace(temp_zip, self.output_docx)
            except Exception:
                try:
                    os.remove(self.output_docx)
                except Exception:
                    pass
                os.rename(temp_zip, self.output_docx)

    def _update_fields_and_toc(self):
        print("Updating fields and TOC...")
        word = None
        doc = None
        try:
            word = create_word_application(visible=False, display_alerts=False)
            doc = open_word_document(word, self.output_docx)
            doc.Fields.Update()
            for toc in doc.TablesOfContents:
                toc.Update()
            time.sleep(0.2)
            doc.Save()
        finally:
            if doc:
                doc.Close(SaveChanges=True)
            if word:
                quit_word_application(word)
            gc.collect()
