import os
import json
import tempfile
import uuid
import re
import unicodedata
import sys
import gc
import time
import difflib
from zipfile import ZipFile
from docx import Document
from lxml import etree
from tqdm import tqdm
try:
    from .replacement_case import apply_replacement_case
except ImportError:
    from replacement_case import apply_replacement_case
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application

try:
    from .docx_replace_all_5 import DocxTranslator
except ImportError:
    from docx_replace_all_5 import DocxTranslator


class DocmTranslator:
    def __init__(self, input_docm_path, translation_json_path, output_docm_path, target_lang=None):
        self.input_docm = input_docm_path
        self.translation_json = translation_json_path
        self.output_docm = output_docm_path
        self.target_lang = self._normalize_lang_code(target_lang) or self._infer_target_lang()
        work_dir = os.path.dirname(os.path.abspath(output_docm_path)) or tempfile.gettempdir()
        os.makedirs(work_dir, exist_ok=True)
        output_stem = os.path.splitext(os.path.basename(output_docm_path))[0]
        self.temp_docx = os.path.join(work_dir, f"{output_stem}_trans_temp.docx")
        self.temp_original_docx = self.temp_docx
        self.temp_processed_docx = os.path.join(
            work_dir,
            f"trans_processed_{uuid.uuid4().hex}.docx"
        )
        self.translations_by_key = None
        self.translations_by_context = None
        self.processed_count = 0
        self.total_count = 0
        self.untranslated = []
        self.match_log = []
        self.icon_pattern = re.compile(r'/\s*\)')
        self.side_doc_id_re = re.compile(
            r"^(?P<doc_id>[A-Z]{2}_[A-Z0-9]+(?:_[A-Z0-9]+)*?)_"
            r"(?P<src_lang>[A-Z]{2}(?:-[A-Z]{2})?)"
            r"(?P<sep>\s*\|\s*)"
            r"(?P<date>\d{1,2}/\d{4})$",
            re.IGNORECASE,
        )
        self._FAST_MARKERS = (
            b"txbxContent",
            b"txBody",
            b"textbox",
            b"AlternateContent",
            b"sdtContent",
        )

    def run(self):
        source_docx = None
        try:
            self._convert_docm_to_docx()
            source_docx = self.temp_docx

            translator = DocxTranslator(
                source_docx,
                self.translation_json,
                self.temp_processed_docx,
                target_lang=self.target_lang,
            )
            translator.run()
            if not self.target_lang:
                self.target_lang = getattr(translator, "target_lang", None)

            self._rename_logs(translator)

            self._restore_and_translate_headers_footers_from_source(
                source_docx,
                self.temp_processed_docx
            )

            self.temp_docx = self.temp_processed_docx
            self._patch_side_doc_ids_inplace(self.temp_docx)
            self._update_fields_and_toc()
            self._patch_side_doc_ids_inplace(self.temp_docx)
            self._convert_docx_to_docm()
            self._patch_side_doc_ids_inplace(self.output_docm)

            print(f"\nTranslation complete: {self.output_docm}")

        except Exception as e:
            print(f"\nError during processing: {str(e)}", file=sys.stderr)
            import traceback
            traceback.print_exc()

        finally:
            self._cleanup_temp_file()

    @staticmethod
    def _normalize_lang_code(code):
        if not code:
            return None

        return str(code).strip().upper().replace("_", "-")

    def _infer_target_lang(self):
        candidates = [self.translation_json, self.output_docm]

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
        if not text or not self.target_lang:
            return None

        cleaned = self._clean_segment_text(text)
        match = self.side_doc_id_re.match(cleaned)

        if not match:
            return None

        return (
            f"{match.group('doc_id')}_{self.target_lang}"
            f"{match.group('sep')}{match.group('date')}"
        )

    def _patch_side_doc_ids_inplace(self, document_path):
        if not self.target_lang or not document_path or not os.path.exists(document_path):
            return False

        patcher = getattr(DocxTranslator, "patch_side_doc_ids_inplace", None)

        if not patcher:
            return False

        try:
            return bool(patcher(document_path, self.target_lang))
        except Exception as exc:
            print(f"Side document ID patch skipped: {exc}", file=sys.stderr)
            return False

    def _rename_logs(self, translator):
        out_base = os.path.splitext(self.output_docm)[0]

        source_bases = []

        if hasattr(translator, "output_docx"):
            source_bases.append(os.path.splitext(translator.output_docx)[0])

        source_bases.append(os.path.splitext(self.temp_processed_docx)[0])

        for suffix in ("_untranslated_log.json", "_match_log.json"):
            dst = out_base + suffix

            for base in source_bases:
                src = base + suffix

                if os.path.exists(src):
                    try:
                        os.replace(src, dst)
                    except Exception:
                        try:
                            os.remove(dst)
                        except Exception:
                            pass

                        try:
                            os.rename(src, dst)
                        except Exception:
                            pass

                    break

    def _convert_docm_to_docx(self):
        print("Converting DOCM to DOCX...")
        word = None
        doc = None

        try:
            word = create_word_application(visible=False, display_alerts=False)
            doc = open_word_document(word, self.input_docm)
            doc.SaveAs2(self.temp_docx, FileFormat=16)

        finally:
            if doc:
                doc.Close(SaveChanges=False)
                doc = None

            if word:
                quit_word_application(word)
                word = None

            gc.collect()

    def _convert_docx_to_docm(self):
        print("Converting DOCX to DOCM...")
        word = None
        doc = None

        try:
            word = create_word_application(visible=False, display_alerts=False)
            doc = open_word_document(word, self.temp_docx)
            doc.SaveAs2(self.output_docm, FileFormat=13)

        finally:
            if doc:
                doc.Close(SaveChanges=False)
                doc = None

            if word:
                quit_word_application(word)
                word = None

            gc.collect()

    def _cleanup_temp_file(self):
        paths = {
            self.temp_original_docx,
            self.temp_docx,
            self.temp_processed_docx,
        }

        for path in paths:
            if path and os.path.exists(path):
                try:
                    os.remove(path)
                except Exception:
                    print(f"Temporary file exists (cleanup deferred): {path}")

    def _save_untranslated_log(self, path=None):
        if not path:
            path = os.path.splitext(self.output_docm)[0] + "_untranslated_log.json"

        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.untranslated, f, ensure_ascii=False, indent=2)

        print(f"\nUntranslated log saved: {path}")

    def _save_match_log(self):
        path = os.path.splitext(self.output_docm)[0] + "_match_log.json"

        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.match_log, f, ensure_ascii=False, indent=2)

        print(f"\nMatch log saved: {path}")

    def _load_translation_map(self):
        if self.translations_by_key is not None and self.translations_by_context is not None:
            return

        print("Loading translation map...")

        with open(self.translation_json, "r", encoding="utf-8") as f:
            data = json.load(f)

        self.translations_by_key = {}
        self.translations_by_context = {}
        derived_candidates = []

        for entry in tqdm(data, desc="Processing translation entries"):
            if not entry.get("original") or not entry.get("translation"):
                continue

            clean_original = self.icon_pattern.sub("", entry["original"])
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

            key = self._make_key(original_part)
            if self._translation_is_effectively_original(original_part, translation_part):
                continue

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

    def _normalize_label_prefix(self, text):
        text = re.sub(
            r"^(Tab\.?|Abb\.?)\s*[:：]?",
            lambda m: m.group(1) + ".:",
            text,
            flags=re.IGNORECASE,
        )
        return text

    def _normalize_text(self, text):
        if not text:
            return ""

        text = unicodedata.normalize("NFKC", text)
        text = text.replace("\u00A0", " ")
        text = self._normalize_label_prefix(text)
        text = re.sub(r"^\d+[\.)]\s*", "", text)
        text = re.sub(r"^[a-zA-Z][\.)]\s*", "", text)
        text = re.sub(r"([a-zA-Z])(\d)", r"\1 \2", text)
        text = re.sub(r"(\d)([a-zA-Z])", r"\1 \2", text)
        text = re.sub(r"([a-zA-Z])([%°])", r"\1 \2", text)

        bullet_chars = r"\-•\u2010-\u2015\u2022\u25A0\u25CF\u2219\u2023\u2043"
        text = re.sub(fr"^[\s{bullet_chars}]+", "", text)
        text = re.sub(r"\s+", " ", text)

        return text.strip()

    def _make_key(self, text):
        normalized = self._normalize_text(text)

        if re.match(r"^[\-•‣]\s", normalized):
            normalized = normalized[0] + normalized[2:]

        return normalized.replace(" ", "").lower()

    def _fuzzy_key_search(self, key):
        if not self.translations_by_key:
            return None

        possible_keys = list(self.translations_by_key.keys())
        matches = difflib.get_close_matches(key, possible_keys, n=1, cutoff=0.95)

        if matches:
            return matches[0]

        return None

    def _ensure_proper_spacing(self, text):
        protected = {}

        def repl(m):
            key = f"@@@{len(protected)}@@@"
            protected[key] = m.group(0)
            return key

        text = re.sub(r"\b[A-Za-z0-9]+(?:_[A-Za-z0-9]+){2,}\b", repl, text)
        text = re.sub(r"\b\d+[A-Z]{2,}\b", repl, text)
        text = re.sub(r"\b[A-Z]{2,}\d+\b", repl, text)
        text = re.sub(r"([a-zA-Z])(\d)", r"\1 \2", text)
        text = re.sub(r"(\d)([a-zA-Z])", r"\1 \2", text)
        text = re.sub(r"([a-zA-Z])([%°])", r"\1 \2", text)

        for k, v in protected.items():
            text = text.replace(k, v)

        if re.match(r"^[\-•‣][^\s]", text):
            text = text[0] + " " + text[1:]

        return text

    def _is_header_footer_context(self, context):
        if not context:
            return False

        context = str(context).lower()

        return (
            context.startswith("header")
            or context.startswith("footer")
            or "word_header" in context
            or "word_footer" in context
            or ".header" in context
            or ".footer" in context
        )

    def _translate_text_direct_only(self, text, match_type_prefix="direct"):
        if not text:
            return text

        clean_text = self.icon_pattern.sub("", text)
        key = self._make_key(clean_text)

        translated = None
        match_type = match_type_prefix

        side_doc_id_translation = self._translate_side_doc_id(clean_text)

        if side_doc_id_translation and self._make_key(side_doc_id_translation) != key:
            translated = side_doc_id_translation
            match_type = "side_doc_id"

        if not translated:
            translated = self.translations_by_key.get(key) if self.translations_by_key else None

        if not translated:
            fuzzy_key = self._fuzzy_key_search(key)

            if fuzzy_key:
                translated = self.translations_by_key[fuzzy_key]
                match_type = f"fuzzy_{match_type_prefix}"

        if not translated:
            return text

        translated = self._ensure_proper_spacing(translated)

        self.match_log.append({
            "original": text,
            "normalized_key": key,
            "match_type": match_type,
            "translation": translated,
        })

        return translated

    def _translate_text(self, text, context=None):
        if not text:
            return text

        clean_text = self.icon_pattern.sub("", text)
        key = self._make_key(clean_text)
        translated = None
        match_type = "direct"
        is_header_footer = self._is_header_footer_context(context)
        side_doc_id_translation = self._translate_side_doc_id(clean_text)

        if side_doc_id_translation and self._make_key(side_doc_id_translation) != key:
            translated = side_doc_id_translation
            match_type = "side_doc_id"

        if not translated and context and not is_header_footer and getattr(self, "translations_by_context", None):
            for candidate in self._iter_context_candidates(context):
                translated = self.translations_by_context.get(candidate)

                if translated:
                    match_type = "context"
                    break

        if not translated:
            translated = self.translations_by_key.get(key) if self.translations_by_key else None
            match_type = "direct_header_footer" if is_header_footer else "direct"

        if not translated:
            fuzzy_key = self._fuzzy_key_search(key)

            if fuzzy_key:
                translated = self.translations_by_key[fuzzy_key]
                match_type = "fuzzy_header_footer" if is_header_footer else "fuzzy"
            else:
                if text.strip() and not text.strip().isspace():
                    self.untranslated.append({
                        "original": text,
                        "key": key,
                    })

                return text

        translated = self._ensure_proper_spacing(translated)

        self.match_log.append({
            "original": text,
            "normalized_key": key,
            "match_type": match_type,
            "translation": translated,
        })

        return translated

    @staticmethod
    def _part_is_linked_to_previous(part):
        try:
            return bool(part.is_linked_to_previous)
        except Exception:
            return False

    def _get_header_footer_part_by_label(self, section, kind, label):
        if kind == "header":
            if label == "primary":
                return section.header

            if label == "first_page":
                return section.first_page_header

            if label == "even_page":
                return section.even_page_header

        if kind == "footer":
            if label == "primary":
                return section.footer

            if label == "first_page":
                return section.first_page_footer

            if label == "even_page":
                return section.even_page_footer

        return None

    def _resolve_linked_header_footer_part(self, sections, section_idx, kind, label):
        idx = section_idx

        while idx >= 0:
            section = sections[idx]
            part = self._get_header_footer_part_by_label(section, kind, label)

            if part is None:
                return None, None

            if not self._part_is_linked_to_previous(part):
                return part, idx

            idx -= 1

        return None, None

    def _header_footer_part_key(self, part):
        try:
            return str(part.part.partname)
        except Exception:
            return str(id(part))

    def _iter_header_footer_parts(self, sections, section_idx, seen=None):
        candidates = (
            ("header", "primary"),
            ("footer", "primary"),
            ("header", "first_page"),
            ("footer", "first_page"),
            ("header", "even_page"),
            ("footer", "even_page"),
        )

        if seen is None:
            seen = set()

        for kind, label in candidates:
            part, source_section_idx = self._resolve_linked_header_footer_part(
                sections,
                section_idx,
                kind,
                label,
            )

            if part is None:
                continue

            key = self._header_footer_part_key(part)

            if key in seen:
                continue

            seen.add(key)

            yield f"{kind}{section_idx}.{label}.from_section{source_section_idx}", part

    @staticmethod
    def _iter_context_candidates(context):
        yield context

        legacy_context = re.sub(r"\.paragraph\d+$", "", context)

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
                        nested_table,
                        f"{cell_prefix}.nested{n_idx}",
                    )

    def _iter_header_footer_paragraphs(self, part, context_prefix):
        for p_idx, paragraph in enumerate(part.paragraphs, start=1):
            yield f"{context_prefix}.paragraph{p_idx}", paragraph

        for t_idx, table in enumerate(part.tables):
            yield from self._iter_header_footer_table_paragraphs(
                table,
                f"{context_prefix}.table{t_idx}",
            )

    def _paragraph_has_field(self, paragraph):
        try:
            el = paragraph._element

            return bool(
                el.xpath(".//*[local-name()='fldChar']")
                or el.xpath(".//*[local-name()='instrText']")
                or el.xpath(".//*[local-name()='fldSimple']")
            )

        except Exception:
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

    def _strip_trailing_match_chars(self, text):
        if not text:
            return text

        return re.sub(r"[\s\|:;\-]+$", "", text)

    def _set_text_nodes(self, nodes, new_text):
        if not nodes:
            return False

        nodes[0].text = new_text

        for node in nodes[1:]:
            node.text = ""

        return True

    def _replace_field_aware_paragraph(self, p_node, filename, ctx_prefix, body_idx, p_idx, direct_only=False):
        static_nodes, field_result_nodes = self._field_aware_text_nodes(p_node)

        if not static_nodes or not field_result_nodes:
            return False

        static_text = "".join(node.text or "" for node in static_nodes)
        field_result = "".join(node.text or "" for node in field_result_nodes)
        original = f"{static_text}{field_result}".strip()

        if not original:
            return False

        ctx = f"{filename.replace('/', '_')}.{ctx_prefix}{body_idx}.p{p_idx}"

        if direct_only:
            translated = self._translate_text_direct_only(
                original,
                match_type_prefix="field_preserving",
            )
        else:
            translated = self._translate_text(original, context=ctx)

        if not translated or translated == original:
            static_clean = static_text.strip()

            if direct_only:
                static_translation = self._translate_text_direct_only(
                    static_clean,
                    match_type_prefix="field_preserving",
                )
            else:
                static_translation = self._translate_text(static_clean, context=ctx)

            if static_translation and static_translation != static_clean:
                translated = static_translation

        if not translated or translated in (original, static_text.strip()):
            cleaned_static = self._strip_trailing_match_chars(static_text.strip())

            if cleaned_static and cleaned_static != static_text.strip():
                if direct_only:
                    cleaned_translation = self._translate_text_direct_only(
                        cleaned_static,
                        match_type_prefix="field_preserving",
                    )
                else:
                    cleaned_translation = self._translate_text(cleaned_static, context=ctx)

                if cleaned_translation and cleaned_translation != cleaned_static:
                    translated = cleaned_translation

        if not translated or translated in (original, static_text.strip()):
            return False

        translated_static = self._strip_field_result_from_translation(
            translated,
            field_result,
        )

        if translated_static == static_text:
            return False

        changed = self._set_text_nodes(static_nodes, translated_static)

        if changed:
            self.match_log.append({
                "original": original,
                "normalized_key": self._make_key(self.icon_pattern.sub("", original)),
                "match_type": "field_preserving",
                "translation": translated_static + field_result,
                "context": ctx,
            })

        return changed

    def _apply_bullet_number_prefix(self, original_text, translated_text):
        if original_text.lstrip().startswith(("-", "•", "‣")):
            if not translated_text.startswith(("-", "•", "‣")):
                translated_text = "- " + translated_text

        elif re.match(r"^\d+[\.)]\s*", original_text.lstrip()):
            match = re.match(r"^(\d+[\.)]\s*)", original_text.lstrip())
            bullet = match.group(1)
            translated_text = re.sub(r"^\d+[\.)]\s*", "", translated_text)
            translated_text = bullet + translated_text

        elif re.match(r"^[a-zA-Z][\.)]\s*", original_text.lstrip()):
            match = re.match(r"^([a-zA-Z][\.)]\s*)", original_text.lstrip())
            bullet = match.group(1)
            translated_text = re.sub(r"^[a-zA-Z][\.)]\s*", "", translated_text)
            translated_text = bullet + translated_text

        return translated_text

    def _replace_text_in_paragraph(self, paragraph, context=None):
        if not paragraph.text.strip():
            return

        if self._paragraph_has_field(paragraph):
            return

        original_text = paragraph.text
        translated_text = self._translate_text(original_text, context=context)
        translated_text = apply_replacement_case(
            original_text, translated_text, paragraph, self.target_lang,
        )

        if translated_text and translated_text != original_text:
            translated_text = self._apply_bullet_number_prefix(
                original_text,
                translated_text,
            )

            if paragraph.runs:
                paragraph.runs[0].text = translated_text

                for run in paragraph.runs[1:]:
                    run.text = ""

    def _process_document(self):
        self._load_translation_map()

        doc_count = Document(self.temp_docx)
        self.total_count = self._count_elements(doc_count)

        print(f"Processing {self.total_count} elements...")

        del doc_count
        gc.collect()

        doc = Document(self.temp_docx)

        with tqdm(total=self.total_count, desc="Processing document", unit="element") as pbar:
            for para in doc.paragraphs:
                self._replace_text_in_paragraph(para)
                self.processed_count += 1
                pbar.update(1)

            for table in doc.tables:
                self._process_table_with_progress(table, pbar)

            sections = list(doc.sections)
            seen_header_footer_parts = set()

            for s_idx, section in enumerate(sections):
                for context, part in self._iter_header_footer_parts(
                    sections,
                    s_idx,
                    seen_header_footer_parts,
                ):
                    for para_context, para in self._iter_header_footer_paragraphs(
                        part,
                        context,
                    ):
                        self._replace_text_in_paragraph(para, context=para_context)
                        self.processed_count += 1
                        pbar.update(1)

        doc.save(self.temp_docx)
        self._process_shapes_via_zip()

    def _count_elements(self, doc):
        count = len(doc.paragraphs)

        for table in doc.tables:
            count += self._count_table_elements(table)

        sections = list(doc.sections)
        seen_header_footer_parts = set()

        for s_idx, section in enumerate(sections):
            for _, part in self._iter_header_footer_parts(
                sections,
                s_idx,
                seen_header_footer_parts,
            ):
                count += sum(
                    1 for _ in self._iter_header_footer_paragraphs(part, "count")
                )

        return count

    def _count_table_elements(self, table):
        count = 0

        for row in table.rows:
            for cell in row.cells:
                count += len(cell.paragraphs)

                for nested_table in cell.tables:
                    count += self._count_table_elements(nested_table)

        return count

    def _bytes_might_have_shapes(self, blob: bytes) -> bool:
        return any(marker in blob for marker in self._FAST_MARKERS)

    def _texts_localname(self, node, tag_local):
        return [
            t.text
            for t in node.xpath(f".//*[local-name()='{tag_local}']")
            if t is not None and t.text
        ]

    def _set_texts_localname(self, node, tag_local, new_text):
        nodes = node.xpath(f".//*[local-name()='{tag_local}']")

        if not nodes:
            return False

        nodes[0].text = new_text

        for n in nodes[1:]:
            n.text = ""

        return True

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

        texts = self._texts_localname(p_node, "t")

        if not texts:
            return False

        original = "".join(texts).strip()

        if not original:
            return False

        if self.icon_pattern.search(original):
            return False

        ctx = f"{filename.replace('/', '_')}.{ctx_prefix}{body_idx}.p{p_idx}"
        translated = self._translate_text(original, context=ctx)

        if not translated or translated == original:
            return False

        translated = apply_replacement_case(original, translated, p_node, self.target_lang)
        translated = self._apply_bullet_number_prefix(original, translated)
        changed = self._set_texts_localname(p_node, "t", translated)

        if changed:
            self.match_log.append({
                "original": original,
                "normalized_key": self._make_key(self.icon_pattern.sub("", original)),
                "match_type": "direct_or_fuzzy",
                "translation": translated,
                "context": ctx,
            })

        return changed

    def _process_shapes_via_zip(self):
        self._load_translation_map()

        temp_zip = self.temp_docx + ".tmpzip"

        with ZipFile(self.temp_docx, "r") as zin, ZipFile(temp_zip, "w") as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                item_changed = False

                if (
                    item.filename.startswith("word/")
                    and item.filename.endswith(".xml")
                    and self._bytes_might_have_shapes(data)
                ):
                    try:
                        root = etree.fromstring(data)
                    except Exception:
                        zout.writestr(item, data)
                        continue

                    body_idx = 0

                    for txbx in root.xpath(".//*[local-name()='txbxContent']"):
                        body_idx += 1
                        p_idx = 0

                        for p in txbx.xpath(".//*[local-name()='p']"):
                            p_idx += 1

                            if self._replace_in_paragraph_like_node(
                                p,
                                item.filename,
                                "txbx",
                                body_idx,
                                p_idx,
                            ):
                                item_changed = True

                    body_idx = 0

                    for vtx in root.xpath(".//*[local-name()='textbox']"):
                        body_idx += 1
                        p_idx = 0

                        for p in vtx.xpath(".//*[local-name()='p']"):
                            p_idx += 1

                            if self._replace_in_paragraph_like_node(
                                p,
                                item.filename,
                                "vtextbox",
                                body_idx,
                                p_idx,
                            ):
                                item_changed = True

                    body_idx = 0

                    for tx in root.xpath(".//*[local-name()='txBody']"):
                        body_idx += 1
                        p_idx = 0

                        for p in tx.xpath(".//*[local-name()='p']"):
                            p_idx += 1

                            if self._replace_in_paragraph_like_node(
                                p,
                                item.filename,
                                "atx",
                                body_idx,
                                p_idx,
                            ):
                                item_changed = True

                    for ac_idx, ac in enumerate(
                        root.xpath(".//*[local-name()='AlternateContent']"),
                        start=1,
                    ):
                        body_idx = 0

                        for txbx in ac.xpath(".//*[local-name()='txbxContent']"):
                            body_idx += 1
                            p_idx = 0

                            for p in txbx.xpath(".//*[local-name()='p']"):
                                p_idx += 1

                                if self._replace_in_paragraph_like_node(
                                    p,
                                    item.filename,
                                    f"alt{ac_idx}.txbx",
                                    body_idx,
                                    p_idx,
                                ):
                                    item_changed = True

                        body_idx = 0

                        for tx in ac.xpath(".//*[local-name()='txBody']"):
                            body_idx += 1
                            p_idx = 0

                            for p in tx.xpath(".//*[local-name()='p']"):
                                p_idx += 1

                                if self._replace_in_paragraph_like_node(
                                    p,
                                    item.filename,
                                    f"alt{ac_idx}.atx",
                                    body_idx,
                                    p_idx,
                                ):
                                    item_changed = True

                    for sdt_idx, sdt in enumerate(
                        root.xpath(".//*[local-name()='sdtContent']"),
                        start=1,
                    ):
                        body_idx = 0

                        for p in sdt.xpath(".//*[local-name()='p']"):
                            body_idx += 1

                            if self._replace_in_paragraph_like_node(
                                p,
                                item.filename,
                                f"sdt{sdt_idx}.p",
                                body_idx,
                                1,
                            ):
                                item_changed = True

                        body_idx = 0

                        for tx in sdt.xpath(".//*[local-name()='txBody']"):
                            body_idx += 1
                            p_idx = 0

                            for p in tx.xpath(".//*[local-name()='p']"):
                                p_idx += 1

                                if self._replace_in_paragraph_like_node(
                                    p,
                                    item.filename,
                                    f"sdt{sdt_idx}.atx",
                                    body_idx,
                                    p_idx,
                                ):
                                    item_changed = True

                    try:
                        if item_changed:
                            new_data = etree.tostring(
                                root,
                                encoding="utf-8",
                                xml_declaration=True,
                            )
                            zout.writestr(item, new_data)
                        else:
                            zout.writestr(item, data)

                    except Exception:
                        zout.writestr(item, data)

                else:
                    zout.writestr(item, data)

        if os.path.exists(temp_zip):
            try:
                os.replace(temp_zip, self.temp_docx)
            except Exception:
                try:
                    os.remove(self.temp_docx)
                except Exception:
                    pass

                os.rename(temp_zip, self.temp_docx)

    def _process_table_with_progress(self, table, pbar):
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    self._replace_text_in_paragraph(para)
                    self.processed_count += 1
                    pbar.update(1)

                for nested_table in cell.tables:
                    self._process_table_with_progress(nested_table, pbar)

    def _is_header_footer_xml_name(self, name):
        base = os.path.basename(name)

        return bool(
            name.startswith("word/")
            and re.match(r"^(header|footer)\d+\.xml$", base)
        )

    def _is_header_footer_rels_name(self, name):
        base = os.path.basename(name)

        return bool(
            name.startswith("word/_rels/")
            and re.match(r"^(header|footer)\d+\.xml\.rels$", base)
        )

    def _translate_header_footer_xml_root(self, root):
        changed = False

        for p_idx, p_node in enumerate(root.xpath(".//*[local-name()='p']"), start=1):
            if self._has_nested_paragraph(p_node):
                continue

            if self._paragraph_like_node_has_field(p_node):
                if self._replace_field_aware_paragraph(
                    p_node,
                    "word_header_footer",
                    "restore",
                    1,
                    p_idx,
                    direct_only=True,
                ):
                    changed = True

                continue

            texts = self._texts_localname(p_node, "t")

            if not texts:
                continue

            original = "".join(texts).strip()

            if not original:
                continue

            if self.icon_pattern.search(original):
                continue

            translated = self._translate_text_direct_only(
                original,
                match_type_prefix="header_footer_restore",
            )

            if not translated or translated == original:
                continue

            translated = self._apply_bullet_number_prefix(original, translated)

            if self._set_texts_localname(p_node, "t", translated):
                changed = True

        return changed

    def _restore_and_translate_headers_footers_from_source(self, source_docx, target_docx):
        if not source_docx or not target_docx:
            return

        if not os.path.exists(source_docx) or not os.path.exists(target_docx):
            return

        self._load_translation_map()

        temp_zip = target_docx + ".hfrestore"

        try:
            with ZipFile(source_docx, "r") as zsrc, ZipFile(target_docx, "r") as ztarget, ZipFile(temp_zip, "w") as zout:
                source_names = set(zsrc.namelist())

                for item in ztarget.infolist():
                    name = item.filename

                    if self._is_header_footer_xml_name(name) and name in source_names:
                        data = zsrc.read(name)

                        try:
                            root = etree.fromstring(data)
                            self._translate_header_footer_xml_root(root)
                            data = etree.tostring(
                                root,
                                encoding="UTF-8",
                                xml_declaration=True,
                                standalone=True,
                            )

                        except Exception:
                            data = zsrc.read(name)

                        zout.writestr(item, data)

                    elif self._is_header_footer_rels_name(name) and name in source_names:
                        zout.writestr(item, zsrc.read(name))

                    else:
                        zout.writestr(item, ztarget.read(name))

            os.replace(temp_zip, target_docx)

        finally:
            if os.path.exists(temp_zip):
                try:
                    os.remove(temp_zip)
                except Exception:
                    pass

    def _update_fields_and_toc(self):
        print("Updating fields and TOC...")

        word = None
        doc = None

        try:
            word = create_word_application(visible=False, display_alerts=False)
            doc = open_word_document(word, self.temp_docx)

            try:
                doc.Fields.Update()
            except Exception:
                pass

            try:
                for story in doc.StoryRanges:
                    current = story

                    for _ in range(100):
                        if not current:
                            break

                        try:
                            current.Fields.Update()
                        except Exception:
                            pass

                        try:
                            current = current.NextStoryRange
                        except Exception:
                            break

            except Exception:
                pass

            try:
                for toc in doc.TablesOfContents:
                    toc.Update()
            except Exception:
                pass

            doc.Save()

        finally:
            if doc:
                doc.Close(SaveChanges=True)
                doc = None

            if word:
                quit_word_application(word)
                word = None

            gc.collect()
