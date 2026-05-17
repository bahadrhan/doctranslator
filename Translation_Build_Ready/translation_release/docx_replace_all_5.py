import os
import json
import re
import unicodedata
import sys
import gc
import time
import difflib
from docx import Document
from tqdm import tqdm
from zipfile import ZipFile
from lxml import etree
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application

class DocxTranslator:
 
    _FAST_MARKERS = (b"txbxContent", b"txBody", b"textbox", b"AlternateContent", b"sdtContent")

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

        self.match_log.append({
            "original": text,
            "normalized_key": key,
            "match_type": match_type or "direct",
            "translation": translated
        })
        return translated



    def _para_has_drawing(self, paragraph) -> bool:

        for run in paragraph.runs:
            if run._element.xpath('.//*[local-name()="drawing"]'):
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

    def _replace_text_in_run_group(self, runs, context=None):
        """Translate one consecutive group of plain runs; keep drawings/text boxes untouched."""
        if not runs:
            return False

        original_text = "".join(run.text or "" for run in runs)
        stripped = original_text.strip()
        if not stripped or self.icon_token_re.search(stripped):
            return False

        translated_text = self._translate_text(stripped, context=context)
        if not translated_text or translated_text == stripped:
            return False

        translated_text = self._apply_bullet_number_prefix(stripped, translated_text)

        # Preserve simple leading/trailing spacing from the run group.
        leading = re.match(r"^\s*", original_text).group(0)
        trailing = re.search(r"\s*$", original_text).group(0)
        runs[0].text = leading + translated_text + trailing
        for run in runs[1:]:
            run.text = ""
        return True

    def _replace_text_in_paragraph_preserving_drawings(self, paragraph, context=None):
        """
        For paragraphs that contain a drawing/text box, do NOT replace paragraph.runs[0]
        and clear all other runs. That destroys the text box XML. Instead, translate only
        consecutive plain text runs outside drawings/fields. This keeps the side ID box and
        still translates the red headline text on the last page.
        """
        changed = False
        group = []

        for run in paragraph.runs:
            if self._run_has_drawing_or_field(run):
                if self._replace_text_in_run_group(group, context=context):
                    changed = True
                group = []
                continue

            if run.text:
                group.append(run)
            else:
                if self._replace_text_in_run_group(group, context=context):
                    changed = True
                group = []

        if self._replace_text_in_run_group(group, context=context):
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
        if translated_text and translated_text != original_text:
            translated_text = self._apply_bullet_number_prefix(original_text, translated_text)
            if paragraph.runs:
                paragraph.runs[0].text = translated_text
                for run in paragraph.runs[1:]:
                    run.text = ""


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
        if self.icon_token_re.search(original):
            return False

        ctx = f"{filename.replace('/', '_')}.{ctx_prefix}{body_idx}.p{p_idx}"
        translated = self._translate_text(original, context=ctx, log_untranslated=False)
        if not translated or translated == original:
            return False

        translated = self._apply_bullet_number_prefix(original, translated)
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
