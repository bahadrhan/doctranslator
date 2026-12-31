#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
DocxIconReplacer
- Replaces icon-bearing paragraphs/cells in a DOCX based on a translated JSON.
- Preserves drawing runs (icons) and copies run formatting onto new runs.
- Logs each replacement to replacements_log.json next to the output.
"""

import os
import json
import re
from docx import Document
from fuzzywuzzy import fuzz
from tqdm import tqdm
try:
    from .replacement_case import apply_replacement_case, language_from_path
except ImportError:
    from replacement_case import apply_replacement_case, language_from_path

class DocxIconReplacer:
    def __init__(self, docx_path, translated_json, output_docx, min_score=85):
        self.docx_path = docx_path
        self.translated_json = translated_json
        self.output_docx = output_docx
        self.min_score = min_score
        self.translation_map = self._load_translation_map()
        self.replaced_count = 0
        self.replacement_logs = []  # log list

    # ---------- utils ----------
    def _normalize(self, text):
        text = re.sub(r"\s+", " ", (text or "").strip().lower())
        text = re.sub(r"[^\w\s/_&]", "", text)
        return text.strip()

    def _load_translation_map(self):
        with open(self.translated_json, encoding="utf-8") as f:
            items = json.load(f)
        # Map normalized -> translation
        out = {}
        for it in items:
            norm = it.get("normalized") or ""
            tr   = it.get("translation") or ""
            if norm:
                out[self._normalize(norm)] = tr
        return out

    def _has_nonicon_text(self, para):
        """
        True if there is at least one visible non-icon character in the paragraph.
        (Ignore runs that contain drawings.)
        """
        text_only = ''.join(
            (run.text or '')
            for run in para.runs
            if not run.element.xpath('.//w:drawing')
        ).strip()
        return bool(text_only)

    def _copy_run_format(self, src, dst):
        try:
            dst.bold = src.bold
            dst.italic = src.italic
            dst.underline = src.underline
            dst.font.size = src.font.size
            dst.font.name = src.font.name
            if src.font.color and src.font.color.rgb:
                dst.font.color.rgb = src.font.color.rgb
            dst.style = src.style
            dst.font.all_caps = src.font.all_caps
            dst.font.small_caps = src.font.small_caps
        except Exception:
            pass

    def _clear_paragraph(self, para):
        """
        Remove all runs and hyperlinks from a paragraph (safe for python-docx).
        """
        p = para._element
        # collect runs and hyperlinks to remove
        for child in list(p):
            local = child.tag.split('}')[-1]
            if local in ('r', 'hyperlink'):
                p.remove(child)

    # ---------- core replacement ----------
    def _replace_in_paragraph(self, para):
        # only consider paragraphs that actually mix text with icons
        runs = list(para.runs)
        has_icon = any(run.element.xpath('.//w:drawing') for run in runs)
        if not has_icon:
            return
        if not self._has_nonicon_text(para):
            return

        # Build a composite string inserting a neutral "_ICON_" token where icons occur
        parts = []
        icon_elements = []   # preserve drawing XML nodes
        formats = []         # keep format sources in sequence
        for run in runs:
            if run.element.xpath('.//w:drawing'):
                parts.append("_ICON_")  # neutral token for matching
                icon_elements.append(run.element)
                formats.append(run)
            else:
                txt = run.text or ""
                if txt:
                    parts.append(txt)
                    formats.append(run)
        full_text = "".join(parts).strip()
        norm = self._normalize(full_text)

        # fuzzy match against the translation map keys (which are normalized)
        best_match, best_score = None, 0
        for k in self.translation_map:
            score = fuzz.ratio(norm, k)
            if score > best_score:
                best_match, best_score = k, score

        if best_match is None or best_score < self.min_score:
            return

        translated = (self.translation_map[best_match] or "").strip()
        # minor normalizations that appeared in your DOCM version:
        translated = translated.replace("( / )", "").replace("( )", "").strip()
        translated = apply_replacement_case(
            full_text, translated, para, language_from_path(self.output_docx),
        )

        # Split translation on any _ICON…_ tokens; keep the tokens
        # Accepts _ICON_, _ICON1_, _ICON23_, etc.
        split_parts = re.split(r"(_ICON\d*_?)", translated)

        # reconstruct paragraph: keep the same order of icons; copy formatting from the
        # closest previous text run if available; otherwise from the last seen format.
        self._clear_paragraph(para)
        icon_idx = 0
        fmt_idx  = 0

        def next_fmt():
            nonlocal fmt_idx
            if fmt_idx < len(formats):
                f = formats[fmt_idx]
                fmt_idx += 1
                return f
            # fallback to last format if array exhausted
            return formats[-1] if formats else None

        for part in split_parts:
            if not part:
                continue
            if part.startswith("_ICON"):
                if icon_idx < len(icon_elements):
                    run = para.add_run()
                    # append original drawing XML into this new run
                    run._element.append(icon_elements[icon_idx])
                    fmt = next_fmt()
                    if fmt:
                        self._copy_run_format(fmt, run)
                    icon_idx += 1
            else:
                if part.strip():
                    run = para.add_run(part.strip())
                    fmt = next_fmt()
                    if fmt:
                        self._copy_run_format(fmt, run)

        self.replaced_count += 1
        self.replacement_logs.append({
            "original": full_text,
            "normalized": norm,
            "matched_key": best_match,
            "score": best_score,
            "translation": translated,
            "new_paragraph": para.text
        })

    def _replace_in_table(self, table):
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    self._replace_in_paragraph(para)
                for nested in cell.tables:
                    self._replace_in_table(nested)

    def _replace_in_doc(self):
        doc = Document(self.docx_path)
        # normal paragraphs
        for para in tqdm(doc.paragraphs, desc="Replacing in normal paragraphs"):
            self._replace_in_paragraph(para)
        # tables
        for table in doc.tables:
            self._replace_in_table(table)
        doc.save(self.output_docx)

    # ---------- public ----------
    def run(self):
        assert os.path.exists(self.docx_path), "Input DOCX does not exist"
        self._replace_in_doc()
        # write log next to output
        log_json_path = os.path.join(os.path.dirname(self.output_docx), "replacements_log.json")
        with open(log_json_path, "w", encoding="utf-8") as f:
            json.dump(self.replacement_logs, f, ensure_ascii=False, indent=2)

        print(f"Replacements log written to: {log_json_path}")
        print(f"Done: {self.replaced_count} paragraphs replaced.")
        print(f"Output saved to: {self.output_docx}")
