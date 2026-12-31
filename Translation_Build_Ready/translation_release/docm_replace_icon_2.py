import os
import json
import re
from docx import Document
from fuzzywuzzy import fuzz
from tqdm import tqdm
from zipfile import ZipFile
from lxml import etree
try:
    from .replacement_case import apply_replacement_case, language_from_path
except ImportError:
    from replacement_case import apply_replacement_case, language_from_path
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application


class DocmIconReplacer:
    def __init__(self, docm_path, translated_json, output_docm, min_score=85):
        self.docm_path = docm_path
        self.translated_json = translated_json
        self.output_docm = output_docm
        work_dir = os.path.dirname(os.path.abspath(output_docm)) or os.path.dirname(os.path.abspath(docm_path))
        os.makedirs(work_dir, exist_ok=True)
        input_stem = os.path.splitext(os.path.basename(docm_path))[0]
        self.temp_docx = os.path.join(work_dir, f"{input_stem}_replace_temp.docx")
        self.saved_docx = os.path.join(work_dir, f"{input_stem}_replace_temp_saved.docx")
        self.min_score = min_score
        self.translation_map = self._load_translation_map()
        self.replaced_count = 0
        self.replacement_logs = []  # <-- LOG LIST

    def _normalize(self, text):
        text = re.sub(r"\s+", " ", text.strip().lower())
        text = re.sub(r"[^\w\s/_&]", "", text)
        return text.strip()
    
    def _load_translation_map(self):
        with open(self.translated_json, encoding="utf-8") as f:
            translations = json.load(f)
        return {self._normalize(item["normalized"]): item["translation"] for item in translations}

    def convert_docm_to_docx(self):
        word = create_word_application(visible=False)
        try:
            doc = open_word_document(word, self.docm_path)
            doc.SaveAs(self.temp_docx, FileFormat=16)
            doc.Close()
        finally:
            quit_word_application(word)

    def convert_docx_to_docm(self):
        word = create_word_application(visible=False)
        try:
            doc2 = open_word_document(word, self.saved_docx)
            doc2.SaveAs(self.output_docm, FileFormat=13)
            doc2.Close()
        finally:
            quit_word_application(word)

    def has_nonicon_text(self, para):
        """Returns True if there is at least one visible non-icon character in the paragraph/cell."""
        text_only = ''.join(run.text or '' for run in para.runs if not run.element.xpath('.//w:drawing')).strip()
        return bool(text_only)

    def copy_run_format(self, src, dst):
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

    def replace_in_doc(self):
        doc = Document(self.temp_docx)
        self.replaced_count = 0

        for para in tqdm(doc.paragraphs, desc="Replacing in normal paragraphs"):
            self._replace_in_paragraph(para)

        for table in doc.tables:
            self._replace_in_table(table)

        doc.save(self.saved_docx)
    
        try:
            self._process_shapes_via_zip()
        except Exception:
            # Shapes pass is best-effort; do not crash whole pipeline if it fails.
            pass

    def _replace_in_paragraph(self, para):
        if not self.has_nonicon_text(para):
            return

        runs = list(para.runs)
        has_icon = any(run.element.xpath('.//w:drawing') for run in runs)
        if not has_icon:
            return
        
        parts = []
        icon_elements = []
        formats = []
        for run in runs:
            if run.element.xpath('.//w:drawing'):
                parts.append("_ICON_")
                icon_elements.append(run.element)
                formats.append(run)
            else:
                text = run.text or ""
                if text:
                    parts.append(text)
                    formats.append(run)

        full_text = "".join(parts).strip()
        norm = self._normalize(full_text)

        best_match, best_score = None, 0
        for k in self.translation_map:
            score = fuzz.ratio(norm, k)
            if score > best_score:
                best_match, best_score = k, score

        if best_score >= self.min_score:
            translated = self.translation_map[best_match]
            translated = translated.replace("( / )", "").replace("( )", "").strip()
            translated = apply_replacement_case(
                full_text, translated, para, language_from_path(self.output_docm),
            )
            split_parts = re.split(r"(_ICON\d*_?)", translated)
            para.clear()
            icon_idx = 0
            fmt_idx = 0
            for part in split_parts:
                if part.startswith("_ICON"):
                    if icon_idx < len(icon_elements):
                        run = para.add_run()
                        run._element.append(icon_elements[icon_idx])
                        self.copy_run_format(formats[fmt_idx], run)
                        icon_idx += 1
                        fmt_idx += 1
                elif part.strip():
                    run = para.add_run(part.strip())
                    self.copy_run_format(formats[fmt_idx], run)
                    fmt_idx += 1
            self.replaced_count += 1

            # LOG TO LIST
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
                for nested_table in cell.tables:
                    self._replace_in_table(nested_table)

    def cleanup(self):
        # Defer deletion of temporary DOCX files to the central CleanupManager.
        if os.path.exists(self.temp_docx):
            try:
                pass
            except Exception:
                pass
        if os.path.exists(self.saved_docx):
            try:
                pass
            except Exception:
                pass

    def run(self):
        assert os.path.exists(self.docm_path), "Input DOCM does not exist"
        self.convert_docm_to_docx()
        self.replace_in_doc()
        self.convert_docx_to_docm()
        self.cleanup()
        # SAVE LOGS TO JSON in same directory as output_docm, always as replacements_log.json
        log_json_path = os.path.join(os.path.dirname(self.output_docm), "replacements_log.json")
        with open(log_json_path, "w", encoding="utf-8") as f:
            json.dump(self.replacement_logs, f, ensure_ascii=False, indent=2)
        print(f"Replacements log written to: {log_json_path}")
        print(f"\nDone: {self.replaced_count} paragraphs replaced perfectly.")
        print(f"Output saved to: {self.output_docm}")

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

    def _bytes_might_have_shapes(self, blob: bytes) -> bool:
        markers = (b"txbxContent", b"txBody", b"textbox", b"AlternateContent", b"sdtContent")
        return any(m in blob for m in markers)

    def _process_shapes_via_zip(self):
     
        temp_zip = self.saved_docx + ".tmpzip"
        changed_any = False
      
        with ZipFile(self.saved_docx, 'r') as zin, ZipFile(temp_zip, 'w') as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("word/") and item.filename.endswith(".xml") and self._bytes_might_have_shapes(data):
                    try:
                        root = etree.fromstring(data)
                    except Exception:
                        zout.writestr(item, data)
                        continue

                    # txbxContent
                    for txbx in root.xpath(".//*[local-name()='txbxContent']"):
                        for p in txbx.xpath(".//*[local-name()='p']"):
                            texts = self._texts_localname(p, 't')
                            if not texts:
                                continue
                            original = ''.join(texts).strip()
                            if not original:
                                continue
                            norm = self._normalize(original)
                            if norm in self.translation_map:
                                translated = self.translation_map[norm]
                                if self._set_texts_localname(p, 't', translated):
                                    changed_any = True

                    # v:textbox
                    for vtx in root.xpath(".//*[local-name()='textbox']"):
                        for p in vtx.xpath(".//*[local-name()='p']"):
                            texts = self._texts_localname(p, 't')
                            if not texts:
                                continue
                            original = ''.join(texts).strip()
                            if not original:
                                continue
                            norm = self._normalize(original)
                            if norm in self.translation_map:
                                translated = self.translation_map[norm]
                                if self._set_texts_localname(p, 't', translated):
                                    changed_any = True

                    # txBody
                    for tx in root.xpath(".//*[local-name()='txBody']"):
                        for p in tx.xpath(".//*[local-name()='p']"):
                            texts = self._texts_localname(p, 't')
                            if not texts:
                                continue
                            original = ''.join(texts).strip()
                            if not original:
                                continue
                            norm = self._normalize(original)
                            if norm in self.translation_map:
                                translated = self.translation_map[norm]
                                if self._set_texts_localname(p, 't', translated):
                                    changed_any = True

                    try:
                        if changed_any:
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
                os.replace(temp_zip, self.saved_docx)
            except Exception:
                try:
                    os.remove(self.saved_docx)
                except Exception:
                    pass
                os.rename(temp_zip, self.saved_docx)

# if __name__ == "__main__":

#     replacer = DocmIconReplacer(
#         docm_path=INPUT_DOCM,
#         translated_json=TRANSLATED_JSON,
#         output_docm=OUTPUT_DOCM,
#         min_score=85
#     )

#     replacer.run()
