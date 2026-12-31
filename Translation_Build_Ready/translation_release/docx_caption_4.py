import zipfile
import os
import tempfile
import json
from lxml import etree
from difflib import get_close_matches
import unicodedata
import re
try:
    from .replacement_case import apply_replacement_case, caption_case_properties, language_from_path
except ImportError:
    from replacement_case import apply_replacement_case, caption_case_properties, language_from_path
try:
    from .word_automation import close_owned_document_if_open
except ImportError:
    from word_automation import close_owned_document_if_open

class DocxCleanCaptionReplacer:
    def __init__(self, docx_path, json_map_path, output_path=None):
        self.docx_path = docx_path
        self.json_map_path = json_map_path
        self.output_path = output_path or docx_path.replace('.docx', '_captions_replaced.docx')
        self.namespaces = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
        self.translation_map, self.original_json_data = self._load_translation_map()
        self.caption_pattern = re.compile(r'^(Abb\.|Abbildung|Tab\.|Tabelle|Fig\.|Figure)\s*\d+\s*[:\s]', re.IGNORECASE)

    def _normalize_text(self, text):
        text = unicodedata.normalize("NFKC", text)
        text = text.replace('\xa0', ' ')
        text = text.strip().lower()
        text = re.sub(r'\s+', ' ', text)
        text = re.sub(r'(abb\.|tab\.|abbildung|tabelle|fig\.|figure)\s*([0-9]+)\s*:\s*', r'\1\2:', text)
        return text

    def _load_translation_map(self):
        with open(self.json_map_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
            captions = {}
            for item in data:
                normalized = item.get('normalized', '')
                translation = item.get('translation', '')
                if normalized and translation:
                    captions[normalized] = translation
            return captions, data

    def _fuzzy_lookup(self, text, cutoff=0.85):
        matches = get_close_matches(text, self.translation_map.keys(), n=1, cutoff=cutoff)
        if matches:
            key = matches[0]
            return key, self.translation_map[key]
        return None, None

    def _extract_full_text(self, p):
        return ''.join([t.text for t in p.findall('.//w:t', self.namespaces) if t.text]).strip()

    def _close_word_document_if_open(self, file_path):
        try:
            if close_owned_document_if_open(file_path):
                print(f"Closing translator-owned Word doc: {file_path}")
        except Exception as e:
            print(f"Could not check/close Word document: {e}")

    def _postprocess_spacing(self, text):
        text = re.sub(r'\s+', ' ', text)
        return text.strip()

    def replace_captions(self):
        count = 0

        # Do not remove existing output here; let CleanupManager decide whether to delete/archive.
        self._close_word_document_if_open(self.output_path)

        with tempfile.TemporaryDirectory() as tmpdir:
            with zipfile.ZipFile(self.docx_path, 'r') as zip_ref:
                zip_ref.extractall(tmpdir)

            doc_xml = os.path.join(tmpdir, 'word', 'document.xml')
            tree = etree.parse(doc_xml)
            root = tree.getroot()

            for p in root.findall('.//w:p', self.namespaces):
                full_text = self._extract_full_text(p)
                normalized_full = self._normalize_text(full_text)

                instr_texts = p.findall('.//w:instrText', self.namespaces)
                is_seq = any(instr is not None and 'SEQ' in instr.text for instr in instr_texts)
                is_caption = self.caption_pattern.match(full_text) is not None

                if is_seq or is_caption:
                    key, translation = self._fuzzy_lookup(normalized_full)
                    if translation:
                        case_properties = caption_case_properties(p)
                        translation = apply_replacement_case(
                            full_text, translation, p, language_from_path(self.output_path),
                        )
                        # Remove all runs except paragraph properties
                        for child in list(p):
                            if not child.tag.endswith('pPr'):
                                p.remove(child)

                        new_run = etree.Element('{%s}r' % self.namespaces['w'])
                        if case_properties is not None:
                            new_run.append(case_properties)
                        new_t = etree.SubElement(new_run, '{%s}t' % self.namespaces['w'])
                        new_t.text = self._postprocess_spacing(translation)
                        p.append(new_run)
                        count += 1

            tree.write(doc_xml, xml_declaration=True, encoding='UTF-8', standalone="yes")
            with zipfile.ZipFile(self.output_path, 'w', zipfile.ZIP_DEFLATED) as zip_out:
                for foldername, _, filenames in os.walk(tmpdir):
                    for filename in filenames:
                        filepath = os.path.join(foldername, filename)
                        archive_path = os.path.relpath(filepath, tmpdir)
                        zip_out.write(filepath, archive_path)

        print(f"✅ Done: {count} captions replaced (DOCX).")
        print(f"📄 Output saved to: {self.output_path}")
