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

class CleanCaptionReplacer:
    def __init__(self, docm_path, json_map_path, output_path=None):
        self.docm_path = docm_path
        self.json_map_path = json_map_path
        self.output_path = output_path or docm_path.replace('.docm', '_captions_replaced.docm')
        self.namespaces = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
        self.translation_map, self.original_json_data = self._load_translation_map()  # MODIFIED
        self.caption_pattern = re.compile(r'^(Abb\.|Abbildung|Tab\.|Tabelle|Fig\.|Figure)\s*\d+\s*[:\s]', re.IGNORECASE)
        #self.used_keys = set() 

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
        #log_lines = []
        count = 0

        self._close_word_document_if_open(self.output_path)
        # Do not remove existing output here; let CleanupManager decide whether to delete/archive.
        # Overwriting is handled by writing the ZIP to `self.output_path`.

        with tempfile.TemporaryDirectory() as tmpdir:
            with zipfile.ZipFile(self.docm_path, 'r') as zip_ref:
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
                    #log_lines.append(f"\nParagraph: [{full_text}]")
                    #log_lines.append(f"Detected by: {'SEQ' if is_seq else 'Fallback'}")
                    #log_lines.append(f"Normalized: [{normalized_full}]")
                    key, translation = self._fuzzy_lookup(normalized_full)
                    if translation:
                        case_properties = caption_case_properties(p)
                        translation = apply_replacement_case(
                            full_text, translation, p, language_from_path(self.output_path),
                        )
                        #log_lines.append(f"Match: [{key}] → [{translation}]")
                        #self.used_keys.add(key)  

                        pPr = p.find('w:pPr', self.namespaces)
                       
                        for child in list(p):
                            if child.tag.endswith('pPr'):
                                continue
                            p.remove(child)
                      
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
                    #else:
                        #log_lines.append("No match in JSON")

            tree.write(doc_xml, xml_declaration=True, encoding='UTF-8', standalone="yes")
            with zipfile.ZipFile(self.output_path, 'w', zipfile.ZIP_DEFLATED) as zip_out:
                for foldername, _, filenames in os.walk(tmpdir):
                    for filename in filenames:
                        filepath = os.path.join(foldername, filename)
                        archive_path = os.path.relpath(filepath, tmpdir)
                        zip_out.write(filepath, archive_path)

        # log_path = os.path.splitext(self.output_path)[0] + '_log.txt'
        # with open(log_path, 'w', encoding='utf-8') as f:
        #     f.writelines([line + '\n' for line in log_lines])

        # leftovers = [item for item in self.original_json_data if item.get('normalized', '') not in self.used_keys]
        # leftover_json_path = os.path.splitext(self.output_path)[0] + '_leftover.json'
        # with open(leftover_json_path, 'w', encoding='utf-8') as f:
        #     json.dump(leftovers, f, ensure_ascii=False, indent=2)
        # print(f"🗑️ Leftover JSON saved to: {leftover_json_path}")
        print(f"✅ Done: {count} captions replaced (clean: no extra digits/fields remain).")
        print(f"📄 Output saved to: {self.output_path}")
        # print(f"📝 Log saved to: {log_path}")

