import os
import json
import re
import logging
from lxml import etree
from zipfile import ZipFile
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application

log = logging.getLogger(__name__)

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'v': 'urn:schemas-microsoft-com:vml',
    'o': 'urn:schemas-microsoft-com:office:office',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
}

class DocmIconExtractor:
    def __init__(self, input_docm, output_json):
        self.input_docm = os.path.normpath(str(input_docm))
        self.output_json = output_json
        work_dir = os.path.dirname(os.path.abspath(output_json)) or os.path.dirname(self.input_docm)
        os.makedirs(work_dir, exist_ok=True)
        input_stem = os.path.splitext(os.path.basename(self.input_docm))[0]
        self.temp_docx = os.path.join(work_dir, f"{input_stem}_extract_temp.docx")
        self.extractions = []
        self.icon_counter = 1

    def normalize(self, text):
        text = re.sub(r"\s+", " ", text.strip().lower())
        text = re.sub(r"[^\w\s/_&]", "", text)
        return text.strip()

    def convert_docm_to_docx(self):
        log.info(f"Converting DOCM to DOCX: {self.input_docm}")
        word = create_word_application(visible=False)
        try:
            doc = open_word_document(word, self.input_docm)
            doc.SaveAs(self.temp_docx, FileFormat=16)
            doc.Close()
        finally:
            quit_word_application(word)
        log.info(f"Temporary DOCX saved at: {self.temp_docx}")

    def extract_paragraph_xml(self, p, context):
        texts = []
        has_icon = False
        for r in p.xpath('.//w:r', namespaces=NS):
            if r.xpath('.//w:drawing', namespaces=NS):
                texts.append(f"_ICON{self.icon_counter}_")
                self.icon_counter += 1
                has_icon = True
            else:
                t_elem = r.find('.//w:t', namespaces=NS)
                if t_elem is not None and t_elem.text:
                    texts.append(t_elem.text)
        if has_icon:
            combined = "".join(texts).strip()
            norm = self.normalize(combined)
            if norm:
                self.extractions.append({
                    "context": context,
                    "original": combined,
                    "normalized": norm
                })
                log.debug(f"Extracted: context={context}, normalized={norm}")

    def extract(self):
        log.info("Extracting paragraphs, textboxes, and legacy textboxes...")
        with ZipFile(self.temp_docx) as z:
            for filename in z.namelist():
                if filename.startswith("word/") and filename.endswith(".xml"):
                    with z.open(filename) as f:
                        tree = etree.parse(f)
                        
                    for para_idx, p in enumerate(tree.xpath('.//w:p', namespaces=NS)):
                        if p.xpath('.//w:drawing', namespaces=NS):
                            self.extract_paragraph_xml(p, f"{filename.replace('/', '_')}_p_{para_idx}")
            
                    for txbx_idx, txbx in enumerate(tree.xpath('.//w:txbxContent', namespaces=NS)):
                        for p_idx, p in enumerate(txbx.xpath('.//w:p', namespaces=NS)):
                            self.extract_paragraph_xml(p, f"{filename.replace('/', '_')}_txbx_{txbx_idx}_{p_idx}")
                 
                    for vtx_idx, vtx in enumerate(tree.xpath('.//v:textbox', namespaces=NS)):
                        paras = vtx.xpath('.//w:p', namespaces=NS)
                        for p_idx, p in enumerate(paras):
                            self.extract_paragraph_xml(p, f"{filename.replace('/', '_')}_vtxbx_{vtx_idx}_{p_idx}")
        log.info(f"Extraction complete: {len(self.extractions)} icon-containing texts found")

    def save_json(self):
        os.makedirs(os.path.dirname(os.path.abspath(self.output_json)), exist_ok=True)
        with open(self.output_json, "w", encoding="utf-8") as f:
            json.dump(self.extractions, f, indent=2, ensure_ascii=False)
        log.info(f"Output JSON saved: {self.output_json}")

    def cleanup(self):
      
        if os.path.exists(self.temp_docx):
            log.info(f"Temporary DOCX exists (cleanup deferred): {self.temp_docx}")

    def run(self):
        self.convert_docm_to_docx()
        self.extract()
        self.save_json()
        self.cleanup()
        log.info("DocmIconExtractor finished successfully")

