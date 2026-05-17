#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import json
import re
import logging
from lxml import etree
from zipfile import ZipFile

log = logging.getLogger(__name__)

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'v': 'urn:schemas-microsoft-com:vml',
    'o': 'urn:schemas-microsoft-com:office:office',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
}
def _run_has_real_image(run_elem):
    """True if this run contains an embedded image (modern or legacy)."""
  
    return bool(run_elem.xpath('.//a:blip | .//v:imagedata', namespaces=NS))

def _run_is_textbox_anchor(run_elem):
    """True if this run's drawing is just a textbox/shape container (no bitmap)."""

    return bool(run_elem.xpath('.//w:drawing[.//w:txbxContent]', namespaces=NS))
class DocxIconExtractor:
    def __init__(self, input_docx, output_json):
        self.input_docx = os.path.normpath(str(input_docx))
        self.output_json = output_json
        self.extractions = []
        self.icon_counter = 1

        if not self.input_docx.lower().endswith(".docx"):
            raise ValueError("Only .docx files are supported for DocxIconExtractor.")

    def normalize(self, text):
        text = re.sub(r"\s+", " ", text.strip().lower())
        text = re.sub(r"[^\w\s/_&]", "", text)
        return text.strip()

    def extract_paragraph_xml(self, p, context):
        texts = []
        has_icon = False

        for r in p.xpath('.//w:r', namespaces=NS):
           
            if _run_is_textbox_anchor(r):
            
                t_elem = r.find('.//w:t', namespaces=NS)
                if t_elem is not None and t_elem.text:
                    texts.append(t_elem.text)
                continue

            if _run_has_real_image(r):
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
        log.info("Extracting paragraphs, textboxes, and legacy textboxes from DOCX...")
        with ZipFile(self.input_docx) as z:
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
                        for p_idx, p in enumerate(vtx.xpath('.//w:p', namespaces=NS)):
                            self.extract_paragraph_xml(p, f"{filename.replace('/', '_')}_vtxbx_{vtx_idx}_{p_idx}")

        log.info(f"Extraction complete: {len(self.extractions)} icon-containing texts found")

    def save_json(self):
        with open(self.output_json, "w", encoding="utf-8") as f:
            json.dump(self.extractions, f, indent=2, ensure_ascii=False)
        log.info(f"Output JSON saved: {self.output_json}")

    def run(self):
        self.extract()
        self.save_json()
        log.info("DocxIconExtractor finished successfully")



if __name__ == "__main__":
    input_path = r".\samples\docx\sample_input.docx"
    output_json = r".\samples\docx\translated_icon.json"
    extractor = DocxIconExtractor(input_path, output_json)
    extractor.run()
