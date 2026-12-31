import os
import re
import json
from docx import Document
from zipfile import ZipFile
from lxml import etree
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application
def clean_control_chars(text):
    return re.sub(r'[\u0000-\u001F\u007F]', '', text)

def remove_leading_numbers(text):
    if re.match(r'^[1-3](?:NAC|AC|PH)(?=\s+\d[0-9\s.,/\\\-\u2010-\u2015]*V(?:AC)?\b)', text or "", re.IGNORECASE):
        return text
    return re.sub(r'^(?P<digits>\d+)(?=[a-zA-ZäöüÄÖÜß])', '', text)

def remove_word_trailing_digits(text):
    if not text:
        return text
    match = re.search(r'(?<![\d\-])([A-Za-zÄÖÜäöüß]+)(\d+)$', text)
    if not match:
        return text
    token = match.group(1) + match.group(2)
    if re.fullmatch(r'[A-ZÄÖÜ]{2,}\d+', token):
        return text
    return re.sub(r'(?<![\d\-])([A-Za-zÄÖÜäöüß]+)\d+$', r'\1', text)

def is_meaningful(fragment):
    return fragment and not re.fullmatch(r'[/\\|,\.()\s]+', fragment)

def extract_sizes_from_text(text):
    return re.findall(r'\d{1,2}(?:-\d{1,2})?', text)

def normalize_for_match(text):
    if not text:
        return ""
    text = str(text)
    text = text.lower()
    text = text.replace('\xa0', ' ').replace('\u200b', '')
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"\s*:\s*", ":", text)
    text = re.sub(r"\s*,\s*", ",", text)
    text = re.sub(r"\s*-\s*", "-", text)
    text = re.sub(r"\s*\.\s*", ".", text)
    return text.strip()

def strip_icon_tokens(norm_text):
    txt = re.sub(r"_icon\d+_", "", norm_text, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", txt).strip().lower()

def has_meaningful_text(norm_text):
    txt = strip_icon_tokens(norm_text)
    return bool(txt and not re.fullmatch(r'[\s\W_]+', txt))


class DocxExtractorClean:
    """
    DOCX text extractor using Word COM (like your DOCM extractor):
    - Body paragraphs via doc.Paragraphs
    - Tables via table.Range.Cells (so text in shapes/textboxes in cells is included)
    - Headers/footers via section.Headers / section.Footers
    - Keeps your XML textbox scanner and reducers unchanged.
    """
    
    _FAST_MARKERS = (
        b"txbxContent", b"textbox", b"txBody", b"AlternateContent", b"sdtContent",
        b"a:txBody", b"<a:t>", b"drawing", b"v:textbox",
    )

    def __init__(self, input_docx_path, output_json_path):
        self.input_docx_path = input_docx_path
        self.output_json_path = output_json_path
        self.extracted = []
        self.word = None
        self.doc = None
        
        self.ns = {
            "w":  "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "v":  "urn:schemas-microsoft-com:vml",
            "wps":"http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
            "a":  "http://schemas.openxmlformats.org/drawingml/2006/main",
            "wp": "http://schemas.openxmlformats.org/wordprocessingDrawing",
            "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
            "pic":"http://schemas.openxmlformats.org/drawingml/2006/picture",
        }

    def normalize_spacing(self, text):
        return re.sub(r"(?<=[A-ZÄÖÜ])(?=[A-ZÄÖÜ][a-zäöü])", " ", text).strip()

    def _extract_from_header_footer_table(self, table, ctx_prefix: str):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                cell_prefix = f"{ctx_prefix}_row{r_idx}_cell{c_idx}"
                for p_idx, paragraph in enumerate(cell.paragraphs, start=1):
                    self.extract_from_paragraph(paragraph, f"{cell_prefix}.paragraph{p_idx}")
                for n_idx, nested_table in enumerate(cell.tables):
                    self._extract_from_header_footer_table(
                        nested_table, f"{cell_prefix}.nested{n_idx}"
                    )

    def _extract_from_header_footer_part(self, part, ctx_prefix: str):
        """Extract plain paragraph text and table cell text from a header/footer part."""
        for p_idx, paragraph in enumerate(part.paragraphs, start=1):
            self.extract_from_paragraph(paragraph, f"{ctx_prefix}.paragraph{p_idx}")
        for t_idx, table in enumerate(part.tables):
            self._extract_from_header_footer_table(table, f"{ctx_prefix}.table{t_idx}")

    def _extract_headers_footers(self, doc):
        """python-docx variant (kept for compatibility)."""
        for s_idx, section in enumerate(doc.sections):
            self._extract_from_header_footer_part(section.header, f"header{s_idx}.primary")
            self._extract_from_header_footer_part(section.footer, f"footer{s_idx}.primary")
            try:
                self._extract_from_header_footer_part(section.first_page_header, f"header{s_idx}.first_page")
                self._extract_from_header_footer_part(section.first_page_footer, f"footer{s_idx}.first_page")
            except Exception:
                pass
            try:
                self._extract_from_header_footer_part(section.even_page_header, f"header{s_idx}.even_page")
                self._extract_from_header_footer_part(section.even_page_footer, f"footer{s_idx}.even_page")
            except Exception:
                pass

    def _extract_shapes_text(self, shapes, ctx_prefix):
    
        for s_idx, shp in enumerate(shapes, start=1):
            try:
                has_text = shp.TextFrame.HasText
            except Exception:
                continue

            if not has_text:
                continue

            try:
                txt = shp.TextFrame.TextRange.Text
            except Exception:
                continue

            if not txt:
                continue

            fragment = clean_control_chars(txt.replace('\xa0', ' ').replace('\r', ''))
            fragment = self.normalize_spacing(fragment)
            fragment = re.sub(r'\s+', ' ', fragment).strip()

            if is_meaningful(fragment):
                normalized = normalize_for_match(fragment)
                entry = {
                    "context": f"{ctx_prefix}.shape{s_idx}",
                    "original": fragment,
                    "normalized": normalized,
                }
                self.extracted.append(entry)

    def _extract_header_footer_shapes_com(self):
        for s_idx, section in enumerate(self.doc.Sections):
            for htype, label in ((1, "primary"), (2, "first_page"), (3, "even_page")):
                try:
                    header = section.Headers(htype)
                    if header.Exists:
                        self._extract_shapes_text(header.Shapes, f"header{s_idx}.{label}")

                    footer = section.Footers(htype)
                    if footer.Exists:
                        self._extract_shapes_text(footer.Shapes, f"footer{s_idx}.{label}")
                except Exception:
                    pass

    def extract_from_paragraph(self, para, context):
        if hasattr(para, "Range"):
            fragment = para.Range.Text
            fragment = fragment.replace('\x07', '').replace('\r', '')
        else:
            fragment = para.text

        fragment = clean_control_chars(fragment.replace('\xa0', ' '))
        fragment = remove_leading_numbers(fragment)
        fragment = self.normalize_spacing(fragment)
        fragment = re.sub(r'\s+', ' ', fragment).strip()

        words = fragment.split()
        if words:
            words[-1] = remove_word_trailing_digits(words[-1])
            fragment = ' '.join(words)

        if is_meaningful(fragment):
            normalized = normalize_for_match(fragment)
            entry = {
                "context": context,
                "original": fragment,
                "normalized": normalized
            }
            if context == "body.paragraph" and "größen:" in normalized:
                entry["sizes_extracted"] = extract_sizes_from_text(fragment)
            self.extracted.append(entry)

    def _emit_text_like_paragraph(self, text, context):
        fragment = clean_control_chars(text.replace('\xa0', ' '))
        fragment = remove_leading_numbers(fragment)
        fragment = self.normalize_spacing(fragment)
        fragment = re.sub(r'\s+', ' ', fragment).strip()
        fragment = remove_word_trailing_digits(fragment)

        if is_meaningful(fragment):
            normalized = normalize_for_match(fragment)
            entry = {"context": context, "original": fragment, "normalized": normalized}
            if context.startswith("body") and "größen:" in normalized:
                entry["sizes_extracted"] = extract_sizes_from_text(fragment)
            self.extracted.append(entry)

    @staticmethod
    def _bytes_might_have_shapes(blob: bytes) -> bool:
        for marker in DocxExtractorClean._FAST_MARKERS:
            if marker in blob:
                return True
        return False

    def _texts_localname(self, node, tag_local):
        return [t.text for t in node.xpath(f".//*[local-name()='{tag_local}']") if t is not None and t.text]

    def _emit_dml_paragraph_local(self, a_p_node, ctx_prefix, filename, body_idx, p_idx):
        texts = self._texts_localname(a_p_node, "t")
        if not texts:
            return
        text = "".join(texts).strip()
        if text:
            ctx = f"{filename.replace('/', '_')}.{ctx_prefix}{body_idx}.p{p_idx}"
            self._emit_text_like_paragraph(text, ctx)

    def _extract_textboxes_via_zip(self):
        """
        XML/VML scan (kept as additional option; COM already flattens most text).
        """
        with ZipFile(self.input_docx_path) as z:
            for filename in z.namelist():
                if not filename.startswith("word/"):
                    continue
                if not (filename.endswith(".xml") or filename.endswith(".vml")):
                    continue

                with z.open(filename) as f:
                    blob = f.read()

                if not self._bytes_might_have_shapes(blob):
                    continue

                try:
                    root = etree.fromstring(blob)
                except Exception:
                    continue

                def extract_txbxContent(context_prefix="txbx"):
                    for i, txbx in enumerate(root.xpath(".//*[local-name()='txbxContent']"), start=1):
                        for p_idx, p in enumerate(txbx.xpath(".//*[local-name()='p']"), start=1):
                            texts = self._texts_localname(p, "t")
                            if texts:
                                text = "".join(texts).strip()
                                if text:
                                    ctx = f"{filename.replace('/', '_')}.{context_prefix}{i}.p{p_idx}"
                                    self._emit_text_like_paragraph(text, ctx)

                def extract_vml_textbox(context_prefix="vtextbox"):
                    for i, vtx in enumerate(root.xpath(".//*[local-name()='textbox']"), start=1):
                        for p_idx, p in enumerate(vtx.xpath(".//*[local-name()='p']"), start=1):
                            texts = self._texts_localname(p, "t")
                            if texts:
                                text = "".join(texts).strip()
                                if text:
                                    ctx = f"{filename.replace('/', '_')}.{context_prefix}{i}.p{p_idx}"
                                    self._emit_text_like_paragraph(text, ctx)

                def extract_dml_txBody(context_prefix="atx"):
                    for body_idx, tx in enumerate(root.xpath(".//*[local-name()='txBody']"), start=1):
                        for p_idx, a_p in enumerate(tx.xpath(".//*[local-name()='p']"), start=1):
                            self._emit_dml_paragraph_local(a_p, context_prefix, filename, body_idx, p_idx)

                def extract_in_altcontent():
                    for ac_idx, ac in enumerate(root.xpath(".//*[local-name()='AlternateContent']"), start=1):
                        for i, txbx in enumerate(ac.xpath(".//*[local-name()='txbxContent']"), start=1):
                            for p_idx, p in enumerate(txbx.xpath(".//*[local-name()='p']"), start=1):
                                texts = self._texts_localname(p, "t")
                                if texts:
                                    text = "".join(texts).strip()
                                    if text:
                                        ctx = f"{filename.replace('/', '_')}.alt{ac_idx}.txbx{i}.p{p_idx}"
                                        self._emit_text_like_paragraph(text, ctx)
                        for body_idx, tx in enumerate(ac.xpath(".//*[local-name()='txBody']"), start=1):
                            for p_idx, a_p in enumerate(tx.xpath(".//*[local-name()='p']"), start=1):
                                self._emit_dml_paragraph_local(a_p, f"alt{ac_idx}.atx", filename, body_idx, p_idx)

                def extract_in_sdtcontent():
                    for sdt_idx, sdt in enumerate(root.xpath(".//*[local-name()='sdtContent']"), start=1):
                        for p_idx, p in enumerate(sdt.xpath(".//*[local-name()='p']"), start=1):
                            texts = self._texts_localname(p, "t")
                            if texts:
                                text = "".join(texts).strip()
                                if text:
                                    ctx = f"{filename.replace('/', '_')}.sdt{sdt_idx}.p{p_idx}"
                                    self._emit_text_like_paragraph(text, ctx)
                        for body_idx, tx in enumerate(sdt.xpath(".//*[local-name()='txBody']"), start=1):
                            for p_idx, a_p in enumerate(tx.xpath(".//*[local-name()='p']"), start=1):
                                self._emit_dml_paragraph_local(a_p, f"sdt{sdt_idx}.atx", filename, body_idx, p_idx)

                def extract_pict_and_vshape():
                    for i, pict in enumerate(root.xpath(".//*[local-name()='pict']"), start=1):
                        for p_idx, p in enumerate(pict.xpath(".//*[local-name()='p']"), start=1):
                            texts = self._texts_localname(p, 't')
                            if texts:
                                text = ''.join(texts).strip()
                                if text:
                                    ctx = f"{filename.replace('/', '_')}.pict{i}.p{p_idx}"
                                    self._emit_text_like_paragraph(text, ctx)

                    for i, shape in enumerate(root.xpath(".//*[local-name()='shape']"), start=1):
                        for p_idx, p in enumerate(shape.xpath(".//*[local-name()='p']"), start=1):
                            texts = self._texts_localname(p, 't')
                            if texts:
                                text = ''.join(texts).strip()
                                if text:
                                    ctx = f"{filename.replace('/', '_')}.vshape{i}.p{p_idx}"
                                    self._emit_text_like_paragraph(text, ctx)

                extract_txbxContent()
                extract_dml_txBody()
                extract_vml_textbox()
                extract_in_altcontent()
                extract_in_sdtcontent()
                extract_pict_and_vshape()

    def extract(self):
        print("Extracting text (NO image extraction, NO tokens) via Word COM...")
        header_doc = Document(self.input_docx_path)
        self.word = create_word_application(visible=False)
        self.doc = open_word_document(self.word, self.input_docx_path)

        for para in self.doc.Paragraphs:
            self.extract_from_paragraph(para, "body.paragraph")

        for t_idx, table in enumerate(self.doc.Tables):
            cell_range = table.Range.Cells
            for c_idx in range(1, cell_range.Count + 1):
                cell = cell_range(c_idx)
                cell_text = cell.Range.Text
                cell_text = cell_text.replace('\x07', '').replace('\r', '').strip()
                if not cell_text:
                    continue

                fragment = clean_control_chars(cell_text.replace('\xa0', ' '))
                fragment = remove_leading_numbers(fragment)
                fragment = self.normalize_spacing(fragment)
                fragment = re.sub(r'\s+', ' ', fragment).strip()
                fragment = remove_word_trailing_digits(fragment)

                if is_meaningful(fragment):
                    normalized = normalize_for_match(fragment)
                    entry = {
                        "context": f"table{t_idx}_cell{c_idx}",
                        "original": fragment,
                        "normalized": normalized
                    }
                    if "größen:" in normalized:
                        entry["sizes_extracted"] = extract_sizes_from_text(fragment)
                    self.extracted.append(entry)

    
        self._extract_headers_footers(header_doc)
        self._extract_header_footer_shapes_com()
        try:
            self._extract_shapes_text(self.doc.Shapes, "body.shapes")
        except Exception:
            pass

        self.doc.Close(False)
        quit_word_application(self.word)


        print(f"Extracted {len(self.extracted)} text blocks")

    def save_json(self):
        os.makedirs(os.path.dirname(self.output_json_path), exist_ok=True)
        with open(self.output_json_path, "w", encoding="utf-8") as f:
            json.dump(self.extracted, f, ensure_ascii=False, indent=2)
        print(f"Saved to: {self.output_json_path}")

    def reduce_by_icon_tokenized(self, icon_tokenized_path):
        with open(icon_tokenized_path, "r", encoding="utf-8") as f:
            icon_tokenized = json.load(f)
        tokenized_texts = set(
            strip_icon_tokens(entry["normalized"])
            for entry in icon_tokenized
            if "normalized" in entry and has_meaningful_text(entry["normalized"])
        )

        reduced = []
        removal_log = []
        for entry in self.extracted:
            norm = entry.get("normalized", "")
            cleaned = strip_icon_tokens(norm)
            if cleaned in tokenized_texts and cleaned:
                removal_log.append({
                    "action": "removed",
                    "context": entry.get("context"),
                    "original": entry.get("original"),
                    "normalized": norm
                })
            else:
                reduced.append(entry)
                removal_log.append({
                    "action": "kept",
                    "context": entry.get("context"),
                    "original": entry.get("original"),
                    "normalized": norm
                })
        self.removal_log = removal_log
        self.extracted = reduced

    def reduce_by_icon_tokenized_icons_only(self, icon_tokenized_path):
        with open(icon_tokenized_path, "r", encoding="utf-8") as f:
            icon_tokenized = json.load(f)

        icons_only_present = any(
            not strip_icon_tokens(e.get("normalized", ""))
            for e in icon_tokenized
            if "normalized" in e
        )

        reduced = []
        removal_log = []
        for entry in self.extracted:
            norm = entry.get("normalized", "")
            cleaned = strip_icon_tokens(norm)
            if icons_only_present and cleaned == "":
                removal_log.append({
                    "action": "removed",
                    "context": entry.get("context"),
                    "original": entry.get("original"),
                    "normalized": norm,
                    "reason": "icons-only (no text after stripping _ICON tokens)"
                })
            else:
                reduced.append(entry)
                removal_log.append({
                    "action": "kept",
                    "context": entry.get("context"),
                    "original": entry.get("original"),
                    "normalized": norm
                })

        self.removal_log = removal_log
        self.extracted = reduced

    def save_removal_log(self, log_path):
        with open(log_path, "w", encoding="utf-8") as f:
            json.dump(self.removal_log, f, ensure_ascii=False, indent=2)
        print(f"Saved removal log to: {log_path}")


