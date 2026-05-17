import os
import re
import json
import tempfile
import uuid
from docx import Document
from tqdm import tqdm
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
    return re.sub(r'(?<![\d\-])([a-zA-ZäöüÄÖÜß]+)\d+$', r'\1', text)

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
    text = text.strip()
    return text

def strip_icon_tokens(norm_text):
    txt = re.sub(r"_icon\d+_", "", norm_text, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", txt).strip().lower()

def has_meaningful_text(norm_text):
    txt = strip_icon_tokens(norm_text)
    return bool(txt and not re.fullmatch(r'[\s\W_]+', txt))

class DocmExtractorClean:
    def __init__(self, input_docm_path, output_json_path):
        self.input_docm_path = input_docm_path
        self.output_json_path = output_json_path
        work_dir = os.path.dirname(os.path.abspath(output_json_path)) or tempfile.gettempdir()
        os.makedirs(work_dir, exist_ok=True)
        self.temp_docx_path = os.path.join(work_dir, f"temp_extraction_{uuid.uuid4().hex}.docx")
        self.extracted = []
        self.doc = None
        self.word = None

    def normalize_spacing(self, text):
        return re.sub(r"(?<=[A-ZÄÖÜ])(?=[A-ZÄÖÜ][a-zäöü])", " ", text).strip()

    def _extract_from_header_footer_table(self, table, ctx_prefix: str):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                cell_prefix = f"{ctx_prefix}_row{r_idx}_cell{c_idx}"
                for p_idx, paragraph in enumerate(cell.paragraphs, start=1):
                    self.extract_from_python_docx_paragraph(
                        paragraph, f"{cell_prefix}.paragraph{p_idx}"
                    )
                for n_idx, nested_table in enumerate(cell.tables):
                    self._extract_from_header_footer_table(
                        nested_table, f"{cell_prefix}.nested{n_idx}"
                    )

    def _extract_from_header_footer_part(self, part, ctx_prefix: str):
        for p_idx, paragraph in enumerate(part.paragraphs, start=1):
            self.extract_from_python_docx_paragraph(paragraph, f"{ctx_prefix}.paragraph{p_idx}")
        for t_idx, table in enumerate(part.tables):
            self._extract_from_header_footer_table(table, f"{ctx_prefix}.table{t_idx}")

    def _extract_headers_footers(self, doc):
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

    def convert_docm_to_docx(self):
        print(f"Converting DOCM to DOCX...")
        self.word = create_word_application(visible=False)
        doc = open_word_document(self.word, self.input_docm_path)
        doc.SaveAs2(self.temp_docx_path, FileFormat=16)
        doc.Close()
        print(f"Saved temporary DOCX at: {self.temp_docx_path}")

    def extract_from_paragraph(self, para, context):
        fragment = para.Range.Text
        fragment = clean_control_chars(fragment.replace('\xa0', ' ').replace('\r', ''))
        fragment = remove_leading_numbers(fragment)
        fragment = self.normalize_spacing(fragment)
        fragment = re.sub(r'\s+', ' ', fragment).strip()
        words = fragment.split()
        if words:
            last_word = words[-1]
            if re.match(r'^[a-zA-ZäöüÄÖÜ]+[0-9]+$', last_word) and '-' not in last_word:
                words[-1] = re.sub(r'([a-zA-ZäöüÄÖÜ]+)(\d+)$', r'\1', last_word)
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

    def extract_from_python_docx_paragraph(self, para, context):
        fragment = para.text
        fragment = clean_control_chars(fragment.replace('\xa0', ' '))
        fragment = remove_leading_numbers(fragment)
        fragment = self.normalize_spacing(fragment)
        fragment = re.sub(r'\s+', ' ', fragment).strip()
        words = fragment.split()
        if words:
            last_word = words[-1]
            if re.match(r'^[a-zA-ZÃ¤Ã¶Ã¼Ã„Ã–Ãœ]+[0-9]+$', last_word) and '-' not in last_word:
                words[-1] = re.sub(r'([a-zA-ZÃ¤Ã¶Ã¼Ã„Ã–Ãœ]+)(\d+)$', r'\1', last_word)
                fragment = ' '.join(words)
        if is_meaningful(fragment):
            normalized = normalize_for_match(fragment)
            entry = {
                "context": context,
                "original": fragment,
                "normalized": normalized
            }
            self.extracted.append(entry)

    def _extract_shapes_text(self, shapes, ctx_prefix: str):
       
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
            fragment = remove_leading_numbers(fragment)
            fragment = self.normalize_spacing(fragment)
            fragment = re.sub(r'\s+', ' ', fragment).strip()
            fragment = remove_word_trailing_digits(fragment)

            if is_meaningful(fragment):
                normalized = normalize_for_match(fragment)
                entry = {
                    "context": f"{ctx_prefix}.shape{s_idx}",
                    "original": fragment,
                    "normalized": normalized
                }
                if ctx_prefix.startswith("body") and "größen:" in normalized:
                    entry["sizes_extracted"] = extract_sizes_from_text(fragment)
                self.extracted.append(entry)

    def extract(self):
        print("Extracting text (NO image extraction, NO tokens)...")
        header_doc = Document(self.temp_docx_path)
        self.doc = open_word_document(self.word, self.temp_docx_path)

        for para in tqdm(self.doc.Paragraphs, desc="Body Paragraphs"):
            self.extract_from_paragraph(para, "body.paragraph")

        for t_idx, table in enumerate(tqdm(self.doc.Tables, desc="Tables")):
            cell_range = table.Range.Cells
            for c_idx in range(1, cell_range.Count + 1):
                cell = cell_range(c_idx)
                cell_text = cell.Range.Text
                cell_text = cell_text.replace('\x07', '').strip()
                if cell_text:
                    fragment = clean_control_chars(cell_text.replace('\xa0', ' ').replace('\r', ''))
                    fragment = remove_leading_numbers(fragment)
                    fragment = self.normalize_spacing(fragment)
                    fragment = re.sub(r'\s+', ' ', fragment).strip()
                    fragment = remove_word_trailing_digits(fragment)
                    if is_meaningful(fragment):
                        normalized = normalize_for_match(fragment)
                        entry = {
                            "context": f"table.cell{t_idx}_cell{c_idx}",
                            "original": fragment,
                            "normalized": normalized
                        }
                        if "größen:" in normalized:
                            entry["sizes_extracted"] = extract_sizes_from_text(fragment)
                        self.extracted.append(entry)
        try:
            self._extract_shapes_text(self.doc.Shapes, "body")
        except Exception:
            pass
        self._extract_headers_footers(header_doc)

        for section_idx, section in enumerate(self.doc.Sections):
            for htype, label in ((1, "primary"), (2, "first_page"), (3, "even_page")):
                try:
                    header = section.Headers(htype)
                    if header.Exists:
                        self._extract_shapes_text(header.Shapes, f"header{section_idx}.{label}")
                    footer = section.Footers(htype)
                    if footer.Exists:
                        self._extract_shapes_text(footer.Shapes, f"footer{section_idx}.{label}")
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

    def cleanup_temp_docx(self):
        if os.path.exists(self.temp_docx_path):
            print(f"Temporary DOCX exists (cleanup deferred): {self.temp_docx_path}")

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

    def save_removal_log(self, log_path):
        with open(log_path, "w", encoding="utf-8") as f:
            json.dump(self.removal_log, f, ensure_ascii=False, indent=2)
        print(f"Saved removal log to: {log_path}")

