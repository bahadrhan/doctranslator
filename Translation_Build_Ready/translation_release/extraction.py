import os
import re
import json
import time
import shutil
from tqdm import tqdm
import deepl
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application

BULLET_REGEX = r"^[^\wäöüÄÖÜßa-zA-Z0-9]+"

def strip_leading_symbols(text):
    return re.sub(BULLET_REGEX, '', text).strip()

def is_meaningful_text(text):
    return bool(text and not re.fullmatch(r"[/_0-9.\s\u0007-]+", text.strip()))

def clean_control_chars(text):
    return re.sub(r'[\u0000-\u001F\u007F]', '', text)

SUPERSCRIPT_MAP = {
    '0': '⁰', '1': '¹', '2': '²', '3': '³',
    '4': '⁴', '5': '⁵', '6': '⁶', '7': '⁷',
    '8': '⁸', '9': '⁹',
    'a': 'ᵃ', 'b': 'ᵇ', 'c': 'ᶜ', 'd': 'ᵈ', 'e': 'ᵉ', 'f': 'ᶠ', 'g': 'ᵍ',
    'h': 'ʰ', 'i': 'ⁱ', 'j': 'ʲ', 'k': 'ᵏ', 'l': 'ˡ', 'm': 'ᵐ', 'n': 'ⁿ',
    'o': 'ᵒ', 'p': 'ᵖ', 'r': 'ʳ', 's': 'ˢ', 't': 'ᵗ', 'u': 'ᵘ', 'v': 'ᵛ',
    'w': 'ʷ', 'x': 'ˣ', 'y': 'ʸ', 'z': 'ᶻ',
    'A': 'ᴬ', 'B': 'ᴮ', 'D': 'ᴰ', 'E': 'ᴱ', 'G': 'ᴳ',
    'H': 'ᴴ', 'I': 'ᴵ', 'J': 'ᴶ', 'K': 'ᴷ', 'L': 'ᴸ', 'M': 'ᴹ',
    'N': 'ᴺ', 'O': 'ᴼ', 'P': 'ᴾ', 'R': 'ᴿ', 'T': 'ᵀ', 'U': 'ᵁ',
    'V': 'ⱽ', 'W': 'ᵂ', '+': '⁺', '-': '⁻', '=': '⁼', '(': '⁽', ')': '⁾'
}

def preserve_superscripts(range_obj):
    text = ""
    char_count = range_obj.Characters.Count
    for i in range(1, char_count + 1):
        try:
            char_range = range_obj.Characters(i)
            char = char_range.Text
            if char_range.Font.Superscript:
                char = ''.join(SUPERSCRIPT_MAP.get(c, c) for c in char)
        except:
            char = range_obj.Characters(i).Text
        text += char
    return text.replace('\xa0', ' ').replace('\r', '').strip()

class FullDocxExtractor:
    def __init__(self, input_doc_path, output_json_path):
        self.input_doc_path = input_doc_path
        self.output_json_path = output_json_path
        self.extracted = []

    def normalize_spacing(self, text):
        return re.sub(r"(?<=[A-ZÄÖÜ])(?=[A-ZÄÖÜ][a-zäöü])", " ", text).strip()

    def extract_text(self):
        print("🔍 Starting full text extraction...")
        word = create_word_application(visible=False, display_alerts=0)
        doc = open_word_document(word, self.input_doc_path)

        def process_range(range_obj, context):
            raw_text = clean_control_chars(preserve_superscripts(range_obj))
            if not is_meaningful_text(raw_text):
                return

            bullet = ""
            try:
                if range_obj.ListFormat.ListType != 0:
                    bullet = range_obj.ListFormat.ListString.strip() + " "
            except:
                pass

            full_text = f"{bullet}{raw_text}"
            clean_text = strip_leading_symbols(full_text)
            normalized = self.normalize_spacing(clean_text)

            self.extracted.append({
                "context": context,
                "original": clean_text,
                "normalized": normalized
            })

        def process_shapes(shapes, context):
            for shape in shapes:
                try:
                    if shape.Type == 6 and hasattr(shape, "GroupItems"):
                        process_shapes(shape.GroupItems, context + ".group")
                    elif hasattr(shape, 'TextFrame') and shape.TextFrame.HasText:
                        for para in shape.TextFrame.TextRange.Paragraphs:
                            process_range(para.Range, context + ".shape")
                except:
                    pass

        process_shapes(doc.Shapes, "doc.Shapes")

        for section in doc.Sections:
            for htype, label in ((1, "Primary"), (2, "FirstPage"), (3, "EvenPages")):
                try:
                    header = section.Headers(htype)
                    if header.Exists:
                        process_shapes(header.Shapes, f"header.{label}")
                        for para in header.Range.Paragraphs:
                            process_range(para.Range, f"header.{label}")
                    footer = section.Footers(htype)
                    if footer.Exists:
                        process_shapes(footer.Shapes, f"footer.{label}")
                        for para in footer.Range.Paragraphs:
                            process_range(para.Range, f"footer.{label}")
                except:
                    pass

        for para in tqdm(doc.Paragraphs, desc="Body Paragraphs"):
            process_range(para.Range, "body.paragraph")

        for table in tqdm(doc.Tables, desc="Tables"):
            for row in table.Rows:
                for cell in row.Cells:
                    for para in cell.Range.Paragraphs:
                        process_range(para.Range, "table.cell")
                    try:
                        if hasattr(cell, "ShapeRange") and cell.ShapeRange.Count > 0:
                            process_shapes(cell.ShapeRange, "table.cell.shape")
                    except:
                        pass

        doc.Close(False)
        quit_word_application(word)
        print(f"✅ Finished extraction: {len(self.extracted)} text items found")

    def save_json(self):
        os.makedirs(os.path.dirname(self.output_json_path), exist_ok=True)
        with open(self.output_json_path, "w", encoding="utf-8") as f:
            json.dump(self.extracted, f, ensure_ascii=False, indent=2)
        print(f"💾 Saved output to: {self.output_json_path}")


class DeepLJSONTranslator:
    def __init__(self, input_json_path, output_json_path, api_key, source_lang, target_lang, glossary_id=None):
        self.input_json_path = input_json_path
        self.output_json_path = output_json_path
        self.api_key = api_key
        self.source_lang = source_lang 
        self.target_lang = target_lang
        self.translator = deepl.Translator(api_key)
        self.glossary_id = glossary_id

    def safe_translate(self, text, context=""):
        tries = 0
        while tries < 3:
            try:
                result = self.translator.translate_text(
                    text,
                    source_lang=self.source_lang,
                    target_lang=self.target_lang,
                    glossary=self.glossary_id
                )
                return strip_leading_symbols(result.text)
            except Exception as e:
                print(f"⚠️ Error translating ({context}): {e}")
                time.sleep(2)
                tries += 1
        return strip_leading_symbols(text)

    def translate_json(self):
        with open(self.input_json_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        translated = []
        for entry in tqdm(data, desc="Translating entries"):
            context = entry.get("context", "")
            original = entry.get("original", "")

            if not is_meaningful_text(original):
                continue

            translated_text = self.safe_translate(original, context)

            translated.append({
                "context": context,
                "original": original,
                "translated": translated_text
            })

        os.makedirs(os.path.dirname(self.output_json_path), exist_ok=True)
        with open(self.output_json_path, "w", encoding="utf-8") as f:
            json.dump(translated, f, ensure_ascii=False, indent=2)

        print(f"Translations written to: {self.output_json_path}")

    @staticmethod
    def archive_json_files(original_json_path, translated_json_path, archive_dir):
        os.makedirs(archive_dir, exist_ok=True)

        orig_name = os.path.basename(original_json_path)
        trans_name = os.path.basename(translated_json_path)

        archived_orig = os.path.join(archive_dir, f"original_{orig_name}")
        archived_trans = os.path.join(archive_dir, f"translated_{trans_name}")

        shutil.move(original_json_path, archived_orig)
        shutil.move(translated_json_path, archived_trans)
    
