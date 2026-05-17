import os
import re
import json
import time
from tqdm import tqdm
from rapidfuzz import fuzz, process
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application


class DocxFuzzyReplacer:
    def __init__(self, input_doc_path, output_doc_path, translation_json_path, threshold=90):
        self.input_doc_path = input_doc_path
        self.output_doc_path = output_doc_path
        self.translation_json_path = translation_json_path
        self.threshold = threshold
        self.translation_entries = []
        self.translation_map = {}

    def load_translations(self):
        with open(self.translation_json_path, "r", encoding="utf-8") as f:
            self.translation_entries = json.load(f)
        self.source_texts = [entry["original"].strip() for entry in self.translation_entries]
        self.translation_map = {
            entry["original"].strip(): entry["translated"].strip()
            for entry in self.translation_entries
        }

    def normalize_text(self, text):
        return text.replace('\xa0', ' ').replace('\r', '').strip()

    def extract_and_replace(self):
        print("📝 Starting translation replacement...")
        word = create_word_application(visible=False)
        doc = open_word_document(word, self.input_doc_path)
        doc.SaveAs2(self.output_doc_path)

        def try_replace_text(range_obj, context):
            raw_text = range_obj.Text
            text = self.normalize_text(raw_text)
            if not text:
                return

            if text in self.translation_map:
                translated = self.translation_map[text]
                self._apply_replacement(range_obj, text, translated, context)
                return

            match = process.extractOne(text, self.source_texts, scorer=fuzz.token_sort_ratio)
            if match:
                original, score, _ = match
                adaptive_threshold = self.threshold if len(text) >= 5 else 80
                if score >= adaptive_threshold:
                    translated = self.translation_map[original]
                    self._apply_replacement(range_obj, text, translated, context)
                else:
                    print(f"Low score ({score}) - '{text}' skipped [{context}]")
            else:
                print(f"No match found for '{text}' [{context}]")

        def try_replace_shapes(shapes, context):
            for shape in shapes:
                try:
                    if shape.Type == 6 and hasattr(shape, "GroupItems"):
                        try_replace_shapes(shape.GroupItems, context + ".group")
                    elif hasattr(shape, 'TextFrame') and shape.TextFrame.HasText:
                        for para in shape.TextFrame.TextRange.Paragraphs:
                            try_replace_text(para.Range, context + ".shape")
                except Exception as e:
                    print(f"Shape error [{context}]: {e}")

        try_replace_shapes(doc.Shapes, "doc.Shapes")

        for section in doc.Sections:
            for htype, label in ((1, "Primary"), (2, "FirstPage"), (3, "EvenPages")):
                try:
                    header = section.Headers(htype)
                    if header.Exists:
                        try_replace_shapes(header.Shapes, f"header.{label}")
                        for para in header.Range.Paragraphs:
                            try_replace_text(para.Range, f"header.{label}")
                    footer = section.Footers(htype)
                    if footer.Exists:
                        try_replace_shapes(footer.Shapes, f"footer.{label}")
                        for para in footer.Range.Paragraphs:
                            try_replace_text(para.Range, f"footer.{label}")
                except Exception as e:
                    print(f"Header/Footer error: {e}")

        for para in tqdm(doc.Paragraphs, desc="Body Paragraphs"):
            try:
                try_replace_text(para.Range, "body.paragraph")
            except Exception as e:
                print(f"Paragraph error: {e}")

        for table in tqdm(doc.Tables, desc="Tables"):
            for row in table.Rows:
                for cell in row.Cells:
                    for para in cell.Range.Paragraphs:
                        try_replace_text(para.Range, "table.cell")
                    try:
                        if hasattr(cell, "ShapeRange") and cell.ShapeRange.Count > 0:
                            try_replace_shapes(cell.ShapeRange, "table.cell.shape")
                    except Exception as e:
                        print(f"Cell shape error: {e}")

        doc.Save()
        doc.Close()
        quit_word_application(word)
        print(f"Translated document saved to: {self.output_doc_path}")

    def _apply_replacement(self, range_obj, original, translated, context):
        try:
            if original != translated:
                if len(original) < 255 and len(translated) < 255:
                    find = range_obj.Find
                    find.Text = original
                    find.Replacement.Text = translated
                    find.Execute(Replace=1)
                else:
                    range_obj.Text = translated
        except Exception as e:
            print(f"Replacement failed for '{original}' -> '{translated}' [{context}]: {e}")


