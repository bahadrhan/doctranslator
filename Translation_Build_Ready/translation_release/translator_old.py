import os
import json
import time
import shutil
from tqdm import tqdm
import deepl


def is_meaningful_text(text):
    if not text or not isinstance(text, str):
        return False
    return len(text.strip()) > 0


class DeepLTranslator:
    def __init__(self, api_key, source_lang, target_lang, glossary_id=None):
        if not api_key:
            raise ValueError("DeepL API key must be provided explicitly.")
        self.translator = deepl.Translator(api_key)
        self.source_lang = source_lang
        self.target_lang = target_lang
        self.glossary_id = glossary_id

    def safe_translate(self, text, context="", max_retries=3):
        tries = 0
        while tries < max_retries:
            try:
                kwargs = dict(
                    text=text,
                    source_lang=self.source_lang,
                    target_lang=self.target_lang
                )
                if self.glossary_id:
                    kwargs['glossary'] = self.glossary_id
                result = self.translator.translate_text(**kwargs)
                return result.text
            except Exception as e:
                print(f"Error translating ({context}): {e}")
                time.sleep(2)
                tries += 1
        return text 

    def translate_json(self, input_json_path, output_json_path, skip_existing=True):
        with open(input_json_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        existing_map = {}
        if skip_existing and os.path.exists(output_json_path):
            with open(output_json_path, "r", encoding="utf-8") as f:
                prev = json.load(f)
                for item in prev:
                    orig = item.get("original") or item.get("text")
                    if orig:
                        existing_map[orig] = item.get("translation") or item.get("translated")

        translated = []

        for entry in tqdm(data, desc="Translating entries"):
            context = entry.get("context", "")
            original = entry.get("original") or entry.get("text") or ""
            original = str(original) if original is not None else ""

            if not is_meaningful_text(original):
                continue

            if skip_existing and original in existing_map and existing_map[original]:
                translated_text = existing_map[original]
            else:
                translated_text = self.safe_translate(original, context)

            translated_entry = entry.copy()
            translated_entry["translation"] = translated_text
            translated.append(translated_entry)

        os.makedirs(os.path.dirname(output_json_path), exist_ok=True)
        with open(output_json_path, "w", encoding="utf-8") as f:
            json.dump(translated, f, ensure_ascii=False, indent=2)

        print(f"✅ Translations written to: {output_json_path}")
        return output_json_path

    @staticmethod
    def archive_json_files(original_json_path, translated_json_path, archive_dir):
        os.makedirs(archive_dir, exist_ok=True)

        orig_name = os.path.basename(original_json_path)
        trans_name = os.path.basename(translated_json_path)

        archived_orig = os.path.join(archive_dir, f"original_{orig_name}")
        archived_trans = os.path.join(archive_dir, f"translated_{trans_name}")

        shutil.move(original_json_path, archived_orig)
        shutil.move(translated_json_path, archived_trans)

        print(f"📦 Archived files to {archive_dir}")

