import os
import zipfile
import xml.etree.ElementTree as ET
import json


class CharacterCounter:
    """
    Counts visible text characters in DOCX, DOCM, and JSON files.
    - DOCX / DOCM: reads directly from word/document.xml inside zip.
    - JSON: counts all characters in string values (no keys).
    Does NOT modify or process any document — purely reads content.
    """

    def __init__(self, filepaths):
        self.filepaths = filepaths

    def count_characters_docm(self, filepath):
        try:
            with zipfile.ZipFile(filepath) as docm_zip:
                with docm_zip.open('word/document.xml') as document_xml:
                    tree = ET.parse(document_xml)
                    root = tree.getroot()
                    text = ""
                    for elem in root.iter():
                        if elem.tag.endswith('}t') and elem.text:
                            text += elem.text
                    return len(text)
        except Exception as e:
            return f"Error reading DOCM: {str(e)}"

    def count_characters_docx(self, filepath):
        try:
            with zipfile.ZipFile(filepath) as docx_zip:
                with docx_zip.open('word/document.xml') as document_xml:
                    tree = ET.parse(document_xml)
                    root = tree.getroot()
                    text = ""
                    for elem in root.iter():
                        if elem.tag.endswith('}t') and elem.text:
                            text += elem.text
                    return len(text)
        except Exception as e:
            return f"Error reading DOCX: {str(e)}"

    def count_characters_json(self, filepath):
        """
        Counts characters in string values only (ignores keys and numbers).
        Used for already-extracted JSON text files.
        """
        try:
            with open(filepath, "r", encoding="utf-8") as f:
                data = json.load(f)

            def recurse(obj):
                if isinstance(obj, dict):
                    return sum(recurse(v) for v in obj.values())
                elif isinstance(obj, list):
                    return sum(recurse(v) for v in obj)
                elif isinstance(obj, str):
                    return len(obj)
                else:
                    return 0

            return recurse(data)
        except Exception as e:
            return f"Error reading JSON: {str(e)}"

    def count_all(self):
        results = []
        total = 0
        for file in self.filepaths:
            ext = os.path.splitext(file)[-1].lower()
            if ext == ".docm":
                count = self.count_characters_docm(file)
            elif ext == ".docx":
                count = self.count_characters_docx(file)
            elif ext == ".json":
                count = self.count_characters_json(file)
            else:
                count = "Unsupported file type"

            results.append((os.path.basename(file), count))
            if isinstance(count, int):
                total += count
        return results, total
