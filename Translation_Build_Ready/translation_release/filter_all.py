#this is docm filter file

import json
import re
import unicodedata
import difflib
import os

class FilterAllExtracted:
    def __init__(
        self,
        replacements_log_path,
        all_extracted_path,
        output_json_path,
        removed_log_path,
        similarity_threshold=0.75
    ):
        self.replacements_log_path = replacements_log_path
        self.all_extracted_path = all_extracted_path
        self.output_json_path = output_json_path
        self.removed_log_path = removed_log_path
        self.similarity_threshold = similarity_threshold

    @staticmethod
    def normalize(text):
        if not text:
            return ""
        text = unicodedata.normalize("NFKC", text)
        text = text.replace('\xa0', ' ')
        text = text.replace('\u200b', '')
        text = re.sub(r"_icon\d+_", "", text, flags=re.IGNORECASE)
        text = re.sub(r"\d+", "_NUM_", text) 
        text = re.sub(r"[^a-zA-Z0-9 ]", "", text)  
        text = text.strip().lower()
        return text

    def filter(self):
        with open(self.replacements_log_path, "r", encoding="utf-8") as f:
            replacements_log = json.load(f)
        with open(self.all_extracted_path, "r", encoding="utf-8") as f:
            all_extracted = json.load(f)

        to_remove_indices = set()
        removal_log = []

        # NEW: Direct removal if '(/)' found
        for idx, entry in enumerate(all_extracted):
            if "(/)" in entry.get("original", "") or re.search(r"\( *\/ *\)", entry.get("original", "")):
                to_remove_indices.add(idx)
                removal_log.append({
                    "removed_from_all_extracted": entry,
                    "reason": "Direct match for residual (/)"
                })

        for rep_entry in replacements_log:
            translation = rep_entry.get("translation", "")
            norm_translation = self.normalize(translation)
            best_sim = 0
            best_idx = None

            for idx, extracted_entry in enumerate(all_extracted):
                if idx in to_remove_indices:
                    continue
                orig = extracted_entry.get("original", "")
                norm_orig = self.normalize(orig)
                sim = difflib.SequenceMatcher(None, norm_translation, norm_orig).ratio()
                if sim > best_sim:
                    best_sim = sim
                    best_idx = idx

            if best_sim >= self.similarity_threshold and best_idx is not None:
                to_remove_indices.add(best_idx)
                removal_log.append({
                    "removed_from_all_extracted": all_extracted[best_idx],
                    "checked_translation": translation,
                    "replacement_log_entry": rep_entry,
                    "similarity": round(best_sim, 4)
                })

        filtered = [entry for idx, entry in enumerate(all_extracted) if idx not in to_remove_indices]

        with open(self.output_json_path, "w", encoding="utf-8") as f:
            json.dump(filtered, f, ensure_ascii=False, indent=2)
        with open(self.removed_log_path, "w", encoding="utf-8") as f:
            json.dump(removal_log, f, ensure_ascii=False, indent=2)

        print(f"Filtered all_extracted written to: {self.output_json_path}")
        print(f"Removed entries log written to: {self.removed_log_path}")
        print(f"Total removed: {len(removal_log)} | Remaining: {len(filtered)}")

    def run(self):
        self.filter()


# if __name__ == "__main__":
#     filter_all = FilterAllExtracted(
#         replacements_log_path=r".\samples\docm\archive\replacements_log.json",
#         all_extracted_path=r".\samples\docm\archive\all_extracted.json",
#         output_json_path=r".\samples\docm\archive\all_extracted_filtered.json",
#         removed_log_path=r".\samples\docm\archive\all_extracted_removed_log.json",
#         similarity_threshold=0.75
#     )
#     filter_all.run()
