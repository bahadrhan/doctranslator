import json
from pathlib import Path
from typing import Any, Dict, Tuple, Optional, Union

class JSONTranslationApplier:
    def __init__(
        self,
        input_path: Union[str, Path],
        trans_path: Union[str, Path],
        output_path: Optional[Union[str, Path]] = None
    ):
        self.input_path = Path(input_path)
        self.trans_path = Path(trans_path)
        self.output_path = Path(output_path) if output_path else None
        self.tmap: Dict[str, str] = {}
        self.stats: Dict[str, int] = {
            "strings_total": 0,
            "replaced": 0,
            "unchanged": 0,
            "translations_loaded": 0
        }

    def build_translation_map(self, obj: Any) -> Dict[str, str]:
        tmap: Dict[str, str] = {}
        if isinstance(obj, dict) and "items" in obj and isinstance(obj["items"], list):
            seq = obj["items"]
        elif isinstance(obj, list):
            seq = obj
        else:
            if isinstance(obj, dict):
                for k, v in obj.items():
                    if isinstance(k, str) and isinstance(v, str):
                        tmap[k] = v
            return tmap
        for it in seq:
            if not isinstance(it, dict):
                continue
            path = it.get("path")
            val = it.get("translation", it.get("text"))
            if isinstance(path, str) and isinstance(val, str):
                tmap[path] = val
        return tmap

    def apply_translations(self, data: Any, tmap: Dict[str, str]) -> Tuple[Any, int, int]:
        replaced = 0
        total_strings = 0

        def _walk(node: Any, path: str):
            nonlocal replaced, total_strings
            if isinstance(node, dict):
                for k in list(node.keys()):
                    child_path = f"{path}.{k}" if path else k
                    node[k] = _walk(node[k], child_path)
                return node
            elif isinstance(node, list):
                for idx, item in enumerate(node):
                    child_path = f"{path}[{idx}]"
                    node[idx] = _walk(item, child_path)
                return node
            else:
                if isinstance(node, str):
                    total_strings += 1
                    candidate = path
                    if candidate in tmap:
                        replaced += 1
                        return tmap[candidate]
                    simplified = candidate.replace("[", ".").replace("]", "")
                    parts = [p for p in simplified.split(".") if p and not p.isdigit()]
                    simplified = ".".join(parts)
                    if simplified in tmap:
                        replaced += 1
                        return tmap[simplified]
                return node

        new_data = _walk(data, "")
        return new_data, replaced, total_strings

    def run(self) -> Dict[str, Any]:
        input_blob = json.loads(self.input_path.read_text(encoding="utf-8"))
        if isinstance(input_blob, dict) and "items" in input_blob:
            raise ValueError("Input file must be the original nested JSON, not the { 'items': [...] } wrapper.")

        trans_blob = json.loads(self.trans_path.read_text(encoding="utf-8"))
        self.tmap = self.build_translation_map(trans_blob)

        new_data, replaced, total_strings = self.apply_translations(input_blob, self.tmap)

        self.stats.update({
            "strings_total": total_strings,
            "replaced": replaced,
            "unchanged": total_strings - replaced,
            "translations_loaded": len(self.tmap)
        })

        if self.output_path:
            self.output_path.write_text(json.dumps(new_data, ensure_ascii=False, indent=2), encoding="utf-8")

        return {
            "data": new_data,
            "stats": self.stats,
            "output_path": str(self.output_path) if self.output_path else None
        }

