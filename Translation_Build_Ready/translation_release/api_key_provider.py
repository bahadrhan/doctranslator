import os
from pathlib import Path


class APIKeyProvider:
    _local_path = r"C:\Program Files\DeeplApi\api_key_deepl.txt"
    _default_key_file = Path(__file__).resolve().parents[1] / "config" / "api_key_deepl.txt"
   
    @classmethod
    def get_key(cls):
        key = os.environ.get("DEEPL_API_KEY")
        if key:
            return key.strip()

        key_file = Path(os.environ.get("DEEPL_API_KEY_FILE", cls._default_key_file)).expanduser()
        if key_file.exists():
            return key_file.read_text(encoding="utf-8").strip()

        if "DEEPL_API_KEY_FILE" not in os.environ:
            local = Path(cls._local_path)
            if local.is_file():
                return local.read_text(encoding="utf-8-sig").strip()
        return None

