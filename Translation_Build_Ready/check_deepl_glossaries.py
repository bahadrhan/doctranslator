from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Iterable, Optional


def _load_api_key(api_key: Optional[str], api_key_file: Optional[str]) -> str:
    if api_key:
        return api_key.strip()

    if api_key_file:
        key_path = Path(api_key_file)
        if not key_path.exists():
            raise RuntimeError(f"API key file not found: {key_path}")
        return key_path.read_text(encoding="utf-8").strip()

    try:
        from translation_release.api_key_provider import APIKeyProvider
    except Exception as exc:
        raise RuntimeError(f"Could not import APIKeyProvider: {exc}") from exc

    key = APIKeyProvider.get_key()
    if not key:
        raise RuntimeError(
            "No DeepL API key found. Provide --api-key, --api-key-file, "
            "set DEEPL_API_KEY / DEEPL_API_KEY_FILE, or create config\\api_key_deepl.txt."
        )
    return key.strip()


def _safe_attr(obj: Any, *names: str) -> Any:
    for name in names:
        if isinstance(obj, dict) and name in obj:
            return obj[name]
        if hasattr(obj, name):
            return getattr(obj, name)
    return None


def _format_value(value: Any) -> str:
    if value is None:
        return "-"
    if hasattr(value, "isoformat"):
        return value.isoformat()
    return str(value)


def _glossary_id(glossary: Any) -> Optional[str]:
    value = _safe_attr(glossary, "glossary_id", "id")
    return str(value) if value is not None else None


def _row_from_glossary(glossary: Any) -> dict[str, Any]:
    return {
        "id": _safe_attr(glossary, "glossary_id", "id"),
        "name": _safe_attr(glossary, "name"),
        "source_lang": _safe_attr(glossary, "source_lang", "source_language"),
        "target_lang": _safe_attr(glossary, "target_lang", "target_language"),
        "entry_count": _safe_attr(glossary, "entry_count"),
        "ready": _safe_attr(glossary, "ready"),
        "creation_time": _safe_attr(glossary, "creation_time", "created_at"),
    }


def _print_table(rows: list[dict[str, Any]]) -> None:
    if not rows:
        print("DeepL glossaries found: 0")
        return

    columns = [
        ("name", "Name"),
        ("id", "Glossary ID"),
        ("source_lang", "Source"),
        ("target_lang", "Target"),
        ("entry_count", "Entries"),
        ("ready", "Ready"),
        ("creation_time", "Created"),
    ]
    widths = {
        key: max(len(label), *(len(_format_value(row.get(key))) for row in rows))
        for key, label in columns
    }

    print(f"DeepL glossaries found: {len(rows)}")
    print()
    print("  ".join(label.ljust(widths[key]) for key, label in columns))
    print("  ".join("-" * widths[key] for key, _ in columns))
    for row in rows:
        print("  ".join(_format_value(row.get(key)).ljust(widths[key]) for key, _ in columns))


def _entries_preview(translator: Any, glossaries: Iterable[Any], limit: int) -> list[dict[str, Any]]:
    if not hasattr(translator, "get_glossary_entries"):
        print("This installed deepl SDK does not expose get_glossary_entries().", file=sys.stderr)
        return []

    previews: list[dict[str, Any]] = []
    for glossary in glossaries:
        glossary_id = _glossary_id(glossary)
        if not glossary_id:
            continue

        try:
            entries = translator.get_glossary_entries(glossary)
        except Exception as exc:
            previews.append({"id": glossary_id, "error": str(exc)})
            continue

        if hasattr(entries, "items"):
            items = list(entries.items())
        else:
            items = list(entries)

        previews.append(
            {
                "id": glossary_id,
                "shown": min(len(items), limit),
                "entries": [{"source": source, "target": target} for source, target in items[:limit]],
            }
        )
    return previews


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="List DeepL glossaries and show how many are available for the configured API key."
    )
    parser.add_argument("--api-key", help="DeepL API key. If omitted, APIKeyProvider is used.")
    parser.add_argument("--api-key-file", help="Path to a text file containing the DeepL API key.")
    parser.add_argument("--json", action="store_true", help="Print the result as JSON.")
    parser.add_argument(
        "--entries",
        action="store_true",
        help="Also fetch a small preview of glossary entries.",
    )
    parser.add_argument(
        "--entry-limit",
        type=int,
        default=5,
        help="Number of entries to show per glossary when --entries is used.",
    )
    return parser


def main(argv: Optional[list[str]] = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)

    if args.entry_limit < 1:
        parser.error("--entry-limit must be at least 1")

    try:
        import deepl
    except Exception as exc:
        print(f"deepl package is not available: {exc}", file=sys.stderr)
        return 2

    try:
        api_key = _load_api_key(args.api_key, args.api_key_file)
        translator = deepl.Translator(api_key)
        glossaries = list(translator.list_glossaries())
        rows = [_row_from_glossary(glossary) for glossary in glossaries]

        result: dict[str, Any] = {
            "count": len(rows),
            "glossaries": rows,
        }

        if args.entries:
            result["entry_previews"] = _entries_preview(translator, glossaries, args.entry_limit)

        if args.json:
            print(json.dumps(result, indent=2, default=str, ensure_ascii=False))
        else:
            _print_table(rows)
            if args.entries and result.get("entry_previews"):
                print()
                print("Entry previews:")
                for preview in result["entry_previews"]:
                    print(f"- {preview['id']}")
                    if "error" in preview:
                        print(f"  Error: {preview['error']}")
                        continue
                    for entry in preview["entries"]:
                        print(f"  {entry['source']} = {entry['target']}")

        return 0
    except Exception as exc:
        print(f"Failed to check DeepL glossaries: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
