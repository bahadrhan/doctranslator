from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

try:
    import deepl
except Exception:
    deepl = None

try:
    from .api_key_provider import APIKeyProvider
except Exception:
    from api_key_provider import APIKeyProvider


@dataclass(frozen=True)
class GlossaryDeleteResult:
    glossary_id: str
    name: str
    source_lang: Optional[str]
    target_lang: Optional[str]
    deleted: bool
    error: Optional[str] = None


class DeepLGlossaryDeleter:
    """List and delete existing DeepL glossaries for the configured API key."""

    def __init__(self, api_key: Optional[str] = None, api_key_file: Optional[str | Path] = None):
        if deepl is None:
            raise RuntimeError("deepl SDK is not available.")

        resolved_key = self._load_api_key(api_key, api_key_file)
        self.translator = deepl.Translator(resolved_key)

    @staticmethod
    def _load_api_key(api_key: Optional[str], api_key_file: Optional[str | Path]) -> str:
        if api_key:
            return api_key.strip()

        if api_key_file:
            key_path = Path(api_key_file)
            if not key_path.exists():
                raise RuntimeError(f"API key file not found: {key_path}")
            return key_path.read_text(encoding="utf-8").strip()

        key = APIKeyProvider.get_key()
        if not key:
            raise RuntimeError(
                "No DeepL API key found. Provide an api_key, api_key_file, "
                "set DEEPL_API_KEY / DEEPL_API_KEY_FILE, or create config\\api_key_deepl.txt."
            )
        return key.strip()

    @staticmethod
    def _attr(glossary: Any, *names: str) -> Any:
        for name in names:
            if isinstance(glossary, dict) and name in glossary:
                return glossary[name]
            if hasattr(glossary, name):
                return getattr(glossary, name)
        return None

    @classmethod
    def glossary_id(cls, glossary: Any) -> str:
        value = cls._attr(glossary, "glossary_id", "id")
        if value is None:
            raise RuntimeError(f"Could not read glossary id from {glossary!r}")
        return str(value)

    @classmethod
    def glossary_name(cls, glossary: Any) -> str:
        value = cls._attr(glossary, "name")
        return str(value) if value is not None else ""

    @classmethod
    def source_lang(cls, glossary: Any) -> Optional[str]:
        value = cls._attr(glossary, "source_lang", "source_language")
        return str(value) if value is not None else None

    @classmethod
    def target_lang(cls, glossary: Any) -> Optional[str]:
        value = cls._attr(glossary, "target_lang", "target_language")
        return str(value) if value is not None else None

    def list_glossaries(self) -> list[Any]:
        return list(self.translator.list_glossaries())

    def find_glossaries(
        self,
        glossary_ids: Optional[list[str]] = None,
        name_contains: Optional[str] = None,
        source_lang: Optional[str] = None,
        target_lang: Optional[str] = None,
    ) -> list[Any]:
        glossaries = self.list_glossaries()
        wanted_ids = {item.strip() for item in glossary_ids or [] if item.strip()}
        wanted_name = name_contains.lower().strip() if name_contains else None
        wanted_source = source_lang.upper().strip() if source_lang else None
        wanted_target = target_lang.upper().strip() if target_lang else None

        matches = []
        for glossary in glossaries:
            glossary_id = self.glossary_id(glossary)
            name = self.glossary_name(glossary)
            source = self.source_lang(glossary)
            target = self.target_lang(glossary)

            if wanted_ids and glossary_id not in wanted_ids:
                continue
            if wanted_name and wanted_name not in name.lower():
                continue
            if wanted_source and (source or "").upper() != wanted_source:
                continue
            if wanted_target and (target or "").upper() != wanted_target:
                continue
            matches.append(glossary)
        return matches

    def delete_glossary(self, glossary: Any, dry_run: bool = True) -> GlossaryDeleteResult:
        glossary_id = self.glossary_id(glossary)
        name = self.glossary_name(glossary)
        source = self.source_lang(glossary)
        target = self.target_lang(glossary)

        if dry_run:
            return GlossaryDeleteResult(glossary_id, name, source, target, deleted=False)

        try:
            self.translator.delete_glossary(glossary_id)
            return GlossaryDeleteResult(glossary_id, name, source, target, deleted=True)
        except Exception as exc:
            return GlossaryDeleteResult(glossary_id, name, source, target, deleted=False, error=str(exc))

    def delete_matching(
        self,
        glossary_ids: Optional[list[str]] = None,
        name_contains: Optional[str] = None,
        source_lang: Optional[str] = None,
        target_lang: Optional[str] = None,
        dry_run: bool = True,
        repeat_until_empty: bool = False,
        max_rounds: int = 20,
    ) -> list[GlossaryDeleteResult]:
        if max_rounds < 1:
            raise ValueError("max_rounds must be at least 1.")

        results: list[GlossaryDeleteResult] = []
        for _ in range(max_rounds):
            matches = self.find_glossaries(
                glossary_ids=glossary_ids,
                name_contains=name_contains,
                source_lang=source_lang,
                target_lang=target_lang,
            )
            if not matches:
                break

            round_results = [self.delete_glossary(glossary, dry_run=dry_run) for glossary in matches]
            results.extend(round_results)

            if dry_run or not repeat_until_empty or any(result.error for result in round_results):
                break

        return results


def _print_results(
    results: list[GlossaryDeleteResult],
    dry_run: bool,
    remaining: Optional[int] = None,
    verbose: bool = False,
) -> None:
    if dry_run:
        print(f"Dry run: {len(results)} matching glossaries. Nothing was deleted.")
        if results:
            print("Run again with --yes to delete these glossaries.")
    else:
        deleted_count = sum(1 for result in results if result.deleted)
        failed_count = sum(1 for result in results if result.error)
        print(f"Deleted: {deleted_count}")
        if failed_count:
            print(f"Failed: {failed_count}")

    if not results:
        print("No matching glossaries found.")
    elif verbose or any(result.error for result in results):
        for result in results:
            status = "DRY RUN" if dry_run else ("OK" if result.deleted else "FAILED")
            print(
                f"[{status}] {result.name or '-'} | {result.glossary_id} | "
                f"{result.source_lang or '-'} -> {result.target_lang or '-'}"
            )
            if result.error:
                print(f"  Error: {result.error}")

    if remaining is not None:
        print(f"Remaining matching glossaries: {remaining}")


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Delete existing DeepL glossaries.")
    parser.add_argument("--api-key", help="DeepL API key. If omitted, APIKeyProvider is used.")
    parser.add_argument("--api-key-file", help="Path to a text file containing the DeepL API key.")
    parser.add_argument("--id", action="append", dest="glossary_ids", help="Glossary id to delete. Can be repeated.")
    parser.add_argument("--name-contains", help="Only delete glossaries whose name contains this text.")
    parser.add_argument("--source-lang", help="Only delete glossaries with this source language.")
    parser.add_argument("--target-lang", help="Only delete glossaries with this target language.")
    parser.add_argument(
        "--delete-all",
        action="store_true",
        help="Allow deleting every glossary when no filter is provided.",
    )
    parser.add_argument(
        "--yes",
        action="store_true",
        help="Actually delete matching glossaries. Without this flag, the command is a dry run.",
    )
    parser.add_argument(
        "--max-rounds",
        type=int,
        default=20,
        help="Maximum delete/list cycles. Useful when DeepL returns many glossaries.",
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Print every matched/deleted glossary.",
    )
    return parser


def main(argv: Optional[list[str]] = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)

    has_filter = any([args.glossary_ids, args.name_contains, args.source_lang, args.target_lang])
    if args.yes and not has_filter and not args.delete_all:
        parser.error("Refusing to delete all glossaries unless --delete-all is provided.")

    try:
        deleter = DeepLGlossaryDeleter(api_key=args.api_key, api_key_file=args.api_key_file)
        results = deleter.delete_matching(
            glossary_ids=args.glossary_ids,
            name_contains=args.name_contains,
            source_lang=args.source_lang,
            target_lang=args.target_lang,
            dry_run=not args.yes,
            repeat_until_empty=args.yes,
            max_rounds=args.max_rounds,
        )
        remaining = len(
            deleter.find_glossaries(
                glossary_ids=args.glossary_ids,
                name_contains=args.name_contains,
                source_lang=args.source_lang,
                target_lang=args.target_lang,
            )
        )
        _print_results(results, dry_run=not args.yes, remaining=remaining, verbose=args.verbose)
        return 1 if any(result.error for result in results) else 0
    except Exception as exc:
        print(f"Failed to delete DeepL glossaries: {exc}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
