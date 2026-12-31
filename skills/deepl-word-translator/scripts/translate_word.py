"""Machine-readable Word entry point for automation."""
import argparse
import json
import sys

from translation_release.word_workflow import WordWorkflow


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("document")
    parser.add_argument("--source", required=True)
    parser.add_argument("--target", nargs="+", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--sample-chars", type=int, help="Maximum unique input characters per language")
    parser.add_argument("--dry-run", action="store_true", help="Inventory only, no DeepL requests")
    parser.add_argument("--glossary-id")
    args = parser.parse_args()
    failed = False
    for target in dict.fromkeys(args.target):
        try:
            job = WordWorkflow(args.document, args.output, args.source, target,
                               glossary_id=args.glossary_id, sample_chars=args.sample_chars)
            print(json.dumps(job.run(dry_run=args.dry_run)))
        except Exception as exc:
            failed = True
            print(json.dumps(dict(target=target, status="failed", error=type(exc).__name__,
                                  message=str(exc))), file=sys.stderr)
    return int(failed)


if __name__ == "__main__":
    sys.exit(main())
