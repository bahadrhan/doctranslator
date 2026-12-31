"""Shared GUI and headless Word coordinator."""
from collections import Counter
import json
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import deepl

if __package__:
    from . import word_agents as agents
    from .api_key_provider import APIKeyProvider
else:
    import word_agents as agents
    from api_key_provider import APIKeyProvider


class Cancelled(Exception):
    pass


class WordWorkflow:
    stages = ("Inspect package", "Plan translation", "Translate", "Review text",
              "Write candidate", "Verify package", "Publish")

    def __init__(self, path, output_dir, source_lang, target_lang, *, api_key=None,
                 glossary_id=None, progress_hook=None, stop_flag=None, sample_chars=None,
                 client=None):
        self.path = Path(path).resolve()
        self.output_dir = Path(output_dir).resolve()
        self.source = source_lang.upper().split("-")[0] if source_lang else None
        target = target_lang.upper()
        self.target = {"EN": "EN-GB", "PT": "PT-PT"}.get(target, target)
        if not re.fullmatch(r"[A-Z]{2,3}(-[A-Z0-9]{2,4})?", self.target):
            raise ValueError("Invalid target language code")
        if self.path.suffix.lower() not in {".docx", ".docm"}:
            raise ValueError("Expected a Word document")
        stem = self.path.stem
        if self.source:
            stem = re.sub(f"_{re.escape(self.source)}$", "", stem, flags=re.I)
        suffix = ".sample" if sample_chars is not None else ""
        self.output = self.output_dir / f"{stem}_{self.target}{suffix}{self.path.suffix}"
        if self.output.resolve() == self.path:
            raise ValueError("Output would overwrite input")
        self.api_key = api_key
        self.glossary = glossary_id
        self.progress = progress_hook
        self.stop_flag = stop_flag
        self.limit = sample_chars
        self.client = client

    def _should_stop(self):
        flag = self.stop_flag
        return flag.is_set() if hasattr(flag, "is_set") else bool(flag)

    def check_stop(self):
        if self._should_stop():
            raise Cancelled()

    def run(self, dry_run=False):
        self.output_dir.mkdir(parents=True, exist_ok=True)
        report = dict(source=self.source, target=self.target, sample=self.limit is not None,
                      completed=[], status="running")
        report_path = self.output.with_suffix(self.output.suffix + ".report.json")

        def complete():
            label = self.stages[len(report["completed"])]
            report["completed"].append(label)
            if self.progress:
                self.progress(label)
            self.check_stop()

        with TemporaryDirectory(dir=self.output_dir) as folder:
            candidate = Path(folder) / self.output.name
            try:
                self.check_stop()
                with ZipFile(self.path) as package:
                    roots, segments = agents.inspect_package(package)
                    report.update(parts=len(package.namelist()), groups=len(segments),
                                  inventory=dict(Counter(k for s in segments for k in s.layers)))
                    complete()
                    selected = agents.plan(segments, self.limit)
                    texts = list(dict.fromkeys(t for _, spans in selected for _, t in spans))
                    if not texts:
                        raise ValueError("No translatable text within the selected scope")
                    report.update(selected=len(selected), unique=len(texts),
                                  characters=sum(map(len, texts)),
                                  layers=dict(Counter(k for s, _ in selected for k in s.layers)))
                    complete()
                    if dry_run:
                        report["status"] = "planned"
                        return report
                    client = self.client or deepl.Translator(self.api_key or APIKeyProvider.get_key())
                    values = agents.translate(client, texts, self.source, self.target,
                                              self.glossary, self.check_stop)
                    complete()
                    if set(values) != set(texts):
                        raise ValueError("Translation coverage mismatch")
                    issues = []
                    for s, spans in selected:
                        for _, t in spans:
                            reason = None
                            if t.casefold() == values[t].casefold():
                                reason = "unchanged"
                            elif Counter(re.findall(r"\d+", t)) != Counter(re.findall(r"\d+", values[t])):
                                reason = "numbers"
                            if reason:
                                issues.append(dict(part=s.part, node=s.indices[0], reason=reason))
                    report["review"] = issues
                    complete()
                    patches = agents.render(package, roots, selected, values, candidate)
                    complete()
                    agents.verify(package, candidate, patches)
                    report.update(changed_parts=list(patches), verified=True)
                    complete()
                self.check_stop()
                candidate.replace(self.output)
                report["completed"].append(self.stages[-1])
                report.update(status="review" if issues else "verified", output=str(self.output))
                if self.progress:
                    self.progress("Publish" if not issues else f"Published with {len(issues)} review flags")
                return report
            except Cancelled:
                report["status"] = "cancelled"
                return {}
            except Exception as exc:
                report.update(status="failed", error=type(exc).__name__)
                raise
            finally:
                if not dry_run:
                    temp = Path(folder) / "report.json"
                    temp.write_text(json.dumps(report, indent=2), encoding="utf-8")
                    temp.replace(report_path)
