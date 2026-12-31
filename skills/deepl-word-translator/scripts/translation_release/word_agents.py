"""Deterministic Word workers. No Word process, macros or model tools are invoked."""
from xml.sax.saxutils import escape
from dataclasses import dataclass
from pathlib import Path
import re
from zipfile import ZipFile

from lxml import etree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
STORY = re.compile(r"word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml")
PROTECTED = re.compile(
    r"(?:https?://|www\.|mailto:)\S+|[\w.+-]+@[\w.-]+|\b\w*_\w+\b|"
    r"\{\{[^{}]*\}\}|\{[\w.-]+\}|%\w+%", re.I
)


def parse(data):
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError("Unexpected DTD in Word XML")
    return root


@dataclass
class Segment:
    part: str
    indices: list[int]
    source: str
    layers: set[str]
    after_icon: list[int] | None = None


ICON = "\uFFFC"


def extract(part, root):
    """Combine adjacent text of equal styling, respecting inline objects and fields."""
    nodes = list(root.iter(W + "t"))
    positions = {node: i for i, node in enumerate(nodes)}
    for paragraph in root.iter(W + "p"):
        layers = {"body" if part == "word/document.xml" else Path(part).stem}
        for parent in paragraph.iterancestors():
            if parent.tag == W + "tc":
                layers.add("table")
            if parent.tag == W + "txbxContent":
                layers.add("textbox")
        groups = []
        last = None
        for item in paragraph.iter():
            if item.tag == W + "p":
                continue
            if item.tag in {W + name for name in (
                "tab", "br", "cr", "drawing", "pict", "object", "sym", "fldChar",
                "instrText", "footnoteReference", "endnoteReference", "lastRenderedPageBreak"
            )}:
                last = None
                if item.tag in (W+"drawing", W+"pict", W+"sym"):
                    layers.add("graphic")
                if item.tag in (W+"fldChar", W+"instrText"):
                    layers.add("field")
            if item.tag != W + "t":
                continue
            run = item.getparent()
            if next(item.iterancestors(W+"p")) != paragraph:
                continue
            props = run.find(W + "rPr")
            style = ET.tostring(props, method="c14n", exclusive=True) if props is not None else b""
            if next(item.iterancestors(W+"hyperlink"), None) is not None:
                layers.add("hyperlink")
            if next(item.iterancestors(W+"fldSimple"), None) is not None:
                layers.add("field")
            if props is not None and props.find(W+"vertAlign") is not None:
                layers.add("vertical")
            key = (run.getparent(), style)
            if last != key:
                groups.append([])
            groups[-1].append(item)
            last = key
        if len(groups) > 1:
            layers.add("mixed")
        values = ["".join(n.text or "" for n in group) for group in groups]
        # An icon in parentheses can split a verb from the rest of the sentence.
        if (len(groups) == 2 and "graphic" in layers and "field" not in layers
                and values[0].rstrip().endswith("(") and values[1].lstrip().startswith(")")
                and not PROTECTED.search("".join(values))):
            if any(len(g) > 1 for g in groups):
                layers.add("multi-run")
            yield Segment(part, [positions[n] for n in groups[0]], ICON.join(values),
                          layers | {"inline-icon"}, [positions[n] for n in groups[1]])
            continue
        for group, value in zip(groups, values):
            if len(group) > 1:
                tags = layers | {"multi-run"}
            else:
                tags = layers.copy()
            yield Segment(part, [positions[n] for n in group], value, tags)


def inspect_package(package):
    names = package.namelist()
    if len(set(names)) != len(names) or "word/document.xml" not in names:
        raise ValueError("Invalid Word package or duplicate parts")
    if any(n.lower().startswith("_xmlsignatures/") for n in names):
        raise ValueError("Editing would invalidate document signatures")
    roots = {n: parse(package.read(n)) for n in names if STORY.fullmatch(n)}
    segments = [s for part, root in roots.items() for s in extract(part, root)]
    for name, root in roots.items():
        covered = [i for s in segments if s.part == name for i in s.indices + (s.after_icon or [])]
        if sorted(covered) != list(range(sum(1 for _ in root.iter(W+"t")))):
            raise ValueError(f"Incomplete text inventory in {name}")
    return roots, segments


def pieces(value):
    """Yield offsets to translatable spans, leaving protected strings in place."""
    start = 0
    for end, following in [(m.start(), m.end()) for m in PROTECTED.finditer(value)] + [(len(value), 0)]:
        raw = value[start:end]
        text = raw.strip()
        if sum(c.isalpha() for c in text) >= 2:
            offset = start + len(raw) - len(raw.lstrip())
            yield offset, text
        start = following


def plan(segments, limit):
    candidates = [(s, list(pieces(s.source))) for s in segments]
    candidates = [(s, spans) for s, spans in candidates if spans]
    if limit is None:
        return candidates
    if limit <= 0:
        raise ValueError("Sample character limit must be positive")
    candidates = [(s, spans) for s, spans in candidates
                  if sum(len(t) for _, t in spans) <= limit]
    selected, seen, layers = [], set(), set()
    while candidates and limit:
        def score(item):
            s, spans = item
            return (len(s.layers - layers), len(s.layers), min(len(s.source), 80))
        best = max(candidates, key=score)
        candidates.remove(best)
        s, spans = best
        fresh = {t for _, t in spans} - seen
        cost = sum(map(len, fresh))
        if not cost or cost > limit:
            candidates = [(g, parts) for g, parts in candidates
                          if 0 < sum(map(len, {t for _, t in parts} - seen)) <= limit]
            continue
        selected.append(best)
        seen.update(fresh)
        layers.update(s.layers)
        limit -= cost
        if len(selected) >= 12:
            break
    return selected


def translate(client, texts, source, target, glossary, check_stop):
    """Deduplicate before this stage. Reject missing or empty results."""
    results = {}
    batch = []
    size = 0

    def send():
        check_stop()
        xml = ICON in batch[0]
        payload = [escape(t).replace(ICON, "<icon/>") for t in batch] if xml else list(batch)
        replies = client.translate_text(payload, source_lang=source, target_lang=target,
                                        glossary=glossary, preserve_formatting=True,
                                        **({"tag_handling": "xml", "non_splitting_tags": ["icon"],
                                            "outline_detection": False} if xml else {}))
        if len(replies) != len(batch):
            raise ValueError("Incomplete translation batch")
        for original, reply in zip(batch, replies):
            value = reply.text.strip()
            if xml:
                fragment = parse(f"<root>{value}</root>".encode())
                if (len(fragment) != 1 or fragment[0].tag != "icon"
                        or fragment[0].text or len(fragment[0])):
                    raise ValueError("Inline icon marker lost or duplicated")
                value = (fragment.text or "") + ICON + (fragment[0].tail or "")
                if not value.replace(ICON, "").strip():
                    raise ValueError("Missing text around icon")
            if not value or "\ufffd" in value:
                raise ValueError("Empty or damaged translation")
            results[original] = value

    for text in texts:
        length = len(text.encode("utf-8"))
        if length > 30000:
            raise ValueError("Text span exceeds request limit")
        if batch and ((ICON in text) != (ICON in batch[0]) or len(batch) == 50 or size + length > 30000):
            send()
            batch, size = [], 0
        batch.append(text)
        size += length
    if batch:
        send()
    return results


def render(package, roots, selected, translations, path):
    nodes = {p: list(root.iter(W+"t")) for p, root in roots.items()}
    patches = {}
    for segment, spans in selected:
        value = segment.source
        for offset, text in reversed(spans):
            value = value[:offset] + translations[text] + value[offset + len(text):]
        if value == segment.source:
            continue
        runs = [segment.indices]
        if segment.after_icon:
            runs.append(segment.after_icon)
        for indices, content in zip(runs, value.split(ICON), strict=True):
            for i, index in enumerate(indices):
                node = nodes[segment.part][index]
                # Runs in this group have identical formatting. Leave bookmarks and runs in place.
                node.text = content if i == 0 and content else None
                if node.text and node.text.strip() != node.text:
                    node.set(SPACE, "preserve")
                patches.setdefault(segment.part, {})[index] = node.text
    with ZipFile(path, "w") as out:
        for entry in package.infolist():
            part = entry.filename
            data = (ET.tostring(roots[part], encoding="UTF-8", xml_declaration=True)
                    if part in patches else package.read(part))
            out.writestr(part, data, compress_type=entry.compress_type)
    return patches


def verify(package, path, patches):
    """Reopen output and independently replay permitted changes against source XML."""
    with ZipFile(path) as output:
        if output.namelist() != package.namelist() or output.testzip():
            raise ValueError("Incomplete or corrupt output")
        for part in package.namelist():
            before, after = package.read(part), output.read(part)
            if part not in patches:
                if before != after:
                    raise ValueError(f"Unexpected modification to {part}")
                continue
            expected = parse(before)
            nodes = list(expected.iter(W+"t"))
            for index, value in patches[part].items():
                nodes[index].text = value
                if value and value.strip() != value:
                    nodes[index].set(SPACE, "preserve")
            if ET.tostring(expected, method="c14n") != ET.tostring(parse(after), method="c14n"):
                raise ValueError(f"Word content or structure mismatch in {part}")
