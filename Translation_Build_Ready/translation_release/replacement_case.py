"""Occurrence-specific casing; never change the stored glossary translation."""

import re
from copy import deepcopy


_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_WORDS = re.compile(r"[^\W\d_]+(?:['\u2019][^\W\d_]+)*", re.UNICODE)
_SMALL_ENGLISH_WORDS = frozenset(
    "a an and as at but by for in nor of on or per the to via vs".split()
)
_CASE_SENSITIVE_UNITS = frozenset(
    "mm cm dm m km mg g kg ml cl dl l ms s min h kW kWh W Wh V A Hz Pa bar mol cd lx".split()
)


def language_from_path(path):
    match = re.search(r"_([a-z]{2,3}(?:-[a-z0-9]{2,4})?)\.(?:docx|docm)$", str(path), re.I)
    return match.group(1) if match else ""


def _upper_initial(word, language):
    # Unicode's default uppercase is not the Turkish/Azerbaijani dotted-I rule.
    if language in {"tr", "az"} and word.startswith("i"):
        return "\u0130" + word[1:]
    if language == "nl" and word.startswith("ij"):
        return "IJ" + word[2:]
    return word[:1].upper() + word[1:]


def _style_names(paragraph):
    if paragraph is None:
        return []
    names = []
    style = getattr(paragraph, "style", None)
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        names.extend((style.style_id, style.name or ""))
        style = style.base_style
    node = getattr(paragraph, "_p", paragraph)
    ppr = node.find(_W + "pPr")
    if ppr is not None:
        pstyle = ppr.find(_W + "pStyle")
        if pstyle is not None:
            names.append(pstyle.get(_W + "val", ""))
    return names


def _style_is_title(paragraph):
    # Explicit title styles only: bold text and table cells are not title evidence.
    return any(re.fullmatch(r"(?:title|titel)\d*", name, re.I)
               for name in _style_names(paragraph))


def _style_is_subtitle(paragraph):
    return any(name.casefold() in {
        "subtitle", "untertitel", "lay-titelseite-produktbezeichnung",
    } for name in _style_names(paragraph))


def apply_replacement_case(original, translated, paragraph=None, target_language="", at_start=True):
    """Repair an occurrence's initial/title case without lowercasing its words.

    English title styles use title case. Other languages keep their translated
    internal spelling (including German nouns); only an initial is eligible.
    Subtitle segments after a spaced dash retain the source's capital initial.
    Uncased scripts, identifiers, units, acronyms and mixed-case names are kept.
    A fragment inside a paragraph must pass at_start=False.
    """
    if (not original or not translated or not at_start
            or original.strip() == translated.strip()):
        return translated
    language = str(target_language or "").replace("_", "-").lower().split("-")[0]
    if not language:
        return translated
    # Ignore placeholders when finding the first visible word, without deleting them.
    visible_source = re.sub(r"_ICON\d*_", "", original)
    source_word = _WORDS.search(visible_source)
    title = _style_is_title(paragraph)
    if not title and (source_word is None or not source_word.group()[0].isupper()):
        return translated

    matches = [m for m in _WORDS.finditer(translated)
               if not (m.start() and translated[m.start() - 1] == "_")]
    if not matches:
        return translated
    selected = matches if title and language == "en" else matches[:1]
    if not title and _style_is_subtitle(paragraph):
        # Match subtitle segments, never the hyphen inside words like right-hinged.
        # Only align boundaries when both versions have the same separator count.
        separators = re.compile(r"\s+[-\u2013\u2014]\s+")
        source_breaks = list(separators.finditer(visible_source))
        target_breaks = list(separators.finditer(translated))
        if len(source_breaks) == len(target_breaks):
            for source_break, target_break in zip(source_breaks, target_breaks):
                source_initial = _WORDS.search(visible_source, source_break.end())
                target_initial = next((m for m in matches if m.start() >= target_break.end()), None)
                if (source_initial is not None and target_initial is not None
                        and source_initial.group()[0].isupper()
                        and target_initial not in selected):
                    selected.append(target_initial)
    changes = []
    for index, match in enumerate(selected):
        word = match.group()
        # Never change deliberate casing or turn a unit/code into an ordinary word.
        start, end = match.span()
        token_start = start
        token_end = end
        while token_start and not translated[token_start - 1].isspace():
            token_start -= 1
        while token_end < len(translated) and not translated[token_end].isspace():
            token_end += 1
        token = translated[token_start:token_end].strip(".,:;!?()[]{}\"\u201c\u201d")
        if (not word.islower() or word in _CASE_SENSITIVE_UNITS
                or any(c.isdigit() for c in token) or "_" in token
                or "/" in token or "@" in token or "://" in token
                or "." in token or any(c.isupper() for c in token)):
            continue
        if title and language == "en" and 0 < index < len(selected) - 1:
            if word in _SMALL_ENGLISH_WORDS:
                continue
        changes.append((start, end, _upper_initial(word, language)))
    for start, end, word in reversed(changes):
        translated = translated[:start] + word + translated[end:]
    return translated


def caption_case_properties(paragraph):
    """Keep direct caps settings/character style when a caption run is rebuilt."""
    for run in paragraph.findall(_W + "r"):
        if not any(t.text for t in run.findall(_W + "t")):
            continue
        rpr = run.find(_W + "rPr")
        if rpr is None:
            return None
        result = deepcopy(rpr)
        for child in list(result):
            if child.tag not in {_W + "rStyle", _W + "caps", _W + "smallCaps"}:
                result.remove(child)
        return result if len(result) else None
    return None
