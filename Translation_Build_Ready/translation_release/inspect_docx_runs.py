import sys
from docx import Document
from lxml import etree


def dump_paragraph_runs(docx_path, search_phrase=None, max_paragraphs=20):
    doc = Document(docx_path)
    printed = 0
    print(f"Inspecting: {docx_path}")
    for p_idx, para in enumerate(doc.paragraphs, start=1):
        text = para.text or ""
        if search_phrase and search_phrase not in text:
            continue
        print(f"\nParagraph {p_idx}: '{text}' (style={para.style.name if para.style else None})")
        for r_idx, run in enumerate(para.runs, start=1):
            rtext = run.text or ""
            font = run.font
            prop = {
                'name': getattr(font, 'name', None),
                'size': getattr(font, 'size', None),
                'bold': getattr(font, 'bold', None),
                'italic': getattr(font, 'italic', None),
                'underline': getattr(font, 'underline', None),
                'color': getattr(font, 'color', None).rgb if getattr(font, 'color', None) and getattr(font.color, 'rgb', None) else None,
            }
            print(f"  Run {r_idx}: text={repr(rtext)} font={prop}")
            try:
                elem = run._element
                rpr = None
                for child in elem:
                    if etree.QName(child).localname == 'rPr':
                        rpr = child
                        break
                if rpr is not None:
                    xml = etree.tostring(rpr, encoding='unicode')
                    print(f"    rPr XML: {xml}")
            except Exception as exc:
                print(f"    failed reading rPr: {exc}")
        printed += 1
        if printed >= max_paragraphs:
            break
    if printed == 0:
        print("No matching paragraphs found.")


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('Usage: python inspect_docx_runs.py <docx_path> [search_phrase]')
        sys.exit(1)
    path = sys.argv[1]
    phrase = sys.argv[2] if len(sys.argv) > 2 else None
    dump_paragraph_runs(path, phrase)
