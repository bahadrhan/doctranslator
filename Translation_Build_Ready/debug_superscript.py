#!/usr/bin/env python3
"""Diagnostic script to inspect superscript/subscript handling"""

import sys
from docx import Document
from lxml import etree

def inspect_paragraph(para, index):
    """Print detailed info about a paragraph's runs and their properties"""
    print(f"\n=== Paragraph {index} ===")
    print(f"Text: {para.text}")
    print(f"Number of runs: {len(para.runs)}")

    for run_idx, run in enumerate(para.runs):
        print(f"\n  Run {run_idx}:")
        print(f"    Text: '{run.text}'")
        print(f"    Font name: {run.font.name}")

        # Check for vertAlign
        rpr = run._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
        if rpr is not None:
            vert_align = rpr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}vertAlign')
            if vert_align is not None:
                val = vert_align.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')
                print(f"    vertAlign: {val}")
            else:
                print(f"    vertAlign: None")

            # Print all rPr properties
            print(f"    rPr properties:")
            for child in rpr:
                tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
                val = child.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val',
                               child.get('val', 'N/A'))
                print(f"      {tag}: {val}")
        else:
            print(f"    rPr: None")

def main():
    if len(sys.argv) < 2:
        print("Usage: python debug_superscript.py <docx_file> [search_text]")
        sys.exit(1)

    docx_path = sys.argv[1]
    search_text = sys.argv[2] if len(sys.argv) > 2 else None

    try:
        doc = Document(docx_path)
    except Exception as e:
        print(f"Error opening document: {e}")
        sys.exit(1)

    print(f"Document: {docx_path}")
    print(f"Total paragraphs: {len(doc.paragraphs)}")

    for para_idx, para in enumerate(doc.paragraphs):
        if search_text and search_text not in para.text:
            continue

        inspect_paragraph(para, para_idx)

if __name__ == '__main__':
    main()
